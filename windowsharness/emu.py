"""Run code from a 32-bit Windows program headless in an x86-32 emulator.

The program is ORGCHART.EXE unless another is named: an executable or a DLL
(Outlook 97's RULESWIZ.DLL, `Emulator(binary.path("RULESWIZ.DLL"))`). A DLL's
start-up runs with `dll_main()`. The program is mapped at its preferred base,
so no relocations are applied. Every import is pointed at an address in a stub page; when the
emulated code calls one, a Python handler from `winapi` runs instead and
returns to the caller (Win32 APIs are stdcall, so the handler pops its own
arguments). An import without a handler stops the run with its name, so
stubs can be added one at a time as new code paths are reached.

Each stub's slot holds the `ret` that pops its arguments, so a handler only sets
EAX. A few calls programs make thousands of times (GlobalLock and its kin) are
answered by x86 routines instead, while nothing observes the stubs
(add_routine). A snapshot is restored page by page, leaving the pages that
didn't change, and Unicorn's translations of their code, as they are. The
budget that stops a runaway call counts blocks of code (`budget`).

    emu = Emulator()
    buf = emu.alloc(len(data)); emu.write(buf, data)
    emu.call(0x4C0880, buf, len(data), p_sum, p_rotxor)
"""

from __future__ import annotations

import copy
import ctypes
import gc
import itertools
import mmap
import os
import pickle
import re
import struct
import threading
import time
from dataclasses import dataclass, field
from types import SimpleNamespace
from typing import Callable, Dict, Iterator, List, Optional, Tuple

import ordlookup
import pefile
from unicorn import (
    UC_ARCH_X86,
    UC_HOOK_CODE,
    UC_HOOK_INSN,
    UC_HOOK_MEM_INVALID,
    UC_HOOK_MEM_READ,
    UC_HOOK_MEM_WRITE,
    UC_PROT_ALL,
    Uc,
    UcError,
)
from unicorn.x86_const import (
    UC_X86_INS_CPUID,
    UC_X86_REG_CS,
    UC_X86_REG_EAX,
    UC_X86_REG_EBX,
    UC_X86_REG_ECX,
    UC_X86_REG_EDX,
    UC_X86_REG_RAX,
    UC_X86_REG_RBX,
    UC_X86_REG_RCX,
    UC_X86_REG_RDX,
    UC_X86_REG_DS,
    UC_X86_REG_ES,
    UC_X86_REG_FS,
    UC_X86_REG_GDTR,
    UC_X86_REG_GS,
    UC_X86_REG_GS_BASE,
    UC_X86_REG_SS,
)

# pefile stops reading a file's imports after 0x2000 of them, counting each twice, which Office 2016's MSO.DLL passes.
pefile.MAX_IMPORT_SYMBOLS = 0x10000

from . import arch, binary, images, native, pages, smallblocks
from .budget import Budget

PAGE = 0x1000
STACK_BASE = 0x10000000
STACK_BASE_LOW = 0x01000000  # for a program mapped over STACK_BASE (DLLs prefer 0x10000000)
STACK_SIZE = 0x100000
HEAP_BASE = 0x20000000
HEAP_SIZE = 0x4000000  # mapped at start-up; the heap grows past it on demand (Emulator.alloc)
HEAP_LIMIT = 0x60000000  # HEAP_BASE + how much heap there may be in all: 1 GB, well inside a Windows process's 2 GB
MODULES_64 = HEAP_LIMIT  # where a 64-bit machine puts modules, which ask for addresses above 4 GB
PROGRAM_64 = 0x00400000  # and its program, where 32-bit programs usually are
USER_SPACE_START = 0x10000  # the lowest address Windows NT gives out (MM_LOWEST_USER_ADDRESS)
USER_SPACE_END = 0x7FFE0000  # the end of a Windows NT process's own address space
ALLOCATION_GRANULARITY = 0x10000  # Windows reserves address space on 64 KB boundaries
TEB_BASE = 0x7FFD0000
PEB_BASE = TEB_BASE + 0x2000  # the process's environment block, past the two pages of a 64-bit TEB
PROCESS_PARAMETERS = 0xC00  # where its RTL_USER_PROCESS_PARAMETERS are in the same page, past the PEB itself
MAIN_THREAD_ID = 0x104  # the first thread's ID, in its TEB at +0x24 as on Windows NT
TLS_MINIMUM_AVAILABLE = 64  # thread-local storage slots in the TEB (Arch.tls_slots)
GDT_BASE = 0x7FFC0000
COM_BASE = 0x7F100000  # vtables and objects of the fake COM objects
COM_SIZE = 0x1000
STUB_BASE = 0x7F000000
STUB_SIZE = 0x10000  # 16,384 slots: every import, and every COM method of every interface
RETURN_ADDR = STUB_BASE + STUB_SIZE - 0x10  # a call returning here ends the run
DEFAULT_BUDGET = 40_000_000  # blocks of code per call (budget.py), about 200 million instructions
NO_LIMIT = (1 << 64) - 1  # the block limit of an uncounted run
MAX_DEPTH = 48  # nested calls (stubs calling back into the program) before giving up
RETURN_FLOOR = RETURN_ADDR - 0x400  # nested calls return a little lower; threads lower still (threads.py)
THREAD_EXIT_TOP = RETURN_ADDR - 0x200  # thread k returns to THREAD_EXIT_TOP - 4 * k when it ends
# The functions programs write a jump over, so their stubs have room for one (Arch.jump): Office 2013's and 2016's
# shared code does it to SetUnhandledExceptionFilter, so that nothing replaces its own filter.
PATCHED_BY_PROGRAMS = {"SetUnhandledExceptionFilter"}
# The functions a 64-bit program puts code of its own in front of, and still calls: Office 2016's MSO.DLL, and Office
# 2019's, which adds GetTempPathW, and Office 2021's, which adds OleRun, OleLoad and the two that parse a display name (it
# puts back every function, and stops, if one has no room). MSO.DLL copies the
# instructions at the start of each, writes a jump over them, and calls the function through its copy, which goes on
# after them. So on a 64-bit machine they start with an instruction (Arch.entry), as Windows' do, and every caller
# gets the one address (entry_stub).
HOOKED_BY_PROGRAMS = {"OleLoadFromStream", "SysAllocStringByteLen", "SysFreeString", "VariantChangeType",
                      "VariantClear", "SHParseDisplayName", "GetTempPathW", "OleRun", "OleLoad", "MkParseDisplayName",
                      "MkParseDisplayNameEx"}
ROUTINE_BASE = 0x7F1D0000  # x86 code standing in for a few frequent calls (add_routine)
ROUTINE_SIZE = 0x30000
# Words the routines keep registers and results in (winapi.py), on a page of their own: writing to a page that holds
# code makes Unicorn drop that page's translations.
ROUTINE_SCRATCH = ROUTINE_BASE + ROUTINE_SIZE - 0x1000
CLOCK_WORDS = ROUTINE_SCRATCH + 0x800  # the machine's clock (clock.py), which GetTickCount's routine reads and moves on
# The jumps GetProcAddress gives for calls with a routine (Emulator.looked_up): 8 bytes of code each, and the pointers
# they go through, on the routines' own page of data
JUMPS, JUMP_LIMIT = ROUTINE_SCRATCH - 0x600, 192
JUMP_POINTERS = ROUTINE_SCRATCH + 0xA00
# Mapped ranges that IsBadReadPtr has found, (start, end) in 4 bytes each, for a 64-bit machine's routine
# (leaf64._bad_block). They are forgotten when anything is unmapped.
GOOD_RANGES, GOOD_COUNT = ROUTINE_SCRATCH + 0x100, 4

RT_STRING = 6
# Where the block budget counts (Budget): everything but the stub page and the x86 routines. A call runs a stub's `ret`
# or a routine (add_routine) depending on what observes the run, and the budget must not depend on that.
BUDGET_RANGES = ((0, STUB_BASE - 1), (STUB_BASE + STUB_SIZE, ROUTINE_BASE - 1),
                 (ROUTINE_BASE + ROUTINE_SIZE, 0xFFFFFFFF))
# The Emulator attributes that belong to one run on one host stack: a worker running another thread (threads.py) has
# its own, and they are saved and put back each time control passes between it and the thread that let it run.
RUN_STATE = ("uc", "_counter", "depth", "_calls", "_error", "_fault", "in_stub", "_budget", "stub_limit", "_yielded",
             "stop_leaked", "in_handler", "resumed_thread", "_watching", "watchdog_fired")
# Unicorn frees the hooks deleted in a run only when the engine's outermost run ends, and until then looks through all of
# them at the first store to each page: with 1000, storing takes several times as long. Each view mapped or unmapped
# deletes hooks (Emulator._watch_bad_memory), so once an engine has this many, its outermost run is ended and started
# again where it was, which the program can't tell.
DEAD_HOOKS = 100
STALE_CODE_LIMIT = 4096  # pages kept for an engine that isn't running before it drops all its translations instead


_BASERELOC = pefile.DIRECTORY_ENTRY["IMAGE_DIRECTORY_ENTRY_BASERELOC"]
_IMPORT = pefile.DIRECTORY_ENTRY["IMAGE_DIRECTORY_ENTRY_IMPORT"]
_RESOURCE = pefile.DIRECTORY_ENTRY["IMAGE_DIRECTORY_ENTRY_RESOURCE"]
_EXCEPTION = pefile.DIRECTORY_ENTRY["IMAGE_DIRECTORY_ENTRY_EXCEPTION"]


class _PE(pefile.PE):
    """A PE whose directories are each parsed when something first asks for them. Office's libraries of icons have tens
    of thousands of resources, and its larger DLLs thousands of imports, exports and delayed imports, most of which a
    run never looks at. The base relocations and the exception directory are read by those that use them
    (_relocated_image, seh64), and stay unparsed."""

    def __getattr__(self, name):
        parsed = self.__dict__.setdefault("_parsed", set())
        directory = pefile.DIRECTORY_ENTRY.get("IMAGE_" + name) if name.startswith("DIRECTORY_ENTRY_") else None
        if directory not in (None, _BASERELOC, _EXCEPTION) and name not in parsed:
            parsed.add(name)
            imports = _read_imports(self) if directory == _IMPORT else None
            if imports is not None:
                self.__dict__[name] = imports
            elif directory < len(self.OPTIONAL_HEADER.DATA_DIRECTORY):
                self.parse_data_directories(directories=[directory])
            if name in self.__dict__:
                return self.__dict__[name]
        raise AttributeError(name)


def _parse_pe(data: bytes) -> pefile.PE:
    """A PE with its headers and sections parsed, and its directories when they are asked for."""
    return _PE(data=data, fast_load=True)


def _read_imports(pe: pefile.PE) -> Optional[List[SimpleNamespace]]:
    """The import directory as pefile gives it, one entry for each DLL (`dll`, and `imports`, each with `name`,
    `ordinal` and `address`), read straight from the tables: pefile makes several objects for each function, which
    was a third of the time Outlook took to start. None when there is no directory or something in it isn't as a
    linker writes it, which is left to pefile."""
    directories = pe.OPTIONAL_HEADER.DATA_DIRECTORY
    if len(directories) <= _IMPORT or not directories[_IMPORT].VirtualAddress:
        return None
    data, base = pe.__data__, pe.OPTIONAL_HEADER.ImageBase
    wide = pe.OPTIONAL_HEADER.Magic == 0x20B
    step, thunk, by_ordinal = (8, "Q", 1 << 63) if wide else (4, "I", 1 << 31)
    sections = [(s.VirtualAddress, s.VirtualAddress + s.SizeOfRawData, s.PointerToRawData) for s in pe.sections
                if not (s.VirtualAddress & 0xFFF or s.PointerToRawData & 0x1FF)]
    if len(sections) != len(pe.sections):
        return None

    def place(rva: int) -> Tuple[int, int]:
        """Where an RVA is in the file, and where its section's bytes end there."""
        for begin, end, raw in sections:
            if begin <= rva < end:
                return raw + rva - begin, raw + end - begin
        raise ValueError(rva)

    def text(rva: int) -> bytes:
        at, end = place(rva)
        stop = data.find(b"\0", at, end)
        value = data[at:stop]
        if stop <= at or not _IMPORT_NAME.fullmatch(value):
            raise ValueError(rva)
        return value

    found = []
    try:
        at, _ = place(directories[_IMPORT].VirtualAddress)
        while True:
            lookup, _, _, name, table = struct.unpack_from("<5I", data, at)
            if not (lookup or name or table):
                return found
            at += 20
            start, end = place(lookup or table)
            functions = []
            for k, (value,) in enumerate(struct.iter_unpack("<" + thunk, data[start:end - (end - start) % step])):
                if not value:
                    break
                if value & by_ordinal:
                    ordinal, function = value & 0xFFFF, None
                    if value & ~(by_ordinal | 0xFFFF):
                        return None
                else:
                    ordinal, function = None, text(value + 2)
                functions.append(SimpleNamespace(name=function, ordinal=ordinal, address=base + table + step * k))
            else:
                return None  # a table with no end
            dll = text(name)
            for function in functions:
                if function.name is None:  # OLEAUT32's and WS2_32's ordinals have names that pefile knows
                    function.name = ordlookup.ordLookup(dll.lower(), function.ordinal)
            if functions:
                found.append(SimpleNamespace(dll=dll, imports=functions))
    except (ValueError, struct.error):
        return None


def imported_dlls(path: str) -> List[str]:
    """The names of the DLLs a file on this computer imports from."""
    data = host_file(path)
    key = getattr(data, "identity", None)
    found = _IMPORTED.get(key) if key is not None else None
    if found is None:
        found = [dll.dll.decode() for dll in getattr(_parse_pe(data), "DIRECTORY_ENTRY_IMPORT", [])]
        if key is not None:
            _IMPORTED[key] = found
    return found


_IMPORTED: Dict[tuple, List[str]] = {}
_IMPORT_NAME = re.compile(rb"[A-Za-z0-9_?@$()<>.\-]+")


def resource_type(pe: pefile.PE, kind: int) -> List[SimpleNamespace]:
    """The resources of one type (a number), read without parsing the others: what pefile's tree holds below it, an
    entry for each name (`id`, or None for one named by a string, and `directory.entries`), and in each an entry for
    each language (`id`, and `data.struct` with OffsetToData and Size)."""
    if "DIRECTORY_ENTRY_RESOURCE" in pe.__dict__:
        return [e for k in pe.DIRECTORY_ENTRY_RESOURCE.entries if k.id == kind for e in k.directory.entries]
    directories = pe.OPTIONAL_HEADER.DATA_DIRECTORY
    if len(directories) <= _RESOURCE or not directories[_RESOURCE].VirtualAddress:
        return []
    root = directories[_RESOURCE].VirtualAddress

    def entries(at: int) -> List[Tuple[Optional[int], int]]:
        named, numbered = struct.unpack("<HH", pe.get_data(root + at + 12, 4))
        table = pe.get_data(root + at + 16, 8 * (named + numbered))
        return [(None if ident >> 31 else ident, offset) for ident, offset in struct.iter_unpack("<II", table)]

    def languages(at: int) -> SimpleNamespace:
        found = []
        for ident, offset in entries(at):
            rva, size = struct.unpack("<II", pe.get_data(root + offset, 8))
            found.append(SimpleNamespace(id=ident, data=SimpleNamespace(struct=SimpleNamespace(OffsetToData=rva,
                                                                                               Size=size))))
        return SimpleNamespace(entries=found)

    try:
        return [SimpleNamespace(id=ident, directory=languages(offset & 0x7FFFFFFF))
                for number, names in entries(0) if number == kind and names >> 31
                for ident, offset in entries(names & 0x7FFFFFFF)]
    except (struct.error, pefile.PEFormatError):  # a damaged directory, of which pefile keeps what it can
        return [e for k in getattr(pe, "DIRECTORY_ENTRY_RESOURCE", SimpleNamespace(entries=[])).entries
                if k.id == kind for e in k.directory.entries]


def _relocated_image(pe: pefile.PE, base: int) -> bytearray:
    """The memory-mapped image moved to `base`, by its base relocation table: blocks of a page's address, the block's
    size, and an entry for each address to adjust, its type in the high 4 bits and its offset in the page in the low
    12."""
    image = bytearray(pe.get_memory_mapped_image())
    delta = base - pe.OPTIONAL_HEADER.ImageBase
    directories = pe.OPTIONAL_HEADER.DATA_DIRECTORY
    at, end = 0, 0
    if len(directories) > _BASERELOC:
        at = directories[_BASERELOC].VirtualAddress
        end = at + directories[_BASERELOC].Size
    _relocate(image, at, end, delta)
    return image


def _move_headers(pe: pefile.PE, base: int) -> None:
    """Move the parsed header and import table to `base`, with the image."""
    delta = base - pe.OPTIONAL_HEADER.ImageBase
    pe.OPTIONAL_HEADER.ImageBase = base
    for dll in pe.__dict__.get("DIRECTORY_ENTRY_IMPORT", []):  # read later, they have the new base
        for symbol in dll.imports:
            symbol.address += delta


RELOCATE = """
#include <stdint.h>
#include <string.h>
/* 0, or the first relocation type that isn't handled; -1 for an address outside the image */
int relocate(uint8_t *image, uint64_t length, uint64_t at, uint64_t end, uint64_t delta) {
    while (at + 8 <= end) {
        uint32_t page, size;
        if (end > length) return -1;
        memcpy(&page, image + at, 4);
        memcpy(&size, image + at + 4, 4);
        if (size < 8) break;
        if (at + size > length) return -1;
        for (uint64_t k = at + 8; k + 2 <= at + size; k += 2) {
            uint16_t entry;
            memcpy(&entry, image + k, 2);
            int kind = entry >> 12;
            uint64_t where = (uint64_t)page + (entry & 0xFFF), quad;
            uint32_t word;
            if (!kind) continue;
            if (kind != 3 && kind != 10) return kind;
            if (where + (kind == 3 ? 4 : 8) > length) return -1;
            if (kind == 3) {
                memcpy(&word, image + where, 4);
                word += (uint32_t)delta;
                memcpy(image + where, &word, 4);
            } else {
                memcpy(&quad, image + where, 8);
                quad += delta;
                memcpy(image + where, &quad, 8);
            }
        }
        at += size;
    }
    return 0;
}
"""


def _relocate(image: bytearray, at: int, end: int, delta: int) -> None:
    """Add `delta` to each address the base relocation table in [at, end) lists."""
    found = native.function("relocate", RELOCATE, "relocate")
    if found is None:
        return _relocate_in_python(image, at, end, delta)
    u64 = ctypes.c_uint64
    call = ctypes.CFUNCTYPE(ctypes.c_int, ctypes.c_void_p, u64, u64, u64, u64)(found.value)
    kind = call(ctypes.addressof(ctypes.c_uint8.from_buffer(image)), len(image), at, end, delta & 0xFFFFFFFFFFFFFFFF)
    if kind > 0:
        raise NotImplementedError(f"base relocation type {kind}")
    if kind:
        raise struct.error("a base relocation outside the image")


def _relocate_in_python(image: bytearray, at: int, end: int, delta: int) -> None:
    while at + 8 <= end:
        page, size = struct.unpack_from("<II", image, at)
        if size < 8:
            break
        for entry in struct.unpack_from(f"<{(size - 8) // 2}H", image, at + 8):
            kind, where = entry >> 12, page + (entry & 0xFFF)
            if kind == 3:  # IMAGE_REL_BASED_HIGHLOW
                _DWORD.pack_into(image, where, (_DWORD.unpack_from(image, where)[0] + delta) & 0xFFFFFFFF)
            elif kind == 10:  # IMAGE_REL_BASED_DIR64
                _QWORD.pack_into(image, where, (_QWORD.unpack_from(image, where)[0] + delta) & 0xFFFFFFFFFFFFFFFF)
            elif kind:
                raise NotImplementedError(f"base relocation type {kind}")
        at += size


_DWORD, _QWORD = struct.Struct("<I"), struct.Struct("<Q")


# Parsed images, shared by every emulator in this process: {(the file's identity on the host's disk (host_file), or the
# SHA-1 of its bytes; base or None): (pe, image, strings)}.
# Parsing a DLL costs a large part of starting Outlook, and each test starts it again with the same files. The objects
# are only read once loaded; a relocated image is kept apart from the image at its own base.
_IMAGES: Dict[Tuple[bytes, Optional[int]], Tuple[pefile.PE, bytes, Dict[int, str]]] = {}


def export_table(pe) -> List[Tuple[int, Optional[str], int, bool]]:
    """Every export of a PE image, from its export address table: (ordinal, name or None, RVA, whether it forwards
    to another DLL). pefile's own list leaves out entries after it has seen more than ten with the same address,
    which Office's MSO.DLL has: hundreds of its ordinals share a few functions."""
    directory = pe.OPTIONAL_HEADER.DATA_DIRECTORY[0]
    if not directory.VirtualAddress or not directory.Size:
        return []
    header = pe.get_data(directory.VirtualAddress, 40)
    base, count, name_count, functions, names, ordinals = struct.unpack_from("<6I", header, 16)
    addresses = struct.unpack(f"<{count}I", pe.get_data(functions, 4 * count)) if count else ()
    named: Dict[int, str] = {}
    if name_count:
        name_rvas = struct.unpack(f"<{name_count}I", pe.get_data(names, 4 * name_count))
        indexes = struct.unpack(f"<{name_count}H", pe.get_data(ordinals, 2 * name_count))
        for rva, index in zip(name_rvas, indexes):
            named.setdefault(index, pe.get_string_at_rva(rva).decode("cp1252"))
    end = directory.VirtualAddress + directory.Size
    return [(base + index, named.get(index), rva, directory.VirtualAddress <= rva < end)
            for index, rva in enumerate(addresses) if rva]


def host_file(path: str):
    """A file's bytes, mapped from the disk and read only as they are used: macOS can drop the pages again, where a
    copy in this process stays for as long as the parsed image does."""
    with open(path, "rb") as f:
        if not os.fstat(f.fileno()).st_size:
            return b""
        status = os.fstat(f.fileno())
        data = _HostBytes(f.fileno(), 0, access=mmap.ACCESS_READ)
        data.identity = (status.st_dev, status.st_ino, status.st_size, status.st_mtime_ns)
        return data


class _HostBytes(mmap.mmap):
    """A mapped file that knows which file it is, so a parsed image is found again without hashing its bytes."""


class HostFile:
    """A file of the emulated disk that nothing has opened yet: where its bytes are on the host."""
    __slots__ = ("path",)

    def __init__(self, path: str):
        self.path = path


class HostCopy(bytearray):
    """The bytes of a file of the emulated disk that were read from the host, and may have been changed since."""
    __slots__ = ("path",)


class Files(dict):
    """The emulated disk: bytearrays by upper-case path. A HostFile given as a value is read the first time the file
    is asked for, so the DLLs a program could load but doesn't open take no memory."""

    def __getitem__(self, name):
        value = dict.__getitem__(self, name)
        if type(value) is HostFile:
            path = value.path
            with open(path, "rb") as f:
                value = HostCopy(f.read())
            value.path = path
            dict.__setitem__(self, name, value)
        return value

    def get(self, name, default=None):
        return self[name] if name in self else default

    def setdefault(self, name, default=None):
        dict.setdefault(self, name, default)
        return self[name]

    def pop(self, name, *default):
        if name in self:
            value = self[name]
            del self[name]
            return value
        return dict.pop(self, name, *default)

    def values(self):
        return [self[name] for name in self]

    def items(self):
        return [(name, self[name]) for name in self]

    def copy(self):
        return Files(self.unread())

    def contents(self, name):
        """A file's bytes to look at and not change: straight from the host for one nothing has opened."""
        value = dict.__getitem__(self, name)
        return host_file(value.path) if type(value) is HostFile else bytes(value)

    def size(self, name) -> int:
        value = dict.__getitem__(self, name)
        return os.path.getsize(value.path) if type(value) is HostFile else len(value)

    def unread(self) -> dict:
        """The disk with its unread files left as HostFiles."""
        return {name: dict.__getitem__(self, name) for name in self}

    def __reduce__(self):  # a snapshot's pickle or deep copy
        return Files, (self.unread(),)


def _headers(data) -> Tuple[int, int]:
    """(ImageBase, SizeOfImage) from a PE file's optional header, without parsing the rest."""
    at = struct.unpack_from("<I", data, 0x3C)[0] + 24
    wide = struct.unpack_from("<H", data, at)[0] == 0x20B  # PE32+
    return struct.unpack_from("<Q" if wide else "<I", data, at + (24 if wide else 28))[0], struct.unpack_from(
        "<I", data, at + 56)[0]


def _image(data: bytes, base: Optional[int] = None):
    """(pe, memory-mapped image, its string table) for a file's bytes, moved to `base` if one is given. The image of a
    file on the host's disk is mapped from a file of its own (images.py)."""
    import hashlib

    identity = getattr(data, "identity", None)
    key = (identity or hashlib.sha1(data).digest(), base)
    found = _IMAGES.get(key)
    if found is None:
        if len(_IMAGES) >= 128:  # programs made on the fly (a test's own bytes) don't pile up
            _IMAGES.clear()
        pe = _parse_pe(data)
        image = images.find(identity, base) if identity else None
        if image is None:
            image = pe.get_memory_mapped_image() if base is None else _relocated_image(pe, base)
            kept = images.keep(identity, base, image, _align(pe.OPTIONAL_HEADER.SizeOfImage)) if identity else None
            image = kept or bytes(image)
        if base is not None:
            _move_headers(pe, base)
        found = _IMAGES[key] = (pe, image, Emulator._load_strings(None, pe, image))
    return found


# The memory each engine keeps for translated code, or None for Unicorn's own 1 GB. It has to be more than a run
# translates: an engine that fills it drops everything and starts again, even in a call nested in a stub, and the code
# that made the stub's call is then overwritten. Outlook 97 started with 4 MB crashes the host process now and then, and
# with 2 MB fails with an access violation of its own. Its start translates 45 MB, and Outlook 2024's 51 MB.
CODE_BUFFER: Optional[int] = None


def new_engine(mode: int = arch.X86.mode, code_buffer: Optional[int] = None) -> Uc:
    """A 32-bit x86 Unicorn engine whose memory regions each get RAM of their own.

    Unicorn 2.1.4 numbers each region's RAM after the block it calls last_block, which it keeps sorted from the
    largest region to the smallest. Mapping a region larger than one mapped before it (the 64 MB heap after the 1 MB
    stack) leaves last_block at the smaller one, so the next region mapped (a module's image) is numbered over the
    larger one. Unicorn then files both regions' translated code under the same pages, and dropping the code of a heap
    page, as Emulator.write does, drops the code of the module page that shares its number. Once a region has been
    unmapped, Unicorn looks for a free range instead (find_ram_offset in qemu/exec.c), so a page is mapped and unmapped
    before anything else."""
    uc = Uc(UC_ARCH_X86, mode)
    code_buffer = code_buffer or CODE_BUFFER
    if code_buffer:
        uc.ctl_set_tcg_buffer_size(code_buffer)
    uc.mem_map(0, PAGE, UC_PROT_ALL)
    uc.mem_unmap(0, PAGE)
    registers = ((UC_X86_REG_RAX, UC_X86_REG_RBX, UC_X86_REG_RCX, UC_X86_REG_RDX) if mode == arch.X64.mode else
                 (UC_X86_REG_EAX, UC_X86_REG_EBX, UC_X86_REG_ECX, UC_X86_REG_EDX))
    uc.hook_add(UC_HOOK_INSN, _cpuid, registers, 1, 0, UC_X86_INS_CPUID)
    return uc


# What Unicorn's processor answers to CPUID's leaf 1 (EAX, EBX, ECX, EDX), without SSE4.2 (bit 20 of ECX).
CPUID_1 = (0x000306C4, 0x00000800, 0xCED82203 & ~(1 << 20), 0x078BFBFD)


def _cpuid(uc: Uc, registers: Tuple[int, ...]) -> int:
    """CPUID, for a processor without SSE4.2. Returns whether it answered: Unicorn answers the leaves but 1.

    Unicorn 2.1.4's PCMPISTRI and PCMPESTRI find a string only where the whole of it fits in the 16 bytes (case 3 of
    pcmpxstrx in qemu/target/i386/ops_sse.h; QEMU has since put it right). The C runtime's wcsstr and strstr use them
    when the processor has SSE4.2, and miss a word that goes on into the next 16 bytes. Without it they use other code."""
    if uc.reg_read(UC_X86_REG_EAX) != 1:
        return 0
    for register, value in zip(registers, CPUID_1):
        uc.reg_write(register, value)
    return 1


def _fast_unicorn(uc: Uc) -> None:
    """Give this Uc quicker reg_read, reg_write, mem_read, mem_write and ctl_remove_cache. They do what Unicorn's own
    methods do, but call its C library directly. The binding's methods pick a ctypes class for the register and
    wrap each call in several Python layers, which cost several times the work itself. The stubs make millions of
    these calls in one Outlook run. A register with a class of its own (an MSR, GDTR, an x87 or vector register)
    still goes through the binding."""
    import ctypes

    from unicorn import unicorn_const, x86_const
    from unicorn.unicorn_py3.arch.intel import UcIntel
    from unicorn.unicorn_py3.unicorn import uclib

    handle = uc._uch
    special = frozenset(r for rng in (UcIntel.REG_RANGE_MSR, UcIntel.REG_RANGE_MMR, UcIntel.REG_RANGE_FP,
                                      UcIntel.REG_RANGE_XMM, UcIntel.REG_RANGE_YMM, UcIntel.REG_RANGE_ZMM) for r in rng)
    c_u64, byref, char_array = ctypes.c_uint64, ctypes.byref, ctypes.c_char
    c_reg_read, c_reg_write = uclib.uc_reg_read, uclib.uc_reg_write
    c_mem_read, c_mem_write, c_ctl = uclib.uc_mem_read, uclib.uc_mem_write, uclib.uc_ctl
    slow_reg_read, slow_reg_write = uc.reg_read, uc.reg_write
    arrays: Dict[int, type] = {}
    remove_cache = ((unicorn_const.UC_CTL_IO_WRITE << 30) | (2 << 26) | unicorn_const.UC_CTL_TB_REMOVE_CACHE)

    def reg_read(reg_id: int, aux=None):
        if aux is not None or reg_id in special:
            return slow_reg_read(reg_id, aux)
        value = c_u64()
        status = c_reg_read(handle, reg_id, byref(value))
        if status:
            raise UcError(status, reg_id)
        return value.value

    def reg_write(reg_id: int, value) -> None:
        if reg_id in special or not isinstance(value, int):
            return slow_reg_write(reg_id, value)
        status = c_reg_write(handle, reg_id, byref(c_u64(value)))
        if status:
            raise UcError(status, reg_id)

    def mem_read(address: int, size: int) -> bytearray:
        return bytearray(read_bytes(address, size))

    def read_bytes(address: int, size: int) -> bytes:
        kind = arrays.get(size)
        if kind is None:
            kind = arrays[size] = char_array * size
        data = kind()
        status = c_mem_read(handle, address, data, size)
        if status:
            raise UcError(status, address, size)
        return data.raw

    def mem_write(address: int, data: bytes) -> None:
        size = len(data)
        status = c_mem_write(handle, address, data, size)
        if status:
            raise UcError(status, address, size)

    def ctl_remove_cache(lbound: int, ubound: int) -> None:
        status = c_ctl(handle, remove_cache, c_u64(lbound), c_u64(ubound))
        if status:
            raise UcError(status)

    def reader(registers: Tuple[int, ...]) -> Callable[[], List[int]]:
        """A function that reads these 64-bit registers in one call to Unicorn."""
        count = len(registers)
        ids, values = (ctypes.c_int * count)(*registers), (c_u64 * count)()
        at = (ctypes.c_void_p * count)(*[ctypes.addressof(values) + 8 * k for k in range(count)])
        read_batch = uclib.uc_reg_read_batch

        def read() -> List[int]:
            status = read_batch(handle, ids, at, count)
            if status:
                raise UcError(status)
            return values[:]
        return read

    uc.reg_read, uc.reg_write, uc.mem_read, uc.mem_write = reg_read, reg_write, mem_read, mem_write
    uc.frames = [reader((x86_const.UC_X86_REG_RSP, *arch.X64.registers[:count])) for count in range(5)]
    uc.ctl_remove_cache, uc.read_bytes = ctl_remove_cache, read_bytes


def _add_code_hook(uc: Uc, fn: Callable, begin: int, end: int) -> int:
    """uc.hook_add(UC_HOOK_CODE, fn, begin=begin, end=end), with Unicorn calling fn(uc, address, size, None) straight
    from its C callback rather than through the binding's two Python wrappers. As the binding does, an exception fn
    raises stops the run and is raised again by emu_start."""
    import ctypes

    from unicorn.unicorn_py3.unicorn import HOOK_CODE_CFUNC, uc_hook_h, uclib

    def callback(_handle, address, size, _key):
        try:
            fn(uc, address, size, None)
        except BaseException as exc:
            if uc._hook_exception is None:
                uc._hook_exception = exc
            uc.emu_stop()

    pointer = HOOK_CODE_CFUNC(callback)
    handle = uc_hook_h()
    status = uclib.uc_hook_add(uc._uch, ctypes.byref(handle), UC_HOOK_CODE, pointer, ctypes.c_void_p(0),
                               ctypes.c_uint64(begin), ctypes.c_uint64(end))
    if status:
        raise UcError(status)
    uc._callbacks[handle.value] = pointer  # kept alive as long as the hook
    return handle.value


def _bad_memory_callback(uc: Uc, fn: Callable):
    """The C function for hooks of UC_HOOK_MEM_INVALID that calls fn(uc, access, address, size, value, None) and leaves
    the access unhandled, for _hook_bad_memory. As the binding does, an exception fn raises stops the run and is
    raised again by emu_start."""
    from unicorn.unicorn_py3.unicorn import HOOK_MEM_INVALID_CFUNC

    def callback(_handle, access, address, size, value, _key):
        try:
            return bool(fn(uc, access, address, size, value, None))
        except BaseException as exc:
            if uc._hook_exception is None:
                uc._hook_exception = exc
            uc.emu_stop()
            return False

    return HOOK_MEM_INVALID_CFUNC(callback)


def _hook_bad_memory(uc: Uc, begin: int, end: int) -> int:
    """Call the engine's bad_memory for accesses to [begin, end] that can't be made. Returns the hook's handle."""
    import ctypes

    from unicorn.unicorn_py3.unicorn import uc_hook_h, uclib

    handle = uc_hook_h()
    status = uclib.uc_hook_add(uc._uch, ctypes.byref(handle), UC_HOOK_MEM_INVALID, uc.bad_memory, ctypes.c_void_p(0),
                               ctypes.c_uint64(begin), ctypes.c_uint64(end))
    if status:
        raise UcError(status)
    uc._callbacks[handle.value] = uc.bad_memory  # for the binding's hook_del
    return handle.value


def _align(n: int) -> int:
    return (n + PAGE - 1) & ~(PAGE - 1)


def ordinal_name(dll: str, ordinal: int) -> str:
    """The handler name of an import by ordinal: the DLL's name and the number, "COMCTL32#17",
    since the same number means different calls in different DLLs."""
    return f"{dll.upper().rsplit('.', 1)[0]}#{ordinal}"


# A stub's stack frame, its return address and then `n` arguments, by n.
_FRAMES = {n: struct.Struct(f"<{n + 1}I") for n in range(1, 64)}

# Uncounted runs (Emulator.uncounted_over). A large budget runs uncounted, with no block limit, and two other guards
# stand in for it (made when the budget counted instructions, with a hook on every instruction, which cost about a
# third of an Outlook test):
# a call may make at most budget // BLOCKS_PER_STUB_CALL calls to Windows (a runaway that keeps calling
# Windows), and a run that executes the program's code for WATCHDOG_SECONDS without calling Windows is stopped (a
# runaway that doesn't). Either ends the call with EmuError "budget", as running out of blocks does.
# One call to Windows for every 40 instructions of budget, as when the budget counted instructions: a block is about
# five instructions, so 8 blocks. DEFAULT_BUDGET allows 5 million calls, which Outlook 97 needs to refuse a rules
# file whose string count runs past its end (test_a_string_count_from_past_the_end_reads_almost_a_million_strings).
BLOCKS_PER_STUB_CALL = 8
WATCHDOG_SECONDS = 20.0
# A run's wall-clock limit (Emulator.set_deadline): every process's calls to Windows look at the clock once in this
# many calls, so a program that keeps calling Windows stops soon after its time is up.
DEADLINE_CHECK_CALLS = 1024

_watched: Dict[int, "Emulator"] = {}  # emulators in an uncounted run, by id
_watchdog_lock = threading.Lock()
_watchdog_thread: Optional[threading.Thread] = None


def _watchdog() -> None:
    """Stop an uncounted run that has run the program's code, calling no stub and starting no run, for
    WATCHDOG_SECONDS. Unicorn's uc_emu_stop may be called from another thread (its own timeout does so)."""
    seen: Dict[int, Tuple[Tuple[int, int, int], float]] = {}
    while True:
        time.sleep(1.0)
        now = time.monotonic()
        with _watchdog_lock:
            emus = list(_watched.items())
        for key, emu in emus:
            activity = (emu.stub_calls, emu.runs, emu.in_handler)
            last = seen.get(key)
            if last is None or last[0] != activity or emu.in_handler or emu.extra_hooks:
                # Python is running (a stub, or a probe's hook on every instruction): only native code counts.
                seen[key] = (activity, now)
            elif now - last[1] >= WATCHDOG_SECONDS and not emu.watchdog_fired:
                emu.watchdog_fired = True
                try:
                    emu.uc.emu_stop()
                except Exception:
                    pass
        running = {key for key, _ in emus}
        for key in [key for key in seen if key not in running]:
            del seen[key]


def _watch(emu: "Emulator", on: bool) -> None:
    global _watchdog_thread
    with _watchdog_lock:
        if on:
            _watched[id(emu)] = emu
        else:
            _watched.pop(id(emu), None)
        if on and _watchdog_thread is None:
            _watchdog_thread = threading.Thread(target=_watchdog, name="emu-watchdog", daemon=True)
            _watchdog_thread.start()


class EmuError(RuntimeError):
    """The emulated code could not finish."""

    def __init__(self, kind: str, message: str, eip: int):
        super().__init__(f"{kind} at 0x{eip:08X}: {message}")
        self.kind = kind
        self.eip = eip
        self.caller = 0  # where the call that stopped the run came from, when what raised this says


@dataclass
class Redirect:
    """What a stub returns to send execution somewhere other than back to its caller: to `eip`, with ESP
    set to `esp` and any other registers given (by name, "eax"...). Exception dispatch (`seh`) uses it."""

    eip: int
    esp: int
    regs: Optional[Dict[str, int]] = None


@dataclass
class ApiCall:
    __slots__ = ("name", "args", "ret", "caller")  # a log holds many thousands
    name: str
    args: Tuple[int, ...]
    ret: int
    caller: int


def _engine_memory(uc: Uc) -> None:
    """Keep an engine's own memory calls as raw_*, for Emulator.map_memory and the others, and give it a list of the
    code other engines' host-side writes changed (Emulator.drop_code)."""
    uc.raw_mem_map_ptr, uc.raw_mem_unmap, uc.raw_mem_protect = uc.mem_map_ptr, uc.mem_unmap, uc.mem_protect
    uc.stale_code = set()
    uc.runs_inside, uc.dead_hooks = 0, 0  # Emulator._run


class EngineSet:
    """A process's Unicorn engines and what they share. The first engine is the one the process's first thread runs
    on; the others are the workers' (threads.Worker), which run the other threads. Every engine maps the same host
    memory at the same addresses, so a store through one is seen by all, and has the same hooks. A checkpoint leaves
    this as it is (checkpoint.py): it follows the engines' real state, which a checkpoint's restore changes through
    Emulator.map_memory and the other methods that keep it."""

    checkpoint_opaque = True

    def __init__(self, first: Uc) -> None:
        _engine_memory(first)
        self.engines: List[Uc] = [first]
        # Each mapped region's host memory, by its start: [size, permissions, host address, what keeps it alive]
        self.host: Dict[int, list] = {}
        # Each hook added with uc.hook_add, by its handle on the first engine: (the arguments it was added with,
        # {id of each engine: its handle there})
        self.hooks: Dict[int, tuple] = {}
        self.workers: List[object] = []  # idle workers (threads.py)
        self.code_pages = pages.CodePages()
        self.code_pages.install(first)
        self.budgets: List[Budget] = []  # each engine's
        self.counting = True  # whether they have their hooks (Emulator._count_blocks)


class Suspend(Exception):
    """Raised by a stub to suspend the thread calling it until the scheduler resumes it (threads.py)."""


_NO_HANDLER = (None, None)


class Emulator:
    def __init__(self, exe_path: Optional[str] = None, data: Optional[bytes] = None):
        # Imported here because these modules import this one. Each registers its own handlers, and no two register the
        # same name (winapi.HANDLERS refuses a second), so the order doesn't matter.
        from . import gdi32, msvcrt, other, propsheet, registry, seh, system, user32, winapi  # noqa: F401
        from . import filesystem  # noqa: F401
        from . import oleaut, typelib, ole32, comctl32, shell32, richedit, vbscript  # noqa: F401  (OLE Automation, storage, common controls, the shell, stand-ins for Office's own DLLs)
        from . import threads, kernel, security, processes, network, rpcrt4  # noqa: F401  (threads, waits, INI files, locale, NT security, processes, sockets, RPC)
        from . import mapistore, mapisys, mapisvc, mapiutil, outlrpc  # noqa: F401  (MAPI: stores, profiles, services, utilities, monikers)
        from . import msi  # noqa: F401  (Windows Installer's lookups of installed files)
        from . import directx  # noqa: F401  (Windows 7's Direct2D and DirectWrite, which Office 2013 loads)
        from . import gdiplus  # noqa: F401  (GDI+ 1.1, which Office 2013 starts)
        from . import mpr  # noqa: F401  (Windows 95's password cache)
        from . import version  # noqa: F401  (VERSION.DLL: files' version resources)
        from . import setupapi  # noqa: F401  (SETUPAPI.DLL's INF files)
        from . import shlwapi  # noqa: F401  (SHLWAPI.DLL, which Internet Explorer 4.0 installs: path functions)
        from . import winmm  # noqa: F401  (WINMM.DLL: RIFF files in memory and wave devices)
        from . import imm32  # noqa: F401  (IMM32.DLL: the Input Method Manager, with no IME)
        from . import seh64, win64  # exceptions, and what else differs on a 64-bit machine
        from . import actctx  # noqa: F401  (activation contexts, for side-by-side DLLs)
        from . import mlang  # noqa: F401  (MLang, for 64-bit machines)
        from . import crypt  # noqa: F401  (ADVAPI32.DLL's CryptoAPI hashes)
        from . import officexp  # noqa: F401  (calls that Office XP makes and earlier versions don't)
        from . import urlmon  # noqa: F401  (URLMON.DLL and WININET.DLL, Internet Explorer's)
        from . import winhttp  # noqa: F401  (WINHTTP.DLL, with no network)
        from . import winrt  # noqa: F401  (COMBASE.DLL: the Windows Runtime)

        if data is None:
            data = host_file(exe_path or binary.path("ORGCHART.EXE"))
        # At its own base: get_memory_mapped_image(ImageBase=...) would apply every relocation to move it nowhere.
        self.base = _headers(data)[0]
        if self.base > arch.LOW:
            self.base = PROGRAM_64
            self.pe, self.image, strings = _image(data, self.base)
        else:
            self.pe, self.image, strings = _image(data)
        self.arch = arch.of(self.pe.FILE_HEADER.Machine)
        self.pointer_size = self.arch.pointer
        self.is_dll = bool(self.pe.FILE_HEADER.Characteristics & 0x2000)
        image_end = self.base + _align(self.pe.OPTIONAL_HEADER.SizeOfImage)
        overlaps = self.base < STACK_BASE + STACK_SIZE and STACK_BASE < image_end
        self.stack_base = STACK_BASE_LOW if overlaps else STACK_BASE
        self.uc = new_engine(self.arch.mode)
        _fast_unicorn(self.uc)
        # The process's Unicorn engines: this one, which the first thread runs on, then those of the workers that run
        # the other threads (threads.py). Every engine maps the same host memory (map_memory) and has the same hooks.
        self.engine_set = EngineSet(self.uc)
        # Added before any code is translated, so every block counts.
        self._counter = Budget(self.uc, BUDGET_RANGES)
        self.engine_set.budgets.append(self._counter)
        self._calls = 0  # call() and resume() running, outermost first
        self.good_ranges: List[Tuple[int, int]] = []  # as at GOOD_RANGES (note_good)
        self._map_image()
        self.map_memory(self.stack_base, STACK_SIZE)
        self.map_memory(HEAP_BASE, HEAP_SIZE)
        self.map_memory(STUB_BASE, STUB_SIZE)
        self.map_memory(ROUTINE_BASE, ROUTINE_SIZE)
        self._init_teb()

        # How much of a region a snapshot or checkpoint saves, by the region's start: the end of what it holds
        # (saved_end). The routines up to their top: a restore puts back which routine is at which address and the
        # top, and a run after an earlier restore may have built other routines at the same addresses since.
        self.region_ends: Dict[int, Callable[[], int]] = {ROUTINE_BASE: lambda: self._routine_top}
        # The small blocks and the heap's top are in the machine's memory (smallblocks.py), and heap_sizes reads both
        # them and large_sizes.
        self.heap_far: Dict[int, int] = {}
        self.large_sizes: Dict[int, int] = {}
        self.small_blocks = smallblocks.SmallBlocks(self, HEAP_BASE, HEAP_SIZE)
        # What a new block's bytes are when Windows doesn't say: zeros, or this byte (new_memory).
        self._new_memory: Optional[int] = None
        if os.environ.get("WINDOWSHARNESS_NEW_MEMORY"):
            self.new_memory = int(os.environ["WINDOWSHARNESS_NEW_MEMORY"], 0)
        self.heap_sizes = smallblocks.Sizes(self)
        self.heap_top = HEAP_BASE
        self.heap_end = HEAP_BASE + HEAP_SIZE
        self.heap_segment = HEAP_BASE  # where the segment heap_top is in starts (_new_heap_segment)
        # What VirtualAlloc mapped at an address the program asked for: its size, by where it starts.
        self.reservations: Dict[int, int] = {}
        self.heap_full: List[Tuple[int, int, int]] = []  # earlier segments: (start, the top they were left at, end)
        # every range the heap has mapped, (start, end), in this run or one a restore undid (which stays mapped)
        self.heap_mappings: List[Tuple[int, int]] = [(HEAP_BASE, HEAP_BASE + HEAP_SIZE)]
        self.heap_capacity: Dict[int, int] = {}  # each live block's room, its size rounded up to 16 (alloc)
        self.heap_free: Dict[int, List[int]] = {}  # freed blocks by their room, most recently freed last (free)
        self.strings = dict(strings)
        self.api_log: List[ApiCall] = []
        self.log_apis = True
        self.messages: List[str] = []  # text of every MessageBoxA
        self.files: Dict[str, bytearray] = Files()  # virtual file system, keyed by upper-case path
        self.handles: Dict[int, List] = {}  # handle -> [path, position]
        self.last_error = 0
        self.command_line = winapi.EXE_PATH
        # What GetModuleFileNameA reports for the program, and the names GetModuleHandleA knows it by.
        self.module_path = winapi.EXE_PATH
        self.module_names = ("ORGCHART", "MSOCHT32")
        self.events: List[tuple] = []  # dialogs and other things a run did that a test may check
        self.gdi_log: List[tuple] = []  # every drawing call, in order
        self.state: Dict[str, object] = {}  # Python-side state of the stub modules
        # Unicorn hooks can't see memory a Python stub reads. Each function here
        # is called as fn((import name, caller), address, size) when one does.
        self.stub_readers: List[Callable] = []
        self.in_stub: Optional[Tuple[str, int]] = None
        # Likewise for writes, and for copies a stub makes (lstrcpyA, GlobalReAlloc):
        # fn((import name, caller), address, size) and fn((name, caller), src, dst, size).
        self.stub_writers: List[Callable] = []
        self.copy_observers: List[Callable] = []
        # Told of every call to a stub before it runs: fn(name, args, caller, esp).
        self.call_observers: List[Callable] = []
        self.handlers = dict(winapi.HANDLERS)
        if self.arch.bits == 64:
            self.handlers.update(win64.HANDLERS)
        self.win64_handlers, self.signed_results = win64.HANDLERS, win64.SIGNED_RESULTS
        self.whole_arguments = win64.WHOLE_ARGUMENTS
        # A collections.Counter here counts the arguments whose high half a stand-in isn't given: {(name, number of the
        # argument from 1, its value): calls}. One that is a 64-bit parameter belongs in win64.WHOLE_ARGUMENTS.
        self.cut_arguments = None
        # {DLL name: the imports (names or ordinals) that may link to the real DLL once it is loaded}: a DLL named here
        # supplies only those, and the program's other imports from it keep their stand-ins (_may_link).
        self.link_only: Dict[str, set] = {}
        # The stubs a program has asked to write to, with the return each held then (writable_stubs).
        self.writable_slots: Dict[int, bytes] = {}
        self.jump_room: Dict[int, int] = {}  # {an address in the room for a jump: its stub} (PATCHED_BY_PROGRAMS)
        self.slot_pops: Dict[int, int] = {}  # what each stub slot's RET pops (_write_slot)
        self.jumps: List[Tuple[int, int, int]] = []  # looked_up's: where each is, its pointer, and the stub
        self.entry_stubs: Dict[str, int] = {}  # the functions that start with an instruction, by name (entry_stub)
        self.entries: set = set()  # the addresses of their instructions, which aren't stubs
        # Each import bound to a stub: [(address of its pointer, slot)] by name, for route_fast.
        self.iat: Dict[str, List[Tuple[int, int]]] = {}
        # Imports answered by x86 code while nothing observes the stubs (add_routine, route_fast): the handler the
        # routine stands in for and what builds it, by import name; the routine of each slot; and the target each
        # import's pointer was given. `fast_routines` off sends every call to its Python handler.
        self.fast_routes: Dict[str, Tuple[Callable, Callable[[int, int], bytes]]] = {}
        self.fast_routines = True
        self._routines: Dict[int, int] = {}
        self._routine_top = ROUTINE_BASE
        self._routed: Optional[Dict[int, int]] = None
        self._routed_for: Optional[tuple] = None  # what route_fast last routed for

        self.imports: Dict[int, Tuple[str, str]] = {}
        # Other DLLs mapped beside the program (load_module), by base: the program's own resources and
        # exports are emu.pe's, and a handle that is one of these bases picks that DLL's instead.
        self.modules: Dict[int, "Module"] = {}
        # For probing a program: an unknown C runtime call returns 0 and is recorded, instead of ending the run.
        self.lenient_cdecl = False
        self._bind_imports()
        self.map_memory(COM_BASE, COM_SIZE * self.pointer_size // 4)
        self.com_top = COM_BASE
        self.com_objects: Dict[str, int] = {}
        from . import other

        other.make_com_objects(self)
        (seh64 if self.arch.bits == 64 else seh).install(self)
        winapi.install(self)
        from . import tls

        tls.module_loaded(self, self.base, self.pe)  # the program's own __declspec(thread) data, if it has any

        self._error: Optional[EmuError] = None
        # Off: a bad memory access ends the run (EmuError "bad-memory"). On: it raises an access violation
        # (0xC0000005) through the program's exception handlers, as on Windows (seh.raise_fault).
        self.hardware_exceptions = False
        self._fault = None
        self.depth = 0
        self._yielded = False
        self.resumed_thread = None
        self.stop_leaked = False  # a thread run inside a stub has stopped Unicorn (see run)
        self._budget = DEFAULT_BUDGET
        self.runs = 0  # emulator runs started, so _on_stub can tell whether code ran inside a stub
        # A run whose budget is at least this runs uncounted (see BLOCKS_PER_STUB_CALL); None counts every run.
        self.uncounted_over: Optional[int] = None
        self.keeps_count = False  # the block hooks were put back once, and stay (_count_blocks)
        self.stub_calls = 0
        self.stub_limit = 1 << 62  # stub_calls at which the current uncounted call has used up its budget
        self.deadline: Optional[Tuple[float, str]] = None  # set_deadline's (time.monotonic() limit, what it limits)
        self.in_handler = 0  # a stub's Python is running (not the program's code), for the watchdog
        self.watchdog_fired = False
        self.interrupted = False  # every run is to end: the host script was interrupted (threads._stop_running)
        self.extra_hooks = False  # someone else hooked Unicorn (a probe): Python runs between stubs
        self._watching = 0
        # Each hook's callback and data, by handle: Unicorn holds them only in C, where a checkpoint (checkpoint.py)
        # can't see the Python state they keep.
        self.hook_callbacks: Dict[int, tuple] = {}
        # Unicorn decides which hooks an instruction calls when it translates it, and its translations outlive a
        # restore, which leaves the pages that didn't change as they are. So a hook added after the code it watches
        # has run once would never be called: adding one drops the translations it covers (a small range, at once,
        # even inside a running call, where a probe adds one from another hook) or sets hooks_changed, and the next
        # outermost call or restore drops them all (_drop_stale_code). A removed hook needs nothing: Unicorn skips it
        # in code translated while it existed.
        self.hooks_changed = True

        self._engine_hooks(self.uc)

    # ----- setup -------------------------------------------------------

    def _map_image(self) -> None:
        self._map_program(self.base, _align(self.pe.OPTIONAL_HEADER.SizeOfImage), self.image)

    def _map_program(self, base: int, size: int, image) -> None:
        """Map a program's or DLL's image: straight from its file, if it has one (images.py), or a copy of it."""
        mapping = None if isinstance(image, bytes) else image.private(size)
        if mapping is not None:
            self.map_memory(base, size, host=mapping.address, keep=mapping)
        else:
            self.map_memory(base, size)
            self.uc.mem_write(base, image[:size])

    def _init_teb(self) -> None:
        a = self.arch
        self.map_memory(TEB_BASE, PAGE * a.teb_pages)
        teb = bytearray(PAGE * a.teb_pages)

        def pointer(block: bytearray, offset: int, value: int) -> None:
            block[offset:offset + a.pointer] = a.pack(value)

        if a.bits == 32:
            pointer(teb, 0x00, 0xFFFFFFFF)  # no SEH frame yet; 64-bit code keeps no chain of them
        pointer(teb, a.stack_base, self.stack_base + STACK_SIZE)  # stack top
        pointer(teb, a.stack_limit, self.stack_base)
        pointer(teb, a.teb_self, TEB_BASE)
        pointer(teb, a.thread_id, MAIN_THREAD_ID)  # ClientId.UniqueThread: the first thread's ID
        pointer(teb, a.peb, PEB_BASE)
        self.uc.mem_write(TEB_BASE, bytes(teb))
        # The PEB, with the fields that programs read themselves rather than through a call: the image's base, the
        # process heap, one processor, no debugger and no global flags, and Windows NT 4.0's version, as GetVersionEx
        # gives it until winapi.report_windows reports another. Of the process's parameters it has the flags, which
        # the Universal C Runtime reads when a thread starts: bit 0 says that the block's pointers are addresses, and
        # bit 31, that the process is a secure one, is clear. The names in them are empty: programs ask for those.
        from .winapi import process_heap

        self.map_memory(PEB_BASE, PAGE)
        peb = bytearray(PAGE)
        pointer(peb, a.peb_image, self.base)  # ImageBaseAddress
        pointer(peb, a.peb_heap, process_heap(self))  # ProcessHeap
        struct.pack_into("<I", peb, a.peb_processors, 1)  # NumberOfProcessors
        pointer(peb, a.peb_parameters, PEB_BASE + PROCESS_PARAMETERS)
        struct.pack_into("<3I", peb, PROCESS_PARAMETERS, PAGE - PROCESS_PARAMETERS, PAGE - PROCESS_PARAMETERS, 1)
        # OS version 4.0.1381, Service Pack 6, NT
        struct.pack_into("<IIHHI", peb, a.peb_version, 4, 0, 1381, 0x0600, 2)
        self.uc.mem_write(PEB_BASE, bytes(peb))
        # The process heap's handle is an address in the process, as Wine's is (ntdll's RtlCreateHeap returns its
        # HEAP structure's address), so a program that reads through it as a pointer reads memory rather than
        # faulting. Wine's structure starts with fields it zeroes; nothing here keeps the heap's own data there.
        self.map_memory(process_heap(self), PAGE)
        if a.bits == 64:
            self.uc.reg_write(UC_X86_REG_GS_BASE, TEB_BASE)  # GS's base is a register of its own
            return

        # In 32-bit mode FS can only get a base through a descriptor, so set
        # up a GDT whose entry 1 is a ring-3 data segment over the TEB.
        def descriptor(base: int, limit: int, access: int) -> bytes:
            flags = 0xC  # 4 KB granularity, 32-bit
            return struct.pack(
                "<HHBBBB",
                limit & 0xFFFF,
                base & 0xFFFF,
                (base >> 16) & 0xFF,
                access,
                (flags << 4) | ((limit >> 16) & 0xF),
                (base >> 24) & 0xFF,
            )

        self.map_memory(GDT_BASE, PAGE)
        gdt = (
            bytes(8)
            + descriptor(TEB_BASE, 0, 0xF2)  # 1: FS, data, ring 3
            + descriptor(0, 0xFFFFF, 0x9A)  # 2: flat code, ring 0
            + descriptor(0, 0xFFFFF, 0x92)  # 3: flat data, ring 0
        )
        self.uc.mem_write(GDT_BASE, gdt)
        self.uc.reg_write(UC_X86_REG_GDTR, (0, GDT_BASE, len(gdt) - 1, 0))
        self.uc.reg_write(UC_X86_REG_CS, 2 << 3)
        for reg in (UC_X86_REG_SS, UC_X86_REG_DS, UC_X86_REG_ES, UC_X86_REG_GS):
            self.uc.reg_write(reg, 3 << 3)
        self.uc.reg_write(UC_X86_REG_FS, (1 << 3) | 3)

    # ----- engines, memory and hooks ------------------------------------------------------------------------------

    def _engine_hooks(self, uc: Uc) -> None:
        """Give an engine of this process the stub hook and the bad-memory hook, and every hook added so far with
        uc.hook_add. From then on its hook_add and hook_del add and remove a hook on every engine, and its mem_map,
        mem_map_ptr, mem_unmap and mem_protect change every engine's memory (map_memory and the others)."""
        _add_code_hook(uc, self._on_stub, STUB_BASE, STUB_BASE + STUB_SIZE - 1)
        uc.raw_hook_add, uc.raw_hook_del = uc.hook_add, uc.hook_del
        uc.bad_memory, uc.bad_memory_hooks = _bad_memory_callback(uc, self._on_bad_memory), {}
        self._watch_bad_memory([uc])
        for args, kwargs, handles in self.engine_set.hooks.values():
            handles[id(uc)] = uc.raw_hook_add(*args, **kwargs)
        uc.hook_add, uc.hook_del = self._hook_add, self._hook_del
        uc.mem_map = lambda address, size, perms=UC_PROT_ALL: self.map_memory(address, size, perms)
        uc.mem_map_ptr = lambda address, size, perms, ptr: self.map_memory(address, size, perms, ptr)
        uc.mem_unmap, uc.mem_protect = self.unmap_memory, self.protect_memory

    def _hook_add(self, htype, callback, user_data=None, begin=1, end=0, *rest, **kwargs) -> int:
        """uc.hook_add, on every engine of the process. Returns the hook's handle on the first engine."""
        if begin > end or end - begin > 0x1000:
            self.extra_hooks = True  # a hook over much of memory: Python may run between stubs
        args = (htype, callback, user_data, begin, end) + rest
        engines = self.engine_set.engines
        handles = {id(e): e.raw_hook_add(*args, **kwargs) for e in engines}
        handle = handles[id(engines[0])]
        self.engine_set.hooks[handle] = (args, kwargs, handles)
        self.hook_callbacks[handle] = (callback, user_data)
        if htype & (UC_HOOK_MEM_READ | UC_HOOK_MEM_WRITE):
            for e in engines:  # the pages already written to have quick entries, whose stores call no hook
                pages.forget(e)
        if begin <= end and end - begin <= 0x100000:
            for e in engines:
                e.ctl_remove_cache(begin, end + 1)
        else:
            self.hooks_changed = True
        return handle

    def _hook_del(self, handle: int) -> None:
        record = self.engine_set.hooks.pop(handle, None)
        self.hook_callbacks.pop(handle, None)
        if record is None:
            self.engine_set.engines[0].raw_hook_del(handle)
            return
        for e in self.engine_set.engines:
            own = record[2].get(id(e))
            if own is not None:
                e.raw_hook_del(own)

    def map_memory(self, begin: int, size: int, perms: int = UC_PROT_ALL, host: Optional[int] = None,
                   keep: object = None) -> None:
        """Map [begin, begin + size) on every engine of the process, onto host memory at `host` (kept alive by
        `keep`), or onto new zeroed host memory."""
        if host is None:
            # Private, so a forked child gets its own copy, as it does of the rest of the process. An anonymous mmap
            # is shared by default, which would let a child's writes reach the parent and its other children.
            keep = mmap.mmap(-1, size, flags=mmap.MAP_PRIVATE)
            host = ctypes.addressof(ctypes.c_char.from_buffer(keep))
        for e in self.engine_set.engines:
            e.raw_mem_map_ptr(begin, size, perms, host)
        self.engine_set.host[begin] = [size, perms, host, keep]
        self._watch_bad_memory()

    def regions(self) -> Iterator[Tuple[int, int, int]]:
        """The mapped regions as uc.mem_regions() gives them (first address, last address, permissions), in no order.
        Nothing is asked of Unicorn, which takes nine times as long."""
        for begin, (size, perms, _, _) in self.engine_set.host.items():
            yield begin, begin + size - 1, perms

    def note_good(self, address: int) -> None:
        """Let IsBadReadPtr's routine know the mapped region an address is in, in place of the one noted longest ago."""
        for begin, end, _ in self.regions():
            if begin <= address <= end:
                self.good_ranges[:] = [(begin, end + 1), *self.good_ranges[:GOOD_COUNT - 1]]
                self.uc.mem_write(GOOD_RANGES, b"".join(struct.pack("<2I", *r) for r in self.good_ranges))
                return

    def _split_at(self, at: int) -> None:
        """Make `at` the start of a region, if a region has it inside: the two parts keep the same host memory."""
        host = self.engine_set.host
        for start, (size, perms, address, keep) in list(host.items()):
            if start < at < start + size:
                for e in self.engine_set.engines:
                    e.raw_mem_unmap(start, size)
                del host[start]
                self.map_memory(start, at - start, perms, address, keep)
                self.map_memory(at, start + size - at, perms, address + at - start, keep)
                return

    def unmap_memory(self, begin: int, size: int) -> None:
        """Unmap [begin, begin + size) on every engine; a region it cuts keeps its other part."""
        self.good_ranges.clear()
        self.uc.mem_write(GOOD_RANGES, bytes(8 * GOOD_COUNT))
        self._split_at(begin)
        self._split_at(begin + size)
        host = self.engine_set.host
        for start in sorted(k for k in host if begin <= k < begin + size):
            for e in self.engine_set.engines:
                e.raw_mem_unmap(start, host[start][0])
            del host[start]
        self._watch_bad_memory()

    def _watch_bad_memory(self, engines: Optional[List[Uc]] = None) -> None:
        """Keep each engine's bad-memory hooks on the addresses where an access can fail: those with no memory, and
        those whose region doesn't allow everything. Unicorn takes a page with such a hook for one whose every store
        must be looked at, so one hook on all of memory would make every store slow (pages.py)."""
        wanted, at = set(), 0
        host = self.engine_set.host
        for start in sorted(host):
            size, perms = host[start][:2]
            if perms & UC_PROT_ALL == UC_PROT_ALL:
                if start > at:
                    wanted.add((at, start - 1))
                at = start + size
        wanted.add((at, (1 << 64) - 1))
        for e in engines or self.engine_set.engines:
            hooks = e.__dict__.get("bad_memory_hooks")
            if hooks is None:
                continue  # an engine being made, before its hooks
            for span in wanted - hooks.keys():
                hooks[span] = _hook_bad_memory(e, *span)
            for span in hooks.keys() - wanted:
                e.raw_hook_del(hooks.pop(span))
                e.dead_hooks += 1

    def protect_memory(self, begin: int, size: int, perms: int) -> None:
        self._split_at(begin)
        self._split_at(begin + size)
        host = self.engine_set.host
        for start in sorted(k for k in host if begin <= k < begin + size):
            for e in self.engine_set.engines:
                e.raw_mem_protect(start, host[start][0], perms)
            host[start][1] = perms
        self._watch_bad_memory()

    def drop_code(self, begin: int, end: int) -> None:
        """Drop the translations of the code in [begin, end), which a host-side write has changed: now on the engine
        that is running, and on the process's other engines before they next run (sync_code), by page: the same
        pages are written over and over (stacks, heap blocks), and each is then dropped once."""
        engines = self.engine_set.engines
        if not self.engine_set.code_pages.any(begin, end):
            return  # nothing has run there on any engine
        self.uc.ctl_remove_cache(begin, end)
        if len(engines) > 1:
            first, last = begin >> 12, (end - 1) >> 12
            for e in engines:
                if e is not self.uc:
                    if first == last:
                        e.stale_code.add(first)
                    else:
                        e.stale_code.update(range(first, last + 1))

    def flush_code(self) -> None:
        """Drop every translation on every engine of the process."""
        for e in self.engine_set.engines:
            e.ctl_flush_tb()
            e.stale_code.clear()

    @staticmethod
    def sync_code(uc: Uc) -> None:
        """Drop what other engines' host-side writes changed (drop_code) from an engine that is about to run."""
        stale = uc.stale_code
        if stale:
            if len(stale) > STALE_CODE_LIMIT:
                uc.ctl_flush_tb()
            else:
                for page in stale:
                    uc.ctl_remove_cache(page * PAGE, page * PAGE + PAGE)
            stale.clear()

    def worker_engine(self, code_buffer: Optional[int] = None) -> Tuple[Uc, "Budget"]:
        """A new engine for a worker (threads.Worker): the process's memory and hooks, the first engine's registers
        (its segments and FPU settings), and a block budget of its own."""
        uc = new_engine(self.arch.mode, code_buffer)
        _fast_unicorn(uc)
        _engine_memory(uc)
        self.engine_set.code_pages.install(uc)
        for start, (size, perms, host, _) in sorted(self.engine_set.host.items()):
            uc.raw_mem_map_ptr(start, size, perms, host)
        counter = Budget(uc, BUDGET_RANGES, attached=self.engine_set.counting)
        self.engine_set.budgets.append(counter)
        self._engine_hooks(uc)
        uc.context_restore(self.engine_set.engines[0].context_save())
        self.engine_set.engines.append(uc)
        return uc, counter

    def renew_engines(self, code_buffer: Optional[int] = None) -> bool:
        """Between calls, put one new engine in place of the process's engines, and end its idle workers. An engine
        keeps the code it has translated until its buffer is full, and a program's start-up leaves tens of megabytes
        of it on each engine, most of it for code that never runs again and all of it copied by every fork
        (forks.py). The new engine translates what runs from here on, in a buffer of `code_buffer` bytes, or CODE_BUFFER.
        A checkpoint made before this can't be restored, since it holds the old engine's hooks. Returns False, with
        nothing changed, while a run is going on, a thread is parked inside a callback, or something has added a hook of
        its own."""
        from . import threads

        engines = self.engine_set
        if self.depth or self._calls or engines.hooks or threads.parked(self) or (
                len(engines.workers) != len(engines.engines) - 1):
            return False
        self.uc, self._counter = self.worker_engine(code_buffer)
        engines.workers.clear()
        engines.engines[:], engines.budgets[:] = [self.uc], [self._counter]
        engines.code_pages.clear()
        gc.collect()  # an engine and its hooks refer to each other
        return True

    def _count_blocks(self, wanted: bool) -> bool:
        """For an outermost call that is about to run: take the block hooks off for an uncounted run, or put them back
        for a counted one. Once put back they stay, so an emulator that makes both kinds of call doesn't drop its
        translations at each change; and they stay once there are workers, whose engines may hold a parked thread.
        Returns whether blocks are counted."""
        engines = self.engine_set
        if wanted and not engines.counting:
            for budget in engines.budgets:
                budget.attach()
            engines.counting = self.keeps_count = True
        elif not wanted and engines.counting and not self.keeps_count and len(engines.engines) == 1:
            engines.budgets[0].detach()
            engines.counting = False
        return engines.counting

    def run_state(self) -> tuple:
        """The attributes of the run on this host stack (RUN_STATE), to put back with set_run_state."""
        d = self.__dict__
        return tuple(d[name] for name in RUN_STATE)

    def set_run_state(self, values: tuple) -> None:
        d = self.__dict__
        uc = d["uc"]
        d.update(zip(RUN_STATE, values))
        if d["uc"] is not uc:
            self.sync_code(d["uc"])
        _watch(self, d["_watching"] > 0)

    def add_stub(self, dll: str, name: str, fn: Callable, nargs: Optional[int]) -> int:
        """A new stub address, for code the program calls through a pointer (COM methods)."""
        if self.arch.entry and name in HOOKED_BY_PROGRAMS:
            self.handlers[name] = (fn, nargs)
            return self.entry_stub(dll, name)
        slot = self.next_slot
        if slot >= RETURN_FLOOR:
            raise MemoryError("no stub slots left")
        self.next_slot += self._stub_size(slot, name)
        self.imports[slot] = (dll, name)
        self.handlers[name] = (fn, nargs)
        self._write_slot(slot, nargs)
        return slot

    def _stub_size(self, slot: int, name) -> int:
        """How many bytes the stub at `slot` takes: four, or room for a jump in a function programs write one over."""
        if name not in PATCHED_BY_PROGRAMS:
            return 4
        self.jump_room.update({address: slot for address in range(slot, slot + self.arch.jump)})
        return self.arch.jump

    def entry_stub(self, dll: str, name: str) -> int:
        """The address of a function in HOOKED_BY_PROGRAMS on a machine whose functions start with an instruction:
        that instruction (Arch.entry), then the function's stub."""
        if name not in self.entry_stubs:
            address, slot = self.next_slot, self.next_slot + len(self.arch.entry)
            if slot >= RETURN_FLOOR:
                raise MemoryError("no stub slots left")
            self.next_slot = slot + 4
            self.entry_stubs[name] = address
            self.entries.update(range(address, slot))
            self.uc.mem_write(address, self.arch.entry)
            self.drop_code(address, slot)
            self.imports[slot] = (dll, name)
            self._write_slot(slot, self.handlers.get(name, (None, None))[1])
        return self.entry_stubs[name]

    def import_slot(self, dll: str, name: str) -> int:
        """A stub address for a function the DLL exports but the emulator doesn't stand in for, as an import slot
        is: calling it stops with unhandled-import, naming it, unless a handler for it has been added since."""
        if self.arch.entry and name in HOOKED_BY_PROGRAMS:
            return self.entry_stub(dll, name)
        slot = self.next_slot
        if slot >= RETURN_FLOOR:
            raise MemoryError("no stub slots left")
        self.next_slot += 4
        self.imports[slot] = (dll, name)
        return slot

    def _bind_imports(self, pe: Optional[pefile.PE] = None) -> None:
        from . import winapi

        slot = getattr(self, "next_slot", STUB_BASE)
        for dll in getattr(pe or self.pe, "DIRECTORY_ENTRY_IMPORT", []):
            dll_name = dll.dll.decode()
            loaded = self.module_named(dll_name) if hasattr(self, "modules") else None
            for imp in dll.imports:
                address = imp.address
                # A DLL already mapped beside the program (load_module) is linked to as Windows' loader does: its
                # export's address goes in the import slot. Anything it doesn't export stays a stub.
                key = imp.name.decode() if imp.name else imp.ordinal
                target = loaded and self._may_link(dll_name, key) and loaded.exports.get(key)
                if target:
                    self.uc.mem_write(address, self.arch.pack(target))
                    continue
                name = imp.name.decode() if imp.name else winapi.ordinal_handler_name(self.handlers, dll_name,
                                                                                         imp.ordinal)
                if name in winapi.DATA:
                    self.uc.mem_write(address, self.arch.pack(self.data_import(name)))
                    continue
                if name not in self.handlers:  # a stand-in DLL's function, as GetProcAddress gives it
                    stand_in = winapi.FAKE_MODULES.get(winapi._module_key(dll_name), {}).get(name)
                    if stand_in is not None:
                        self.handlers[name] = stand_in
                if self.arch.entry and name in HOOKED_BY_PROGRAMS and name in self.handlers:
                    self.next_slot = slot
                    self.uc.mem_write(address, self.arch.pack(self.entry_stub(dll_name, name)))
                    self.__dict__.setdefault("stub_imports", []).append(
                        (address, dll_name, imp.name.decode() if imp.name else imp.ordinal))
                    slot = self.next_slot
                    continue
                self.imports[slot] = (dll_name, name)
                self.uc.mem_write(address, self.arch.pack(slot))
                self.iat.setdefault(name, []).append((address, slot))
                if name in self.handlers:
                    self._write_slot(slot, self.handlers[name][1])
                # Remembered, so a DLL loaded later can still be linked to (_link_to).
                self.__dict__.setdefault("stub_imports", []).append(
                    (address, dll_name, imp.name.decode() if imp.name else imp.ordinal))
                slot += self._stub_size(slot, name)
        assert slot < RETURN_FLOOR
        self.next_slot = slot

    def _write_slot(self, slot: int, nargs: Optional[int]) -> None:
        """Put the return a stub makes in its slot: RET n, popping the arguments of a stdcall stub (`nargs` of them),
        or RET for a cdecl one (None), which leaves them to the caller. _on_stub sets EAX and lets it run, rather than
        setting ESP and EIP from Python, which costs Unicorn a restart of its run loop. slot_pops says what each
        slot pops, so a handler replaced by one with a different count goes back to setting them."""
        self.slot_pops[slot] = self.arch.popped(nargs)
        self.uc.mem_write(slot, self.arch.slot(nargs))
        self.drop_code(slot, slot + 4)

    def writable_stubs(self, begin: int, end: int) -> None:
        """A program has made [begin, end) writable. A stub in it that the program then writes over, as one that
        patches a Windows function does, runs the program's code rather than the function (_on_stub)."""
        for slot in range(max(begin & ~3, STUB_BASE), min(end, RETURN_FLOOR), 4):
            if slot in self.slot_pops:
                self.writable_slots.setdefault(slot, bytes(self.uc.mem_read(slot, 4)))

    def _rewrite_slots(self) -> None:
        """Write every slot's return again, and every jump of looked_up's, after memory is restored from a snapshot
        taken before some existed."""
        for jump in self.jumps:
            self._write_jump(*jump)
        page = bytearray(self.uc.read_bytes(STUB_BASE, STUB_SIZE))
        for slot, pop in self.slot_pops.items():
            at = slot - STUB_BASE
            page[at:at + 4] = self.arch.slot(pop // 4)
        for address in self.entry_stubs.values():
            at, size = address - STUB_BASE, len(self.arch.entry)
            if not any(page[at:at + size]):  # not one the snapshot holds, which may have a program's jump in it
                page[at:at + size] = self.arch.entry
        self._restore_region(STUB_BASE, bytes(page))

    def native(self, key: str, code: bytes) -> int:
        """The address of a piece of x86 machine code, written once per emulator. For library functions whose
        work is the processor's own (the C runtime's _ftol, a double returned on the x87 stack), so they run as
        they do on Windows rather than being imitated in Python."""
        table = self.__dict__.setdefault("native_code", {})
        if key not in table:
            table[key] = self.alloc_bytes(code)
        return table[key]

    def add_routine(self, name: str, handler: Callable, build: Callable[[int, int], bytes]) -> None:
        """Answer calls to the import `name` with x86 code instead of a Python callback, for calls frequent enough
        that the callback is most of their cost. `build(address, slot)` gives the routine's code at `address` for
        the import bound to `slot`; it must return exactly what `handler` would, leave every other register, the
        flags and the stack as they were, and jump to `slot` (the Python handler) for any call it doesn't answer.
        An import's pointer leads to its routine only while its handler is `handler`, nothing observes the stubs and
        no second thread exists, unless the threads' slices run uncounted (route_fast): the routine's calls reach
        neither the observers nor api_log, and a counted slice counts instructions."""
        self.fast_routes[name] = (handler, build)

    def route_fast(self) -> None:
        """Point each import with an x86 routine (add_routine) at the routine, or at its slot while anything observes
        the stubs, a thread other than the first exists in an emulator whose slices are counted, its handler was
        replaced, or `fast_routines` is off. Done as each outermost call starts, when a thread is made, and when a
        running program loads a DLL or looks a function up."""
        from .threads import SLICE

        threads = self.__dict__.get("_threads")
        # A routine runs outside a counted slice's instruction count; an uncounted emulator's slices count nothing.
        counted_slices = self.uncounted_over is None or SLICE < self.uncounted_over
        fast = (self.fast_routines and not (self.call_observers or self.stub_readers or self.stub_writers
                                            or self.copy_observers)
                and (threads is None or len(threads["threads"]) <= 1 or not counted_slices))
        # Most calls start with nothing changed since the last one: the same handlers, and the same import lists at the
        # same lengths.
        names = list(self.fast_routes)
        imports = list(map(self.iat.get, names, itertools.repeat(())))
        routed_for = (fast, names, list(map(self.handlers.get, names)), imports, list(map(len, imports)))
        if self._routed is not None and self._routed_for == routed_for:
            return
        routed = self._routed if self._routed is not None else {}
        for name, (handler, build) in self.fast_routes.items():
            on = fast and self.handlers.get(name, (None,))[0] is handler
            for pointer, slot in self.iat.get(name, ()):
                target = slot
                if on:
                    target = self._routines.get(slot) or self._build_routine(slot, build)
                if routed.get(pointer) != target:
                    self.uc.mem_write(pointer, self.arch.pack(target))  # data, so no translation to drop
                    routed[pointer] = target
        self._routed, self._routed_for = routed, routed_for

    def looked_up(self, name: str, slot: int) -> int:
        """The address GetProcAddress gives a program for a function whose stub is `slot`: a jump that leads to
        the function's routine whenever an import's pointer would (route_fast), or the stub itself for a function with
        no routine and for one whose first bytes programs read or write over."""
        if (name not in self.fast_routes or name in PATCHED_BY_PROGRAMS or name in HOOKED_BY_PROGRAMS
                or len(self.jumps) >= JUMP_LIMIT):
            return slot
        at, cell = JUMPS + 8 * len(self.jumps), JUMP_POINTERS + 8 * len(self.jumps)
        self.jumps.append((at, cell, slot))
        self._write_jump(at, cell, slot)
        self.iat.setdefault(name, []).append((cell, slot))
        if self._calls:
            self.route_fast()
        return at

    def _write_jump(self, at: int, cell: int, slot: int) -> None:
        self.uc.mem_write(cell, self.arch.pack(slot))
        # jmp [cell]: by its distance in a 64-bit program, by its address in a 32-bit one
        self.uc.mem_write(at, b"\xFF\x25" + struct.pack("<I", cell - (at + 6) if self.arch.bits == 64 else cell))
        self.drop_code(at, at + 6)

    def _build_routine(self, slot: int, build: Callable[[int, int], bytes]) -> int:
        address = self._routine_top
        code = build(address, slot)
        if address + len(code) > JUMPS:
            raise MemoryError("no room for x86 routines")
        self.uc.mem_write(address, code)
        self.drop_code(address, address + len(code))
        self._routine_top = (address + len(code) + 15) & ~15
        self._routines[slot] = address
        return address

    def data_import(self, name: str) -> int:
        """The address of an exported variable (winapi.DATA), made the first time a module imports it."""
        from . import winapi

        table = self.__dict__.setdefault("data_imports", {})
        if name not in table:
            table[name] = self.alloc_bytes(winapi.DATA[name](self))
        return table[name]

    def _may_link(self, dll_name: str, key) -> bool:
        only = self.link_only.get(dll_name.upper())
        return only is None or key in only

    def _link_to(self, module: "Module") -> None:
        """Point every import slot already mapped that names this DLL at its export, as if the DLL had been loaded
        first. Imports it doesn't export keep their stubs."""
        kept = []
        named: Dict[str, bool] = {}  # whether each DLL name is this module, found once per name
        for address, dll_name, key in self.__dict__.get("stub_imports", []):
            mine = named.get(dll_name)
            if mine is None:
                mine = named[dll_name] = self.module_named(dll_name) is module
            target = module.exports.get(key) if mine and self._may_link(dll_name, key) else None
            if target:
                self.uc.mem_write(address, self.arch.pack(target))
                name = key if isinstance(key, str) else ordinal_name(dll_name, key)
                if name in self.iat:  # no longer a stub's, so route_fast leaves it alone
                    self.iat[name] = [entry for entry in self.iat[name] if entry[0] != address]
            else:
                kept.append((address, dll_name, key))
        self.stub_imports = kept

    def _free_base(self, preferred: int, size: int) -> int:
        """`preferred` if [preferred, preferred + size) is unmapped, else the next free 64 KB boundary above it."""
        base = preferred
        while True:
            clash = next((end for begin, end, _ in self.regions() if begin < base + size and base <= end), None)
            if clash is None:
                return base
            base = (clash + 0x10000) & ~0xFFFF

    def load_module(self, path: str, names: Tuple[str, ...], data_only: bool = False) -> int:
        """Map another DLL at its own base, beside the program, as Windows' loader would for LoadLibrary, and
        bind its imports to the same stubs. `names` are the module names it answers to (LoadLibraryA,
        GetModuleHandleA). Its DllMain isn't run: call dll_main(base). Returns its base.

        With `data_only` it is mapped as LoadLibraryEx's LOAD_LIBRARY_AS_DATAFILE maps one: for its resources,
        wherever there is room, with nothing linked and no code to run."""
        data = host_file(path)
        preferred, size = _headers(data)
        base, size = preferred, _align(size)
        if base > arch.LOW and not data_only:
            base = self._free_base(MODULES_64, size)
            pe, image, strings = _image(data, base)
        else:
            pe, image, strings = _image(data)
        if data_only:
            base = self._free_base(base if base <= arch.LOW else MODULES_64, size)
        elif preferred > arch.LOW:
            pass
        elif self._free_base(base, size) != base and not pe.FILE_HEADER.Characteristics & 0x1:
            # Its own base is taken: Windows' loader puts it elsewhere and applies its base relocations
            # (IMAGE_FILE_RELOCS_STRIPPED is not set).
            base = self._free_base(base, size)
            pe, image, strings = _image(data, base)
            self.events.append(("Relocated", os.path.basename(path).upper(), f"0x{base:08X}"))
        for begin, end, _ in self.uc.mem_regions():
            if begin < base + size and base <= end:
                raise ValueError(f"{path} at 0x{base:08X} overlaps memory already mapped at 0x{begin:08X}")
        self._map_program(base, size, image)
        if not data_only:
            self._share_sections(pe, base, image, data)
        if data_only:
            self.modules[base] = Module(tuple(n.upper() for n in names), base, pe, image,
                                        dict(strings), {}, os.path.basename(path).upper(), preferred, host_path=path)
            return base
        self._bind_imports(pe)
        exports: Dict[object, int] = {}
        for ordinal, name, rva, forwards in export_table(pe):
            if forwards:  # "OTHER.Name": not code in this DLL, so callers keep a stub
                continue
            exports[ordinal] = base + rva
            if name:
                exports[name] = base + rva
        self.modules[base] = Module(tuple(n.upper() for n in names), base, pe, image,
                                    dict(strings), exports, os.path.basename(path).upper(), preferred, host_path=path)
        self._link_to(self.modules[base])
        from . import tls

        tls.module_loaded(self, base, pe)  # its __declspec(thread) data, as the loader's fixup_imports sets it up
        if self._calls:
            self.route_fast()  # a program that is running has loaded it: its calls take the routines from the first
        return base

    def _share_sections(self, pe, base: int, image: bytes, data: bytes) -> None:
        """Give the image's IMAGE_SCN_MEM_SHARED (0x10000000) sections the same memory in every process that maps
        the DLL at the same base, as Windows does ("The section can be shared in memory", the PE format's section
        flags; Wine's server builds one shared mapping for them, mapping.c's build_shared_mapping). The first process
        to map it gives the section its initial bytes. Done on Windows 95 only for now, so that the Windows NT runs
        are unchanged: Windows 95's MAPI32 and MSPST32 keep their list of the processes using MAPI there."""
        from . import processes, winapi

        if not winapi.is_windows95(self):
            return
        import ctypes
        import hashlib

        shared = processes.machine(self).setdefault("shared_sections", {})
        for section in pe.sections:
            if not section.Characteristics & 0x10000000:
                continue
            begin = base + section.VirtualAddress
            size = _align(max(section.Misc_VirtualSize, section.SizeOfRawData))
            key = (hashlib.sha1(data).digest(), begin)
            if key not in shared:
                shared[key] = (ctypes.c_char * size)()
                initial = image[section.VirtualAddress : section.VirtualAddress + size]
                ctypes.memmove(shared[key], initial, len(initial))
            self.unmap_memory(begin, size)
            self.map_memory(begin, size, host=ctypes.addressof(shared[key]), keep=shared[key])

    def module(self, handle: int) -> Optional["Module"]:
        """The loaded DLL whose handle (base) this is, or None for the program itself."""
        return self.modules.get(handle)

    def module_named(self, name: str) -> Optional["Module"]:
        key = name.replace("/", "\\").rsplit("\\", 1)[-1].upper()
        from .winapi import api_set_host

        key = api_set_host(key)
        stem = key[:-4] if key.endswith(".DLL") else key
        return next((m for m in self.modules.values() if stem in m.names or key in m.names), None)

    def _load_strings(self, pe: Optional[pefile.PE] = None, image: Optional[bytes] = None) -> Dict[int, str]:
        strings: Dict[int, str] = {}
        pe = pe or self.pe
        from .winapi import language_copy

        image = image if image is not None else self.image
        for block in resource_type(pe, RT_STRING):
            lang = language_copy(block)
            rva, size = lang.data.struct.OffsetToData, lang.data.struct.Size
            data = image[rva : rva + size]
            pos = 0
            for i in range(16):
                (n,) = struct.unpack_from("<H", data, pos)
                pos += 2
                if n:
                    strings[(block.id - 1) * 16 + i] = data[pos : pos + 2 * n].decode("utf-16-le")
                pos += 2 * n
        return strings

    # ----- memory helpers ------------------------------------------------

    def read(self, addr: int, size: int) -> bytes:
        if self.stub_readers and self.in_stub is not None:
            for fn in self.stub_readers:
                fn(self.in_stub, addr, size)
        return self.uc.read_bytes(addr, size)

    def write(self, addr: int, data: bytes) -> None:
        if self.stub_writers and self.in_stub is not None:
            for fn in self.stub_writers:
                fn(self.in_stub, addr, len(data))
        self.uc.mem_write(addr, bytes(data))
        # Unicorn keeps translated code across host-side writes; drop any
        # translation of these bytes so code written here is what runs.
        if data:
            self.drop_code(addr, addr + len(data))

    def u16(self, addr: int) -> int:
        return struct.unpack("<H", self.read(addr, 2))[0]

    @property
    def last_error(self) -> int:
        """The running thread's last error (GetLastError), kept where Windows NT keeps it: in its TEB."""
        return self.u32(TEB_BASE + self.arch.last_error)

    @last_error.setter
    def last_error(self, value: int) -> None:
        self.uc.mem_write(TEB_BASE + self.arch.last_error, struct.pack("<I", value & 0xFFFFFFFF))

    def u32(self, addr: int) -> int:
        return int.from_bytes(self.read(addr, 4), "little")

    def put_u32(self, addr: int, value: int) -> None:
        self.write(addr, struct.pack("<I", value & 0xFFFFFFFF))

    def ptr(self, addr: int) -> int:
        """The pointer at an address, of the machine's size."""
        return int.from_bytes(self.read(addr, self.pointer_size), "little")

    def put_ptr(self, addr: int, value: int) -> None:
        self.write(addr, self.arch.pack(value))

    def pointers(self, addr: int, count: int) -> Tuple[int, ...]:
        """An array of pointers."""
        return self.arch.unpack(self.read(addr, self.pointer_size * count)) if count else ()

    def vcall(self, obj: int, slot: int, *args: int, **options) -> int:
        """Call the method in a slot of a COM object's vtable. `options` are call's."""
        return self.call(self.ptr(self.ptr(obj) + self.pointer_size * slot), obj, *args, **options)

    def result64(self, value: int) -> int:
        """What a stub returns for a 64-bit result: EAX's part, with the rest put in EDX, or all of it for RAX."""
        value &= 0xFFFFFFFFFFFFFFFF
        if self.arch.bits == 64:
            return value
        self.uc.reg_write(UC_X86_REG_EDX, value >> 32)
        return value & 0xFFFFFFFF

    def unpack(self, fields: str, addr: int) -> tuple:
        """The structure at an address, by its fields (Arch.layout)."""
        layout = self.arch.layout(fields)
        return layout.unpack(self.read(addr, layout.size))

    def put(self, fields: str, addr: int, *values) -> int:
        """Write a structure at an address, and return its size."""
        layout = self.arch.layout(fields)
        self.write(addr, layout.pack(*values))
        return layout.size

    def cstr(self, addr: int, limit: int = 0x10000) -> bytes:
        out = bytearray()
        while len(out) < limit:
            at = addr + len(out)
            # Not past the page's end: a string whose NUL comes just before unmapped memory is still read.
            chunk = self.uc.read_bytes(at, min(64, 0x1000 - (at & 0xFFF)))
            nul = chunk.find(b"\0")
            if nul >= 0:
                out += chunk[:nul]
                self.read(addr, len(out) + 1)  # so stub_readers see the bytes it used, NUL included
                return bytes(out)
            out += chunk
        self.read(addr, len(out))
        return bytes(out)

    def copy(self, src: int, dst: int, size: int) -> None:
        """Copy memory on behalf of a stub, so probes can follow the bytes."""
        data = self.uc.read_bytes(src, size)  # a move, not a read: stub_readers aren't told
        self.write(dst, data)
        for fn in self.copy_observers:
            fn(self.in_stub, src, dst, size)

    def _grow_heap(self, end: int) -> bool:
        """Map more heap after the end, HEAP_SIZE (64 MB) at a time, as a Windows heap grows while the process has
        address space left. Where something else is mapped there (a DLL at its preferred base, say), the heap goes
        on in a new segment wherever the address space is free (_new_heap_segment). It stops once the heap would be
        more than HEAP_LIMIT - HEAP_BASE in all. Runs that stay inside the first 64 MB keep the same mappings."""
        new_end = self.heap_end + ((end - self.heap_end + HEAP_SIZE - 1) & ~(HEAP_SIZE - 1))
        if self._heap_size() + new_end - self.heap_end > HEAP_LIMIT - HEAP_BASE:
            return False
        return self._extend(end) or self._new_heap_segment(end - self.heap_top)

    def _extend(self, end: int) -> bool:
        """Map more heap after the end of the segment the heap is in, HEAP_SIZE at a time, if the address space
        there is free and the heap stays within HEAP_LIMIT - HEAP_BASE in all."""
        new_end = self.heap_end + ((end - self.heap_end + HEAP_SIZE - 1) & ~(HEAP_SIZE - 1))
        if self._heap_size() + new_end - self.heap_end > HEAP_LIMIT - HEAP_BASE or not self._take(self.heap_end, new_end):
            return False
        self.heap_end = new_end
        return True

    def _in_use(self) -> List[Tuple[int, int]]:
        """The ranges this run's heap holds: its segment and the earlier ones."""
        return [(self.heap_segment, self.heap_end)] + [(start, seg_end) for start, _, seg_end in self.heap_full]

    def _heap_size(self) -> int:
        return sum(end - start for start, end in self._in_use())

    def _spare(self, begin: int, last: int) -> bool:
        """Whether [begin, last] lies in a range the heap mapped that this run's heap doesn't hold (a restore undid
        the run that used it), and can be used again."""
        return (any(start <= begin and last < end for start, end in self.heap_mappings)
                and not any(begin < end and start <= last for start, end in self._in_use()))

    def _take(self, begin: int, end: int) -> bool:
        """Make [begin, end) heap: what is mapped there must be spare heap (_spare), and the rest is free address
        space, which is mapped. Nothing is mapped unless the whole range can be had."""
        if begin < USER_SPACE_START or end > USER_SPACE_END:
            return False
        mapped = sorted((b, last) for b, last, _ in self.uc.mem_regions() if b < end and begin <= last)
        if not all(self._spare(max(b, begin), min(last, end - 1)) for b, last in mapped):
            return False
        at = begin
        for b, last in mapped + [(end, end)]:
            if b > at:
                self.map_memory(at, b - at)
                self.heap_mappings.append((at, b))
            at = max(at, last + 1)
        return True

    def _new_heap_segment(self, room: int) -> bool:
        """Go on in a new segment with room for `room` bytes, as a Windows heap does when it can't grow where it
        is: RtlpExtendHeap reserves a new segment with NtAllocateVirtualMemory, and a block too big for a segment
        gets its own reservation the same way. Without an address asked for, Windows NT reserves the lowest free
        range on a 64 KB boundary (MiFindEmptyAddressRange). The segment is at least HEAP_SIZE; spare heap counts
        as free (_take). The old segment is kept as it is, up to its top."""
        size = max(HEAP_SIZE, (room + ALLOCATION_GRANULARITY - 1) & ~(ALLOCATION_GRANULARITY - 1))
        if self._heap_size() + size > HEAP_LIMIT - HEAP_BASE:
            return False
        start = USER_SPACE_START
        while start + size <= USER_SPACE_END:
            clash = next((last for b, last, _ in sorted(self.uc.mem_regions())
                          if b < start + size and start <= last and not self._spare(max(b, start), min(last, start + size - 1))),
                         None)
            if clash is None:
                if not self._take(start, start + size):
                    return False
                self.heap_full.append((self.heap_segment, self.heap_top, self.heap_end))
                self.heap_segment, self.heap_top, self.heap_end = start, start, start + size
                return True
            start = (clash + ALLOCATION_GRANULARITY) & ~(ALLOCATION_GRANULARITY - 1)
        return False

    @property
    def heap_top(self) -> int:
        """Where the segment the heap is in has been used up to."""
        return self.small_blocks.words[0]

    @heap_top.setter
    def heap_top(self, value: int) -> None:
        self.small_blocks.words[0] = value

    def _room(self, addr: int) -> Optional[int]:
        """The room of a block in use, or None."""
        found = self.small_blocks.get(self.heap_far, addr)
        return self.heap_capacity.get(addr) if found is None else found[0]

    def alloc(self, size: int, zero: bool = True) -> int:
        """A block of at least `size` bytes, 16-aligned. A block freed earlier with the same room (the size rounded
        up to 16) is reused, the most recently freed first, as a Windows heap reuses freed blocks; otherwise the
        block is taken from the top of the heap. Both choices depend only on the calls made, so runs stay
        reproducible."""
        size = max(size, 1)
        room = (size + 15) & ~15
        small = self.small_blocks if room <= smallblocks.SMALL else None
        if small is None:
            pool = self.heap_free.get(room)
            addr = pool.pop() if pool else 0
        else:
            addr = small.pop(self.heap_far, room)
        if not addr:
            addr = self.heap_top
            end = addr + room
            if end > self.heap_end:
                if not self._grow_heap(end):
                    # Nothing is taken, so a smaller request after this one can still succeed, as on Windows. The
                    # Windows allocators (winapi.heap_block) turn this into the NULL that Windows returns.
                    raise MemoryError("emulated heap exhausted")
                addr = self.heap_top  # a new segment's start, if the heap couldn't grow where it was
                end = addr + room
            self.heap_top = end
        if small is None:
            self.heap_capacity[addr] = room
            self.large_sizes[addr] = size
        else:
            small.put(self.heap_far, addr, room, size)
        if zero:
            self.write(addr, bytes(size))
        return addr

    @property
    def new_memory(self) -> Optional[int]:
        """The byte that fills memory Windows gives out without saying what is in it: HeapAlloc's without
        HEAP_ZERO_MEMORY, GlobalAlloc's without GMEM_ZEROINIT, malloc's, and the bytes a block grows by. None, the
        default, is zeros, so runs are reproducible; but a program that reads such memory before writing it then
        always reads zeros, which Windows doesn't promise. Running it again with a byte such as 0xCD shows whether a
        result depends on that. Set it before the program starts, or for every emulator with the environment
        variable WINDOWSHARNESS_NEW_MEMORY."""
        return self._new_memory

    @new_memory.setter
    def new_memory(self, byte: Optional[int]) -> None:
        if byte is not None and not 0 <= byte <= 0xFF:
            raise ValueError(f"new_memory is a byte or None, not {byte!r}")
        self._new_memory = byte
        if byte is not None:
            self.small_blocks.leave_to_python()  # HeapAlloc's machine code gives zeros

    def alloc_new(self, size: int, zero: bool = True) -> int:
        """alloc for a block whose contents Windows leaves undefined: filled with new_memory if that is set, up to the
        end of its room, and otherwise as alloc gives it."""
        if self._new_memory is None:
            return self.alloc(size, zero)
        addr = self.alloc(size, zero=False)
        self.write(addr, bytes((self._new_memory,)) * self._room(addr))
        return addr

    def free(self, addr: int) -> bool:
        """Give back a block alloc made, for a later alloc of the same room to reuse (HeapFree, GlobalFree, free,
        IMalloc::Free and the rest). Anything else, such as NULL, a block already freed or an address inside a
        block, is left alone, and False returned."""
        found = self.small_blocks.get(self.heap_far, addr)
        room = self.heap_capacity.pop(addr, None) if found is None else found[0]
        if room is None:
            return False
        if found is None:
            self.large_sizes.pop(addr, None)
        if addr + room == self.heap_top:
            # The last block of the segment joins the space after it, as a Windows heap merges a freed block with
            # the free space that follows (Wine's HEAP_MakeInUseBlockFree).
            self.heap_top = addr
            if found is not None:
                self.small_blocks.clear(self.heap_far, addr)
        elif found is not None:
            self.small_blocks.push(self.heap_far, addr, room)
        else:
            self.heap_free.setdefault(room, []).append(addr)
        return True

    def grow_in_place(self, addr: int, size: int) -> bool:
        """Make a block alloc made hold `size` bytes without moving it, if it can be: a smaller size always can,
        and a larger one when the block is the last of its segment and the space after it can be had, as a Windows
        heap grows a block into the free space that follows it (Wine's HeapReAlloc). The added bytes are zeroed,
        so a run doesn't depend on what an earlier, undone run left there."""
        room = self._room(addr)
        if room is None:
            return False
        new_room = (max(size, 1) + 15) & ~15
        if new_room > room:
            end = addr + new_room
            if addr + room != self.heap_top or (end > self.heap_end and not self._extend(end)):
                return False
            self.write(addr + room, bytes(new_room - room))
            self.heap_top = end
            if room <= smallblocks.SMALL:
                self.small_blocks.clear(self.heap_far, addr)
            if new_room <= smallblocks.SMALL:
                self.small_blocks.put(self.heap_far, addr, new_room, size)
            else:
                self.heap_capacity[addr] = new_room
        self.heap_sizes[addr] = size
        return True

    def resize(self, addr: int, size: int, zero: bool = False) -> int:
        """A block alloc made, holding `size` bytes and the first of its old ones: where it is if it can stay
        (grow_in_place), otherwise moved to a new block and the old one freed, as HeapReAlloc and realloc do. The
        added bytes are new_memory's if that is set, unless the caller asked for zeros (`zero`).
        Raises MemoryError, with the block left as it was, when the heap can't hold it."""
        old = self.heap_sizes[addr]
        if self.grow_in_place(addr, size):
            self._fill_added(addr, old, size, zero)
            return addr
        new = self.alloc(size)
        self.copy(addr, new, min(old, size))
        self.free(addr)
        self._fill_added(new, old, size, zero)
        return new

    def _fill_added(self, addr: int, old: int, size: int, zero: bool) -> None:
        """Fill the bytes a block has grown by, from `old` to `size`, when new_memory is set."""
        if self._new_memory is not None and size > old:
            self.write(addr + old, bytes((0 if zero else self._new_memory,)) * (size - old))

    def alloc_bytes(self, data: bytes) -> int:
        addr = self.alloc(len(data))
        self.write(addr, data)
        return addr

    # ----- hooks ---------------------------------------------------------

    def watch(self, address: int, fn: Callable[["Emulator"], None]) -> None:
        """Call fn(emu) each time execution reaches address. Unicorn keeps the code it has translated, and a hook
        added later isn't in it, so the translation of the code there is dropped and made again with the hook."""
        self.uc.hook_add(UC_HOOK_CODE, lambda uc, a, size, _: fn(self), begin=address, end=address)

    def watch_writes(self, begin: int, end: int, fn: Callable[[int, int, bytes, Optional[str]], None]) -> Callable[[], None]:
        """Call fn(pc, address, data, stub) for every write to [begin, end): the program's own stores, with the
        address of the instruction, and the writes a stub makes on the program's behalf (SetRect, CopyRect,
        lstrcpy…), with the address the stub was called from and its name. Unicorn's own write hooks don't see
        the stubs' writes, which are made from Python. Returns a function that stops watching."""
        from unicorn import UC_HOOK_MEM_WRITE

        def program(uc, access, address, size, value, _):
            fn(uc.reg_read(self.arch.ip), address, (value & ((1 << (8 * size)) - 1)).to_bytes(size, "little"), None)

        def stub(in_stub, address, size):
            if address < end and address + size > begin:
                name, caller = in_stub
                fn(caller, address, b"", name)  # the bytes aren't written yet: read them after the stub returns

        hook = self.uc.hook_add(UC_HOOK_MEM_WRITE, program, begin=begin, end=end - 1)
        self.stub_writers.append(stub)

        def stop() -> None:
            self.uc.hook_del(hook)
            self.stub_writers.remove(stub)

        return stop

    def reg(self, name: str) -> int:
        from unicorn import x86_const

        return self.uc.reg_read(getattr(x86_const, f"UC_X86_REG_{name.upper()}"))


    def _on_stub(self, uc: Uc, address: int, size: int, _user) -> None:
        if address >= RETURN_FLOOR:
            return
        if self.writable_slots:
            slot = self.jump_room.get(address, address)
            if self.writable_slots.get(slot) not in (None, uc.read_bytes(slot, 4)):
                return  # the program has put code of its own here, which runs instead
        if address in self.entries:
            return  # the instruction a function starts with, or the program's jump over it
        self.stub_calls += 1
        imported = self.imports.get(address)
        dll, name = imported if imported is not None else ("?", f"stub 0x{address:08X}")
        if self.stub_calls > self.stub_limit:
            self._fail("budget", f"stopped after {self.stub_calls} calls to Windows ({dll}!{name})", address)
            return
        if not self.stub_calls % DEADLINE_CHECK_CALLS and self._past_deadline(dll, name, address):
            return
        wide = self.arch.bits == 64
        handler = self.handlers.get(name)
        if wide:
            # The stack pointer and the arguments in registers, in one read
            frame = uc.frames[min(handler[1] or 0, 4) if handler is not None else 0]()
            esp = frame[0]
            caller = self.ptr(esp)
        elif handler is not None and handler[1] in _FRAMES and not (self.stub_readers and self.in_stub is not None):
            # The return address and the arguments in one read, when no stub_readers would see the reads.
            esp = uc.reg_read(self.arch.sp)
            frame = _FRAMES[handler[1]].unpack(uc.read_bytes(esp, 4 + 4 * handler[1]))
            caller = frame[0]
        else:
            esp, frame = uc.reg_read(self.arch.sp), None
            caller = self.u32(esp)
        if handler is None and self.lenient_cdecl and dll.upper().startswith("MSVCRT"):
            # Probing only: an unknown C runtime call (cdecl, so its caller pops the arguments) returns 0.
            self.events.append(("UnhandledCdecl", dll, name, caller))
            handler = ((lambda emu, argp: 0), None)
        if handler is None:
            self._fail("unhandled-import", f"{dll}!{name} called from 0x{caller:08X}", caller)
            return
        fn, nargs = handler
        if nargs is None:
            # cdecl and variadic (wsprintfA): the handler reads its own
            # arguments from the address given, and the caller pops them.
            args: Tuple[int, ...] = (self.arch.spill(self, uc, esp) if wide else esp + 4,)
            pop = 0
        elif wide:
            args = frame[1:]
            if nargs > 4:
                args += struct.unpack(f"<{nargs - 4}Q", self.read(esp + 0x28, 8 * (nargs - 4)))
            whole = getattr(fn, "whole_arguments", False) or self.win64_handlers.get(name, _NO_HANDLER)[0] is fn
            if not whole:
                keep = self.whole_arguments.get(name, ())
                if self.cut_arguments is not None:
                    self.cut_arguments.update((name, k, a) for k, a in enumerate(args, 1) if a >> 32 and k not in keep)
                args = [a if k in keep else a & 0xFFFFFFFF for k, a in enumerate(args, 1)] if keep else [
                    a & 0xFFFFFFFF for a in args]
            args, pop = tuple(args), 0
        else:
            if frame is not None:
                args = frame[1:]
            else:
                args = struct.unpack(f"<{nargs}I", self.read(esp + 4, 4 * nargs)) if nargs else ()
            pop = 4 * nargs
        for observer in self.call_observers:
            observer(name, args if nargs is not None else (), caller, esp)
        outer, self.in_stub = self.in_stub, (name, caller)
        runs = self.runs
        self.in_handler += 1
        try:
            ret = fn(self, *args)
        except Suspend:
            # The thread waits: it stops here, at the stub, with its registers as they were, and runs the stub
            # again when it is resumed (threads.py).
            self._yielded = True
            uc.emu_stop()
            return
        except EmuError as exc:
            self._error = exc
            uc.emu_stop()
            return
        except Exception as exc:  # a stub that can't handle what the program passed it
            try:
                ret = self._fault_in_stub(exc, address, dll, name, caller, frame[1:5] if wide else ())
            except EmuError as error:
                self._error = error
                uc.emu_stop()
                return
        finally:
            self.in_stub = outer
            self.in_handler -= 1
        if self.resumed_thread is not None:  # the stub a resumed thread stopped at has now returned
            self.resumed_thread.retried = False
            self.resumed_thread = None
        if isinstance(ret, Redirect):
            if self.log_apis:
                self.api_log.append(ApiCall(name, args, ret.eip, caller))
            from unicorn import x86_const

            for reg, value in (ret.regs or {}).items():
                uc.reg_write(getattr(x86_const, f"UC_X86_REG_{reg.upper()}"), value & self.arch.mask)
            uc.reg_write(self.arch.sp, ret.esp)
            uc.reg_write(self.arch.ip, ret.eip)
            return
        ret = 0 if ret is None else ret & self.arch.mask
        if wide and ret >> 31 == 1 and name in self.signed_results:
            ret |= 0xFFFFFFFF00000000
        if self.log_apis:
            self.api_log.append(ApiCall(name, args, ret, caller))
        uc.reg_write(self.arch.result, ret)
        dead = (uc.dead_hooks > DEAD_HOOKS and uc.runs_inside == 1 and self._watching and self._error is None
                and not self._yielded)
        if (not dead and runs == self.runs and self._error is None and not self.call_observers
                and self.slot_pops.get(address) == pop):
            # The slot's own RET returns to the caller. Only when no code ran inside the stub (a nested call, another
            # thread), which leaves Unicorn's registers to be put back, nothing stopped the run, and no probe watches
            # (a probe's read hook would see RET read the stack).
            return
        uc.reg_write(self.arch.sp, esp + self.pointer_size + pop)
        uc.reg_write(self.arch.ip, caller)
        if dead:
            self.stop_leaked = True  # _run starts the engine again where the stub returns to
            uc.emu_stop()

    def _fault_in_stub(self, exc: Exception, stub: int, dll: str, name: str, caller: int, registers) -> Redirect:
        """What becomes of an exception a stub's Python raised. A read or write of memory that isn't there, in a call
        that Windows makes in the program's own process, is an access violation inside the call, and goes to the
        program's exception handlers (seh.raise_fault): the exception's address is the stub's, and a handler that
        continues runs the call again. What the stub had already done stays done, as Windows leaves a call's work half
        finished. Anything else ends the run with EmuError "stub-error", and so does a call that passes its pointers on
        to the system, which returns an error that isn't modelled here (user_mode.checks_pointers)."""
        import traceback

        from unicorn import UC_ERR_READ_UNMAPPED, UC_ERR_WRITE_UNMAPPED, UC_MEM_READ_UNMAPPED, UC_MEM_WRITE_UNMAPPED

        from . import seh, seh64, user_mode

        self.stub_traceback = traceback.format_exc()  # where in the stub, for whoever looks into it
        # The innermost Python frame goes in the message too, so a report shows where the stub failed even when
        # the emulator that ran it (another thread's or process's) isn't the one the caller holds.
        frames = traceback.extract_tb(exc.__traceback__)
        where = f"{frames[-1].filename.rsplit('/', 1)[-1]}:{frames[-1].lineno} in {frames[-1].name}"
        kind = {UC_ERR_READ_UNMAPPED: UC_MEM_READ_UNMAPPED, UC_ERR_WRITE_UNMAPPED: UC_MEM_WRITE_UNMAPPED}.get(
            exc.errno) if isinstance(exc, UcError) and len(exc.args) == 2 else None
        failed = EmuError("stub-error", f"{dll}!{name}: {type(exc).__name__}: {exc} ({where})", caller)
        if kind is None or not self.hardware_exceptions or user_mode.checks_pointers(dll, name):
            raise failed
        at, size = exc.args
        while size > 1 and self._mapped(at):  # the first byte that isn't there
            step = min(PAGE - (at & (PAGE - 1)), size - 1)
            at, size = at + step, size - step
        # Stubs get the low halves of a 64-bit program's arguments; the program's pointer was the whole of one.
        at += next((a & ~0xFFFFFFFF for a in registers if a >> 32 and 0 <= at - (a & 0xFFFFFFFF) < 0x10000), 0)
        self.events.append(("FaultInCall", f"{dll}!{name}", caller, where))
        try:
            return (seh64 if self.arch.bits == 64 else seh).raise_fault(self, stub, at, kind)
        except UcError:
            esp = self.uc.reg_read(self.arch.sp)
            raise EmuError("exception", f"access violation (0xC0000005) in {dll}!{name} with no stack for its handlers "
                           f"(ESP 0x{esp:08X})", caller) from None

    def _mapped(self, address: int) -> bool:
        try:
            self.uc.read_bytes(address, 1)
        except UcError:
            return False
        return True

    def in_call(self, address: int) -> str:
        """" in DLL!Function" if an exception's address is a stub's, for the message when no handler takes it."""
        dll, name = self.imports.get(address, (None, None))
        return "" if name is None else f" in {dll}!{name}"

    def _on_bad_memory(self, uc: Uc, access: int, address: int, size: int, value: int, _user) -> bool:
        eip = uc.reg_read(self.arch.ip)
        if self.hardware_exceptions and self._fault is None:
            # As Windows does: an access violation goes to the program's exception handlers (seh.raise_fault).
            self._fault = (eip, address, access)
            uc.emu_stop()
            return False
        self._fail("bad-memory", f"access type {access} to 0x{address:08X} ({size} bytes)", eip)
        return False

    def set_deadline(self, seconds: Optional[float], what: str = "the run") -> None:
        """Give the machine's runs a wall-clock limit of `seconds` from now (None: no limit). Once it has passed,
        the next call to Windows that looks at the clock (one in DEADLINE_CHECK_CALLS, in any process) stops the
        run with EmuError "limit", naming `what`, the call and the module and offset it was called from. The limit
        is the machine's: other processes (processes.py) keep it on the first process's emulator."""
        root = self.__dict__.get("clock_root") or self
        root.deadline = None if seconds is None else (time.monotonic() + seconds, what)

    def where(self, address: int) -> str:
        """An address as its module's name and the offset in it, or in hex when no module holds it."""
        for base, module in self.modules.items():
            if base <= address < base + len(module.image):
                return f"{module.names[0]}+0x{address - base:X}"
        if self.base <= address < self.base + len(self.image):
            path = self.__dict__.get("module_path") or b"program"
            return f"{bytes(path).decode('cp1252').rsplit(chr(92), 1)[-1]}+0x{address - self.base:X}"
        return f"0x{address:08X}"

    def _past_deadline(self, dll: str, name: str, address: int) -> bool:
        root = self.__dict__.get("clock_root") or self
        deadline = root.__dict__.get("deadline")
        if deadline is None or time.monotonic() <= deadline[0]:
            return False
        caller = self.u32(self.uc.reg_read(self.arch.sp))
        self._fail("limit", f"{deadline[1]} ran past its time limit, in {dll}!{name} called from "
                            f"{self.where(caller)}", address)
        return True

    def _fail(self, kind: str, message: str, eip: int) -> None:
        self._error = EmuError(kind, message, eip)
        self.uc.emu_stop()

    # ----- running -------------------------------------------------------

    def windows_fpu(self) -> None:
        """Set the FPU control word a Windows thread starts with, 0x027F: every exception masked, 53-bit precision,
        round to nearest. Unicorn starts at 0, which unmasks every exception, so a C runtime raises a
        floating-point exception for an inexact result. ORGCHART.EXE runs with 0, which its results depend on."""
        from unicorn.x86_const import UC_X86_REG_FPCW

        self.uc.reg_write(UC_X86_REG_FPCW, 0x027F)

    def dll_main(self, reason: int = 1, base: Optional[int] = None) -> int:
        """Run a DLL's entry point, DllMain(hinstance, reason, NULL): 1 is DLL_PROCESS_ATTACH. This runs the
        C runtime's start-up and the program's static constructors (MFC's application object, for one)."""
        from . import tls

        if base is not None and base in self.modules:
            module = self.modules[base]
            tls.call_callbacks(self, base, module.pe, reason)  # a module's TLS callbacks run just before its entry
            if not module.pe.OPTIONAL_HEADER.AddressOfEntryPoint:
                return 1  # a DLL with no entry point: Windows' loader has nothing to call
            return self.call(base + module.pe.OPTIONAL_HEADER.AddressOfEntryPoint, base, reason, 0)
        tls.call_callbacks(self, self.base, self.pe, reason)
        entry = self.base + self.pe.OPTIONAL_HEADER.AddressOfEntryPoint
        return self.call(entry, self.base, reason, 0)

    def run(self, start: int, stop: int, budget: int, blocks: bool = False) -> None:
        """Run from `start` until `stop` is reached, an error, or `budget` instructions (a thread's slice). With
        `blocks`, the block budget call() and resume() set stops it instead (budget.py). An access violation goes to
        the program's exception handlers, and the run carries on where they say. Errors are left in self._error;
        a stub that suspends its thread (Suspend) leaves self._yielded set."""
        self._yielded = False
        self.runs += 1
        uncounted = self.uncounted_over is not None and budget >= self.uncounted_over
        count = 0 if uncounted or blocks else budget
        counter, limit = self._counter, None
        if not blocks and not self._calls:
            # A thread run with no call running (from the driver): only its slice counts, not what the last call left.
            limit, counter.limit = counter.limit, NO_LIMIT
        # Code runs below this run, not in the stub that started it: the watchdog may count its time.
        in_handler, self.in_handler = self.in_handler, 0
        if uncounted:
            self._watching += 1
            if self._watching == 1:
                self.watchdog_fired = False
                _watch(self, True)
        try:
            self._run(start, stop, count)
        finally:
            if limit is not None:
                counter.limit = limit
            self.in_handler = in_handler
            if uncounted:
                self._watching -= 1
                if self._watching == 0:
                    _watch(self, False)

    def _run(self, start: int, stop: int, count: int) -> None:
        while True:
            self._fault = None
            try:
                if not self.interrupted:
                    uc = self.uc
                    if not uc.runs_inside:
                        uc.dead_hooks = 0
                    uc.runs_inside += 1
                    try:
                        uc.emu_start(start, stop, count=count)
                    finally:
                        uc.runs_inside -= 1
            except UcError as exc:
                if self._error is None and self._fault is None:
                    self._error = EmuError("cpu", str(exc), self.uc.reg_read(self.arch.ip))
            if self.interrupted:
                self._error = EmuError("interrupted", "the script running the machine was interrupted",
                                       self.uc.reg_read(self.arch.ip))
                break
            if self.watchdog_fired:
                self.watchdog_fired = False
                if self._error is None and self._fault is None:
                    self._error = EmuError("budget", f"ran the program's code for {WATCHDOG_SECONDS:g} s without "
                                           "calling Windows", self.uc.reg_read(self.arch.ip))
            if self._error is None and self._fault is None and self.stop_leaked:
                # Another thread ran inside a stub (threads.py) and stopped its own run; Unicorn's stop reaches
                # this run too. Carry on where it stopped.
                self.stop_leaked = False
                eip = self.uc.reg_read(self.arch.ip)
                if eip != stop and not self._yielded:
                    start = eip
                    continue
            if self._fault is None or self._error is not None:
                break
            from . import seh, seh64

            eip, address, access = self._fault
            self._fault = None
            try:
                redirect = (seh64 if self.arch.bits == 64 else seh).raise_fault(self, eip, address, access)
            except EmuError as exc:
                self._error = exc
                break
            except UcError:
                # The stack pointer is wild, so there is nowhere to put the exception record: Windows can't dispatch
                # the exception either, and ends the process.
                esp = self.uc.reg_read(self.arch.sp)
                self._error = EmuError("exception", f"access violation (0xC0000005) at 0x{eip:08X} with no stack for "
                                       f"its handlers (ESP 0x{esp:08X})", eip)
                break
            for reg, value in (redirect.regs or {}).items():
                from unicorn import x86_const

                self.uc.reg_write(getattr(x86_const, f"UC_X86_REG_{reg.upper()}"), value & self.arch.mask)
            self.uc.reg_write(self.arch.sp, redirect.esp)
            start = redirect.eip

    def call(self, addr: int, *args: int, budget: Optional[int] = None, this: Optional[int] = None) -> int:
        """Call a function and return EAX (on a 64-bit machine, the low half of RAX, which is all of a pointer or
        HRESULT). `this` goes in ECX, for a C++ method (thiscall); a 64-bit method takes it as its first argument.

        `budget` caps the number of blocks of code the call runs (budget.py),
        so a mutant that sends the program into a loop ends with an EmuError
        rather than hanging. A nested call spends the outermost call's budget
        unless it names its own, so a loop inside a window procedure is caught
        just as soon.

        A stub may call back into the program (a window procedure, say): the
        nested call runs on the stack below the current one, and the
        interrupted call's registers are put back afterwards.
        """
        nested = self.depth > 0
        own = budget is not None
        if budget is None:
            budget = self._budget if nested else DEFAULT_BUDGET
        if not nested:
            self._budget = budget
        if nested:
            saved = self.uc.context_save()
            esp = (self.uc.reg_read(self.arch.sp) - 0x200) & ~0xF
        else:
            esp = self.stack_base + STACK_SIZE - 0x100
        stop = RETURN_ADDR - 4 * self.depth
        if stop < RETURN_FLOOR or self.depth >= MAX_DEPTH:
            # Each nesting is a unicorn run inside a hook, on the host's own stack, which runs out long before a
            # Windows thread's stack would: stop cleanly rather than let the host process crash.
            raise EmuError("nesting", f"too many nested calls (calling 0x{addr:08X})", addr)
        self.arch.place_call(self, esp, stop, args, this)
        if not nested:
            self.uc.reg_write(self.arch.frame, 0)
        self._error = None
        self.depth += 1
        limit = self.stub_limit
        uncounted = self.uncounted_over is not None and budget >= self.uncounted_over
        if not nested:
            self._count_blocks(not uncounted)
        elif self.uncounted_over is not None and not self.engine_set.counting:
            uncounted = True  # inside an uncounted run no block is counted, so the other two guards stand in here too
        if uncounted:
            self.stub_limit = min(limit, self.stub_calls + budget // BLOCKS_PER_STUB_CALL)
        counter = self._counter
        blocks = counter.limit
        if not nested:
            counter.used, counter.limit = 0, NO_LIMIT if uncounted else budget
            self.route_fast()
            self._drop_stale_code()
        elif not self._calls:
            # Nested in a thread's run or a stub, with no call running in this emulator: another process's window
            # procedure, say, or a callback from a thread that isn't the first. Nothing has set the count for it,
            # and what earlier runs counted is no budget of its own, so its blocks are counted from here.
            counter.used, counter.limit = 0, NO_LIMIT if uncounted else budget
        elif own:
            counter.limit = NO_LIMIT if uncounted else counter.used + budget
        self._calls += 1
        try:
            self.run(addr, stop, budget, blocks=True)
        finally:
            self._calls -= 1
            self.depth -= 1
            self.stub_limit = limit
            counter.limit = blocks
        if self._error is not None:
            raise self._error
        eip = self.uc.reg_read(self.arch.ip)
        if eip != stop:
            raise EmuError("budget", f"stopped after {budget} blocks", eip)
        result = self.uc.reg_read(self.arch.result) & 0xFFFFFFFF
        if nested:
            self.uc.context_restore(saved)
        return result

    def at_outermost(self) -> bool:
        """Whether the code running is the main thread's, in the outermost call (no stub has called back into the
        program): a stop here can be resumed."""
        st = self.__dict__.get("_threads")
        return self.depth == 1 and (st is None or st["current"] == min(st["threads"]))

    def resume(self, budget: Optional[int] = None) -> None:
        """Carry on the outermost run where an EmuError stopped it inside a stub (a program waiting for input, say):
        the stub runs again with the same registers and stack, as a resumed thread's stub does (threads.py), and the
        run goes on until the program returns to the original call's end or stops again (raising, as call() does).
        Only for a run stopped at depth 0, at a stub's slot."""
        eip = self.uc.reg_read(self.arch.ip)
        if self.depth or not STUB_BASE <= eip < RETURN_FLOOR or not self.__dict__.get("resumable_stop"):
            raise ValueError(f"nothing to resume at 0x{eip:08X}: the run didn't stop in the main thread's outermost "
                             "call")
        self.resumable_stop = False
        budget = DEFAULT_BUDGET if budget is None else budget
        self._budget = budget
        self._error = None
        self.depth += 1
        limit = self.stub_limit
        uncounted = self.uncounted_over is not None and budget >= self.uncounted_over
        self._count_blocks(not uncounted)
        if uncounted:
            self.stub_limit = min(limit, self.stub_calls + budget // BLOCKS_PER_STUB_CALL)
        counter = self._counter
        counter.used, counter.limit = 0, NO_LIMIT if uncounted else budget
        self.route_fast()
        self._drop_stale_code()
        self._calls += 1
        try:
            self.run(eip, RETURN_ADDR, budget, blocks=True)
        finally:
            self._calls -= 1
            self.depth -= 1
            self.stub_limit = limit
        if self._error is not None:
            raise self._error
        if self.uc.reg_read(self.arch.ip) != RETURN_ADDR:
            raise EmuError("budget", f"stopped after {budget} blocks", self.uc.reg_read(self.arch.ip))

    # ----- snapshots -----------------------------------------------------

    def saved_end(self, begin: int, end: int) -> int:
        """The last address of the region [begin, end] that a snapshot or checkpoint keeps. The heap is kept only
        up to its top, and a restore zeroes what a later run wrote above it (zero_after). A region in region_ends
        likewise (the handle table up to its last handle)."""
        if self.heap_segment <= begin < self.heap_end:  # the segment the heap is in, and any it grew by
            return min(end, self.heap_top - 1)
        for start, top, seg_end in self.heap_full:
            if start <= begin < seg_end:
                return min(end, top - 1)
        if self._spare(begin, begin):  # heap a later run mapped, which this run doesn't use
            return begin - 1
        upto = self.region_ends.get(begin)
        return end if upto is None else min(end, upto() - 1)

    def snapshot(self) -> "Snapshot":
        regions = []
        for begin, end, _ in self.uc.mem_regions():
            end = self.saved_end(begin, end)
            if end >= begin:
                regions.append((begin, self.read(begin, end - begin + 1)))
        py_state = {name: getattr(self, name) for name in self._SAVED}
        try:
            # loading a pickle is many times faster than a deep copy, and restore makes one each time
            py_state = pickle.dumps(py_state, protocol=pickle.HIGHEST_PROTOCOL)
        except Exception:  # state a pickle can't hold, such as a lambda
            py_state = copy.deepcopy(py_state)
        return Snapshot(self.uc.context_save(), regions, py_state, dict(self.reservations))

    _SAVED = ("heap_top", "heap_end", "heap_segment", "heap_full", "large_sizes", "heap_capacity", "heap_free",
              "heap_far",
              "files", "handles", "state", "_routines", "_routine_top")

    def _restore_region(self, begin: int, data: bytes) -> None:
        """Put back the pages of a region that differ from `data`. Pages left alone keep Unicorn's translations of
        their code, which writing them would drop (write): otherwise every restore would have the whole program
        translated again, which costs more than running it."""
        current = self.uc.read_bytes(begin, len(data))
        if current == data:
            return
        end = len(data)
        offset = 0
        while offset < end:
            if current[offset:offset + PAGE] == data[offset:offset + PAGE]:
                offset += PAGE
                continue
            start = offset
            while offset < end and current[offset:offset + PAGE] != data[offset:offset + PAGE]:
                offset += PAGE
            self.write(begin + start, data[start:offset])

    def zero_after(self, start: int, last: int) -> None:
        """Zero what this run wrote in [start, last] that a snapshot or checkpoint didn't keep: the heap between the
        top it had then and the top it has now, say. Memory above the top is zeros in a fresh run, and a program may
        read past the end of a block it allocated last (a string that its block doesn't end), so a restored run has
        to see zeros there too. Pages that are zeros already are left alone, keeping their translations."""
        if last < start:
            return
        current = self.uc.read_bytes(start, last - start + 1)
        offset = start
        while offset <= last:
            page_end = min((offset | (PAGE - 1)) + 1, last + 1)
            if current[offset - start:page_end - start].strip(b"\0"):
                self.write(offset, bytes(page_end - offset))
            offset = page_end

    def _drop_stale_code(self) -> None:
        """Drop every translation if a hook was added that the code translated before it doesn't call (see
        hooks_changed), as rewriting all of memory on each restore used to."""
        if self.hooks_changed:
            self.flush_code()
            self.hooks_changed = False

    def restore(self, snap: "Snapshot") -> None:
        self.uc.context_restore(snap.context)
        self._drop_stale_code()
        for base, size in list(self.reservations.items()):
            if snap.reservations.get(base) != size:
                self.unmap_memory(base, self.reservations.pop(base))
        for base, size in snap.reservations.items():
            if base not in self.reservations:
                self.map_memory(base, size)
                self.reservations[base] = size
        saved = dict(snap.regions)
        # what this run keeps of each region (the heap up to its present top), before the snapshot's top is back
        ends = [(begin, self.saved_end(begin, end)) for begin, end, _ in self.uc.mem_regions()]
        for begin, kept in ends:
            data = saved.get(begin, b"")
            if data:
                self._restore_region(begin, data)
            self.zero_after(begin + len(data), kept)
        self._rewrite_slots()
        self._routed = None  # the import pointers are as the snapshot had them
        state = snap.py_state
        state = pickle.loads(state) if isinstance(state, bytes) else copy.deepcopy(state)
        for name, value in state.items():
            setattr(self, name, value)
        self.api_log = []
        self.messages = []
        self.events = []
        self.gdi_log = []


@dataclass
class Module:
    """A DLL mapped beside the program (Emulator.load_module)."""
    names: Tuple[str, ...]
    base: int
    pe: object
    image: bytes
    strings: Dict[int, str]
    exports: Dict[object, int]
    file_name: str = ""  # the DLL's own file name, upper case
    preferred_base: int = 0  # the ImageBase its file asks for, where it is mapped unless that is taken
    loaded_from: str = ""  # the full path LoadLibrary was given, if it was one (winapi.module_file_name)
    host_path: str = ""  # the file on this computer it was read from


@dataclass
class Snapshot:
    context: object
    regions: List[Tuple[int, bytes]]
    py_state: object  # the Python state, pickled, or deep-copied if it can't be
    reservations: Dict[int, int] = field(default_factory=dict)  # Emulator.reservations
