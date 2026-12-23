"""Python stand-ins for the Win32 calls ORGCHART.EXE makes.

Each handler is registered with its stdcall argument count. Handlers get
the Emulator and the raw 32-bit arguments and return the value for EAX.

Files live in `emu.files`, keyed by upper-case path, so a run never touches
the real disk. A fixed memory block's handle is its address; a moveable block's is
a handle in a table (see "memory" below).
"""

from __future__ import annotations

import functools

from collections.abc import MutableMapping

import struct
from typing import Callable, Dict, Optional, Tuple

from unicorn import UcError

from . import smallblocks


class _Handlers(dict):
    """The handlers, by imported name. A name is registered once: a second registration raises, as which of two
    would win depends on the order the modules are imported in. An emulator copies these into its own table
    (emu.handlers), where a caller may replace one."""

    def __setitem__(self, name: str, handler: Tuple[Callable, int]) -> None:
        if name in self:
            raise KeyError(f"{name} already has a handler")
        super().__setitem__(name, handler)


HANDLERS: Dict[str, Tuple[Callable, int]] = _Handlers()

INVALID_HANDLE_VALUE = 0xFFFFFFFF
HFILE_ERROR = 0xFFFFFFFF
ERROR_FILE_NOT_FOUND = 2
GMEM_ZEROINIT = 0x40

IDOK = 1


def api(name: str, nargs: int):
    def register(fn: Callable) -> Callable:
        HANDLERS[name] = (fn, nargs)
        return fn

    return register


# Variables a DLL exports (the C runtime's `_adjust_fdiv`, `__mb_cur_max`…): each name's function gives the
# variable's first bytes, and the loader puts the address of one copy per emulator in the import slot, as Windows'
# loader does for a data export.
DATA: Dict[str, Callable] = {}


def data(*names: str):
    def register(fn: Callable) -> Callable:
        for name in names:
            DATA[name] = fn
        return fn

    return register


def _signed(value: int) -> int:
    return value - (1 << 32) if value & 0x80000000 else value


# ----- memory ---------------------------------------------------------------
# A fixed block's handle is its address. A moveable block (GMEM_MOVEABLE) gets
# a separate handle that stays the same when GlobalReAlloc moves the block,
# as on Windows: the program relies on this. As on Windows, a block that shrinks
# stays where it is and only a block that grows moves. Handles start at 0x00A00000,
# which is unmapped, so using one as a pointer faults.
#
# The moveable blocks are kept in a table in emulated memory, so that x86 routines can answer GlobalLock,
# GlobalUnlock, GlobalFlags and GlobalSize (two thirds of ORGCHART.EXE's Win32 calls) without a Python callback
# (Emulator.add_routine). The Python handlers below read and write the same table, and are what runs while
# anything observes the stubs. Handle k (HANDLE_BASE + 8k, from 1) has the 32-byte entry at HANDLE_TABLE + 32k:
# pointer, size, flags, lock count, and 1 while the handle is live. The first entry's first word is how many
# handles were made. A snapshot keeps the table up to its last handle.

GMEM_MOVEABLE = 0x2
GMEM_DISCARDABLE = 0x100
GMEM_MODIFY = 0x80
GMEM_DISCARDED = 0x4000
HANDLE_BASE = 0x00A00000
HANDLE_TABLE = 0x7F200000
HANDLE_TABLE_SIZE = 0x3E0000  # system.MUTEX_TABLE follows it
_ENTRY = struct.Struct("<5I")  # ptr, size, flags, locks, live


def _handle_count(emu) -> int:
    return struct.unpack("<I", emu.uc.read_bytes(HANDLE_TABLE, 4))[0]


def _moveable(emu, handle):
    """[ptr, size, flags, locks] of a live moveable block, else None."""
    k, rest = divmod(handle - HANDLE_BASE, 8)
    if rest or not 1 <= k <= _handle_count(emu):
        return None
    *block, live = _ENTRY.unpack(emu.uc.read_bytes(HANDLE_TABLE + 32 * k, _ENTRY.size))
    return block if live else None


def _put(emu, handle, ptr, size, flags, locks, live=1):
    # the table is the emulator's own: written directly, so neither probes nor the translated code are told
    emu.uc.mem_write(HANDLE_TABLE + 32 * ((handle - HANDLE_BASE) // 8), _ENTRY.pack(ptr, size, flags, locks, live))


def _live_handles(emu):
    """(handle, [ptr, size, flags, locks]) for every live moveable block, oldest first."""
    count = _handle_count(emu)
    table = emu.uc.read_bytes(HANDLE_TABLE, 32 * (count + 1))
    for k in range(1, count + 1):
        ptr, size, flags, locks, live = _ENTRY.unpack_from(table, 32 * k)
        if live:
            yield HANDLE_BASE + 8 * k, [ptr, size, flags, locks]


ERROR_NOT_ENOUGH_MEMORY = 8


def heap_block(emu, size: int, zero: bool = False) -> int:
    """A new block, zeroed if the caller asked for that (`zero`) and otherwise as Emulator.new_memory says, or 0 with ERROR_NOT_ENOUGH_MEMORY when the emulated heap can't hold it: Windows' allocators
    return NULL for a request they can't meet, and the program decides what that means."""
    try:
        return emu.alloc(size) if zero else emu.alloc_new(size)
    except MemoryError:
        emu.last_error = ERROR_NOT_ENOUGH_MEMORY
        return 0


@api("GlobalAlloc", 2)
def GlobalAlloc(emu, flags, size):
    """A block of `size` bytes, zeroed unless Emulator.new_memory says otherwise. A moveable block of 0 bytes has a handle and no
    memory: it is marked discarded, so GlobalLock gives NULL ("GlobalAlloc", Microsoft Learn; Wine's GlobalAlloc
    leaves its pointer NULL), until GlobalReAlloc gives it a size."""
    if flags & GMEM_MOVEABLE and size == 0:
        ptr = 0
    else:
        ptr = heap_block(emu, size, bool(flags & GMEM_ZEROINIT))
        if not ptr:
            return 0
    if not flags & GMEM_MOVEABLE:
        return ptr
    count = _handle_count(emu) + 1
    if 32 * (count + 1) > HANDLE_TABLE_SIZE:
        raise MemoryError("too many moveable blocks")
    emu.uc.mem_write(HANDLE_TABLE, struct.pack("<I", count))
    handle = HANDLE_BASE + 8 * count
    _put(emu, handle, ptr, size, flags, 0)
    return handle


@api("GlobalReAlloc", 3)
def GlobalReAlloc(emu, handle, size, flags):
    block = _moveable(emu, handle)
    if block is not None:
        ptr, old, old_flags, locks = block
        if flags & GMEM_MODIFY:
            _put(emu, handle, ptr, old, (old_flags & ~GMEM_DISCARDABLE) | (flags & GMEM_DISCARDABLE), locks)
            return handle
        if size == 0:
            emu.free(ptr)
            _put(emu, handle, 0, 0, old_flags, locks)  # discarded
            return handle
        if ptr and size <= old:
            # Windows' heap shrinks a block where it is, and ORGCHART relies on it: its box delete (0x4294D2) keeps a
            # pointer to the group across a shrink and moves the group's line segments through it.
            _put(emu, handle, ptr, size, old_flags, locks)
            return handle
        if ptr:
            try:
                new = emu.resize(ptr, size, bool(flags & GMEM_ZEROINIT))
            except MemoryError:
                emu.last_error = ERROR_NOT_ENOUGH_MEMORY
                return 0
        else:
            new = heap_block(emu, size, bool(flags & GMEM_ZEROINIT))
            if not new:
                return 0
        _put(emu, handle, new, size, old_flags, locks)
        return handle
    old = emu.heap_sizes.get(handle, 0)
    if handle and old and 0 < size <= old:
        emu.heap_sizes[handle] = size  # shrunk where it is, as above
        return handle
    if not (handle and old):
        return heap_block(emu, size, bool(flags & GMEM_ZEROINIT))
    try:
        return emu.resize(handle, size, bool(flags & GMEM_ZEROINIT))  # if it moves, the old block is freed, as GlobalReAlloc's documentation says
    except MemoryError:
        emu.last_error = ERROR_NOT_ENOUGH_MEMORY
        return 0


def _freed(emu, handle) -> bool:
    """Whether handle was a moveable block's and has been freed."""
    k, rest = divmod(handle - HANDLE_BASE, 8)
    return not rest and 1 <= k <= _handle_count(emu) and _moveable(emu, handle) is None


ERROR_INVALID_HANDLE = 6


@api("GlobalLock", 1)
def GlobalLock(emu, handle):
    """The block's memory. A freed moveable block's handle gives NULL and ERROR_INVALID_HANDLE, as on Windows:
    ORGCHART's drag (0x479491) locks a handle it has freed and goes on when the lock fails."""
    block = _moveable(emu, handle)
    if block is None:
        if _freed(emu, handle):
            emu.last_error = ERROR_INVALID_HANDLE
            return 0
        return handle
    ptr, size, flags, locks = block
    if not ptr:
        return 0
    _put(emu, handle, ptr, size, flags, locks + 1)
    return ptr


@api("GlobalUnlock", 1)
def GlobalUnlock(emu, handle):
    block = _moveable(emu, handle)
    if block is None:
        return 0
    ptr, size, flags, locks = block
    locks = max(0, locks - 1)
    _put(emu, handle, ptr, size, flags, locks)
    return 1 if locks else 0


@api("GlobalFree", 1)
def GlobalFree(emu, handle):
    """Frees a moveable block's memory and its handle, or a fixed block: NULL, for success."""
    block = _moveable(emu, handle)
    if block is not None:
        emu.free(block[0])
        _put(emu, handle, *block, live=0)
    else:
        emu.free(handle)
    return 0


@api("GlobalHandle", 1)
def GlobalHandle(emu, ptr):
    for handle, block in _live_handles(emu):
        if block[0] == ptr:
            return handle
    return ptr


@api("GlobalSize", 1)
def GlobalSize(emu, handle):
    block = _moveable(emu, handle)
    if block is not None:
        return block[1]
    return emu.heap_sizes.get(handle, 0)


@api("GlobalFlags", 1)
def GlobalFlags(emu, handle):
    block = _moveable(emu, handle)
    if block is None:
        return 0
    ptr, _, block_flags, locks = block
    flags = min(locks, 0xFF)
    if block_flags & GMEM_DISCARDABLE:
        flags |= GMEM_DISCARDABLE
    if not ptr:
        flags |= GMEM_DISCARDED
    return flags


class _Asm:
    """Just enough of an x86 assembler for the routines below: bytes, and jumps to labels (always rel32)."""

    def __init__(self, address: int):
        self.address = address
        self.code = bytearray()
        self.labels: Dict[str, int] = {}
        self.fixups = []

    def __call__(self, hexcode: str, *dwords: int) -> "_Asm":
        self.code += bytes.fromhex(hexcode) + b"".join(struct.pack("<I", d & 0xFFFFFFFF) for d in dwords)
        return self

    def label(self, name: str) -> "_Asm":
        self.labels[name] = len(self.code)
        return self

    def jump(self, opcode: str, target) -> "_Asm":
        """A jmp (E9) or a jcc (0F 8x) to a label or an absolute address."""
        self.code += bytes.fromhex(opcode) + bytes(4)
        self.fixups.append((len(self.code), target))
        return self

    def bytes(self) -> bytes:
        for end, target in self.fixups:
            to = self.address + self.labels[target] if isinstance(target, str) else target
            struct.pack_into("<i", self.code, end - 4, to - (self.address + end))
        return bytes(self.code)


JA, JBE, JE, JNE = "0f87", "0f86", "0f84", "0f85"


# Where a routine keeps ECX, EAX and the flags while it runs: the handle table's first entry, after the count. A
# routine writes nothing to the stack, not even below ESP, since the program reads stack it never wrote.
SAVED_ECX, SAVED_EAX, SAVED_FLAGS, SAVED_RESULT = (HANDLE_TABLE + 4 * k for k in range(2, 6))


def _routine(answer):
    """The x86 routine for a one-argument call on a handle: it keeps ECX and the flags, finds the handle's table
    entry as _entry does, and lets `answer(asm)` set EAX with the entry's address in ECX. A handle that isn't a
    moveable block's goes to the label "other", and a freed one's to "freed", which `answer` also defines."""

    def restore_flags(a):
        a("a1", SAVED_FLAGS)  # mov eax, [SAVED_FLAGS]: AH from lahf, AL from seto
        a("047f")  # add al, 0x7F: overflow just when OF was set
        a("9e")  # sahf: SF, ZF, AF, PF and CF

    def build(address: int, slot: int) -> bytes:
        a = _Asm(address)
        a("890d", SAVED_ECX)  # mov [SAVED_ECX], ecx
        a("a3", SAVED_EAX)  # mov [SAVED_EAX], eax
        a("9f0f90c0")  # lahf; seto al
        a("a3", SAVED_FLAGS)  # mov [SAVED_FLAGS], eax
        a("8b442404")  # mov eax, [esp+4]: the handle
        a("89c1")  # mov ecx, eax
        a("81e9", HANDLE_BASE).jump(JBE, "other")  # sub ecx, HANDLE_BASE; not above it
        a("f7c1", 7).jump(JNE, "other")  # test ecx, 7: not a multiple of 8
        a("c1e903")  # shr ecx, 3: k
        a("3b0d", HANDLE_TABLE).jump(JA, "other")  # cmp ecx, [count]
        a("c1e105")  # shl ecx, 5
        a("81c1", HANDLE_TABLE)  # add ecx, HANDLE_TABLE: the entry
        a("83791000").jump(JE, "freed")  # cmp dword [ecx+16], 0: freed
        answer(a)
        a.label("return")("a3", SAVED_RESULT)  # mov [SAVED_RESULT], eax
        restore_flags(a)
        a("a1", SAVED_RESULT)  # mov eax, [SAVED_RESULT]
        a("8b0d", SAVED_ECX)  # mov ecx, [SAVED_ECX]
        a("c20400")  # ret 4
        a.label("python")
        restore_flags(a)
        a("a1", SAVED_EAX)  # mov eax, [SAVED_EAX]
        a("8b0d", SAVED_ECX)  # mov ecx, [SAVED_ECX]
        a.jump("e9", slot)  # on to the Python handler, as if called there
        return a.bytes()

    return build


def _lock(a):
    a("8b01")  # mov eax, [ecx]: the pointer
    a("85c0").jump(JE, "return")  # discarded: 0, and no lock
    a("ff410c").jump("e9", "return")  # inc dword [ecx+12]
    a.label("freed").jump("e9", "python")  # NULL and ERROR_INVALID_HANDLE, from the handler
    a.label("other").jump("e9", "return")  # the handle itself, already in EAX


def _unlock(a):
    a("8b410c")  # mov eax, [ecx+12]: the lock count
    a("85c0").jump(JE, "return")  # stays 0
    a("48")  # dec eax
    a("89410c").jump(JE, "return")  # mov [ecx+12], eax; 0 when it reached 0
    a("b8", 1).jump("e9", "return")  # mov eax, 1
    a.label("freed").label("other")("31c0").jump("e9", "return")  # xor eax, eax


def _flags(a):
    a("8b410c")  # mov eax, [ecx+12]: the lock count
    a("3d", 0xFF).jump(JBE, "small")  # cmp eax, 0xFF
    a("b8", 0xFF)
    a.label("small")("f74108", GMEM_DISCARDABLE).jump(JE, "kept")  # test dword [ecx+8], GMEM_DISCARDABLE
    a("0d", GMEM_DISCARDABLE)  # or eax
    a.label("kept")("833900").jump(JNE, "return")  # cmp dword [ecx], 0
    a("0d", GMEM_DISCARDED).jump("e9", "return")  # or eax
    a.label("freed").label("other")("31c0").jump("e9", "return")  # xor eax, eax


def _size(a):
    a("8b4104").jump("e9", "return")  # mov eax, [ecx+4]
    a.label("freed").label("other").jump("e9", "python")  # a fixed block's size is in emu.heap_sizes


ROUTINES = {"GlobalLock": (GlobalLock, _lock), "GlobalUnlock": (GlobalUnlock, _unlock),
            "GlobalFlags": (GlobalFlags, _flags), "GlobalSize": (GlobalSize, _size)}


# ----- leaf calls in x86 -------------------------------------------------------------------------------------------
# Calls that only read and write their arguments, the TEB or memory they are given, made thousands of times a second
# (MSO97.DLL's allocator asks TlsGetValue on every block; the Office Assistant's drawing does MulDiv and rectangle
# sums on every frame). Each routine gives exactly what the Python handler gives, and leaves every other register
# and the flags as they were, as the Python handlers do; anything else (a NULL pointer, an index past the TLS slots,
# a MulDiv that overflows) goes on to the Python handler.

def _scratch(k: int) -> int:
    from .emu import ROUTINE_SCRATCH

    return ROUTINE_SCRATCH + 4 * k


L_ECX, L_EDX, L_EAX, L_FLAGS, L_RESULT, L_T0 = (_scratch(k) for k in range(6))


def _ret(pop: int) -> str:
    return "c2" + struct.pack("<H", pop).hex() if pop else "c3"


def _leaf(pop: int, body):
    """A routine that keeps ECX, EDX and the flags: `body(asm)` sets EAX and jumps to "return", or to "python"
    for the Python handler. It writes nothing to the stack, so [esp+4] is the first argument throughout."""

    def restore_flags(a):
        a("a1", L_FLAGS)  # mov eax, [L_FLAGS]: AH from lahf, AL from seto
        a("047f")  # add al, 0x7F: overflow just when OF was set
        a("9e")  # sahf

    def build(address: int, slot: int) -> bytes:
        a = _Asm(address)
        a("890d", L_ECX)("8915", L_EDX)("a3", L_EAX)  # mov [L_ECX], ecx; mov [L_EDX], edx; mov [L_EAX], eax
        a("9f0f90c0")("a3", L_FLAGS)  # lahf; seto al; mov [L_FLAGS], eax
        body(a)
        a.label("return")("a3", L_RESULT)  # mov [L_RESULT], eax
        restore_flags(a)
        a("a1", L_RESULT)("8b0d", L_ECX)("8b15", L_EDX)(_ret(pop))
        a.label("python")
        restore_flags(a)
        a("a1", L_EAX)("8b0d", L_ECX)("8b15", L_EDX)
        a.jump("e9", slot)  # on to the Python handler, as if called there
        return a.bytes()

    return build


def _plain(code: str):
    """A routine of moves alone, which change no flag."""
    return lambda address, slot: bytes.fromhex(code)


def _char_next(a):
    """CharNextA in a single-byte code page (codepages.DBCS_ROUTINES takes it away in a double-byte one): the next byte,
    or the same place at the terminating zero."""
    a("8b4c2404")("89c8")("85c9").jump(JE, "python")  # mov ecx, [esp+4]; mov eax, ecx; test ecx, ecx
    a("803900").jump(JE, "return")  # cmp byte [ecx], 0
    a("40").jump("e9", "return")  # inc eax


# ----- the heap's small blocks (smallblocks.py), as leaf64's routines serve a 64-bit program's -----
H_SIZE, H_BLOCK, H_EDI = (smallblocks.SCRATCH + 4 * k for k in range(3))


def _in_heap(a):
    """Leave the call to Python unless the address in ECX is in the heap's first mapping."""
    from .emu import HEAP_BASE, HEAP_SIZE

    a("81f9", HEAP_BASE).jump("0f82", "python")("81f9", HEAP_BASE + HEAP_SIZE).jump("0f83", "python")


def _no_code(a):
    """Leave the call to Python if code has run in a page of the block at ECX, with its room in EDX."""
    a("89c8")("c1e80c")("0fa305", smallblocks.CODE_BITS).jump("0f82", "python")  # mov eax, ecx; shr eax, 12; bt; jc
    a("8d4411ff")("c1e80c")("0fa305", smallblocks.CODE_BITS).jump("0f82", "python")  # lea eax, [ecx+edx-1]; ...


def _heap_alloc(a):
    """HeapAlloc for up to SMALL bytes: the block of that room freed last, or the next one at the heap's top, with its
    `size` bytes zeroed."""
    from .emu import HEAP_BASE, HEAP_SIZE

    table, entries = smallblocks.HEAP_TABLE, smallblocks.ENTRIES - HEAP_BASE // 4
    a("833d", table + 4)("00").jump(JNE, "python")  # cmp dword [table+4], 0
    a("817c2404", SYSTEM_HEAP).jump(JE, "python")  # cmp dword [esp+4], SYSTEM_HEAP
    a("8b54240c")("81fa", smallblocks.SMALL).jump(JA, "python")  # mov edx, [esp+12]; cmp edx, SMALL
    a("85d2").jump(JNE, "size")("ba", 1).label("size")  # test edx, edx; mov edx, 1
    a("8915", H_SIZE)("83c20f")("83e2f0")  # mov [H_SIZE], edx; add edx, 15; and edx, -16: the room
    a("8b8a", table)("85c9").jump(JE, "top")  # mov ecx, [edx+table]; test ecx, ecx
    _in_heap(a)
    _no_code(a)
    a("89c8")("c1e802")("8b80", entries)  # mov eax, ecx; shr eax, 2; mov eax, [eax+entries]: the one freed before it
    a("8982", table).jump("e9", "got")  # mov [edx+table], eax
    a.label("top")("8b0d", table)  # mov ecx, [table]
    _in_heap(a)
    a("8d0411")("3d", HEAP_BASE + HEAP_SIZE).jump(JA, "python")  # lea eax, [ecx+edx]; cmp eax, end
    _no_code(a)
    a("8d0411")("a3", table)  # lea eax, [ecx+edx]; mov [table], eax
    a.label("got")("c1e20c")("0b15", H_SIZE)("81ca", smallblocks.LIVE)  # shl edx, 12; or edx, [H_SIZE]; or edx, LIVE
    a("89c8")("c1e802")("8990", entries)  # mov eax, ecx; shr eax, 2; mov [eax+entries], edx
    a("893d", H_EDI)("890d", H_BLOCK)("89cf")  # mov [H_EDI], edi; mov [H_BLOCK], ecx; mov edi, ecx
    a("8b0d", H_SIZE)("89ca")("c1e902")("31c0")("f3ab")  # mov ecx, [H_SIZE]; mov edx, ecx; shr ecx, 2; xor eax, eax; rep stosd
    a("89d1")("83e103")("f3aa")  # mov ecx, edx; and ecx, 3; rep stosb
    a("8b3d", H_EDI)("a1", H_BLOCK).jump("e9", "return")  # mov edi, [H_EDI]; mov eax, [H_BLOCK]


def _heap_free(a):
    from .emu import HEAP_BASE

    table, entries = smallblocks.HEAP_TABLE, smallblocks.ENTRIES - HEAP_BASE // 4
    a("817c2404", SYSTEM_HEAP).jump(JE, "python")  # cmp dword [esp+4], SYSTEM_HEAP
    a("8b4c240c")  # mov ecx, [esp+12]
    _in_heap(a)
    a("f6c10f").jump(JNE, "python")  # test cl, 15
    a("89c8")("c1e802")("8b90", entries)  # mov eax, ecx; shr eax, 2; mov edx, [eax+entries]
    a("85d2").jump("0f89", "python")  # test edx, edx; jns: no small block in use
    a("c1ea0c")("81e2", 0x1FF0)  # shr edx, 12; and edx, 1FF0h: its room
    a("8d0411")("3b05", table).jump(JNE, "list")  # lea eax, [ecx+edx]; cmp eax, [table]
    a("890d", table)("31d2").jump("e9", "entry")  # mov [table], ecx: the heap's last block; xor edx, edx
    a.label("list")("8b82", table)("898a", table)("89c2")  # mov eax, [edx+table]; mov [edx+table], ecx; mov edx, eax
    a.label("entry")("89c8")("c1e802")("8990", entries)  # mov eax, ecx; shr eax, 2; mov [eax+entries], edx
    a("b8", 1).jump("e9", "return")


def _tls_get(a):
    a("8b442404")("3d", 64).jump("0f83", "python")  # mov eax, [esp+4]; cmp eax, 64; jae
    a("64c70534000000", 0)  # mov dword fs:[0x34], 0: the last error cleared
    a("648b0485100e0000").jump("e9", "return")  # mov eax, fs:[0xE10 + eax*4]


def _tls_set(a):
    a("8b4c2404")("81f9", 64).jump("0f83", "python")  # mov ecx, [esp+4]; cmp ecx, 64; jae
    a("8b442408")("6489048d100e0000")  # mov eax, [esp+8]; mov fs:[0xE10 + ecx*4], eax
    a("b8", 1).jump("e9", "return")


def _mul_div(a):
    a("8b4c240c")("85c9").jump(JE, "python")  # mov ecx, [esp+12]: c; test ecx, ecx: 0 goes to Python
    a("8b442404")("f76c2408")  # mov eax, [esp+4]; imul dword [esp+8]: edx:eax = a * b
    a("8915", L_T0)  # mov [L_T0], edx: the product's sign
    a("85d2").jump("0f89", "positive")  # test edx, edx; jns
    a("f7d8")("83d200")("f7da")  # neg eax; adc edx, 0; neg edx: |a * b|
    a.label("positive")("85c9").jump("0f89", "c_positive")  # test ecx, ecx; jns
    a("f7d9")  # neg ecx: |c|
    a.label("c_positive")("85c9").jump("0f88", "python")  # test ecx, ecx; js: |c| is 2^31, 2|c| won't fit
    a("d1e0")("d1d2")("01c8")("83d200")  # shl eax, 1; rcl edx, 1; add eax, ecx; adc edx, 0: 2|a * b| + |c|
    a("d1e1")("39ca").jump("0f83", "python")  # shl ecx, 1: 2|c|; cmp edx, ecx; jae: the quotient won't fit
    a("f7f1")  # div ecx: rounded half away from zero, as MulDiv rounds
    a("85c0").jump("0f88", "python")  # test eax, eax; js: 2^31 or more, which only Python sorts out
    a("8b15", L_T0)("3354240c").jump("0f89", "return")  # mov edx, [L_T0]; xor edx, [esp+12]; jns: same signs
    a("f7d8").jump("e9", "return")  # neg eax


def _set_rect(a):
    a("8b4c2404")("85c9").jump(JE, "python")  # mov ecx, [esp+4]; test ecx, ecx
    for k in range(4):
        a("8b4424" + f"{8 + 4 * k:02x}")("8941" + f"{4 * k:02x}")  # mov eax, [esp+8+4k]; mov [ecx+4k], eax
    a("b8", 1).jump("e9", "return")


def _offset_rect(a):
    a("8b4c2404")("85c9").jump(JE, "python")  # mov ecx, [esp+4]; test ecx, ecx
    a("8b442408")("014100")("014108")  # mov eax, [esp+8]: dx; add [ecx], eax; add [ecx+8], eax
    a("8b44240c")("014104")("01410c")  # mov eax, [esp+12]: dy; add [ecx+4], eax; add [ecx+12], eax
    a("b8", 1).jump("e9", "return")


def _intersect_rect(a):
    a("8b442404")("85c0").jump(JE, "python")  # mov eax, [esp+4]: dst
    a("8b4c2408")("85c9").jump(JE, "python")  # mov ecx, [esp+8]: one
    a("8b54240c")("85d2").jump(JE, "python")  # mov edx, [esp+12]: the other
    for k in range(4):  # left and top the greater, right and bottom the lesser, into L_T0..L_T0+12
        d = f"{4 * k:02x}"
        a("8b41" + d)("3b42" + d).jump("0f8d" if k < 2 else "0f8e", f"keep{k}")  # mov eax, [ecx+d]; cmp eax, [edx+d]
        a("8b42" + d)  # mov eax, [edx+d]
        a.label(f"keep{k}")("a3", L_T0 + 4 * k)
    a("a1", L_T0)("3b05", L_T0 + 8).jump("0f8d", "empty")  # left >= right
    a("a1", L_T0 + 4)("3b05", L_T0 + 12).jump("0f8d", "empty")  # top >= bottom
    a("8b4c2404")  # mov ecx, [esp+4]: dst, written after both are read (it may be one of them)
    for k in range(4):
        a("a1", L_T0 + 4 * k)("8941" + f"{4 * k:02x}")
    a("b8", 1).jump("e9", "return")
    a.label("empty")("8b4c2404")
    for k in range(4):
        a("c741" + f"{4 * k:02x}", 0)  # mov dword [ecx+4k], 0
    a("b8", 0).jump("e9", "return")


def _bad_block_routine(emu):
    """IsBadReadPtr and kin for a block inside memory that is always there: the heap's first mapping (HEAP_SIZE
    from HEAP_BASE, mapped as the emulator is made and never unmapped) and the first thread's stack, or inside a range
    the handler has found mapped (Emulator.note_good). An empty block is good; any other goes on to the handler."""
    from .emu import GOOD_COUNT, GOOD_RANGES, HEAP_BASE, HEAP_SIZE, STACK_SIZE

    def body(a):
        a("8b442408")("85c0").jump(JE, "good")  # mov eax, [esp+8]: the size
        a("8b4c2404")  # mov ecx, [esp+4]: the block
        for k, (begin, end) in enumerate([(HEAP_BASE, HEAP_BASE + HEAP_SIZE),
                                          (emu.stack_base, emu.stack_base + STACK_SIZE)]):
            a("81f9", begin).jump("0f82", f"out{k}")  # cmp ecx, begin; jb
            a("81f9", end).jump("0f83", f"out{k}")  # cmp ecx, end; jae
            a("ba", end)("29ca")("39d0").jump(JBE, "good")  # mov edx, end; sub edx, ecx; cmp eax, edx: it fits
            a.label(f"out{k}")
        for at in range(GOOD_RANGES, GOOD_RANGES + 8 * GOOD_COUNT, 8):  # (0, 0) holds no address
            a("3b0d", at).jump("0f82", f"not{at}")  # cmp ecx, [start]; jb
            a("8b15", at + 4)("29ca").jump(JBE, f"not{at}")  # mov edx, [end]; sub edx, ecx: past it
            a("39d0").jump(JBE, "good")  # cmp eax, edx: it fits
            a.label(f"not{at}")
        a.jump("e9", "python")
        a.label("good")("31c0").jump("e9", "return")
    return _leaf(8, body)


def _interlocked(delta: int):
    def body(a):
        a("8b4c2404")("85c9").jump(JE, "python")  # mov ecx, [esp+4]; test ecx, ecx
        a("b8", delta)("f00fc101")  # mov eax, delta; lock xadd [ecx], eax: the old value
        a("40" if delta == 1 else "48").jump("e9", "return")  # inc eax / dec eax: the new value
    return body


def _tick_count(a):
    from .emu import CLOCK_WORDS

    a("a1", CLOCK_WORDS)  # mov eax, [CLOCK_WORDS]: the clock's milliseconds, which GetTickCount gives modulo 2^32
    _clock_read(a)
    a.jump("e9", "return")


def _clock_read(a):
    from .emu import CLOCK_WORDS

    a("8305", CLOCK_WORDS)("01")("8315", CLOCK_WORDS + 4)("00")  # add dword, 1; adc dword, 0: clock.READ_COST


def _tick_count_64(a):
    a("c705", L_EDX, 0)  # mov dword [L_EDX], 0: the EDX the caller gets, as GetTickCount64's handler gives it
    _tick_count(a)


def _unbiased_time(a):
    from .emu import CLOCK_WORDS

    a("8b4c2404")("85c9").jump(JE, "python")  # mov ecx, [esp+4]; test ecx, ecx
    a("a1", CLOCK_WORDS)("ba", 10000)("f7e2")  # mov eax, [CLOCK_WORDS]; mov edx, 10000; mul edx
    a("8901")("895104")  # mov [ecx], eax; mov [ecx+4], edx
    _clock_read(a)
    a("b8", 1).jump("e9", "return")


def _performance_counter(a):
    """The clock's microseconds * PERFORMANCE_FREQUENCY / 1,000,000, for a clock under 2^32 ms."""
    from .clock import PERFORMANCE_FREQUENCY
    from .emu import CLOCK_WORDS

    a("833d", CLOCK_WORDS + 4)("00").jump(JNE, "python")  # cmp dword [CLOCK_WORDS+4], 0
    a("8b4c2404")("85c9").jump(JE, "python")  # mov ecx, [esp+4]; test ecx, ecx
    a("a1", CLOCK_WORDS)("ba", 1000 * PERFORMANCE_FREQUENCY)("f7e2")  # mov eax, [ms]; mov edx, ...; mul edx
    a("a3", L_T0)("8915", L_T0 + 4)  # mov [L_T0], eax; mov [L_T0+4], edx
    a("a1", CLOCK_WORDS + 8)("69c0", PERFORMANCE_FREQUENCY)  # mov eax, [µs]; imul eax, eax, ...
    a("0105", L_T0)("8315", L_T0 + 4)("00")  # add [L_T0], eax; adc dword [L_T0+4], 0
    a("a1", L_T0 + 4)("31d2")("b9", 1_000_000)("f7f1")  # mov eax, [L_T0+4]; xor edx, edx; mov ecx, ...; div ecx
    a("a3", L_T0 + 4)("a1", L_T0)("f7f1")  # mov [L_T0+4], eax: the high half; mov eax, [L_T0]; div ecx: the low
    a("8b4c2404")("8901")  # mov ecx, [esp+4]; mov [ecx], eax
    a("a1", L_T0 + 4)("894104")  # mov eax, [L_T0+4]; mov [ecx+4], eax
    _clock_read(a)
    a("b8", 1).jump("e9", "return")


# The routines that read the machine's clock in their own process's memory
CLOCK_ROUTINES = {"GetTickCount": (0, _tick_count), "timeGetTime": (0, _tick_count),
                  "GetTickCount64": (0, _tick_count_64), "QueryUnbiasedInterruptTime": (4, _unbiased_time),
                  "QueryPerformanceCounter": (4, _performance_counter)}


def _leaf_routines() -> Dict[str, Callable]:
    return {
        "GetCurrentThreadId": _plain("64a124000000c3"),  # mov eax, fs:[0x24]; ret
        **{name: _leaf(pop, body) for name, (pop, body) in CLOCK_ROUTINES.items()},
        "GetLastError": _plain("64a134000000c3"),  # mov eax, fs:[0x34]; ret
        "SetLastError": _plain("8b44240464a334000000b800000000c20400"),  # mov fs:[0x34], [esp+4]; eax = 0; ret 4
        # a single-byte ANSI code page has no lead bytes: 0 (install leaves it out for a double-byte one)
        "IsDBCSLeadByte": _plain("b800000000c20400"),
        "IsDBCSLeadByteEx": _plain("b800000000c20800"),  # nor has any code page installed on that machine
        "CharNextA": _leaf(4, _char_next),
        "TlsGetValue": _leaf(4, _tls_get), "FlsGetValue": _leaf(4, _tls_get),
        "TlsSetValue": _leaf(8, _tls_set), "FlsSetValue": _leaf(8, _tls_set),
        "HeapAlloc": _leaf(12, _heap_alloc),
        "HeapFree": _leaf(12, _heap_free),
        "MulDiv": _leaf(12, _mul_div),
        "SetRect": _leaf(20, _set_rect),
        "OffsetRect": _leaf(12, _offset_rect),
        "IntersectRect": _leaf(12, _intersect_rect),
        "InterlockedIncrement": _leaf(4, _interlocked(1)),
        "InterlockedDecrement": _leaf(4, _interlocked(-1)),
    }


def install(emu) -> None:
    """Map the handle table and give GlobalLock, GlobalUnlock, GlobalFlags and GlobalSize (and the Local calls
    that are the same) their x86 routines, and the leaf calls theirs. A 64-bit program's are leaf64.py's."""
    from . import user32  # noqa: F401  (the rectangle calls' handlers)
    from . import clock

    clock.set_now(emu, clock.START_US)
    emu.map_memory(HANDLE_TABLE, HANDLE_TABLE_SIZE)
    emu.region_ends[HANDLE_TABLE] = lambda: HANDLE_TABLE + 32 * (_handle_count(emu) + 1)
    from . import leaf64, security, system, threads

    security.make_pool(emu)
    system.map_mutexes(emu)
    if emu.arch.bits == 64:
        leaf64.install(emu)
        return
    for name, (handler, answer) in ROUTINES.items():
        for alias in (name, "Local" + name[len("Global"):]):
            emu.add_routine(alias, handler, _routine(answer))
    from . import codepages

    for name, build in {**_leaf_routines(), **security._routines(emu), **threads._routines(),
                        **system._routines()}.items():
        if name in codepages.DBCS_ROUTINES and codepages.ansi(emu) in codepages.LEAD_BYTES:
            continue
        emu.add_routine(name, HANDLERS[name][0], build)
    for name in ("IsBadReadPtr", "IsBadWritePtr", "IsBadHugeReadPtr", "IsBadHugeWritePtr"):
        emu.add_routine(name, _bad_block, _bad_block_routine(emu))
    from . import processes

    def constant(value) -> Callable:  # asked for at the first call, when a new process has its ID
        return lambda address, slot: bytes.fromhex("b8" + struct.pack("<I", value()).hex() + _ret(0))

    for name, value in (("GetProcessHeap", lambda: process_heap(emu)), ("GetACP", lambda: codepages.ansi(emu)),
                        ("GetCurrentProcessId", lambda: processes.process_id(emu))):
        emu.add_routine(name, HANDLERS[name][0], constant(value))
    for name, (handler, nargs, value) in CONSTS.items():
        if HANDLERS[name][0] is handler:  # not replaced since by a handler of its own
            emu.add_routine(name, handler, _plain("b8" + struct.pack("<I", value & 0xFFFFFFFF).hex() + _ret(4 * nargs)))


# ----- strings --------------------------------------------------------------


@api("lstrlenA", 1)
def lstrlenA(emu, s):
    """The string's length, or 0 for NULL or a string that runs into memory that isn't there: lstrlenA catches the
    access violation and returns 0 without setting an error (ReactOS's kernel32, lstring.c; Microsoft documents the
    same guard for lstrcpyA)."""
    if not s:
        return 0
    try:
        return len(emu.cstr(s))
    except UcError:
        return 0


def catches_faults(error: int = 0):
    """For a function that catches an access violation itself and returns 0: `error` is the last error it then sets, if
    it sets one."""
    def wrap(fn):
        @functools.wraps(fn)
        def guarded(emu, *args):
            try:
                return fn(emu, *args)
            except UcError:
                if error:
                    emu.last_error = error
                return 0
        return guarded
    return wrap


# "This function uses structured exception handling (SEH) to catch access violations and other errors. When this function
# catches SEH errors, it returns NULL without null-terminating the string and without notifying the caller of the error"
# (Microsoft Learn, lstrcpyA; lstrcatA and lstrcpynA say the same). lstrcmpA and lstrcmpiA have no such guard.
@api("lstrcpyA", 2)
@catches_faults()
def lstrcpyA(emu, dst, src):
    emu.copy(src, dst, len(emu.cstr(src)) + 1)
    return dst


@api("CompareStringOrdinal", 5)
def CompareStringOrdinal(emu, a, a_length, b, b_length, ignore_case):
    """Compare by UTF-16 code units, in upper case if asked: CSTR_LESS_THAN (1), CSTR_EQUAL (2), CSTR_GREATER_THAN (3)."""
    x, y = (emu.read(p, 2 * (lstrlenW(emu, p) if n == 0xFFFFFFFF else n)).decode("utf-16-le", "surrogatepass")
            for p, n in ((a, a_length), (b, b_length)))
    if ignore_case:
        x, y = ("".join(c.upper() if len(c.upper()) == 1 else c for c in s) for s in (x, y))
    x, y = (s.encode("utf-16-be", "surrogatepass") for s in (x, y))
    return 2 + (x > y) - (x < y)


@api("lstrcatA", 2)
@catches_faults()
def lstrcatA(emu, dst, src):
    emu.copy(src, dst + len(emu.cstr(dst)), len(emu.cstr(src)) + 1)
    return dst


@api("lstrcmpA", 2)
def lstrcmpA(emu, a, b):
    """CompareStringA with no flags, less 2: Windows' word sort (collation.py), not the bytes' order."""
    from . import collation

    return (collation.compare(emu.cstr(a), emu.cstr(b)) - 2) & 0xFFFFFFFF


@api("lstrcmpiA", 2)
def lstrcmpiA(emu, a, b):
    """CompareStringA with NORM_IGNORECASE, less 2 (collation.py)."""
    from . import collation

    return (collation.compare(emu.cstr(a), emu.cstr(b), collation.NORM_IGNORECASE) - 2) & 0xFFFFFFFF


@api("lstrcmpW", 2)
def lstrcmpW(emu, a, b):
    x, y = emu.read(a, 2 * lstrlenW(emu, a)).decode("utf-16-le"), emu.read(b, 2 * lstrlenW(emu, b)).decode("utf-16-le")
    return ((x > y) - (x < y)) & 0xFFFFFFFF


@api("lstrcmpiW", 2)
def lstrcmpiW(emu, a, b):
    x, y = (emu.read(p, 2 * lstrlenW(emu, p)).decode("utf-16-le").lower() for p in (a, b))
    return ((x > y) - (x < y)) & 0xFFFFFFFF


@api("LoadStringA", 4)
def LoadStringA(emu, hinst, uid, buf, size):
    module = emu.module(hinst)
    text = (module.strings if module else emu.strings).get(uid, "").encode("cp1252", "replace")
    if size == 0:
        return 0
    text = text[: size - 1]
    emu.write(buf, text + b"\0")
    return len(text)


@api("LoadStringW", 4)
def LoadStringW(emu, hinst, uid, buf, size):
    """As LoadStringA, in UTF-16. With a size of 0, Windows NT gives a read-only pointer to the string, which isn't
    NUL-terminated, and its length; here a copy stands in for the resource's own text."""
    module = emu.module(hinst)
    text = (module.strings if module else emu.strings).get(uid, "")
    if size == 0:
        emu.put_ptr(buf, emu.alloc_bytes(text.encode("utf-16-le") + b"\0\0") if text else 0)
        return len(text)
    text = text[: size - 1]
    emu.write(buf, text.encode("utf-16-le") + b"\0\0")
    return len(text)


# ----- user interface -------------------------------------------------------


# The buttons of each MB_ type (flags & 0xF), in order; MB_DEFBUTTONn ((flags >> 8) & 0xF) picks the default
MESSAGE_BOX_BUTTONS = {0: (1,), 1: (1, 2), 2: (3, 4, 5), 3: (6, 7, 2), 4: (6, 7), 5: (4, 2), 6: (2, 10, 11)}


@api("MessageBoxA", 4)
def MessageBoxA(emu, hwnd, text, caption, flags):
    """Record the message, and reply as winapi.answer_message says. With no reply given, the user presses Enter: the
    default button's, the first unless MB_DEFBUTTON2/3/4 picks another (IDYES in a Yes/No box).

    With emu.run_modal_dialogs, where modal dialogs run as on Windows, the box's modal loop first delivers what is
    already waiting for the thread (user32.deliver_waiting): messages sent from other threads and messages posted
    before the box was shown are handled before the user can answer, as Windows' MessageBox, a modal dialog, does.
    A WM_QUIT waiting there ends the box before the user answers, and MessageBox returns 0, as Wine's
    DIALOG_DoDialogBox returns a dialog's result that nothing set. The box's own window isn't made, but the activation
    moves as its closing moves it (user32.modal_box_closed)."""
    buttons = MESSAGE_BOX_BUTTONS.get(flags & 0xF, (IDOK,))
    default = buttons[min((flags >> 8) & 0xF, len(buttons) - 1)]
    message = emu.cstr(text).decode("cp1252", "replace") if text else ""
    from . import user32

    if getattr(emu, "run_modal_dialogs", False):
        if not user32.deliver_waiting(emu):
            emu.messages.append(message)
            return 0
    answer = answer_message(emu, message, default)
    user32.modal_box_closed(emu)
    return answer


def answer_message(emu, message: str, default: Optional[int] = IDOK) -> Optional[int]:
    """A message shown to the user: recorded in emu.messages, and answered with the reply emu.message_answers gives
    it, as a driver's script would, or else `default`. emu.message_answers maps a piece of the message's text to a
    reply (IDOK = 1, IDCANCEL = 2, IDYES = 6, IDNO = 7); a list of replies is given in turn, one each time the
    message is shown, the last of them from then on. It is kept outside emu.state, so it survives the restore at
    the start of each open. Used by MessageBoxA and for a program's own message boxes (outlook97.py)."""
    emu.messages.append(message)
    for fragment, answer in getattr(emu, "message_answers", {}).items():
        if fragment in message:
            if isinstance(answer, list):
                return answer.pop(0) if len(answer) > 1 else answer[0]
            return answer
    return default


# ----- misc -----------------------------------------------------------------


@api("GetLastError", 0)
def GetLastError(emu):
    return emu.last_error


@api("GetTickCount", 0)
def GetTickCount(emu):
    """The emulated machine's clock (clock.py), which starts at 0x10000 so runs repeat."""
    from . import clock

    value = clock.ticks(emu)
    clock.advance(emu, clock.READ_COST)
    return value


HANDLERS["timeGetTime"] = HANDLERS["GetTickCount"]


@api("GetTickCount64", 0)
def GetTickCount64(emu):
    """Windows Vista's GetTickCount, the same clock as a 64-bit count."""
    return emu.result64(GetTickCount(emu))


@api("QueryUnbiasedInterruptTime", 1)
def QueryUnbiasedInterruptTime(emu, p):
    """The time since the machine started, in 100-nanosecond units, without the time it spent asleep (which the
    harness's machine never is): GetTickCount's clock. Windows 7 and later."""
    emu.write(p, struct.pack("<Q", GetTickCount(emu) * 10000))
    return 1


@api("QueryPerformanceFrequency", 1)
def QueryPerformanceFrequency(emu, p):
    from . import clock

    emu.write(p, struct.pack("<Q", clock.PERFORMANCE_FREQUENCY))
    return 1


@api("QueryPerformanceCounter", 1)
def QueryPerformanceCounter(emu, p):
    from . import clock

    emu.write(p, struct.pack("<Q", clock.now(emu) * clock.PERFORMANCE_FREQUENCY // 1_000_000))
    clock.advance(emu, clock.READ_COST)
    return 1


# ----- files ----------------------------------------------------------------


def new_handle(emu) -> int:
    """A number for a new kernel handle: a file, token, event, mutex, thread or any other kernel object. Windows
    gives each process one handle table for all of them, so two open objects never share a number. Each process has
    its own table (system.objects, emu.handles); the numbers come from one counter for the whole machine, so a
    number one process holds is never also a handle in another. Windows doesn't define the values (DuplicateHandle's
    handle is only "valid in the context of the target process"), so this is the harness's choice."""
    counter = emu.state.setdefault("kernel_counter", [0x5000])
    handle = counter[0]
    counter[0] += 4
    return handle


def _open(emu, path: str) -> int:
    handle = new_handle(emu)
    emu.handles[handle] = [path, 0]
    return handle


def _read(emu, handle, buf, count) -> int:
    path, pos = emu.handles[handle]
    data = emu.files[path][pos : pos + count]
    emu.write(buf, bytes(data))
    emu.handles[handle][1] = pos + len(data)
    return len(data)


def _write(emu, handle, buf, count) -> Optional[int]:
    """Write `count` bytes at the handle's position: the number written, or None when the disk has no room for the
    file to grow (emu.last_error is then ERROR_DISK_FULL, and nothing is written). Windows 95 instead writes what fits
    and succeeds with the shorter count, as MS-DOS's write (INT 21h AH=40h) does: "The usual cause for AX < CX on
    return is a full disk" (Ralf Brown's Interrupt List). MFC's CFile::Write and the CRT's _write check for it."""
    from . import filesystem

    path, pos = emu.handles[handle]
    file, error = emu.files[path], emu.last_error
    if not filesystem.room_to_grow(emu, path, len(file), max(len(file), pos + count)):
        if not is_windows95(emu):
            return None
        count = max(0, min(count, filesystem.size_that_fits(emu, path, len(file)) - pos))
        emu.last_error = error  # a call that succeeds leaves the last error alone
    if pos > len(file):
        file.extend(bytes(pos - len(file)))
    file[pos : pos + count] = emu.read(buf, count)
    emu.handles[handle][1] = pos + count
    return count


def _seek(emu, handle, offset, origin) -> int:
    path, pos = emu.handles[handle]
    base = {0: 0, 1: pos, 2: emu.files.size(path)}[origin]
    emu.handles[handle][1] = max(0, base + _signed(offset))
    return emu.handles[handle][1]


ERROR_HANDLE_EOF = 38


@api("ReadFile", 5)
def ReadFile(emu, handle, buf, count, p_read, overlapped):
    """Reads at the file pointer, or with an OVERLAPPED at its offset (_start_overlapped). At or past the end of the
    file, a read without an OVERLAPPED succeeds with no bytes, and one with an OVERLAPPED fails with ERROR_HANDLE_EOF,
    as Microsoft's documentation of ReadFile says. The file system fails that read before it starts, so the OVERLAPPED
    isn't written and its event isn't signalled."""
    if handle not in emu.handles:
        return 0
    _start_overlapped(emu, handle, overlapped)
    if locked_against(emu, handle, count, reading=True):
        if p_read:
            emu.put_u32(p_read, 0)
        return 0
    if overlapped and count and emu.handles[handle][1] >= len(emu.files[emu.handles[handle][0]]):
        if p_read:
            emu.put_u32(p_read, 0)
        emu.last_error = ERROR_HANDLE_EOF
        return 0
    if _bad_buffer(emu, buf, count, p_read, ERROR_NOACCESS):
        return 0
    n = _read(emu, handle, buf, count)
    if p_read:
        emu.put_u32(p_read, n)
    _finish_overlapped(emu, overlapped, n)
    return 1


ERROR_NOACCESS, ERROR_INVALID_USER_BUFFER = 998, 1784


def _bad_buffer(emu, buf, count, p_moved, error) -> bool:
    """Whether a file's read or write fails because its buffer isn't all there: the system checks the whole buffer first,
    moves nothing and gives `error`, or ERROR_INVALID_PARAMETER on Windows 95 (Wine's test_read_write, kernel32)."""
    if not count or _readable(emu, buf, count):
        return False
    emu.last_error = 87 if is_windows95(emu) else error
    if p_moved:
        emu.put_u32(p_moved, 0)
    return True


@api("WriteFile", 5)
def WriteFile(emu, handle, buf, count, p_written, overlapped):
    """Writes at the file pointer, or with an OVERLAPPED at its offset (_start_overlapped)."""
    if handle not in emu.handles or _bad_buffer(emu, buf, count, p_written, ERROR_INVALID_USER_BUFFER):
        return 0
    _start_overlapped(emu, handle, overlapped)
    n = None if locked_against(emu, handle, count) else _write(emu, handle, buf, count)
    if p_written:
        emu.put_u32(p_written, n or 0)
    if n is not None:
        _finish_overlapped(emu, overlapped, n)
    return 0 if n is None else 1


# An OVERLAPPED, as emu.unpack reads it: Internal (the status), InternalHigh (the bytes moved), Offset, OffsetHigh and
# hEvent at 16. A read or write with one starts at its offset and completes before the call returns, which Windows
# allows for a handle opened with FILE_FLAG_OVERLAPPED too: the call returns TRUE rather than failing with
# ERROR_IO_PENDING, the status is STATUS_SUCCESS and the event is signalled.


OVERLAPPED = "PPIIP"


def _start_overlapped(emu, handle: int, overlapped: int) -> None:
    if overlapped:
        _, _, low, high, _ = emu.unpack(OVERLAPPED, overlapped)
        emu.handles[handle][1] = low | high << 32


def _finish_overlapped(emu, overlapped: int, moved: int) -> None:
    if overlapped:
        emu.put("PP", overlapped, 0, moved)
        event = emu.unpack(OVERLAPPED, overlapped)[4]
        if event:
            HANDLERS["SetEvent"][0](emu, event)


@api("GetOverlappedResult", 4)
def GetOverlappedResult(emu, handle, overlapped, p_moved, wait):
    """The bytes the read or write moved: every one has completed by the time it returns."""
    emu.put_u32(p_moved, emu.unpack(OVERLAPPED, overlapped)[1])
    return 1


@api("SetFilePointer", 4)
def SetFilePointer(emu, handle, offset, p_high, origin):
    if handle not in emu.handles:
        return 0xFFFFFFFF
    return _seek(emu, handle, offset, origin)


@api("SetEndOfFile", 1)
def SetEndOfFile(emu, handle):
    """The file ends at the file pointer: cut there, or grown to it, which on Windows NT reads back as zeros. Growing
    fails with ERROR_DISK_FULL when the disk has no room."""
    from . import filesystem

    path, pos = emu.handles[handle]
    file = emu.files[path]
    if not filesystem.room_to_grow(emu, path, len(file), pos):
        return 0
    if pos > len(file):
        file.extend(bytes(pos - len(file)))
    else:
        del file[pos:]
    return 1


@api("FlushFileBuffers", 1)
def FlushFileBuffers(emu, handle):
    return 1


@api("CloseHandle", 1)
def CloseHandle(emu, handle):
    from . import security, system

    pooled = security.close_pooled(emu, handle)
    if pooled is not None:
        return pooled
    if system.close(emu, handle):
        return 1
    return 1 if _close_file(emu, handle) else 0


@api("_lread", 3)
def _lread(emu, handle, buf, count):
    if handle not in emu.handles or locked_against(emu, handle, count, reading=True):
        return HFILE_ERROR
    return _read(emu, handle, buf, count)


@api("_lwrite", 3)
def _lwrite(emu, handle, buf, count):
    n = _write(emu, handle, buf, count) if handle in emu.handles and not locked_against(emu, handle, count) else None
    return HFILE_ERROR if n is None else n


@api("_llseek", 3)
def _llseek(emu, handle, offset, origin):
    return _seek(emu, handle, offset, origin) if handle in emu.handles else HFILE_ERROR


@api("_lclose", 1)
def _lclose(emu, handle):
    return 0 if _close_file(emu, handle) else HFILE_ERROR


# Each const() call's handler, argument count and value: install() gives each still registered an x86 routine
CONSTS: Dict[str, Tuple[Callable, int, int]] = {}


def const(name: str, nargs: int, value: int) -> None:
    """Register a call that does nothing and returns a fixed value."""
    def handler(emu, *args):
        return value

    HANDLERS[name] = (handler, nargs)
    CONSTS[name] = (handler, nargs, value)


def _scratch_string(emu, key: str, text: bytes) -> int:
    """A string kept at a fixed address for the life of the emulator."""
    cache = emu.state.setdefault("scratch_strings", {})
    if key not in cache:
        cache[key] = emu.alloc_bytes(text + b"\0")
    return cache[key]


def _copy_out(emu, buf, size, text: bytes) -> int:
    """Copy text into a caller's buffer the way GetXxxDirectoryA does."""
    if size <= len(text):
        return len(text) + 1
    emu.write(buf, text + b"\0")
    return len(text)


# ----- process start-up (C runtime) -----------------------------------------

EXE_PATH = b"C:\\ORGCHART\\ORGCHART.EXE"

# The Windows a machine reports: (major, minor, build, service pack, service pack number). Windows NT 4.0 with Service
# Pack 6 unless the machine sets emu.windows_version, as Outlook 2007's does with Windows XP's Service Pack 2, the
# first Windows that Office 2007 supports, Outlook 2010's with Service Pack 3, the first that Office 2010 supports, and
# Outlook 2013's with Windows 7's Service Pack 1, the first that Office 2013 supports.
NT4 = (4, 0, 1381, "Service Pack 6", 6)
XP_SP2 = (5, 1, 2600, "Service Pack 2", 2)
XP_SP3 = (5, 1, 2600, "Service Pack 3", 3)
WIN7_SP1 = (6, 1, 7601, "Service Pack 1", 1)
WIN10 = (10, 0, 17763, "", 0)  # version 1809, the first that Office 2019 supports
# Windows 95 (4.00.950), with no service pack ("", as Wine's ntdll version table gives the first release). Its platform
# is VER_PLATFORM_WIN32_WINDOWS (1), not VER_PLATFORM_WIN32_NT (2).
WIN95 = (4, 0, 950, "", 0)
VER_PLATFORM_WIN32_WINDOWS, VER_PLATFORM_WIN32_NT = 1, 2
WINDOWS_9X = (WIN95,)
# The functions Windows NT 4.0 doesn't have, and the Windows each first came in: GetProcAddress gives them only on a
# machine that reports that Windows or a later one.
FIRST_IN = {"ProcessIdToSessionId": (5, 0), "CompareStringOrdinal": (6, 0), "SHParseDisplayName": (5, 1),
            "SystemFunction036": (5, 1), "SetProcessDPIAware": (6, 0), "IsProcessDPIAware": (6, 0),
            "AddClipboardFormatListener": (6, 0), "RemoveClipboardFormatListener": (6, 0),
            "RegisterApplicationRecoveryCallback": (6, 0), "UnregisterApplicationRecoveryCallback": (6, 0),
            "RegisterApplicationRestart": (6, 0), "UnregisterApplicationRestart": (6, 0),
            **{name: (5, 1) for name in ("CredReadA", "CredReadW", "CredEnumerateA", "CredEnumerateW", "CredFree")},
            "GetLongPathNameA": (5, 0), "GetLongPathNameW": (5, 0), "RtlGetVersion": (5, 0),
            **{name: (6, 0) for name in ("QueryFullProcessImageNameW", "GetUserPreferredUILanguages",
                                         "GetSystemPreferredUILanguages", "GetFileVersionInfoExW",
                                         "GetFileVersionInfoSizeExW")},
            "RegisterPointerDeviceNotifications": (6, 2), "GetPointerDevices": (6, 2),
            **{name: (6, 0) for name in ("InitOnceExecuteOnce", "InitOnceBeginInitialize", "InitOnceComplete")},
            "GetSystemTimePreciseAsFileTime": (6, 2), "SHGetKnownFolderPath": (6, 0),
            "CoIncrementMTAUsage": (6, 2), "CoDecrementMTAUsage": (6, 2),
            **{name: (6, 0) for name in ("CreateThreadpoolWait", "SetThreadpoolWait", "WaitForThreadpoolWaitCallbacks",
                                         "CloseThreadpoolWait", "CreateThreadpoolTimer", "SetThreadpoolTimer",
                                         "WaitForThreadpoolTimerCallbacks", "CloseThreadpoolTimer")},
            "GetFinalPathNameByHandleW": (6, 0), "GetPhysicallyInstalledSystemMemory": (6, 0),
            "GetLogicalProcessorInformation": (5, 1), "SetCoalescableTimer": (6, 2),
            "GetProcessMitigationPolicy": (6, 2), "SetProcessMitigationPolicy": (6, 2),
            "GetUserDefaultUILanguage": (5, 0), "MsgWaitForMultipleObjectsEx": (5, 0), "QueueUserWorkItem": (5, 0),
            "CreateMemoryResourceNotification": (5, 1), "QueryMemoryResourceNotification": (5, 1),
            # Windows XP Service Pack 2's
            "EncodePointer": (5, 1), "DecodePointer": (5, 1), "IsWow64Process": (5, 1),
            "InitializeSListHead": (5, 1), "InterlockedPushEntrySList": (5, 1), "InterlockedPopEntrySList": (5, 1),
            "InterlockedFlushSList": (5, 1), "QueryDepthSList": (5, 1), "GetThreadIOPendingFlag": (5, 1),
            # Windows 2000's
            "GetSystemPowerStatus": (5, 0), "CheckTokenMembership": (5, 0), "CoGetObjectContext": (5, 0), "SHGetFolderPathA": (5, 0), "SHGetFolderPathW": (5, 0), "EnumUILanguagesA": (5, 0), "EnumUILanguagesW": (5, 0), "AddAccessAllowedAceEx": (5, 0), "AddAccessDeniedAceEx": (5, 0),
            # Windows XP Service Pack 2's COM
            "CoRegisterInitializeSpy": (5, 1), "CoRevokeInitializeSpy": (5, 1),
            # Windows XP's activation contexts
            **{name: (5, 1) for name in (
                "CreateActCtxA", "CreateActCtxW", "AddRefActCtx", "ReleaseActCtx", "ActivateActCtx", "DeactivateActCtx",
                "GetCurrentActCtx", "QueryActCtxW", "FindActCtxSectionStringA", "FindActCtxSectionStringW",
                "FindActCtxSectionGuid")}}


# What Windows 95 doesn't have that Windows NT 4.0 does: GetProcAddress gives none of these there. GetFileAttributesEx
# and IsDebuggerPresent came with Windows 98 and NT 4.0, the display monitor functions with Windows 98 and 2000, and
# SwitchToThread with NT 4.0 alone (Microsoft's requirements for each).
NOT_IN_WINDOWS_95 = {"GetFileAttributesExA", "GetFileAttributesExW", "IsDebuggerPresent", "MonitorFromWindow",
                     "MonitorFromPoint", "MonitorFromRect", "EnumDisplayMonitors", "GetMonitorInfoA", "GetMonitorInfoW",
                     "SwitchToThread"}
# The Unicode functions Windows 95 implements (Microsoft's KB Q125671, "Unicode Functions Supported by Windows 95"):
# the rest of KERNEL32's, USER32's, GDI32's and ADVAPI32's W functions are there, but "implemented as stubs that simply
# return an error value" (the Win32 SDK's "Windows 95 General Limitations"): the C run-time's __crtGetLocaleInfoA and
# __crtGetEnvironmentStrings, for one, take ERROR_CALL_NOT_IMPLEMENTED from them as the sign to use the A functions.
WINDOWS95_UNICODE = {"EnumResourceLanguagesW", "EnumResourceNamesW", "EnumResourceTypesW", "ExtTextOutW",
                     "FindResourceW", "FindResourceExW", "GetCharWidthW", "GetCommandLineW", "GetTextExtentExPointW",
                     "GetTextExtentPoint32W", "GetTextExtentPointW", "lstrlenW", "MessageBoxExW", "MessageBoxW",
                     "TextOutW"}
# The modules whose handlers stand in for KERNEL32, USER32, GDI32 and ADVAPI32
SYSTEM_HANDLER_MODULES = ("winapi", "kernel", "filesystem", "system", "threads", "processes", "user32", "gdi32",
                          "registry", "security")
ERROR_CALL_NOT_IMPLEMENTED = 120
# The error value of the stubs whose function doesn't fail with 0: a handle that is INVALID_HANDLE_VALUE, a file's
# attributes, and the registry's, which return the error itself
_STUB_ERROR_VALUES = {"CreateFileW": 0xFFFFFFFF, "FindFirstFileW": 0xFFFFFFFF,
                      "FindFirstChangeNotificationW": 0xFFFFFFFF, "GetFileAttributesW": 0xFFFFFFFF}


def _windows95_unicode_stubs(emu) -> None:
    """Make every W function of KERNEL32, USER32, GDI32 and ADVAPI32 that Windows 95 doesn't implement
    (WINDOWS95_UNICODE) its stub there: it does nothing and fails with ERROR_CALL_NOT_IMPLEMENTED, returning 0,
    INVALID_HANDLE_VALUE or the error itself (a registry function's)."""
    import re

    for name, (handler, nargs) in list(emu.handlers.items()):
        module = getattr(handler, "__module__", "").rsplit(".", 1)[-1]
        if (not re.search(r"[a-z0-9]W$", name) or name in WINDOWS95_UNICODE or module not in SYSTEM_HANDLER_MODULES
                or getattr(handler, "windows95_stub", False)):
            continue
        value = ERROR_CALL_NOT_IMPLEMENTED if name.startswith("Reg") else _STUB_ERROR_VALUES.get(name, 0)

        def stub(emu, *args, _name=name, _value=value):
            emu.last_error = ERROR_CALL_NOT_IMPLEMENTED
            emu.events.append(("Windows95Stub", _name))
            return _value
        stub.windows95_stub = True
        emu.handlers[name] = (stub, nargs)


def windows_version(emu) -> tuple:
    return emu.__dict__.get("windows_version", NT4)


def windows_platform(emu) -> int:
    """VER_PLATFORM_WIN32_WINDOWS for Windows 95, VER_PLATFORM_WIN32_NT for the others."""
    return VER_PLATFORM_WIN32_WINDOWS if windows_version(emu) in WINDOWS_9X else VER_PLATFORM_WIN32_NT


def is_windows95(emu) -> bool:
    return windows_platform(emu) == VER_PLATFORM_WIN32_WINDOWS


def report_windows(emu, version: tuple) -> None:
    """Make the machine report `version`, such as XP_SP2: in GetVersion and GetVersionEx, and in the PEB's
    OSMajorVersion, OSMinorVersion, OSBuildNumber and OSCSDVersion, which programs read themselves. On Windows 95
    (WIN95) the W functions it doesn't implement become its stubs (_windows95_unicode_stubs) and GetProcAddress
    finds none of NOT_IN_WINDOWS_95. Windows 95 has no PEB of NT's kind, but the fields are written there too, as
    nothing on it reads them."""
    from .emu import PEB_BASE

    emu.windows_version = version
    major, minor, build, _, number = version
    emu.write(PEB_BASE + emu.arch.peb_version, struct.pack("<IIHH", major, minor, build, number << 8))
    if version in WINDOWS_9X:
        _windows95_unicode_stubs(emu)


@api("GetVersion", 0)
def GetVersion(emu):
    """The version, minor version in the next byte, and build in the high word, as Windows NT gives them. Windows 95
    gives no build: the high word's top two bits are set instead (0xC0000004), as Wine's GetVersion makes it from the
    platform, (dwPlatformId ^ 2) << 14."""
    major, minor, build = windows_version(emu)[:3]
    if is_windows95(emu):
        return major | minor << 8 | (VER_PLATFORM_WIN32_WINDOWS ^ 2) << 30
    return major | minor << 8 | build << 16


ERROR_INSUFFICIENT_BUFFER = 122


def _version_info(emu, p, wide: bool) -> int:
    """OSVERSIONINFO, or OSVERSIONINFOEX when dwOSVersionInfoSize says so (156 bytes, or 284 for the wide one):
    the service pack's number, no suites, and VER_NT_WORKSTATION. Windows 95 has only OSVERSIONINFO (Microsoft's
    OSVERSIONINFOEX needs Windows NT 4.0 with Service Pack 6), so another size fails there with
    ERROR_INSUFFICIENT_BUFFER, as Wine's GetVersionExA fails a size it doesn't know; its dwBuildNumber holds the major
    and minor versions in the high word (0x040003B6 for 4.00.950, as in Wine's table), and its platform is
    VER_PLATFORM_WIN32_WINDOWS."""
    major, minor, build, service_pack, number = windows_version(emu)
    size = emu.u32(p)
    platform = windows_platform(emu)
    if platform == VER_PLATFORM_WIN32_WINDOWS:
        if size != (276 if wide else 148):
            emu.last_error = ERROR_INSUFFICIENT_BUFFER
            return 0
        build |= major << 24 | minor << 16
    emu.write(p + 4, struct.pack("<IIII", major, minor, build, platform))
    text = (service_pack.encode("utf-16-le") + b"\0\0") if wide else (service_pack.encode("cp1252") + b"\0")
    emu.write(p + 20, text)
    extra = 20 + (256 if wide else 128)
    if size >= extra + 8:
        emu.write(p + extra, struct.pack("<HHHBB", number, 0, 0, 1, 0))
    return 1


# VerSetConditionMask's types, by the place each one's three bits have in the mask, and the conditions.
VER_MINORVERSION, VER_MAJORVERSION, VER_BUILDNUMBER, VER_PLATFORMID = 0x1, 0x2, 0x4, 0x8
VER_SERVICEPACKMINOR, VER_SERVICEPACKMAJOR, VER_SUITENAME, VER_PRODUCT_TYPE = 0x10, 0x20, 0x40, 0x80
VER_EQUAL, VER_GREATER, VER_GREATER_EQUAL, VER_LESS, VER_LESS_EQUAL, VER_AND, VER_OR = range(1, 8)
ERROR_BAD_ARGUMENTS, ERROR_OLD_WIN_VERSION = 160, 1150


def _condition_mask(emu, args) -> tuple:
    """A 64-bit argument and those after it: two words on a 32-bit machine and one register on a 64-bit one."""
    return (args[0], *args[1:]) if emu.arch.bits == 64 else (args[0] | args[1] << 32, *args[2:])


@api("VerSetConditionMask", 4)
def VerSetConditionMask(emu, *args):
    """The mask with a condition added for one type of version information: the highest one named, as Wine's takes it.
    Windows 2000 and later."""
    mask, types, condition = _condition_mask(emu, args)[:3]
    if types & 0xFF:
        mask |= (condition & 7) << 3 * ((types & 0xFF).bit_length() - 1)
    return emu.result64(mask)


def _compares(actual: int, wanted: int, condition: int) -> bool:
    return {VER_EQUAL: actual == wanted, VER_GREATER: actual > wanted, VER_GREATER_EQUAL: actual >= wanted,
            VER_LESS: actual < wanted, VER_LESS_EQUAL: actual <= wanted}.get(condition, False)


def _next_condition(last: int, condition: int) -> tuple:
    """The condition for the next part of a version, and the one to remember: once a part has asked for greater or
    less, a later part can't ask for the opposite, and is compared as the earlier one was (Wine's
    version_update_condition)."""
    if last == 0 or last == VER_EQUAL and VER_EQUAL <= condition <= VER_LESS_EQUAL:
        return (condition, condition) if condition else (0, 0x10)
    allowed = {VER_GREATER: (VER_EQUAL, VER_GREATER, VER_GREATER_EQUAL), VER_LESS: (VER_EQUAL, VER_LESS, VER_LESS_EQUAL)}
    allowed[VER_GREATER_EQUAL], allowed[VER_LESS_EQUAL] = allowed[VER_GREATER], allowed[VER_LESS]
    if condition in allowed.get(last, ()):
        return condition, last
    return last & 0xF, last if condition else last | 0x10


def _verify_version(emu, p, types: int, mask: int, wide: bool) -> int:
    """VerifyVersionInfo as Wine's RtlVerifyVersionInfo does it: the product type, suites, platform and build must
    each meet their condition; then the major and minor versions and the service pack's are compared in that order,
    the next one only when the one before is equal. ERROR_OLD_WIN_VERSION when the machine doesn't meet them."""
    def bits(kind):
        return mask >> 3 * (kind.bit_length() - 1) & 7

    def fail(error):
        emu.last_error = error
        return 0

    if not types or not mask:
        return fail(ERROR_BAD_ARGUMENTS)
    major, minor, build, _, service_pack = windows_version(emu)
    wanted = struct.unpack("<IIII", emu.read(p + 4, 16))
    pack_major, pack_minor, suites, product = struct.unpack("<HHHB", emu.read(p + (276 if wide else 148), 7))
    if types & VER_PRODUCT_TYPE and not _compares(1, product, bits(VER_PRODUCT_TYPE)):  # VER_NT_WORKSTATION
        return fail(ERROR_OLD_WIN_VERSION)
    if types & VER_SUITENAME:  # the machine has no suites
        if bits(VER_SUITENAME) not in (VER_AND, VER_OR):
            return fail(ERROR_BAD_ARGUMENTS)
        if suites:
            return fail(ERROR_OLD_WIN_VERSION)
    for kind, actual, value in ((VER_PLATFORMID, windows_platform(emu), wanted[3]), (VER_BUILDNUMBER, build, wanted[2])):
        if types & kind and not _compares(actual, value, bits(kind)):
            return fail(ERROR_OLD_WIN_VERSION)
    met, last = True, 0
    for kind, actual, value in ((VER_MAJORVERSION, major, wanted[0]), (VER_MINORVERSION, minor, wanted[1]),
                                (VER_SERVICEPACKMAJOR, service_pack, pack_major), (VER_SERVICEPACKMINOR, 0, pack_minor)):
        if types & kind:
            condition, last = _next_condition(last, bits(kind))
            met = _compares(actual, value, condition)
            if actual != value or not VER_EQUAL <= condition <= VER_LESS_EQUAL:
                break
    return 1 if met else fail(ERROR_OLD_WIN_VERSION)


@api("VerifyVersionInfoA", 4)
def VerifyVersionInfoA(emu, p, types, *mask):
    return _verify_version(emu, p, types, _condition_mask(emu, mask)[0], False)


@api("VerifyVersionInfoW", 4)
def VerifyVersionInfoW(emu, p, types, *mask):
    return _verify_version(emu, p, types, _condition_mask(emu, mask)[0], True)


PRODUCT_PROFESSIONAL = 0x30


@api("GetProductInfo", 5)
def GetProductInfo(emu, major, minor, sp_major, sp_minor, p_type):
    """The edition of Windows: Professional (PRODUCT_PROFESSIONAL), the workstation with no suites that
    GetVersionEx describes, whatever version the caller names. Windows Vista and later."""
    emu.put_u32(p_type, PRODUCT_PROFESSIONAL)
    return 1


@api("SetErrorMode", 1)
def SetErrorMode(emu, mode):
    """The process's error mode (SEM_FAILCRITICALERRORS 0x1, SEM_NOGPFAULTERRORBOX 0x2, SEM_NOALIGNMENTFAULTEXCEPT
    0x4, SEM_NOOPENFILEERRORBOX 0x8000), which starts at 0. Returns the one before. Recorded as ("SetErrorMode",
    mode)."""
    previous = emu.state.get("error_mode", 0)
    emu.state["error_mode"] = mode & 0x8007
    emu.events.append(("SetErrorMode", mode))
    return previous
const("SetHandleCount", 1, 255)


@api("GetFileType", 1)
def GetFileType(emu, handle):
    """FILE_TYPE_DISK (1) for an open file, and FILE_TYPE_CHAR (2), a console, for the standard handles and any other
    handle."""
    return 1 if handle in emu.handles else 2

const("SetStdHandle", 2, 1)
@api("GetACP", 0)
def GetACP(emu):
    """The machine's ANSI code page: 1252 on US English Windows, 932 on Japanese (codepages.ansi)."""
    from . import codepages

    return codepages.ansi(emu)


@api("GetOEMCP", 0)
def GetOEMCP(emu):
    """The machine's OEM code page: 437 on US English Windows, 932 on Japanese (codepages.oem)."""
    from . import codepages

    return codepages.oem(emu)


const("FreeLibrary", 1, 1)
ERROR_PROC_NOT_FOUND = 127


@api("GetProcAddress", 2)
def GetProcAddress(emu, module, name):
    """A function's address, or 0 with ERROR_PROC_NOT_FOUND, which programs check to tell a function that this
    version of Windows doesn't have from a failure."""
    address = _get_proc_address(emu, module, name)
    if not address:
        emu.last_error = ERROR_PROC_NOT_FOUND
    return address


def _get_proc_address(emu, module, name):
    """The program looks up its own exports (the layout handlers, for one), and the functions of fake modules."""
    for module_name in FAKE_MODULES:
        if module and module == _fake_module_handle(module_name):
            key = emu.cstr(name).decode("cp1252") if name >= 0x10000 else name
            if isinstance(key, int):
                # By ordinal: the function the real DLL gives that ordinal (ORDINAL_NAMES), as an import by ordinal
                # finds it.
                key = ORDINAL_NAMES.get(module_name.rsplit(".", 1)[0], {}).get(key, key)
            entry = FAKE_MODULES[module_name].get(key)
            if entry is None:
                emu.events.append(("GetProcAddress", module_name, key, 0))
                return 0
            stubs = emu.__dict__.setdefault("_fake_module_stubs", {})
            if (module_name, key) not in stubs:
                stubs[(module_name, key)] = emu.add_stub(module_name, key, entry[0], entry[1])
            return stubs[(module_name, key)]
    system = system_module_name(module)
    if system:
        from .emu import ordinal_name

        key = name if name < 0x10000 else emu.cstr(name).decode("cp1252")
        handler = emu.handlers.get(key if isinstance(key, str) else ordinal_handler_name(emu.handlers, system, key))
        if key in FIRST_IN and windows_version(emu)[:2] < FIRST_IN[key]:
            handler = None
        if key in NOT_IN_WINDOWS_95 and is_windows95(emu):
            handler = None
        stubs = emu.__dict__.setdefault("_system_stubs", {})
        if handler is None and (key in real_exports(system) or
                                windows_version(emu)[:2] >= LATER_EXPORTS.get((system, key), (99, 0))):
            # The real DLL has it, so Windows gives its address; it is only an error if it is called.
            if (system, key) not in stubs:
                stubs[(system, key)] = emu.import_slot(system, key)
            return stubs[(system, key)]
        if handler is None:
            emu.events.append(("GetProcAddress", system, key, 0))
            return 0
        if (system, key) not in stubs:
            function = key if isinstance(key, str) else ordinal_handler_name(emu.handlers, system, key)
            stubs[(system, key)] = emu.looked_up(function, emu.add_stub(system, function, handler[0], handler[1]))
        return stubs[(system, key)]
    loaded = emu.module(module)
    if loaded:
        key = name if name < 0x10000 else emu.cstr(name).decode("cp1252")
        address = loaded.exports.get(key, 0)
        emu.events.append(("GetProcAddress", loaded.names[0], key, address))
        return address
    if module not in (0, emu.base):
        return 0
    exports = emu.__dict__.setdefault("_exports", None)
    if exports is None:
        exports = emu._exports = {}
        from .emu import export_table

        for ordinal, exported, rva, _ in export_table(emu.pe):  # most programs have none
            exports[ordinal] = emu.base + rva
            if exported:
                exports[exported] = emu.base + rva
    key = name if name < 0x10000 else emu.cstr(name).decode("cp1252")
    address = exports.get(key, 0)
    emu.events.append(("GetProcAddress", key, address))
    return address


@api("GetStdHandle", 1)
def GetStdHandle(emu, which):
    return {0xFFFFFFF6: 0x10, 0xFFFFFFF5: 0x14, 0xFFFFFFF4: 0x18}.get(which, INVALID_HANDLE_VALUE)


@api("GetCommandLineA", 0)
def GetCommandLineA(emu):
    return _scratch_string(emu, "cmdline", emu.command_line)


@api("GetCommandLineW", 0)
def GetCommandLineW(emu):
    """The same command line as GetCommandLineA, in UTF-16."""
    return _scratch_string(emu, "cmdlinew", emu.command_line.decode("cp1252").encode("utf-16-le") + b"\0")


# The environment a process starts with. Each process has its own copy (environment), which
# SetEnvironmentVariable changes; GetEnvironmentStrings's block and GetEnvironmentVariable read it.
ENVIRONMENT = {"PATH": "C:\\WINDOWS"}
ERROR_ENVVAR_NOT_FOUND = 203


def environment(emu) -> Dict[str, str]:
    return emu.state.setdefault("environment", dict(ENVIRONMENT))


def _set_environment_variable(emu, name: str, value: Optional[str]) -> int:
    """Sets the variable, or with no value removes it. Names are compared without regard to case."""
    variables = environment(emu)
    for key in [key for key in variables if key.upper() == name.upper()]:
        del variables[key]
    if value is not None:
        variables[name] = value
    return 1


@api("SetEnvironmentVariableA", 2)
def SetEnvironmentVariableA(emu, name, value):
    return _set_environment_variable(emu, emu.cstr(name).decode("cp1252"),
                                     emu.cstr(value).decode("cp1252") if value else None)


@api("SetEnvironmentVariableW", 2)
def SetEnvironmentVariableW(emu, name, value):
    from .kernel import _w

    return _set_environment_variable(emu, _w(emu, name) or "", (_w(emu, value) or "") if value else None)


@api("GetEnvironmentStrings", 0)
def GetEnvironmentStrings(emu):
    block = b"".join(f"{name}={value}".encode("cp1252") + b"\0" for name, value in environment(emu).items())
    return _scratch_string(emu, "env", block)  # with the NUL _scratch_string adds, a double NUL ends the block


@api("GetEnvironmentVariableA", 3)
def GetEnvironmentVariableA(emu, name, buf, size):
    """The variable's value and its length, or if `buf` is too small the size it needs, counting the NUL; 0 with
    ERROR_ENVVAR_NOT_FOUND for a variable that isn't set."""
    wanted = emu.cstr(name).decode("cp1252").upper()
    value = next((value for key, value in environment(emu).items() if key.upper() == wanted), None)
    if value is None:
        emu.last_error = ERROR_ENVVAR_NOT_FOUND
        return 0
    data = value.encode("cp1252")
    if len(data) + 1 > size:
        return len(data) + 1
    emu.write(buf, data + b"\0")
    return len(data)


@api("GetEnvironmentVariableW", 3)
def GetEnvironmentVariableW(emu, name, buf, size):
    """GetEnvironmentVariableA in characters of UTF-16."""
    from .kernel import _w

    wanted = (_w(emu, name) or "").upper()
    value = next((value for key, value in environment(emu).items() if key.upper() == wanted), None)
    if value is None:
        emu.last_error = ERROR_ENVVAR_NOT_FOUND
        return 0
    data = value.encode("utf-16-le")
    if len(data) // 2 + 1 > size:
        return len(data) // 2 + 1
    emu.write(buf, data + b"\0\0")
    return len(data) // 2


def _expand(emu, text: str) -> str:
    """Each %NAME% of a variable that is set replaced by its value; a name that isn't set, and a lone %, stay as they
    are, as Windows leaves them."""
    variables = {key.upper(): value for key, value in environment(emu).items()}
    out, i = [], 0
    while i < len(text):
        end = text.find("%", i + 1) if text[i] == "%" else -1
        if end > i + 1 and text[i + 1:end].upper() in variables:
            out.append(variables[text[i + 1:end].upper()])
            i = end + 1
        elif end > i:
            out.append(text[i:end])
            i = end
        else:
            out.append(text[i])
            i += 1
    return "".join(out)


@api("ExpandEnvironmentStringsW", 3)
def ExpandEnvironmentStringsW(emu, src, dst, size):
    """The expanded text, and its length in characters with the NUL; when that's more than `size`, only the length."""
    from .kernel import _w

    text = _expand(emu, _w(emu, src) or "")
    if dst and len(text) + 1 <= size:
        emu.write(dst, (text + "\0").encode("utf-16-le"))
    return len(text) + 1


@api("ExpandEnvironmentStringsA", 3)
def ExpandEnvironmentStringsA(emu, src, dst, size):
    """ExpandEnvironmentStringsW in bytes of the ANSI code page."""
    text = _expand(emu, emu.cstr(src).decode("cp1252")).encode("cp1252", "replace")
    if dst and len(text) + 1 <= size:
        emu.write(dst, text + b"\0")
    return len(text) + 1


@api("GetStartupInfoA", 1)
def GetStartupInfoA(emu, p):
    emu.put("I3P8IHHP3P", p, emu.arch.layout("I3P8IHHP3P").size, *[0] * 17)


HANDLERS["GetStartupInfoW"] = HANDLERS["GetStartupInfoA"]  # the same STARTUPINFO, whose strings are all null


@api("GetModuleHandleA", 1)
def GetModuleHandleA(emu, name):
    if name == 0:
        return emu.base
    if emu.cstr(name).decode("cp1252", "replace").upper().split(".")[0] == "COMCTL32":
        return COMCTL32_MODULE
    text = emu.cstr(name).decode("cp1252").upper()
    module = emu.module_named(text)
    if module:
        return module.base
    if text.startswith(emu.module_names):
        return emu.base
    key = _module_key(text)
    if key in emu.state.get("fake_modules_loaded", ()):  # a fake module has a handle once it is loaded, as on Windows
        return _fake_module_handle(key)
    return system_module_handle(text)


@api("GetModuleFileNameA", 3)
def GetModuleFileNameA(emu, module, buf, size):
    return _put_ansi_name(emu, module_file_name(emu, module), buf, size)


def module_file_name(emu, module) -> bytes:
    """The full path of the program (module 0 or its base) or of a loaded DLL: the path it was loaded by, else where
    Windows looks for a DLL by its name (the program's folder, the system folder, Windows' and the PATH), else the one
    place on the machine that has it, else the program's folder."""
    from . import filesystem

    loaded = emu.module(module) if module else None
    if loaded is None or not getattr(loaded, "file_name", ""):
        return emu.module_path
    found = loaded.loaded_from or filesystem.search_path(emu, "", loaded.file_name, "")
    if not found:
        places = [path for path in emu.files if path.upper().endswith("\\" + loaded.file_name)]
        found = places[0] if len(places) == 1 else ""
    if found:
        return emu.state.get("file_spelling", {}).get(found.upper(), found).encode("cp1252")
    folder = emu.module_path.replace(b"/", b"\\").rsplit(b"\\", 1)[0]
    return folder + b"\\" + loaded.file_name.encode("cp1252")


def _put_ansi_name(emu, text: bytes, buf, size) -> int:
    """GetModuleFileName's copy: at most size-1 characters and a NUL (Windows 95 and NT 4.0 both end it)."""
    if not size:
        return 0
    text = text[: size - 1]
    emu.write(buf, text + b"\0")
    return len(text)


@api("GetModuleFileNameW", 3)
def GetModuleFileNameW(emu, module, buf, size):
    if not size:
        return 0
    text = module_file_name(emu, module).decode("cp1252")[: size - 1]
    emu.write(buf, (text + "\0").encode("utf-16-le"))
    return len(text)


def code_page(emu, cp: int) -> int:
    """The code page a code page argument names: CP_ACP (0) and CP_THREAD_ACP (3) are the machine's ANSI code
    page, CP_OEMCP (1) its OEM code page, CP_MACCP (2) 10000 (Mac Roman)."""
    from . import codepages

    return {0: codepages.ansi(emu), 3: codepages.ansi(emu), 1: codepages.oem(emu), 2: 10000}.get(cp, cp)


@api("GetCPInfo", 2)
def GetCPInfo(emu, codepage, p):
    """CPINFO: MaxCharSize, DefaultChar ('?' in each code page modelled) and LeadByte, the lead byte ranges as
    (first, last) pairs ended by two zero bytes (Microsoft's CPINFO; 0x81-0x9F and 0xE0-0xFC for 932). A single-byte
    code page has MaxCharSize 1 and no lead bytes."""
    from . import codepages

    cp = code_page(emu, codepage)
    ranges = b"".join(bytes(r) for r in codepages.LEAD_BYTES.get(cp, ())) if codepages.installed(emu, cp) else b""
    emu.write(p, struct.pack("<I", codepages.max_char_size(cp)) + b"?\0" + ranges.ljust(12, b"\0"))
    return 1


MEM_COMMIT, MEM_RESERVE, MEM_DECOMMIT, MEM_RELEASE, MEM_FREE = 0x1000, 0x2000, 0x4000, 0x8000, 0x10000
MEM_PRIVATE, MEM_MAPPED, MEM_IMAGE = 0x20000, 0x40000, 0x1000000
PAGE_NOACCESS, PAGE_READWRITE = 0x01, 0x04


def regions(emu) -> list:
    """Virtual memory the program reserved: [base, size, {page: protection of a committed page}, type, allocation
    protection], as VirtualQuery reports it."""
    return emu.state.setdefault("virtual_regions", [])


def _region(emu, addr):
    return next((r for r in regions(emu) if r[0] <= addr < r[0] + r[1]), None)


def _reserve_at(emu, addr, size, protect):
    """The region for a reservation of [addr, addr + size), or None if the range isn't free."""
    from .emu import USER_SPACE_END, USER_SPACE_START

    base, end = addr & ~0xFFFF, (addr + size + 0xFFF) & ~0xFFF
    if not size or base < USER_SPACE_START or end > USER_SPACE_END or emu._free_base(base, end - base) != base:
        return None
    emu.map_memory(base, end - base)
    emu.reservations[base] = end - base
    regions(emu).append([base, end - base, {}, MEM_PRIVATE, protect])
    return regions(emu)[-1]


@api("VirtualAlloc", 4)
def VirtualAlloc(emu, addr, size, kind, protect):
    """Reserves on 64 KB boundaries and commits whole pages, as Windows does. Committed pages read as zeros the
    first time. A reservation at an address asked for starts at the 64 KB boundary below it, and fails if anything in
    its range is taken. A size larger than the address space left fails with ERROR_NOT_ENOUGH_MEMORY."""
    if size >= USER_SPACE_END:
        emu.last_error = ERROR_NOT_ENOUGH_MEMORY
        return 0
    if addr:
        region = _region(emu, addr)
        if region is None and kind & MEM_RESERVE:
            region = _reserve_at(emu, addr, size, protect)
        if region is None:
            emu.last_error = 487  # ERROR_INVALID_ADDRESS
            return 0
        start, end = addr & ~0xFFF, (addr + size + 0xFFF) & ~0xFFF
        if kind & MEM_COMMIT:
            for page in range(start, end, 0x1000):
                if page not in region[2] and region[3] == MEM_PRIVATE:
                    emu.write(page, bytes(0x1000))
                region[2][page] = protect
        return start
    size = (size + 0xFFF) & ~0xFFF
    try:
        block = emu.alloc(size + 0xFFFF, zero=False)
    except MemoryError:
        emu.last_error = ERROR_NOT_ENOUGH_MEMORY
        return 0
    base = (block + 0xFFFF) & ~0xFFFF
    committed = {}
    if kind & MEM_COMMIT:
        emu.write(base, bytes(size))
        committed = {page: protect for page in range(base, base + size, 0x1000)}
    regions(emu).append([base, size, committed, MEM_PRIVATE, protect])
    return base


@api("VirtualFree", 3)
def VirtualFree(emu, addr, size, kind):
    region = _region(emu, addr)
    if region is None:
        emu.last_error = 487
        return 0
    if kind & MEM_RELEASE:
        if addr != region[0] or size:
            emu.last_error = 87  # ERROR_INVALID_PARAMETER
            return 0
        regions(emu).remove(region)
        if addr in emu.reservations:
            emu.unmap_memory(addr, emu.reservations.pop(addr))
        return 1
    start, end = addr & ~0xFFF, (addr + size + 0xFFF) & ~0xFFF
    if not size:
        start, end = region[0], region[0] + region[1]
    for page in range(start, end, 0x1000):
        region[2].pop(page, None)
    return 1


@api("VirtualQuery", 3)
def VirtualQuery(emu, addr, p, size):
    """MEMORY_BASIC_INFORMATION for the run of pages at addr with the same state. Memory the harness maps itself
    (the program's image, the stack, the heap) shows as committed read-write memory."""
    region = _region(emu, addr)
    page = addr & ~0xFFF
    if region is None:
        images = [emu.base] + list(emu.modules)
        for begin, end, _ in emu.regions():
            if begin <= addr <= end:
                kind, prot = (MEM_IMAGE, 0x40) if begin in images else (MEM_PRIVATE, PAGE_READWRITE)
                return emu.put("PPIP3I", p, page, begin, prot, end + 1 - page, MEM_COMMIT, prot, kind)
        return emu.put("PPIP3I", p, page, 0, 0, 0x10000 - (addr & 0xFFFF), MEM_FREE, PAGE_NOACCESS, 0)
    protection, last = region[2].get, region[0] + region[1]
    protect = protection(page)  # None for a page that is only reserved
    end = page
    while end < last and protection(end) == protect:
        end += 0x1000
    return emu.put("PPIP3I", p, page, region[0], region[4], end - page, MEM_RESERVE if protect is None else MEM_COMMIT,
                   protect or 0, region[3])


const("VirtualLock", 2, 1)
const("VirtualUnlock", 2, 1)


@api("VirtualProtect", 4)
def VirtualProtect(emu, addr, size, protect, p_old):
    if protect & 0xCC:  # one of the four that allow writing
        emu.writable_stubs(addr, addr + size)
    if protect & 0xF0:  # one of the four that allow running code
        emu.small_blocks.may_hold_code(addr, addr + size)
    region = _region(emu, addr)
    old = region[2].get(addr & ~0xFFF, 0) if region else 0x40
    if region:
        for page in range(addr & ~0xFFF, (addr + size + 0xFFF) & ~0xFFF, 0x1000):
            if page in region[2]:
                region[2][page] = protect
    if p_old:
        emu.put_u32(p_old, old)
    return 1


@api("FlushInstructionCache", 3)
def FlushInstructionCache(emu, process, base, size):
    """Drops the translations of the code in the range, or all of them without one. A program calls it after writing
    code: Outlook 2013's MSO.DLL does, in memory it asks VirtualAlloc for."""
    if base and size:
        emu.drop_code(base, base + size)
    else:
        emu.flush_code()
    return 1


# ----- file mappings ------------------------------------------------------------------------------------------------
# A section is a kernel object (system.objects) holding its memory in a host buffer. Each view maps that buffer into
# the emulated address space (Unicorn's mem_map_ptr), at the address asked for or a free one, so every view shows the
# same bytes, as on Windows. A file's section starts as the file's bytes and writes them back when a view is flushed
# or unmapped. With SEC_RESERVE the view's pages start reserved, and VirtualAlloc commits them.
FILE_MAP_WRITE = 0x2
SEC_RESERVE, SEC_COMMIT = 0x4000000, 0x8000000
# Where views go when the program doesn't ask for an address: the lowest free 64 KB boundary, as Windows NT puts a
# view (MiFindEmptyAddressRange searches up from MM_LOWEST_USER_ADDRESS unless MEM_TOP_DOWN is asked for).
VIEW_AREA = 0x10000


def _section_buffer(emu, section):
    import ctypes

    if section.get("buffer") is None:
        size = (section["size"] + 0xFFFF) & ~0xFFFF or 0x10000
        buffer = (ctypes.c_char * size)()
        if section.get("path") is not None:
            data = bytes(emu.files.get(section["path"], b""))[:section["size"]]
            ctypes.memmove(buffer, data, len(data))
        section["buffer"] = buffer  # each view keeps it alive too (map_memory), until it is unmapped
    return section["buffer"]


def _create_mapping(emu, file, protect, size_high, size_low, name, wide):
    from . import system

    size = (size_high << 32) | size_low
    path = None
    if file != INVALID_HANDLE_VALUE:
        if file not in emu.handles:
            emu.last_error = 6
            return 0
        path = emu.handles[file][0]
        size = size or len(emu.files.get(path, b""))
        if size > len(emu.files[path]):
            emu.files[path].extend(bytes(size - len(emu.files[path])))  # a writable section grows the file
    elif not size:
        emu.last_error = 87
        return 0
    return system._create(emu, "section", name, wide, size=size, path=path, protect=protect, buffer=None)


@api("CreateFileMappingA", 6)
def CreateFileMappingA(emu, file, security, protect, size_high, size_low, name):
    return _create_mapping(emu, file, protect, size_high, size_low, name, False)


@api("CreateFileMappingW", 6)
def CreateFileMappingW(emu, file, security, protect, size_high, size_low, name):
    return _create_mapping(emu, file, protect, size_high, size_low, name, True)


def _open_mapping(wide):
    def fn(emu, access, inherit, name):
        from . import system

        return system._open_named("section", wide)(emu, access, inherit, name)
    return fn


HANDLERS["OpenFileMappingA"] = (_open_mapping(False), 3)
HANDLERS["OpenFileMappingW"] = (_open_mapping(True), 3)


def _views(emu) -> dict:
    """Mapped views by address: (section, offset, size, access). A view holds the section itself, which it keeps
    alive after its handle is closed."""
    return emu.state.setdefault("mapped_views", {})


class SectionPages(MutableMapping):
    """The committed pages of a view of a SEC_RESERVE section, by address: the section's own, kept by offset in
    the section, so a page committed through one view (in any process) is committed in every view, as Windows keeps
    a section's pages."""

    def __init__(self, by_offset: dict, origin: int):
        self.by_offset, self.origin = by_offset, origin  # origin: the address of the section's offset 0

    def __getitem__(self, page):
        return self.by_offset[page - self.origin]

    def get(self, page, default=None):
        return self.by_offset.get(page - self.origin, default)  # Mapping's own takes three times as long

    def __setitem__(self, page, protect):
        self.by_offset[page - self.origin] = protect

    def __delitem__(self, page):
        del self.by_offset[page - self.origin]

    def __iter__(self):
        return (offset + self.origin for offset in list(self.by_offset))

    def __len__(self):
        return len(self.by_offset)


@api("MapViewOfFileEx", 6)
def MapViewOfFileEx(emu, section_handle, access, offset_high, offset_low, size, base):
    import ctypes
    from unicorn import UC_PROT_ALL
    from . import system

    section = system.objects(emu).get(section_handle)
    if section is None or section["kind"] != "section":
        emu.last_error = 6
        return 0
    offset = (offset_high << 32) | offset_low
    if offset & 0xFFFF or offset >= section["size"] or base & 0xFFFF:
        emu.last_error = 87
        return 0
    buffer = _section_buffer(emu, section)
    length = ((size or section["size"] - offset) + 0xFFF) & ~0xFFF
    if offset + length > len(buffer):
        emu.last_error = 87
        return 0
    if base:
        if emu._free_base(base, length) != base:
            emu.last_error = 487  # ERROR_INVALID_ADDRESS: something is already there
            return 0
    else:
        base = emu._free_base(VIEW_AREA, length)
    emu.map_memory(base, length, UC_PROT_ALL, ctypes.addressof(buffer) + offset, buffer)
    _views(emu)[base] = (section, offset, length, access)
    if section["protect"] & SEC_RESERVE:
        committed = SectionPages(section.setdefault("committed", {}), base - offset)
    else:
        committed = {page: PAGE_READWRITE for page in range(base, base + length, 0x1000)}
    regions(emu).append([base, length, committed, MEM_MAPPED, section["protect"] & 0xFF])
    section["refs"] += 1  # a view keeps its section alive after CloseHandle
    return base


@api("MapViewOfFile", 5)
def MapViewOfFile(emu, section_handle, access, offset_high, offset_low, size):
    return MapViewOfFileEx(emu, section_handle, access, offset_high, offset_low, size, 0)


def _flush(emu, view) -> None:
    section, offset, size, access = _views(emu)[view]
    if section.get("path") is not None and access & FILE_MAP_WRITE:
        file = emu.files[section["path"]]
        size = min(size, section["size"] - offset)
        file[offset:offset + size] = emu.read(view, size)


@api("FlushViewOfFile", 2)
def FlushViewOfFile(emu, base, size):
    view = next((v for v, (h, o, n, a) in _views(emu).items() if v <= base < v + n), None)
    if view is not None:
        _flush(emu, view)
    return 1


@api("UnmapViewOfFile", 1)
def UnmapViewOfFile(emu, base):
    from . import system

    if base not in _views(emu):
        emu.last_error = 487
        return 0
    _flush(emu, base)
    section, offset, length, access = _views(emu).pop(base)
    emu.unmap_memory(base, length)
    region = _region(emu, base)
    if region is not None:
        regions(emu).remove(region)
    system.release(emu, section)
    return 1


@api("GetVersionExA", 1)
def GetVersionExA(emu, p):
    return _version_info(emu, p, False)


@api("GetVersionExW", 1)
def GetVersionExW(emu, p):
    return _version_info(emu, p, True)


@api("RtlGetVersion", 1)
def RtlGetVersion(emu, p):
    """NTDLL's own GetVersionExW, which gives an NTSTATUS and never fails."""
    _version_info(emu, p, True)
    return 0


@api("GetLocalTime", 1)
def GetLocalTime(emu, p):
    emu.write(p, _systemtime_of(now_filetime(emu) - time_zone_bias(emu) * MINUTE))


# ----- the time zone ----------------------------------------------------------------------------------------------
# The machine's TIME_ZONE_INFORMATION (172 bytes: Bias at 0, StandardName, StandardDate at 68, StandardBias at 84,
# DaylightName, DaylightDate at 152, DaylightBias at 168), as SetTimeZoneInformation or set_time_zone leaves it.
# Daylight saving isn't modelled: local time is always UTC minus Bias plus StandardBias.
#
# With none set the machine is in Windows' "UTC" zone: "(UTC) Coordinated Universal Time", with no daylight saving,
# as Microsoft's table of default time zones lists it. Its standard and daylight names are both "Coordinated
# Universal Time" (tzres.dll's strings for the zone, which Wine's dlls/tzres/tzres.rc copies: 22000 the standard
# name, 22001 the daylight name, 22002 the display name).
#
# Windows keeps its time zones in the registry (the TIME_ZONE_INFORMATION documentation): under HKEY_LOCAL_MACHINE\
# SOFTWARE\Microsoft\Windows NT\CurrentVersion\Time Zones, a key for each zone with Display (the display name),
# Std and Dlt (the standard and daylight names) and TZI, a REG_TZI_FORMAT (Bias, StandardBias, DaylightBias,
# StandardDate, DaylightDate). Here the key holds the UTC zone and the zone set_time_zone puts the machine in.
# Outlook 97 reads them to offer time zones and finds the machine's zone among them by Std.

MINUTE = 60 * 10_000_000  # in FILETIME's 100 ns units
TIME_ZONES = r"SOFTWARE\Microsoft\Windows NT\CurrentVersion\Time Zones"
# Windows 95 keeps them under Windows' own key (Outlook 97's OUTLLIB.DLL names both keys).
TIME_ZONES_95 = r"SOFTWARE\Microsoft\Windows\CurrentVersion\Time Zones"


def time_zones_key(emu) -> str:
    return TIME_ZONES_95 if is_windows95(emu) else TIME_ZONES


UTC_ZONE = ("UTC", "(UTC) Coordinated Universal Time", "Coordinated Universal Time")


def _time_zone_information(bias: int, name: str) -> bytes:
    label = name.encode("utf-16-le")[:62].ljust(64, b"\0")
    return struct.pack("<i", bias) + label + bytes(16) + struct.pack("<i", 0) + label + bytes(20)


def register_time_zone(emu, key: str, display: str, info: bytes) -> None:
    """The zone `key` in Windows' Time Zones key, from its TIME_ZONE_INFORMATION."""
    from . import registry

    bias, standard_bias, daylight_bias = (struct.unpack_from("<i", info, at)[0] for at in (0, 84, 168))
    names = [info[at:at + 64].decode("utf-16-le").split("\0")[0] for at in (4, 88)]
    tzi = struct.pack("<iii", bias, standard_bias, daylight_bias) + info[68:84] + info[152:168]
    registry.table(emu)[(0x80000002, time_zones_key(emu) + "\\" + key)] = {
        "Display": (registry.REG_SZ, (display + "\0").encode("cp1252", "replace")),
        "Std": (registry.REG_SZ, (names[0] + "\0").encode("cp1252", "replace")),
        "Dlt": (registry.REG_SZ, (names[1] + "\0").encode("cp1252", "replace")),
        "TZI": (registry.REG_BINARY, tzi)}


def install_time_zones(emu) -> None:
    """The UTC zone, in the registry; the machine is in it until set_time_zone or SetTimeZoneInformation."""
    key, display, name = UTC_ZONE
    register_time_zone(emu, key, display, _time_zone_information(0, name))


def set_time_zone(emu, bias: int, name: str = "", display: str = "") -> None:
    """Put the machine in a time zone with no daylight saving: UTC = local time + `bias` minutes, as in
    TIME_ZONE_INFORMATION (so UTC-5 is 300), named `name`. The zone is added to Windows' Time Zones key under its
    name, displayed as `display` or, in the form of Microsoft's table, as "(UTC-05:00) " and the name."""
    info = _time_zone_information(bias, name)
    emu.state["time_zone"] = info
    offset = -bias
    utc = "(UTC%s%02d:%02d)" % ("+" if offset >= 0 else "-", abs(offset) // 60, abs(offset) % 60) if offset else "(UTC)"
    key = name or ("UTC%+d" % (offset // 60) if offset else UTC_ZONE[0])
    register_time_zone(emu, key, display or (utc + " " + (name or UTC_ZONE[2])).strip(), info)


def time_zone_bias(emu) -> int:
    """Minutes to add to local time to get UTC."""
    info = emu.state.get("time_zone")
    return struct.unpack_from("<i", info, 0)[0] + struct.unpack_from("<i", info, 84)[0] if info else 0


@api("GetTimeZoneInformation", 1)
def GetTimeZoneInformation(emu, p):
    info = emu.state.get("time_zone") or _time_zone_information(0, UTC_ZONE[2])
    emu.write(p, info)
    return 1 if struct.unpack_from("<H", info, 70)[0] else 0  # TIME_ZONE_ID_STANDARD with a StandardDate, else _UNKNOWN


def _codec(emu, cp: int) -> str:
    """The Python codec for a code page argument (code_page): its Macintosh code page, 10000 (Mac Roman); CP_UTF7 and
    CP_UTF8 (65000, 65001); any other single-byte code page Python knows is itself. The double-byte East Asian code
    pages that the machine doesn't have (codepages.known) are taken as 1252."""
    import codecs

    cp = code_page(emu, cp)
    name = {10000: "mac_roman", 65000: "utf-7", 65001: "utf-8"}.get(cp, f"cp{cp}")
    try:
        codecs.lookup(name)
    except LookupError:
        return "cp1252"
    if cp in (932, 936, 949, 950, 1361):
        return "cp1252"
    return name


def _windows_code_page(emu, cp: int) -> Optional[int]:
    """The code page an argument names when codepages converts it as Windows does (1252, 437, 932), or None."""
    from . import codepages

    cp = code_page(emu, cp)
    return cp if codepages.installed(emu, cp) else None


@api("MultiByteToWideChar", 6)
def MultiByteToWideChar(emu, cp, flags, src, n, dst, size):
    """`src` in code page `cp` as UTF-16. With no source string, or a length of 0, Windows fails with
    ERROR_INVALID_PARAMETER and returns 0. When the text is longer than `size`, it fails with
    ERROR_INSUFFICIENT_BUFFER and returns 0 (Microsoft's MultiByteToWideChar page); the buffer is filled as far as it
    goes, as Wine's does (dlls/kernelbase/locale.c, mbstowcs_sbcs)."""
    from . import codepages

    if not src or n == 0:
        emu.last_error = 87  # ERROR_INVALID_PARAMETER
        return 0
    raw = emu.cstr(src) + b"\0" if _signed(n) == -1 else emu.read(src, n)
    table = _windows_code_page(emu, cp)
    text = (codepages.decode(raw, table) if table else raw.decode(_codec(emu, cp), "replace")).encode("utf-16-le")
    count = len(text) // 2
    if size == 0:
        return count
    emu.write(dst, text[: 2 * min(count, size)])
    return count if count <= size else _insufficient_buffer(emu)


def _insufficient_buffer(emu) -> int:
    emu.last_error = 122  # ERROR_INSUFFICIENT_BUFFER
    return 0


@api("WideCharToMultiByte", 8)
def WideCharToMultiByte(emu, cp, flags, src, n, dst, size, default, used):
    """`src`, UTF-16, in code page `cp`. As MultiByteToWideChar, it fails with ERROR_INVALID_PARAMETER with no source
    string or a length of 0, and with ERROR_INSUFFICIENT_BUFFER, returning 0, when the text is longer than `size`
    (Microsoft's WideCharToMultiByte page), the buffer filled as far as it goes (Wine's wcstombs_sbcs)."""
    if not src or n == 0:  # as MultiByteToWideChar
        emu.last_error = 87  # ERROR_INVALID_PARAMETER
        return 0
    if _signed(n) == -1:
        raw = bytearray()
        while True:
            ch = emu.read(src + len(raw), 2)
            raw += ch
            if ch == b"\0\0":
                break
    else:
        raw = emu.read(src, 2 * n)
    wide = bytes(raw).decode("utf-16-le", "replace")
    table = _windows_code_page(emu, cp)
    if table:
        # A character the code page lacks takes its best fit, unless WC_NO_BEST_FIT_CHARS (0x400), then the default.
        from . import codepages

        text, defaulted = codepages.encode(wide, table, best_fit=not flags & 0x400,
                                           default=emu.read(default, 1)[0] if default else None)
        if used:
            emu.write(used, struct.pack("<I", int(defaulted)))
    else:
        text = wide.encode(_codec(emu, cp), "replace")
    if size == 0:
        return len(text)
    emu.write(dst, text[:size])
    return len(text) if len(text) <= size else _insufficient_buffer(emu)


# DLLs a program loads at run time: none can be, except the fake ones in FAKE_MODULES, whose functions are stubs.
# Each is {function name: (handler, stdcall argument count)}; GetProcAddress gives a stub for each.
FAKE_MODULES: Dict[str, Dict[str, Tuple[Callable, int]]] = {}
FAKE_MODULE_BASE = 0x00E00000  # the first 16; SYSTEM_MODULE_BASE is after them
MORE_FAKE_MODULES_BASE = 0x00D80000  # the next 8, up to FAKE_MODULE_BASE
LAST_FAKE_MODULES_BASE = 0x00C00000  # and the 16 after those, up to the activation contexts (actctx.FIRST)
LATER_FAKE_MODULES = ("MSIMG32.DLL",)
FAKE_MODULE_LOADERS: Dict[str, Callable] = {}  # module name: what loading it does, run once
# The fake modules that are part of Windows only from a version on: {module name: (major, minor)}. LoadLibrary
# doesn't find them on earlier versions.
FAKE_MODULE_FIRST_IN: Dict[str, Tuple[int, int]] = {}
# The fake modules that come with a component installed on top of Windows rather than with Windows itself: {module
# name: component}. LoadLibrary finds them only on a machine where the component is installed (install_component).
FAKE_MODULE_INSTALLED_WITH: Dict[str, str] = {}


def install_component(emu, name: str) -> None:
    """Record that a component (Internet Explorer 4.0, say) is installed on the machine, so LoadLibrary finds the
    fake modules it brings (FAKE_MODULE_INSTALLED_WITH)."""
    emu.state.setdefault("components", set()).add(name)


def _installed(emu, module: str) -> bool:
    component = FAKE_MODULE_INSTALLED_WITH.get(module)
    return component is None or component in emu.state.get("components", ())


def _fake_module_handle(name: str) -> int:
    # In the order they were added, and then the ones added since, so adding one never moves another.
    names = [n for n in FAKE_MODULES if n not in LATER_FAKE_MODULES] + list(LATER_FAKE_MODULES)
    if name not in names:
        return 0
    index = names.index(name)
    for base, count in ((FAKE_MODULE_BASE, 16), (MORE_FAKE_MODULES_BASE, 8), (LAST_FAKE_MODULES_BASE, 16)):
        if index < count:
            return base + 0x10000 * index
        index -= count
    raise AssertionError("there are more stand-in DLLs than handles for them")


# Windows' own DLLs, which every program has loaded. Each has a handle of its own, and GetProcAddress on it gives a
# stub for any function the emulator stands in for, as the import table does.
SYSTEM_MODULES = ("KERNEL32.DLL", "USER32.DLL", "GDI32.DLL", "ADVAPI32.DLL", "OLE32.DLL", "OLEAUT32.DLL",
                  "COMCTL32.DLL", "COMDLG32.DLL", "SHELL32.DLL", "VERSION.DLL", "WINSPOOL.DRV", "MAPI32.DLL",
                  "MSVCRT.DLL", "MSVCRT40.DLL", "NTDLL.DLL", "RPCRT4.DLL")
SYSTEM_MODULE_BASE = 0x00F00000


def _module_key(text: str) -> str:
    key = text.replace("/", "\\").rsplit("\\", 1)[-1].upper()
    return key if "." in key else key + ".DLL"


@functools.lru_cache(maxsize=None)
def real_exports(name: str) -> frozenset:
    """The names a system DLL exports, from the copy on the Outlook 97 CD where there is one (OLE32.DLL,
    OLEAUT32.DLL, MSVCRT.DLL and so on): what GetProcAddress finds on Windows. Empty for the others."""
    from . import binary

    if name.upper() not in binary.OUTLOOK97_FILES:
        return frozenset()
    import pefile

    from .emu import export_table

    pe = pefile.PE(binary.path(name.upper()), fast_load=True)
    return frozenset(name for _, name, _, _ in export_table(pe) if name)


# The names of a DLL's exports by ordinal, for DLLs that programs import from by ordinal and that the Outlook 97 CD
# has no copy of: {module name without ".DLL": {ordinal: name}}.
ORDINAL_NAMES: Dict[str, Dict[int, str]] = {}


def stub(emu, dll: str, name: str, fn: Callable, nargs: int) -> int:
    """The address of a stub that calls fn(emu, *args), made once per emulator and kept by name, for code a program
    reaches through a pointer: a COM method in a vtable, or a function a library hands out. Kept outside emu.state,
    which snapshots deep-copy, so the address stays the same for the emulator's life."""
    stubs = emu.__dict__.setdefault("_stubs", {})
    if name not in stubs:
        stubs[name] = emu.add_stub(dll, name, fn, nargs)
    return stubs[name]


@functools.lru_cache(maxsize=None)
def _real_ordinals(name: str) -> Dict[int, str]:
    """A system DLL's named exports by ordinal, from the same copy as real_exports."""
    from . import binary

    if name.upper() not in binary.OUTLOOK97_FILES:
        return {}
    import pefile

    from .emu import export_table

    pe = pefile.PE(binary.path(name.upper()), fast_load=True)
    return {ordinal: name for ordinal, name, _, _ in export_table(pe) if name}


def ordinal_handler_name(handlers, dll: str, ordinal: int) -> str:
    """The handler for an import or GetProcAddress by ordinal: one registered for the ordinal itself
    ("COMCTL32#17"), or else the one for the name the real DLL gives that ordinal, as OLEAUT32's imports by ordinal
    (9 is VariantClear) are answered by the handlers for their names."""
    from .emu import ordinal_name

    key = ordinal_name(dll, ordinal)
    if key in handlers:
        return key
    real = ORDINAL_NAMES.get(dll.upper().rsplit(".", 1)[0], {}).get(ordinal) or \
        _real_ordinals(dll if "." in dll else dll + ".DLL").get(ordinal)
    return real if real in handlers else key


def system_module_handle(name: str) -> int:
    key = _module_key(name)
    return SYSTEM_MODULE_BASE + 0x10000 * SYSTEM_MODULES.index(key) if key in SYSTEM_MODULES else 0


def system_module_name(handle: int) -> Optional[str]:
    index, rest = divmod(handle - SYSTEM_MODULE_BASE, 0x10000)
    return SYSTEM_MODULES[index] if not rest and 0 <= index < len(SYSTEM_MODULES) else None


# Functions that Windows' own DLLs export only in later versions than the copies real_exports reads, and that nothing here
# stands in for: {(module, function): (major, minor)}. A program that looks one up gets an address, and it is only an
# error if it calls it. The versions are those on Microsoft's page for each function.
LATER_EXPORTS: Dict[Tuple[str, str], Tuple[int, int]] = {("OLE32.DLL", "OleCreateLinkEx"): (5, 0)}


@api("LoadLibraryA", 1)
def LoadLibraryA(emu, name):
    text = emu.cstr(name).decode("cp1252")
    base = text.replace("/", "\\").rsplit("\\", 1)[-1].upper()
    # Windows adds .DLL to a name without an extension. Office 2010's MSO.DLL loads its culture data, OFFICE.ODF.
    if "." not in base:
        base += ".DLL"
    emu.events.append(("LoadLibraryA", text))
    libraries = getattr(emu, "libraries", {})
    path = libraries.get(_library_key(emu, text)) if "\\" in text else None
    module = emu.module_named(base) if path is None else next(
        (m for m in emu.modules.values() if base in m.names and m.host_path == path), None)
    if module:
        return module.base
    path = path or libraries.get(base)
    if path is not None:
        handle = load_library_now(emu, base, path)
        if handle and "\\" in text:
            emu.module(handle).loaded_from = text
        return handle
    base = api_set_host(base)
    handle = _fake_module_handle(base)
    if handle and (windows_version(emu)[:2] < FAKE_MODULE_FIRST_IN.get(base, (0, 0)) or not _installed(emu, base)):
        handle = 0
    if handle:
        loaded = emu.state.setdefault("fake_modules_loaded", set())
        if base not in loaded and base in FAKE_MODULE_LOADERS:
            FAKE_MODULE_LOADERS[base](emu)  # what its DllMain does: register window classes, say
        loaded.add(base)
        return handle
    handle = system_module_handle(base)
    if not handle:
        emu.last_error = 126  # ERROR_MOD_NOT_FOUND
    return handle


def _library_key(emu, path: str) -> str:
    """The key in emu.libraries of a DLL named by its full path. A machine with two DLLs of the same name in two folders
    lists them so, and LoadLibrary takes the one in the folder it is given, beside a loaded one from the other
    (Wine's find_dll_file and find_fullname_module, loader.c)."""
    from . import filesystem

    return filesystem.full_path(emu, path).upper()


LOAD_LIBRARY_AS_DATAFILE = 0x2
ERROR_MOD_NOT_FOUND = 126


def api_set_host(name: str) -> str:
    """The DLL that a name in Windows' API set schema stands for: the C runtime's sets are UCRTBASE.DLL's and the Windows
    Runtime's COMBASE.DLL's. Any other name is a DLL's own."""
    if name.upper().startswith("API-MS-WIN-CORE-WINRT-"):
        return "COMBASE.DLL"
    return "UCRTBASE.DLL" if name.upper().startswith("API-MS-WIN-CRT-") else name


def load_library_now(emu, name: str, path: str) -> int:
    """Map one of emu.libraries ({module name: path on this computer}: the DLLs a run lets the program load
    and run) and run its DllMain, as LoadLibrary does the first time. 0 when DllMain fails. As Windows' loader
    does, the DLLs it imports from that are among emu.libraries are loaded first, so its imports link to them
    and their DllMain runs before its own."""
    from .emu import imported_dlls

    libraries = getattr(emu, "libraries", {})
    for dll in imported_dlls(path):
        dependency = api_set_host(dll.upper())
        if dependency in libraries and not emu.module_named(dependency):
            if not load_library_now(emu, dependency, libraries[dependency]):
                return 0
    base = emu.load_module(path, (name, name.rsplit(".", 1)[0]))
    emu.module(base).file_name = name
    emu.events.append(("LoadLibrary", name, f"0x{base:X}"))
    if not emu.dll_main(1, base):
        emu.last_error = 1114  # ERROR_DLL_INIT_FAILED
        return 0
    return base


@api("LoadLibraryExA", 3)
def LoadLibraryExA(emu, name, file, flags):
    """LoadLibraryA, or with LOAD_LIBRARY_AS_DATAFILE a DLL mapped only for its resources: one of
    emu.data_libraries ({module name: path on this computer}), which a run lists, or one of emu.libraries, since
    Windows maps any DLL as data. No code in it runs."""
    if not flags & LOAD_LIBRARY_AS_DATAFILE:
        return LoadLibraryA(emu, name)
    text = emu.cstr(name).decode("cp1252")
    base = text.replace("/", "\\").rsplit("\\", 1)[-1].upper()
    if "." not in base:
        base += ".DLL"
    emu.events.append(("LoadLibraryExA", text, flags))
    module = emu.module_named(base)
    if module:
        return module.base
    path = getattr(emu, "data_libraries", {}).get(base) or getattr(emu, "libraries", {}).get(base)
    if path is None:
        emu.last_error = ERROR_MOD_NOT_FOUND
        return 0
    return emu.load_module(path, (base, base.rsplit(".", 1)[0]), data_only=True)


# ----- atoms ----------------------------------------------------------------


def _atoms(emu) -> Dict[bytes, int]:
    return emu.state.setdefault("atoms", {})


def _add_atom(emu, name):
    if name < 0x10000:
        return name  # an integer atom
    text = emu.cstr(name).upper()
    table = _atoms(emu)
    return table.setdefault(text, 0xC000 + len(table))


def _atom_name(emu, atom, buf, size):
    for text, value in _atoms(emu).items():
        if value == atom:
            text = text[: size - 1]
            emu.write(buf, text + b"\0")
            return len(text)
    return 0


def _find_global_atom(emu, text: bytes) -> int:
    if text[:1] == b"#" and text[1:].isdigit():
        return int(text[1:])
    atom = _atoms(emu).get(text.upper(), 0)
    if not atom:
        emu.last_error = ERROR_FILE_NOT_FOUND
    return atom


@api("GlobalFindAtomA", 1)
def GlobalFindAtomA(emu, name):
    return name if name < 0x10000 else _find_global_atom(emu, emu.cstr(name))


@api("GlobalFindAtomW", 1)
def GlobalFindAtomW(emu, name):
    if name < 0x10000:
        return name
    return _find_global_atom(emu, emu.read(name, 2 * lstrlenW(emu, name)).decode("utf-16-le").encode("cp1252", "replace"))


HANDLERS["GlobalAddAtomA"] = (_add_atom, 1)
HANDLERS["GlobalGetAtomNameA"] = (_atom_name, 3)
const("GlobalDeleteAtom", 1, 0)


# Each process has a local atom table of its own. An atom counts how often its string was added, and goes with the last
# DeleteAtom; names are compared without case, and kept as first added (Microsoft's "About Atom Tables").


def _local_atoms(emu) -> Dict[int, list]:
    """The process's atoms: [the string, its reference count] by atom."""
    return emu.state.setdefault("local_atoms", {})


def _integer_atom(emu, name: int) -> Optional[int]:
    """The atom of an integer given as MAKEINTATOM(n) or as the string "#n", or None for a string's name."""
    if name < 0x10000:
        return name
    text = emu.cstr(name)
    return int(text[1:]) if text[:1] == b"#" and text[1:].isdigit() else None


def _find_atom(emu, text: bytes) -> int:
    atom = next((a for a, (held, _count) in _local_atoms(emu).items() if held.upper() == text.upper()), 0)
    if not atom:
        emu.last_error = ERROR_FILE_NOT_FOUND
    return atom


def _wide_atom_name(emu, name: int) -> bytes:
    return emu.read(name, 2 * lstrlenW(emu, name)).decode("utf-16-le").encode("cp1252", "replace")


@api("FindAtomA", 1)
def FindAtomA(emu, name):
    atom = _integer_atom(emu, name)
    return _find_atom(emu, emu.cstr(name)) if atom is None else atom


@api("FindAtomW", 1)
def FindAtomW(emu, name):
    if name < 0x10000:
        return name
    text = _wide_atom_name(emu, name)
    return int(text[1:]) if text[:1] == b"#" and text[1:].isdigit() else _find_atom(emu, text)


@api("AddAtomA", 1)
def AddAtomA(emu, name):
    table, atom = _local_atoms(emu), _integer_atom(emu, name)
    if atom is not None:
        return atom
    text = emu.cstr(name)
    for atom, entry in table.items():
        if entry[0].upper() == text.upper():
            entry[1] += 1
            return atom
    atom = next(a for a in range(0xC000, 0x10000) if a not in table)
    table[atom] = [text, 1]
    return atom


@api("AddAtomW", 1)
def AddAtomW(emu, name):
    return name if name < 0x10000 else AddAtomA(emu, emu.alloc_bytes(_wide_atom_name(emu, name) + b"\0"))


@api("DeleteAtom", 1)
def DeleteAtom(emu, atom):
    if atom < 0xC000:
        return 0
    entry = _local_atoms(emu).get(atom)
    if entry is None:
        emu.last_error = ERROR_INVALID_HANDLE
        return atom
    entry[1] -= 1
    if not entry[1]:
        del _local_atoms(emu)[atom]
    return 0


@api("GetAtomNameA", 3)
def GetAtomNameA(emu, atom, buf, size):
    held = b"#%d" % atom if 0 < atom < 0xC000 else _local_atoms(emu).get(atom, (None,))[0]
    if held is None or not size:
        emu.last_error = ERROR_INVALID_HANDLE
        return 0
    emu.write(buf, held[: size - 1] + b"\0")
    return len(held[: size - 1])


# ----- C runtime and MFC start-up --------------------------------------------
# The calls a Visual C++ 4 / MFC 4 program makes as it starts and runs, beyond
# what ORGCHART.EXE needs: the process heap, thread-local storage, critical
# sections, resources, file times and locale tables. Outlook 97's RULESWIZ.DLL
# is the first program to need them.

HEAP_ZERO_MEMORY = 0x8
HEAP_REALLOC_IN_PLACE_ONLY = 0x10


const("HeapDestroy", 1, 1)
PROCESS_HEAP = 0x00B00000  # its handle, which the PEB holds too
PROCESS_HEAP_LOW = 0x00140000  # its handle for a program mapped over PROCESS_HEAP: where Windows XP puts it


def process_heap(emu) -> int:
    """The process heap's handle, which is below the program if the program covers its usual address."""
    end = emu.base + emu.pe.OPTIONAL_HEADER.SizeOfImage
    return PROCESS_HEAP_LOW if emu.base <= PROCESS_HEAP < end else PROCESS_HEAP


@api("GetProcessHeap", 0)
def GetProcessHeap(emu):
    return process_heap(emu)


# Windows 95's shared heap: HeapCreate with HEAP_SHARED (0x04000000, a Windows 95 flag) gives a heap in the shared
# arena above 2 GB, which every process sees at the same address. Wine makes it as its "system heap": a section
# named "__wine_system_heap" mapped at 0x80000000, 16 MB (Wine 4.0's kernel32/heap.c, HEAP_CreateSystemHeap).
# Windows 95's MAPI32 and MSPST32 keep what their processes share (MAPI's spooler among them) in it.
HEAP_SHARED = 0x04000000
SYSTEM_HEAP, SYSTEM_HEAP_SIZE = 0x80000000, 0x1000000


# Windows Error Reporting (Windows Vista and later): what a program asks it to put in a crash report, which no crash
# here sends. Each succeeds (S_OK).
const("WerRegisterMemoryBlock", 2, 0)
const("WerRegisterFile", 3, 0)
const("WerUnregisterMemoryBlock", 1, 0)
const("WerSetFlags", 1, 0)
const("WerRegisterRuntimeExceptionModule", 2, 0)
const("WerUnregisterRuntimeExceptionModule", 2, 0)
# The order in which Windows ends programs when it shuts down, which it never does here: the level and flags are kept.
# A process starts at level 0x280 with no flags.


@api("SetProcessShutdownParameters", 2)
def SetProcessShutdownParameters(emu, level, flags):
    emu.state["shutdown_parameters"] = (level, flags)
    return 1


@api("GetProcessShutdownParameters", 2)
def GetProcessShutdownParameters(emu, p_level, p_flags):
    level, flags = emu.state.get("shutdown_parameters", (0x280, 0))
    emu.put_u32(p_level, level)
    emu.put_u32(p_flags, flags)
    return 1


# What Windows should do for the program after a crash or an update: call it to save its data, and start it again.
# Neither happens here, so each only succeeds (S_OK).
const("RegisterApplicationRecoveryCallback", 4, 0)
const("UnregisterApplicationRecoveryCallback", 0, 0)
const("RegisterApplicationRestart", 2, 0)
const("UnregisterApplicationRestart", 0, 0)


# HeapSetInformation: turning on the low-fragmentation heap or termination on corruption changes nothing a program sees
# here, so it succeeds.
const("HeapSetInformation", 4, 1)


HEAP_CREATE_ENABLE_EXECUTE = 0x40000


@api("HeapCreate", 3)
def HeapCreate(emu, flags, initial, maximum):
    """One heap: every Heap* call uses the emulated heap (process_heap), except Windows 95's shared heap
    (HEAP_SHARED), which is system_heap's."""
    if flags & HEAP_SHARED and is_windows95(emu):
        return system_heap(emu)
    if flags & HEAP_CREATE_ENABLE_EXECUTE:
        emu.small_blocks.may_hold_code()
    return process_heap(emu)


def _system_heap_state(emu) -> dict:
    """The shared heap's blocks, which every process shares: {"top": the next unused offset, "sizes": {block:
    size}, "free": [(block, room)]}."""
    from . import processes

    return processes.machine(emu).setdefault("system_heap", {"top": 0, "sizes": {}, "free": []})


def system_heap(emu) -> int:
    """SYSTEM_HEAP, mapped (from the section "__wine_system_heap", as Wine maps it) in every process of the machine
    that hasn't mapped it yet: Windows 95's shared arena is in every process's address space, so a process can
    read a block of the shared heap before it calls HeapCreate itself. processes.create maps it in new processes."""
    from . import processes

    _system_heap_state(emu)
    for process in processes.processes(emu).values():
        if SYSTEM_HEAP not in _views(process):
            error = process.last_error
            section = _create_mapping(process, INVALID_HANDLE_VALUE, 4, 0, SYSTEM_HEAP_SIZE,
                                      process.alloc_bytes(b"__wine_system_heap\0"), False)  # PAGE_READWRITE
            MapViewOfFileEx(process, section, FILE_MAP_WRITE, 0, 0, SYSTEM_HEAP_SIZE, SYSTEM_HEAP)
            process.last_error = error
    return SYSTEM_HEAP


def _system_heap_alloc(emu, size: int, zero: bool) -> int:
    """A block of the shared heap, its bytes as heap_block gives them: the first freed block with room, else the next at the top (8-byte
    aligned); 0 with ERROR_NOT_ENOUGH_MEMORY when the heap is full."""
    state = _system_heap_state(emu)
    room = max(8, (size + 7) & ~7)
    block = next((b for b, n in state["free"] if n >= room), None)
    if block is not None:
        state["free"] = [(b, n) for b, n in state["free"] if b != block]
    elif state["top"] + room > SYSTEM_HEAP_SIZE:
        emu.last_error = ERROR_NOT_ENOUGH_MEMORY
        return 0
    else:
        block, state["top"] = SYSTEM_HEAP + state["top"], state["top"] + room
    state["sizes"][block] = size
    state.setdefault("room", {})[block] = max(room, state.get("room", {}).get(block, 0))
    emu.write(block, bytes((0 if zero else emu.new_memory or 0,)) * room)
    return block


def _system_heap_free(emu, block: int) -> bool:
    state = _system_heap_state(emu)
    if state["sizes"].pop(block, None) is None:
        return False
    state["free"].append((block, state["room"][block]))
    return True


# The highest address a Windows NT 4.0 process can use (its 2 GB of user address space end at 0x7FFEFFFF): no
# block this large can be allocated.
USER_SPACE_END = 0x7FFF0000


@api("HeapAlloc", 3)
def HeapAlloc(emu, heap, flags, size):
    """A block from the heap, zeroed unless Emulator.new_memory says otherwise and HEAP_ZERO_MEMORY isn't given. A block larger than a process's
    address space fails: NULL, or the exception STATUS_NO_MEMORY with HEAP_GENERATE_EXCEPTIONS (0x4)."""
    if size >= USER_SPACE_END:
        if flags & 0x4:
            raise NotImplementedError("HeapAlloc: HEAP_GENERATE_EXCEPTIONS for a block that can't be allocated")
        return 0
    if heap == SYSTEM_HEAP and is_windows95(emu):
        return _system_heap_alloc(emu, size, bool(flags & HEAP_ZERO_MEMORY))
    return heap_block(emu, size, bool(flags & HEAP_ZERO_MEMORY))


@api("HeapFree", 3)
def HeapFree(emu, heap, flags, block):
    if heap == SYSTEM_HEAP and is_windows95(emu):
        return 1 if _system_heap_free(emu, block) else 0
    emu.free(block)
    return 1


@api("HeapValidate", 3)
def HeapValidate(emu, heap, flags, block):
    return int(not block or block in emu.heap_sizes)


@api("HeapSize", 3)
def HeapSize(emu, heap, flags, block):
    if heap == SYSTEM_HEAP and is_windows95(emu):
        return _system_heap_state(emu)["sizes"].get(block, 0xFFFFFFFF)
    return emu.heap_sizes.get(block, 0xFFFFFFFF)


@api("HeapReAlloc", 4)
def HeapReAlloc(emu, heap, flags, block, size):
    if heap == SYSTEM_HEAP and is_windows95(emu):
        state = _system_heap_state(emu)
        old = state["sizes"].get(block)
        if old is None:
            return 0
        added = bytes((0 if flags & HEAP_ZERO_MEMORY else emu.new_memory or 0,))  # what a block grows by
        if size <= state["room"][block]:  # it fits where it is
            emu.write(block + min(old, size), added * (state["room"][block] - min(old, size)))
            state["sizes"][block] = size
            return block
        if flags & HEAP_REALLOC_IN_PLACE_ONLY:
            return 0
        moved = _system_heap_alloc(emu, size, bool(flags & HEAP_ZERO_MEMORY))
        if moved:
            emu.write(moved, emu.read(block, old))
            _system_heap_free(emu, block)
        return moved
    if emu.heap_sizes.get(block) is None:
        return 0
    zero = bool(flags & HEAP_ZERO_MEMORY)
    if flags & HEAP_REALLOC_IN_PLACE_ONLY:
        old = emu.heap_sizes[block]
        if not emu.grow_in_place(block, size):
            return 0
        emu._fill_added(block, old, size, zero)
        return block
    try:
        return emu.resize(block, size, zero)
    except MemoryError:
        emu.last_error = ERROR_NOT_ENOUGH_MEMORY
        return 0


# LocalAlloc and friends behave as GlobalAlloc does (LMEM_ flags have the same values).
for _local, _global in (("LocalAlloc", "GlobalAlloc"), ("LocalReAlloc", "GlobalReAlloc"), ("LocalFree", "GlobalFree"),
                        ("LocalLock", "GlobalLock"), ("LocalUnlock", "GlobalUnlock"), ("LocalSize", "GlobalSize"),
                        ("LocalFlags", "GlobalFlags"), ("LocalHandle", "GlobalHandle")):
    HANDLERS[_local] = HANDLERS[_global]


def _tls_used(emu) -> set:
    """The TLS indexes TlsAlloc has given and TlsFree not yet taken back (the PEB's TlsBitmap, in Windows NT)."""
    return emu.state.setdefault("tls_used", set())


def _tls_slot(emu, index: int) -> int:
    from .emu import TEB_BASE

    return TEB_BASE + emu.arch.tls_slots + emu.pointer_size * index


@api("TlsAlloc", 0)
def TlsAlloc(emu):
    """The lowest free index of the TEB's 64 TLS slots (Windows NT 4.0 has no expansion slots), its value 0 in every
    thread, or TLS_OUT_OF_INDEXES."""
    from . import threads
    from .emu import TLS_MINIMUM_AVAILABLE

    used = _tls_used(emu)
    index = next((i for i in range(TLS_MINIMUM_AVAILABLE) if i not in used), None)
    if index is None:
        emu.last_error = 259  # ERROR_NO_MORE_ITEMS
        return 0xFFFFFFFF
    used.add(index)
    threads.clear_tls(emu, index)
    return index


@api("TlsFree", 1)
def TlsFree(emu, index):
    """The index is free again, its value cleared in every thread."""
    from . import threads

    if index not in _tls_used(emu):
        emu.last_error = 87  # ERROR_INVALID_PARAMETER
        return 0
    _tls_used(emu).discard(index)
    threads.clear_tls(emu, index)
    return 1


@api("TlsGetValue", 1)
def TlsGetValue(emu, index):
    """The running thread's value in TEB slot `index`, with the last error cleared (as Windows NT does, so a value
    of 0 can be told from a failure); 0 and ERROR_INVALID_PARAMETER for an index past the slots."""
    from .emu import TLS_MINIMUM_AVAILABLE

    if index >= TLS_MINIMUM_AVAILABLE:
        emu.last_error = 87
        return 0
    emu.last_error = 0
    return emu.ptr(_tls_slot(emu, index))


@api("TlsSetValue", 2)
def TlsSetValue(emu, index, value):
    from .emu import TLS_MINIMUM_AVAILABLE

    index &= 0xFFFFFFFF
    if index >= TLS_MINIMUM_AVAILABLE:
        emu.last_error = 87
        return 0
    emu.put_ptr(_tls_slot(emu, index), value)
    return 1


TlsSetValue.whole_arguments = True  # the value is pointer-sized, and a 64-bit program may keep any number in it


# Fiber local storage (Windows Vista and later): with no fibers, each thread has one, so an FLS index is a TLS slot,
# from the same slots as TlsAlloc's. The callback FlsAlloc is given, which Windows calls for each thread's value when
# the thread ends or the index is freed, isn't called: it frees what the value points to, and the runs here end
# before their threads would.
@api("FlsAlloc", 1)
def FlsAlloc(emu, callback):
    return TlsAlloc(emu)


HANDLERS["FlsFree"] = HANDLERS["TlsFree"]
HANDLERS["FlsGetValue"] = HANDLERS["TlsGetValue"]
HANDLERS["FlsSetValue"] = HANDLERS["TlsSetValue"]


@api("InterlockedIncrement", 1)
def InterlockedIncrement(emu, p):
    value = (emu.u32(p) + 1) & 0xFFFFFFFF
    emu.put_u32(p, value)
    return value


@api("InterlockedDecrement", 1)
def InterlockedDecrement(emu, p):
    value = (emu.u32(p) - 1) & 0xFFFFFFFF
    emu.put_u32(p, value)
    return value


@api("InterlockedExchange", 2)
def InterlockedExchange(emu, p, value):
    old = emu.u32(p)
    emu.put_u32(p, value)
    return old


@api("InterlockedCompareExchange", 3)
def InterlockedCompareExchange(emu, p, value, comparand):
    """Stores value only if the variable holds comparand; returns what it held."""
    old = emu.u32(p)
    if old == comparand:
        emu.put_u32(p, value)
    return old


@api("InterlockedExchangeAdd", 2)
def InterlockedExchangeAdd(emu, p, value):
    old = emu.u32(p)
    emu.put_u32(p, (old + value) & 0xFFFFFFFF)
    return old


@api("SetLastError", 1)
def SetLastError(emu, code):
    emu.last_error = code


const("GetCurrentThread", 0, 0xFFFFFFFE)
const("GetCurrentProcess", 0, 0xFFFFFFFF)
const("GetProcessVersion", 1, 0x00040000)
const("GetUserDefaultLCID", 0, 0x409)
const("GetSystemDefaultLCID", 0, 0x409)
const("IsValidCodePage", 1, 1)


@api("IsValidLocale", 2)
def IsValidLocale(emu, lcid, flags):
    """Only US English is installed (GetUserDefaultLCID): TRUE for it, LOCALE_SYSTEM_DEFAULT (0x800) and
    LOCALE_USER_DEFAULT (0x400), FALSE for any other locale, whether LCID_INSTALLED or LCID_SUPPORTED is asked."""
    return int(lcid in (0x409, 0x400, 0x800))


@api("GetThreadLocale", 0)
def GetThreadLocale(emu):
    return 0x409  # the only one SetThreadLocale takes


@api("SetThreadLocale", 1)
def SetThreadLocale(emu, lcid):
    """The locale is turned into a full one first (Wine's ConvertDefaultLocale): the user's or the system's default,
    and a language alone (0x9) into its default sublanguage. TRUE for one that is supported (IsValidLocale), else
    FALSE with ERROR_INVALID_PARAMETER."""
    if lcid in (0, 0x400, 0x800):
        lcid = 0x409
    elif lcid and not lcid >> 10:
        lcid |= 0x400
    if not IsValidLocale(emu, lcid, 2):
        emu.last_error = 87
        return 0
    return 1
def _enum_system_locales(wide: bool):
    def handler(emu, proc, flags):
        """Calls proc with each locale IsValidLocale accepts, as eight hexadecimal digits ("00000409"), until it
        returns FALSE. Only US English is installed, so LCID_INSTALLED (1) and LCID_SUPPORTED (2) give the same."""
        text = "%08X" % 0x409
        name = emu.alloc_bytes(text.encode("utf-16-le") + b"\0\0" if wide else text.encode("ascii") + b"\0")
        emu.call(proc, name)
        return 1
    return handler


def _enum_ui_languages(wide: bool):
    def handler(emu, proc, flags, lparam):
        """Calls proc(language, lparam) with each user interface language installed: only US English, as its
        language ID in four hexadecimal digits ("0409"), or with MUI_LANGUAGE_NAME (8) as "en-US". Windows 2000
        and later."""
        text = "en-US" if flags & 8 else "%04X" % 0x409
        name = emu.alloc_bytes(text.encode("utf-16-le") + b"\0\0" if wide else text.encode("ascii") + b"\0")
        emu.call(proc, name, lparam)
        return 1
    return handler


HANDLERS["EnumUILanguagesA"] = (_enum_ui_languages(False), 3)
HANDLERS["EnumUILanguagesW"] = (_enum_ui_languages(True), 3)
HANDLERS["EnumSystemLocalesA"] = (_enum_system_locales(False), 2)
HANDLERS["EnumSystemLocalesW"] = (_enum_system_locales(True), 2)


@api("IsDBCSLeadByteEx", 2)
def IsDBCSLeadByteEx(emu, codepage, ch):
    """Whether the byte is a lead byte in the code page (CP_ACP and CP_OEMCP the machine's): never in a
    single-byte code page; 0x81-0x9F and 0xE0-0xFC in 932. A code page the machine has no table for is FALSE, as in
    Wine's kernelbase: a double-byte code page is installed only as the machine's own (codepages.installed)."""
    from . import codepages

    cp = code_page(emu, codepage)
    return int(codepages.installed(emu, cp) and codepages.is_lead(cp, ch & 0xFF))


@api("IsDBCSLeadByte", 1)
def IsDBCSLeadByte(emu, ch):
    """IsDBCSLeadByteEx in the machine's ANSI code page."""
    return IsDBCSLeadByteEx(emu, 0, ch)


const("FreeEnvironmentStringsA", 1, 1)
const("FreeEnvironmentStringsW", 1, 1)
def _readable(emu, p: int, size: int) -> bool:
    """Whether every byte from p for size bytes is mapped (the pointer checks' test)."""
    try:
        for page in range(p & ~0xFFF, p + size, 0x1000):
            emu.uc.mem_read(max(page, p), 1)
    except Exception:
        return False
    return True


def _bad_block(emu, p, size):
    """IsBadReadPtr and kin: TRUE when any byte of the block isn't there. An empty block is good."""
    if not size:
        return 0
    if not p or not _readable(emu, p, size):
        return 1
    emu.note_good(p)
    return 0


for _name in ("IsBadReadPtr", "IsBadWritePtr", "IsBadHugeReadPtr", "IsBadHugeWritePtr"):
    HANDLERS[_name] = (_bad_block, 2)


def _bad_string(width: int):
    def fn(emu, p, most):
        """TRUE when the string's characters, up to its NUL or `most` of them, aren't all there."""
        if not most:
            return 0
        if not p:
            return 1
        for k in range(min(most, 0x10000)):
            if not _readable(emu, p + width * k, width):
                return 1
            if emu.read(p + width * k, width) == bytes(width):
                return 0
        return 0
    return fn


HANDLERS["IsBadStringPtrA"] = (_bad_string(1), 2)
HANDLERS["IsBadStringPtrW"] = (_bad_string(2), 2)
HANDLERS["IsBadCodePtr"] = (lambda emu, p: int(not p or not _readable(emu, p, 1)), 1)


@api("GetEnvironmentStringsW", 0)
def GetEnvironmentStringsW(emu):
    block = "".join(f"{name}={value}\0" for name, value in environment(emu).items()) + "\0"
    return _scratch_string(emu, "envw", block.encode("utf-16-le"))


@api("MulDiv", 3)
def MulDiv(emu, a, b, c):
    a, b, c = _signed(a), _signed(b), _signed(c)
    if c == 0:
        return 0xFFFFFFFF
    q = abs(a * b) * 2 + abs(c)
    q //= 2 * abs(c)
    q = q if (a * b < 0) == (c < 0) else -q
    if not -0x80000000 <= q <= 0x7FFFFFFF:
        return 0xFFFFFFFF  # overflow: -1, as for a zero denominator (Microsoft's MulDiv documentation)
    return q & 0xFFFFFFFF


@api("lstrcpynA", 3)
@catches_faults()
def lstrcpynA(emu, dst, src, n):
    if n == 0:
        return dst
    text = emu.cstr(src)[: n - 1]
    emu.write(dst, text + b"\0")
    return dst


@api("lstrlenW", 1)
def lstrlenW(emu, s):
    """As lstrlenA: 0 for NULL or a string that runs into memory that isn't there."""
    if not s:
        return 0
    n = 0
    try:
        while emu.read(s + 2 * n, 2) != b"\0\0":
            n += 1
    except UcError:
        return 0
    return n


def _wide(emu, p, n) -> str:
    if _signed(n) == -1:
        n = lstrlenW(emu, p)
    return emu.read(p, 2 * n).decode("utf-16-le", "replace")


def _narrow(emu, p, n) -> str:
    from . import codepages

    raw = emu.cstr(p) if _signed(n) == -1 else emu.read(p, n)
    return codepages.decode(raw, codepages.ansi(emu)) if codepages.ansi(emu) != 1252 else raw.decode("cp1252", "replace")


C1_UPPER, C1_LOWER, C1_DIGIT, C1_SPACE, C1_PUNCT, C1_CNTRL, C1_BLANK, C1_ALPHA = 1, 2, 4, 8, 0x10, 0x20, 0x40, 0x100


def _ctype1(ch: str) -> int:
    o = ord(ch)
    t = 0
    if ch.isupper():
        t |= C1_UPPER
    if ch.islower():
        t |= C1_LOWER
    if ch.isdigit() and o < 0x80:
        t |= C1_DIGIT
    if ch in " \t\n\r\v\f":
        t |= C1_SPACE
    if ch in " \t":
        t |= C1_BLANK
    if o < 0x20 or o == 0x7F:
        t |= C1_CNTRL
    if ch.isalpha():
        t |= C1_ALPHA
    if o > 0x20 and not ch.isalnum() and not (o < 0x20 or o == 0x7F) and ch.isprintable():
        t |= C1_PUNCT
    return t


def _string_type(emu, info_type, text: str, out) -> int:
    values = [_ctype1(ch) if info_type == 1 else 0 for ch in text]
    emu.write(out, struct.pack(f"<{len(values)}H", *values))
    return 1


def _terminated(text: str, n: int) -> str:
    """A length of -1 means the string runs to its NUL, which is classified too (C1_CNTRL, for CT_CTYPE1)."""
    return text + "\0" if _signed(n) == -1 else text


@api("GetStringTypeW", 4)
def GetStringTypeW(emu, info_type, src, n, out):
    return _string_type(emu, info_type, _terminated(_wide(emu, src, n), n), out)


@api("GetStringTypeA", 5)
def GetStringTypeA(emu, lcid, info_type, src, n, out):
    return _string_type(emu, info_type, _terminated(_narrow(emu, src, n), n), out)


@api("GetStringTypeExW", 5)
def GetStringTypeExW(emu, lcid, info_type, src, n, out):
    return _string_type(emu, info_type, _terminated(_wide(emu, src, n), n), out)


@api("GetStringTypeExA", 5)
def GetStringTypeExA(emu, lcid, info_type, src, n, out):
    return _string_type(emu, info_type, _terminated(_narrow(emu, src, n), n), out)


LCMAP_LOWERCASE, LCMAP_UPPERCASE = 0x100, 0x200


def _map_case(flags, text: str) -> str:
    if flags & LCMAP_UPPERCASE:
        return text.upper()
    if flags & LCMAP_LOWERCASE:
        return text.lower()
    return text


@api("LCMapStringEx", 9)
def LCMapStringEx(emu, p_name, flags, src, n, dst, size, p_version, reserved, sort_handle):
    """Windows Vista's LCMapStringW, for a locale named rather than given by LCID."""
    return LCMapStringW(emu, 0x409, flags, src, n, dst, size)


@api("LCMapStringW", 6)
def LCMapStringW(emu, lcid, flags, src, n, dst, size):
    out = _map_case(flags, _wide(emu, src, n))
    if _signed(n) == -1:
        out += "\0"
    if size:
        emu.write(dst, out[:size].encode("utf-16-le"))
    return len(out) if not size else min(len(out), size)


@api("LCMapStringA", 6)
def LCMapStringA(emu, lcid, flags, src, n, dst, size):
    from . import codepages

    text = _map_case(flags, _narrow(emu, src, n))
    out = codepages.encode(text, codepages.ansi(emu))[0] if codepages.ansi(emu) != 1252 else text.encode("cp1252", "replace")
    if _signed(n) == -1:
        out += b"\0"
    if size:
        emu.write(dst, out[:size])
    return len(out) if not size else min(len(out), size)


NORM_IGNORECASE = 0x1


def _compare(flags, a: str, b: str) -> int:
    if flags & NORM_IGNORECASE:
        a, b = a.lower(), b.lower()
    return 1 if a < b else 3 if a > b else 2  # CSTR_LESS_THAN, CSTR_GREATER_THAN, CSTR_EQUAL


@api("CompareStringA", 6)
def CompareStringA(emu, lcid, flags, a, na, b, nb):
    """Windows' comparison for code page 1252 (collation.py), whatever the locale."""
    from . import collation

    text = [emu.cstr(p) if _signed(n) == -1 else bytes(emu.read(p, n)) for p, n in ((a, na), (b, nb))]
    return collation.compare(*text, flags)


@api("CompareStringW", 6)
def CompareStringW(emu, lcid, flags, a, na, b, nb):
    return _compare(flags, _wide(emu, a, na), _wide(emu, b, nb))


@api("CompareStringEx", 9)
def CompareStringEx(emu, p_name, flags, a, na, b, nb, p_version, reserved, param):
    """Windows Vista's CompareStringW, for a locale named rather than given by LCID."""
    return CompareStringW(emu, 0x409, flags, a, na, b, nb)


# ----- resources --------------------------------------------------------------
# A resource handle is the address of its data in the mapped image, so
# LoadResource and LockResource return it unchanged.


def _resource_id(emu, value):
    return value if value < 0x10000 else emu.cstr(value).decode("cp1252").upper().lstrip("#")


def language_copy(resource):
    """Of a resource's copies (its pefile directory entry), the one a program gets that doesn't name a language: the
    copy for no language, else for the user's (US English), else for English, else the first (Wine's
    ntdll/resource.c, find_entry)."""
    entries = resource.directory.entries
    return next((e for wanted in (0, 0x409, 0x9) for e in entries if e.id == wanted), entries[0])


def find_resource(emu, kind, name, module=0):
    """(address, size) of a resource of the program's own, or of the loaded DLL whose handle `module` is, or
    None. kind and name are ids or strings."""
    loaded = emu.module(module)
    pe, base = (loaded.pe, loaded.base) if loaded else (emu.pe, emu.base)
    if not hasattr(pe, "DIRECTORY_ENTRY_RESOURCE"):
        return None

    def match(entry, key):
        if isinstance(key, str) and key.isdigit():
            key = int(key)
        if isinstance(key, int):
            return entry.id == key
        return entry.name is not None and str(entry.name).upper() == key

    for k in pe.DIRECTORY_ENTRY_RESOURCE.entries:
        if not match(k, kind):
            continue
        for n in k.directory.entries:
            if not match(n, name):
                continue
            lang = language_copy(n)
            return base + lang.data.struct.OffsetToData, lang.data.struct.Size
    return None


# COMCTL32's own resources. MFC (AfxGetPropSheetFont) gives its property pages the font of COMCTL32's own sheet
# templates: it finds COMCTL32.DLL with GetModuleHandleA and reads the font of dialog 1006 (IDD_PROPSHEET) or 1020
# (IDD_WIZARD). Without them it uses a size it never set. Windows 95's COMCTL32 uses 8-point MS Sans Serif for both.
COMCTL32_MODULE = 0x7FE00000  # a module handle; nothing is read from it
COMCTL32_DIALOGS = {1006: "PROPSHEET", 1020: "WIZARD"}


def _comctl32_dialog(emu, ident: int) -> int:
    cache = emu.state.setdefault("comctl32_dialogs", {})  # kept with the heap, which snapshots restore together
    if ident not in cache:
        face = "MS Sans Serif".encode("utf-16-le") + b"\0\0"
        data = struct.pack("<IIHhhhh", 0x80C800C0 | 0x40, 0, 0, 0, 0, 212, 188)  # DS_SETFONT
        data += b"\0\0" + b"\0\0" + b"\0\0" + struct.pack("<H", 8) + face  # no menu, class or title
        cache[ident] = (emu.alloc_bytes(data), len(data))
    return cache[ident][0]


@api("FindResourceA", 3)
def FindResourceA(emu, module, name, kind):
    if module == COMCTL32_MODULE:
        return _comctl32_dialog(emu, name) if kind == 5 and name in COMCTL32_DIALOGS else 0
    found = find_resource(emu, _resource_id(emu, kind), _resource_id(emu, name), module)
    if found is None:
        return 0
    emu.state.setdefault("resource_sizes", {})[found[0]] = found[1]
    return found[0]


def _resource_id_w(emu, value):
    return value if value < 0x10000 else emu.read(value, 2 * lstrlenW(emu, value)).decode("utf-16-le").upper().lstrip("#")


@api("FindResourceW", 3)
def FindResourceW(emu, module, name, kind):
    found = find_resource(emu, _resource_id_w(emu, kind), _resource_id_w(emu, name), module)
    if found is None:
        return 0
    emu.state.setdefault("resource_sizes", {})[found[0]] = found[1]
    return found[0]


# The language isn't chosen: the first resource of the type and name is, as the files have one language each.
HANDLERS["FindResourceExW"] = (lambda emu, module, kind, name, language: FindResourceW(emu, module, name, kind), 4)


@api("LoadResource", 2)
def LoadResource(emu, module, res):
    return res


@api("LockResource", 1)
def LockResource(emu, res):
    return res


@api("SizeofResource", 2)
def SizeofResource(emu, module, res):
    if module == COMCTL32_MODULE:
        return next((size for address, size in emu.state.get("comctl32_dialogs", {}).values() if address == res), 0)
    return emu.state.get("resource_sizes", {}).get(res, 0)


const("FreeResource", 1, 0)


# ----- time -----------------------------------------------------------------
# The wall clock starts at 1 January 1996, 00:00, in UTC, which is also the local time zone, and moves with the
# machine's clock (clock.py).

FIXED_SYSTEMTIME = struct.pack("<8H", 1996, 1, 1, 1, 0, 0, 0, 0)


# The Gregorian calendar repeats every 400 years: 146,097 days, a whole number of weeks. SYSTEMTIME's years run to
# 30827 (its documentation) and Python's dates only to 9999, so a later year is worked out on the year a whole number
# of 400-year cycles before it, which has the same months, leap day and weekdays.
_CYCLE_YEARS, _CYCLE_DAYS = 400, 146_097
_DAY = 86_400 * 10_000_000  # in FILETIME's 100 ns units


def calendar_date(year: int, month: int, day: int):
    """(a datetime.date with the same month, day, weekday and leap year, the number of 400-year cycles it was moved
    back), or None when it isn't a date of the Gregorian calendar."""
    import datetime

    cycles = max(0, -(-(year - 9999) // _CYCLE_YEARS))
    try:
        return datetime.date(year - _CYCLE_YEARS * cycles, month, day), cycles
    except ValueError:
        return None


def _filetime_of(st: bytes) -> int:
    import datetime

    year, month, _, day, hour, minute, second, ms = struct.unpack("<8H", st)
    date, cycles = calendar_date(year, month, day)
    days = date.toordinal() - datetime.date(1601, 1, 1).toordinal() + _CYCLE_DAYS * cycles
    return days * _DAY + ((hour * 60 + minute) * 60 + second) * 10_000_000 + ms * 10_000


def _systemtime_of(ft: int) -> bytes:
    import datetime

    days, rest = divmod(ft, _DAY)
    cycles, days = divmod(days, _CYCLE_DAYS)
    d = datetime.date(1601, 1, 1) + datetime.timedelta(days=days)
    seconds, rest = divmod(rest, 10_000_000)
    return struct.pack("<8H", d.year + _CYCLE_YEARS * cycles, d.month, (d.weekday() + 1) % 7, d.day, seconds // 3600,
                       seconds // 60 % 60, seconds % 60, rest // 10_000)


def now_filetime(emu) -> int:
    """The wall clock: FIXED_SYSTEMTIME when the machine's clock started, and moving with it (clock.py), in
    steps of the 10 ms timer tick Windows NT keeps it in."""
    from . import clock

    return _filetime_of(FIXED_SYSTEMTIME) + clock.elapsed(emu) // 10_000 * 100_000


def now_systemtime(emu) -> bytes:
    return _systemtime_of(now_filetime(emu))


@api("GetSystemTime", 1)
def GetSystemTime(emu, p):
    emu.write(p, now_systemtime(emu))


@api("GetSystemTimeAsFileTime", 1)
def GetSystemTimeAsFileTime(emu, p):
    emu.write(p, struct.pack("<Q", now_filetime(emu)))


# Windows 8's, which reads the same clock to a tenth of a microsecond.
HANDLERS["GetSystemTimePreciseAsFileTime"] = HANDLERS["GetSystemTimeAsFileTime"]


@api("SystemTimeToFileTime", 2)
def SystemTimeToFileTime(emu, st, ft):
    """Fails, as Windows does, for a time it can't hold: a year before 1601 or after 30827, or a month, day,
    hour, minute, second or millisecond out of range."""
    year, month, _, day, hour, minute, second, ms = struct.unpack("<8H", emu.read(st, 16))
    if calendar_date(year, month, day) is None or hour > 23 or minute > 59 or second > 59:
        return 0
    if not 1601 <= year <= 30827 or ms > 999:
        return 0
    emu.write(ft, struct.pack("<Q", _filetime_of(emu.read(st, 16))))
    return 1


@api("FileTimeToSystemTime", 2)
def FileTimeToSystemTime(emu, ft, st):
    emu.write(st, _systemtime_of(struct.unpack("<Q", emu.read(ft, 8))[0]))
    return 1


@api("FileTimeToLocalFileTime", 2)
def FileTimeToLocalFileTime(emu, src, dst):
    value = struct.unpack("<Q", emu.read(src, 8))[0] - time_zone_bias(emu) * MINUTE
    emu.write(dst, struct.pack("<Q", value & 0xFFFFFFFFFFFFFFFF))
    return 1


@api("LocalFileTimeToFileTime", 2)
def LocalFileTimeToFileTime(emu, src, dst):
    value = struct.unpack("<Q", emu.read(src, 8))[0] + time_zone_bias(emu) * MINUTE
    emu.write(dst, struct.pack("<Q", value & 0xFFFFFFFFFFFFFFFF))
    return 1


@api("CompareFileTime", 2)
def CompareFileTime(emu, a, b):
    x, y = struct.unpack("<Q", emu.read(a, 8))[0], struct.unpack("<Q", emu.read(b, 8))[0]
    return 0xFFFFFFFF if x < y else 1 if x > y else 0


# ----- more files --------------------------------------------------------------


@api("GetFileSize", 2)
def GetFileSize(emu, handle, p_high):
    if handle not in emu.handles:
        return 0xFFFFFFFF
    if p_high:
        emu.put_u32(p_high, 0)
    return len(emu.files[emu.handles[handle][0]])


@api("GetFileSizeEx", 2)
def GetFileSizeEx(emu, handle, p_size):
    """The file's size as a LARGE_INTEGER; FALSE for a handle that isn't an open file's."""
    if handle not in emu.handles:
        return 0
    size = len(emu.files[emu.handles[handle][0]])
    emu.put_u32(p_size, size & 0xFFFFFFFF)
    emu.put_u32(p_size + 4, size >> 32)
    return 1


# ----- byte-range locks ----------------------------------------------------------------------------------------
# The machine's (processes.py shares them), by file: (process id, handle, first byte, byte after). A lock is the
# handle's: no other lock may overlap it, even through the same handle, and it goes when the handle is closed or its
# process ends. Only the locking process, through the open file it locked with, may read or write the range: a read
# or write that overlaps it through any other open, of this process or another, fails with ERROR_LOCK_VIOLATION
# (Microsoft's documentation of LockFile, ReadFile and WriteFile). A shared lock, which only LockFileEx makes, has True
# after those four: shared locks may overlap each other, everyone may read the range, and no one may write it, its
# owner included.
ERROR_LOCK_VIOLATION, ERROR_NOT_LOCKED = 33, 158


def file_locks(emu) -> dict:
    return emu.state.setdefault("file_locks", {})


def locked_against(emu, handle: int, count: int, reading: bool = False) -> bool:
    """Whether a lock stops this process reading or writing `count` bytes at the handle's position through this open file
    (a handle DuplicateHandle made shares the open file); if so, emu.last_error is ERROR_LOCK_VIOLATION."""
    from .processes import process_id

    path, pos = emu.handles[handle]
    for pid, held, start, end, *shared in file_locks(emu).get(path.upper(), []):
        allowed = reading if shared else pid == process_id(emu) and emu.handles.get(held) is emu.handles[handle]
        if count and start < pos + count and pos < end and not allowed:
            emu.last_error = ERROR_LOCK_VIOLATION
            return True
    return False


def _lock_range(emu, handle, low, high, count_low, count_high):
    from .processes import process_id

    start = (high << 32) | low
    return emu.handles[handle][0].upper(), (process_id(emu), handle, start, start + ((count_high << 32) | count_low))


@api("LockFile", 5)
def LockFile(emu, handle, low, high, count_low, count_high):
    if handle not in emu.handles:
        emu.last_error = 6
        return 0
    path, lock = _lock_range(emu, handle, low, high, count_low, count_high)
    held = file_locks(emu).setdefault(path, [])
    if _overlaps(held, lock):
        emu.last_error = ERROR_LOCK_VIOLATION
        return 0
    held.append(lock)
    return 1


def _overlaps(held, lock) -> bool:
    """Whether a lock overlaps one of those held, two shared ones aside."""
    return any(lock[2] < end and start < lock[3] and not (shared and lock[4:]) for _, _, start, end, *shared in held)


@api("LockFileEx", 6)
def LockFileEx(emu, handle, flags, reserved, count_low, count_high, overlapped):
    """LockFile at the OVERLAPPED's offset, shared without LOCKFILE_EXCLUSIVE_LOCK (2). Waiting for the range, without
    LOCKFILE_FAIL_IMMEDIATELY (1), isn't modelled."""
    if handle not in emu.handles:
        emu.last_error = 6
        return 0
    _, _, low, high, _ = emu.unpack(OVERLAPPED, overlapped)
    path, lock = _lock_range(emu, handle, low, high, count_low, count_high)
    lock += () if flags & 2 else (True,)
    held = file_locks(emu).setdefault(path, [])
    if _overlaps(held, lock):
        if not flags & 1:
            raise NotImplementedError("LockFileEx waiting for a locked range")
        emu.last_error = ERROR_LOCK_VIOLATION
        return 0
    held.append(lock)
    return 1


@api("UnlockFileEx", 5)
def UnlockFileEx(emu, handle, reserved, count_low, count_high, overlapped):
    _, _, low, high, _ = emu.unpack(OVERLAPPED, overlapped)
    return UnlockFile(emu, handle, low, high, count_low, count_high)


@api("UnlockFile", 5)
def UnlockFile(emu, handle, low, high, count_low, count_high):
    if handle not in emu.handles:
        emu.last_error = 6
        return 0
    path, lock = _lock_range(emu, handle, low, high, count_low, count_high)
    held = file_locks(emu).get(path, [])
    if lock not in held:
        lock += (True,)  # an exclusive lock of the range goes before a shared one
    if lock not in held:
        emu.last_error = ERROR_NOT_LOCKED
        return 0
    held.remove(lock)
    return 1


# ----- sharing ----------------------------------------------------------------------------------------------------
# The machine's open files (processes.py shares them), by file: (process id, handle, access, share), access and
# share as bits of FILE_SHARE_READ (1), FILE_SHARE_WRITE (2) and FILE_SHARE_DELETE (4). An open is refused with
# ERROR_SHARING_VIOLATION when it asks for access another open doesn't share, or doesn't share access another open
# has, as Windows refuses it. An open asking for no access to the data takes no part.
ERROR_SHARING_VIOLATION = 32
SHARE_READ, SHARE_WRITE, SHARE_DELETE = 1, 2, 4


def file_opens(emu) -> dict:
    return emu.state.setdefault("file_opens", {})


def access_bits(access: int) -> int:
    """GENERIC_*, FILE_*_DATA and DELETE access as SHARE_* bits."""
    bits = 0
    if access & (0x80000000 | 0x10000000 | 0x1 | 0x20):  # GENERIC_READ, GENERIC_ALL, FILE_READ_DATA, FILE_EXECUTE
        bits |= SHARE_READ
    if access & (0x40000000 | 0x10000000 | 0x2 | 0x4):  # GENERIC_WRITE, GENERIC_ALL, FILE_WRITE_DATA, APPEND
        bits |= SHARE_WRITE
    if access & (0x10000 | 0x10000000):  # DELETE, GENERIC_ALL
        bits |= SHARE_DELETE
    return bits


def sharing_conflict(emu, path: str, access: int, share: int) -> bool:
    if not access:
        return False
    return any(access & ~theirs_share or theirs_access & ~share
               for _, _, theirs_access, theirs_share in file_opens(emu).get(path.upper(), []) if theirs_access)


def record_open(emu, path: str, handle: int, access: int, share: int) -> None:
    from .processes import process_id

    file_opens(emu).setdefault(path.upper(), []).append((process_id(emu), handle, access, share))


def release_locks(emu, pid: int, handle: Optional[int] = None) -> None:
    """The locks and opens of a handle (or, with no handle, of every handle of the process) go."""
    for table in (file_locks(emu), file_opens(emu)):
        for held in table.values():
            held[:] = [entry for entry in held if entry[0] != pid or (handle is not None and entry[1] != handle)]


def _close_file(emu, handle) -> bool:
    from .processes import process_id

    if emu.handles.pop(handle, None) is None:
        return False
    release_locks(emu, process_id(emu), handle)
    return True


@api("GetVolumeInformationA", 8)
def GetVolumeInformationA(emu, root, name, name_size, p_serial, p_max, p_flags, fs, fs_size):
    if name and name_size:
        emu.write(name, b"\0")
    if p_serial:
        emu.put_u32(p_serial, 0x12345678)
    if p_max:
        emu.put_u32(p_max, 255)
    if p_flags:
        emu.put_u32(p_flags, 0x3)  # case-preserving, case-sensitive search
    if fs and fs_size > 4:
        emu.write(fs, b"FAT\0")
    return 1


FORMAT_MESSAGE_ALLOCATE_BUFFER = 0x100
FORMAT_MESSAGE_IGNORE_INSERTS = 0x200
FORMAT_MESSAGE_FROM_STRING = 0x400
FORMAT_MESSAGE_ARGUMENT_ARRAY = 0x2000


def _format_message(wide: bool):
    def handler(emu, flags, source, message, language, buf, size, args):
        """Only messages given as a string (FORMAT_MESSAGE_FROM_STRING): there is no system message table.
        Inserts are %1 to %99, each optionally with a printf format (%1!d!), taken from a va_list or, with
        FORMAT_MESSAGE_ARGUMENT_ARRAY, an array, with a pointer-sized slot for each; one without a format is a string
        of the function's own kind. %0 ends the message, %% is %, %n a new line."""
        import re

        from .user32 import _format, _format_wide, _wtext

        emu.events.append(("FormatMessageA", (flags, message)))
        if not flags & FORMAT_MESSAGE_FROM_STRING:
            return 0
        text = _wtext(emu, source) if wide else emu.cstr(source).decode("latin-1")
        if args and not flags & FORMAT_MESSAGE_ARGUMENT_ARRAY:
            args = emu.ptr(args)  # a pointer to a va_list

        def insert(m):
            if m.group(0) == "%%":
                return "%"
            if m.group(0) == "%n":
                return "\r\n"
            if flags & FORMAT_MESSAGE_IGNORE_INSERTS or not args:
                return m.group(0)
            spec = "%" + (m.group(2) or "s")
            slot = args + emu.pointer_size * (int(m.group(1)) - 1)
            if wide:
                return _format_wide(emu, spec, slot)
            return _format(emu, spec.encode("latin-1"), slot).decode("latin-1")

        end = re.match(r"(?:[^%]|%[^0])*", text, re.DOTALL).end()
        out = re.sub(r"%%|%n|%([1-9][0-9]?)(?:!([^!]*)!)?", insert, text[:end])
        data = (out + "\0").encode("utf-16-le", "surrogatepass") if wide else (out + "\0").encode("latin-1")
        unit = 2 if wide else 1
        length = len(data) // unit - 1
        if flags & FORMAT_MESSAGE_ALLOCATE_BUFFER:
            block = emu.alloc(max(len(data), size * unit))
            emu.write(block, data)
            emu.put_ptr(buf, block)
        else:
            if length + 1 > size:
                emu.last_error = 122  # ERROR_INSUFFICIENT_BUFFER
                return 0
            emu.write(buf, data)
        return length
    return handler


HANDLERS["FormatMessageA"] = (_format_message(False), 7)
HANDLERS["FormatMessageW"] = (_format_message(True), 7)


@api("GetDateFormatA", 6)
def GetDateFormatA(emu, lcid, flags, p_date, fmt, buf, size):
    """US English dates: the short form (M/d/yy) unless DATE_LONGDATE (2), "dddd, MMMM dd, yyyy"."""
    year, month, _, day = struct.unpack("<4H", emu.read(p_date, 8)) if p_date else (1996, 1, 0, 1)
    d = date_to_format(emu, year, month, day)
    if d is None:
        return 0
    if fmt:
        text = _date_picture(emu.cstr(fmt).decode("cp1252"), d, year)
    elif flags & 2:
        text = _date_picture("dddd, MMMM dd, yyyy", d, year)
    else:
        text = f"{d.month}/{d.day}/{year % 100:02d}"
    out = text.encode("cp1252")
    if size == 0:
        return len(out) + 1
    if len(out) + 1 > size:
        return 0
    emu.write(buf, out + b"\0")
    return len(out) + 1


def date_to_format(emu, year: int, month: int, day: int):
    """The datetime.date GetDateFormatA and GetDateFormatW fill a picture from (_date_picture, with the year itself),
    or None, ERROR_INVALID_PARAMETER set, when the SYSTEMTIME's date isn't one. A SYSTEMTIME's year is 1601-30827
    (SYSTEMTIME's documentation); GetDateFormat fails with ERROR_INVALID_PARAMETER when a parameter is invalid (its
    documentation). Wine's get_date_format checks the date with SystemTimeToFileTime, so every year to 30827 is
    formatted, "yyyy" giving all its digits; a year after 9999 is given by calendar_date."""
    found = calendar_date(year, month, day)
    if found is None or not 1601 <= year <= 30827:
        emu.last_error = 87  # ERROR_INVALID_PARAMETER
        return None
    return found[0]


def _date_picture(picture: str, d, year: Optional[int] = None) -> str:
    """A date picture filled in from `d` (a datetime.date), the year being `year` when it is given (a year after 9999,
    whose names `d` gives from the same day of a year 400 years before: calendar_date)."""
    import re

    year = d.year if year is None else year
    names = {"dddd": d.strftime("%A"), "ddd": d.strftime("%a"), "dd": f"{d.day:02d}", "d": str(d.day),
             "MMMM": d.strftime("%B"), "MMM": d.strftime("%b"), "MM": f"{d.month:02d}", "M": str(d.month),
             "yyyy": f"{year:04d}", "yy": f"{year % 100:02d}", "y": str(year % 10)}
    return re.sub(r"dddd|ddd|dd|d|MMMM|MMM|MM|M|yyyy|yy|y|'[^']*'",
                  lambda m: m.group(0)[1:-1] if m.group(0).startswith("'") else names[m.group(0)], picture)


# ----- WinMM, loaded at run time to play sounds -----------------------------------------------------------


SND_MEMORY = 0x4


def _sounds(emu) -> list:
    """Every sound played, in order: (what, flags), `what` the file or alias named, a resource's ID, None (stop
    playing), or for SND_MEMORY the wave itself (the Office Assistant's characters play theirs from memory)."""
    return emu.state.setdefault("sounds_played", [])


def _sound(emu, sound, flags, wide=False):
    if not sound or sound < 0x10000:
        return sound or None
    if flags & SND_MEMORY:  # a RIFF wave in memory: its chunk's size is in its header
        return bytes(emu.read(sound, 8 + emu.u32(sound + 4)))
    if wide:
        from . import filesystem

        return filesystem._text(emu, sound, True)
    return emu.cstr(sound).decode("cp1252")


def _snd_play_sound(emu, sound, flags):
    _sounds(emu).append((_sound(emu, sound, flags), flags))
    return 1


def _snd_play_sound_w(emu, sound, flags):
    _sounds(emu).append((_sound(emu, sound, flags, True), flags))
    return 1


def _play_sound(emu, sound, module, flags):
    _sounds(emu).append((_sound(emu, sound, flags), flags))
    return 1


def _play_sound_w(emu, sound, module, flags):
    _sounds(emu).append((_sound(emu, sound, flags, True), flags))
    return 1


FAKE_MODULES["WINMM.DLL"] = {"sndPlaySoundA": (_snd_play_sound, 2), "PlaySoundA": (_play_sound, 3),
                             "sndPlaySound": (_snd_play_sound, 2), "PlaySound": (_play_sound, 3),
                             "sndPlaySoundW": (_snd_play_sound_w, 2), "PlaySoundW": (_play_sound_w, 3),
                             "mmsystemGetVersion": (lambda emu: emu.state.get("winmm_version", 0x030A), 0), "waveOutGetNumDevs": (lambda emu: 1, 0)}


ACMERR_NOTPOSSIBLE = 512

# The Audio Compression Manager with no codec installed: a stream that would convert a compressed sound can't be opened
# ("ACMERR_NOTPOSSIBLE: The requested operation cannot be performed", Microsoft's acmStreamOpen; Wine gives it when no
# driver takes the formats), so the sound isn't played.
FAKE_MODULES["MSACM32.DLL"] = {
    "acmStreamOpen": (lambda emu, *args: ACMERR_NOTPOSSIBLE, 8), "acmStreamClose": (lambda emu, *args: 5, 2),
    "acmStreamSize": (lambda emu, *args: 5, 4), "acmStreamPrepareHeader": (lambda emu, *args: 5, 3),
    "acmStreamUnprepareHeader": (lambda emu, *args: 5, 3), "acmStreamConvert": (lambda emu, *args: 5, 3),
    "acmFormatSuggest": (lambda emu, *args: ACMERR_NOTPOSSIBLE, 5)}  # 5: MMSYSERR_INVALHANDLE


# ----- WMSUI32, the Exchange client's mail UI, loaded at run time to open a message -----------------------------


def _wmsui32_15(emu, *args):
    """Ordinal 15, which RULESWIZ.DLL calls to open a message from the New Item Alert window. Its twelve arguments
    are recorded in events, and it succeeds without showing anything."""
    emu.events.append(("WMSUI32#15", args))
    return 0


FAKE_MODULES["WMSUI32.DLL"] = {15: (_wmsui32_15, 12)}


def wide_versions(texts: Dict[str, Tuple[int, ...]]) -> None:
    """Register the W version of each A function named (without its letter), which differ only in the encoding of the
    strings they are given: the arguments numbered."""

    from .user32 import _ansi

    def register(name: str, strings: Tuple[int, ...]) -> None:
        function, nargs = HANDLERS[name + "A"]

        def wide(emu, *args):
            values = list(args)
            for i in strings:
                values[i] = _ansi(emu, values[i])
            return function(emu, *values)

        assert name + "W" not in HANDLERS, name
        HANDLERS[name + "W"] = (wide if strings else function, nargs)

    for each, which in texts.items():
        register(each, which)
