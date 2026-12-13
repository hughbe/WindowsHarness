"""Run a 16-bit Windows program (an NE executable) headless, as `emu` runs a 32-bit one: Org Plus for Windows 3.0's
`OPW.EXE` (OrgPlusChartReader's `orgharness.orgplus3`), with the DLLs on its disc.

Unicorn runs the program's own code in 16-bit protected mode at ring 3, with selectors in an LDT as Windows 3.1
enhanced mode gives them: every segment of the program and every global memory block has one (`…7`), a moveable
block's handle is its selector less one (`…6`) and GlobalLock returns selector:0. A block over 64 KB gets a run of
selectors `__AHINCR` (8) apart. Its floating point is real x87 code (the NE "OS fixups" that would turn it into
emulator calls are left alone), which Unicorn runs.

Every module whose file is on the virtual disk is loaded as Windows loads it (`load_module`): the program, the DLLs it
imports from, and those it loads with LoadLibrary. Each segment is a global block, with its relocations applied: far
pointers between segments get their selectors, an import from a loaded module the address of its export, and an
import from one of Windows's own modules (`SYSTEM_MODULES`) a far pointer into a thunk segment. A library has its own
DGROUP, its exports' prologues patched to load it, and its entry point run before the program starts (or when
LoadLibrary loads it); the last FreeLibrary unloads it through its WEP.

A thunk is `int 0xF0; retf N`. The interrupt hook only notes the interrupt and stops Unicorn; `_execute` then runs the
Python handler, registered with `api16`, which gets the arguments the program pushed (Pascal order: the first argument
deepest) and returns AX, or DX:AX, and the program goes on with the `retf`, which pops the arguments as the real call
would. `int 21h` goes the same way. No handler runs inside Unicorn: a handler that calls back into the program, which
then makes another import call, would re-enter Unicorn from its interrupt hook, and that crashes it. An import without
a handler stops the run with its name, so stubs are added as code paths are reached.

The program's automatic data segment (DGROUP) holds the static data, then the stack, then the local heap, with the
instance header (`pStackTop`…) at its start as InitTask leaves it. SS = DS = DGROUP, as in every Windows task; a
library's code runs on the same stack with DS its own DGROUP, where its own local heap is.

A handler may call back into the program (a window procedure, an enumeration callback) with `call`: the nested call
runs on the stack below the interrupted one, in a run of its own. When the program asks for a message and there is
none, its message loop is parked (`idle`), the run returns, and the next `call` or `resume` runs on below the parked
frame, so WinMain's locals stay intact and posted messages go through the program's own loop.

    w = Win16(orgplus3.files()["OPW.EXE"], files={...})
    w.start()                       # the C runtime's start-up and WinMain, up to its message loop
    w.call(w.export("OEMOPENCHART"), "p", [w.far_string(b"C:\\\\SAMPLE2.OPX")])
"""

from __future__ import annotations

import copy
import ctypes
import struct
from dataclasses import dataclass, field
from typing import Callable, Dict, List, Optional, Tuple

from unicorn import UC_ARCH_X86, UC_HOOK_INTR, UC_HOOK_MEM_INVALID, UC_MODE_32, UC_PROT_ALL, Uc, UcError
from unicorn.x86_const import (
    UC_X86_REG_AX, UC_X86_REG_BP, UC_X86_REG_CS, UC_X86_REG_DS, UC_X86_REG_DX, UC_X86_REG_ES, UC_X86_REG_FPCW,
    UC_X86_REG_GDTR, UC_X86_REG_IP, UC_X86_REG_LDTR, UC_X86_REG_SP, UC_X86_REG_SS,
)

from .emu import EmuError

GDT_BASE = 0x00010000
LDT_BASE = 0x00020000  # 8192 descriptors
RING0_BASE = 0x00030000  # the code and stack that drop to ring 3
GLOBAL_BASE = 0x00100000  # global memory: the program's segments and every GlobalAlloc
GLOBAL_SIZE = 0x0FF00000
FIRST_INDEX = 0x100  # the first LDT index handed out; selector 0x0807
DEFAULT_BUDGET = 200_000_000

AHINCR, AHSHIFT = 8, 3
THUNK_INT = 0xF0  # a thunk is `int 0xF0; retf N`
MAX_TRAPS = 5_000_000  # imports and interrupts in one top-level run: more is a loop
WINFLAGS = 0x0001 | 0x0008 | 0x0020 | 0x0400  # WF_PMODE | WF_CPU486 | WF_ENHANCED | WF_80x87

GMEM_FIXED, GMEM_MOVEABLE, GMEM_ZEROINIT, GMEM_MODIFY, GMEM_DISCARDABLE = 0, 2, 0x40, 0x80, 0x100

# A handler's arguments, one letter each: w a word, s a signed word, l a dword, i a signed dword, p a far pointer
# (given as the raw 32-bit selector:offset; `lin` turns it into an address).
SIZES = {"w": 2, "s": 2, "l": 4, "i": 4, "p": 4}

HANDLERS16: Dict[str, Tuple[Callable, Optional[str], str]] = {}


def api16(module: str, name: str, args: Optional[str] = "", ret: str = "w"):
    """Register a handler for MODULE.name. `args` is the letters above, or None for a call that reads its own
    (cdecl `_wsprintf`, register-based `DOS3Call`). `ret` is w (AX), l (DX:AX) or "" (leave AX alone)."""

    def register(fn: Callable) -> Callable:
        HANDLERS16[f"{module}.{name}"] = (fn, args, ret)
        return fn

    return register


def const16(module: str, name: str, args: str, value: int, ret: str = "w") -> None:
    api16(module, name, args, ret)(lambda w, *a: value)


def _signed16(v: int) -> int:
    return v - 0x10000 if v & 0x8000 else v


def _signed32(v: int) -> int:
    return v - (1 << 32) if v & 0x80000000 else v


@dataclass
class Block:
    """A global memory block: its first selector, linear address, size and how many selectors it spans."""

    selector: int
    base: int
    size: int
    count: int  # selectors
    flags: int
    capacity: int
    locks: int = 0
    code: bool = False
    owner: str = ""

    @property
    def handle(self) -> int:
        return self.selector - 1 if self.flags & GMEM_MOVEABLE else self.selector


# Modules Windows itself provides: the harness answers their calls in Python. Every other module an import names is
# loaded from its file when the disk has it (CTL3DV2.DLL, IMAGEMAN.DLL and IMAGEMAN's drivers, such as IMGBMP.DIL), and
# runs as the program does.
SYSTEM_MODULES = ("KERNEL", "USER", "GDI", "KEYBOARD", "WIN87EM", "COMMDLG", "OLESVR", "SHELL", "SOUND", "TOOLHELP")


def _resident_name(data: bytes) -> str:
    """An NE file's module name: the first entry of its resident-name table."""
    ne = struct.unpack_from("<I", data, 0x3C)[0]
    table = ne + struct.unpack_from("<H", data, ne + 0x26)[0]
    return data[table + 1:table + 1 + data[table]].decode("latin-1")


@dataclass
class Module:
    """A loaded NE module: the program or a library. Its instance handle is its DGROUP's selector, as in Windows 3.1;
    its module handle a small block of its own."""

    name: str
    path: bytes
    data: bytes
    ne: object
    library: bool
    handle: int
    heap_size: int
    stack_size: int
    entry: Tuple[int, int]
    selectors: Dict[int, int] = field(default_factory=dict)  # segment number -> selector
    dgroup: int = 0
    stack_top: int = 0
    heap_start: int = 0
    heap_end: int = 0
    usage: int = 1

    @property
    def instance(self) -> int:
        return self.dgroup or self.handle

    def __deepcopy__(self, memo) -> "Module":
        """Snapshots copy what loading and running change; the file and its parse are shared."""
        copied = copy.copy(self)
        copied.selectors = dict(self.selectors)
        memo[id(self)] = copied
        return copied

    def entry_point(self, label: str) -> Optional[Tuple[int, int]]:
        """(segment, offset) of an export, by name or `#ordinal`."""
        if label.startswith("#"):
            return self.ne.entries.get(int(label[1:]))
        for at, name in self.ne.names.items():
            if name.upper() == label.upper():
                return at
        return None


@dataclass
class Idle:
    """The program's message loop, parked in GetMessage (or WaitMessage) with nothing to do."""

    context: object
    sp: int
    msg: int  # the far pointer GetMessage was given
    name: str
    args: tuple


class Win16:
    def __init__(self, exe: bytes, files: Optional[Dict[str, bytes]] = None, command_line: bytes = b"",
                 module_path: bytes = b"C:\\OPW\\OPW.EXE"):
        # They register their handlers. A program's own stand-ins, such as OPW.EXE's (OrgPlusChartReader's
        # orgharness.opw16), register themselves when imported.
        from . import gdi16, kernel16, user16  # noqa: F401

        self.module_path = module_path
        self.command_line = command_line
        self.files: Dict[str, bytearray] = {k.upper(): bytearray(v) for k, v in (files or {}).items()}
        self.files.setdefault(module_path.decode("latin-1").upper(), bytearray(exe))
        self.files.setdefault("C:\\WINDOWS\\WIN.INI", bytearray(kernel16.WIN_INI.replace(b"\n", b"\r\n")))
        self.state: Dict[str, object] = {}
        self.api_log: List[tuple] = []
        self.log_apis = True
        self.events: List[tuple] = []
        self.messages: List[str] = []  # the text of every MessageBox
        self.gdi_log: List[tuple] = []
        self.call_observers: List[Callable] = []
        self.handlers = dict(HANDLERS16)
        self.idle: Optional[Idle] = None
        self.depth = 0
        self._error: Optional[EmuError] = None
        self._budget = DEFAULT_BUDGET
        self._resume_ip: Optional[int] = None

        self.uc = Uc(UC_ARCH_X86, UC_MODE_32)
        self.uc.mem_map(GDT_BASE, 0x30000, UC_PROT_ALL)
        self.uc.mem_map(GLOBAL_BASE, GLOBAL_SIZE, UC_PROT_ALL)
        self.blocks: Dict[int, Block] = {}  # first selector -> block
        self.selector_block: Dict[int, int] = {}  # every selector -> its block's first selector
        self.free_indices: List[int] = []
        self.next_index = FIRST_INDEX
        self.global_top = GLOBAL_BASE
        self.free_ranges: List[Tuple[int, int]] = []  # (base, size), reused first-fit
        self.bases: Dict[int, int] = {}  # every LDT selector in use -> its base, as its descriptor says
        self.modules: Dict[str, Module] = {}  # upper-case module name -> module, the program first
        self.segment_owner: Dict[int, Tuple[str, int]] = {}  # a segment's selector -> (module, segment number)
        self._pending_libraries: List[Module] = []
        self._resources: Dict[str, Dict] = {}  # module name -> (type, name) -> data, read once
        self._strings: Dict[str, Dict[int, str]] = {}

        self._init_descriptors()
        self.uc.hook_add(UC_HOOK_INTR, self._on_interrupt)
        self._init_fast_registers()
        self.uc.hook_add(UC_HOOK_MEM_INVALID, self._on_bad_memory)
        self._init_thunks()
        self.main = self._load_program(exe)

    def _load_program(self, exe: bytes) -> "Module":
        """The program's module, loaded with the libraries it links to; their start-up runs on the program's stack."""
        return self.load_module(self.module_path.decode("latin-1").upper(), exe)

    # the program's module, as the rest of the harness reads it
    exe = property(lambda self: self.main.data)
    ne = property(lambda self: self.main.ne)
    module_name = property(lambda self: self.main.name)
    entry = property(lambda self: self.main.entry)
    heap_size = property(lambda self: self.main.heap_size)
    stack_size = property(lambda self: self.main.stack_size)
    dgroup = property(lambda self: self.main.dgroup)
    stack_top = property(lambda self: self.main.stack_top)
    segment_selectors = property(lambda self: self.main.selectors)

    def current_module(self) -> "Module":
        """The module whose data DS is: whose local heap LocalAlloc works in."""
        ds = self.uc.reg_read(UC_X86_REG_DS)
        for module in self.modules.values():
            if module.dgroup == ds:
                return module
        return self.main

    # ----- descriptors and selectors -------------------------------------------

    @staticmethod
    def _descriptor(base: int, limit: int, access: int) -> bytes:
        flags = 0
        if limit > 0xFFFFF:
            limit, flags = limit >> 12, 0x8  # page granularity, for the LDT's own descriptor
        return struct.pack("<HHBBBB", limit & 0xFFFF, base & 0xFFFF, (base >> 16) & 0xFF, access,
                           (flags << 4) | ((limit >> 16) & 0xF), (base >> 24) & 0xFF)

    def _init_descriptors(self) -> None:
        gdt = (bytes(8)
               + self._descriptor(RING0_BASE, 0xFFF, 0x9A)  # 0x08: ring-0 code
               + self._descriptor(RING0_BASE, 0xFFF, 0x92)  # 0x10: ring-0 stack
               + self._descriptor(LDT_BASE, 0xFFFF, 0x82))  # 0x18: the LDT
        self.uc.mem_write(GDT_BASE, gdt)
        self.uc.mem_write(RING0_BASE, b"\xCB")  # retf: to ring 3, popping SS:SP too
        self.uc.reg_write(UC_X86_REG_GDTR, (0, GDT_BASE, len(gdt) - 1, 0))
        self.uc.reg_write(UC_X86_REG_LDTR, (0x18, LDT_BASE, 0xFFFF, 0x82))

    def _set_descriptor(self, selector: int, base: int, limit: int, code: bool) -> None:
        access = 0xFA if code else 0xF2  # present, ring 3, code readable / data writable
        self.uc.mem_write(LDT_BASE + (selector & ~7), self._descriptor(base, limit, access))
        self.bases[selector | 7] = base

    def _take_selectors(self, count: int) -> int:
        for i, start in enumerate(self.free_indices):
            if all(start + k in self.free_indices for k in range(count)):
                for k in range(count):
                    self.free_indices.remove(start + k)
                return (start << 3) | 7
        start = self.next_index
        self.next_index += count
        if self.next_index > 8192:
            raise EmuError("selectors", "out of LDT selectors", 0)
        return (start << 3) | 7

    def _free_selectors(self, selector: int, count: int) -> None:
        for k in range(count):
            sel = selector + 8 * k
            self.uc.mem_write(LDT_BASE + (sel & ~7), bytes(8))
            self.bases.pop(sel | 7, None)
            self.selector_block.pop(sel, None)
            self.free_indices.append(sel >> 3)
        self.free_indices.sort()

    def _describe(self, block: Block) -> None:
        for k in range(block.count):
            remaining = block.size - 0x10000 * k
            limit = max(min(remaining, 0x10000), 1) - 1
            self._set_descriptor(block.selector + 8 * k, block.base + 0x10000 * k, limit, block.code)
            self.selector_block[block.selector + 8 * k] = block.selector
        self._reload_segments(block.selector, block.count)

    def _reload_segments(self, selector: int, count: int) -> None:
        """Segment registers keep a descriptor's base and limit from when they were loaded: reload any that hold a
        selector whose descriptor changed, as Windows does when it moves a block."""
        if self.depth == 0 and self.idle is None:
            return
        for reg in (UC_X86_REG_DS, UC_X86_REG_ES):
            value = self.uc.reg_read(reg)
            if selector <= value < selector + 8 * count:
                self.uc.reg_write(reg, value)

    # ----- global memory -------------------------------------------------------

    def _linear_alloc(self, size: int) -> int:
        size = (size + 15) & ~15
        for i, (base, free) in enumerate(self.free_ranges):
            if free >= size:
                if free == size:
                    del self.free_ranges[i]
                else:
                    self.free_ranges[i] = (base + size, free - size)
                return base
        base = self.global_top
        self.global_top += size
        if self.global_top > GLOBAL_BASE + GLOBAL_SIZE:
            raise EmuError("memory", "global memory exhausted", 0)
        return base

    def _linear_free(self, base: int, size: int) -> None:
        size = (size + 15) & ~15
        self.free_ranges.append((base, size))
        self.free_ranges.sort()
        merged: List[Tuple[int, int]] = []
        for b, s in self.free_ranges:
            if merged and merged[-1][0] + merged[-1][1] == b:
                merged[-1] = (merged[-1][0], merged[-1][1] + s)
            else:
                merged.append((b, s))
        self.free_ranges = merged

    def global_alloc(self, size: int, flags: int = GMEM_MOVEABLE, code: bool = False, owner: str = "") -> int:
        """A new global block; returns its handle. Blocks are always zeroed, so runs are reproducible."""
        size = max(size, 1)
        count = (size + 0xFFFF) >> 16
        capacity = (size + 15) & ~15
        base = self._linear_alloc(capacity)
        self.uc.mem_write(base, bytes(capacity))
        selector = self._take_selectors(count)
        block = Block(selector, base, size, count, flags, capacity, code=code, owner=owner)
        self.blocks[selector] = block
        self._describe(block)
        return block.handle

    def block(self, handle_or_selector: int) -> Optional[Block]:
        """The block a handle or any of its selectors names."""
        first = self.selector_block.get(handle_or_selector | 1 | 6)
        if first is None:
            return None
        return self.blocks.get(first)

    def global_realloc(self, handle: int, size: int, flags: int) -> int:
        block = self.block(handle)
        if block is None:
            return 0
        if flags & GMEM_MODIFY:
            block.flags = (block.flags & ~GMEM_DISCARDABLE) | (flags & GMEM_DISCARDABLE)
            return block.handle
        size = max(size, 1)
        count = (size + 0xFFFF) >> 16
        if size <= block.capacity and count == block.count:
            if size > block.size:
                self.uc.mem_write(block.base + block.size, bytes(size - block.size))
            block.size = size
            self._describe(block)
            return block.handle
        if not block.flags & GMEM_MOVEABLE and count == block.count:
            pass  # a fixed block may move if its selector stays: as Windows does with GMEM_MOVEABLE in flags
        capacity = (size + 15) & ~15
        base = self._linear_alloc(capacity)
        keep = min(block.size, size)
        self.uc.mem_write(base, bytes(self.uc.mem_read(block.base, keep)) + bytes(capacity - keep))
        self._linear_free(block.base, block.capacity)
        block.base, block.size, block.capacity = base, size, capacity
        if count != block.count:
            old = block.selector
            del self.blocks[old]
            self._free_selectors(old, block.count)
            block.selector = self._take_selectors(count)
            block.count = count
            self.blocks[block.selector] = block
        self._describe(block)
        return block.handle

    def global_free(self, handle: int) -> int:
        block = self.block(handle)
        if block is None:
            return handle
        del self.blocks[block.selector]
        self._free_selectors(block.selector, block.count)
        self._linear_free(block.base, block.capacity)
        return 0

    # ----- addresses -----------------------------------------------------------

    def base_of(self, selector: int) -> int:
        """The linear address a selector starts at."""
        base = self.bases.get(selector | 7) if selector & 4 else None
        if base is None:
            raise EmuError("bad-selector", f"selector {selector:#06x} is not in the LDT", 0)
        return base

    def lin(self, far: int) -> int:
        """The linear address of a far pointer (selector in the high word)."""
        selector, offset = far >> 16, far & 0xFFFF
        if not selector:
            raise EmuError("null-pointer", f"NULL far pointer {far:#010x}", 0)
        return self.base_of(selector) + offset

    def far(self, selector: int, offset: int = 0) -> int:
        return (selector << 16) | (offset & 0xFFFF)

    def read(self, addr: int, size: int) -> bytes:
        return bytes(self.uc.mem_read(addr, size))

    def write(self, addr: int, data: bytes) -> None:
        self.uc.mem_write(addr, bytes(data))

    def u16(self, addr: int) -> int:
        return struct.unpack("<H", self.read(addr, 2))[0]

    def u32(self, addr: int) -> int:
        return struct.unpack("<I", self.read(addr, 4))[0]

    def cstr(self, addr: int, limit: int = 0x10000) -> bytes:
        out = bytearray()
        while len(out) < limit:
            chunk = bytes(self.uc.mem_read(addr + len(out), 64))
            nul = chunk.find(b"\0")
            if nul >= 0:
                return bytes(out + chunk[:nul])
            out += chunk
        return bytes(out[:limit])

    def far_cstr(self, far: int) -> bytes:
        return self.cstr(self.lin(far))

    def far_bytes(self, data: bytes, owner: str = "harness") -> int:
        """Bytes in a new fixed global block, as a far pointer."""
        handle = self.global_alloc(len(data), GMEM_FIXED, owner=owner)
        self.write(self.base_of(handle), data)
        return self.far(handle)

    def far_string(self, text: bytes) -> int:
        return self.far_bytes(text + b"\0")

    def address(self, selector: int, offset: int) -> str:
        """selector:offset as segment:offset in the program's numbering (`16:4880`), where it is in the program."""
        owner = self.segment_owner.get(selector)
        if owner:
            module, number = owner
            return f"{number}:{offset:04X}" if module == self.main.name.upper() else f"{module}!{number}:{offset:04X}"
        if selector == self.thunk_selector:
            return f"thunk:{offset:04X}"
        return f"{selector:04X}:{offset:04X}"

    # ----- DGROUP and the local heap --------------------------------------------

    @property
    def ds_base(self) -> int:
        return self.base_of(self.dgroup)

    def near(self, offset: int, module: Optional["Module"] = None) -> int:
        """The linear address of a near pointer into a module's DGROUP (the program's, unless given)."""
        return self.base_of((module or self.main).dgroup) + (offset & 0xFFFF)

    # ----- loading -------------------------------------------------------------

    def _init_thunks(self) -> None:
        # the thunk segment: one `int 0xF0; retf N` per import, and the landings of calls made by the harness
        handle = self.global_alloc(0x10000, GMEM_FIXED, code=True, owner="thunks")
        self.thunk_selector = handle
        self.thunk_base = self.base_of(handle)
        self.thunks: Dict[int, str] = {}  # offset of the int -> "MODULE.name"
        self.thunk_by_name: Dict[str, int] = {}
        self.stop_offset = 0xFF00  # returns from calls made by the harness land at stop_offset - 2 * depth
        self.next_thunk = 0x10
        self.write(self.thunk_base + 0xFF00 - 0x80, b"\xCB" * 0x100)  # never executed: emu_start stops on arrival

    def find_module_file(self, name: bytes) -> Optional[str]:
        """Where Windows would find a module: a path as given, else the program's directory, the current directory,
        the Windows and system directories (a module name without an extension is a .DLL)."""
        from . import kernel16

        name = name.upper()
        cwd = kernel16.current_dir(self)
        if b"\\" in name or b":" in name:
            path = kernel16.full_path(name, cwd)
            return path if path in self.files else None
        if b"." not in name:
            name += b".DLL"
        program = self.module_path.rsplit(b"\\", 1)[0] if b"\\" in self.module_path else cwd
        for directory in (cwd, program, kernel16.WINDOWS_DIR, kernel16.SYSTEM_DIR):
            path = kernel16.full_path(directory + b"\\" + name)
            if path in self.files:
                return path
        return None

    def load_module(self, path: str, data: Optional[bytes] = None) -> "Module":
        """Load an NE module, as LoadModule does: its segments, its automatic data segment, the modules it imports
        from (real ones first, when their files are on the disk), its relocations, and, for a library, its
        initialisation. Loading a module already loaded counts another use of it."""
        from .ne import NE

        if data is None:
            data = bytes(self.files[path])
        ne = NE(data)
        name = _resident_name(data)
        loaded = self.modules.get(name.upper())
        if loaded is not None:
            loaded.usage += 1
            return loaded
        ne_off = struct.unpack_from("<I", data, 0x3C)[0]

        def word(at: int) -> int:
            return struct.unpack_from("<H", data, ne_off + at)[0]

        library = bool(word(0x0C) & 0x8000)
        handle = self.global_alloc(0x40, GMEM_FIXED, owner=f"{name} module")  # the module's handle, as Windows's
        module = Module(name, path.encode("latin-1"), data, ne, library, handle, heap_size=word(0x10),
                        stack_size=word(0x12), entry=(word(0x16), word(0x14)))
        shift = word(0x32)
        table = ne_off + word(0x22)
        raw: List[Tuple[int, int, int, int]] = []
        for number in range(1, word(0x1C) + 1):
            offset, length, flags, alloc = struct.unpack_from("<4H", data, table + 8 * (number - 1))
            raw.append((offset << shift, length or (0x10000 if offset else 0), flags, alloc or 0x10000))
            code = not flags & 1
            size = 0x10000 if number == ne.data_segment else alloc or 0x10000  # DGROUP may grow to 64 KB
            selector = self.global_alloc(size, GMEM_MOVEABLE if flags & 0x10 else GMEM_FIXED, code=code,
                                         owner=f"{name} segment {number}") | 1
            module.selectors[number] = selector
            self.segment_owner[selector] = (name.upper(), number)
        if ne.data_segment:
            module.dgroup = module.selectors[ne.data_segment]
            data_alloc = raw[ne.data_segment - 1][3]
            if library:
                module.heap_start = data_alloc  # LocalInit moves it if the library's start-up asks
            else:
                module.stack_top = (data_alloc + module.stack_size) & ~1
                module.heap_start = module.stack_top
            module.heap_end = 0xFFF0
        self.modules[name.upper()] = module
        if not hasattr(self, "main"):
            self.main = module  # the task: libraries start on its stack
        for imported in ne.modules:  # implicit links: real modules load first
            if imported.upper() not in self.modules and imported.upper() not in SYSTEM_MODULES:
                found = self.find_module_file(imported.encode("latin-1"))
                if found:
                    self.load_module(found)
        for number, (offset, length, flags, _alloc) in enumerate(raw, 1):
            segment = bytearray(data[offset:offset + length]) if offset else bytearray()
            if flags & 0x100 and offset:
                self._relocate(module, number, segment, offset + length)
            if library:
                self._patch_prologues(module, number, segment)
            if segment:
                self.write(self.base_of(module.selectors[number]), bytes(segment))
        if library:
            self._init_library(module)
        return module

    def _patch_prologues(self, module: "Module", number: int, segment: bytearray) -> None:
        """A library's exported routines start `mov ax, ds; nop` (or `push ds; pop ax; nop`), and Windows rewrites
        that as `mov ax, DGROUP` when it loads the library, so each routine switches to the library's data."""
        if not module.dgroup:
            return
        for segment_number, offset in module.ne.entries.values():
            if segment_number == number and bytes(segment[offset:offset + 3]) in (b"\x8C\xD8\x90", b"\x1E\x58\x90"):
                segment[offset:offset + 3] = struct.pack("<BH", 0xB8, module.dgroup)

    def load_library(self, name: bytes) -> Optional["Module"]:
        """LoadLibrary: find a library as Windows does (`find_module_file`), load and start it, or count another use
        of it when it is loaded already. None when its file isn't there."""
        path = self.find_module_file(name)
        return self.load_module(path) if path else None

    def free_module(self, module: "Module") -> None:
        """Count a use of a library off; at none, unload it as Windows does: call its WEP (WEP_FREE_DLL), free its
        segments and forget it, so that loading it again starts it afresh."""
        module.usage -= 1
        if module.usage > 0 or not module.library:
            return
        wep = module.entry_point("WEP")
        if wep is not None:
            self.call((module.selectors[wep[0]], wep[1]), "w", (0,))
        self.events.append(("FreeModule", module.name))
        for selector in module.selectors.values():
            self.segment_owner.pop(selector, None)
            self.global_free(selector)
        self.global_free(module.handle)
        del self.modules[module.name.upper()]
        self._resources.pop(module.name, None)
        self._strings.pop(module.name, None)

    def _init_library(self, module: "Module") -> None:
        """Call a library's entry point as Windows does: DI its instance, DS its data, CX its heap size, ES:SI an
        empty command line, on the task's stack. It returns nonzero when it started. Libraries the program links to
        start when the task does, before its own start-up (`start`)."""
        if not module.entry[0]:
            return
        if not hasattr(self, "psp"):
            self._pending_libraries.append(module)
            return
        empty = self.far_string(b"")
        result = self.call((module.selectors[module.entry[0]], module.entry[1]), regs={
            "di": module.instance, "ds": module.dgroup or 0, "cx": module.heap_size, "es": empty >> 16,
            "si": empty & 0xFFFF})
        self.events.append(("LibMain", module.name, result & 0xFFFF))
        if not result & 0xFFFF:
            raise EmuError("library", f"{module.name} failed to start", 0)

    def thunk(self, name: str) -> int:
        """The far pointer of the thunk for MODULE.name, made on first use."""
        if name in self.thunk_by_name:
            return self.far(self.thunk_selector, self.thunk_by_name[name])
        offset = self.next_thunk
        handler = self.handlers.get(name)
        args = handler[1] if handler else ""
        size = sum(SIZES[c] for c in args) if args else 0
        code = struct.pack("<BB", 0xCD, THUNK_INT) + (struct.pack("<BH", 0xCA, size) if size else b"\xCB")
        self.write(self.thunk_base + offset, code)
        self.next_thunk += 6
        if self.next_thunk >= self.stop_offset - 0x100:
            raise EmuError("thunks", "out of thunk space", 0)
        self.thunks[offset] = name
        self.thunk_by_name[name] = offset
        return self.far(self.thunk_selector, offset)

    IMPORT_CONSTANTS = {"KERNEL.__AHINCR": AHINCR, "KERNEL.__AHSHIFT": AHSHIFT, "KERNEL.__WINFLAGS": WINFLAGS}

    def import_name(self, module: "Module", module_index: int, ordinal: int, by_name: bool = False) -> str:
        from .ne import _ORDINALS

        imported = module.ne.modules[module_index - 1]
        if by_name:
            data = module.data
            ne_off = struct.unpack_from("<I", data, 0x3C)[0]
            at = ne_off + struct.unpack_from("<H", data, ne_off + 0x2A)[0] + ordinal
            return f"{imported}.{data[at + 1:at + 1 + data[at]].decode('latin-1')}"
        name = _ORDINALS.get(imported, {}).get(ordinal)
        return f"{imported}.{name or f'#{ordinal}'}"

    def resolve(self, name: str) -> int:
        """The far pointer an import of MODULE.name (or MODULE.#ordinal) gets: the entry point of a loaded module,
        or a thunk to its handler."""
        module_name, label = name.split(".", 1)
        module = self.modules.get(module_name.upper())
        if module is not None:
            target = module.entry_point(label)
            if target is None:
                raise EmuError("import", f"{module_name} exports no {label}", 0)
            return self.far(module.selectors[target[0]], target[1])
        return self.thunk(name)

    def _relocate(self, module: "Module", number: int, data: bytearray, pos: int) -> None:
        """Apply a segment's relocations: NE source types 0 (low byte), 2 (selector), 3 (far pointer), 5 (offset)."""
        raw = module.data
        count = struct.unpack_from("<H", raw, pos)[0]
        for i in range(count):
            source, kind, at, a, b = struct.unpack_from("<BBHHH", raw, pos + 2 + 8 * i)
            target = kind & 3
            if target == 3:
                continue  # floating point: the x87 instructions stay as they are
            if target == 0:
                segment, offset = module.ne.entries[b] if a == 0xFF else (a, b)
                selector, offset = module.selectors[segment], offset
            else:
                name = self.import_name(module, a, b, by_name=target == 2)
                if name in self.IMPORT_CONSTANTS:
                    selector = offset = self.IMPORT_CONSTANTS[name]
                else:
                    far = self.resolve(name)
                    selector, offset = far >> 16, far & 0xFFFF
            while True:
                following = struct.unpack_from("<H", data, at)[0]
                if kind & 4:  # additive
                    if source == 2:
                        struct.pack_into("<H", data, at, (following + selector) & 0xFFFF)
                    elif source == 5:
                        struct.pack_into("<H", data, at, (following + offset) & 0xFFFF)
                    elif source == 3:
                        struct.pack_into("<HH", data, at, (following + offset) & 0xFFFF, selector)
                    elif source == 0:
                        data[at] = (data[at] + offset) & 0xFF
                    break
                if source == 3:
                    struct.pack_into("<HH", data, at, offset, selector)
                elif source == 2:
                    struct.pack_into("<H", data, at, selector)
                elif source == 5:
                    struct.pack_into("<H", data, at, offset)
                elif source == 0:
                    data[at] = offset & 0xFF
                else:
                    raise EmuError("relocation", f"source type {source} in {module.name} segment {number}", at)
                if following == 0xFFFF:
                    break
                at = following

    def resource(self, instance: int, kind, name: int) -> Optional[bytes]:
        """A resource of the module `instance` names (the program's for 0), by type and by name: `name` an integer
        id or a far pointer to a name (`#n` is id n), as the resource calls take them."""
        from . import ne

        module = self.module_of(instance) if instance else self.main
        module = module or self.main
        if name >> 16:
            key = self.far_cstr(name).decode("latin-1").upper()
            key = int(key[1:]) if key.startswith("#") and key[1:].isdigit() else key
        else:
            key = name & 0xFFFF
        cache = self._resources.get(module.name)
        if cache is None:
            cache = self._resources[module.name] = {
                (k.upper() if isinstance(k, str) else k, i.upper() if isinstance(i, str) else i): data
                for k, i, data in ne.resources(module.data)}
        return cache.get((kind, key))

    def strings(self, instance: int) -> Dict[int, str]:
        """The string table of the module `instance` names (the program's for 0)."""
        from . import ne

        module = (self.module_of(instance) if instance else None) or self.main
        table = self._strings.get(module.name)
        if table is None:
            table = self._strings[module.name] = ne.strings(module.data)
        return table

    def module_of(self, handle: int) -> Optional["Module"]:
        """The module an instance handle, module handle or any of its segments' selectors names."""
        handle &= 0xFFFF
        if not handle:
            return None
        for module in self.modules.values():
            if handle | 1 in (module.handle | 1, module.instance | 1):
                return module
        owner = self.segment_owner.get(handle | 1) or self.segment_owner.get(handle | 7)
        return self.modules.get(owner[0]) if owner else None

    def export(self, name: str, module: Optional[str] = None) -> Tuple[int, int]:
        """(selector, offset) of a routine a module (the program, unless named) exports, by name."""
        found = (self.modules[module.upper()] if module else self.main).entry_point(name)
        if found is None:
            raise KeyError(name)
        target_module = self.modules[module.upper()] if module else self.main
        return target_module.selectors[found[0]], found[1]

    def routine(self, segment: int, offset: int) -> Tuple[int, int]:
        """(selector, offset) of segment:offset in the program's numbering."""
        return self.main.selectors[segment], offset

    # ----- registers ------------------------------------------------------------

    _FRAME = (UC_X86_REG_CS, UC_X86_REG_IP, UC_X86_REG_SS, UC_X86_REG_SP)

    def _init_fast_registers(self) -> None:
        """Unicorn's Python reg_read and reg_write cost several microseconds each, and every import needs a few:
        `frame` reads CS, IP, SS and SP in one C call and `set_result` writes AX and DX through reused buffers."""
        from unicorn.unicorn_py3.unicorn import uclib

        self._uclib, self._uch = uclib, self.uc._uch
        self._frame_ids = (ctypes.c_int * 4)(*self._FRAME)
        self._frame_vals = (ctypes.c_uint64 * 4)()
        self._frame_ptrs = (ctypes.c_void_p * 4)(*(ctypes.addressof(self._frame_vals) + 8 * i for i in range(4)))
        self._word = ctypes.c_uint16()
        self._word_ref = ctypes.byref(self._word)

    def frame(self) -> Tuple[int, int, int, int]:
        """CS, IP, SS and SP."""
        self._uclib.uc_reg_read_batch(self._uch, self._frame_ids, self._frame_ptrs, 4)
        v = self._frame_vals
        return v[0] & 0xFFFF, v[1] & 0xFFFF, v[2] & 0xFFFF, v[3] & 0xFFFF

    def _write_word(self, reg: int, value: int) -> None:
        self._word.value = value & 0xFFFF
        self._uclib.uc_reg_write(self._uch, reg, self._word_ref)

    def reg(self, name: str) -> int:
        from unicorn import x86_const

        return self.uc.reg_read(getattr(x86_const, f"UC_X86_REG_{name.upper()}"))

    def set_reg(self, name: str, value: int) -> None:
        from unicorn import x86_const

        self.uc.reg_write(getattr(x86_const, f"UC_X86_REG_{name.upper()}"), value)

    _spec_sizes: Dict[str, int] = {}

    def stack_args(self, sp: int, spec: str) -> List[int]:
        """The arguments of a Pascal call whose return address is at SS:sp."""
        total = sum(SIZES[c] for c in spec)
        return self._unpack_args(self.read(self.base_of(self.uc.reg_read(UC_X86_REG_SS)) + sp, 4 + total), spec)

    @staticmethod
    def _unpack_args(raw: bytes, spec: str) -> List[int]:
        """The arguments in raw, which starts with the far return address."""
        values, pos = [], len(raw)
        for c in spec:  # the first argument is the deepest
            pos -= SIZES[c]
            if SIZES[c] == 2:
                v = struct.unpack_from("<H", raw, pos)[0]
                values.append(_signed16(v) if c == "s" else v)
            else:
                v = struct.unpack_from("<I", raw, pos)[0]
                values.append(_signed32(v) if c == "i" else v)
        return values

    # ----- thunks and interrupts ----------------------------------------------

    def _import(self, offset: int, frame: Tuple[int, int, int, int]) -> None:
        """Run the handler of the import whose thunk is at offset, with the program stopped on the thunk's retf."""
        uc = self.uc
        name = self.thunks.get(offset)
        if name is None:
            self._error = EmuError("interrupt", f"int {THUNK_INT:#x} at thunk offset {offset:#06x}: no import", 0)
            return
        ss, sp = frame[2], frame[3]
        handler = self.handlers.get(name)
        fn, spec, ret_kind = handler if handler is not None else (None, None, "")
        size = self._spec_sizes.get(spec) if spec else 0
        if size is None:
            size = self._spec_sizes[spec] = sum(SIZES[c] for c in spec)
        raw = bytes(uc.mem_read(self.bases[ss | 7] + sp, 4 + size))
        ret_ip, ret_cs = struct.unpack_from("<HH", raw)
        caller = self.address(ret_cs, ret_ip)
        if handler is None:
            self._error = EmuError("unhandled-import", f"{name} called from {caller}", 0)
            return
        args = self._unpack_args(raw, spec) if spec else []
        for observer in self.call_observers:
            observer(name, args, caller)
        self.current = (name, caller, sp)
        try:
            result = fn(self, *args) if spec is not None else fn(self, sp)
        except EmuError as exc:
            if exc.eip == 0 and exc.kind not in ("idle",):
                exc = EmuError(exc.kind, f"{name} from {caller}: {exc}", 0)
            self._error = exc
            return
        except Exception as exc:  # a stub that can't handle what the program passed it
            import traceback

            self._error = EmuError("stub-error", f"{name} from {caller}: {type(exc).__name__}: {exc}\n"
                                   + traceback.format_exc(), 0)
            return
        if self._parking:
            return
        if self.log_apis:
            self.api_log.append((name, tuple(args), result, caller))
        if result is not None and ret_kind:
            self._write_word(UC_X86_REG_AX, result)
            if ret_kind == "l":
                self._write_word(UC_X86_REG_DX, result >> 16)

    _parking = False

    def park(self, msg: int, name: str, args: tuple) -> None:
        """Called by GetMessage with an empty queue: stop the run with the loop parked in the call."""
        if self.depth > 1:
            raise EmuError("idle", f"{name} with nothing to do inside a nested call (depth {self.depth})", 0)
        self.idle = Idle(self.uc.context_save(), self.uc.reg_read(UC_X86_REG_SP), msg, name, args)
        self._parking = True

    def _on_interrupt(self, uc: Uc, number: int, _user) -> None:
        """Every `int` stops the run, and `_execute` handles it outside Unicorn. Unicorn can't be re-entered from its
        interrupt hook (a handler that calls back into the program, which then makes an import call, crashes it),
        so no handler runs inside one."""
        self._trap = number
        uc.emu_stop()

    def _trap_handler(self, number: int) -> None:
        from . import kernel16

        frame = self.frame()
        cs, ip = frame[0], frame[1]  # past the int
        if number == THUNK_INT and cs == self.thunk_selector:
            self._import(ip - 2, frame)
        elif number == 0x21:
            try:
                kernel16.dos(self)
            except EmuError as exc:
                self._error = exc
        else:
            self._error = EmuError("interrupt", f"int {number:#x} at {self.address(cs, ip - 2)}", 0)

    def _on_bad_memory(self, uc: Uc, access: int, address: int, size: int, value: int, _user) -> bool:
        where = self.address(uc.reg_read(UC_X86_REG_CS), uc.reg_read(UC_X86_REG_IP))
        self._fail("bad-memory", f"access type {access} to {address:#010x} ({size} bytes) at {where}")
        return False

    def _fail(self, kind: str, message: str) -> None:
        self._error = EmuError(kind, message, 0)
        self.uc.emu_stop()

    # ----- running -------------------------------------------------------------

    _trap: Optional[int] = None

    def _execute(self, begin: int, until: int, budget: int) -> None:
        """Run from CS:begin until the linear address `until`, an error, or the message loop parks. Each `int`
        stops Unicorn; its handler runs here, then the program goes on. `budget` limits each stretch between them."""
        uc = self.uc
        self._error = None
        self._parking = False
        for _ in range(MAX_TRAPS):
            self._trap = None
            try:
                uc.emu_start(begin, until, count=budget)
            except UcError as exc:
                if self._error is None:
                    where = self.address(uc.reg_read(UC_X86_REG_CS), uc.reg_read(UC_X86_REG_IP))
                    self._error = EmuError("cpu", f"{exc} at {where}", 0)
                return
            number = self._trap
            if number is None or self._error is not None:
                return  # at `until`, out of budget, or failed
            self._trap_handler(number)
            if self._error is not None or self._parking:
                self._parking = False
                return
            begin = self.frame()[1]
        self._error = EmuError("budget", f"{MAX_TRAPS} imports and interrupts without finishing", 0)

    def _enter(self, selector: int, offset: int, sp: int, until: int, budget: int) -> None:
        """Run selector:offset on the task's stack at sp. The first entry comes from ring 0, as Windows starts a
        task: a ring-0 `retf` drops to ring 3 with the task's SS:SP; later ones are at ring 3 already."""
        if self.uc.reg_read(UC_X86_REG_SS) & 3 != 3:
            self.write(RING0_BASE + 0x800, struct.pack("<4H", offset, selector, sp, self.dgroup))
            self.uc.reg_write(UC_X86_REG_SS, 0x10)
            self.uc.reg_write(UC_X86_REG_SP, 0x800)
            self.uc.reg_write(UC_X86_REG_CS, 0x08)
            self._execute(0, until, budget)
            return
        self.uc.reg_write(UC_X86_REG_SS, self.dgroup)
        self.uc.reg_write(UC_X86_REG_SP, sp)
        self.uc.reg_write(UC_X86_REG_CS, selector)
        self._execute(offset, until, budget)

    def start(self, show: int = 1, budget: int = DEFAULT_BUDGET) -> None:
        """Run the program from its entry point, as Windows starts a task, until its message loop has nothing to do.
        Windows enters a task at ring 3 from the kernel: here a ring-0 `retf` drops to it."""
        from . import kernel16

        self.show_command = show
        self.psp = kernel16.make_psp(self)
        kernel16.write_instance_header(self)
        while self._pending_libraries:
            self._init_library(self._pending_libraries.pop(0))
        self.uc.reg_write(UC_X86_REG_DS, self.dgroup)
        self.uc.reg_write(UC_X86_REG_ES, self.psp)
        self.uc.reg_write(UC_X86_REG_FPCW, 0x037F)
        regs = {"bx": self.stack_size, "cx": self.heap_size, "di": self.instance, "si": 0, "bp": 0,
                "ax": 0, "dx": 0}
        for name, value in regs.items():
            self.set_reg(name, value)
        self.depth = 1
        try:
            self._enter(self.segment_selectors[self.entry[0]], self.entry[1], self.stack_top, 0xFFFFFFFF, budget)
        finally:
            self.depth = 0
        if self._error is not None:
            raise self._error
        if self.idle is None:
            raise EmuError("budget", f"start-up stopped after {budget} instructions at "
                           f"{self.address(self.reg('cs'), self.reg('ip'))}", 0)

    @property
    def instance(self) -> int:
        return self.main.instance  # hInstance is DGROUP's selector, as Windows 3.1 gives it

    def call(self, target: Tuple[int, int], spec: str = "", args=(), budget: Optional[int] = None,
             regs: Optional[Dict[str, int]] = None) -> int:
        """Call a far Pascal routine of the program, (selector, offset), and return DX:AX. Inside a handler this
        is a callback, on the stack below the interrupted call; at the top it runs below the parked message loop."""
        selector, offset = target
        nested = self.depth > 0
        if budget is None:
            budget = self._budget if nested else DEFAULT_BUDGET
        if not nested:
            self._budget = budget
        saved = self.uc.context_save() if nested else None
        if nested:
            sp = (self.uc.reg_read(UC_X86_REG_SP) - 0x20) & ~1
        elif self.idle is not None:
            self.uc.context_restore(self.idle.context)
            sp = (self.idle.sp - 0x40) & ~1
        else:
            sp = self.stack_top
        frame = b""
        for c, value in zip(spec, args):
            word = SIZES[c] == 2
            frame = (struct.pack("<H", value & 0xFFFF) if word else struct.pack("<I", value & 0xFFFFFFFF)) + frame
        stop = self.stop_offset - 2 * self.depth
        frame = struct.pack("<HH", stop, self.thunk_selector) + frame
        sp -= len(frame)
        self.write(self.ds_base + sp, frame)
        self.uc.reg_write(UC_X86_REG_DS, self.dgroup)
        self.uc.reg_write(UC_X86_REG_AX, self.dgroup)
        if not nested:
            self.uc.reg_write(UC_X86_REG_BP, 0)
        for name, value in (regs or {}).items():
            self.set_reg(name, value)
        self.depth += 1
        try:
            self._enter(selector, offset, sp, self.thunk_base + stop, budget)
        finally:
            self.depth -= 1
        if self._error is not None:
            error, self._error = self._error, None
            if nested:
                self._error = error  # keep it for the outer handler too
            raise error
        ip = self.uc.reg_read(UC_X86_REG_IP)
        if self.uc.reg_read(UC_X86_REG_CS) != self.thunk_selector or ip != stop:
            raise EmuError("budget", f"stopped after {budget} instructions at "
                           f"{self.address(self.uc.reg_read(UC_X86_REG_CS), ip)}", 0)
        result = self.uc.reg_read(UC_X86_REG_AX) | self.uc.reg_read(UC_X86_REG_DX) << 16
        if nested:
            self.uc.context_restore(saved)
        return result

    def resume(self, budget: int = DEFAULT_BUDGET) -> None:
        """Let the parked message loop take the next message (the queue must have one) and run until it parks
        again."""
        from . import user16

        if self.idle is None:
            raise EmuError("not-idle", "the program's message loop isn't parked", 0)
        idle, self.idle = self.idle, None
        self.uc.context_restore(idle.context)
        result = user16.take_message(self, idle.name, idle.msg, *idle.args)
        if result is None:
            self.idle = idle
            return
        self.uc.reg_write(UC_X86_REG_AX, result & 0xFFFF)
        self.depth = 1
        try:
            self._execute(self.uc.reg_read(UC_X86_REG_IP), 0xFFFFFFFF, budget)  # from the thunk's retf
        finally:
            self.depth = 0
        if self._error is not None:
            raise self._error

    # ----- snapshots -----------------------------------------------------------

    _SAVED = ("files", "state", "blocks", "selector_block", "bases", "free_indices", "next_index", "global_top",
              "free_ranges", "idle", "next_thunk", "thunks", "thunk_by_name", "modules", "segment_owner", "main")

    def snapshot(self) -> "Snapshot16":
        """The machine as it stands, to `restore` later: memory in use, registers and the stubs' state. Global
        memory is saved only up to its top: blocks above it are zeroed when they are allocated."""
        regions = [(GDT_BASE, bytes(self.uc.mem_read(GDT_BASE, 0x30000))),
                   (GLOBAL_BASE, bytes(self.uc.mem_read(GLOBAL_BASE, self.global_top - GLOBAL_BASE)))]
        state = {name: getattr(self, name) for name in self._SAVED if hasattr(self, name)}
        return Snapshot16(self.uc.context_save(), regions, copy.deepcopy(state))

    def restore(self, snap: "Snapshot16") -> None:
        self.uc.context_restore(snap.context)
        for base, data in snap.regions:
            self.uc.mem_write(base, data)
        for name, value in copy.deepcopy(snap.state).items():
            setattr(self, name, value)
        self.api_log, self.events, self.messages, self.gdi_log = [], [], [], []
        self.depth, self._error = 0, None

    def pump(self, budget: int = DEFAULT_BUDGET, limit: int = 10000) -> None:
        """Run the program's message loop until its queue is empty."""
        from . import user16

        for _ in range(limit):
            if not user16.has_message(self):
                return
            self.resume(budget)
        raise EmuError("pump", f"still busy after {limit} messages", 0)


@dataclass
class Snapshot16:
    context: object
    regions: List[Tuple[int, bytes]]
    state: Dict[str, object]
