"""Run code from a 32-bit Windows program headless in an x86-32 emulator.

The program is ORGCHART.EXE unless another is named: an executable or a DLL
(Outlook 97's RULESWIZ.DLL, `Emulator(binary.path("RULESWIZ.DLL"))`). A DLL's
start-up runs with `dll_main()`. The program is mapped at its preferred base,
so no relocations are applied. Every import is pointed at an address in a stub page; when the
emulated code calls one, a Python handler from `winapi` runs instead and
returns to the caller (Win32 APIs are stdcall, so the handler pops its own
arguments). An import without a handler stops the run with its name, so
stubs can be added one at a time as new code paths are reached.

    emu = Emulator()
    buf = emu.alloc(len(data)); emu.write(buf, data)
    emu.call(0x4C0880, buf, len(data), p_sum, p_rotxor)
"""

from __future__ import annotations

import copy
import struct
from dataclasses import dataclass
from typing import Callable, Dict, List, Optional, Tuple

import pefile
from unicorn import (
    UC_ARCH_X86,
    UC_HOOK_CODE,
    UC_HOOK_MEM_INVALID,
    UC_MODE_32,
    UC_PROT_ALL,
    Uc,
    UcError,
)
from unicorn.x86_const import (
    UC_X86_REG_EAX,
    UC_X86_REG_EBP,
    UC_X86_REG_ECX,
    UC_X86_REG_EIP,
    UC_X86_REG_ESP,
    UC_X86_REG_CS,
    UC_X86_REG_DS,
    UC_X86_REG_ES,
    UC_X86_REG_FS,
    UC_X86_REG_GDTR,
    UC_X86_REG_GS,
    UC_X86_REG_SS,
)

from . import binary

PAGE = 0x1000
STACK_BASE = 0x10000000
STACK_BASE_LOW = 0x01000000  # for a program mapped over STACK_BASE (DLLs prefer 0x10000000)
STACK_SIZE = 0x100000
HEAP_BASE = 0x20000000
HEAP_SIZE = 0x4000000
TEB_BASE = 0x7FFD0000
GDT_BASE = 0x7FFC0000
COM_BASE = 0x7F100000  # vtables and objects of the fake COM objects
COM_SIZE = 0x1000
STUB_BASE = 0x7F000000
STUB_SIZE = 0x2000
RETURN_ADDR = STUB_BASE + STUB_SIZE - 0x10  # a call returning here ends the run
DEFAULT_BUDGET = 200_000_000  # instructions per call
RETURN_FLOOR = RETURN_ADDR - 0x100  # nested calls return a little lower

RT_STRING = 6


def _align(n: int) -> int:
    return (n + PAGE - 1) & ~(PAGE - 1)


def ordinal_name(dll: str, ordinal: int) -> str:
    """The handler name of an import by ordinal: the DLL's name and the number, "COMCTL32#17",
    since the same number means different calls in different DLLs."""
    return f"{dll.upper().rsplit('.', 1)[0]}#{ordinal}"


class EmuError(RuntimeError):
    """The emulated code could not finish."""

    def __init__(self, kind: str, message: str, eip: int):
        super().__init__(f"{kind} at 0x{eip:08X}: {message}")
        self.kind = kind
        self.eip = eip


@dataclass
class Redirect:
    """What a stub returns to send execution somewhere other than back to its caller: to `eip`, with ESP
    set to `esp` and any other registers given (by name, "eax"...). Exception dispatch (`seh`) uses it."""

    eip: int
    esp: int
    regs: Optional[Dict[str, int]] = None


@dataclass
class ApiCall:
    name: str
    args: Tuple[int, ...]
    ret: int
    caller: int


class Emulator:
    def __init__(self, exe_path: Optional[str] = None):
        # imported here because these modules import this one
        from . import gdi32, other, propsheet, seh, user32, winapi  # noqa: F401

        with open(exe_path or binary.path("ORGCHART.EXE"), "rb") as f:
            self.pe = pefile.PE(data=f.read())
        self.base = self.pe.OPTIONAL_HEADER.ImageBase
        self.image = self.pe.get_memory_mapped_image(ImageBase=self.base)
        self.is_dll = bool(self.pe.FILE_HEADER.Characteristics & 0x2000)
        image_end = self.base + _align(self.pe.OPTIONAL_HEADER.SizeOfImage)
        overlaps = self.base < STACK_BASE + STACK_SIZE and STACK_BASE < image_end
        self.stack_base = STACK_BASE_LOW if overlaps else STACK_BASE
        self.uc = Uc(UC_ARCH_X86, UC_MODE_32)
        self._map_image()
        self.uc.mem_map(self.stack_base, STACK_SIZE, UC_PROT_ALL)
        self.uc.mem_map(HEAP_BASE, HEAP_SIZE, UC_PROT_ALL)
        self.uc.mem_map(STUB_BASE, STUB_SIZE, UC_PROT_ALL)
        self._init_teb()

        self.heap_top = HEAP_BASE
        self.heap_sizes: Dict[int, int] = {}
        self.strings = self._load_strings()
        self.api_log: List[ApiCall] = []
        self.log_apis = True
        self.messages: List[str] = []  # text of every MessageBoxA
        self.files: Dict[str, bytearray] = {}  # virtual file system, keyed by upper-case path
        self.handles: Dict[int, List] = {}  # handle -> [path, position]
        self.next_handle = 0x100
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

        self.imports: Dict[int, Tuple[str, str]] = {}
        self._bind_imports()
        self.uc.mem_map(COM_BASE, COM_SIZE, UC_PROT_ALL)
        self.com_top = COM_BASE
        self.com_objects: Dict[str, int] = {}
        from . import other

        other.make_com_objects(self)
        seh.install(self)

        self._error: Optional[EmuError] = None
        # Off: a bad memory access ends the run (EmuError "bad-memory"). On: it raises an access violation
        # (0xC0000005) through the program's exception handlers, as on Windows (seh.raise_fault).
        self.hardware_exceptions = False
        self._fault = None
        self.depth = 0
        self._budget = DEFAULT_BUDGET
        self.uc.hook_add(UC_HOOK_CODE, self._on_stub, begin=STUB_BASE, end=STUB_BASE + STUB_SIZE - 1)
        self.uc.hook_add(UC_HOOK_MEM_INVALID, self._on_bad_memory)

    # ----- setup -------------------------------------------------------

    def _map_image(self) -> None:
        size = _align(self.pe.OPTIONAL_HEADER.SizeOfImage)
        self.uc.mem_map(self.base, size, UC_PROT_ALL)
        self.uc.mem_write(self.base, self.image[:size])

    def _init_teb(self) -> None:
        self.uc.mem_map(TEB_BASE, PAGE, UC_PROT_ALL)
        teb = bytearray(PAGE)
        struct.pack_into("<I", teb, 0x00, 0xFFFFFFFF)  # no SEH frame yet
        struct.pack_into("<I", teb, 0x04, self.stack_base + STACK_SIZE)  # stack top
        struct.pack_into("<I", teb, 0x08, self.stack_base)  # stack limit
        struct.pack_into("<I", teb, 0x18, TEB_BASE)  # self pointer
        self.uc.mem_write(TEB_BASE, bytes(teb))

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

        self.uc.mem_map(GDT_BASE, PAGE, UC_PROT_ALL)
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

    def add_stub(self, dll: str, name: str, fn: Callable, nargs: Optional[int]) -> int:
        """A new stub address, for code the program calls through a pointer (COM methods)."""
        slot = self.next_slot
        if slot >= RETURN_FLOOR:
            raise MemoryError("no stub slots left")
        self.next_slot += 4
        self.imports[slot] = (dll, name)
        self.handlers[name] = (fn, nargs)
        return slot

    def _bind_imports(self) -> None:
        slot = STUB_BASE
        for dll in self.pe.DIRECTORY_ENTRY_IMPORT:
            dll_name = dll.dll.decode()
            for imp in dll.imports:
                name = imp.name.decode() if imp.name else ordinal_name(dll_name, imp.ordinal)
                self.imports[slot] = (dll_name, name)
                self.uc.mem_write(imp.address, struct.pack("<I", slot))
                slot += 4
        assert slot < RETURN_FLOOR
        self.next_slot = slot

    def _load_strings(self) -> Dict[int, str]:
        strings: Dict[int, str] = {}
        if not hasattr(self.pe, "DIRECTORY_ENTRY_RESOURCE"):
            return strings
        image = self.image
        for kind in self.pe.DIRECTORY_ENTRY_RESOURCE.entries:
            if kind.id != RT_STRING:
                continue
            for block in kind.directory.entries:
                for lang in block.directory.entries:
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
        return bytes(self.uc.mem_read(addr, size))

    def write(self, addr: int, data: bytes) -> None:
        if self.stub_writers and self.in_stub is not None:
            for fn in self.stub_writers:
                fn(self.in_stub, addr, len(data))
        self.uc.mem_write(addr, bytes(data))
        # Unicorn keeps translated code across host-side writes; drop any
        # translation of these bytes so code written here is what runs.
        if data:
            self.uc.ctl_remove_cache(addr, addr + len(data))

    def u16(self, addr: int) -> int:
        return struct.unpack("<H", self.read(addr, 2))[0]

    def u32(self, addr: int) -> int:
        return struct.unpack("<I", self.read(addr, 4))[0]

    def put_u32(self, addr: int, value: int) -> None:
        self.write(addr, struct.pack("<I", value & 0xFFFFFFFF))

    def cstr(self, addr: int, limit: int = 0x10000) -> bytes:
        out = bytearray()
        while len(out) < limit:
            chunk = bytes(self.uc.mem_read(addr + len(out), 64))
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
        data = bytes(self.uc.mem_read(src, size))  # a move, not a read: stub_readers aren't told
        self.write(dst, data)
        for fn in self.copy_observers:
            fn(self.in_stub, src, dst, size)

    def alloc(self, size: int, zero: bool = True) -> int:
        """A bump allocator: blocks are never reused, which keeps runs reproducible."""
        size = max(size, 1)
        addr = self.heap_top
        self.heap_top = (addr + size + 15) & ~15
        if self.heap_top > HEAP_BASE + HEAP_SIZE:
            raise MemoryError("emulated heap exhausted")
        self.heap_sizes[addr] = size
        if zero:
            self.write(addr, bytes(size))
        return addr

    def alloc_bytes(self, data: bytes) -> int:
        addr = self.alloc(len(data))
        self.write(addr, data)
        return addr

    # ----- hooks ---------------------------------------------------------

    def watch(self, address: int, fn: Callable[["Emulator"], None]) -> None:
        """Call fn(emu) each time execution reaches address."""
        self.uc.hook_add(UC_HOOK_CODE, lambda uc, a, size, _: fn(self), begin=address, end=address)

    def watch_writes(self, begin: int, end: int, fn: Callable[[int, int, bytes, Optional[str]], None]) -> Callable[[], None]:
        """Call fn(pc, address, data, stub) for every write to [begin, end): the program's own stores, with the
        address of the instruction, and the writes a stub makes on the program's behalf (SetRect, CopyRect,
        lstrcpy…), with the address the stub was called from and its name. Unicorn's own write hooks don't see
        the stubs' writes, which are made from Python. Returns a function that stops watching."""
        from unicorn import UC_HOOK_MEM_WRITE
        from unicorn.x86_const import UC_X86_REG_EIP

        def program(uc, access, address, size, value, _):
            fn(uc.reg_read(UC_X86_REG_EIP), address, (value & ((1 << (8 * size)) - 1)).to_bytes(size, "little"), None)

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
        dll, name = self.imports.get(address, ("?", f"stub 0x{address:08X}"))
        esp = uc.reg_read(UC_X86_REG_ESP)
        caller = self.u32(esp)
        handler = self.handlers.get(name)
        if handler is None:
            self._fail("unhandled-import", f"{dll}!{name} called from 0x{caller:08X}", caller)
            return
        fn, nargs = handler
        if nargs is None:
            # cdecl and variadic (wsprintfA): the handler reads its own
            # arguments from the address given, and the caller pops them.
            args: Tuple[int, ...] = (esp + 4,)
            pop = 0
        else:
            args = struct.unpack(f"<{nargs}I", self.read(esp + 4, 4 * nargs)) if nargs else ()
            pop = 4 * nargs
        for observer in self.call_observers:
            observer(name, args if nargs is not None else (), caller, esp)
        outer, self.in_stub = self.in_stub, (name, caller)
        try:
            ret = fn(self, *args)
        except EmuError as exc:
            self._error = exc
            uc.emu_stop()
            return
        except Exception as exc:  # a stub that can't handle what the program passed it
            self._error = EmuError("stub-error", f"{dll}!{name}: {type(exc).__name__}: {exc}", caller)
            uc.emu_stop()
            return
        finally:
            self.in_stub = outer
        if isinstance(ret, Redirect):
            if self.log_apis:
                self.api_log.append(ApiCall(name, args, ret.eip, caller))
            from unicorn import x86_const

            for reg, value in (ret.regs or {}).items():
                uc.reg_write(getattr(x86_const, f"UC_X86_REG_{reg.upper()}"), value & 0xFFFFFFFF)
            uc.reg_write(UC_X86_REG_ESP, ret.esp)
            uc.reg_write(UC_X86_REG_EIP, ret.eip)
            return
        ret = 0 if ret is None else ret & 0xFFFFFFFF
        if self.log_apis:
            self.api_log.append(ApiCall(name, args, ret, caller))
        uc.reg_write(UC_X86_REG_EAX, ret)
        uc.reg_write(UC_X86_REG_ESP, esp + 4 + pop)
        uc.reg_write(UC_X86_REG_EIP, caller)

    def _on_bad_memory(self, uc: Uc, access: int, address: int, size: int, value: int, _user) -> bool:
        eip = uc.reg_read(UC_X86_REG_EIP)
        if self.hardware_exceptions and self._fault is None:
            # As Windows does: an access violation goes to the program's exception handlers (seh.raise_fault).
            self._fault = (eip, address, access)
            uc.emu_stop()
            return False
        self._fail("bad-memory", f"access type {access} to 0x{address:08X} ({size} bytes)", eip)
        return False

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

    def dll_main(self, reason: int = 1) -> int:
        """Run a DLL's entry point, DllMain(hinstance, reason, NULL): 1 is DLL_PROCESS_ATTACH. This runs the
        C runtime's start-up and the program's static constructors (MFC's application object, for one)."""
        entry = self.base + self.pe.OPTIONAL_HEADER.AddressOfEntryPoint
        return self.call(entry, self.base, reason, 0)

    def call(self, addr: int, *args: int, budget: Optional[int] = None, this: Optional[int] = None) -> int:
        """Call a cdecl or stdcall function and return EAX. `this` goes in ECX, for a C++ method (thiscall).

        `budget` caps the number of instructions, so a mutant that sends the
        program into a loop ends with an EmuError rather than hanging. A
        nested call gets the outermost call's budget unless it names its own,
        so a loop inside a window procedure is caught just as soon.

        A stub may call back into the program (a window procedure, say): the
        nested call runs on the stack below the current one, and the
        interrupted call's registers are put back afterwards.
        """
        nested = self.depth > 0
        if budget is None:
            budget = self._budget if nested else DEFAULT_BUDGET
        if not nested:
            self._budget = budget
        if nested:
            saved = self.uc.context_save()
            esp = (self.uc.reg_read(UC_X86_REG_ESP) - 0x200) & ~0xF
        else:
            esp = self.stack_base + STACK_SIZE - 0x100
        stop = RETURN_ADDR - 4 * self.depth
        if stop < RETURN_FLOOR:
            raise EmuError("nesting", "too many nested calls", addr)
        frame = struct.pack(f"<I{len(args)}I", stop, *[a & 0xFFFFFFFF for a in args])
        esp -= len(frame)
        self.write(esp, frame)
        self.uc.reg_write(UC_X86_REG_ESP, esp)
        if not nested:
            self.uc.reg_write(UC_X86_REG_EBP, 0)
        if this is not None:
            self.uc.reg_write(UC_X86_REG_ECX, this & 0xFFFFFFFF)
        self._error = None
        self.depth += 1
        try:
            start = addr
            while True:
                self._fault = None
                try:
                    self.uc.emu_start(start, stop, count=budget)
                except UcError as exc:
                    if self._error is None and self._fault is None:
                        self._error = EmuError("cpu", str(exc), self.uc.reg_read(UC_X86_REG_EIP))
                if self._fault is None or self._error is not None:
                    break
                from . import seh

                eip, address, access = self._fault
                self._fault = None
                try:
                    redirect = seh.raise_fault(self, eip, address, access)
                except EmuError as exc:
                    self._error = exc
                    break
                for reg, value in (redirect.regs or {}).items():
                    from unicorn import x86_const

                    self.uc.reg_write(getattr(x86_const, f"UC_X86_REG_{reg.upper()}"), value & 0xFFFFFFFF)
                self.uc.reg_write(UC_X86_REG_ESP, redirect.esp)
                start = redirect.eip
        finally:
            self.depth -= 1
        if self._error is not None:
            raise self._error
        eip = self.uc.reg_read(UC_X86_REG_EIP)
        if eip != stop:
            raise EmuError("budget", f"stopped after {budget} instructions", eip)
        result = self.uc.reg_read(UC_X86_REG_EAX)
        if nested:
            self.uc.context_restore(saved)
        return result

    # ----- snapshots -----------------------------------------------------

    def snapshot(self) -> "Snapshot":
        # The heap is saved only up to its top: blocks above it are zeroed
        # when they are allocated, so whatever a later run left there is harmless.
        regions = []
        for begin, end, _ in self.uc.mem_regions():
            if begin == HEAP_BASE:
                end = self.heap_top - 1
            if end >= begin:
                regions.append((begin, self.read(begin, end - begin + 1)))
        py_state = copy.deepcopy({name: getattr(self, name) for name in self._SAVED})
        return Snapshot(self.uc.context_save(), regions, py_state)

    _SAVED = ("heap_top", "heap_sizes", "files", "handles", "next_handle", "last_error", "state")

    def restore(self, snap: "Snapshot") -> None:
        self.uc.context_restore(snap.context)
        for begin, data in snap.regions:
            self.write(begin, data)
        for name, value in copy.deepcopy(snap.py_state).items():
            setattr(self, name, value)
        self.api_log = []
        self.messages = []
        self.events = []
        self.gdi_log = []


@dataclass
class Snapshot:
    context: object
    regions: List[Tuple[int, bytes]]
    py_state: tuple
