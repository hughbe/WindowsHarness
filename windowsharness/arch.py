"""The processor a machine runs: 32-bit x86 (X86) or x64 (X64), by the program it is made for. Everything that depends
on the size of a pointer is here: the registers' names, how a function is called and a stub finds its arguments, and
where Windows keeps things in a thread's and a process's environment block (the TEB and PEB).

A 64-bit machine keeps every address below 4 GB: modules are moved there when they are loaded, and the heap, the stacks
and handles are where a 32-bit machine has them. So a pointer is 8 bytes in memory and always fits in 32 bits, and one
stand-in for a Windows function serves both: it is given each argument's low 32 bits (Microsoft's x64 calling
convention leaves the upper half of a register that holds a 32-bit argument undefined). A function whose 64-bit version
takes other arguments, or returns a value that has to be sign-extended, is listed in win64.py."""

import re
import struct
from typing import Dict, List, Optional, Sequence, Tuple

from unicorn import UC_MODE_32, UC_MODE_64
from unicorn import x86_const as x86

LOW = 0xFFFFFFFF
_LAYOUTS: Dict[Tuple[int, str], struct.Struct] = {}


class Arch:
    bits: int
    pointer: int  # the size of a pointer
    code: str  # a pointer's struct format
    mask: int
    mode: int  # Unicorn's
    machine: int  # IMAGE_FILE_HEADER.Machine
    sp: int
    ip: int
    result: int
    frame: int
    # Offsets in the TEB (NT_TIB first) and its size here, in pages of 4 KB
    teb_pages: int
    stack_base: int
    stack_limit: int
    teb_self: int
    process_id: int
    thread_id: int
    tls_pointer: int
    peb: int
    last_error: int
    tls_slots: int
    # Offsets in the PEB
    peb_image: int
    peb_heap: int
    peb_processors: int
    peb_version: int

    def pack(self, *values: int) -> bytes:
        """Pointers as they lie in memory."""
        return struct.pack(f"<{len(values)}{self.code}", *[v & self.mask for v in values])

    def unpack(self, data: bytes) -> Tuple[int, ...]:
        return struct.unpack(f"<{len(data) // self.pointer}{self.code}", data)

    def layout(self, fields: str) -> struct.Struct:
        """A structure as Microsoft's compilers lay it out: `fields` are struct's letters, and P for a pointer or handle.
        Each field is at a multiple of its size, and the structure's size is a multiple of its largest field's."""
        key = (self.bits, fields)
        if key not in _LAYOUTS:
            at, largest, form = 0, 1, "<"
            for count, letter in re.findall(r"(\d*)([a-zA-Z])", fields):
                letter = self.code if letter == "P" else letter
                size = 1 if letter in "sx" else struct.calcsize("<" + letter)
                form += f"{-at % size}x{count}{letter}"
                at = struct.calcsize(form)
                largest = max(largest, size)
            _LAYOUTS[key] = struct.Struct(form + f"{-at % largest}x")
        return _LAYOUTS[key]

    def place_call(self, emu, sp: int, stop: int, args: Sequence[int], this: Optional[int] = None) -> None:
        """Set the registers and the stack below `sp` for a call that returns to `stop`."""
        raise NotImplementedError

    def quad(self, value: int) -> Tuple[int, ...]:
        """The arguments that pass a 64-bit number by value."""
        return (value,) if self.pointer == 8 else (value & 0xFFFFFFFF, value >> 32)

    # The instruction a function starts with, where a program may write a jump over it (emu.HOOKED_BY_PROGRAMS)
    entry = b""
    jump = 8  # the room for a jump a program writes over a function, in whole slots: JMP rel32, five bytes

    def slot(self, nargs: Optional[int]) -> bytes:
        """The return a stub's slot holds, four bytes."""
        raise NotImplementedError

    def popped(self, nargs: Optional[int]) -> int:
        """How many bytes of arguments a function removes from the stack as it returns."""
        raise NotImplementedError


class X86(Arch):
    bits, pointer, code, mask, mode, machine = 32, 4, "I", LOW, UC_MODE_32, 0x14C
    sp, ip, result, frame = x86.UC_X86_REG_ESP, x86.UC_X86_REG_EIP, x86.UC_X86_REG_EAX, x86.UC_X86_REG_EBP
    teb_pages, stack_base, stack_limit, teb_self, process_id, thread_id = 1, 0x04, 0x08, 0x18, 0x20, 0x24
    tls_pointer, peb, last_error, tls_slots = 0x2C, 0x30, 0x34, 0xE10
    peb_image, peb_heap, peb_processors, peb_version = 0x08, 0x18, 0x64, 0xA4

    def place_call(self, emu, sp, stop, args, this=None):
        frame = struct.pack(f"<I{len(args)}I", stop, *[a & LOW for a in args])
        sp -= len(frame)
        emu.write(sp, frame)
        emu.uc.reg_write(self.sp, sp)
        if this is not None:
            emu.uc.reg_write(x86.UC_X86_REG_ECX, this & LOW)

    def slot(self, nargs):
        pop = self.popped(nargs)
        return b"\xC2" + struct.pack("<H", pop) + b"\x90" if pop else b"\xC3\x90\x90\x90"

    def popped(self, nargs):
        return 4 * nargs if nargs else 0


class X64(Arch):
    bits, pointer, code, mask, mode, machine = 64, 8, "Q", (1 << 64) - 1, UC_MODE_64, 0x8664
    sp, ip, result, frame = x86.UC_X86_REG_RSP, x86.UC_X86_REG_RIP, x86.UC_X86_REG_RAX, x86.UC_X86_REG_RBP
    teb_pages, stack_base, stack_limit, teb_self, process_id, thread_id = 2, 0x08, 0x10, 0x30, 0x40, 0x48
    tls_pointer, peb, last_error, tls_slots = 0x58, 0x60, 0x68, 0x1480
    peb_image, peb_heap, peb_processors, peb_version = 0x10, 0x30, 0xB8, 0x118
    # MOV [RSP+8], RBX, a common first instruction: it saves a register in the space every caller leaves the function.
    # A three-byte NOP after it fills the eight bytes.
    entry = b"\x48\x89\x5C\x24\x08\x0F\x1F\x00"
    jump = 12  # MOV RAX, imm64; JMP RAX
    registers = (x86.UC_X86_REG_RCX, x86.UC_X86_REG_RDX, x86.UC_X86_REG_R8, x86.UC_X86_REG_R9)

    def place_call(self, emu, sp, stop, args, this=None):
        """The first four arguments go in registers; the caller leaves 32 bytes for them below the others, and the
        stack is a multiple of 16 before the call pushes its return address."""
        args = [a & self.mask for a in (args if this is None else (this, *args))]
        for register, value in zip(self.registers, args):
            emu.uc.reg_write(register, value)
        rest = args[4:]
        sp = (sp - 32 - 8 * len(rest)) & ~0xF
        emu.write(sp - 8, struct.pack(f"<Q32x{len(rest)}Q", stop, *rest))
        emu.uc.reg_write(self.sp, sp - 8)

    def slot(self, nargs):
        return b"\xC3\x90\x90\x90"

    def popped(self, nargs):
        return 0

    def arguments(self, emu, uc, sp: int, count: int) -> List[int]:
        """A stub's arguments, whole, as its caller passed them."""
        args = [uc.reg_read(r) for r in self.registers[:count]]
        if count > 4:
            args += struct.unpack(f"<{count - 4}Q", emu.read(sp + 0x28, 8 * (count - 4)))
        return args

    def spill(self, emu, uc, sp: int) -> int:
        """Store the register arguments in the 32 bytes their caller left for them, as a variadic function does, and
        return where the first one is: the others follow it, 8 bytes each."""
        emu.write(sp + 8, struct.pack("<4Q", *[uc.reg_read(r) for r in self.registers]))
        return sp + 8


X86, X64 = X86(), X64()


def of(machine: int) -> Arch:
    """The processor an image is for, by its file header's Machine."""
    for arch in (X86, X64):
        if arch.machine == machine:
            return arch
    raise ValueError(f"no support for programs for processor 0x{machine:04X}")
