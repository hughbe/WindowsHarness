"""Exception handling on 64-bit Windows, so a program's own handlers run. There is no chain of handlers on the stack as in
32-bit code (seh.py): each module's exception directory (.pdata) has a RUNTIME_FUNCTION for every function that changes
the stack, whose UNWIND_INFO says how to undo what the function's prologue did and which language handler it has.
Microsoft documents both in "x64 exception handling" and NTDLL's functions in the Win32 API reference. This module does
what NTDLL does with them, and the C and C++ runtime's own __C_specific_handler and __CxxFrameHandler3 do the rest:

- An exception (RaiseException, or an access violation, raise_fault) walks the stack from where it was raised. For each
  function with an exception handler, handler(record, frame, context, dispatcher context) is called, until one answers
  ExceptionContinueExecution or unwinds. A stack with no handler left ends the run with EmuError("exception").
- RtlUnwindEx(target frame, ip, record, value, ...) walks from its caller to the target frame, calling each function's
  termination handler, then goes on at `ip` with that frame's registers and `value` in RAX. For a record whose code is
  STATUS_UNWIND_CONSOLIDATE it calls the function in the record's first parameter instead, which runs the C++ catch
  block and returns where to go on.

A handler runs in the same emulator run as the code that raised the exception: a stub returns a Redirect to it, and its
return lands on a stub that goes on to the next one. What that stub needs is in an area of the stack above the handler's
frame (_AREA), so a handler that never returns leaves nothing behind. The area's NEXT field is the context a walk goes on
from when it reaches the handler's return address, as it would unwind out of NTDLL's own functions."""

import bisect
import struct
from typing import Dict, List, NamedTuple, Optional, Tuple

from unicorn import x86_const as x86

from .emu import RETURN_FLOOR, STUB_BASE, STUB_SIZE, EmuError, Redirect
from .win64 import api64

EHANDLER, UHANDLER, CHAININFO = 1, 2, 4  # UNWIND_INFO's flags, and the kinds of handler RtlVirtualUnwind looks for
NONCONTINUABLE, UNWINDING, EXIT_UNWIND, TARGET_UNWIND = 0x1, 0x2, 0x4, 0x20  # EXCEPTION_RECORD.ExceptionFlags
STATUS_ACCESS_VIOLATION, STATUS_UNWIND, STATUS_UNWIND_CONSOLIDATE = 0xC0000005, 0xC0000027, 0x80000029
CONTINUE_EXECUTION, CONTINUE_SEARCH = 0, 1
RAX, RSP = 0, 4
STATUS_BREAKPOINT, BREAKPOINT_BREAK = 0x80000003, 0

# The general registers in the order their numbers have in machine code and in CONTEXT.
REGISTERS = tuple(getattr(x86, f"UC_X86_REG_{name}") for name in (
    "RAX", "RCX", "RDX", "RBX", "RSP", "RBP", "RSI", "RDI", "R8", "R9", "R10", "R11", "R12", "R13", "R14", "R15"))
XMM = tuple(getattr(x86, f"UC_X86_REG_XMM{n}") for n in range(16))

# CONTEXT (WINNT.H)
CONTEXT_SIZE, _FLAGS, _MXCSR, _GENERAL, _RIP, _XMM = 0x4D0, 0x30, 0x34, 0x78, 0xF8, 0x1A0
CONTEXT_FULL = 0x10000B
RECORD_SIZE = 0x98  # EXCEPTION_RECORD: code, flags, record, address, number of parameters, then up to 15 of them
# The area above a handler's frame: its 32 bytes for register arguments, these fields, and the structures.
_NEXT, _RECORD, _FRAME, _TARGET, _TARGET_IP, _VALUE = 0x20, 0x28, 0x30, 0x38, 0x40, 0x48
_DISPATCHER, _OWN_RECORD, _SAVED, _WALK, _AREA = 0x60, 0xC0, 0x160, 0x630, 0xB00


class Context:
    """A function's registers at one point: the general ones by number, RIP and XMM0 to XMM15."""

    def __init__(self, general: List[int], rip: int, xmm: List[int]):
        self.general, self.rip, self.xmm = general, rip, xmm

    def copy(self) -> "Context":
        return Context(list(self.general), self.rip, list(self.xmm))

    @property
    def rsp(self) -> int:
        return self.general[RSP]

    @rsp.setter
    def rsp(self, value: int) -> None:
        self.general[RSP] = value


class Function(NamedTuple):
    base: int  # its module's
    entry: int  # its RUNTIME_FUNCTION's address
    begin: int  # these are offsets from the base
    end: int
    unwind: int


def capture(emu, rip: Optional[int] = None) -> Context:
    """The registers now, or with no `rip`, inside a stub, as they will be once it has returned to its caller."""
    uc = emu.uc
    context = Context([uc.reg_read(r) for r in REGISTERS], rip or 0, [uc.reg_read(r) for r in XMM])
    if rip is None:
        context.rip = emu.ptr(context.rsp)
        context.rsp += 8
    return context


def read_context(emu, at: int) -> Context:
    data = emu.read(at, CONTEXT_SIZE)
    return Context(list(struct.unpack_from("<16Q", data, _GENERAL)), struct.unpack_from("<Q", data, _RIP)[0],
                   [int.from_bytes(data[_XMM + 16 * n:_XMM + 16 * n + 16], "little") for n in range(16)])


def write_context(emu, at: int, context: Context) -> None:
    data = bytearray(CONTEXT_SIZE)
    struct.pack_into("<2I", data, _FLAGS, CONTEXT_FULL, emu.uc.reg_read(x86.UC_X86_REG_MXCSR) & 0xFFFFFFFF)
    struct.pack_into("<17Q", data, _GENERAL, *context.general, context.rip)
    for n, value in enumerate(context.xmm):
        data[_XMM + 16 * n:_XMM + 16 * n + 16] = value.to_bytes(16, "little")
    emu.write(at, bytes(data))


def restore(emu, context: Context) -> Redirect:
    """Go on with these registers."""
    for register, value in zip(REGISTERS, context.general):
        emu.uc.reg_write(register, value)
    for register, value in zip(XMM, context.xmm):
        emu.uc.reg_write(register, value)
    return Redirect(context.rip, context.rsp)


# ----- the tables ----------------------------------------------------------------------------------------------


def _modules(emu):
    yield emu.base, emu.pe
    for base, module in emu.modules.items():
        yield base, module.pe


def module_of(emu, pc: int) -> Optional[Tuple[int, object]]:
    return next(((base, pe) for base, pe in _modules(emu) if base <= pc < base + pe.OPTIONAL_HEADER.SizeOfImage), None)


def lookup(emu, pc: int) -> Optional[Function]:
    """The function that holds an address, from its module's exception directory, or None for one that isn't there: a
    leaf function, which leaves the stack as it found it."""
    found = module_of(emu, pc)
    if found is None:
        return None
    base, pe = found
    tables: Dict[int, tuple] = emu.__dict__.setdefault("_function_tables", {})
    if base not in tables or tables[base][0] is not pe:
        directory = pe.OPTIONAL_HEADER.DATA_DIRECTORY[3]  # IMAGE_DIRECTORY_ENTRY_EXCEPTION
        count = directory.Size // 12
        values = struct.unpack(f"<{3 * count}I", emu.read(base + directory.VirtualAddress, 12 * count)) if count else ()
        tables[base] = (pe, directory.VirtualAddress, values[0::3], values[1::3], values[2::3])
    _, table, begins, ends, unwinds = tables[base]
    i = bisect.bisect_right(begins, pc - base) - 1
    if i < 0 or pc - base >= ends[i]:
        return None
    entry, begin, end, unwind_info = base + table + 12 * i, begins[i], ends[i], unwinds[i]
    while unwind_info & 1:  # RUNTIME_FUNCTION_INDIRECT: the address, plus 1, of the entry to use instead
        entry = base + unwind_info - 1
        begin, end, unwind_info = struct.unpack("<3I", emu.read(entry, 12))
    return Function(base, entry, begin, end, unwind_info)


def _epilogue(emu, context: Context, function: Function) -> bool:
    """If RIP is in the function's epilogue (its code from there on only frees the stack, pops registers and returns),
    carry out the rest of it and say so."""
    _, pe = module_of(emu, context.rip)
    end = min(function.base + pe.OPTIONAL_HEADER.SizeOfImage - context.rip, 64)  # an epilogue is shorter
    code = emu.read(context.rip, end) + bytes(16)
    at, rsp, popped = 0, context.rsp, []
    if code[:3] == b"\x48\x83\xC4":  # add rsp, imm8
        rsp, at = rsp + struct.unpack_from("<b", code, 3)[0], 4
    elif code[:3] == b"\x48\x81\xC4":  # add rsp, imm32
        rsp, at = rsp + struct.unpack_from("<i", code, 3)[0], 7
    elif code[0] in (0x48, 0x49) and code[1] == 0x8D and code[2] & 0x38 == 0x20 and code[2] & 7 != 4 and code[2] >> 6 in (1, 2):
        base = context.general[(code[2] & 7) | (8 if code[0] & 1 else 0)]  # lea rsp, [frame register + n]
        wide = code[2] >> 6 == 2
        rsp, at = base + struct.unpack_from("<i" if wide else "<b", code, 3)[0], 7 if wide else 4
    while True:
        rex = code[at] if code[at] & 0xF0 == 0x40 else 0
        op = code[at + bool(rex)]
        if not 0x58 <= op <= 0x5F:
            break
        popped.append((op & 7 | (8 if rex & 1 else 0), emu.ptr(rsp)))
        rsp, at = rsp + 8, at + 1 + bool(rex)
    leaves = code[at] in (0xC3, 0xC2) or code[at:at + 2] == b"\xF3\xC3" or code[at:at + 2] == b"\xFF\x25" or \
        code[at:at + 3] == b"\x48\xFF\x25" or (code[at] in (0xE9, 0xEB) and _leaves(code, at, context.rip, function))
    if not leaves:
        return False
    for number, value in popped:
        context.general[number] = value
    context.rip, context.rsp = emu.ptr(rsp), rsp + 8
    return True


def _leaves(code: bytes, at: int, rip: int, function: Function) -> bool:
    """A jump out of the function, which ends an epilogue as a return does."""
    near = code[at] == 0xE9
    target = rip + at + (5 if near else 2) + struct.unpack_from("<i" if near else "<b", code, at + 1)[0]
    return not function.begin <= target - function.base < function.end


def unwind(emu, context: Context, function: Function, kind: int) -> Tuple[int, int, int]:
    """Change `context` from a point in a function to its caller's, just after the call (RtlVirtualUnwind). Returns the
    function's handler if it has one of this kind and the point isn't in its prologue or epilogue, or 0, the address of
    the handler's data, and the function's frame (the stack pointer its prologue leaves, or its frame register's)."""
    base = function.base
    # Unsigned: a part of the function placed before its beginning (lookup's indirect entries) is past the prologue.
    offset = context.rip - base - function.begin & 0xFFFFFFFF
    header = emu.read(base + function.unwind, 4)
    frame_register, frame_offset = header[3] & 15, 16 * (header[3] >> 4)
    in_prologue = offset < header[1]
    frame, handler, data, machine_frame = context.rsp, 0, 0, False
    if frame_register and not in_prologue:
        frame = context.general[frame_register] - frame_offset
    if not in_prologue and _epilogue(emu, context, function):
        return 0, 0, frame
    chained = False
    while True:
        flags, prologue, count = header[0] >> 3, header[1], header[2]
        info = base + function.unwind
        codes = struct.unpack(f"<{count}H", emu.read(info + 4, 2 * count)) if count else ()
        frame_register, frame_offset = header[3] & 15, 16 * (header[3] >> 4)
        i = 0
        while i < count:
            where, op, value = codes[i] & 0xFF, codes[i] >> 8 & 15, codes[i] >> 12
            size = {1: 3 if value else 2, 4: 2, 5: 3, 6: 1, 8: 2, 9: 3}.get(op, 1)
            operand = codes[i + 1] | (codes[i + 2] << 16 if size == 3 else 0) if size > 1 else 0
            if chained or offset >= where:  # that instruction of the prologue has run
                if op == 0:  # UWOP_PUSH_NONVOL
                    context.general[value] = emu.ptr(context.rsp)
                    context.rsp += 8
                elif op == 1:  # UWOP_ALLOC_LARGE
                    context.rsp += operand if value else 8 * operand
                elif op == 2:  # UWOP_ALLOC_SMALL
                    context.rsp += 8 * value + 8
                elif op == 3:  # UWOP_SET_FPREG
                    context.rsp = frame = context.general[frame_register] - frame_offset
                elif op in (4, 5):  # UWOP_SAVE_NONVOL, and its far form
                    context.general[value] = emu.ptr(frame + (operand if op == 5 else 8 * operand))
                elif op in (8, 9):  # UWOP_SAVE_XMM128
                    at = frame + (operand if op == 9 else 16 * operand)
                    context.xmm[value] = int.from_bytes(emu.read(at, 16), "little")
                elif op == 10:  # UWOP_PUSH_MACHFRAME, with an error code first if `value`
                    at = context.rsp + 8 * value
                    context.rip, context.rsp, machine_frame = emu.ptr(at), emu.ptr(at + 24), True
                elif op != 6:
                    raise EmuError("exception", f"unwind code {op} at 0x{info:08X}", context.rip)
            i += size
        after = info + 4 + 2 * (count + 1 & ~1)
        if flags & CHAININFO:
            begin, end, more = struct.unpack("<3I", emu.read(after, 12))
            function, chained = function._replace(begin=begin, end=end, unwind=more), True
            header = emu.read(base + more, 4)
            continue
        if flags & kind and not in_prologue:
            handler, data = base + emu.u32(after), after + 4
        break
    if not machine_frame:
        context.rip = emu.ptr(context.rsp)
        context.rsp += 8
    return handler, data, frame


# ----- walking the stack ---------------------------------------------------------------------------------------


def install(emu) -> None:
    """The stubs that handlers return to."""
    for name, fn in (("dispatch-return64", _dispatch_return), ("unwind-return64", _unwind_return),
                     ("consolidate-return64", _consolidate_return)):
        emu.__dict__.setdefault("seh64", {})[name] = emu.add_stub("SEH", name, fn, 0)


def _step(emu, context: Context, kind: int):
    """One frame: change `context` to the caller's and return (pc, function, handler, data, frame), or None once there is
    no caller: a thread's first function, or one that a stub called."""
    while context.rip in emu.seh64.values():
        saved = read_context(emu, emu.ptr(context.rsp + _NEXT))
        context.general, context.rip, context.xmm = saved.general, saved.rip, saved.xmm
    pc = context.rip
    if not pc or RETURN_FLOOR - 0x1000 <= pc < STUB_BASE + STUB_SIZE:
        return None
    function = lookup(emu, pc)
    if function is None:
        frame = context.rsp
        context.rip, context.rsp = emu.ptr(context.rsp), context.rsp + 8
        return pc, None, 0, 0, frame
    return (pc, function, *unwind(emu, context, function, kind))


def _enter(emu, area: int, stub: str, pc: int, function: Function, handler: int, data: int, frame: int,
           context_record: int, target_ip: int = 0) -> Redirect:
    """Call a language handler with a DISPATCHER_CONTEXT for its frame. It returns to `stub` with RSP at the area."""
    dispatcher = area + _DISPATCHER
    emu.write(dispatcher, struct.pack("<10Q", pc, function.base, function.entry, frame, target_ip, area + _WALK, handler,
                                      data, 0, 0))
    emu.arch.place_call(emu, area + 32, emu.seh64[stub], (emu.ptr(area + _RECORD), frame, context_record, dispatcher))
    return Redirect(handler, area - 8)


def _describe(emu, record: int) -> str:
    code, address = emu.u32(record), emu.ptr(record + 0x10)
    count = min(emu.u32(record + 0x18), 15)
    return f"0x{code:08X} at {emu.where(address)} ({', '.join(hex(p) for p in emu.pointers(record + 0x20, count))})"


def dispatch(emu, code: int, flags: int, params, address: int, context: Context) -> Redirect:
    """Raise an exception with `context` as the program's registers (RtlDispatchException)."""
    area = (context.rsp - 0x100 - _AREA) & ~0xF
    record = area + _OWN_RECORD
    emu.write(area, bytes(_AREA))
    params = list(params)[:15]
    emu.write(record, struct.pack(f"<2I2QI4x{len(params)}Q", code, flags, 0, address, len(params), *params))
    write_context(emu, area + _SAVED, context)
    write_context(emu, area + _WALK, context)
    emu.put_ptr(area + _NEXT, area + _SAVED)
    emu.put_ptr(area + _RECORD, record)
    return _next_handler(emu, area)


def _next_handler(emu, area: int) -> Redirect:
    context = read_context(emu, area + _WALK)
    while True:
        step = _step(emu, context, EHANDLER)
        if step is None:
            record = emu.ptr(area + _RECORD)
            at = emu.ptr(record + 0x10)
            raise EmuError("exception", f"unhandled exception {_describe(emu, record)}{emu.in_call(at)}", at)
        pc, function, handler, data, frame = step
        if handler:
            write_context(emu, area + _WALK, context)
            return _enter(emu, area, "dispatch-return64", pc, function, handler, data, frame, area + _SAVED)


def _dispatch_return(emu):
    area = emu.uc.reg_read(x86.UC_X86_REG_RSP)
    disposition = emu.uc.reg_read(x86.UC_X86_REG_RAX) & 0xFFFFFFFF
    if disposition == CONTINUE_SEARCH:
        return _next_handler(emu, area)
    record = emu.ptr(area + _RECORD)
    if disposition == CONTINUE_EXECUTION and not emu.u32(record + 4) & NONCONTINUABLE:
        return restore(emu, read_context(emu, area + _SAVED))
    raise EmuError("exception", f"a handler answered {disposition} for {_describe(emu, record)}", 0)


@api64("RaiseException", 4)
def RaiseException(emu, code, flags, count, p_params):
    context = capture(emu)
    params = emu.pointers(p_params, min(count & 0xFFFFFFFF, 15)) if p_params else ()
    emu.events.append(("RaiseException", code & 0xFFFFFFFF, tuple(params)))
    return dispatch(emu, code & 0xFFFFFFFF, flags & NONCONTINUABLE, params, context.rip, context)


@api64("DebugBreak", 0)
def DebugBreak(emu):
    """An `int 3`, as in seh.DebugBreak: a breakpoint exception, from which a handler can go on after the call."""
    context = capture(emu)
    emu.events.append(("DebugBreak", context.rip))
    return dispatch(emu, STATUS_BREAKPOINT, 0, (BREAKPOINT_BREAK,), context.rip, context)


def raise_fault(emu, eip: int, address: int, access: int) -> Redirect:
    """An access violation at `eip`: its parameters are 0 for a read, 1 for a write or 8 for running code where there is
    none, and the address."""
    from unicorn import UC_MEM_FETCH_PROT, UC_MEM_FETCH_UNMAPPED, UC_MEM_WRITE_PROT, UC_MEM_WRITE_UNMAPPED

    kind = {UC_MEM_WRITE_UNMAPPED: 1, UC_MEM_WRITE_PROT: 1, UC_MEM_FETCH_UNMAPPED: 8, UC_MEM_FETCH_PROT: 8}.get(access, 0)
    emu.events.append(("AccessViolation", eip, address))
    return dispatch(emu, STATUS_ACCESS_VIOLATION, 0, (kind, address), eip, capture(emu, eip))


@api64("RtlUnwindEx", 6)
def RtlUnwindEx(emu, target, target_ip, record, value, original, history):
    context = capture(emu)
    area = (context.rsp - 0x100 - _AREA) & ~0xF
    emu.write(area, bytes(_AREA))
    if not record:
        record = area + _OWN_RECORD
        emu.write(record, struct.pack("<2I2Q", STATUS_UNWIND, 0, 0, context.rip))
    emu.put_u32(record + 4, emu.u32(record + 4) | UNWINDING | (0 if target else EXIT_UNWIND))
    write_context(emu, area + _WALK, context)
    emu.put_ptr(area + _NEXT, area + _SAVED)
    emu.write(area + _RECORD, struct.pack("<5Q", record, 0, target, target_ip, value))
    return _next_unwind(emu, area)


def _next_unwind(emu, area: int) -> Redirect:
    """Unwind frame by frame from the walk's context, which stays that of the function whose handler is called."""
    record, _, target, target_ip, _ = struct.unpack("<5Q", emu.read(area + _RECORD, 40))
    current = read_context(emu, area + _WALK)
    while True:
        caller = current.copy()
        step = _step(emu, caller, UHANDLER)
        if step is None:
            raise EmuError("exception", f"unwound past the last frame, looking for 0x{target:08X}, for "
                                        f"{_describe(emu, record)}", 0)
        pc, function, handler, data, frame = step
        if current.rip != pc:  # the step first left a handler's frame for the code that raised its exception
            current = _resolved(emu, current)
        if frame == target:
            emu.put_u32(record + 4, emu.u32(record + 4) | TARGET_UNWIND)
        if handler:
            write_context(emu, area + _WALK, current)
            write_context(emu, area + _SAVED, caller)
            emu.put_ptr(area + _FRAME, frame)
            return _enter(emu, area, "unwind-return64", pc, function, handler, data, frame, area + _WALK, target_ip)
        if frame == target:
            return _arrive(emu, area, current)
        current = caller


def _resolved(emu, context: Context) -> Context:
    while context.rip in emu.seh64.values():
        context = read_context(emu, emu.ptr(context.rsp + _NEXT))
    return context


def _unwind_return(emu):
    area = emu.uc.reg_read(x86.UC_X86_REG_RSP)
    disposition = emu.uc.reg_read(x86.UC_X86_REG_RAX) & 0xFFFFFFFF
    if disposition != CONTINUE_SEARCH:
        raise EmuError("exception", f"a termination handler answered {disposition} for "
                                    f"{_describe(emu, emu.ptr(area + _RECORD))}", 0)
    if emu.ptr(area + _FRAME) == emu.ptr(area + _TARGET):
        return _arrive(emu, area, read_context(emu, area + _WALK))
    write_context(emu, area + _WALK, read_context(emu, area + _SAVED))
    return _next_unwind(emu, area)


def _arrive(emu, area: int, context: Context) -> Redirect:
    """The target frame's registers: go on at the target address, or where the record's function says."""
    record = emu.ptr(area + _RECORD)
    context.general[RAX] = emu.ptr(area + _VALUE)
    if emu.u32(record) != STATUS_UNWIND_CONSOLIDATE or not emu.u32(record + 0x18):
        context.rip = emu.ptr(area + _TARGET_IP)
        return restore(emu, context)
    # Below this area, as the record may be in it: the function runs with the frame's context to go on to if it throws.
    below = area - _AREA
    emu.write(below, bytes(_SAVED))
    write_context(emu, below + _SAVED, context)
    emu.put_ptr(below + _NEXT, below + _SAVED)
    emu.arch.place_call(emu, below + 32, emu.seh64["consolidate-return64"], (record,))
    return Redirect(emu.ptr(record + 0x20), below - 8)


def _consolidate_return(emu):
    context = read_context(emu, emu.uc.reg_read(x86.UC_X86_REG_RSP) + _SAVED)
    context.rip = emu.uc.reg_read(x86.UC_X86_REG_RAX)
    return restore(emu, context)


# ----- NTDLL's functions on their own --------------------------------------------------------------------------


@api64("RtlCaptureContext", 1)
def RtlCaptureContext(emu, p_context):
    write_context(emu, p_context, capture(emu))


@api64("RtlRestoreContext", 2)
def RtlRestoreContext(emu, p_context, p_record):
    return restore(emu, read_context(emu, p_context))


@api64("RtlLookupFunctionEntry", 3)
def RtlLookupFunctionEntry(emu, pc, p_base, history):
    found = module_of(emu, pc)
    emu.put_ptr(p_base, found[0] if found else 0)
    function = lookup(emu, pc)
    return function.entry if function else 0


@api64("RtlVirtualUnwind", 8)
def RtlVirtualUnwind(emu, kind, base, pc, entry, p_context, p_data, p_frame, pointers):
    context = read_context(emu, p_context)
    context.rip = pc
    handler, data, frame = unwind(emu, context, Function(base, entry, *struct.unpack("<3I", emu.read(entry, 12))),
                                  kind & 0xFFFFFFFF)
    write_context(emu, p_context, context)
    emu.put_ptr(p_data, data)
    emu.put_ptr(p_frame, frame)
    return handler


@api64("RtlCaptureStackBackTrace", 4)
def RtlCaptureStackBackTrace(emu, skip, count, p_frames, p_hash):
    """The return addresses on the stack, from the caller's own, past the first `skip` of them. The hash is their sum."""
    context, frames = capture(emu), []
    for index in range((skip & 0xFFFFFFFF) + (count & 0xFFFFFFFF)):
        pc = context.rip
        if _step(emu, context, 0) is None:
            break
        if index >= skip & 0xFFFFFFFF:
            frames.append(pc)
    emu.write(p_frames, struct.pack(f"<{len(frames)}Q", *frames))
    if p_hash:
        emu.put_u32(p_hash, sum(frames) & 0xFFFFFFFF)
    return len(frames)


@api64("RtlPcToFileHeader", 2)
def RtlPcToFileHeader(emu, pc, p_base):
    found = module_of(emu, pc)
    emu.put_ptr(p_base, found[0] if found else 0)
    return found[0] if found else 0
