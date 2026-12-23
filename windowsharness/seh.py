"""Windows structured exception handling, so a program's own exception handlers run.

MFC throws C++ exceptions (a `CArchiveException` for a file it can't read)
with `RaiseException(0xE06D7363, ...)`, and the C++ runtime's frame handler
(`__CxxFrameHandler`) finds the `catch`. This module does what Windows NT does
between the two, as Microsoft describes it ("Exception Dispatching" in the
Win32 documentation, and Matt Pietrek's "A Crash Course on the Depths of Win32
Structured Exception Handling", Microsoft Systems Journal, January 1997, for
NTDLL's RtlDispatchException, RtlUnwind and KERNEL32's BaseProcessStart):

- An exception (`RaiseException`, or an access violation, `raise_fault`) gets
  an EXCEPTION_RECORD and a CONTEXT on the stack below ESP. Each handler on
  the `fs:[0]` chain is called, `handler(record, frame, context, dispatcher
  context)`, until one doesn't return ExceptionContinueSearch.
  - A frame outside the thread's stack (the TEB's StackLimit and StackBase) or
    not DWORD-aligned stops the search: the record gets EXCEPTION_STACK_INVALID,
    the exception is unhandled, and Windows ends the process without calling
    any more handlers.
  - Each handler is called with a small frame of the dispatcher's own put on
    the chain first (RtlpExecuteHandlerForException). An exception inside the
    handler reaches that frame, which answers ExceptionNestedException and
    names the frame whose handler was running: the search goes on with
    EXCEPTION_NESTED_CALL set until it has passed that frame.
  - ExceptionContinueExecution on a noncontinuable exception, and any answer
    other than the four dispositions, raise a new noncontinuable exception
    (STATUS_NONCONTINUABLE_EXCEPTION, STATUS_INVALID_DISPOSITION) whose record
    points at the first.
- The end of the chain stands for the frame Windows puts at the bottom of
  every thread (KERNEL32's BaseProcessStart and BaseThreadStart): its filter is
  UnhandledExceptionFilter, which asks the program's top-level filter, and on
  EXCEPTION_EXECUTE_HANDLER every frame is unwound and the process ends with
  the exception's code as its exit code.
- When the stack has no room below ESP for the exception's record, Windows
  can't dispatch it and ends the process.
- `RtlUnwind(target, ip, record, value)` calls the handler of every frame
  above `target` with EXCEPTION_UNWINDING set, unlinking each, then returns to
  its caller with the registers it was called with. Each handler is called
  with the dispatcher's unwind frame on the chain (RtlpExecuteHandlerForUnwind):
  an unwind that runs into it answers ExceptionCollidedUnwind and goes on from
  where the first unwind had got to.

The handlers run in the same emulator run as the code that raised the
exception: a stub returns a `Redirect` to the handler, and the handler's
return lands on a continuation stub that goes on to the next one. So a
handler that finds a `catch` can jump to the code after it, as it does on
Windows, without returning. An exception that ends the process ends the run
with EmuError("exception").
"""

from __future__ import annotations

import struct
from typing import Iterable, Optional

from .emu import TEB_BASE, EmuError, Redirect
from .winapi import HANDLERS, api

EXCEPTION_NONCONTINUABLE = 0x1
EXCEPTION_UNWINDING = 0x2
EXCEPTION_EXIT_UNWIND = 0x4
EXCEPTION_STACK_INVALID = 0x8
EXCEPTION_NESTED_CALL = 0x10
ExceptionContinueExecution = 0
ExceptionContinueSearch = 1
ExceptionNestedException = 2
ExceptionCollidedUnwind = 3
END_OF_CHAIN = 0xFFFFFFFF
STATUS_UNWIND = 0xC0000027
STATUS_NONCONTINUABLE_EXCEPTION = 0xC0000025
STATUS_INVALID_DISPOSITION = 0xC0000026
STATUS_BAD_STACK = 0xC0000028
STATUS_INVALID_UNWIND_TARGET = 0xC0000029
EXCEPTION_CONTINUE_EXECUTION = 0xFFFFFFFF  # a filter's -1

RECORD_SIZE = 0x50
CONTEXT_SIZE = 0x2CC
CONTEXT_FULL = 0x10007
# CONTEXT offsets of the integer registers
_CONTEXT_REGS = {"edi": 0x9C, "esi": 0xA0, "ebx": 0xA4, "edx": 0xA8, "ecx": 0xAC, "eax": 0xB0, "ebp": 0xB4}
_CONTEXT_EIP, _CONTEXT_ESP = 0xB8, 0xC4
# What a dispatch or an unwind uses below ESP: the record and context in the first 0x400 bytes, then the handler's
# own stack from 0x140 below the area's start.
_SCRATCH, _HANDLER_ROOM = 0x1000, 0x200
# The dispatcher's frame around a handler call: 0x20 below the area, above the handler's arguments.
_GUARD = 0x20


def install(emu) -> None:
    """The continuation stubs a handler returns to, and the handlers of the dispatcher's own frames."""
    emu.seh_dispatch_return = emu.add_stub("SEH", "dispatch-return", _dispatch_return, None)
    emu.seh_unwind_return = emu.add_stub("SEH", "unwind-return", _unwind_return, None)
    emu.seh_exception_guard = emu.add_stub("SEH", "exception-guard", _exception_guard, None)
    emu.seh_unwind_guard = emu.add_stub("SEH", "unwind-guard", _unwind_guard, None)


def _head(emu) -> int:
    return emu.u32(TEB_BASE)


def _stack(emu) -> tuple:
    """The thread's stack, from the TEB: (StackLimit, StackBase)."""
    return emu.u32(TEB_BASE + 8), emu.u32(TEB_BASE + 4)


def _valid_frame(emu, frame: int) -> bool:
    """RtlDispatchException's and RtlUnwind's test of a registration frame: on the thread's stack, all 8 bytes of
    it, and DWORD-aligned."""
    limit, base = _stack(emu)
    return frame & 3 == 0 and limit <= frame and frame + 8 <= base


def _area(emu, esp: int, code: int, eip: int) -> int:
    """Where a dispatch or an unwind puts its record and context, below `esp`. If the stack has no room there,
    Windows can't dispatch the exception, and ends the process."""
    limit, base = _stack(emu)
    area = (esp - _SCRATCH) & ~0xF
    if area - _HANDLER_ROOM < limit or esp > base:
        raise EmuError("exception", f"unhandled exception 0x{code:08X}: no room left on the thread's stack to "
                       f"dispatch it (ESP 0x{esp:08X}, stack 0x{limit:08X}-0x{base:08X}), so Windows ends the "
                       "process", eip)
    return area


def _call(emu, handler: int, return_to: int, area: int, record: int, frame: int, context: int, dispatcher: int,
          guard: int):
    """Call `handler` as RtlpExecuteHandlerForException (or ForUnwind) does: with the dispatcher's own frame
    (next, `guard`, the frame being handled) put on the chain first, and the dispatcher context cleared."""
    esp = area - 0x40
    emu.write(area - _GUARD, struct.pack("<3I", _head(emu), guard, frame))
    emu.put_u32(TEB_BASE, area - _GUARD)
    emu.put_u32(dispatcher, 0)
    emu.write(esp, struct.pack("<5I", return_to, record, frame, context, dispatcher))
    return Redirect(handler, esp)


def _end_call(emu, area: int) -> None:
    """Take the dispatcher's frame off the chain after a handler returns, as ExecuteHandler does (POP fs:[0])."""
    emu.put_u32(TEB_BASE, emu.u32(area - _GUARD))


def _exception_guard(emu, argp):
    """The handler of the dispatcher's frame around an exception handler: an exception raised inside that handler
    is a nested one, and the frame whose handler was running goes in the dispatcher context."""
    record, frame, _context, dispatcher = struct.unpack("<4I", emu.read(argp, 16))
    if emu.u32(record + 4) & (EXCEPTION_UNWINDING | EXCEPTION_EXIT_UNWIND):
        return ExceptionContinueSearch
    emu.put_u32(dispatcher, emu.u32(frame + 8))
    return ExceptionNestedException


def _unwind_guard(emu, argp):
    """The handler of the dispatcher's frame around an unwind handler: another unwind that reaches it has collided
    with this one, and goes on from the frame this one was unwinding."""
    record, frame, _context, dispatcher = struct.unpack("<4I", emu.read(argp, 16))
    if not emu.u32(record + 4) & (EXCEPTION_UNWINDING | EXCEPTION_EXIT_UNWIND):
        return ExceptionContinueSearch
    emu.put_u32(dispatcher, emu.u32(frame + 8))
    return ExceptionCollidedUnwind


def _dispatches(emu) -> list:
    return emu.state.setdefault("seh_dispatch", [])


def _unwinds(emu) -> list:
    return emu.state.setdefault("seh_unwind", [])


def _write_context(emu, context: int, eip: int, esp: int, regs: Optional[dict] = None) -> None:
    ctx = bytearray(CONTEXT_SIZE)
    struct.pack_into("<I", ctx, 0, CONTEXT_FULL)
    for reg, off in _CONTEXT_REGS.items():
        struct.pack_into("<I", ctx, off, (regs or {}).get(reg, emu.reg(reg)) & 0xFFFFFFFF)
    struct.pack_into("<I", ctx, _CONTEXT_EIP, eip)
    struct.pack_into("<I", ctx, _CONTEXT_ESP, esp)
    emu.write(context, bytes(ctx))


# ----- vectored handlers -----------------------------------------------------------------------------------------
# Windows XP and later. RtlDispatchException calls each vectored exception handler before it searches the fs:[0]
# chain, first to last, until one answers EXCEPTION_CONTINUE_EXECUTION.
VECTORED_CONTINUE_EXECUTION = 0xFFFFFFFF


def _vectored(emu) -> list:
    return emu.state.setdefault("vectored_handlers", [])


@api("AddVectoredExceptionHandler", 2)
def AddVectoredExceptionHandler(emu, first, handler):
    """Registers `handler`, to be called before the others if `first` isn't zero and after them if it is. The handle
    returned is the address of the entry, which RemoveVectoredExceptionHandler takes."""
    entry = emu.alloc(16)
    emu.put_u32(entry + 8, handler)
    _vectored(emu).insert(0 if first else len(_vectored(emu)), (entry, handler))
    return entry


@api("RemoveVectoredExceptionHandler", 1)
def RemoveVectoredExceptionHandler(emu, handle):
    handlers = _vectored(emu)
    kept = [h for h in handlers if h[0] != handle]
    removed, handlers[:] = len(kept) != len(handlers), kept
    return int(removed)


def _call_vectored(emu, state) -> bool:
    """Whether a vectored handler answered that execution goes on from the context, which it may have changed."""
    from unicorn.x86_const import UC_X86_REG_ESP

    handlers = list(_vectored(emu))
    if not handlers:
        return False
    esp, pointers = emu.reg("esp"), state["dispatcher"] + 8
    emu.write(pointers, struct.pack("<2I", state["record"], state["context"]))
    for _entry, handler in handlers:
        emu.uc.reg_write(UC_X86_REG_ESP, state["area"] - 0x80)
        answer = emu.call(handler, pointers) & 0xFFFFFFFF
        emu.uc.reg_write(UC_X86_REG_ESP, esp)
        if answer == VECTORED_CONTINUE_EXECUTION:
            return True
    return False


def _dispatch(emu, code: int, flags: int, params: Iterable[int], eip: int, esp: int, context_esp: int,
              regs: Optional[dict] = None, nested_record: int = 0):
    """Raise an exception at `eip`: its record and context below `esp`, then the search of the fs:[0] chain."""
    area = _area(emu, esp, code, eip)
    record, context = area, area + 0x60
    dispatcher = context + CONTEXT_SIZE + 4
    params = [p & 0xFFFFFFFF for p in params][:15]
    emu.write(record, struct.pack(f"<5I{len(params)}I", code, flags, nested_record, eip, len(params), *params)
              + bytes(4 * (15 - len(params))))
    _write_context(emu, context, eip, context_esp, regs)
    emu.write(dispatcher, bytes(4))
    state = dict(code=code, record=record, context=context, dispatcher=dispatcher, area=area - 0x100,
                 frame=_head(emu), caller=eip, nested=0)
    _dispatches(emu).append(state)
    if _call_vectored(emu, state):
        return _handled(emu, state, ExceptionContinueExecution)
    return _next_handler(emu, state)


@api("RaiseException", 4)
def RaiseException(emu, code, flags, nargs, p_args):
    esp = emu.reg("esp")  # at the return address
    caller = emu.u32(esp)
    nargs = min(nargs, 15)
    args = struct.unpack(f"<{nargs}I", emu.read(p_args, 4 * nargs)) if nargs else ()
    emu.events.append(("RaiseException", code, caller))
    return _dispatch(emu, code, flags & EXCEPTION_NONCONTINUABLE, args, caller, esp, esp + 4 + 16)


STATUS_BREAKPOINT = 0x80000003
BREAKPOINT_BREAK = 0


STATUS_FAIL_FAST_EXCEPTION = 0xC0000602


@api("RaiseFailFastException", 3)
def RaiseFailFastException(emu, record, context, flags):
    """Ends the process with the exception in `record`, or STATUS_FAIL_FAST_EXCEPTION with none, without giving any
    exception handler a chance to run. Windows 7 and later."""
    caller = emu.ptr(emu.reg("esp"))
    code = emu.u32(record) if record else STATUS_FAIL_FAST_EXCEPTION
    emu.events.append(("RaiseFailFastException", code, caller))
    emu.exit_code = code
    raise EmuError("exception", f"fail fast exception 0x{code:08X}: Windows ended the process", caller)


@api("DebugBreak", 0)
def DebugBreak(emu):
    """KERNEL32's DebugBreak is an `int 3`. With no debugger attached, Windows dispatches the breakpoint exception,
    STATUS_BREAKPOINT with one parameter, BREAKPOINT_BREAK, to the fs:[0] chain like any other, and ends the process
    if nothing handles it. Windows gives the `int 3`'s own address as the exception's address and in the context;
    here both are the return address, so a handler that continues execution goes on after the call."""
    esp = emu.reg("esp")
    caller = emu.u32(esp)
    emu.events.append(("DebugBreak", caller))
    return _dispatch(emu, STATUS_BREAKPOINT, 0, (BREAKPOINT_BREAK,), caller, esp, esp + 4)


EXCEPTION_ACCESS_VIOLATION = 0xC0000005


def raise_fault(emu, eip: int, address: int, access: int) -> Redirect:
    """An access violation at `eip`, reading or writing `address`, dispatched as Windows dispatches one: an
    EXCEPTION_RECORD (parameters: 0 for a read, 1 for a write, and the address) and a CONTEXT of the faulting
    instruction, then each handler on the fs:[0] chain. Returns where to go on; raises EmuError("exception") if
    Windows would end the process."""
    from unicorn import UC_MEM_WRITE_UNMAPPED, UC_MEM_WRITE_PROT

    esp = emu.reg("esp")
    write = 1 if access in (UC_MEM_WRITE_UNMAPPED, UC_MEM_WRITE_PROT) else 0
    emu.events.append(("AccessViolation", eip, address, write))
    return _dispatch(emu, EXCEPTION_ACCESS_VIOLATION, 0, (write, address), eip, esp, esp)


def _flags(emu, state) -> int:
    return emu.u32(state["record"] + 4)


def _set_flags(emu, state, flags: int) -> None:
    emu.put_u32(state["record"] + 4, flags)


def _next_handler(emu, state):
    frame = state["frame"]
    if frame == END_OF_CHAIN:
        return _thread_start_frame(emu, state)
    if not _valid_frame(emu, frame):
        _set_flags(emu, state, _flags(emu, state) | EXCEPTION_STACK_INVALID)
        _dispatches(emu).remove(state)
        raise EmuError("exception", f"unhandled exception 0x{state['code']:08X}: the exception handler chain is "
                       f"broken at 0x{frame:08X}, outside the thread's stack, so Windows ends the process",
                       state["caller"])
    handler = emu.u32(frame + 4)
    return _call(emu, handler, emu.seh_dispatch_return, state["area"], state["record"], frame, state["context"],
                 state["dispatcher"], emu.seh_exception_guard)


def _returning(emu, states: list, what: str):
    """The dispatch or unwind a handler has just returned to, found by where its call left ESP. Any started after it
    were left by a handler that jumped out (a `catch` inside the handler), and are over."""
    esp = emu.reg("esp")
    for i in range(len(states) - 1, -1, -1):
        if states[i]["area"] - 0x40 + 4 == esp:
            del states[i + 1:]
            return states[i]
    raise EmuError("exception", f"a handler returned to {what} that has ended (ESP 0x{esp:08X})", emu.reg("eip"))


def _dispatch_return(emu, _p):
    disposition = emu.reg("eax")
    state = _returning(emu, _dispatches(emu), "a dispatch")
    _end_call(emu, state["area"])
    return _handled(emu, state, disposition)


def _handled(emu, state, disposition: int):
    """What RtlDispatchException does with a handler's answer."""
    flags = _flags(emu, state)
    if state["frame"] == state["nested"]:
        # The search has passed the frame whose handler raised the exception: it is no longer nested.
        flags &= ~EXCEPTION_NESTED_CALL
        _set_flags(emu, state, flags)
        state["nested"] = 0
    if disposition == ExceptionContinueExecution:
        _dispatches(emu).remove(state)
        if flags & EXCEPTION_NONCONTINUABLE:
            return _raise_noncontinuable(emu, state, STATUS_NONCONTINUABLE_EXCEPTION)
        ctx = state["context"]
        regs = {reg: emu.u32(ctx + off) for reg, off in _CONTEXT_REGS.items()}
        return Redirect(emu.u32(ctx + _CONTEXT_EIP), emu.u32(ctx + _CONTEXT_ESP), regs)
    if disposition == ExceptionNestedException:
        _set_flags(emu, state, flags | EXCEPTION_NESTED_CALL)
        state["nested"] = max(state["nested"], emu.u32(state["dispatcher"]))
    elif disposition != ExceptionContinueSearch:
        _dispatches(emu).remove(state)
        return _raise_noncontinuable(emu, state, STATUS_INVALID_DISPOSITION)
    state["frame"] = emu.u32(state["frame"])
    return _next_handler(emu, state)


def _raise_noncontinuable(emu, state, code: int):
    """The exception RtlDispatchException raises when a handler's answer can't be followed: noncontinuable, with
    the first exception's record as its ExceptionRecord."""
    ctx = state["context"]
    regs = {reg: emu.u32(ctx + off) for reg, off in _CONTEXT_REGS.items()}
    emu.events.append(("RaiseException", code, state["caller"]))
    return _dispatch(emu, code, EXCEPTION_NONCONTINUABLE, (), state["caller"], state["area"],
                     emu.u32(ctx + _CONTEXT_ESP), regs, nested_record=state["record"])


def _thread_start_frame(emu, state):
    """The frame at the bottom of every Windows thread (KERNEL32's BaseProcessStart and BaseThreadStart):
    `__except (UnhandledExceptionFilter(GetExceptionInformation()))`, whose handler ends the process."""
    from unicorn.x86_const import UC_X86_REG_ESP

    from .other import EXCEPTION_EXECUTE_HANDLER, UnhandledExceptionFilter

    code, record = state["code"], state["record"]
    pointers = state["dispatcher"] + 8
    emu.write(pointers, struct.pack("<2I", record, state["context"]))
    emu.uc.reg_write(UC_X86_REG_ESP, state["area"] - 0x80)  # the filter runs below the record
    verdict = UnhandledExceptionFilter(emu, pointers) & 0xFFFFFFFF
    if verdict == EXCEPTION_CONTINUE_EXECUTION:
        return _handled(emu, state, ExceptionContinueExecution)
    _dispatches(emu).remove(state)
    if verdict != EXCEPTION_EXECUTE_HANDLER:
        # The search goes past the last frame: with no debugger, Windows ends the process.
        raise EmuError("exception", f"unhandled exception 0x{code:08X}{emu.in_call(state['caller'])}", state["caller"])
    # The handler runs: every frame above it is unwound, then ExitProcess(code).
    global_unwind(emu, END_OF_CHAIN, record, exit_unwind=False)
    emu.exit_code = code
    raise EmuError("exception", f"unhandled exception 0x{code:08X}{emu.in_call(state['caller'])}: "
                   f"Windows ended the process (ExitProcess(0x{code:08X}))", state["caller"])


@api("RtlUnwind", 4)
def RtlUnwind(emu, target, target_ip, record, value):
    esp = emu.reg("esp")
    caller = emu.u32(esp)
    area = _area(emu, esp, STATUS_UNWIND, caller)
    if record == 0:
        record = area
        emu.write(record, struct.pack("<5I", STATUS_UNWIND, 0, 0, caller, 0) + bytes(60))
    flags = emu.u32(record + 4) | EXCEPTION_UNWINDING | (EXCEPTION_EXIT_UNWIND if target == 0 else 0)
    emu.put_u32(record + 4, flags)
    context = area + 0x60
    emu.write(context, bytes(CONTEXT_SIZE))
    dispatcher = context + CONTEXT_SIZE + 4
    emu.write(dispatcher, bytes(4))
    state = dict(target=target, record=record, context=context, dispatcher=dispatcher, area=area - 0x100,
                 caller=caller, resume=esp + 4 + 16, value=value, current=0,
                 regs={reg: emu.reg(reg) for reg in ("ebx", "esi", "edi", "ebp")})
    _unwinds(emu).append(state)
    return _next_unwind(emu, state)


def _unwind_stop(emu, frame: int, target: int) -> bool:
    """Whether an unwind to `target` has finished at `frame`, after RtlUnwind's checks of the frame: one outside the
    stack is STATUS_BAD_STACK, and getting past the target is STATUS_INVALID_UNWIND_TARGET. Either is raised in the
    middle of the unwind, where the chain's head is the frame that failed the check, so no handler can take it, and
    Windows ends the process."""
    if frame == target or frame == END_OF_CHAIN:
        return True
    code = 0
    if not _valid_frame(emu, frame):
        code = STATUS_BAD_STACK
    elif target not in (0, END_OF_CHAIN) and target < frame:
        code = STATUS_INVALID_UNWIND_TARGET
    if code:
        raise EmuError("exception", f"unhandled exception 0x{code:08X}: unwinding to 0x{target:08X} found the frame "
                       f"0x{frame:08X}, so Windows ends the process", emu.reg("eip"))
    return False


def _next_unwind(emu, state):
    frame = _head(emu)
    try:
        stop = _unwind_stop(emu, frame, state["target"])
    except EmuError:
        _unwinds(emu).remove(state)
        raise
    if stop:
        _unwinds(emu).remove(state)
        # The exception being unwound for has found its handler: its dispatch is over.
        for d in list(_dispatches(emu)):
            if d["record"] == state["record"]:
                _dispatches(emu).remove(d)
        return Redirect(state["caller"], state["resume"], dict(state["regs"], eax=state["value"]))
    state["current"] = frame
    handler = emu.u32(frame + 4)
    return _call(emu, handler, emu.seh_unwind_return, state["area"], state["record"], frame, state["context"],
                 state["dispatcher"], emu.seh_unwind_guard)


def _unwind_return(emu, _p):
    disposition = emu.reg("eax")
    state = _returning(emu, _unwinds(emu), "an unwind")
    _end_call(emu, state["area"])
    if disposition == ExceptionCollidedUnwind:
        # Another unwind had got this far: go on from the frame it was unwinding.
        state["current"] = emu.u32(state["dispatcher"])
    elif disposition != ExceptionContinueSearch:
        _unwinds(emu).remove(state)
        return _dispatch(emu, STATUS_INVALID_DISPOSITION, EXCEPTION_NONCONTINUABLE, (), state["caller"],
                         state["area"], state["resume"], state["regs"], nested_record=state["record"])
    emu.put_u32(TEB_BASE, emu.u32(state["current"]))  # unlink the frame just unwound
    return _next_unwind(emu, state)


assert "RaiseException" in HANDLERS and "RtlUnwind" in HANDLERS and "DebugBreak" in HANDLERS


# ----- Visual C++'s frame handler ------------------------------------------------------------------------------
# A function with __try blocks puts this frame on the stack (its EBP is frame + 0x10):
#   frame - 8: ESP when the frame was set up      frame + 4: the handler, _except_handler3
#   frame - 4: the exception's EXCEPTION_POINTERS   frame + 8: the scope table
#   frame + 0: the next frame                       frame + 0xC: the current try level (-1: none)
# Each scope table entry is (enclosing level, filter, handler); a __try/__finally has no filter.
TRY_NONE = 0xFFFFFFFF
EXCEPTION_EXECUTE_HANDLER = 1


def _funclet(emu, frame: int, address: int) -> int:
    """Run a filter or __finally block of the function that owns `frame`: these use the function's EBP."""
    from unicorn.x86_const import UC_X86_REG_EBP

    emu.uc.reg_write(UC_X86_REG_EBP, frame + 0x10)
    return emu.call(address)


def local_unwind(emu, frame: int, stop: int) -> None:
    """_local_unwind2: run the __finally blocks from the frame's current try level out to `stop`."""
    table = emu.u32(frame + 8)
    while True:
        level = emu.u32(frame + 0xC)
        if level == TRY_NONE or level == stop:
            return
        enclosing, filt, handler = struct.unpack("<3I", emu.read(table + 12 * level, 12))
        emu.put_u32(frame + 0xC, enclosing)
        if not filt:
            _funclet(emu, frame, handler)


def global_unwind(emu, target: int, record: int = 0, exit_unwind: Optional[bool] = None) -> None:
    """RtlUnwind's work from inside a handler: call each frame's handler above `target` with EXCEPTION_UNWINDING,
    with the dispatcher's unwind frame on the chain around each call, and unlink it. EXCEPTION_EXIT_UNWIND is set
    for an unwind of the whole chain unless `exit_unwind` says otherwise."""
    from unicorn.x86_const import UC_X86_REG_ESP

    esp = emu.reg("esp")
    area = _area(emu, esp, STATUS_UNWIND, emu.reg("eip"))
    if not record:
        record = area
        emu.write(record, struct.pack("<5I", STATUS_UNWIND, 0, 0, 0, 0) + bytes(60))
    if exit_unwind is None:
        exit_unwind = target in (0, END_OF_CHAIN)
    emu.put_u32(record + 4, emu.u32(record + 4) | EXCEPTION_UNWINDING | (EXCEPTION_EXIT_UNWIND if exit_unwind else 0))
    context, dispatcher = area + 0x60, area + 0x60 + CONTEXT_SIZE + 4
    emu.write(context, bytes(CONTEXT_SIZE))
    # The unwind frame goes below the record, out of the way of the handler, which runs from 0x200 below ESP.
    guard = area - 0x10
    while True:
        frame = _head(emu)
        if _unwind_stop(emu, frame, target):
            return
        emu.write(guard, struct.pack("<3I", frame, emu.seh_unwind_guard, frame))
        emu.put_u32(TEB_BASE, guard)
        emu.put_u32(dispatcher, 0)
        # The handler runs below the unwind's frame and record (emu.call starts 0x200 below ESP).
        saved = emu.reg("esp")
        emu.uc.reg_write(UC_X86_REG_ESP, guard)
        try:
            disposition = emu.call(emu.u32(frame + 4), record, frame, context, dispatcher)
        finally:
            emu.uc.reg_write(UC_X86_REG_ESP, saved)
        emu.put_u32(TEB_BASE, emu.u32(guard))
        if disposition == ExceptionCollidedUnwind:
            frame = emu.u32(dispatcher)
        elif disposition != ExceptionContinueSearch:
            raise EmuError("exception", f"unhandled exception 0x{STATUS_INVALID_DISPOSITION:08X}: the handler of the "
                           f"frame 0x{frame:08X} answered {disposition} to an unwind", emu.reg("eip"))
        emu.put_u32(TEB_BASE, emu.u32(frame))


def except_handler3(emu, argp):
    record, frame, context, dispatcher = struct.unpack("<4I", emu.read(argp, 16))
    flags = emu.u32(record + 4)
    if flags & (EXCEPTION_UNWINDING | EXCEPTION_EXIT_UNWIND):
        local_unwind(emu, frame, TRY_NONE)
        return ExceptionContinueSearch
    pointers = (emu.reg("esp") - 0x40) & ~0xF
    emu.write(pointers, struct.pack("<2I", record, context))
    emu.put_u32(frame - 4, pointers)
    table = emu.u32(frame + 8)
    level = emu.u32(frame + 0xC)
    while level != TRY_NONE:
        enclosing, filt, handler = struct.unpack("<3I", emu.read(table + 12 * level, 12))
        if filt:
            verdict = _signed32(_funclet(emu, frame, filt))
            if verdict < 0:
                return ExceptionContinueExecution
            if verdict > 0:
                global_unwind(emu, frame, record)
                for d in list(_dispatches(emu)):
                    if d["record"] == record:
                        _dispatches(emu).remove(d)
                local_unwind(emu, frame, level)
                emu.put_u32(frame + 0xC, enclosing)
                return Redirect(handler, emu.u32(frame - 8), {"ebp": frame + 0x10})
        level = enclosing
    return ExceptionContinueSearch


def _signed32(value: int) -> int:
    return value - (1 << 32) if value & 0x80000000 else value


HANDLERS["_except_handler3"] = (except_handler3, None)
HANDLERS["__except_handler3"] = (except_handler3, None)
HANDLERS["_local_unwind2"] = ((lambda emu, argp: local_unwind(emu, emu.u32(argp), emu.u32(argp + 4)) or 0), None)
HANDLERS["_global_unwind2"] = ((lambda emu, argp: global_unwind(emu, emu.u32(argp)) or 0), None)
HANDLERS["_abnormal_termination"] = ((lambda emu, argp: 0), None)
