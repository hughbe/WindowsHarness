"""Windows structured exception handling, so a program's own exception handlers run.

MFC throws C++ exceptions (a `CArchiveException` for a file it can't read)
with `RaiseException(0xE06D7363, ...)`, and the C++ runtime's frame handler
(`__CxxFrameHandler`) finds the `catch`. This module does what Windows does
between the two:

- `RaiseException` builds an EXCEPTION_RECORD and a CONTEXT on the stack and
  calls each handler on the `fs:[0]` chain, `handler(record, frame, context,
  dispatcher context)`, until one doesn't return ExceptionContinueSearch.
- `RtlUnwind(target, ip, record, value)` calls the handler of every frame
  above `target` with EXCEPTION_UNWINDING set, unlinking each, then returns
  to its caller with the registers it was called with.

The handlers run in the same emulator run as the code that raised the
exception: a stub returns a `Redirect` to the handler, and the handler's
return lands on a continuation stub that goes on to the next one. So a
handler that finds a `catch` can jump to the code after it, as it does on
Windows, without returning. An exception no handler takes ends the run with
EmuError("exception").
"""

from __future__ import annotations

import struct

from .emu import TEB_BASE, EmuError, Redirect
from .winapi import HANDLERS, api

EXCEPTION_NONCONTINUABLE = 0x1
EXCEPTION_UNWINDING = 0x2
EXCEPTION_EXIT_UNWIND = 0x4
ExceptionContinueExecution = 0
ExceptionContinueSearch = 1
END_OF_CHAIN = 0xFFFFFFFF
STATUS_UNWIND = 0xC0000027

RECORD_SIZE = 0x50
CONTEXT_SIZE = 0x2CC
CONTEXT_FULL = 0x10007
# CONTEXT offsets of the integer registers
_CONTEXT_REGS = {"edi": 0x9C, "esi": 0xA0, "ebx": 0xA4, "edx": 0xA8, "ecx": 0xAC, "eax": 0xB0, "ebp": 0xB4}
_CONTEXT_EIP, _CONTEXT_ESP = 0xB8, 0xC4


def install(emu) -> None:
    """The two continuation stubs a handler returns to."""
    emu.seh_dispatch_return = emu.add_stub("SEH", "dispatch-return", _dispatch_return, None)
    emu.seh_unwind_return = emu.add_stub("SEH", "unwind-return", _unwind_return, None)


def _head(emu) -> int:
    return emu.u32(TEB_BASE)


def _call(emu, handler: int, return_to: int, area: int, record: int, frame: int, context: int, dispatcher: int):
    esp = area - 0x40
    emu.write(esp, struct.pack("<5I", return_to, record, frame, context, dispatcher))
    return Redirect(handler, esp)


def _dispatches(emu) -> list:
    return emu.state.setdefault("seh_dispatch", [])


def _unwinds(emu) -> list:
    return emu.state.setdefault("seh_unwind", [])


@api("RaiseException", 4)
def RaiseException(emu, code, flags, nargs, p_args):
    esp = emu.reg("esp")  # at the return address
    caller = emu.u32(esp)
    area = (esp - 0x1000) & ~0xF
    record = area
    context = area + 0x60
    dispatcher = context + CONTEXT_SIZE + 4
    nargs = min(nargs, 15)
    args = emu.read(p_args, 4 * nargs) if nargs else b""
    emu.write(record, struct.pack("<5I", code, flags, 0, caller, nargs) + args + bytes(60 - len(args)))
    ctx = bytearray(CONTEXT_SIZE)
    struct.pack_into("<I", ctx, 0, CONTEXT_FULL)
    for reg, off in _CONTEXT_REGS.items():
        struct.pack_into("<I", ctx, off, emu.reg(reg))
    struct.pack_into("<I", ctx, _CONTEXT_EIP, caller)
    struct.pack_into("<I", ctx, _CONTEXT_ESP, esp + 4 + 16)
    emu.write(context, bytes(ctx))
    emu.write(dispatcher, bytes(4))
    emu.events.append(("RaiseException", code, caller))
    state = dict(code=code, record=record, context=context, dispatcher=dispatcher, area=area - 0x100,
                 frame=_head(emu), caller=caller)
    _dispatches(emu).append(state)
    return _next_handler(emu, state)


EXCEPTION_ACCESS_VIOLATION = 0xC0000005


def raise_fault(emu, eip: int, address: int, access: int) -> Redirect:
    """An access violation at `eip`, reading or writing `address`, dispatched as Windows dispatches one: an
    EXCEPTION_RECORD (parameters: 0 for a read, 1 for a write, and the address) and a CONTEXT of the faulting
    instruction, then each handler on the fs:[0] chain. Returns where to go on; raises EmuError("exception") if no
    handler takes it."""
    from unicorn import UC_MEM_WRITE_UNMAPPED, UC_MEM_WRITE_PROT

    esp = emu.reg("esp")
    area = (esp - 0x1000) & ~0xF
    record, context = area, area + 0x60
    dispatcher = context + CONTEXT_SIZE + 4
    write = 1 if access in (UC_MEM_WRITE_UNMAPPED, UC_MEM_WRITE_PROT) else 0
    emu.write(record, struct.pack("<5I2I", EXCEPTION_ACCESS_VIOLATION, 0, 0, eip, 2, write, address) + bytes(52))
    ctx = bytearray(CONTEXT_SIZE)
    struct.pack_into("<I", ctx, 0, CONTEXT_FULL)
    for reg, off in _CONTEXT_REGS.items():
        struct.pack_into("<I", ctx, off, emu.reg(reg))
    struct.pack_into("<I", ctx, _CONTEXT_EIP, eip)
    struct.pack_into("<I", ctx, _CONTEXT_ESP, esp)
    emu.write(context, bytes(ctx))
    emu.write(dispatcher, bytes(4))
    emu.events.append(("AccessViolation", eip, address, write))
    state = dict(code=EXCEPTION_ACCESS_VIOLATION, record=record, context=context, dispatcher=dispatcher,
                 area=area - 0x100, frame=_head(emu), caller=eip)
    _dispatches(emu).append(state)
    return _next_handler(emu, state)


def _next_handler(emu, state):
    frame = state["frame"]
    if frame in (END_OF_CHAIN, 0):
        _dispatches(emu).remove(state)
        raise EmuError("exception", f"unhandled exception 0x{state['code']:08X}", state["caller"])
    handler = emu.u32(frame + 4)
    return _call(emu, handler, emu.seh_dispatch_return, state["area"], state["record"], frame, state["context"],
                 state["dispatcher"])


def _dispatch_return(emu, _p):
    disposition = emu.reg("eax")
    if not _dispatches(emu):
        raise EmuError("exception", "a handler returned to a dispatch that has ended", emu.reg("eip"))
    state = _dispatches(emu)[-1]
    if disposition == ExceptionContinueSearch:
        state["frame"] = emu.u32(state["frame"])
        return _next_handler(emu, state)
    _dispatches(emu).pop()
    if disposition == ExceptionContinueExecution:
        flags = emu.u32(state["record"] + 4)
        if flags & EXCEPTION_NONCONTINUABLE:
            raise EmuError("exception", "a handler continued a noncontinuable exception", state["caller"])
        ctx = state["context"]
        regs = {reg: emu.u32(ctx + off) for reg, off in _CONTEXT_REGS.items()}
        return Redirect(emu.u32(ctx + _CONTEXT_EIP), emu.u32(ctx + _CONTEXT_ESP), regs)
    raise EmuError("exception", f"handler disposition {disposition} is not supported", state["caller"])


@api("RtlUnwind", 4)
def RtlUnwind(emu, target, target_ip, record, value):
    esp = emu.reg("esp")
    area = (esp - 0x1000) & ~0xF
    if record == 0:
        record = area
        emu.write(record, struct.pack("<5I", STATUS_UNWIND, 0, 0, emu.u32(esp), 0) + bytes(60))
    flags = emu.u32(record + 4) | EXCEPTION_UNWINDING | (EXCEPTION_EXIT_UNWIND if target == 0 else 0)
    emu.put_u32(record + 4, flags)
    context = area + 0x60
    emu.write(context, bytes(CONTEXT_SIZE))
    dispatcher = context + CONTEXT_SIZE + 4
    emu.write(dispatcher, bytes(4))
    state = dict(target=target, record=record, context=context, dispatcher=dispatcher, area=area - 0x100,
                 caller=emu.u32(esp), resume=esp + 4 + 16, value=value, current=0,
                 regs={reg: emu.reg(reg) for reg in ("ebx", "esi", "edi", "ebp")})
    _unwinds(emu).append(state)
    return _next_unwind(emu, state)


def _next_unwind(emu, state):
    frame = _head(emu)
    if frame in (state["target"], END_OF_CHAIN, 0):
        _unwinds(emu).remove(state)
        # The exception being unwound for has found its handler: its dispatch is over.
        for d in list(_dispatches(emu)):
            if d["record"] == state["record"]:
                _dispatches(emu).remove(d)
        return Redirect(state["caller"], state["resume"], dict(state["regs"], eax=state["value"]))
    state["current"] = frame
    handler = emu.u32(frame + 4)
    return _call(emu, handler, emu.seh_unwind_return, state["area"], state["record"], frame, state["context"],
                 state["dispatcher"])


def _unwind_return(emu, _p):
    if not _unwinds(emu):
        raise EmuError("exception", "a handler returned to an unwind that has ended", emu.reg("eip"))
    state = _unwinds(emu)[-1]
    emu.put_u32(TEB_BASE, emu.u32(state["current"]))  # unlink the frame just unwound
    return _next_unwind(emu, state)


assert "RaiseException" in HANDLERS and "RtlUnwind" in HANDLERS
