"""Structured exception handling as Windows NT dispatches it (seh.py): what each handler on the fs:[0] chain is called
with, nested exceptions, frames outside the stack, a handler that always faults, and the end of the chain.

The handlers are Python stubs that record each call (exception code, flags, frame). A handler "raises" by sending
the program to a few bytes of x86 that call RaiseException, as a handler written in C would."""

import struct

import pytest

from windowsharness import seh
from windowsharness.emu import TEB_BASE, EmuError, Redirect

E1, E2 = 0xE0000001, 0xE0000002
CALLS = []
BEHAVIOUR = {}


@pytest.fixture
def emu(emulator):
    if not hasattr(emulator, "_clean"):
        emulator._clean = emulator.snapshot()
    emulator.restore(emulator._clean)
    if not hasattr(emulator, "_seh_handlers"):
        emulator._seh_handlers = {name: emulator.add_stub("TEST", name, _handler(name), None)
                                  for name in ("outer", "inner", "filter")}
        emulator._seh_raise = emulator.import_slot("KERNEL32.DLL", "RaiseException")
    CALLS.clear()
    BEHAVIOUR.clear()
    return emulator


def _handler(name):
    def handler(emu, argp):
        if name == "filter":  # a top-level exception filter: filter(EXCEPTION_POINTERS *)
            record = emu.u32(emu.u32(argp))
            CALLS.append(("filter", emu.u32(record)))
            return BEHAVIOUR.get("filter", 1)
        record, frame, _context, _dispatcher = struct.unpack("<4I", emu.read(argp, 16))
        code, flags, inner_record = emu.u32(record), emu.u32(record + 4), emu.u32(record + 8)
        CALLS.append((name, code, flags, frame, inner_record))
        action = BEHAVIOUR.get(name, "search")
        if callable(action):
            action = action(code, flags)
        if action == "search":
            return seh.ExceptionContinueSearch
        if action == "continue":
            return seh.ExceptionContinueExecution
        if action == "raise":  # raise E2 from inside the handler
            return Redirect(_raiser(emu, E2), argp - 4)
        if action == "stop":
            raise EmuError("exit", "the test's handler stopped the run", 0)
        return action
    return handler


def _raise(emu, code, flags=0):
    """push 0; push 0; push flags; push code; mov eax, RaiseException; call eax"""
    slot = emu._seh_raise
    return (b"\x6a\x00\x6a\x00\x68" + struct.pack("<I", flags) + b"\x68" + struct.pack("<I", code)
            + b"\xb8" + struct.pack("<I", slot) + b"\xff\xd0")


def _raiser(emu, code):
    return emu.alloc_bytes(_raise(emu, code) + b"\xc3")


def _push_frame(handler):
    """push handler; push dword fs:[0]; mov fs:[0], esp"""
    return (b"\x68" + struct.pack("<I", handler) + b"\x64\xff\x35\x00\x00\x00\x00"
            + b"\x64\x89\x25\x00\x00\x00\x00")


def _run(emu, *handlers, code=E1, flags=0):
    """Put a frame for each handler on the chain (the first outermost), then raise `code`."""
    body = b"".join(_push_frame(emu._seh_handlers[h]) for h in handlers) + _raise(emu, code, flags) + b"\xc3"
    emu.put_u32(TEB_BASE, seh.END_OF_CHAIN)
    return emu.call(emu.alloc_bytes(body))


def test_an_exception_inside_a_handler_is_nested_until_the_search_passes_that_handler_s_frame(emu):
    BEHAVIOUR["inner"] = lambda code, flags: "raise" if code == E1 else "search"
    BEHAVIOUR["outer"] = "stop"
    with pytest.raises(EmuError, match="the test's handler stopped the run"):
        _run(emu, "outer", "inner")
    (inner1, inner2, outer) = CALLS
    assert inner1[:3] == ("inner", E1, 0)
    # The handler's own frame is searched again for E2, with EXCEPTION_NESTED_CALL.
    assert inner2[:3] == ("inner", E2, seh.EXCEPTION_NESTED_CALL) and inner2[3] == inner1[3]
    # Past it, the flag is cleared.
    assert outer[:3] == ("outer", E2, 0)


def test_a_handler_that_always_faults_recurses_until_the_stack_has_no_room(emu):
    BEHAVIOUR["inner"] = "raise"
    with pytest.raises(EmuError, match="no room left on the thread's stack") as failed:
        _run(emu, "inner")
    assert failed.value.kind == "exception"
    assert len(CALLS) > 50 and all(c[0] == "inner" for c in CALLS)
    assert all(c[2] & seh.EXCEPTION_NESTED_CALL for c in CALLS[1:])


def test_a_frame_outside_the_stack_ends_the_search_unhandled(emu):
    frame = emu.alloc(8)  # on the heap, not the thread's stack
    emu.write(frame, struct.pack("<2I", seh.END_OF_CHAIN, emu._seh_handlers["outer"]))
    body = b"\x64\xc7\x05\x00\x00\x00\x00" + struct.pack("<I", frame) + _raise(emu, E1) + b"\xc3"
    with pytest.raises(EmuError, match="chain is broken") as failed:
        emu.call(emu.alloc_bytes(body))
    assert failed.value.kind == "exception" and CALLS == []


def test_a_misaligned_frame_ends_the_search_unhandled(emu):
    # sub esp, 2, then a frame there
    body = b"\x83\xec\x02" + _push_frame(emu._seh_handlers["outer"]) + _raise(emu, E1) + b"\xc3"
    emu.put_u32(TEB_BASE, seh.END_OF_CHAIN)
    with pytest.raises(EmuError, match="chain is broken"):
        emu.call(emu.alloc_bytes(body))
    assert CALLS == []


def test_continuing_a_noncontinuable_exception_raises_status_noncontinuable_exception(emu):
    BEHAVIOUR["inner"] = lambda code, flags: "continue" if code == E1 else "stop"
    with pytest.raises(EmuError, match="the test's handler stopped the run"):
        _run(emu, "inner", flags=seh.EXCEPTION_NONCONTINUABLE)
    first, second = CALLS
    assert first[1:3] == (E1, seh.EXCEPTION_NONCONTINUABLE)
    assert second[1:3] == (seh.STATUS_NONCONTINUABLE_EXCEPTION, seh.EXCEPTION_NONCONTINUABLE)
    assert second[4] != 0 and emu.u32(second[4]) == E1  # its ExceptionRecord is the first exception's


def test_an_unknown_disposition_raises_status_invalid_disposition(emu):
    BEHAVIOUR["inner"] = lambda code, flags: 7 if code == E1 else "stop"
    with pytest.raises(EmuError, match="the test's handler stopped the run"):
        _run(emu, "inner")
    assert [c[1] for c in CALLS] == [E1, seh.STATUS_INVALID_DISPOSITION]
    assert CALLS[1][2] == seh.EXCEPTION_NONCONTINUABLE


def test_continue_execution_goes_on_after_the_raise(emu):
    BEHAVIOUR["inner"] = "continue"
    # mov eax, 0x1234 after the raise; ret
    body = (_push_frame(emu._seh_handlers["inner"]) + _raise(emu, E1)
            + b"\x64\x8f\x05\x00\x00\x00\x00\x58"  # pop fs:[0]; pop eax (the handler)
            + b"\xb8\x34\x12\x00\x00\xc3")
    emu.put_u32(TEB_BASE, seh.END_OF_CHAIN)
    assert emu.call(emu.alloc_bytes(body)) == 0x1234
    assert [c[1] for c in CALLS] == [E1]


def test_the_end_of_the_chain_asks_the_top_level_filter_then_unwinds_and_ends_the_process(emu):
    emu.state["top_level_filter"] = emu._seh_handlers["filter"]
    with pytest.raises(EmuError, match=r"ExitProcess\(0xE0000001\)") as failed:
        _run(emu, "outer", "inner")
    assert failed.value.kind == "exception" and emu.exit_code == E1
    names = [(c[0], c[2] if c[0] != "filter" else None) for c in CALLS]
    # Searched inner to outer, then the filter, then each frame unwound, inner first.
    assert names == [("inner", 0), ("outer", 0), ("filter", None),
                     ("inner", seh.EXCEPTION_UNWINDING), ("outer", seh.EXCEPTION_UNWINDING)]
    assert any(e[:2] == ("UnhandledExceptionFilter", E1) for e in emu.events)


def test_a_top_level_filter_that_continues_the_search_gets_windows_s_error_box(emu):
    emu.state["top_level_filter"] = emu._seh_handlers["filter"]
    BEHAVIOUR["filter"] = 0  # EXCEPTION_CONTINUE_SEARCH: UnhandledExceptionFilter's own default, then
    emu.state["error_mode"] = 0
    with pytest.raises(EmuError, match=r"ExitProcess\(0xE0000001\)"):
        _run(emu, "inner")
    assert [c[0] for c in CALLS] == ["inner", "filter", "inner"]
    assert any(e[0] == "ApplicationErrorBox" for e in emu.events)


def _debug_break(emu, *handlers):
    """Put a frame for each handler on the chain, then call DebugBreak."""
    slot = emu.import_slot("KERNEL32.DLL", "DebugBreak")
    body = (b"".join(_push_frame(emu._seh_handlers[h]) for h in handlers)
            + b"\xb8" + struct.pack("<I", slot) + b"\xff\xd0"
            + b"\xb8\x2a\x00\x00\x00" + b"\x83\xc4" + bytes([8 * len(handlers)]) + b"\xc3")  # mov eax, 42; pop the frames; ret
    emu.put_u32(TEB_BASE, seh.END_OF_CHAIN)
    return emu.call(emu.alloc_bytes(body))


def test_debug_break_raises_a_breakpoint_exception_that_a_handler_can_continue_past(emu):
    BEHAVIOUR["inner"] = "continue"
    assert _debug_break(emu, "inner") == 42
    ((name, code, flags, _frame, _inner),) = CALLS
    assert (name, code, flags) == ("inner", seh.STATUS_BREAKPOINT, 0)


def test_debug_break_with_nothing_to_handle_it_ends_the_process(emu):
    with pytest.raises(EmuError, match="0x80000003") as failed:
        _debug_break(emu, "inner")
    assert failed.value.kind == "exception"
    # Called to search, and again as the stack unwinds.
    assert [c[:3] for c in CALLS] == [("inner", seh.STATUS_BREAKPOINT, 0),
                                      ("inner", seh.STATUS_BREAKPOINT, seh.EXCEPTION_UNWINDING)]


def _vectored(emu, first, handler):
    return emu.call(emu.import_slot("KERNEL32.DLL", "AddVectoredExceptionHandler"), first, emu._seh_handlers[handler])


def test_a_vectored_handler_is_called_before_the_frames_and_can_continue(emu):
    """KERNEL32's AddVectoredExceptionHandler: it gets EXCEPTION_POINTERS, and its -1 (EXCEPTION_CONTINUE_EXECUTION)
    ends the search, so the frame's handler isn't called."""
    BEHAVIOUR["filter"] = -1
    handle = _vectored(emu, 1, "filter")
    assert _debug_break(emu, "inner") == 42
    assert CALLS == [("filter", seh.STATUS_BREAKPOINT)]

    CALLS.clear()
    BEHAVIOUR.update(filter=0, inner="continue")  # EXCEPTION_CONTINUE_SEARCH: the frames are searched as usual
    assert _debug_break(emu, "inner") == 42
    assert [c[0] for c in CALLS] == ["filter", "inner"]

    CALLS.clear()
    remove = emu.import_slot("KERNEL32.DLL", "RemoveVectoredExceptionHandler")
    assert (emu.call(remove, handle), emu.call(remove, handle)) == (1, 0)
    assert _debug_break(emu, "inner") == 42
    assert [c[0] for c in CALLS] == ["inner"]


def _call_with(emu, name, *args, dll="KERNEL32.DLL"):
    """Push the arguments, then call the function through its stub."""
    pushes = b"".join(b"\x68" + struct.pack("<I", a) for a in reversed(args))
    return pushes + b"\xb8" + struct.pack("<I", emu.import_slot(dll, name)) + b"\xff\xd0"


def _run_call(emu, body, *handlers):
    """Run the code with a frame for each handler on the chain, taking the frames off again."""
    code = b"\x55\x89\xe5" + b"".join(_push_frame(emu._seh_handlers[h]) for h in handlers) + body + b"\xc9\xc3"
    emu.put_u32(TEB_BASE, seh.END_OF_CHAIN)
    emu.hardware_exceptions = True
    try:
        return emu.call(emu.alloc_bytes(code))
    finally:
        emu.hardware_exceptions = False


BAD = 0x00001000


def test_a_bad_pointer_in_a_call_reaches_the_program_s_handler_as_an_access_violation(emu):
    text = emu.alloc_bytes(b"text\0")
    BEHAVIOUR["inner"] = "stop"
    with pytest.raises(EmuError, match="the test's handler stopped the run"):
        _run_call(emu, _call_with(emu, "lstrcmpiA", text, BAD), "inner")
    assert [call[:3] for call in CALLS] == [("inner", 0xC0000005, 0)]
    (_, stub, address, write), = [e for e in emu.events if e[0] == "AccessViolation"]
    assert (emu.imports[stub], address, write) == (("KERNEL32.DLL", "lstrcmpiA"), BAD, 0)
    assert [e[1] for e in emu.events if e[0] == "FaultInCall"] == ["KERNEL32.DLL!lstrcmpiA"]


def test_a_handler_that_continues_runs_the_call_again(emu):
    text = emu.alloc_bytes(b"text\0")

    def mend(_code, _flags):
        emu.map_memory(BAD, 0x1000)
        emu.write(BAD, b"TEXT\0")
        return "continue"

    BEHAVIOUR["inner"] = mend
    try:
        assert _run_call(emu, _call_with(emu, "lstrcmpiA", text, BAD), "inner") == 0
    finally:
        emu.unmap_memory(BAD, 0x1000)
    assert len(CALLS) == 1


def test_a_bad_pointer_no_handler_takes_ends_the_process_and_names_the_call(emu):
    with pytest.raises(EmuError, match=r"unhandled exception 0xC0000005 in KERNEL32.DLL!lstrcmpiA") as info:
        _run_call(emu, _call_with(emu, "lstrcmpiA", BAD, BAD))
    assert info.value.kind == "exception"


def test_the_fault_is_at_the_first_byte_that_is_not_there(emu):
    from windowsharness.emu import STACK_SIZE

    end = emu.stack_base + STACK_SIZE  # nothing is mapped after the stack
    BEHAVIOUR["inner"] = "stop"
    slot = emu.add_stub("KERNEL32.DLL", "TestRead", lambda emu, p, n: len(emu.read(p, n)), 2)
    body = b"\x68" + struct.pack("<I", 0x2800) + b"\x68" + struct.pack("<I", end - 0x1010)
    with pytest.raises(EmuError, match="stopped the run"):
        _run_call(emu, body + b"\xb8" + struct.pack("<I", slot) + b"\xff\xd0", "inner")
    assert ("AccessViolation", slot, end, 0) in emu.events


def test_a_call_whose_pointers_the_system_checks_is_still_the_harness_s_error(emu):
    with pytest.raises(EmuError) as info:
        _run_call(emu, _call_with(emu, "GetCursorPos", BAD, dll="USER32.DLL"))
    assert info.value.kind == "stub-error"


@pytest.mark.parametrize("name, args", [("lstrcpyA", 2), ("lstrcatA", 2), ("lstrcpynA", 3), ("lstrlenA", 1),
                                        ("lstrcpyW", 2), ("lstrcatW", 2)])
def test_the_lstr_functions_catch_the_fault_themselves(emu, name, args):
    good = emu.alloc_bytes(bytes(16))
    assert _run_call(emu, _call_with(emu, name, *([BAD] if args == 1 else [good, BAD, 8][:args])), "inner") == 0
    assert CALLS == []


def test_a_file_s_read_and_write_fail_for_a_buffer_that_is_not_there(emu):
    from windowsharness import winapi

    emu.files["C:\\BUFFER.BIN"] = bytearray(b"contents")
    path, moved = emu.alloc_bytes(b"C:\\BUFFER.BIN\0"), emu.alloc(4)
    handle = winapi.HANDLERS["CreateFileA"][0](emu, path, 0xC0000000, 0, 0, 3, 0, 0)
    for name, error in (("ReadFile", winapi.ERROR_NOACCESS), ("WriteFile", winapi.ERROR_INVALID_USER_BUFFER)):
        emu.put_u32(moved, 7)
        assert _run_call(emu, _call_with(emu, name, handle, BAD, 4, moved, 0), "inner") == 0
        assert (emu.last_error, emu.u32(moved)) == (error, 0)
        assert _run_call(emu, _call_with(emu, name, handle, BAD, 0, moved, 0), "inner") == 1  # no bytes, no buffer
    assert bytes(emu.files["C:\\BUFFER.BIN"]) == b"contents" and CALLS == []
