"""Stand-ins for Windows' kernel objects (events, mutexes, semaphores and the rest) and the security descriptor
calls. Descriptors are accepted and ignored. Every process sees the same kernel objects, and a named object is new
the first time its name is used (GetLastError then says ERROR_ALREADY_EXISTS for later ones, as Windows does).
"""

from __future__ import annotations

import struct

from . import winapi
from .winapi import HANDLERS, api, const

ERROR_ALREADY_EXISTS = 183
WAIT_OBJECT_0 = 0


# ----- synchronisation ---------------------------------------------------------------------------------------------
# Each kernel object keeps its state as Windows does: an event is signalled or not (and resets itself after a wait
# when it is auto-reset), a mutex has an owner and a recursion count, a semaphore a count. Waiting on a signalled
# object takes it. The emulator runs one thread, so a wait that can't be satisfied times out when it has a timeout,
# and otherwise ends the run (EmuError "deadlock"): nothing else could ever signal the object.
WAIT_TIMEOUT, WAIT_ABANDONED, WAIT_FAILED, INFINITE = 0x102, 0x80, 0xFFFFFFFF, 0xFFFFFFFF
ERROR_INVALID_HANDLE, ERROR_NOT_OWNER, ERROR_TOO_MANY_POSTS = 6, 288, 298
THREAD = 0x104  # the first thread's id (threads.MAIN_THREAD_ID); the running thread owns the mutexes it takes


def _me(emu) -> int:
    from . import threads

    return threads.current_id(emu)


def objects(emu) -> dict:
    """Kernel objects by handle: {"kind", "signalled"/"owner"/"count", ...}."""
    return emu.state.setdefault("kernel_state", {})


def _create(emu, kind: str, name: int, wide: bool = False, **state) -> int:
    named = emu.state.setdefault("kernel_objects", {})
    text = (_wtext(emu, name) if wide else emu.cstr(name).decode("cp1252")).upper() if name else None
    if text is not None and ("any", text) in named:
        handle = named[("any", text)]
        if objects(emu)[handle]["kind"] != kind:
            emu.last_error = ERROR_INVALID_HANDLE
            return 0
        objects(emu)[handle]["refs"] += 1
        emu.last_error = ERROR_ALREADY_EXISTS
        return handle
    handle = winapi.new_handle(emu)
    objects(emu)[handle] = dict(kind=kind, name=text, refs=1, **state)
    if text is not None:
        named[("any", text)] = handle
        named[(kind, text)] = handle
    emu.last_error = 0
    return handle


def _wtext(emu, p) -> str:
    out = bytearray()
    while True:
        ch = emu.read(p + len(out), 2)
        if ch == b"\0\0":
            return out.decode("utf-16-le", "replace")
        out += ch


def _handle(emu, kind: str, name: int = 0) -> int:
    """A handle for a kernel object with no state of its own. Named objects are shared: the same name gives the
    same handle."""
    return _create(emu, kind, name, signalled=True)


def signalled(emu, handle: int) -> bool:
    obj = objects(emu).get(handle)
    if obj is None:
        return handle in emu.handles  # a file: signalled when no I/O is pending, which is always
    if obj["kind"] == "mutex":
        return obj["owner"] in (0, _me(emu))
    if obj["kind"] == "semaphore":
        return obj["count"] > 0
    return obj.get("signalled", False)


def _take(emu, handle: int) -> None:
    obj = objects(emu).get(handle)
    if obj is None:
        return
    if obj["kind"] == "mutex":
        obj["owner"], obj["recursion"] = _me(emu), obj.get("recursion", 0) + 1
    elif obj["kind"] == "semaphore":
        obj["count"] -= 1
    elif obj["kind"] == "event" and not obj["manual"]:
        obj["signalled"] = False


@api("CreateMutexA", 3)
def CreateMutexA(emu, attributes, initial_owner, name):
    return _create(emu, "mutex", name, owner=_me(emu) if initial_owner else 0, recursion=1 if initial_owner else 0)


@api("CreateMutexW", 3)
def CreateMutexW(emu, attributes, initial_owner, name):
    return _create(emu, "mutex", name, True, owner=_me(emu) if initial_owner else 0, recursion=1 if initial_owner else 0)


@api("CreateEventA", 4)
def CreateEventA(emu, attributes, manual_reset, initial_state, name):
    return _create(emu, "event", name, manual=bool(manual_reset), signalled=bool(initial_state))


@api("CreateEventW", 4)
def CreateEventW(emu, attributes, manual_reset, initial_state, name):
    return _create(emu, "event", name, True, manual=bool(manual_reset), signalled=bool(initial_state))


@api("CreateSemaphoreA", 4)
def CreateSemaphoreA(emu, attributes, initial, maximum, name):
    return _create(emu, "semaphore", name, count=initial, maximum=maximum)


@api("CreateSemaphoreW", 4)
def CreateSemaphoreW(emu, attributes, initial, maximum, name):
    return _create(emu, "semaphore", name, True, count=initial, maximum=maximum)


def _open_named(kind: str, wide: bool):
    def fn(emu, access, inherit, name):
        text = (_wtext(emu, name) if wide else emu.cstr(name).decode("cp1252")).upper()
        handle = emu.state.setdefault("kernel_objects", {}).get((kind, text), 0)
        if handle:
            objects(emu)[handle]["refs"] += 1
        emu.last_error = 0 if handle else 2  # ERROR_FILE_NOT_FOUND
        return handle
    return fn


for _kind, _name in (("mutex", "Mutex"), ("event", "Event"), ("semaphore", "Semaphore")):
    HANDLERS[f"Open{_name}A"] = (_open_named(_kind, False), 3)
    HANDLERS[f"Open{_name}W"] = (_open_named(_kind, True), 3)


@api("ReleaseMutex", 1)
def ReleaseMutex(emu, handle):
    obj = objects(emu).get(handle)
    if obj is None or obj["kind"] != "mutex" or obj["owner"] != _me(emu):
        emu.last_error = ERROR_NOT_OWNER
        return 0
    obj["recursion"] -= 1
    if obj["recursion"] <= 0:
        obj["owner"], obj["recursion"] = 0, 0
    return 1


def _event(fn):
    def handler(emu, handle):
        obj = objects(emu).get(handle)
        if obj is None or obj["kind"] != "event":
            emu.last_error = ERROR_INVALID_HANDLE
            return 0
        fn(obj)
        return 1
    return handler


HANDLERS["SetEvent"] = (_event(lambda o: o.update(signalled=True)), 1)
HANDLERS["ResetEvent"] = (_event(lambda o: o.update(signalled=False)), 1)
HANDLERS["PulseEvent"] = (_event(lambda o: o.update(signalled=False)), 1)  # no thread is waiting to be released


@api("ReleaseSemaphore", 3)
def ReleaseSemaphore(emu, handle, count, p_previous):
    obj = objects(emu).get(handle)
    if obj is None or obj["kind"] != "semaphore":
        emu.last_error = ERROR_INVALID_HANDLE
        return 0
    if obj["count"] + count > obj["maximum"]:
        emu.last_error = ERROR_TOO_MANY_POSTS
        return 0
    if p_previous:
        emu.put_u32(p_previous, obj["count"])
    obj["count"] += count
    return 1


def _blocked(emu, ms: int, what: str) -> int:
    from .emu import EmuError

    if ms != INFINITE:
        return WAIT_TIMEOUT
    raise EmuError("deadlock", f"the only thread waits forever on {what}", emu.u32(emu.reg("esp")))


@api("WaitForSingleObject", 2)
def WaitForSingleObject(emu, handle, ms):
    from . import threads

    if handle not in objects(emu) and handle not in emu.handles:
        emu.last_error = ERROR_INVALID_HANDLE
        return WAIT_FAILED
    if not threads.wait(emu, lambda: signalled(emu, handle), ms, f"handle 0x{handle:X}"):
        return WAIT_TIMEOUT
    _take(emu, handle)
    return WAIT_OBJECT_0


HANDLERS["WaitForSingleObjectEx"] = (lambda emu, handle, ms, alertable: WaitForSingleObject(emu, handle, ms), 3)


@api("WaitForMultipleObjects", 4)
def WaitForMultipleObjects(emu, count, p_handles, wait_all, ms):
    from . import threads

    handles = [emu.u32(p_handles + 4 * k) for k in range(count)]

    def ready() -> bool:
        if wait_all:
            return all(signalled(emu, h) for h in handles)
        return any(signalled(emu, h) for h in handles)

    if not threads.wait(emu, ready, ms, "handles " + ", ".join(f"0x{h:X}" for h in handles)):
        return WAIT_TIMEOUT
    if wait_all:
        for h in handles:
            _take(emu, h)
        return WAIT_OBJECT_0
    for k, h in enumerate(handles):
        if signalled(emu, h):
            _take(emu, h)
            return WAIT_OBJECT_0 + k
    return WAIT_FAILED


# No asynchronous procedure call is ever queued to a thread, so an alertable wait waits as a plain one.
HANDLERS["WaitForMultipleObjectsEx"] = (
    lambda emu, count, p_handles, wait_all, ms, alertable: WaitForMultipleObjects(emu, count, p_handles, wait_all, ms), 5)


def close(emu, handle: int) -> bool:
    """CloseHandle's part for kernel objects. A named object's name goes when its last handle does."""
    obj = objects(emu).get(handle)
    if obj is None:
        return False
    obj["refs"] -= 1
    if obj["refs"] > 0:
        return True
    del objects(emu)[handle]
    named = emu.state.setdefault("kernel_objects", {})
    for key in [k for k, v in named.items() if v == handle]:
        del named[key]
    return True


# ----- event tracing (ADVAPI32) ----------------------------------------------------------------------------------
# A provider registers its control GUIDs; no trace session ever enables it, so its control callback never runs and
# it logs nothing.
_TRACE_REGISTRATION = 0x7E000001


def _register_trace_guids(emu, _callback, _context, _guid, _count, _registrations, _mof_path, _mof_resource, p_handle):
    if p_handle:
        emu.write(p_handle, struct.pack("<Q", _TRACE_REGISTRATION))
    return 0


HANDLERS["RegisterTraceGuidsA"] = (_register_trace_guids, 8)
HANDLERS["RegisterTraceGuidsW"] = (_register_trace_guids, 8)
HANDLERS["UnregisterTraceGuids"] = (lambda emu, low, high: 0, 2)  # the handle is 64 bits, passed as two words
