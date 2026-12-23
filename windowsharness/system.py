"""Stand-ins for Windows' kernel objects (events, mutexes, semaphores and the rest) and the security descriptor
calls. Descriptors are accepted and ignored. Every process sees the same kernel objects, and a named object is new
the first time its name is used (GetLastError then says ERROR_ALREADY_EXISTS for later ones, as Windows does).

Each process has its own handle table, as on Windows: DuplicateHandle's handle "is valid in the context of the target
process" and "refers to the same object as the original handle" (its documentation), and Wine's server/handle.c
keeps a handle_table for each process. objects(emu) is the process's table: handle to object. An object is a dict
shared by every handle to it, in any process; its "refs" counts those handles (and a view keeps its section alive),
and the object, with its name, goes when the count is 0 ("If the reference count is zero, the object is destroyed",
DuplicateHandle's example; Wine's close_handle and release_object). Each Create or Open gives a new handle, even to an
object that exists (Wine's create_named_object and open_object add a handle with alloc_handle).
"""

from __future__ import annotations

import struct
from typing import Tuple

from . import clock, winapi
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
    """This process's handle table: kernel objects by handle, {"kind", "refs", "signalled"/"owner"/"count", ...}."""
    return emu.state.setdefault("kernel_state", {})


def _named(emu) -> dict:
    """The machine's named objects: (kind or "any", upper-case name) to the object."""
    return emu.state.setdefault("kernel_objects", {})


def add_handle(emu, obj: dict) -> int:
    """A new handle to `obj` in this process's table."""
    handle = winapi.new_handle(emu)
    objects(emu)[handle] = obj
    obj["refs"] += 1
    if obj["kind"] == "mutex":
        _share_mutex(emu, obj)
        _point(emu, handle, obj.get("cell", 0))
    return handle


def release(emu, obj: dict) -> None:
    """One reference to `obj` fewer: with none left, the object and its name go."""
    obj["refs"] -= 1
    if obj["refs"] > 0:
        return
    named = _named(emu)
    for key in [k for k, v in named.items() if v is obj]:
        del named[key]


# A mutex's owner and recursion count are in the memory of the process that made it, in a cell of 8 bytes, while no other
# process has a handle to it: a mail store takes and releases one on every call, which the x86 routines (_routines,
# leaf64's) then do without Python. MUTEX_TABLE has a cell's address, or 0, for each handle from FIRST_HANDLE; the first
# cell holds how many have been given out. A mutex past either table's end, or shared, has its state in its object.
MUTEX_TABLE, MUTEX_CELLS, MUTEX_END = 0x7F5E0000, 0x7F5F0000, 0x7F600000
FIRST_HANDLE = 0x5000  # winapi.new_handle's first


def map_mutexes(emu) -> None:
    emu.map_memory(MUTEX_TABLE, MUTEX_END - MUTEX_TABLE)
    emu.region_ends[MUTEX_TABLE] = lambda: MUTEX_CELLS + 8 * (_word(emu, MUTEX_CELLS) + 1)


def _word(emu, address: int) -> int:
    return int.from_bytes(emu.uc.read_bytes(address, 4), "little")


def _point(emu, handle: int, cell: int) -> None:
    at = MUTEX_TABLE + handle - FIRST_HANDLE
    if MUTEX_TABLE <= at < MUTEX_CELLS:
        emu.uc.mem_write(at, struct.pack("<I", cell))


def _share_mutex(emu, obj: dict) -> None:
    """Before this process gets a handle to a mutex: give a new one a cell, or take another process's out of its."""
    from . import processes

    here = processes.process_id(emu)
    if "home" not in obj:
        obj["home"], used = here, _word(emu, MUTEX_CELLS) + 1
        if MUTEX_CELLS + 8 * used < MUTEX_END:
            emu.uc.mem_write(MUTEX_CELLS, struct.pack("<I", used))
            obj["cell"] = MUTEX_CELLS + 8 * used
            _hold(emu, obj, obj["owner"], obj["recursion"])
    elif obj["home"] != here and "cell" in obj:
        home = processes.processes(emu).get(obj["home"])
        obj["owner"], obj["recursion"] = 0, 0  # a process that has ended holds nothing
        if home is not None:
            obj["owner"], obj["recursion"] = _held(home, obj)
            for handle in [handle for handle, other in objects(home).items() if other is obj]:
                _point(home, handle, 0)
        del obj["cell"]


def _held(emu, obj: dict) -> Tuple[int, int]:
    """The mutex's owner (0 for none) and recursion count."""
    if "cell" in obj:
        return struct.unpack("<II", emu.uc.read_bytes(obj["cell"], 8))
    return obj["owner"], obj["recursion"]


def _hold(emu, obj: dict, owner: int, recursion: int) -> None:
    obj["owner"], obj["recursion"] = owner, recursion
    if "cell" in obj:
        emu.uc.mem_write(obj["cell"], struct.pack("<II", owner, recursion))


def _create(emu, kind: str, name: int, wide: bool = False, **state) -> int:
    named = _named(emu)
    text = (_wtext(emu, name) if wide else emu.cstr(name).decode("cp1252")).upper() if name else None
    if text is not None and ("any", text) in named:
        obj = named[("any", text)]
        if obj["kind"] != kind:
            emu.last_error = ERROR_INVALID_HANDLE
            return 0
        handle = add_handle(emu, obj)
        emu.last_error = ERROR_ALREADY_EXISTS
        return handle
    obj = dict(kind=kind, name=text, refs=0, **state)
    handle = add_handle(emu, obj)
    if text is not None:
        named[("any", text)] = obj
        named[(kind, text)] = obj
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
        return _held(emu, obj)[0] in (0, _me(emu))
    if obj["kind"] == "semaphore":
        return obj["count"] > 0
    if obj["kind"] == "timer":
        return obj["signalled"] or (obj["due"] is not None and clock.now(emu) >= obj["due"])
    return obj.get("signalled", False)


def _take(emu, handle: int) -> None:
    obj = objects(emu).get(handle)
    if obj is None:
        return
    if obj["kind"] == "mutex":
        _hold(emu, obj, _me(emu), _held(emu, obj)[1] + 1)
    elif obj["kind"] == "semaphore":
        obj["count"] -= 1
    elif obj["kind"] == "event" and not obj["manual"]:
        obj["signalled"] = False
    elif obj["kind"] == "timer":
        _fire(emu, obj)
        if not obj["manual"]:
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


# Windows Vista's Create...Ex functions take their options as flags, and the access wanted, which every caller here has.
CREATE_MUTEX_INITIAL_OWNER, CREATE_EVENT_MANUAL_RESET, CREATE_EVENT_INITIAL_SET = 1, 1, 2


def _create_mutex_ex(wide: bool):
    def fn(emu, attributes, name, flags, access):
        owned = bool(flags & CREATE_MUTEX_INITIAL_OWNER)
        return _create(emu, "mutex", name, wide, owner=_me(emu) if owned else 0, recursion=1 if owned else 0)
    return fn


def _create_event_ex(wide: bool):
    def fn(emu, attributes, name, flags, access):
        return _create(emu, "event", name, wide, manual=bool(flags & CREATE_EVENT_MANUAL_RESET),
                       signalled=bool(flags & CREATE_EVENT_INITIAL_SET))
    return fn


def _create_semaphore_ex(wide: bool):
    def fn(emu, attributes, initial, maximum, name, flags, access):
        return _create(emu, "semaphore", name, wide, count=initial, maximum=maximum)
    return fn


for _suffix, _wide in (("A", False), ("W", True)):
    HANDLERS[f"CreateMutexEx{_suffix}"] = (_create_mutex_ex(_wide), 4)
    HANDLERS[f"CreateEventEx{_suffix}"] = (_create_event_ex(_wide), 4)
    HANDLERS[f"CreateSemaphoreEx{_suffix}"] = (_create_semaphore_ex(_wide), 6)


def _open_named(kind: str, wide: bool):
    def fn(emu, access, inherit, name):
        text = (_wtext(emu, name) if wide else emu.cstr(name).decode("cp1252")).upper()
        obj = _named(emu).get((kind, text))
        handle = add_handle(emu, obj) if obj is not None else 0
        emu.last_error = 0 if handle else 2  # ERROR_FILE_NOT_FOUND
        return handle
    return fn


for _kind, _name in (("mutex", "Mutex"), ("event", "Event"), ("semaphore", "Semaphore")):
    HANDLERS[f"Open{_name}A"] = (_open_named(_kind, False), 3)
    HANDLERS[f"Open{_name}W"] = (_open_named(_kind, True), 3)


@api("ReleaseMutex", 1)
def ReleaseMutex(emu, handle):
    obj = objects(emu).get(handle)
    owner, recursion = _held(emu, obj) if obj is not None and obj["kind"] == "mutex" else (0, 0)
    if owner != _me(emu):
        emu.last_error = ERROR_NOT_OWNER
        return 0
    _hold(emu, obj, *((owner, recursion - 1) if recursion > 1 else (0, 0)))
    return 1


def _routines() -> dict:
    """x86 routines for WaitForSingleObject on a mutex that is free or the thread's own, and for ReleaseMutex by its
    owner. Everything else goes on to the handlers."""
    from .winapi import JE, JNE, _leaf

    def cell(a):  # ecx = where the mutex's state is
        a("8b442404")("2d", FIRST_HANDLE)  # mov eax, [esp+4]; sub eax, FIRST_HANDLE
        a("3d", MUTEX_CELLS - MUTEX_TABLE).jump("0f83", "python")("a803").jump(JNE, "python")  # cmp; jae; test al, 3
        a("8b88", MUTEX_TABLE)("85c9").jump(JE, "python")  # mov ecx, [eax+MUTEX_TABLE]; test ecx, ecx

    def wait(a):
        cell(a)
        a("8b01")("85c0").jump(JE, "take")  # mov eax, [ecx]: the owner; none
        a("643b0524000000").jump(JNE, "python")  # cmp eax, fs:[0x24]: another thread's
        a.label("take")("64a124000000")("8901")("ff4104")  # mov eax, fs:[0x24]; mov [ecx], eax; inc dword [ecx+4]
        a("31c0").jump("e9", "return")

    def release_mutex(a):
        cell(a)
        a("64a124000000")("3901").jump(JNE, "python")  # mov eax, fs:[0x24]; cmp [ecx], eax: not the owner
        a("ff4904").jump(JNE, "done")("c701", 0)  # dec dword [ecx+4]: still held; mov dword [ecx], 0
        a.label("done")("b8", 1).jump("e9", "return")

    return {"WaitForSingleObject": _leaf(8, wait), "ReleaseMutex": _leaf(4, release_mutex)}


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


@api("WaitForSingleObjectEx", 3)
def WaitForSingleObjectEx(emu, handle, ms, alertable):
    """WaitForSingleObject; with `alertable` an asynchronous procedure call queued to the thread ends the wait too,
    after it runs (WAIT_IO_COMPLETION)."""
    from . import threads

    if handle not in objects(emu) and handle not in emu.handles:
        emu.last_error = ERROR_INVALID_HANDLE
        return WAIT_FAILED
    result = threads.wait_alertable(emu, lambda: signalled(emu, handle), ms, f"handle 0x{handle:X}", bool(alertable))
    if result != "object":
        return WAIT_TIMEOUT if result == "timeout" else threads.WAIT_IO_COMPLETION
    _take(emu, handle)
    return WAIT_OBJECT_0


@api("WaitForSingleObject", 2)
def WaitForSingleObject(emu, handle, ms):
    return WaitForSingleObjectEx(emu, handle, ms, 0)


@api("WaitForMultipleObjectsEx", 5)
def WaitForMultipleObjectsEx(emu, count, p_handles, wait_all, ms, alertable):
    """WaitForMultipleObjects; with `alertable` an asynchronous procedure call queued to the thread ends the wait
    too, after it runs (WAIT_IO_COMPLETION)."""
    from . import threads

    handles = emu.pointers(p_handles, count)

    def ready() -> bool:
        if wait_all:
            return all(signalled(emu, h) for h in handles)
        return any(signalled(emu, h) for h in handles)

    result = threads.wait_alertable(emu, ready, ms, "handles " + ", ".join(f"0x{h:X}" for h in handles),
                                    bool(alertable))
    if result != "object":
        return WAIT_TIMEOUT if result == "timeout" else threads.WAIT_IO_COMPLETION
    if wait_all:
        for h in handles:
            _take(emu, h)
        return WAIT_OBJECT_0
    for k, h in enumerate(handles):
        if signalled(emu, h):
            _take(emu, h)
            return WAIT_OBJECT_0 + k
    return WAIT_FAILED


@api("WaitForMultipleObjects", 4)
def WaitForMultipleObjects(emu, count, p_handles, wait_all, ms):
    return WaitForMultipleObjectsEx(emu, count, p_handles, wait_all, ms, 0)


# ----- waitable timers ----------------------------------------------------------------------------------------------
# A timer is due at a moment on the machine's clock (µs). When it comes, the timer is signalled; a periodic timer is
# then due again a period later. A manual-reset timer stays signalled until it is set again; a synchronization timer
# releases one wait. No completion routine is ever called: the harness queues no asynchronous procedure calls.


def _fire(emu, obj) -> None:
    """Brings a timer up to date with the clock: signalled once its due time has passed, and due again a period on
    if it repeats."""
    if obj["due"] is None or clock.now(emu) < obj["due"]:
        return
    obj["signalled"] = True
    if obj["period"]:
        while obj["due"] <= clock.now(emu):
            obj["due"] += obj["period"]
    else:
        obj["due"] = None


def _create_timer(emu, manual_reset, name, wide):
    return _create(emu, "timer", name, wide, manual=bool(manual_reset), signalled=False, due=None, period=0)


HANDLERS["CreateWaitableTimerA"] = (lambda emu, attributes, manual, name: _create_timer(emu, manual, name, False), 3)
HANDLERS["CreateWaitableTimerW"] = (lambda emu, attributes, manual, name: _create_timer(emu, manual, name, True), 3)


@api("SetWaitableTimer", 6)
def SetWaitableTimer(emu, handle, p_due, period_ms, routine, argument, resume):
    """Due at an absolute FILETIME, or after an interval when the time is negative, in 100 ns units; then every
    `period_ms` if that isn't 0. Setting a timer clears its signal."""
    from .winapi import now_filetime

    obj = objects(emu).get(handle)
    if obj is None or obj["kind"] != "timer":
        emu.last_error = ERROR_INVALID_HANDLE
        return 0
    due = struct.unpack("<q", bytes(emu.uc.mem_read(p_due, 8)))[0]
    offset = -due if due < 0 else max(0, due - now_filetime(emu))
    obj.update(signalled=False, due=clock.now(emu) + offset // 10, period=1000 * period_ms)
    return 1


@api("SetWaitableTimerEx", 7)
def SetWaitableTimerEx(emu, handle, p_due, period_ms, routine, argument, p_wake_context, tolerable_delay):
    """SetWaitableTimer with a REASON_CONTEXT for waking the machine and a delay Windows may add to save power, neither
    of which changes when the harness's timer is due. Windows 7 and later."""
    return SetWaitableTimer(emu, handle, p_due, period_ms, routine, argument, 0)


@api("CancelWaitableTimer", 1)
def CancelWaitableTimer(emu, handle):
    """The timer stops; whether it is signalled doesn't change."""
    obj = objects(emu).get(handle)
    if obj is None or obj["kind"] != "timer":
        emu.last_error = ERROR_INVALID_HANDLE
        return 0
    obj["due"] = None
    return 1


def _timers_due(emu):
    dues = [obj["due"] for obj in objects(emu).values() if obj["kind"] == "timer" and obj["due"] is not None]
    return min(dues) if dues else None


clock.DUE_SOURCES.append(_timers_due)


# ----- I/O completion ports ----------------------------------------------------------------------------------------
# A port is a kernel object holding a queue of completion packets: (bytes transferred, completion key, OVERLAPPED).
# No file I/O on the machine completes asynchronously, so packets come only from PostQueuedCompletionStatus.
INVALID_HANDLE_VALUE = 0xFFFFFFFF


@api("CreateIoCompletionPort", 4)
def CreateIoCompletionPort(emu, file, existing, key, threads):
    """A new port when `file` is INVALID_HANDLE_VALUE, or `existing` with the file associated with it."""
    if file == INVALID_HANDLE_VALUE:
        if existing:
            emu.last_error = 87  # ERROR_INVALID_PARAMETER
            return 0
        return _create(emu, "completion port", 0, packets=[])
    port = existing or _create(emu, "completion port", 0, packets=[])
    obj = objects(emu).get(port)
    if obj is None or obj["kind"] != "completion port":
        emu.last_error = ERROR_INVALID_HANDLE
        return 0
    obj.setdefault("files", {})[file] = key
    return port


@api("PostQueuedCompletionStatus", 4)
def PostQueuedCompletionStatus(emu, port, transferred, key, overlapped):
    obj = objects(emu).get(port)
    if obj is None or obj["kind"] != "completion port":
        emu.last_error = ERROR_INVALID_HANDLE
        return 0
    obj["packets"].append((transferred, key, overlapped))
    return 1


@api("GetQueuedCompletionStatus", 5)
def GetQueuedCompletionStatus(emu, port, p_transferred, p_key, p_overlapped, ms):
    """The first packet on the port, waiting for one for up to `ms`. On a timeout the OVERLAPPED pointer is NULL and
    the last error WAIT_TIMEOUT. When a packet is there already, the other threads get a turn first: a thread pool's
    task that queues itself again (Office's does) would otherwise keep them from running."""
    from . import threads

    obj = objects(emu).get(port)
    if obj is None or obj["kind"] != "completion port":
        emu.last_error = ERROR_INVALID_HANDLE
        return 0
    if obj["packets"]:
        threads.yield_turn(emu)
    if not threads.wait(emu, lambda: bool(obj["packets"]), ms, f"completion port 0x{port:X}"):
        emu.put_ptr(p_overlapped, 0)
        emu.last_error = WAIT_TIMEOUT
        return 0
    transferred, key, overlapped = obj["packets"].pop(0)
    emu.put_u32(p_transferred, transferred)
    emu.put_ptr(p_key, key)
    emu.put_ptr(p_overlapped, overlapped)
    return 1


def close(emu, handle: int) -> bool:
    """CloseHandle's part for kernel objects: the handle goes from this process's table at once, and the object
    when nothing else refers to it (release)."""
    obj = objects(emu).pop(handle, None)
    if obj is None:
        return False
    if obj["kind"] == "mutex":
        _point(emu, handle, 0)
    release(emu, obj)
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
