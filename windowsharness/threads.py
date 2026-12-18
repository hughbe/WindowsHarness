"""Threads, run one at a time on the one emulated CPU.

A thread runs until it ends or waits for something that is not ready. Then it is suspended where it waits, and
the thread that let it run carries on. Threads get to run whenever the running thread would wait: in
WaitForSingleObject and its kin, Sleep, an empty message queue, a critical section another thread holds. A new
thread first runs at the next of these, as a new thread on a busy single-processor machine would.

A suspended thread is stopped at the stub it called, with its registers as they were. When it is resumed the
stub runs again and checks once more whether what it waits for is ready. A wait with a timeout that is still not
ready when the thread is resumed times out: each pass of the scheduler counts as the time running out
[Inferred]. A thread can only be suspended at its own top level, not while a stub has called back into the
program for it (a window procedure, say). A wait there that can never end is a deadlock, as it would be for the
first thread.

Each thread has its own stack, exception chain (the TEB is swapped), thread-local storage and last error."""

from __future__ import annotations

from dataclasses import dataclass
from typing import Callable, List, Optional

from . import clock
from .emu import MAIN_THREAD_ID, PAGE, TEB_BASE, THREAD_EXIT_TOP, EmuError, Suspend
from .winapi import HANDLERS, api

STILL_ACTIVE = 259
CREATE_SUSPENDED = 0x4
DEFAULT_STACK = 0x40000
SLICE = 50_000_000  # instructions a thread may run before the others get a turn
MAX_THREADS = 120


@dataclass
class Thread:
    id: int
    handle: int
    start: int = 0
    param: int = 0
    state: str = "ready"  # ready, running, waiting, done
    context: object = None  # the saved CPU state of a suspended thread, or None before it starts
    teb: bytes = b""
    exit_code: int = STILL_ACTIVE
    suspend_count: int = 0
    priority: int = 0
    stack: int = 0
    stack_size: int = 0
    exit_address: int = 0
    base_depth: int = 0  # emu.depth while it runs at its own top level
    retried: bool = False  # resumed to look at its wait again
    deadline: Optional[int] = None  # when its sleep or timed wait ends (clock µs), while it waits
    probe: Optional[Callable[[], bool]] = None  # whether what it waits for is ready, without taking it
    cdecl: bool = False
    emu: object = None


def _state(emu) -> dict:
    st = emu.__dict__.get("_threads")
    if st is None:
        main = Thread(MAIN_THREAD_ID, 0xFFFFFFFE, state="running", emu=emu)
        st = emu._threads = {"threads": {MAIN_THREAD_ID: main}, "current": MAIN_THREAD_ID, "count": 0}
    return st


def current(emu) -> Thread:
    st = _state(emu)
    return st["threads"][st["current"]]


def current_id(emu) -> int:
    return _state(emu)["current"]


def all_threads(emu) -> List[Thread]:
    return list(_state(emu)["threads"].values())


def by_handle(emu, handle: int) -> Optional[Thread]:
    if handle == 0xFFFFFFFE:  # GetCurrentThread's pseudo handle
        return current(emu)
    for t in _state(emu)["threads"].values():
        if t.handle == handle:
            return t
    return None


# ----- switching -----------------------------------------------------------------------------------------------


def _save(emu, t: Thread) -> None:
    """The thread's TEB, which holds its last error and its TLS values too, as Windows NT keeps them."""
    t.teb = bytes(emu.read(TEB_BASE, PAGE))


def _load(emu, t: Thread) -> None:
    if t.teb:
        emu.write(TEB_BASE, t.teb)
    _state(emu)["current"] = t.id


def clear_tls(emu, index: int) -> None:
    """TLS slot `index` set to 0 in every thread's TEB: the running thread's, and the saved TEBs of the others (as
    TlsAlloc and TlsFree do)."""
    import struct

    from .emu import TEB_TLS_SLOTS

    offset = TEB_TLS_SLOTS + 4 * index
    emu.put_u32(TEB_BASE + offset, 0)
    st = emu.__dict__.get("_threads")
    for tid, other in (st["threads"].items() if st else ()):
        if tid != st["current"] and other.teb:
            teb = bytearray(other.teb)
            struct.pack_into("<I", teb, offset, 0)
            other.teb = bytes(teb)


def _runnable(t: Thread, me: Thread) -> bool:
    if t is me or t.suspend_count or t.state not in ("ready", "waiting"):
        return False
    if t.state == "ready" or t.probe is None:
        return True
    return _probe(t) or (t.deadline is not None and clock.now(t.emu) >= t.deadline)


def _probe(t: Thread) -> bool:
    """Ask a waiting thread's probe as that thread: what it waits for may be its own (its message queue)."""
    st = _state(t.emu)
    saved, st["current"] = st["current"], t.id
    try:
        return bool(t.probe())
    finally:
        st["current"] = saved


def run_thread(emu, t: Thread) -> None:
    """Run `t` until it ends, waits, or uses up its slice; then come back to the thread that was running."""
    import struct

    me = current(emu)
    saved = emu.uc.context_save()
    error, in_stub, depth = emu._error, emu.in_stub, emu.depth
    _save(emu, me)
    me.state = "running-other" if me.state == "running" else me.state
    _load(emu, t)
    t.state = "running"
    # A thread's code runs as a call does, so a call it makes back into the program (a window procedure from
    # DispatchMessage, say) is nested in it and keeps its registers: in another process, or from the driver, no
    # call is running yet.
    emu.depth = max(depth, 1)
    t.base_depth = emu.depth
    from unicorn.x86_const import UC_X86_REG_EAX, UC_X86_REG_EBP, UC_X86_REG_ESP, UC_X86_REG_EIP

    if t.context is None:
        esp = t.stack + t.stack_size - 0x10
        frame = struct.pack("<II", t.exit_address, t.param)
        esp -= len(frame)
        emu.write(esp, frame)
        emu.uc.reg_write(UC_X86_REG_ESP, esp)
        emu.uc.reg_write(UC_X86_REG_EBP, 0)
        thread_attach(emu)
        start = t.start
    else:
        emu.uc.context_restore(t.context)
        start = emu.uc.reg_read(UC_X86_REG_EIP)
        t.retried = True
        emu.resumed_thread = t  # the stub it stopped at runs again; emu clears `retried` once it returns
    emu._error = None
    emu.in_stub = None
    emu.run(start, t.exit_address, SLICE)
    failure = emu._error
    eip = emu.uc.reg_read(UC_X86_REG_EIP)
    if failure is not None and failure.kind == "thread-exit":
        failure = None
    elif failure is None and eip == t.exit_address and t.state == "running":
        t.exit_code = emu.uc.reg_read(UC_X86_REG_EAX)
        t.state = "done"
    if t.state == "running":
        if failure is not None:
            t.state = "done"
        else:
            t.context = emu.uc.context_save()  # waiting at a stub, or out of its slice
            t.state = "waiting" if emu._yielded else "ready"
    t.retried = False
    emu.resumed_thread = None
    if t.state == "done":
        _finished(emu, t)
    _save(emu, t)
    _load(emu, me)
    me.state = "running" if me.state == "running-other" else me.state
    emu.uc.context_restore(saved)
    emu._error, emu.in_stub, emu.depth = error, in_stub, depth
    emu._yielded = False
    emu.stop_leaked = True
    if failure is not None:
        emu.events.append(("ThreadFailed", t.id, failure.kind, str(failure)))
        raise failure  # an unhandled exception in any thread ends the process, as in Windows


DLL_THREAD_ATTACH = 2


def thread_attach(emu) -> None:
    """As a new thread starts, Windows calls each loaded DLL's entry point on it with DLL_THREAD_ATTACH (in the
    order the DLLs were loaded here), except a DLL that called DisableThreadLibraryCalls. A DLL keeps its
    per-thread data there (MSO97.DLL its thread-local storage slot)."""
    skip = emu.__dict__.get("no_thread_calls", set())
    for base, module in list(emu.modules.items()):
        pe = module.pe
        if (base in skip or pe is None or not pe.FILE_HEADER.Characteristics & 0x2000  # IMAGE_FILE_DLL
                or not pe.OPTIONAL_HEADER.AddressOfEntryPoint):
            continue
        emu.call(base + pe.OPTIONAL_HEADER.AddressOfEntryPoint, base, DLL_THREAD_ATTACH, 0)


def _finished(emu, t: Thread) -> None:
    from . import system

    obj = system.objects(emu).get(t.handle)
    if obj is not None:
        obj["signalled"] = True
    emu.events.append(("ThreadExit", t.id, t.exit_code))


def run_others(emu, ready: Optional[Callable[[], bool]] = None, other_processes: bool = True) -> bool:
    """Let every other thread that can run have a turn, until `ready()` holds: this process's, then those of the
    machine's other processes (processes.py). True if any thread ran."""
    from . import processes

    me = current(emu)
    ran = False
    for _ in range(64):  # passes
        progress = False
        for t in list(_state(emu)["threads"].values()):
            if ready is not None and ready():
                return ran
            if _runnable(t, me):
                run_thread(emu, t)
                ran = progress = True
        if other_processes and processes.run_others(emu, ready):
            ran = progress = True
        if not progress or (ready is not None and ready()):
            break
    return ran


def _deadline(emu, ms: int) -> Optional[int]:
    return None if ms == 0xFFFFFFFF else clock.now(emu) + 1000 * ms


def _thread_due(emu) -> Optional[int]:
    due = [t.deadline for t in all_threads(emu) if t.deadline is not None and t.state == "waiting"]
    return min(due) if due else None


clock.DUE_SOURCES.append(_thread_due)


def _suspend_until(emu, me: Thread, ready: Callable[[], bool], timeout_ms: int,
                   probe: Optional[Callable[[], bool]] = None) -> bool:
    """A thread at its own top level: suspend it until `ready()` or its time is up. The stub that called this
    runs again each time the thread is resumed; False when the time is up."""
    if me.retried:
        if ready():
            me.deadline = me.probe = None
            return True
        if me.deadline is not None and clock.now(emu) >= me.deadline:
            me.deadline = me.probe = None
            return False
        raise Suspend()
    if ready():
        return True
    if timeout_ms == 0:
        return False
    me.deadline = _deadline(emu, timeout_ms)
    me.probe = probe or ready
    raise Suspend()


def yield_turn(emu) -> None:
    """A thread other than the first, back in its own message loop: let the others have a turn before it takes
    the next message, as Windows' scheduler would while it works through its queue. A program that polls by
    posting itself a message (MAPI's own threads do) then lets a waiting thread see what it waits for. The stub
    that calls this runs again when the thread is resumed, and then goes on."""
    me = current(emu)
    if me.id == MAIN_THREAD_ID or emu.depth != me.base_depth or me.retried:
        return
    me.probe = lambda: True
    raise Suspend()


def _pass_time(emu, ready: Callable[[], bool], until_us: Optional[int]) -> bool:
    """The first thread waits: the others run, and the clock moves on to whatever is due next, until `ready()`
    or `until_us` (None: for as long as the driver allows)."""
    for _ in range(100_000):
        run_others(emu, ready)
        if ready():
            return True
        if until_us is not None and clock.now(emu) >= until_us:
            return False
        if not clock.jump(emu, until_us):
            return False
        from . import user32

        user32.post_due_timers(emu)
        if ready():
            return True
    raise EmuError("busy", "the program never settles", emu.u32(emu.reg("esp")))


def wait(emu, ready: Callable[[], bool], timeout_ms: int, what: str,
         probe: Optional[Callable[[], bool]] = None) -> bool:
    """Wait as Windows does for `ready()`: True when it holds, False when the wait times out. While it doesn't
    hold the other threads run and time passes. A thread at its own top level is suspended until it is resumed;
    a wait no thread could ever end is a deadlock."""
    me = current(emu)
    if me.id != MAIN_THREAD_ID and emu.depth == me.base_depth:
        return _suspend_until(emu, me, ready, timeout_ms, probe)
    if ready():
        return True
    if timeout_ms == 0:
        run_others(emu, ready)
        return ready()
    if _pass_time(emu, ready, _deadline(emu, timeout_ms)):
        return True
    if timeout_ms != 0xFFFFFFFF:
        return False
    raise EmuError("deadlock", f"thread 0x{me.id:X} waits forever on {what}", emu.u32(emu.reg("esp")))


def until(emu, ready: Callable[[], bool]) -> bool:
    """For a wait on input, which only the user (or a timer) can end: the other threads run and time passes as
    far as the driver allows; a thread at its own top level is suspended until it is resumed. False when it is
    still not ready, which for the first thread means the program is idle."""
    me = current(emu)
    if me.id != MAIN_THREAD_ID and emu.depth == me.base_depth:
        return _suspend_until(emu, me, ready, 0xFFFFFFFF)
    if ready():
        return True
    return _pass_time(emu, ready, None)


def run_all(emu) -> None:
    """For a driver: let every thread run until none can."""
    run_others(emu)


# ----- creating and ending threads -------------------------------------------------------------------------------


def create(emu, start: int, param: int, flags: int, stack_size: int = 0, cdecl: bool = False) -> Thread:
    from . import system

    st = _state(emu)
    st["count"] += 1
    if st["count"] > MAX_THREADS:
        raise EmuError("threads", "too many threads", start)
    tid = emu.__dict__.get("thread_id_base", MAIN_THREAD_ID) + 4 * st["count"]
    handle = system._create(emu, "thread", 0, signalled=False)
    size = min(max(stack_size or DEFAULT_STACK, 0x10000), 0x100000)
    stack = emu.alloc(size)
    t = Thread(tid, handle, start, param, stack=stack, stack_size=size,
               exit_address=THREAD_EXIT_TOP - 4 * st["count"], cdecl=cdecl,
               suspend_count=1 if flags & CREATE_SUSPENDED else 0, emu=emu)
    # The new thread's TEB: no exception frame yet, its own stack, no last error and every TLS value 0.
    import struct

    teb = bytearray(emu.read(TEB_BASE, PAGE))
    struct.pack_into("<III", teb, 0, 0xFFFFFFFF, stack + size, stack)
    struct.pack_into("<I", teb, 0x24, tid)  # ClientId.UniqueThread
    from .emu import TEB_LAST_ERROR, TEB_TLS_SLOTS, TLS_MINIMUM_AVAILABLE

    struct.pack_into("<I", teb, TEB_LAST_ERROR, 0)
    teb[TEB_TLS_SLOTS:TEB_TLS_SLOTS + 4 * TLS_MINIMUM_AVAILABLE] = bytes(4 * TLS_MINIMUM_AVAILABLE)  # every value 0
    t.teb = bytes(teb)
    st["threads"][tid] = t
    emu.route_fast()  # x86 routines run outside a counted slice's instruction count: Python handlers from now on
    emu.events.append(("CreateThread", tid, hex(start), hex(param)))
    return t


@api("OpenThread", 3)
def OpenThread(emu, access, inherit, tid):
    """A handle to the thread with this ID: the one it was made with, with one more reference, as DuplicateHandle
    gives. When that handle is closed, or for the main thread, a new one, signalled once the thread has ended.
    Windows 2000 and later."""
    from . import system

    t = _state(emu)["threads"].get(tid)
    if t is None:
        emu.last_error = 87  # ERROR_INVALID_PARAMETER
        return 0
    if t.handle == 0xFFFFFFFE or t.handle not in system.objects(emu):
        t.handle = system._create(emu, "thread", 0, signalled=t.state == "done")
    else:
        system.objects(emu)[t.handle]["refs"] += 1
    return t.handle


@api("CreateThread", 6)
def CreateThread(emu, attributes, stack_size, start, param, flags, p_id):
    t = create(emu, start, param, flags, stack_size)
    if p_id:
        emu.put_u32(p_id, t.id)
    return t.handle


def _beginthreadex(emu, argp):
    security, stack, start, arg, flags, p_id = (emu.u32(argp + 4 * i) for i in range(6))
    t = create(emu, start, arg, flags, stack)
    if p_id:
        emu.put_u32(p_id, t.id)
    return t.handle


def _beginthread(emu, argp):
    start, stack, arg = (emu.u32(argp + 4 * i) for i in range(3))
    return create(emu, start, arg, 0, stack, cdecl=True).handle


def _end_thread(emu, code: int) -> None:
    t = current(emu)
    if t.id == MAIN_THREAD_ID:
        raise EmuError("exit", f"the first thread ended with {code}", 0)
    t.exit_code, t.state = code, "done"
    raise EmuError("thread-exit", f"thread 0x{t.id:X} ended with {code}", 0)


@api("ExitThread", 1)
def ExitThread(emu, code):
    _end_thread(emu, code)


@api("GetExitCodeThread", 2)
def GetExitCodeThread(emu, handle, p_code):
    t = by_handle(emu, handle)
    if t is None:
        emu.last_error = 6
        return 0
    emu.put_u32(p_code, t.exit_code)
    return 1


@api("TerminateThread", 2)
def TerminateThread(emu, handle, code):
    t = by_handle(emu, handle)
    if t is None:
        emu.last_error = 6
        return 0
    if t is current(emu):
        _end_thread(emu, code)
    if t.state != "done":
        t.exit_code, t.state = code, "done"
        _finished(emu, t)
    return 1


@api("ResumeThread", 1)
def ResumeThread(emu, handle):
    t = by_handle(emu, handle)
    if t is None:
        emu.last_error = 6
        return 0xFFFFFFFF
    previous = t.suspend_count
    t.suspend_count = max(0, t.suspend_count - 1)
    return previous


@api("SuspendThread", 1)
def SuspendThread(emu, handle):
    t = by_handle(emu, handle)
    if t is None:
        emu.last_error = 6
        return 0xFFFFFFFF
    previous = t.suspend_count
    if t is current(emu) and t.retried:
        return t.suspend_count  # resumed after suspending itself: the call returns now
    t.suspend_count += 1
    if t is current(emu) and t.id != MAIN_THREAD_ID and emu.depth == t.base_depth:
        raise Suspend()
    return previous


@api("GetThreadPriority", 1)
def GetThreadPriority(emu, handle):
    t = by_handle(emu, handle)
    return t.priority & 0xFFFFFFFF if t else 0x7FFFFFFF  # THREAD_PRIORITY_ERROR_RETURN


@api("SetThreadPriority", 2)
def SetThreadPriority(emu, handle, priority):
    t = by_handle(emu, handle)
    if t is None:
        return 0
    t.priority = priority - (1 << 32) if priority & 0x80000000 else priority
    return 1


@api("GetCurrentThreadId", 0)
def GetCurrentThreadId(emu):
    return current_id(emu)


@api("Sleep", 1)
def Sleep(emu, ms):
    """Time passes, and the other threads have their turn. Sleep(0) only gives up the rest of the time slice."""
    me = current(emu)
    if me.id != MAIN_THREAD_ID and emu.depth == me.base_depth:
        if not me.retried:
            me.deadline, me.probe = clock.now(emu) + 1000 * ms, (lambda: False)
            raise Suspend()
        if clock.now(emu) < (me.deadline or 0):
            raise Suspend()
        me.deadline = me.probe = None
        return 0
    if ms == 0:
        run_others(emu)
    else:
        _pass_time(emu, lambda: False, clock.now(emu) + 1000 * ms)
    return 0


HANDLERS["SleepEx"] = (lambda emu, ms, alertable: Sleep(emu, ms), 2)


# ----- critical sections -------------------------------------------------------------------------------------------
# CRITICAL_SECTION: DebugInfo, LockCount, RecursionCount, OwningThread, LockSemaphore, SpinCount. The owner and the
# count are kept in it, as Windows keeps them; LockCount is -1 when the section is free.


@api("InitializeCriticalSection", 1)
def InitializeCriticalSection(emu, p):
    import struct

    emu.write(p, struct.pack("<IiIIII", 0, -1, 0, 0, 0, 0))
    return 0


@api("InitializeCriticalSectionAndSpinCount", 2)
def InitializeCriticalSectionAndSpinCount(emu, p, spin_count):
    """InitializeCriticalSection: with one processor, a critical section never spins. TRUE."""
    InitializeCriticalSection(emu, p)
    return 1


HANDLERS["SetCriticalSectionSpinCount"] = (lambda emu, p, spin_count: 0, 2)  # the previous count


@api("DeleteCriticalSection", 1)
def DeleteCriticalSection(emu, p):
    return 0


def _try_enter(emu, p) -> bool:
    import struct

    lock, recursion, owner = struct.unpack("<iII", emu.read(p + 4, 12))
    me = current_id(emu)
    if owner in (0, me) or recursion == 0:
        emu.write(p + 4, struct.pack("<iII", lock + 1, recursion + 1, me))
        return True
    return False


def _free_for(emu, p, thread_id: int) -> bool:
    import struct

    lock, recursion, owner = struct.unpack("<iII", emu.read(p + 4, 12))
    return owner in (0, thread_id) or recursion == 0


@api("EnterCriticalSection", 1)
def EnterCriticalSection(emu, p):
    thread = current(emu)
    if (thread.id == MAIN_THREAD_ID or emu.depth != thread.base_depth) and _try_enter(emu, p):
        return 0  # free, as wait() would find it first
    me = thread.id
    wait(emu, lambda: _try_enter(emu, p), 0xFFFFFFFF, f"the critical section at 0x{p:X}",
         probe=lambda: _free_for(emu, p, me))
    return 0


@api("TryEnterCriticalSection", 1)
def TryEnterCriticalSection(emu, p):
    return 1 if _try_enter(emu, p) else 0


@api("LeaveCriticalSection", 1)
def LeaveCriticalSection(emu, p):
    import struct

    lock, recursion, owner = struct.unpack("<iII", emu.read(p + 4, 12))
    if owner != current_id(emu) or recursion == 0:
        return 0  # not the owner: Windows leaves the section as it is
    recursion -= 1
    emu.write(p + 4, struct.pack("<iII", lock - 1, recursion, owner if recursion else 0))
    return 0


def _routines() -> dict:
    """x86 routines for EnterCriticalSection and LeaveCriticalSection, which every allocation in MSVCRT and MAPI
    makes: a section that is free, or already the caller's, is entered as _try_enter enters it, and left as
    LeaveCriticalSection leaves it, with the thread's ID read from its TEB (+0x24). A section another thread holds
    goes on to the Python handler, which waits."""
    from .winapi import JE, JNE, _leaf

    def enter(a):
        a("8b4c2404")("85c9").jump(JE, "python")  # mov ecx, [esp+4]: the section
        a("8b410c")("85c0").jump(JE, "take")  # mov eax, [ecx+12]: OwningThread; none
        a("643b0524000000").jump(JE, "take")  # cmp eax, fs:[0x24]: the caller's own
        a("83790800").jump(JNE, "python")  # cmp dword [ecx+8], 0: RecursionCount; held by another
        a.label("take")("ff4104")("ff4108")  # inc dword [ecx+4]: LockCount; inc dword [ecx+8]
        a("64a124000000")("89410c")  # mov eax, fs:[0x24]; mov [ecx+12], eax
        a("31c0").jump("e9", "return")

    def leave(a):
        a("8b4c2404")("85c9").jump(JE, "python")  # mov ecx, [esp+4]
        a("64a124000000")("39410c").jump(JNE, "done")  # mov eax, fs:[0x24]; cmp [ecx+12], eax: not the owner
        a("83790800").jump(JE, "done")  # cmp dword [ecx+8], 0: not entered
        a("ff4904")("ff4908").jump(JNE, "done")  # dec dword [ecx+4]; dec dword [ecx+8]: still entered
        a("c7410c", 0)  # mov dword [ecx+12], 0: free
        a.label("done")("31c0").jump("e9", "return")

    return {"EnterCriticalSection": _leaf(4, enter), "LeaveCriticalSection": _leaf(4, leave)}


HANDLERS["_beginthreadex"] = (_beginthreadex, None)
HANDLERS["_beginthread"] = (_beginthread, None)
HANDLERS["_endthreadex"] = (lambda emu, argp: _end_thread(emu, emu.u32(argp)), None)
HANDLERS["_endthread"] = (lambda emu, argp: _end_thread(emu, 0), None)
