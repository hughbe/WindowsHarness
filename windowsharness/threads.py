"""Threads, run one at a time on the one emulated CPU.

A thread runs until it ends or waits for something that is not ready; then the other threads that are ready run
("When a running thread needs to wait, it relinquishes the remainder of its time slice", and a thread waiting for
an object or input is not ready: Microsoft, "Context Switches"). Threads get to run whenever the running thread
would wait: in WaitForSingleObject and its kin, Sleep, an empty message queue, a critical section another thread
holds. A new thread first runs at the next of these, as a new thread on a busy single-processor machine would.

The first process's first thread runs on the driver's host stack, and it is the one that hands out the processor:
whenever it waits, the other ready threads of every process run in turn (run_others), and when none is ready the
machine's clock moves on to the next thing due (clock.py). Every other thread's run is made on a worker (Worker): a
host thread with a Unicorn engine of its own, which shares the process's memory and hooks (emu.EngineSet). When such
a thread waits it gives the processor back to the first thread:
- at its own top level, its run stops at the stub it called, with its registers saved, and the worker is free again.
  When it is resumed (on any free worker) the stub runs again and checks once more whether what it waits for is
  ready; a timed wait that is still not ready when its time is up times out;
- inside a callback (a window procedure, a hook, a dialog's message loop), it parks: the worker keeps the thread's
  Python frames and open runs, and the thread goes on from there when it is resumed.
Which ready thread runs first is not defined by Windows for threads of the same priority (it keeps a queue per
priority and puts a thread that is still ready at the end of it). The harness has no priorities; it takes the ready
threads in passes, this process's in the order they were made and then the other processes' (processes.py), so that
runs repeat.

Each thread has its own stack, exception chain (the TEB is swapped), thread-local storage and last error."""

from __future__ import annotations

import os
import threading
import weakref
from dataclasses import dataclass, field
from typing import Callable, Dict, List, Optional

from . import clock
from .emu import MAIN_THREAD_ID, PAGE, RUN_STATE, TEB_BASE, THREAD_EXIT_TOP, EmuError, Suspend
from .winapi import HANDLERS, api

STILL_ACTIVE = 259
CREATE_SUSPENDED = 0x4
DEFAULT_STACK = 0x40000
SLICE = 50_000_000  # instructions a thread may run before the others get a turn
MAX_THREADS = 120  # at once: each has its own return address below THREAD_EXIT_TOP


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
    slot: int = 0  # which of the MAX_THREADS return addresses it ends at
    base_depth: int = 0  # emu.depth while it runs at its own top level
    retried: bool = False  # resumed to look at its wait again
    at_stub: bool = False  # stopped at a stub that waits, and not because its slice ran out
    deadline: Optional[int] = None  # when its sleep or timed wait ends (clock µs), while it waits
    probe: Optional[Callable[[], bool]] = None  # whether what it waits for is ready, without taking it
    cdecl: bool = False
    emu: object = None
    worker: object = None  # the Worker running it, while a run of it is open
    parked: bool = False  # waiting inside a callback, its run open on its worker
    ending: bool = False  # to be ended where it is parked (end_parked)
    failure: object = None  # what ended its last run, for run_thread
    asleep: Optional[dict] = None  # its sleep on a condition variable (_sleep_on)
    apcs: List[tuple] = field(default_factory=list)  # (routine, argument) queued by QueueUserAPC, in order
    obj: Optional[dict] = None  # its kernel object (system.objects), which every handle to it refers to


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
    """This process's thread that a handle in its table refers to."""
    from . import system

    if handle == 0xFFFFFFFE:  # GetCurrentThread's pseudo handle
        return current(emu)
    obj = system.objects(emu).get(handle)
    if obj is None:
        return None
    for t in _state(emu)["threads"].values():
        if t.obj is obj:
            return t
    return None


def thread_object(t: Thread) -> dict:
    """The thread's kernel object, made the first time a handle to it is asked for (the main thread's)."""
    if t.obj is None:
        t.obj = dict(kind="thread", name=None, refs=0, signalled=t.state == "done")
    return t.obj


# ----- switching -----------------------------------------------------------------------------------------------


def _save(emu, t: Thread) -> None:
    """The thread's TEB, which holds its last error and its TLS values too, as Windows NT keeps them."""
    t.teb = bytes(emu.read(TEB_BASE, PAGE * emu.arch.teb_pages))


def _load(emu, t: Thread) -> None:
    if t.teb:
        emu.write(TEB_BASE, t.teb)
    _state(emu)["current"] = t.id


def clear_tls(emu, index: int) -> None:
    """TLS slot `index` set to 0 in every thread's TEB: the running thread's, and the saved TEBs of the others (as
    TlsAlloc and TlsFree do)."""
    offset = emu.arch.tls_slots + emu.pointer_size * index
    emu.put_ptr(TEB_BASE + offset, 0)
    st = emu.__dict__.get("_threads")
    for tid, other in (st["threads"].items() if st else ()):
        if tid != st["current"] and other.teb:
            teb = bytearray(other.teb)
            teb[offset:offset + emu.pointer_size] = bytes(emu.pointer_size)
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


# ----- workers -----------------------------------------------------------------------------------------------------


class _Mailbox:
    """What a worker's host thread shares with the threads that hand it control: two locks, so that exactly one host
    thread runs at a time, and the job to run. It holds nothing else, so an idle worker keeps no emulator alive."""

    __slots__ = ("go", "back", "job", "ident")


def _host_loop(box: _Mailbox) -> None:
    box.ident = threading.get_ident()
    while True:
        box.go.acquire()
        job, box.job = box.job, None
        if job is None:
            return
        job()
        job = None
        box.back.release()


def _retire(box: _Mailbox) -> None:
    box.job = None
    box.go.release()


class Worker:
    """A host thread with a Unicorn engine of its own (Emulator.worker_engine), which makes the runs of a process's
    threads other than the first. A thread's run takes a free worker, and gives it back when the run ends; a thread
    parked inside a callback keeps its worker until then. The host thread ends with the worker."""

    checkpoint_opaque = True

    def __init__(self, emu) -> None:
        self.uc, self.counter = emu.worker_engine()
        self.lost = False  # its thread was parked when the process was forked (_after_fork_in_child)
        self._start_host()
        _WORKERS.add(self)

    def _start_host(self) -> None:
        box = self.box = _Mailbox()
        box.go, box.back, box.job, box.ident = threading.Lock(), threading.Lock(), None, None
        box.go.acquire()
        box.back.acquire()
        host = threading.Thread(target=_host_loop, args=(box,), name="emulated thread", daemon=True)
        host.start()
        while box.ident is None:  # set at once by the new host thread
            threading.Event().wait(0.0001)
        weakref.finalize(self, _retire, box)


_WORKERS: "weakref.WeakSet[Worker]" = weakref.WeakSet()


def _after_fork_in_child() -> None:
    """os.fork copies only the host thread that calls it, so a forked child has none of the workers' host threads.
    Each idle worker gets a new one. A thread parked inside a callback keeps its frames on its worker's host thread,
    so it can't go on in the child: its worker is marked lost, and resuming the thread fails (run_thread)."""
    held = {id(t.worker) for t in _PARKED.values() if t.worker is not None}
    for worker in list(_WORKERS):
        if id(worker) in held:
            worker.lost = True
        else:
            worker._start_host()


os.register_at_fork(after_in_child=_after_fork_in_child)


def _hand_over(emu, box: _Mailbox) -> None:
    """Give control to a worker's host thread, and wait until it gives it back. A signal's handler can raise an
    exception that ends the wait (KeyboardInterrupt, say). The worker is stopped before the exception goes on: a
    script it ends closes the engines as Python exits, and closing one that is running crashes the host process."""
    box.go.release()
    try:
        box.back.acquire()
    except BaseException:
        _stop_running(emu, box)
        raise


def _stop_running(emu, box: _Mailbox) -> None:
    """Stop whatever the machine's threads are running, and wait until the worker gives control back. Its run ends with
    EmuError("interrupted"), as do the runs nested in it, on other workers or in other processes."""
    from . import processes

    emulators = list(processes.processes(emu).values())
    for each in emulators:
        each.interrupted = True
    back = False
    while not back:
        try:
            for each in emulators:
                for uc in each.engine_set.engines:
                    uc.emu_stop()
            back = box.back.acquire(timeout=0.01)  # again if it was between two runs, where a stop does nothing
        except BaseException:  # another signal: the worker still has to stop first
            pass
    for each in emulators:
        each.interrupted = False


_PARKED: Dict[int, Thread] = {}  # threads parked inside a callback, in every emulator, by id() (end_parked)


def _parks(me: Thread) -> bool:
    """Whether `me` runs on a worker on this host thread, so it can park there."""
    worker = me.worker
    return worker is not None and worker.box.ident == threading.get_ident()


def _park(emu, me: Thread) -> None:
    """`me`, a thread other than the first that waits inside a callback, gives the processor back to the thread
    that let it run, and goes on here when it is resumed (run_thread). Its probe and deadline say when it is ready."""
    if me.ending:
        raise EmuError("thread-exit", f"thread 0x{me.id:X} ended where it waited", 0)
    mine = emu.run_state()
    me.state = "waiting"
    me.parked = True
    _PARKED[id(me)] = me
    box = me.worker.box
    box.back.release()
    box.go.acquire()
    _PARKED.pop(id(me), None)
    me.parked = False
    emu.set_run_state(mine)
    if me.ending:
        raise EmuError("thread-exit", f"thread 0x{me.id:X} ended where it waited", 0)


def _park_until(emu, me: Thread, ready: Callable[[], bool], timeout_ms: int,
                probe: Optional[Callable[[], bool]] = None) -> bool:
    """A thread inside a callback waits until `ready()` or its time is up (False). The other threads that can run
    have their turn first, from inside the wait (Windows leaves the order to its scheduler); if that doesn't end the
    wait, the thread parks until it does."""
    if ready():
        return True
    run_others(emu, ready)
    if ready():
        return True
    me.deadline = _deadline(emu, timeout_ms)
    try:
        while True:
            me.probe = probe or ready
            _park(emu, me)
            if ready():
                return True
            if me.deadline is not None and clock.now(emu) >= me.deadline:
                return False
    finally:
        me.deadline = me.probe = None


def parked(emu) -> List[Thread]:
    """The threads of this process parked inside a callback."""
    return [t for t in all_threads(emu) if t.parked]


def end_parked(emu=None) -> None:
    """End the threads parked inside a callback: those of `emu`'s process, or those of every emulator. Each is
    resumed with `ending` set, so the wait it is in raises EmuError("thread-exit") and its frames unwind as they do
    for ExitThread. For a process that ends (Windows ends all its threads), a checkpoint being restored, and a driver
    that is done with a machine (tests/conftest.py)."""
    for t in sorted(_PARKED.values(), key=lambda t: t.id):
        if (emu is not None and t.emu is not emu) or not t.parked:
            continue
        t.ending = True
        try:
            run_thread(t.emu, t)
        except BaseException:  # whatever unwinding the thread's frames ran into: the thread is gone either way
            pass
        finally:
            t.ending = False
            _PARKED.pop(id(t), None)
            if t.state != "done":
                t.state = "done"
                _finished(t.emu, t)


def _take_worker(emu) -> Worker:
    free = emu.engine_set.workers
    return free.pop() if free else Worker(emu)


def run_thread(emu, t: Thread) -> None:
    """Run `t` until it ends, waits, or uses up its slice; then come back to the thread that was running. A thread
    parked inside a callback goes on where it parked."""
    if t.worker is not None and t.worker.lost:
        raise EmuError("fork", f"thread 0x{t.id:X} was parked inside a callback when the process was forked, so it "
                       "can't go on in the child", 0)
    me = current(emu)
    state = emu.run_state()
    # A new thread starts with the registers of the thread that lets it run, as it did when threads shared one engine.
    context = emu.uc.context_save() if t.context is None and t.worker is None else None
    _save(emu, me)
    me.state = "running-other" if me.state == "running" else me.state
    _load(emu, t)
    t.state = "running"
    worker = t.worker
    if worker is None:
        worker = t.worker = _take_worker(emu)
        worker.box.job = lambda: _run(emu, t, worker, state, context)
    try:
        _hand_over(emu, worker.box)
    finally:
        emu.set_run_state(state)
        if not t.parked:
            t.worker = None
            emu.engine_set.workers.append(worker)
    failure, t.failure = t.failure, None
    if t.state == "done":
        _finished(emu, t)
    _save(emu, t)
    _load(emu, me)
    me.state = "running" if me.state == "running-other" else me.state
    if failure is not None:
        if isinstance(failure, EmuError):
            emu.events.append(("ThreadFailed", t.id, failure.kind, str(failure)))
        raise failure  # an unhandled exception in any thread ends the process, as in Windows


def _run(emu, t: Thread, worker: Worker, caller: tuple, context) -> None:
    """A worker's job: one run of `t`, from its start or from where its last run stopped, on the worker's engine."""
    uc, counter = worker.uc, worker.counter
    mine = dict(zip(RUN_STATE, caller))
    outer_counter = mine["_counter"]
    # Blocks the thread runs count towards the call that let it run, as when threads shared one engine.
    counter.used, counter.limit = outer_counter.used, outer_counter.limit
    # A thread's code runs as a call does, so a call it makes back into the program (a window procedure from
    # DispatchMessage, say) is nested in it and keeps its registers: in another process, or from the driver, no
    # call is running yet.
    mine.update(uc=uc, _counter=counter, depth=max(mine["depth"], 1), _error=None, _fault=None, in_stub=None,
                _yielded=False, stop_leaked=False, resumed_thread=None, _watching=0, watchdog_fired=False)
    emu.set_run_state(tuple(mine[name] for name in RUN_STATE))
    t.base_depth = emu.depth
    failure = None
    try:
        if t.context is None:
            uc.context_restore(context)
            esp = t.stack + t.stack_size - 0x10
            emu.arch.place_call(emu, esp, t.exit_address, (t.param,))
            uc.reg_write(emu.arch.frame, 0)
            thread_attach(emu)
            start = t.start
        else:
            uc.context_restore(t.context)
            start = uc.reg_read(emu.arch.ip)
            if t.at_stub:
                t.retried = True
                emu.resumed_thread = t  # the stub it stopped at runs again; emu clears `retried` once it returns
        emu._error = None
        emu.in_stub = None
        emu.run(start, t.exit_address, SLICE)
        failure = emu._error
        eip = uc.reg_read(emu.arch.ip)
        if failure is not None and failure.kind == "thread-exit":
            failure = None
        elif failure is None and eip == t.exit_address and t.state == "running":
            t.exit_code = uc.reg_read(emu.arch.result) & 0xFFFFFFFF
            t.state = "done"
        if t.state == "running":
            if failure is not None:
                t.state = "done"
            else:
                t.context = uc.context_save()  # waiting at a stub, or out of its slice
                t.at_stub = emu._yielded
                t.state = "waiting" if emu._yielded else "ready"
    except EmuError as exc:  # a DLL's thread attach that failed
        failure = None if exc.kind == "thread-exit" else exc
        t.state = "done"
    except BaseException as exc:  # a fault in the harness itself: the thread that let this one run raises it
        failure = exc
        t.state = "done"
    t.retried = False
    t.failure = failure
    outer_counter.used = counter.used
    emu.set_run_state(caller)


DLL_THREAD_ATTACH = 2


def thread_attach(emu) -> None:
    """As a new thread starts, Windows calls each loaded DLL's entry point on it with DLL_THREAD_ATTACH (in the
    order the DLLs were loaded here), except a DLL that called DisableThreadLibraryCalls. A DLL keeps its
    per-thread data there (MSO97.DLL its thread-local storage slot). A DLL's TLS callbacks are called just before
    its entry point, and then the program's own (Wine's loader.c, thread_attach and MODULE_InitDLL)."""
    from . import tls

    skip = emu.__dict__.get("no_thread_calls", set())
    for base, module in list(emu.modules.items()):
        pe = module.pe
        if base in skip or pe is None or not pe.FILE_HEADER.Characteristics & 0x2000:  # IMAGE_FILE_DLL
            continue
        tls.call_callbacks(emu, base, pe, DLL_THREAD_ATTACH)
        if pe.OPTIONAL_HEADER.AddressOfEntryPoint:
            emu.call(base + pe.OPTIONAL_HEADER.AddressOfEntryPoint, base, DLL_THREAD_ATTACH, 0)
    tls.call_callbacks(emu, emu.base, emu.pe, DLL_THREAD_ATTACH)


def _finished(emu, t: Thread) -> None:
    if t.obj is not None:
        t.obj["signalled"] = True
    emu.events.append(("ThreadExit", t.id, t.exit_code))


def run_others(emu, ready: Optional[Callable[[], bool]] = None, other_processes: bool = True) -> bool:
    """Let every other thread that can run have a turn, until `ready()` holds: this process's, then those of the
    machine's other processes (processes.py). True if any thread ran."""
    from . import processes

    me = current(emu)
    ran = False
    for _ in range(64):  # passes
        progress = False
        # A thread that has ended never runs again, and a program can have hundreds of them.
        for t in [t for t in _state(emu)["threads"].values() if t.state != "done"]:
            if not _runnable(t, me):
                continue
            if ready is not None and ready():
                return ran
            run_thread(emu, t)
            ran = progress = True
        if ready is not None and ready():
            return ran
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
        if me.probe is _turn:
            # It gave the others a turn (yield_turn) and one of them took what it had seen: its wait starts now.
            me.deadline = _deadline(emu, timeout_ms)
            me.probe = probe or ready
        raise Suspend()
    if ready():
        return True
    if timeout_ms == 0:
        return False
    me.deadline = _deadline(emu, timeout_ms)
    me.probe = probe or ready
    raise Suspend()


def _turn() -> bool:
    """The probe of a thread that only gives the others a turn: it can always run again."""
    return True


def yield_turn(emu) -> None:
    """A thread other than the first, back in its own message loop: let the others have a turn before it takes
    the next message, as Windows' scheduler would while it works through its queue. A program that polls by
    posting itself a message (MAPI's own threads do) then lets a waiting thread see what it waits for. The stub
    that calls this runs again when the thread is resumed, and then goes on."""
    me = current(emu)
    if me.id == MAIN_THREAD_ID or emu.depth != me.base_depth or me.retried:
        return
    me.probe = _turn
    raise Suspend()


def _parked_due(emu) -> Optional[int]:
    """When the first timed wait of a thread parked inside a callback, in any process of the machine, ends."""
    m = emu.__dict__.get("machine")
    emus = {id(e) for e in m["processes"].values()} if m else {id(emu)}
    due = [t.deadline for t in _PARKED.values() if t.parked and t.deadline is not None and id(t.emu) in emus]
    return min(due) if due else None


def _pass_time(emu, ready: Callable[[], bool], until_us: Optional[int]) -> bool:
    """The first thread waits: the others run, and the clock moves on to whatever is due next, until `ready()`
    or `until_us` (None: for as long as the driver allows). The end of a timed wait that a thread makes inside a
    callback comes whatever the driver allows, as the end of the first thread's own does: the program asked for it,
    and the driver takes no step while a thread waits there (as when such a wait ran below the first thread's)."""
    for _ in range(100_000):
        ran = run_others(emu, ready)
        if ready():
            return True
        before = clock.now(emu)
        if until_us is not None and before >= until_us:
            return False
        limit, parked = until_us, _parked_due(emu)
        if parked is not None:
            limit = parked if limit is None else min(limit, parked)
        if not clock.jump(emu, limit):
            return False
        if not ran and limit is not None and before == clock.now(emu) < limit:
            # Something is due that nothing can take: a timer of a thread that waits in a call, not for a message.
            # The timer's message comes late, and the sleep or timed wait ends at its time all the same.
            clock.advance(emu, min(1000, limit - before))
        from . import user32

        user32.post_due_timers(emu)
        if ready():
            return True
    raise EmuError("busy", "the program never settles", emu.u32(emu.reg("esp")))


def wait(emu, ready: Callable[[], bool], timeout_ms: int, what: str,
         probe: Optional[Callable[[], bool]] = None, park: bool = False) -> bool:
    """Wait as Windows does for `ready()`: True when it holds, False when the wait times out. While it doesn't
    hold the other threads run and time passes. A thread other than the first is suspended at its own top level, or
    parked inside a callback, until it is resumed; a wait of the first thread that no thread could ever end is a
    deadlock. With `park`, a thread other than the first parks even at its own top level: for a call whose stub
    can't run again from its start once it has acted (SendMessage to another thread, user32.send_to_thread).

    Once `ready()` has been True it isn't asked again: for a lock, asking takes it, and a second time would take it
    twice."""
    me, asked, held = current(emu), ready, []

    def ready() -> bool:
        if not held and asked():
            held.append(True)
        return bool(held)

    if me.id != MAIN_THREAD_ID:
        if emu.depth == me.base_depth and not (park and _parks(me)):
            return _suspend_until(emu, me, ready, timeout_ms, probe)
        if _parks(me) and timeout_ms != 0 and not ready():
            return _park_until(emu, me, ready, timeout_ms, probe)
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


WAIT_IO_COMPLETION = 0xC0


def wait_alertable(emu, ready: Callable[[], bool], timeout_ms: int, what: str, alertable: bool) -> str:
    """wait() for the Ex waits: "object" when `ready()` holds, "timeout", or, when `alertable`, "apc" after the
    thread's queued asynchronous procedure calls have run, which Windows reports as WAIT_IO_COMPLETION. A wait that
    could be satisfied at once is, before any queued call runs."""
    if not alertable:
        return "object" if wait(emu, ready, timeout_ms, what) else "timeout"
    me = current(emu)
    if not wait(emu, lambda: ready() or bool(me.apcs), timeout_ms, what + " or an APC"):
        return "timeout"
    if ready():
        return "object"
    run_apcs(emu)
    return "apc"


def run_apcs(emu) -> None:
    """Runs the current thread's queued asynchronous procedure calls, in the order they were queued, including any
    that they queue themselves."""
    me = current(emu)
    while me.apcs:
        routine, argument = me.apcs.pop(0)
        emu.call(routine, argument)


@api("QueueUserAPC", 3)
def QueueUserAPC(emu, routine, handle, argument):
    """Queues routine(argument) to the thread, which runs it the next time it waits alertably (SleepEx,
    WaitForSingleObjectEx or WaitForMultipleObjectsEx with bAlertable TRUE). Windows NT 4.0 and later."""
    t = by_handle(emu, handle)
    if t is None or t.state == "done":
        emu.last_error = 6  # ERROR_INVALID_HANDLE
        return 0
    t.apcs.append((routine, argument))
    return 1


def until(emu, ready: Callable[[], bool]) -> bool:
    """For a wait on input, which only the user (or a timer) can end: the other threads run and time passes as
    far as the driver allows; a thread at its own top level is suspended until it is resumed. False when it is
    still not ready, which for the first thread means the program is idle."""
    me = current(emu)
    if me.id != MAIN_THREAD_ID:
        if emu.depth == me.base_depth:
            return _suspend_until(emu, me, ready, 0xFFFFFFFF)
        if _parks(me):
            return _park_until(emu, me, ready, 0xFFFFFFFF)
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
    # A thread that has ended gives back its stack and the return address it ended at, as Windows frees a thread's
    # stack when it ends, so a program that starts a short-lived thread again and again can go on doing so.
    taken = set()
    for old in st["threads"].values():
        if old.state == "done" and old.worker is None:
            if old.stack:
                emu.free(old.stack)
                old.stack = 0
        else:
            taken.add(old.slot)
    slot = next((k for k in range(1, MAX_THREADS + 1) if k not in taken), None)
    if slot is None:
        raise EmuError("threads", f"more than {MAX_THREADS} threads at once", start)
    st["count"] += 1
    tid = emu.__dict__.get("thread_id_base", MAIN_THREAD_ID) + 4 * st["count"]
    handle = system._create(emu, "thread", 0, signalled=False)
    obj = system.objects(emu)[handle]
    size = min(max(stack_size or DEFAULT_STACK, 0x10000), 0x100000)
    stack = emu.alloc(size)
    t = Thread(tid, handle, start, param, stack=stack, stack_size=size,
               exit_address=THREAD_EXIT_TOP - 4 * slot, slot=slot, cdecl=cdecl,
               suspend_count=1 if flags & CREATE_SUSPENDED else 0, emu=emu, obj=obj)
    # The new thread's TEB: no exception frame yet, its own stack, no last error and every TLS value 0.
    from . import tls
    from .emu import TLS_MINIMUM_AVAILABLE

    a = emu.arch
    teb = bytearray(emu.read(TEB_BASE, PAGE * a.teb_pages))

    def pointer(offset: int, value: int) -> None:
        teb[offset:offset + a.pointer] = a.pack(value)

    if a.bits == 32:
        pointer(0, 0xFFFFFFFF)
    pointer(a.stack_base, stack + size)
    pointer(a.stack_limit, stack)
    pointer(a.thread_id, tid)  # ClientId.UniqueThread
    teb[a.last_error:a.last_error + 4] = bytes(4)
    for index in range(TLS_MINIMUM_AVAILABLE):
        pointer(a.tls_slots + a.pointer * index, 0)

    # its own blocks of the modules' __declspec(thread) data (the creating thread's TEB was copied above)
    pointer(a.tls_pointer, tls.thread_array(emu))
    t.teb = bytes(teb)
    st["threads"][tid] = t
    emu.route_fast()  # x86 routines run outside a counted slice's instruction count: Python handlers from now on
    emu.events.append(("CreateThread", tid, hex(start), hex(param)))
    return t


@api("OpenThread", 3)
def OpenThread(emu, access, inherit, tid):
    """A new handle to the thread with this ID, signalled once the thread has ended. Windows 2000 and later."""
    from . import system

    t = _state(emu)["threads"].get(tid)
    if t is None:
        emu.last_error = 87  # ERROR_INVALID_PARAMETER
        return 0
    return system.add_handle(emu, thread_object(t))


@api("CreateThread", 6)
def CreateThread(emu, attributes, stack_size, start, param, flags, p_id):
    t = create(emu, start, param, flags, stack_size)
    if p_id:
        emu.put_u32(p_id, t.id)
    return t.handle


@api("QueueUserWorkItem", 3)
def QueueUserWorkItem(emu, routine, context, flags):
    """routine(context) on a thread of the process's pool, which has a thread for each item here (Windows 2000 and
    later)."""
    create(emu, routine, context, 0)
    return 1


# ----- the pool's waits (Windows Vista and later) ---------------------------------------------------------------------
# A wait object calls back once for each time it is set, when the handle it is set to is signalled or its time is up. Here
# each setting has a thread of its own that waits. Setting it again, or to no handle, or closing it, ends an earlier wait.


def _pool_waits(emu) -> dict:
    return emu.state.setdefault("pool_waits", {})


@api("CreateThreadpoolWait", 3)
def CreateThreadpoolWait(emu, callback, context, environment):
    if environment:
        raise NotImplementedError("CreateThreadpoolWait with a callback environment")
    address = emu.alloc(4 * emu.pointer_size)
    _pool_waits(emu)[address] = {"callback": callback, "context": context, "set": 0, "running": 0}
    return address


@api("SetThreadpoolWait", 3)
def SetThreadpoolWait(emu, address, handle, p_timeout):
    from .winapi import stub

    found = _pool_waits(emu)[address]
    found["set"] += 1
    if not handle:
        return 0
    timeout = 0xFFFFFFFF
    if p_timeout:
        ticks = int.from_bytes(emu.read(p_timeout, 8), "little", signed=True)  # 100 ns each, negative from now
        if ticks > 0:
            raise NotImplementedError("SetThreadpoolWait until a date and time")
        timeout = -ticks // 10000
    setting = emu.alloc_bytes(emu.arch.pack(address, found["set"], handle, timeout))
    create(emu, stub(emu, "KERNEL32.DLL", "a thread pool wait", _pool_wait, 1), setting, 0)
    return 0


def _pool_wait(emu, setting):
    """The thread of one setting. It starts again from here each time it is resumed, until its wait has ended."""
    from . import system

    address, number, handle, timeout = emu.pointers(setting, 4)

    def cancelled() -> bool:
        found = _pool_waits(emu).get(address)
        return found is None or found["set"] != number

    ended = wait(emu, lambda: cancelled() or system.signalled(emu, handle), timeout, "a thread pool wait")
    if cancelled():
        return 0
    if ended:
        system._take(emu, handle)
    found = _pool_waits(emu)[address]
    found["running"] += 1
    emu.call(found["callback"], setting, found["context"], address, 0 if ended else 0x102)  # WAIT_TIMEOUT
    found["running"] -= 1
    return 0


@api("WaitForThreadpoolWaitCallbacks", 2)
def WaitForThreadpoolWaitCallbacks(emu, address, cancel_pending):
    """Until no callback runs. No callback is ever pending: it starts as soon as its wait ends."""
    found = _pool_waits(emu)[address]
    wait(emu, lambda: not found["running"], 0xFFFFFFFF, "a thread pool wait's callbacks")
    return 0


@api("CloseThreadpoolWait", 1)
def CloseThreadpoolWait(emu, address):
    _pool_waits(emu).pop(address, None)
    return 0


# ----- the pool's timers (Windows Vista and later) -------------------------------------------------------------------
# As with the waits, each setting of a timer has a thread of its own, and so has each period of a timer that repeats.


def _pool_timers(emu) -> dict:
    return emu.state.setdefault("pool_timers", {})


@api("CreateThreadpoolTimer", 3)
def CreateThreadpoolTimer(emu, callback, context, environment):
    if environment:
        raise NotImplementedError("CreateThreadpoolTimer with a callback environment")
    address = emu.alloc(4 * emu.pointer_size)
    _pool_timers(emu)[address] = {"callback": callback, "context": context, "set": 0, "running": 0}
    return address


@api("SetThreadpoolTimer", 4)
def SetThreadpoolTimer(emu, address, p_due, period, window):
    """Calls back once the time is up, and then every `period` milliseconds unless that is 0. Without a time the timer
    stops. `window` is how late a call may be, which nothing here needs."""
    from .winapi import now_filetime

    found = _pool_timers(emu)[address]
    found["set"] += 1
    if p_due:
        due = int.from_bytes(emu.read(p_due, 8), "little", signed=True)  # 100 ns each: from now if negative, else a date
        ticks = -due if due <= 0 else max(due - now_filetime(emu), 0)
        _start_pool_timer(emu, address, found["set"], -(-ticks // 10000), period & 0xFFFFFFFF)
    return 0


def _start_pool_timer(emu, address: int, number: int, delay: int, period: int) -> None:
    from .winapi import stub

    setting = emu.alloc_bytes(emu.arch.pack(address, number, delay, period))
    create(emu, stub(emu, "KERNEL32.DLL", "a thread pool timer", _pool_timer, 1), setting, 0)


def _pool_timer(emu, setting):
    """The thread of one setting or period, which starts again from here as _pool_wait does."""
    address, number, delay, period = emu.pointers(setting, 4)

    def cancelled() -> bool:
        found = _pool_timers(emu).get(address)
        return found is None or found["set"] != number

    if wait(emu, cancelled, delay, "a thread pool timer"):
        return 0
    found = _pool_timers(emu)[address]
    if period:
        _start_pool_timer(emu, address, number, period, period)
    found["running"] += 1
    emu.call(found["callback"], setting, found["context"], address)
    found["running"] -= 1
    return 0


@api("WaitForThreadpoolTimerCallbacks", 2)
def WaitForThreadpoolTimerCallbacks(emu, address, cancel_pending):
    """Until no callback runs. No callback is ever pending: it starts as soon as its time is up."""
    found = _pool_timers(emu)[address]
    wait(emu, lambda: not found["running"], 0xFFFFFFFF, "a thread pool timer's callbacks")
    return 0


@api("CloseThreadpoolTimer", 1)
def CloseThreadpoolTimer(emu, address):
    _pool_timers(emu).pop(address, None)
    return 0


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


@api("FreeLibraryAndExitThread", 2)
def FreeLibraryAndExitThread(emu, module, code):
    """Libraries stay loaded, as with FreeLibrary, so this only ends the thread."""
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
    if t is current(emu) and t.id != MAIN_THREAD_ID and _parks(t):  # inside a callback: until ResumeThread
        t.probe = lambda: True
        try:
            _park(emu, t)
        finally:
            t.probe = None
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
    if me.id != MAIN_THREAD_ID and ms != 0 and _parks(me):  # inside a callback
        _park_until(emu, me, lambda: False, ms)
        return 0
    if ms == 0:
        run_others(emu)
    else:
        _pass_time(emu, lambda: False, clock.now(emu) + 1000 * ms)
    return 0


@api("SleepEx", 2)
def SleepEx(emu, ms, alertable):
    """Sleep, or with `alertable` until an asynchronous procedure call is queued to the thread too: then the queued
    calls run and it returns WAIT_IO_COMPLETION. 0 when the time is up."""
    if not alertable:
        return Sleep(emu, ms)
    return WAIT_IO_COMPLETION if wait_alertable(emu, lambda: False, ms, "SleepEx", True) == "apc" else 0


@api("GetThreadIOPendingFlag", 2)
def GetThreadIOPendingFlag(emu, thread, p_pending):
    """FALSE in *p_pending: every read and write finishes before its call returns, so no thread has I/O pending.
    Windows XP and later."""
    emu.put_u32(p_pending, 0)
    return 1


@api("SwitchToThread", 0)
def SwitchToThread(emu):
    """Sleep(0): the other threads have their turn. Returns FALSE, the result when no other thread was ready, since
    which ran isn't kept. Windows NT 4.0 and later."""
    Sleep(emu, 0)
    return 0


# ----- critical sections -------------------------------------------------------------------------------------------
# CRITICAL_SECTION: DebugInfo, LockCount, RecursionCount, OwningThread, LockSemaphore, SpinCount. The owner and the
# count are kept in it, as Windows keeps them; LockCount is -1 when the section is free.


@api("InitializeCriticalSection", 1)
def InitializeCriticalSection(emu, p):
    emu.put("PiI3P", p, 0, -1, 0, 0, 0, 0)
    return 0


@api("InitializeCriticalSectionAndSpinCount", 2)
def InitializeCriticalSectionAndSpinCount(emu, p, spin_count):
    """InitializeCriticalSection: with one processor, a critical section never spins. TRUE."""
    InitializeCriticalSection(emu, p)
    return 1


@api("InitializeCriticalSectionEx", 3)
def InitializeCriticalSectionEx(emu, p, spin_count, flags):
    """Windows Vista's InitializeCriticalSectionAndSpinCount, whose flags (no debug information, and so on) change
    nothing here. TRUE."""
    InitializeCriticalSection(emu, p)
    return 1


HANDLERS["SetCriticalSectionSpinCount"] = (lambda emu, p, spin_count: 0, 2)  # the previous count


@api("DeleteCriticalSection", 1)
def DeleteCriticalSection(emu, p):
    return 0


def _try_enter(emu, p) -> bool:
    p += emu.pointer_size  # past DebugInfo
    lock, recursion, owner = emu.unpack("iIP", p)
    me = current_id(emu)
    if owner in (0, me) or recursion == 0:
        emu.put("iIP", p, lock + 1, recursion + 1, me)
        return True
    return False


def _free_for(emu, p, thread_id: int) -> bool:
    p += emu.pointer_size  # past DebugInfo
    lock, recursion, owner = emu.unpack("iIP", p)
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
    p += emu.pointer_size  # past DebugInfo
    lock, recursion, owner = emu.unpack("iIP", p)
    if owner != current_id(emu) or recursion == 0:
        return 0  # not the owner: Windows leaves the section as it is
    recursion -= 1
    emu.put("iIP", p, lock - 1, recursion, owner if recursion else 0)
    return 0


# ----- slim reader/writer locks and condition variables (Windows Vista and later) ---------------------------------------
# An SRWLOCK is one pointer-sized value, 0 when free (SRWLOCK_INIT). Here it holds 1 while a thread has it exclusively,
# or twice the number of threads that share it. An SRW lock has no owner and isn't recursive. A CONDITION_VARIABLE is
# also one value, 0 when made (CONDITION_VARIABLE_INIT); the threads asleep on it are kept outside it, by address.
SRW_EXCLUSIVE, SRW_SHARED = 1, 2
CONDITION_VARIABLE_LOCKMODE_SHARED = 1
ERROR_INVALID_PARAMETER, ERROR_TIMEOUT = 87, 1460


def _try_srw(emu, p, shared: bool) -> bool:
    value = emu.u32(p)
    if shared and not value & SRW_EXCLUSIVE:
        emu.put_u32(p, value + SRW_SHARED)
        return True
    if not shared and value == 0:
        emu.put_u32(p, SRW_EXCLUSIVE)
        return True
    return False


def _acquire_srw(emu, p, shared: bool) -> None:
    if not _try_srw(emu, p, shared):
        free = (lambda: not emu.u32(p) & SRW_EXCLUSIVE) if shared else (lambda: emu.u32(p) == 0)
        wait(emu, lambda: _try_srw(emu, p, shared), 0xFFFFFFFF, f"the SRW lock at 0x{p:X}", probe=free)


def _release_srw(emu, p, shared: bool) -> None:
    value = emu.u32(p)
    emu.put_u32(p, max(value - SRW_SHARED, 0) if shared else 0)


HANDLERS["InitializeSRWLock"] = (lambda emu, p: emu.put_ptr(p, 0), 1)
HANDLERS["AcquireSRWLockExclusive"] = (lambda emu, p: _acquire_srw(emu, p, False), 1)
HANDLERS["AcquireSRWLockShared"] = (lambda emu, p: _acquire_srw(emu, p, True), 1)
HANDLERS["ReleaseSRWLockExclusive"] = (lambda emu, p: _release_srw(emu, p, False), 1)
HANDLERS["ReleaseSRWLockShared"] = (lambda emu, p: _release_srw(emu, p, True), 1)
# Windows 7's: a BOOLEAN, TRUE when the lock was taken.
HANDLERS["TryAcquireSRWLockExclusive"] = (lambda emu, p: int(_try_srw(emu, p, False)), 1)
HANDLERS["TryAcquireSRWLockShared"] = (lambda emu, p: int(_try_srw(emu, p, True)), 1)


def _sleepers(emu, p) -> list:
    return emu.__dict__.setdefault("condition_sleepers", {}).setdefault(p, [])


def _sleep_on(emu, p, timeout_ms: int, release: Callable[[], None], reacquire: Callable[[], None],
              what: str = "condition variable") -> int:
    """Releases the lock, waits until a Wake call wakes this thread or the time runs out, and takes the lock again.
    TRUE, or FALSE with ERROR_TIMEOUT. The stub runs again when a suspended thread is resumed, and goes on with the sleep
    it had: first until it ends, then until the lock is free."""
    me = current(emu)
    if not me.retried:
        me.asleep = {"woken": False, "over": False}
        _sleepers(emu, p).append(me.asleep)
        release()
    ticket = me.asleep
    if not ticket["over"]:
        woken = wait(emu, lambda: ticket["woken"], timeout_ms, f"the {what} at 0x{p:X}")
        if not woken:
            _sleepers(emu, p).remove(ticket)
        ticket["over"] = True
        me.retried = False  # the wait for the lock starts now
    reacquire()
    if ticket["woken"]:
        return 1
    emu.last_error = ERROR_TIMEOUT
    return 0


@api("SleepConditionVariableSRW", 4)
def SleepConditionVariableSRW(emu, p, lock, timeout_ms, flags):
    shared = bool(flags & CONDITION_VARIABLE_LOCKMODE_SHARED)
    return _sleep_on(emu, p, timeout_ms, lambda: _release_srw(emu, lock, shared),
                     lambda: _acquire_srw(emu, lock, shared))


@api("SleepConditionVariableCS", 3)
def SleepConditionVariableCS(emu, p, section, timeout_ms):
    return _sleep_on(emu, p, timeout_ms, lambda: LeaveCriticalSection(emu, section),
                     lambda: EnterCriticalSection(emu, section))


@api("WakeConditionVariable", 1)
def WakeConditionVariable(emu, p):
    sleepers = _sleepers(emu, p)
    if sleepers:
        sleepers.pop(0)["woken"] = True
    return 0


@api("WakeAllConditionVariable", 1)
def WakeAllConditionVariable(emu, p):
    for ticket in _sleepers(emu, p):
        ticket["woken"] = True
    _sleepers(emu, p).clear()
    return 0


HANDLERS["InitializeConditionVariable"] = (lambda emu, p: emu.put_u32(p, 0), 1)


# ----- waiting on an address (Windows 8 and later) ----------------------------------------------------------------------
@api("WaitOnAddress", 4)
def WaitOnAddress(emu, p, compare, size, timeout_ms):
    """Sleeps while the value at the address is the one at `compare`. A thread that changes the value then wakes the
    sleepers. TRUE when the values differ or the thread is woken; FALSE with ERROR_TIMEOUT when the time runs out."""
    if size not in (1, 2, 4, 8):
        emu.last_error = ERROR_INVALID_PARAMETER
        return 0
    if not current(emu).retried and emu.read(p, size) != emu.read(compare, size):
        return 1
    return _sleep_on(emu, p, timeout_ms, lambda: None, lambda: None, "value")


HANDLERS["WakeByAddressSingle"] = (WakeConditionVariable, 1)
HANDLERS["WakeByAddressAll"] = (WakeAllConditionVariable, 1)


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
