"""Threads that wait inside a callback (threads.py): a thread other than the first parks on its worker, the others run,
and it goes on where it waited once what it waits for is ready, as on Windows."""

import struct

import pytest

from windowsharness import clock, processes, system, threads, user32
from windowsharness.emu import MAIN_THREAD_ID, Emulator


class Code:
    """x86 code for a test, with calls through pointers to the emulator's stubs."""

    def __init__(self, emu: Emulator) -> None:
        self.emu = emu
        self.parts = []

    def push(self, value: int) -> "Code":
        self.parts.append(b"\x68" + struct.pack("<I", value & 0xFFFFFFFF))
        return self

    def call(self, name: str) -> "Code":
        fn, nargs = self.emu.handlers[name]
        stub = self.emu.add_stub("TEST", name, fn, nargs)
        self.parts.append(b"\xFF\x15" + struct.pack("<I", self.emu.alloc_bytes(struct.pack("<I", stub))))
        return self

    def raw(self, data: bytes) -> "Code":
        self.parts.append(data)
        return self

    def place(self) -> int:
        return self.emu.alloc_bytes(b"".join(self.parts))


def machine() -> Emulator:
    """An emulator whose threads run uncounted, as Outlook's do (outlook97.emulator). Unicorn 2.1.4 drops every
    translation when a run with no instruction count starts inside one with a count, including the block the outer
    run is in, so a callback inside a counted slice can crash the host process."""
    emu = Emulator()
    emu.uncounted_over = 20_000_000
    return emu


def marking(emu: Emulator, marks: list) -> None:
    """A stub Mark(n) that records n and the thread that called it."""
    emu.handlers["Mark"] = (lambda e, n: marks.append((n, threads.current_id(e))) or 0, 1)


def test_a_thread_waits_for_a_critical_section_inside_its_window_procedure():
    """The thread's window procedure, called by DispatchMessage, waits for a critical section the first thread
    holds. The thread parks there; the first thread runs on, leaves the section, and waits for the thread, which
    then takes the section inside its window procedure and ends."""
    emu = machine()
    marks = []
    marking(emu, marks)
    section = emu.alloc(24)
    threads.InitializeCriticalSection(emu, section)
    message = 0x8001
    proc = (Code(emu).raw(b"\x81\x7C\x24\x08" + struct.pack("<I", message))  # cmp dword [esp+8], message
            .raw(b"\x75\x26")  # jne default
            .push(section).call("EnterCriticalSection").push(2).call("Mark").push(section).call("LeaveCriticalSection")
            .raw(b"\x31\xC0\xC2\x10\x00"))  # xor eax, eax; ret 16
    fn, nargs = emu.handlers["DefWindowProcA"]
    default = emu.add_stub("TEST", "DefWindowProcA", fn, nargs)
    # default: jmp [DefWindowProcA]
    proc.raw(b"\xFF\x25" + struct.pack("<I", emu.alloc_bytes(struct.pack("<I", default))))
    wndproc = proc.place()
    name = emu.alloc_bytes(b"TestThreadWindow\0")
    user32._register(emu, name, wndproc, 0, 0)
    hwnd = user32.create_window(emu, 0, name, 0, 0, 0, 0, 100, 100, 0, 0, 0, 0)
    msg = emu.alloc_bytes(struct.pack("<7I", hwnd, message, 0, 0, 0, 0, 0))
    second = Code(emu).push(msg).call("DispatchMessageA").raw(b"\xC2\x04\x00").place()  # ret 4
    main = (Code(emu).push(section).call("EnterCriticalSection")
            .push(0).push(0).push(0).push(second).push(0).push(0).call("CreateThread").raw(b"\x89\xC6")  # mov esi, eax
            .push(10).call("Sleep").push(1).call("Mark").push(section).call("LeaveCriticalSection")
            .push(0xFFFFFFFF).raw(b"\x56").call("WaitForSingleObject")  # push esi
            .push(3).call("Mark").raw(b"\xC3").place())
    thread = threads.create(emu, 0, 0, threads.CREATE_SUSPENDED)  # the window's thread, as CreateThread will make it
    user32.windows(emu)[hwnd].thread = thread.id + 4
    threads._state(emu)["threads"].pop(thread.id)
    emu.call(main)
    second_id = [t.id for t in threads.all_threads(emu) if t.start == second][0]
    assert second_id == thread.id + 4
    assert marks == [(1, MAIN_THREAD_ID), (2, second_id), (3, MAIN_THREAD_ID)]
    assert ("ThreadExit", second_id, 0) in emu.events
    assert not threads.parked(emu)


def test_a_thread_waits_for_an_event_inside_a_hook():
    """A hook procedure waits for an event the first thread sets after it has run on; the thread was parked inside
    the hook meanwhile, and a timed wait the first thread makes passes while it is parked."""
    emu = machine()
    marks = []
    marking(emu, marks)
    event = system.CreateEventA(emu, 0, 1, 0, 0)
    hook = (Code(emu).push(0xFFFFFFFF).push(event).call("WaitForSingleObject").push(2).call("Mark")
            .raw(b"\x31\xC0\xC2\x0C\x00").place())  # xor eax, eax; ret 12
    emu.handlers["RunHooks"] = (lambda e: user32.call_hooks(e, 5, 3, 0, 0), 0)  # WH_CBT
    second = (Code(emu).push(0).push(0).push(hook).push(5).call("SetWindowsHookExA").call("RunHooks")
              .push(4).call("Mark").raw(b"\xC2\x04\x00").place())
    main = (Code(emu).push(0).push(0).push(0).push(second).push(0).push(0).call("CreateThread").raw(b"\x89\xC6")
            .push(250).raw(b"\x56").call("WaitForSingleObject")  # times out
            .push(1).call("Mark").push(event).call("SetEvent")
            .push(0xFFFFFFFF).raw(b"\x56").call("WaitForSingleObject").push(3).call("Mark").raw(b"\xC3").place())
    emu.call(main)
    second_id = [t.id for t in threads.all_threads(emu) if t.start == second][0]
    assert marks == [(1, MAIN_THREAD_ID), (2, second_id), (4, second_id), (3, MAIN_THREAD_ID)]
    assert not threads.parked(emu)


def test_a_parked_thread_s_timed_wait_times_out():
    """A wait with a timeout inside a callback ends when its time is up, while the first thread waits too."""
    emu = machine()
    marks = []
    marking(emu, marks)
    event = system.CreateEventA(emu, 0, 1, 0, 0)
    inner = Code(emu).push(500).push(event).call("WaitForSingleObject").raw(b"\x50").call("Mark").raw(b"\xC3").place()
    emu.handlers["CallBack"] = (lambda e, address: e.call(address), 1)
    second = Code(emu).push(inner).call("CallBack").raw(b"\xC2\x04\x00").place()
    main = (Code(emu).push(0).push(0).push(0).push(second).push(0).push(0).call("CreateThread")
            .push(0xFFFFFFFF).raw(b"\x50").call("WaitForSingleObject").raw(b"\xC3").place())
    from windowsharness import clock

    before = clock.now(emu)
    clock.allow_idle(emu, 5)  # the first thread's wait has no end of its own: the driver lets the clock move on
    emu.call(main)
    assert marks == [(system.WAIT_TIMEOUT, [t.id for t in threads.all_threads(emu) if t.start == second][0])]
    assert clock.now(emu) - before == 500_000


def test_a_parked_thread_is_ended_with_its_process():
    """A thread parked inside a callback for good is ended (its frames unwound) when end_parked is called, as
    Windows ends a process's threads when it ends."""
    emu = machine()
    event = system.CreateEventA(emu, 0, 1, 0, 0)
    inner = Code(emu).push(0xFFFFFFFF).push(event).call("WaitForSingleObject").raw(b"\xC3").place()
    emu.handlers["CallBack"] = (lambda e, address: e.call(address), 1)
    second = Code(emu).push(inner).call("CallBack").raw(b"\xC2\x04\x00").place()
    t = threads.create(emu, second, 0, 0)
    threads.run_thread(emu, t)
    assert t.parked and threads.parked(emu) == [t] and t.state == "waiting"
    from windowsharness.checkpoint import Checkpoint, CheckpointError

    with pytest.raises(CheckpointError):
        Checkpoint(emu)
    threads.end_parked(emu)
    assert not t.parked and t.state == "done" and not threads.parked(emu)
    assert system.signalled(emu, t.handle)
    assert len(emu.engine_set.workers) == 1  # the worker is free again


def test_a_thread_resumes_on_another_engine_with_its_registers():
    """A thread's registers, saved where it stopped at its own top level, are put back on whichever worker runs it
    next: its TEB (through FS), its stack and its other registers."""
    emu = machine()
    event = system.CreateEventA(emu, 0, 1, 0, 0)
    # mov ebx, 0x13572468; WaitForSingleObject(event, INFINITE); mov eax, fs:[0x24]; add eax, ebx; ret 4
    code = (Code(emu).raw(b"\xBB\x68\x24\x57\x13").push(0xFFFFFFFF).push(event).call("WaitForSingleObject")
            .raw(b"\x64\xA1\x24\x00\x00\x00\x01\xD8\xC2\x04\x00").place())
    t = threads.create(emu, code, 0, 0)
    threads.run_thread(emu, t)
    assert t.state == "waiting" and not t.parked and t.worker is None
    first = emu.engine_set.workers[-1]
    emu.engine_set.workers.insert(0, threads.Worker(emu))  # another free worker, which the next run takes
    emu.engine_set.workers.append(emu.engine_set.workers.pop(0))
    system.HANDLERS["SetEvent"][0](emu, event)
    threads.run_thread(emu, t)
    assert t.state == "done" and t.exit_code == (0x13572468 + t.id) & 0xFFFFFFFF
    assert emu.engine_set.workers[-1] is not first


def test_two_processes_wait_for_messages_from_each_other():
    """The first process's main thread and another process's thread take turns, each waiting in GetMessage for
    the other's message; the other process's thread waits inside a callback. The first process's main thread runs
    while the other process waits, as on Windows."""
    from test_processes import BASE, DATA, IMPORTS, TEXT, make_program

    def IAT(imports, name):
        return BASE + IMPORTS + 0x40 + 4 * (len(imports) + 1) + 4 * imports.index(name)

    emu = machine()
    marks = []
    marking(emu, marks)
    imports = ["TestCallBack", "PostThreadMessageA", "GetMessageA", "Mark"]
    data_at = BASE + DATA  # an MSG
    ping, pong = 0x8001, 0x8002
    inner = b""
    for n in range(3):
        inner += (b"\x6A\x00\x6A\x00" + b"\x68" + struct.pack("<I", ping) + b"\x68" + struct.pack("<I", MAIN_THREAD_ID)
                  + b"\xFF\x15" + struct.pack("<I", IAT(imports, "PostThreadMessageA"))
                  + b"\x6A\x00\x6A\x00\x6A\x00\x68" + struct.pack("<I", data_at)
                  + b"\xFF\x15" + struct.pack("<I", IAT(imports, "GetMessageA"))
                  + b"\x6A" + bytes([10 + n]) + b"\xFF\x15" + struct.pack("<I", IAT(imports, "Mark")))
    inner += b"\xC3"
    entry = (b"\x68" + struct.pack("<I", BASE + TEXT + 16)
             + b"\xFF\x15" + struct.pack("<I", IAT(imports, "TestCallBack")))
    entry += b"\x31\xC0\xC2\x04\x00"
    entry = entry.ljust(16, b"\x90")
    path = "C:\\CHILD.EXE"
    emu.files[path] = bytearray(make_program(entry + inner, imports, bytes(28)))
    _, _, pid, child_tid = processes.create(emu, path, path)
    child = processes.processes(emu)[pid]
    child.handlers["TestCallBack"] = (lambda e, address: e.call(address), 1)
    child.handlers["Mark"] = emu.handlers["Mark"]
    msg = emu.alloc(28)
    main = Code(emu)
    for n in range(3):
        main.push(0).push(0).push(0).push(msg).call("GetMessageA").push(n + 1).call("Mark")
        main.push(0).push(0).push(pong).push(child_tid).call("PostThreadMessageA")
    emu.call(main.raw(b"\xC3").place())
    threads.Sleep(emu, 10)  # the child takes the last message and ends
    assert marks == [(1, MAIN_THREAD_ID), (10, child_tid), (2, MAIN_THREAD_ID), (11, child_tid),
                     (3, MAIN_THREAD_ID), (12, child_tid)]
    assert pid not in processes.processes(emu)  # its last thread ended, so it did


def test_a_spooler_s_notification_thread_waits_for_the_section_its_main_thread_holds():
    """The Windows 95 spooler's case: the main thread holds a critical section and waits in
    MsgWaitForMultipleObjects; the notification thread's window procedure, handling a message the thread took from
    its own queue, waits for the section. The main thread's wait ends (an event the thread set), it leaves the
    section, and the notification thread goes on inside its window procedure."""
    emu = machine()
    marks = []
    marking(emu, marks)
    section = emu.alloc(24)
    threads.InitializeCriticalSection(emu, section)
    event = system.CreateEventA(emu, 0, 1, 0, 0)
    message = 0xC001
    proc = (Code(emu).raw(b"\x81\x7C\x24\x08" + struct.pack("<I", message)).raw(b"\x75\x31")
            .push(event).call("SetEvent").push(section).call("EnterCriticalSection").push(2).call("Mark")
            .push(section).call("LeaveCriticalSection").raw(b"\x31\xC0\xC2\x10\x00"))
    fn, nargs = emu.handlers["DefWindowProcA"]
    default = emu.add_stub("TEST", "DefWindowProcA", fn, nargs)
    proc.raw(b"\xFF\x25" + struct.pack("<I", emu.alloc_bytes(struct.pack("<I", default))))
    wndproc = proc.place()
    name = emu.alloc_bytes(b"TestNotifyWindow\0")
    user32._register(emu, name, wndproc, 0, 0)
    hwnd = user32.create_window(emu, 0, name, 0, 0, 0, 0, 100, 100, 0, 0, 0, 0)
    msg = emu.alloc(28)
    handles = emu.alloc_bytes(struct.pack("<I", event))
    # the notification thread: GetMessage, DispatchMessage, once
    second = (Code(emu).push(0).push(0).push(0).push(msg).call("GetMessageA").push(msg).call("DispatchMessageA")
              .raw(b"\xC2\x04\x00").place())
    main = (Code(emu).push(section).call("EnterCriticalSection")
            .push(0).push(0).push(0).push(second).push(0).push(0).call("CreateThread").raw(b"\x89\xC6")
            .push(0).push(0).push(message).push(hwnd).call("PostMessageA")
            .push(0x4FF).push(0xFFFFFFFF).push(0).push(handles).push(1).call("MsgWaitForMultipleObjects")
            .raw(b"\x50").call("Mark").push(section).call("LeaveCriticalSection")
            .push(0xFFFFFFFF).raw(b"\x56").call("WaitForSingleObject").push(3).call("Mark").raw(b"\xC3").place())
    t = threads.create(emu, 0, 0, threads.CREATE_SUSPENDED)
    user32.windows(emu)[hwnd].thread = t.id + 4
    threads._state(emu)["threads"].pop(t.id)
    emu.call(main)
    second_id = t.id + 4
    assert marks == [(0, MAIN_THREAD_ID), (2, second_id), (3, MAIN_THREAD_ID)]  # WAIT_OBJECT_0: the event


def test_an_apc_queued_to_the_first_thread_runs_in_its_alertable_sleep():
    """A thread queues an asynchronous procedure call to the first thread, which sleeps alertably for good (as the
    Inbox Repair Tool of Outlook 2010 waits for its reads). The call runs on the first thread, and SleepEx returns
    WAIT_IO_COMPLETION."""
    emu = machine()
    marks = []
    marking(emu, marks)
    handle_at = emu.alloc(4)
    processes.DuplicateHandle(emu, 0xFFFFFFFF, 0xFFFFFFFE, 0xFFFFFFFF, handle_at, 0, 0, 2)  # DUPLICATE_SAME_ACCESS
    handle = emu.u32(handle_at)
    apc = Code(emu).raw(b"\xFF\x74\x24\x04").call("Mark").raw(b"\xC2\x04\x00").place()  # Mark(argument); ret 4
    # QueueUserAPC(apc, the thread's parameter, 7); ret 4
    second = (Code(emu).push(7).raw(b"\xFF\x74\x24\x08").push(apc).call("QueueUserAPC")
              .raw(b"\xC2\x04\x00").place())
    main = (Code(emu).push(0).push(0).push(handle).push(second).push(0).push(0).call("CreateThread")
            .push(1).push(0xFFFFFFFF).call("SleepEx").raw(b"\x50").call("Mark").raw(b"\xC3").place())
    emu.call(main)
    assert marks == [(7, MAIN_THREAD_ID), (threads.WAIT_IO_COMPLETION, MAIN_THREAD_ID)]


def test_a_forked_child_runs_threads_on_its_own_copy_of_memory():
    """A driver forks the machine to run several files at once (as PstReader's tools do). The child has the parent's
    idle worker, though not its host thread, and runs a thread to its end on it; what the child writes stays in the
    child."""
    import os

    emu = machine()
    marks = []
    marking(emu, marks)
    second = Code(emu).push(2).call("Mark").raw(b"\xC2\x04\x00").place()
    run = (Code(emu).push(0).push(0).push(0).push(second).push(0).push(0).call("CreateThread")
           .push(0xFFFFFFFF).raw(b"\x50").call("WaitForSingleObject").raw(b"\xC3").place())
    emu.call(run)  # leaves an idle worker
    assert emu.engine_set.workers
    cell = emu.alloc_bytes(b"parent")
    read, write = os.pipe()
    pid = os.fork()
    if pid == 0:
        try:
            marks.clear()
            emu.write(cell, b"child!")
            emu.call(run)
            os.write(write, repr([n for n, _ in marks]).encode())
        finally:
            os._exit(0)
    os.close(write)
    os.waitpid(pid, 0)
    assert os.read(read, 100) == b"[2]"
    assert bytes(emu.read(cell, 6)) == b"parent"


def test_threads_that_have_ended_give_back_their_place():
    """A program that starts a short-lived thread again and again, as Outlook 2010's MSPST32 does, can start more
    than MAX_THREADS of them in all. Only threads alive at once are limited."""
    emu = machine()
    marks = []
    marking(emu, marks)
    second = Code(emu).raw(b"\xFF\x74\x24\x04").call("Mark").raw(b"\x31\xC0\xC2\x04\x00").place()  # Mark(param)
    # for 200 times: WaitForSingleObject(CreateThread(0, 0, second, i, 0, 0), INFINITE); CloseHandle(it)
    loop = (Code(emu).raw(b"\x31\xDB")  # xor ebx, ebx
            .push(0).push(0).raw(b"\x53").push(second).push(0).push(0).call("CreateThread").raw(b"\x89\xC6")
            .push(0xFFFFFFFF).raw(b"\x56").call("WaitForSingleObject").raw(b"\x56").call("CloseHandle")
            .raw(b"\x43\x81\xFB\xC8\x00\x00\x00")  # inc ebx; cmp ebx, 200
            )
    body = b"".join(loop.parts)
    # jne back to the first push, just after xor ebx, ebx; then ret
    code = emu.alloc_bytes(body + b"\x75" + struct.pack("<b", 2 - (len(body) + 2)) + b"\xC3")
    emu.call(code)
    assert [n for n, _ in marks] == list(range(200))
    assert len({tid for _, tid in marks}) == 200


def test_free_library_and_exit_thread_ends_the_thread_with_its_code():
    emu = machine()
    marks = []
    marking(emu, marks)
    # FreeLibraryAndExitThread(0, 7); Mark(1), which mustn't run
    second = (Code(emu).push(7).push(0).call("FreeLibraryAndExitThread").push(1).call("Mark")
              .raw(b"\xC2\x04\x00").place())
    code = emu.alloc(4)
    # h = CreateThread(0, 0, second, 0, 0, 0); WaitForSingleObject(h, INFINITE); GetExitCodeThread(h, &code)
    emu.call(Code(emu).push(0).push(0).push(0).push(second).push(0).push(0).call("CreateThread").raw(b"\x89\xC6")
             .push(0xFFFFFFFF).raw(b"\x56").call("WaitForSingleObject")
             .push(code).raw(b"\x56").call("GetExitCodeThread").raw(b"\xC3").place())
    assert emu.u32(code) == 7
    assert marks == []


def test_too_many_threads_alive_at_once_ends_the_run():
    emu = machine()
    for _ in range(threads.MAX_THREADS):
        threads.create(emu, 0, 0, threads.CREATE_SUSPENDED)
    with pytest.raises(Exception, match="threads at once"):
        threads.create(emu, 0, 0, threads.CREATE_SUSPENDED)


# ----- messages sent between threads -----------------------------------------------------------------------------


def _window(emu: Emulator, name: bytes, proc: int) -> int:
    """A window of the running thread whose procedure is `proc`."""
    p_name = emu.alloc_bytes(name + b"\0")
    user32._register(emu, p_name, proc, 0, 0)
    return user32.create_window(emu, 0, p_name, 0, 0, 0, 0, 100, 100, 0, 0, 0, 0)


def _sender(emu: Emulator, hwnd: int) -> int:
    """A thread procedure: SendMessageA(hwnd, 0x8001, 0, 0), then Mark(what it returned)."""
    return (Code(emu).push(0).push(0).push(0x8001).push(hwnd).call("SendMessageA").raw(b"\x50").call("Mark")
            .raw(b"\x31\xC0\xC2\x04\x00").place())


def _run_main(emu: Emulator, sender: int) -> None:
    """The first thread starts the sender, lets it run (Sleep(0)), marks 1, retrieves messages (PeekMessage), marks
    3, waits for the sender to end and marks 4."""
    msg = emu.alloc(28)
    main = (Code(emu).push(0).push(0).push(0).push(sender).push(0).push(0).call("CreateThread").raw(b"\x89\xC6")
            .push(0).call("Sleep").push(1).call("Mark")
            .push(1).push(0).push(0).push(0).push(msg).call("PeekMessageA").push(3).call("Mark")
            .push(0xFFFFFFFF).raw(b"\x56").call("WaitForSingleObject").push(4).call("Mark").raw(b"\xC3").place())
    emu.call(main)


def test_a_message_sent_to_another_thread_s_window_waits_until_that_thread_retrieves_messages():
    """"Messages sent between threads are processed only when the receiving thread executes message retrieval code.
    The sending thread is blocked until the receiving thread processes the message" (SendMessage's documentation).
    The first thread's window procedure runs on the first thread, in its PeekMessage, with InSendMessage TRUE, and
    the sender gets what it returned."""
    emu = machine()
    marks = []
    marking(emu, marks)
    proc = (Code(emu).call("InSendMessage").raw(b"\x83\xC0\x14\x50").call("Mark")  # Mark(20 + InSendMessage())
            .raw(b"\xB8\x55\x00\x00\x00\xC2\x10\x00").place())
    hwnd = _window(emu, b"Receiver", proc)
    marks.clear()  # what its creation's messages marked
    _run_main(emu, _sender(emu, hwnd))
    sender = [t for n, t in marks if n == 0x55][0]
    assert sender != MAIN_THREAD_ID
    assert marks == [(1, MAIN_THREAD_ID), (21, MAIN_THREAD_ID), (0x55, sender), (3, MAIN_THREAD_ID),
                     (4, MAIN_THREAD_ID)]


def test_a_thread_waiting_for_its_reply_runs_the_messages_sent_to_it():
    """"However, the sending thread will process incoming nonqueued messages while waiting for its message to be
    processed": the first thread's procedure sends to the sender's window, and the sender runs that procedure inside
    its own SendMessage."""
    emu = machine()
    marks = []
    marking(emu, marks)
    inner = (Code(emu).push(30).call("Mark").raw(b"\xB8\x07\x00\x00\x00\xC2\x10\x00").place())
    other = _window(emu, b"SendersWindow", inner)
    proc = (Code(emu).push(20).call("Mark").push(0).push(0).push(0x8002).push(other).call("SendMessageA")
            .raw(b"\x50").call("Mark").raw(b"\xB8\x55\x00\x00\x00\xC2\x10\x00").place())
    hwnd = _window(emu, b"Receiver", proc)
    t = threads.create(emu, 0, 0, threads.CREATE_SUSPENDED)  # the next thread's ID, for the window it "made"
    user32.windows(emu)[other].thread = t.id + 4
    threads._state(emu)["threads"].pop(t.id)
    marks.clear()
    _run_main(emu, _sender(emu, hwnd))
    sender = t.id + 4
    assert marks == [(1, MAIN_THREAD_ID), (20, MAIN_THREAD_ID), (30, sender), (7, MAIN_THREAD_ID), (0x55, sender),
                     (3, MAIN_THREAD_ID), (4, MAIN_THREAD_ID)]


def test_reply_message_answers_the_sender_before_the_procedure_returns():
    """ReplyMessage(9): the sender's SendMessage gives 9, and what the procedure returns later (3) is dropped."""
    emu = machine()
    marks = []
    marking(emu, marks)
    proc = (Code(emu).push(9).call("ReplyMessage").raw(b"\x83\xC0\x28\x50").call("Mark")  # Mark(40 + TRUE)
            .raw(b"\xB8\x03\x00\x00\x00\xC2\x10\x00").place())
    hwnd = _window(emu, b"Receiver", proc)
    marks.clear()
    _run_main(emu, _sender(emu, hwnd))
    assert marks[:2] == [(1, MAIN_THREAD_ID), (41, MAIN_THREAD_ID)]
    assert [n for n, t in marks if t != MAIN_THREAD_ID] == [9]


def test_send_notify_message_to_another_thread_s_window_does_not_wait():
    """SendNotifyMessage to another thread's window "passes the message to the window procedure and returns
    immediately": it waits, as a sent message, for that thread's next message retrieval (QS_SENDMESSAGE)."""
    emu = machine()
    marks = []
    marking(emu, marks)
    proc = (Code(emu).raw(b"\xFF\x74\x24\x08").call("Mark")  # Mark(msg)
            .raw(b"\xB8\x01\x00\x00\x00\xC2\x10\x00").place())  # 1, for WM_NCCREATE
    hwnd = _window(emu, b"Notified", proc)
    marks.clear()
    other = threads.create(emu, 0, 0, threads.CREATE_SUSPENDED)
    user32.windows(emu)[hwnd].thread = other.id  # as if that thread had made it
    assert user32.SendNotifyMessageA(emu, hwnd, 0x8003, 0, 0) == 1 and not marks
    assert user32.sent_pending(emu, other.id) and not user32.sent_pending(emu)
    threads._state(emu)["current"] = other.id  # that thread looks at its queue
    try:
        assert user32.GetQueueStatus(emu, user32.QS_SENDMESSAGE) >> 16 == user32.QS_SENDMESSAGE
        user32.deliver_sent(emu)  # as its next PeekMessage or GetMessage does first
    finally:
        threads._state(emu)["current"] = MAIN_THREAD_ID
    assert marks == [(0x8003, other.id)]  # it ran as that thread
    assert not user32.sent_pending(emu, other.id) and not emu.state.get("sent_from_other_thread", {}).get(other.id)


CLOSING = """
import os, signal, struct, sys, threading
sys.path[:0] = {paths!r}
from test_threads import Code, machine
emu, kind = machine(), {kind!r}


def start_and_wait(body, end):
    return (Code(emu).push(0).push(0).push(0).push(body).push(0).push(0).call("CreateThread")
            .push(0xFFFFFFFF).raw(b"\\x50").call("WaitForSingleObject").raw(end).place())


loop = Code(emu).raw(b"\\xEB\\xFE").place()  # jmp to itself
if kind == "loop":
    body = loop
elif kind == "nested":  # the second thread waits for a third, which loops
    body = start_and_wait(loop, b"\\xC2\\x04\\x00")
run = start_and_wait(body, b"\\xC3")
signal.signal(signal.SIGINT, signal.default_int_handler)
threading.Timer(0.3, lambda: os.kill(os.getpid(), signal.SIGINT)).start()
try:
    emu.call(run, budget=1 << 40)
except BaseException as exc:
    print(type(exc).__name__)
print(emu.call(Code(emu).raw(b"\\xB8\\x07\\x00\\x00\\x00\\xC3").place()))  # the machine still runs code
"""


@pytest.mark.parametrize("kind", ["loop", "nested"])
def test_a_script_interrupted_while_another_thread_runs_ends_cleanly(kind):
    """A signal's exception reaches the script only once the thread it waited for has stopped, so Python can close the
    engines as it exits: closing one that is running crashes the host process (threads._hand_over)."""
    import os
    import subprocess
    import sys

    here = os.path.dirname(os.path.abspath(__file__))
    script = CLOSING.format(paths=[os.path.dirname(here), here], kind=kind)
    done = subprocess.run([sys.executable, "-I", "-c", script], capture_output=True, text=True, timeout=120)
    assert (done.returncode, done.stdout.split("\n")[:-1]) == (0, ["KeyboardInterrupt", "7"]), done.stderr[-2000:]


def test_a_sleep_ends_at_its_time_although_another_process_s_timer_is_late():
    """The other process's thread waits in a call and takes no messages, so its timer stays due; the first process's
    Sleep(10) still ends 10 ms later."""
    from test_processes import BASE, IMPORTS, make_program
    from windowsharness import clock

    emu = machine()
    entry = b"\x6A\xFF\xFF\x15" + struct.pack("<I", BASE + IMPORTS + 0x40 + 4 * 2)  # Sleep(INFINITE)
    path = "C:\\CHILD.EXE"
    emu.files[path] = bytearray(make_program(entry, ["Sleep"], b""))
    _, _, pid, child_tid = processes.create(emu, path, path)
    child = processes.processes(emu)[pid]
    threads.Sleep(emu, 1)  # the child runs up to its wait
    user32._timer_due(child)[(0, 1)] = [clock.now(emu), 0, child_tid, None]
    user32._state(child)["timers"][(0, 1)] = 10
    before = clock.now(emu)
    threads.Sleep(emu, 10)
    assert clock.now(emu) - before == 10_000


def test_a_task_that_queues_itself_again_lets_the_other_threads_run():
    """A thread of a thread pool takes a packet from its completion port and posts another, without end. A thread made
    after it still gets a turn."""
    emu = machine()
    marks = []

    def mark(emu, n):
        marks.append(n)
        assert len(marks) < 100, "the second thread never ran"
        return 0

    emu.handlers["Mark"] = (mark, 1)
    port, out = system.CreateIoCompletionPort(emu, 0xFFFFFFFF, 0, 0, 0), emu.alloc(4)
    task = (Code(emu).push(1).call("Mark")
            .push(0).push(0).push(0).push(port).call("PostQueuedCompletionStatus")
            .push(0xFFFFFFFF).push(out).push(out).push(out).push(port).call("GetQueuedCompletionStatus"))
    task.raw(b"\xE9" + struct.pack("<i", -len(b"".join(task.parts)) - 5))  # jmp to the start
    threads.create(emu, task.place(), 0, 0)
    threads.create(emu, Code(emu).push(2).call("Mark").raw(b"\xC2\x04\x00").place(), 0, 0)  # ret 4
    assert threads.wait(emu, lambda: 2 in marks, 1000, "the second thread")
    assert marks == [1, 2]


def _a_thread_that_loses_the_only_packet(emu, marks):
    """Two threads ask one completion port, which holds one packet, for a packet within 6 seconds. Each sees it and
    lets the others have a turn first, and the first one back takes it. Each marks what the call answered."""
    emu.handlers["Mark"] = (lambda e, n: marks.append((n, threads.current_id(e), clock.now(e))) or 0, 1)
    port, out = system.CreateIoCompletionPort(emu, 0xFFFFFFFF, 0, 0, 0), emu.alloc(12)
    system.PostQueuedCompletionStatus(emu, port, 0, 7, 0)
    code = (Code(emu).push(6000).push(out).push(out + 4).push(out + 8).push(port).call("GetQueuedCompletionStatus")
            .raw(b"\x50").call("Mark").raw(b"\xC2\x04\x00"))  # push eax; Mark; ret 4
    start = code.place()
    return port, [threads.create(emu, start, 0, 0) for _ in range(2)]


def test_a_thread_whose_packet_another_took_runs_again_only_when_its_wait_ends(monkeypatch):
    emu, marks, turns = machine(), [], []
    real = threads.run_thread
    monkeypatch.setattr(threads, "run_thread", lambda e, t, *a, **k: turns.append(t.id) or real(e, t, *a, **k))
    port, _ = _a_thread_that_loses_the_only_packet(emu, marks)
    threads.Sleep(emu, 1000)
    assert [m[0] for m in marks] == [1]
    loser = next(t.id for t in threads.all_threads(emu) if t.id not in (threads.MAIN_THREAD_ID, marks[0][1])
                 and t.state != "ended")
    assert turns.count(loser) <= 3, "it ran although nothing had come for it"
    before = len(turns)
    threads.Sleep(emu, 1000)
    assert len(turns) == before
    system.PostQueuedCompletionStatus(emu, port, 0, 8, 0)
    threads.Sleep(emu, 1)
    assert [m[:2] for m in marks][1:] == [(1, loser)]


def test_a_thread_whose_packet_another_took_times_out():
    emu, marks = machine(), []
    begun = clock.now(emu)
    _a_thread_that_loses_the_only_packet(emu, marks)
    threads.Sleep(emu, 5990)
    assert [m[0] for m in marks] == [1]
    threads.Sleep(emu, 1000)
    assert [m[0] for m in marks] == [1, 0]
    assert 6_000_000 <= marks[1][2] - begun < 6_100_000


@pytest.mark.parametrize("timeout_ms, woken", [(0xFFFFFFFF, True), (50, False)])
def test_a_thread_asleep_on_a_condition_variable_goes_on_with_its_sleep(timeout_ms, woken):
    """The first thread wakes it, or its time runs out, while the first thread holds the lock. It sleeps once, frees the
    lock once, and has the lock when it goes on."""
    emu = machine()
    marks = []
    marking(emu, marks)
    lock, variable = emu.alloc_bytes(bytes(4)), emu.alloc_bytes(bytes(4))
    call = {name: emu.handlers[name][0] for name in ("AcquireSRWLockExclusive", "ReleaseSRWLockExclusive",
                                                     "WakeConditionVariable")}
    code = Code(emu).push(lock).call("AcquireSRWLockExclusive")
    code.push(0).push(timeout_ms).push(lock).push(variable).call("SleepConditionVariableSRW")
    code.raw(b"\x50").call("Mark")  # push eax
    code.push(lock).call("ReleaseSRWLockExclusive").raw(b"\x31\xC0\xC2\x04\x00")  # xor eax, eax; ret 4
    thread = threads.CreateThread(emu, 0, 0, code.place(), 0, 0, 0)
    threads.Sleep(emu, 1)
    call["AcquireSRWLockExclusive"](emu, lock)
    assert len(threads._sleepers(emu, variable)) == 1
    if woken:
        call["WakeConditionVariable"](emu, variable)
    threads.Sleep(emu, 100)
    assert marks == [] and emu.u32(lock) == threads.SRW_EXCLUSIVE  # it waits for the lock
    call["ReleaseSRWLockExclusive"](emu, lock)
    assert system.WaitForSingleObject(emu, thread, 1000) == 0
    assert [n for n, _ in marks] == [int(woken)] and emu.u32(lock) == 0
    assert threads._sleepers(emu, variable) == []


def _waiting_on(emu, address, compare, timeout_ms=0xFFFFFFFF):
    """A thread that waits on the address, and marks what the wait gives."""
    code = Code(emu).push(timeout_ms).push(4).push(compare).push(address).call("WaitOnAddress")
    code.raw(b"\x50").call("Mark").raw(b"\x31\xC0\xC2\x04\x00")  # push eax; ...; xor eax, eax; ret 4
    return threads.CreateThread(emu, 0, 0, code.place(), 0, 0, 0)


def test_threads_wait_on_an_address_until_they_are_woken():
    emu, marks = machine(), []
    marking(emu, marks)
    value, same, other = (emu.alloc_bytes(struct.pack("<I", n)) for n in (7, 7, 8))
    _waiting_on(emu, value, other)
    threads.Sleep(emu, 1)
    assert [n for n, _ in marks] == [1]  # the values differ, so it doesn't wait
    handles = [_waiting_on(emu, value, same) for _ in range(3)]
    threads.Sleep(emu, 100)
    emu.put_u32(value, 8)
    threads.Sleep(emu, 100)
    assert len(marks) == 1  # a new value doesn't wake them
    emu.handlers["WakeByAddressSingle"][0](emu, value)
    threads.Sleep(emu, 1)
    assert len(marks) == 2
    emu.handlers["WakeByAddressAll"][0](emu, value)
    assert [system.WaitForSingleObject(emu, handle, 1000) for handle in handles] == [0, 0, 0]
    assert [n for n, _ in marks] == [1, 1, 1, 1] and threads._sleepers(emu, value) == []


def test_a_wait_on_an_address_times_out():
    emu, marks = machine(), []
    marking(emu, marks)
    value = emu.alloc_bytes(bytes(4))
    begun = clock.now(emu)
    assert system.WaitForSingleObject(emu, _waiting_on(emu, value, value, 50), 1000) == 0
    assert [n for n, _ in marks] == [0] and clock.now(emu) - begun >= 50_000
    assert threads._sleepers(emu, value) == []
    assert threads.WaitOnAddress(emu, value, value, 3, 0) == 0 and emu.last_error == threads.ERROR_INVALID_PARAMETER


def test_a_thread_whose_slice_ran_out_still_sleeps(monkeypatch):
    """A thread whose slice runs out in its own code isn't at a stub, so the first wait it reaches afterwards is a new
    one: its Sleep(1000) lasts a second, and doesn't return at once as a Sleep that has ended does."""
    monkeypatch.setattr(threads, "SLICE", 1000)
    emu = Emulator()
    times = []
    emu.handlers["Mark"] = (lambda e: times.append(clock.now(e)) or 0, 0)
    count_down = b"\xB9" + struct.pack("<I", 2500) + b"\x49\x75\xFD"  # mov ecx, 2500; dec ecx; jnz
    second = (Code(emu).call("Mark").raw(count_down).push(1000).call("Sleep").call("Mark").raw(b"\x31\xC0\xC2\x04\x00").place())
    handle = threads.CreateThread(emu, 0, 0, second, 0, 0, 0)
    assert system.WaitForSingleObject(emu, handle, 5000) == 0
    assert len(times) == 2 and times[1] - times[0] >= 1_000_000


@pytest.mark.parametrize("enter, leave, held, taken", [
    ("EnterCriticalSection", "LeaveCriticalSection", 8, 1),  # RecursionCount
    ("AcquireSRWLockShared", "ReleaseSRWLockShared", 0, None)])
def test_a_lock_the_first_thread_waited_for_is_taken_once(enter, leave, held, taken):
    """Another thread holds the lock when the first thread asks for it, and is about to leave it. The first thread waits, takes it once, and
    one call to leave it frees it."""
    emu = machine()
    lock = emu.alloc(24)
    hold = "AcquireSRWLockExclusive" if taken is None else enter
    if taken is not None:
        threads.InitializeCriticalSection(emu, lock)
    free = emu.read(lock, 24)
    event = emu.handlers["CreateEventA"][0](emu, 0, 0, 0, 0)
    second = (Code(emu).push(lock).call(hold).push(0xFFFFFFFF).push(event).call("WaitForSingleObject")
              .push(lock).call(hold.replace("Acquire", "Release").replace("Enter", "Leave")).raw(b"\xC2\x04\x00").place())
    threads.create(emu, second, 0, 0)
    threads.run_others(emu)
    assert emu.read(lock, 24) != free
    emu.call(Code(emu).push(event).call("SetEvent").push(lock).call(enter).raw(b"\xC3").place())
    if taken is not None:
        assert emu.u32(lock + held) == taken
    emu.call(Code(emu).push(lock).call(leave).raw(b"\xC3").place())
    assert emu.read(lock, 24) == free
