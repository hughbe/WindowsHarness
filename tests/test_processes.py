"""Other processes on the emulated machine (processes.py): a program started with CreateProcess runs in its own
emulator, sharing named kernel objects, shared memory, windows and the clock, and its threads take turns with the
first process's. The child here is a small program made for the test (make_program)."""

import struct

import pytest

from windowsharness import kernel, processes, system, threads, user32, winapi
from windowsharness.emu import Emulator

BASE, TEXT, IMPORTS, DATA = 0x400000, 0x1000, 0x1100, 0x1300


def make_program(code: bytes, imports, data: bytes) -> bytes:
    """A PE32 program with one section: `code` at its entry point, `data` after the import tables. `imports` lists
    KERNEL32.DLL's functions the code calls; IAT(name) gives each one's slot for `call [slot]`."""
    section = bytearray(0x1000)
    section[0:len(code)] = code
    names = b""
    name_rvas = []
    for name in imports:
        name_rvas.append(TEXT + 0x200 + len(names))
        names += b"\0\0" + name.encode() + b"\0" + (b"\0" if len(name) % 2 == 0 else b"")
    dll_rva = TEXT + 0x200 + len(names)
    names += b"KERNEL32.DLL\0"
    lookup = struct.pack(f"<{len(imports) + 1}I", *name_rvas, 0)
    ilt, iat = IMPORTS + 0x40, IMPORTS + 0x40 + len(lookup)
    descriptors = struct.pack("<5I", ilt, 0, 0, dll_rva, iat) + bytes(20)
    for offset, blob in ((IMPORTS, descriptors), (ilt, lookup), (iat, lookup), (TEXT + 0x200, names), (DATA, data)):
        section[offset - TEXT:offset - TEXT + len(blob)] = blob
    file_header = struct.pack("<HHIIIHH", 0x14C, 1, 0, 0, 0, 0xE0, 0x0102)
    optional = struct.pack("<HBBIIIIIIIIIHHHHHHIIIIHHIIIIII", 0x10B, 5, 0, 0x1000, 0, 0, TEXT, TEXT, TEXT, BASE,
                           0x1000, 0x200, 4, 0, 0, 0, 4, 0, 0, 0x2000, 0x200, 0, 2, 0, 0x100000, 0x1000,
                           0x100000, 0x1000, 0, 16)
    directories = bytearray(16 * 8)
    struct.pack_into("<II", directories, 8, IMPORTS, len(descriptors))
    header = struct.pack("<8sIIIIHHI", b".text", 0x1000, TEXT, 0x1000, 0x200, 0, 0, 0) + struct.pack("<I", 0xE0000060)
    dos = bytearray(0x40)
    dos[0:2] = b"MZ"
    struct.pack_into("<I", dos, 0x3C, 0x40)
    head = bytes(dos) + b"PE\0\0" + file_header + optional + bytes(directories) + header
    return head + bytes(0x200 - len(head)) + bytes(section)


IMPORTS_USED = ["OpenEventA", "SetEvent", "OpenFileMappingA", "MapViewOfFile", "GetCurrentProcessId", "ExitProcess"]


def iat(name: str) -> int:
    lookup = 4 * (len(IMPORTS_USED) + 1)
    return BASE + IMPORTS + 0x40 + lookup + 4 * IMPORTS_USED.index(name)


def call(name: str) -> bytes:
    return b"\xFF\x15" + struct.pack("<I", iat(name))


def push(value: int) -> bytes:
    return b"\x68" + struct.pack("<I", value)


# The child: SetEvent(OpenEventA(EVENT_MODIFY_STATE, FALSE, "Child ran")); then in the view of the "Shared" mapping,
# its process ID; then ExitProcess(7).
CHILD = (push(BASE + DATA) + push(0) + push(2) + call("OpenEventA") + b"\x50" + call("SetEvent")
         + push(BASE + DATA + 0x10) + push(0) + push(2) + call("OpenFileMappingA")
         + push(0) + push(0) + push(0) + push(2) + b"\x50" + call("MapViewOfFile") + b"\x89\xC3"  # mov ebx, eax
         + call("GetCurrentProcessId") + b"\x89\x03"  # mov [ebx], eax
         + push(7) + call("ExitProcess"))
CHILD_DATA = b"Child ran\0".ljust(0x10, b"\0") + b"Shared\0"


@pytest.fixture
def emu():
    emu = Emulator()
    emu.files["C:\\WINDOWS\\CHILD.EXE"] = bytearray(make_program(CHILD, IMPORTS_USED, CHILD_DATA))
    emu.programs = {"CHILD.EXE"}
    return emu


def _text(emu, text: str) -> int:
    return emu.alloc_bytes(text.encode() + b"\0")


def test_a_started_program_runs_as_its_own_process(emu):
    event = system.CreateEventA(emu, 0, 1, 0, _text(emu, "Child ran"))
    mapping = winapi.CreateFileMappingA(emu, 0xFFFFFFFF, 0, 4, 0, 0x1000, _text(emu, "Shared"))
    view = winapi.MapViewOfFile(emu, mapping, 2, 0, 0, 0)
    info = emu.alloc(16)
    assert kernel.CreateProcessA(emu, 0, _text(emu, "C:\\WINDOWS\\CHILD.EXE /x"), 0, 0, 0, 0, 0, 0, emu.alloc(68), info)
    process, thread, pid, tid = struct.unpack("<4I", emu.read(info, 16))
    assert pid == 2 and tid >= threads.MAIN_THREAD_ID + processes.THREAD_ID_RANGE
    assert not system.signalled(emu, event)  # it hasn't run yet: it runs when this thread waits
    assert system.WaitForSingleObject(emu, process, system.INFINITE) == system.WAIT_OBJECT_0
    assert system.signalled(emu, event)  # its SetEvent on the event it opened by name
    assert emu.u32(view) == 2  # what it wrote in its own view of the shared memory
    code = emu.alloc(4)
    assert kernel.GetExitCodeProcess(emu, process, code) and emu.u32(code) == 7
    assert ("ProcessExit", 2, 7, None) in emu.events and pid not in processes.processes(emu)


def test_a_program_not_allowed_to_run_is_only_recorded(emu):
    emu.programs = set()
    info = emu.alloc(16)
    assert kernel.CreateProcessA(emu, 0, _text(emu, "C:\\WINDOWS\\CHILD.EXE"), 0, 0, 0, 0, 0, 0, emu.alloc(68), info)
    process = emu.u32(info)
    assert system.signalled(emu, process) and processes.processes(emu) == {1: emu}


def test_open_process_gives_the_process_s_own_handle(emu):
    assert processes.OpenProcess(emu, 0x1F0FFF, 0, 1) and processes.GetCurrentProcessId(emu) == 1
    assert processes.OpenProcess(emu, 0x1F0FFF, 0, 99) == 0


def test_each_process_has_its_own_handle_table(emu):
    """A handle is valid only in its process (DuplicateHandle's documentation; Wine's per-process handle_table): the
    child reaches the parent's event by name, with a handle of its own, or by DuplicateHandle, which makes a new
    handle in the target. Closing a handle takes it from the table at once; the object and its name stay while any
    handle, in any process, refers to it."""
    _, _, pid, _ = processes.create(emu, "C:\\WINDOWS\\CHILD.EXE", "CHILD.EXE")
    child = processes.processes(emu)[pid]
    set_event = winapi.HANDLERS["SetEvent"][0]
    event = system.CreateEventA(emu, 0, 1, 0, _text(emu, "Shared event"))
    assert event not in system.objects(child)
    assert set_event(child, event) == 0 and child.last_error == system.ERROR_INVALID_HANDLE
    opened = winapi.HANDLERS["OpenEventA"][0](child, 2, 0, _text(child, "Shared event"))
    assert opened and system.objects(child)[opened] is system.objects(emu)[event]
    assert set_event(child, opened) and system.signalled(emu, event)
    p_new = emu.alloc(4)
    target = processes.OpenProcess(emu, 0x1F0FFF, 0, pid)
    assert processes.DuplicateHandle(emu, 0xFFFFFFFF, event, target, p_new, 0, 0, processes.DUPLICATE_SAME_ACCESS)
    duplicate = emu.u32(p_new)
    assert duplicate != opened and system.objects(child)[duplicate] is system.objects(emu)[event]
    assert winapi.CloseHandle(emu, event) and event not in system.objects(emu) and set_event(emu, event) == 0
    assert system.CreateEventA(emu, 0, 1, 0, _text(emu, "Shared event")) and emu.last_error == system.ERROR_ALREADY_EXISTS
    winapi.CloseHandle(emu, max(system.objects(emu)))
    winapi.CloseHandle(child, opened)
    assert processes.DuplicateHandle(emu, target, duplicate, 0, 0, 0, 0, processes.DUPLICATE_CLOSE_SOURCE)
    assert duplicate not in system.objects(child)
    assert not [k for k in system._named(emu) if k[1] == "SHARED EVENT"]  # the last handle went, and the name


def test_a_mutex_is_one_mutex_in_every_process(emu):
    """A mutex that only its maker holds has its state in that process's memory (system.MUTEX_TABLE). Another process that
    opens it sees who holds it, and can take it once it is free."""
    wait, release = system.WaitForSingleObject, system.ReleaseMutex
    mutex = system.CreateMutexA(emu, 0, 1, _text(emu, "One"))
    assert emu.u32(system.MUTEX_TABLE + mutex - system.FIRST_HANDLE) and wait(emu, mutex, 0) == 0  # held twice
    _, _, pid, _ = processes.create(emu, "C:\\WINDOWS\\CHILD.EXE", "CHILD.EXE")
    child = processes.processes(emu)[pid]
    threads._state(child)["current"] = max(threads._state(child)["threads"])  # as its own first thread calls
    opened = winapi.HANDLERS["OpenMutexA"][0](child, 2, 0, _text(child, "One"))
    assert opened and not emu.u32(system.MUTEX_TABLE + mutex - system.FIRST_HANDLE)
    assert not child.u32(system.MUTEX_TABLE + opened - system.FIRST_HANDLE)
    assert not system.signalled(child, opened) and release(child, opened) == 0
    assert child.last_error == system.ERROR_NOT_OWNER
    assert release(emu, mutex) and not system.signalled(child, opened)
    assert release(emu, mutex) and wait(child, opened, 0) == 0 and not system.signalled(emu, mutex)


def test_a_snapshot_lists_the_machine_s_processes(emu):
    """CreateToolhelp32Snapshot, Process32First and Process32Next: as they were when it was made, then
    ERROR_NO_MORE_FILES; ERROR_BAD_LENGTH when dwSize is too small."""
    first, following = (winapi.HANDLERS[f"Process32{name}"][0] for name in ("First", "Next"))
    processes.create(emu, "C:\\WINDOWS\\CHILD.EXE", "CHILD.EXE")
    snapshot, entry = processes.CreateToolhelp32Snapshot(emu, processes.TH32CS_SNAPPROCESS, 0), emu.alloc(0x22C)
    assert first(emu, snapshot, entry) == 0 and emu.last_error == 24
    emu.put_u32(entry, 0x128)
    assert first(emu, snapshot, entry) and emu.u32(entry + 8) == 1 and emu.u32(entry) == 0x128
    assert following(emu, snapshot, entry) and (emu.u32(entry + 8), emu.cstr(entry + 36)) == (2, b"CHILD.EXE")
    assert following(emu, snapshot, entry) == 0 and emu.last_error == 18
    emu.put_u32(entry, 0x22C)
    assert winapi.HANDLERS["Process32FirstW"][0](emu, snapshot, entry) and emu.u32(entry + 8) == 1
    assert winapi.CloseHandle(emu, snapshot) and first(emu, snapshot, entry) == 0


def test_a_process_that_ends_closes_its_handles(emu):
    """ExitProcess: "All of the object handles opened by the process are closed." A named object that only the
    ended process held goes, and its name with it, so opening it by name fails with ERROR_FILE_NOT_FOUND (MAPI's
    notification engine finds a process gone this way); one that another process also holds stays."""
    open_semaphore = winapi.HANDLERS["OpenSemaphoreA"][0]
    _, _, pid, _ = processes.create(emu, "C:\\WINDOWS\\CHILD.EXE", "CHILD.EXE")
    child = processes.processes(emu)[pid]
    alone = system.CreateSemaphoreA(child, 0, 0, 10, _text(child, "Child's alone"))
    shared = system.CreateSemaphoreA(child, 0, 0, 10, _text(child, "Child's shared"))
    kept = open_semaphore(emu, 2, 0, _text(emu, "Child's shared"))
    assert alone and shared and kept
    processes.end(emu, child, 0)
    assert not system.objects(child)
    assert open_semaphore(emu, 2, 0, _text(emu, "Child's alone")) == 0 and emu.last_error == 2
    assert open_semaphore(emu, 2, 0, _text(emu, "Child's shared")) and system.objects(emu)[kept]["refs"] == 2


def test_duplicating_the_current_process_and_thread_gives_real_handles(emu):
    """DuplicateHandle "converts" GetCurrentProcess's and GetCurrentThread's pseudo handles "to a real handle"."""
    p = emu.alloc(4)
    assert processes.DuplicateHandle(emu, 0xFFFFFFFF, 0xFFFFFFFF, 0xFFFFFFFF, p, 0, 0, 2)
    process = emu.u32(p)
    assert process != 0xFFFFFFFF and processes.process_of_handle(emu, process) is emu
    assert processes.DuplicateHandle(emu, 0xFFFFFFFF, 0xFFFFFFFE, 0xFFFFFFFF, p, 0, 0, 2)
    assert threads.by_handle(emu, emu.u32(p)) is threads.current(emu)
    assert emu.u32(p) != 0xFFFFFFFE and system.objects(emu)[emu.u32(p)]["kind"] == "thread"


# ----- waits and timers, per thread ---------------------------------------------------------------------------


def test_a_wait_that_does_not_wait_still_takes_what_it_finds(emu):
    """MsgWaitForMultipleObjects with no timeout: a signalled auto-reset event is reset by the wait, as any wait's."""
    event = system.CreateEventA(emu, 0, 0, 1, 0)
    handles = emu.alloc_bytes(struct.pack("<I", event))
    assert user32.MsgWaitForMultipleObjects(emu, 1, handles, 0, 0, 0xFF) == 0
    assert user32.MsgWaitForMultipleObjects(emu, 1, handles, 0, 0, 0xFF) == 0x102  # WAIT_TIMEOUT


def test_a_message_wait_wakes_only_for_input_that_came_after_the_queue_was_looked_at(emu):
    """MsgWaitForMultipleObjects ends for input only when it came after the thread last looked at its queue
    (PeekMessage, GetMessage, GetQueueStatus), as its documentation says: a message left in the queue doesn't
    end it."""
    event = system.CreateEventA(emu, 0, 0, 0, 0)
    handles = emu.alloc_bytes(struct.pack("<I", event))
    hwnd = user32.CreateWindowExA(emu, 0, _text(emu, "STATIC"), 0, 0, 0, 0, 10, 10, 0, 0, 0, 0)
    user32.PostMessageA(emu, hwnd, 0x400, 1, 0)
    user32.PostMessageA(emu, hwnd, 0x400, 2, 0)
    assert user32.MsgWaitForMultipleObjects(emu, 1, handles, 0, 0, 0xFF) == 1  # new input
    msg = emu.alloc(28)
    assert user32.PeekMessageA(emu, msg, 0, 0, 0, 1) and emu.u32(msg + 8) == 1
    assert user32.MsgWaitForMultipleObjects(emu, 1, handles, 0, 0, 0xFF) == 0x102  # the second is no longer new
    assert user32.GetQueueStatus(emu, user32.QS_POSTMESSAGE) == user32.QS_POSTMESSAGE << 16
    user32.PostMessageA(emu, hwnd, 0x400, 3, 0)
    assert user32.GetQueueStatus(emu, user32.QS_POSTMESSAGE) == (user32.QS_POSTMESSAGE << 16) | user32.QS_POSTMESSAGE
    assert user32.MsgWaitForMultipleObjects(emu, 1, handles, 0, 0, 0xFF) == 0x102  # GetQueueStatus looked
    user32.PostMessageA(emu, hwnd, 0x400, 4, 0)
    assert user32.MsgWaitForMultipleObjects(emu, 1, handles, 0, 0, 0xFF) == 1


def test_a_peek_for_some_kinds_leaves_the_others_new(emu):
    """PeekMessage with PM_QS_PAINT looks only at paint: a posted message stays new for MsgWaitForMultipleObjects."""
    event = system.CreateEventA(emu, 0, 0, 0, 0)
    handles = emu.alloc_bytes(struct.pack("<I", event))
    hwnd = user32.CreateWindowExA(emu, 0, _text(emu, "STATIC"), 0, 0, 0, 0, 10, 10, 0, 0, 0, 0)
    user32.PostMessageA(emu, hwnd, 0x400, 1, 0)
    msg = emu.alloc(28)
    user32.PeekMessageA(emu, msg, 0, 0, 0, user32.QS_PAINT << 16)  # PM_QS_PAINT, PM_NOREMOVE
    assert user32.MsgWaitForMultipleObjects(emu, 1, handles, 0, 0, user32.QS_POSTMESSAGE) == 1


def test_a_timer_wakes_only_its_window_s_thread(emu):
    from windowsharness import clock

    hwnd = user32.CreateWindowExA(emu, 0, _text(emu, "STATIC"), 0, 0, 0, 0, 10, 10, 0, 0, 0, 0)
    user32.SetTimer(emu, hwnd, 1, 10, 0)
    clock.advance(emu, 20_000)
    assert user32.GetQueueStatus(emu, user32.QS_TIMER)  # this thread's window
    user32.windows(emu)[hwnd].thread = 0x999  # as if another thread had made it
    assert not user32.GetQueueStatus(emu, user32.QS_TIMER)


def test_a_message_s_data_is_copied_to_the_other_process(emu):
    """As Windows copies them: WM_COPYDATA's block and the text of WM_SETTEXT go into the receiving process, and
    WM_GETTEXT's text comes back to the sender's buffer."""
    _, _, pid, _ = processes.create(emu, "C:\\WINDOWS\\CHILD.EXE", "CHILD.EXE")
    child = processes.processes(emu)[pid]
    data = emu.alloc_bytes(b"-Embedding\0")
    copy = emu.alloc_bytes(struct.pack("<III", 0x1234, 11, data))
    there, back = processes._marshal_message(emu, child, processes.WM_COPYDATA, 0, copy)
    tag, size, block = struct.unpack("<III", child.read(there, 12))
    assert back is None and (tag, size) == (0x1234, 11) and child.read(block, 11) == b"-Embedding\0"
    there, _ = processes._marshal_message(emu, child, processes.WM_SETTEXT, 0, _text(emu, "Title"))
    assert child.cstr(there) == b"Title"
    buffer = emu.alloc(16)
    there, back = processes._marshal_message(emu, child, processes.WM_GETTEXT, 16, buffer)
    child.write(there, b"Hello\0")
    back(5)
    assert emu.cstr(buffer) == b"Hello"


def test_a_process_started_on_a_japanese_machine_has_its_code_page(emu):
    """The ANSI code page is the machine's system locale's, so a process another starts has it too: GetACP gives
    932 in it, and IsDBCSLeadByte answers for 932 there (codepages.set_ansi_code_page)."""
    from windowsharness import codepages
    from windowsharness.winapi import HANDLERS

    codepages.set_ansi_code_page(emu, 932)
    _, _, pid, _ = processes.create(emu, "C:\\WINDOWS\\CHILD.EXE", "CHILD.EXE")
    child = processes.processes(emu)[pid]
    assert HANDLERS["GetACP"][0](child) == 932
    assert HANDLERS["IsDBCSLeadByte"][0](child, 0x8C) == 1
    assert not any(name in child.fast_routes for name in codepages.DBCS_ROUTINES)


def test_a_process_reads_the_machine_s_clock_through_python(emu):
    """The x86 routine for GetTickCount reads the clock in its own process's memory, and the machine's clock is in
    the first process's: a child's calls go to the Python handler (clock.py)."""
    from windowsharness import clock, winapi

    _, _, pid, _ = processes.create(emu, "C:\\WINDOWS\\CHILD.EXE", "CHILD.EXE")
    child = processes.processes(emu)[pid]
    assert "GetTickCount" in emu.fast_routes
    assert not set(winapi.CLOCK_ROUTINES) & set(child.fast_routes)
    clock.advance(emu, 7_000)
    now = clock.ticks(emu)
    assert winapi.GetTickCount(child) == now and winapi.GetTickCount(emu) == now + 1
