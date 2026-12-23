"""Other processes on the emulated machine. A program that starts another program (CreateProcess, WinExec) gets it
run when the run allows that program: emu.programs holds the file names (upper case) a run may start, each one
approved to run in the emulator. Any other program is only recorded, and ends at once (kernel.py).

Each process has its own emulator: its own address space, modules, heap, file handles, window classes and
threads. They share the machine:
- the file system (with its open files' sharing and byte-range locks) and the registry;
- kernel objects and their names; each process has its own handle table, so a handle is valid only in the process
  that holds it, and DuplicateHandle makes a handle in another (system.py);
- shared memory: every view of a file mapping maps the same memory;
- windows, their message queues, atoms and registered window messages;
- the network (network.py);
- the clock.

The threads of every process run one at a time on the one CPU. When a thread waits, the other threads of its
process get a turn, then those of the other processes. A process's first thread runs as any other thread does, so
it can wait for another process. A thread that waits inside a callback (a window procedure, a dialog's loop) parks
on a host thread of its own (threads.py), so the first process's main thread, which runs the driver, goes on while
it waits.

A process ends when:
- it calls ExitProcess;
- its last thread ends;
- one of its threads fails. An unhandled exception ends only that process, as on Windows.
Its process handle is then signalled and its windows go.

A message sent to another thread's window, in this process or another, waits until that thread retrieves messages,
and the sender waits for it, running the messages sent to it meanwhile, as Windows does (Microsoft's SendMessage;
Wine's server/queue.c): user32.send_to_thread."""

from __future__ import annotations

import struct
from typing import Callable, Dict, Optional, Tuple

from . import clock, codepages, leaf64, network, system, threads, winapi
from .emu import EmuError
from .winapi import api

STILL_ACTIVE = 259
FIRST_PROCESS_ID = 1
THREAD_ID_RANGE = 0x1000  # each process's thread ids start this far after the last one's
HWND_RANGE = 0x100000  # and its window handles

# emu.state entries every process shares, with what each starts as
SHARED_STATE: Dict[str, Callable[[], object]] = {
    "registry": dict,
    "kernel_objects": dict,
    "kernel_counter": lambda: [0x5000],
    "directories": set,
    "file_attributes": dict,
    "file_spelling": dict,
    "file_times": dict,
    "atoms": dict,
    "window_messages": dict,
    "network": dict,
    "file_locks": dict,
    "file_opens": dict,
    "com_classes": dict,
    "password_cache": dict,
    # what Windows Installer has installed and published (msi.py)
    "published_components": dict,
    "published_app_data": dict,
    "installed_products": dict,
    "installed_features": dict,
    "other_features": dict,
    "feature_files": dict,
    "product_properties": dict,
    "product_users": dict,
    "components": set,  # what is installed on top of Windows (winapi.install_component)
}
# Emulator attributes every process shares: the DLLs a run lets programs load, and the programs it lets them start
SHARED_ATTRIBUTES = ("new_memory", "libraries", "data_libraries", "type_libraries", "programs", "windows_directory",
                     "system_directory")


def machine(emu) -> dict:
    """The machine a process runs on: {"processes": {process id: emulator}, "objects": {process id: its kernel
    object}}."""
    m = emu.__dict__.get("machine")
    if m is None:
        m = emu.machine = {"processes": {FIRST_PROCESS_ID: emu}, "objects": {}, "next_id": FIRST_PROCESS_ID + 1}
    return m


def process_id(emu) -> int:
    return emu.__dict__.get("process_id", FIRST_PROCESS_ID)


def processes(emu) -> Dict[int, object]:
    return machine(emu)["processes"]


def may_run(emu, path: str) -> bool:
    return path.replace("/", "\\").rsplit("\\", 1)[-1].upper() in getattr(emu, "programs", ())


def process_object(emu, pid: int) -> dict:
    """The kernel object of process `pid`, which every handle to it, in any process, refers to."""
    objects = machine(emu)["objects"]
    if pid not in objects:
        objects[pid] = dict(kind="process", name=None, refs=0, signalled=False, exit_code=STILL_ACTIVE, pid=pid)
    return objects[pid]


def _process_handle(emu, pid: int) -> int:
    """A new handle in this process's table to process `pid`."""
    return system.add_handle(emu, process_object(emu, pid))


def create(emu, path: str, command: str) -> Tuple[int, int, int, int]:
    """Start the program at `path` (in the machine's file system) as a new process, with `command` as its command
    line. Its first thread starts at the program's entry point when the threads next take turns. Returns
    (process handle, thread handle, process id, thread id), as CreateProcess gives them."""
    from . import user32
    from .emu import Emulator

    m = machine(emu)
    pid = m["next_id"]
    m["next_id"] += 1
    child = Emulator(data=bytes(emu.files[path]))
    child.machine = m
    child.process_id = pid
    child.clock_root = emu.__dict__.get("clock_root") or emu
    for name in {**winapi.CLOCK_ROUTINES, **leaf64.CLOCK_ROUTINES}:  # they read the clock in their own process's memory
        child.fast_routes.pop(name, None)
    child.thread_id_base = threads.MAIN_THREAD_ID + THREAD_ID_RANGE * (pid - FIRST_PROCESS_ID)
    child.files = emu.files
    child.messages = emu.messages
    for name in SHARED_ATTRIBUTES:
        if hasattr(emu, name):
            setattr(child, name, getattr(emu, name))
    for key, make in SHARED_STATE.items():
        child.state[key] = emu.state.setdefault(key, make())
    if "ansi_code_page" in emu.state:  # the machine's system locale, every process's
        codepages.set_ansi_code_page(child, emu.state["ansi_code_page"])
    mine, theirs = user32._state(emu), user32._state(child)
    theirs["windows"], theirs["queue"], theirs["sent"] = mine["windows"], mine["queue"], user32._sent(emu)
    theirs["next_hwnd"] = mine["next_hwnd"] + HWND_RANGE * (pid - FIRST_PROCESS_ID)
    child.command_line = command.encode("cp1252")
    child.module_path = path.encode("cp1252")
    child.module_names = (path.rsplit("\\", 1)[-1].rsplit(".", 1)[0].upper(),)
    child.hardware_exceptions = emu.hardware_exceptions
    child.run_modal_dialogs = getattr(emu, "run_modal_dialogs", False)
    child.uncounted_over = emu.uncounted_over
    child.windows_fpu()
    if "windows_version" in emu.__dict__:  # the machine's Windows, which every process reports
        winapi.report_windows(child, emu.windows_version)
    m["processes"][pid] = child
    if "system_heap" in m:  # Windows 95's shared heap, which every process sees
        winapi.system_heap(child)
    handle = _process_handle(emu, pid)
    first = threads.create(child, child.base + child.pe.OPTIONAL_HEADER.AddressOfEntryPoint, 0, 0)
    # Windows' loader maps the DLLs the program imports, and runs their DllMains, before its entry point runs; if
    # one fails, the process ends with STATUS_DLL_INIT_FAILED.
    for dll in getattr(child.pe, "DIRECTORY_ENTRY_IMPORT", []):
        name = dll.dll.decode().upper()
        on_host = getattr(child, "libraries", {}).get(name)
        if on_host and not child.module_named(name) and not winapi.load_library_now(child, name, on_host):
            emu.events.append(("CreateProcess", path, command, pid, first.id))
            end(emu, child, 0xC0000142)
            return handle, system.add_handle(emu, first.obj), pid, first.id
    emu.events.append(("CreateProcess", path, command, pid, first.id))
    return handle, system.add_handle(emu, first.obj), pid, first.id


def _threads_of(other):
    return [t for t in threads.all_threads(other) if t.id != threads.MAIN_THREAD_ID]


def end(emu, other, code: int, failure: Optional[EmuError] = None) -> None:
    """Process `other` has ended with `code`: its handle is signalled, its windows and queued messages go, and its
    handles are closed. Microsoft's ExitProcess: "All of the object handles opened by the process are closed." An
    object goes with the last handle to it, and its name with it, so another process can no longer open it by name
    (Wine's server: process_killed calls close_process_handles)."""
    from . import user32

    pid = process_id(other)
    if processes(emu).pop(pid, None) is None:
        return
    threads.end_parked(other)  # Windows ends every thread of a process that ends
    obj = process_object(emu, pid)
    obj["signalled"], obj["exit_code"] = True, code
    ids = {t.id for t in threads.all_threads(other)}
    ws = user32.windows(emu)
    for hwnd in [h for h, w in ws.items() if w.process == pid]:
        del ws[hwnd]
    queue = user32._state(emu)["queue"]
    queue[:] = [e for e in queue if user32._queue_thread(emu, e) not in ids]
    winapi.release_locks(emu, pid)
    for handle in list(system.objects(other)):
        system.close(other, handle)
    for sock in other.state.get("sockets", {}).values():
        network.unbind(emu, sock)
    emu.events.append(("ProcessExit", pid, code, str(failure) if failure is not None else None))


def run_others(emu, ready: Optional[Callable[[], bool]] = None) -> bool:
    """Give the threads of the machine's other processes a turn, until `ready()` holds. True if any ran."""
    m = emu.__dict__.get("machine")
    if not m or len(m["processes"]) < 2:
        return False
    ran = False
    for pid, other in list(m["processes"].items()):
        if other is emu:
            continue
        me = threads.current(other)
        for t in _threads_of(other):
            if ready is not None and ready():
                return ran
            if pid not in m["processes"] or not threads._runnable(t, me):
                continue
            ran = True
            try:
                threads.run_thread(other, t)
            except EmuError as exc:
                if exc.kind == "exit":
                    end(emu, other, getattr(other, "exit_code", 0))
                else:
                    end(emu, other, 0xC0000005, exc)
                break
        # The first process's main thread is the driver's, which is never "done": it ends only by ExitProcess.
        if pid in m["processes"] and pid != FIRST_PROCESS_ID and all(t.state == "done" for t in _threads_of(other)):
            end(emu, other, _threads_of(other)[-1].exit_code if _threads_of(other) else 0)
    return ran


def _others_due(emu) -> Optional[int]:
    """When something is next due in another process: its timers, sleeps and timed waits."""
    m = emu.__dict__.get("machine")
    if not m or len(m["processes"]) < 2:
        return None
    due = [d for other in m["processes"].values() if other is not emu
           for source in clock.DUE_SOURCES if source is not _others_due
           for d in (source(other),) if d is not None]
    return min(due) if due else None


clock.DUE_SOURCES.append(_others_due)


def send(emu, win, msg: int, wparam: int, lparam: int) -> int:
    """SendMessage to a window of another process: the data the message points to is copied there
    (_marshal_message), and the thread that made the window runs it when it next retrieves messages, as any message
    sent between threads (user32.send_to_thread)."""
    from . import user32

    other = processes(emu).get(win.process)
    if other is None:
        return 0
    lparam, copy_back = _marshal_message(emu, other, msg, wparam, lparam)
    result = user32.send_to_thread(emu, other, win, msg, wparam, lparam)
    if copy_back is not None:
        copy_back(result)
    return result


WM_SETTEXT, WM_GETTEXT, WM_COPYDATA = 0x000C, 0x000D, 0x004A


def _marshal_message(emu, other, msg: int, wparam: int, lparam: int):
    """The lParam a message sent to another process's window carries there, as Windows copies it for the messages
    whose lParam points to data (WM_COPYDATA, WM_SETTEXT, WM_GETTEXT), and what to copy back afterwards. Other
    messages' lParams go as they are."""
    if msg == WM_COPYDATA and lparam:
        data, size, p = struct.unpack("<III", emu.read(lparam, 12))
        block = other.alloc_bytes(emu.read(p, size) if size else b"\0") if size else 0
        return other.alloc_bytes(struct.pack("<III", data, size, block)), None
    if msg == WM_SETTEXT and lparam:
        return other.alloc_bytes(emu.cstr(lparam) + b"\0"), None
    if msg == WM_GETTEXT and lparam and wparam:
        block = other.alloc(wparam)

        def back(result):
            emu.write(lparam, other.read(block, min(wparam, result + 1)))

        return block, back
    return lparam, None


# ----- the calls -------------------------------------------------------------------------------------------------


@api("GetCurrentProcessId", 0)
def GetCurrentProcessId(emu):
    return process_id(emu)


@api("OpenProcess", 3)
def OpenProcess(emu, access, inherit, pid):
    if pid not in processes(emu):
        emu.last_error = 87  # ERROR_INVALID_PARAMETER: no such process
        return 0
    return _process_handle(emu, pid)


TH32CS_SNAPPROCESS, INVALID_HANDLE = 0x2, 0xFFFFFFFF


@api("CreateToolhelp32Snapshot", 2)
def CreateToolhelp32Snapshot(emu, flags, pid):
    """A snapshot of the machine's processes (TH32CS_SNAPPROCESS), as they are now: each one's id, number of threads and
    program. The other kinds (heaps, modules, threads) aren't made here."""
    if flags & 0xFF != TH32CS_SNAPPROCESS:
        raise EmuError("unsupported", f"CreateToolhelp32Snapshot(0x{flags:X})")
    found = [(number, len([t for t in threads.all_threads(other) if t.state != "done"]),
              winapi.module_file_name(other, 0).rsplit(b"\\", 1)[-1]) for number, other in processes(emu).items()]
    return system.add_handle(emu, dict(kind="snapshot", name=None, refs=0, processes=found, next=0))


def _next_process(emu, handle: int, entry: int, first: bool, wide: bool) -> int:
    """Process32First and Process32Next: a PROCESSENTRY32, whose dwSize the caller has set."""
    snapshot = system.objects(emu).get(handle)
    if snapshot is None or snapshot["kind"] != "snapshot":
        emu.last_error = 6  # ERROR_INVALID_HANDLE
        return 0
    # dwSize, cntUsage, th32ProcessID, th32DefaultHeapID, th32ModuleID, cntThreads, th32ParentProcessID,
    # pcPriClassBase, dwFlags, szExeFile[MAX_PATH]
    layout = "<IIIIIIIiI" if emu.pointer_size == 4 else "<III4xQIIIiI"
    size = struct.calcsize(layout) + 260 * (2 if wide else 1)
    if emu.u32(entry) < size:
        emu.last_error = 24  # ERROR_BAD_LENGTH
        return 0
    if first:
        snapshot["next"] = 0
    if snapshot["next"] >= len(snapshot["processes"]):
        emu.last_error = 18  # ERROR_NO_MORE_FILES
        return 0
    pid, count, name = snapshot["processes"][snapshot["next"]]
    snapshot["next"] += 1
    emu.write(entry + 4, struct.pack(layout, 0, 0, pid, 0, 0, count, 0, 8, 0)[4:])
    text = name[:259] + b"\0"
    emu.write(entry + struct.calcsize(layout), text.decode("cp1252").encode("utf-16-le") if wide else text)
    return 1


for _name, _first in (("Process32First", True), ("Process32Next", False)):
    for _suffix, _wide in (("", False), ("W", True)):
        winapi.HANDLERS[_name + _suffix] = (
            lambda emu, handle, entry, first=_first, wide=_wide: _next_process(emu, handle, entry, first, wide), 2)


def process_of_handle(emu, handle: int):
    """The emulator of the process a process handle names (the pseudo-handle -1: this one), or None."""
    if handle == 0xFFFFFFFF:
        return emu
    obj = system.objects(emu).get(handle)
    if obj is None or obj["kind"] != "process":
        return None
    return processes(emu).get(obj.get("pid"))


DUPLICATE_CLOSE_SOURCE, DUPLICATE_SAME_ACCESS = 1, 2


@api("DuplicateHandle", 7)
def DuplicateHandle(emu, src_process, handle, dst_process, p_handle, access, inherit, options):
    """A new handle in the target process's table that "refers to the same object as the original handle", valid in
    the target process (DuplicateHandle's documentation). A file's new handle is to the same open file, so the two
    share its position. The pseudo handles of the current process and thread become real handles to them.
    DUPLICATE_CLOSE_SOURCE closes the source handle "regardless of any error status"; with it, the target process
    may be NULL, and nothing is duplicated."""
    source, target = process_of_handle(emu, src_process), process_of_handle(emu, dst_process)
    if source is None or (target is None and not (dst_process == 0 and options & DUPLICATE_CLOSE_SOURCE)):
        if source is not None and options & DUPLICATE_CLOSE_SOURCE:
            winapi.CloseHandle(source, handle)
        emu.last_error = 6  # ERROR_INVALID_HANDLE
        return 0
    if target is None:
        winapi.CloseHandle(source, handle)
        return 1
    if handle in source.handles:
        new = winapi._open(target, source.handles[handle][0])
        target.handles[new] = source.handles[handle]  # the same open file, so the same position
        opens = winapi.file_opens(emu).get(source.handles[handle][0].upper(), [])
        mine = next((o for o in opens if o[0] == process_id(source) and o[1] == handle), None)
        if mine is not None:
            opens.append((process_id(target), new, mine[2], mine[3]))
        if options & DUPLICATE_CLOSE_SOURCE:
            winapi._close_file(source, handle)
    elif handle == 0xFFFFFFFE:  # the source's current thread
        new = system.add_handle(target, threads.thread_object(threads.current(source)))
    elif handle == 0xFFFFFFFF:  # the source process
        new = system.add_handle(target, process_object(emu, process_id(source)))
    elif handle in system.objects(source):
        new = system.add_handle(target, system.objects(source)[handle])
        if options & DUPLICATE_CLOSE_SOURCE:
            system.close(source, handle)
    else:
        emu.last_error = 6
        return 0
    if p_handle:
        emu.put_ptr(p_handle, new)
    return 1


@api("TerminateProcess", 2)
def TerminateProcess(emu, handle, code):
    """Ends the process at once. A program that terminates itself ends the run, as ExitProcess does; the EmuError's
    `caller` is the address the call returns to, which says what ended the program."""
    obj = system.objects(emu).get(handle)
    if handle == 0xFFFFFFFF or obj is process_object(emu, process_id(emu)):
        emu.exit_code = code
        ended = EmuError("exit", f"TerminateProcess({code})", 0)
        ended.caller = emu.u32(emu.reg("esp"))
        raise ended
    if obj is None or obj["kind"] != "process":
        emu.last_error = 6  # ERROR_INVALID_HANDLE
        return 0
    other = processes(emu).get(obj.get("pid"))
    if other is not None:
        for t in _threads_of(other):
            t.state, t.exit_code = "done", code
        end(emu, other, code)
    return 1
