"""What Office 2021 uses of Windows beyond what Office 2019 does. On a 32-bit and on a 64-bit machine."""

import struct
import uuid

import pytest

from test_win10_libraries import call, emu, wide  # noqa: F401 - the machine
from test_win7_libraries import text
from windowsharness import filesystem, winapi


def test_a_set_up_begun_and_completed_gives_its_context(emu):
    once, pending, out = emu.alloc_bytes(bytes(8)), emu.alloc(4), emu.alloc(8)
    begin = lambda flags: call(emu, "InitOnceBeginInitialize", once, flags, pending, out)  # noqa: E731
    assert begin(1) == 0  # INIT_ONCE_CHECK_ONLY: nothing has begun
    assert begin(0) == 1 and emu.u32(pending) == 1
    assert begin(1) == 0
    assert call(emu, "InitOnceComplete", once, 4, 0) == 1  # INIT_ONCE_INIT_FAILED: the next caller tries again
    assert begin(0) == 1 and emu.u32(pending) == 1
    assert call(emu, "InitOnceComplete", once, 0, 0x1231) == 0  # the context's low bits are Windows' own
    assert call(emu, "InitOnceComplete", once, 0, 0x1230) == 1
    for flags in (0, 1):
        emu.put_u32(pending, 7)
        assert begin(flags) == 1 and emu.u32(pending) == 0 and emu.ptr(out) == 0x1230
    assert call(emu, "InitOnceComplete", once, 0, 0x1230) == 0


def test_a_parallel_set_up_is_kept_from_the_first_to_complete(emu):
    once, pending, out = emu.alloc_bytes(bytes(8)), emu.alloc(4), emu.alloc(8)
    for _ in range(2):
        assert call(emu, "InitOnceBeginInitialize", once, 2, pending, out) == 1 and emu.u32(pending) == 1
    assert call(emu, "InitOnceBeginInitialize", once, 0, pending, out) == 0  # begun with INIT_ONCE_ASYNC
    assert call(emu, "InitOnceComplete", once, 2, 0x100) == 1
    assert call(emu, "InitOnceComplete", once, 2, 0x200) == 0
    assert call(emu, "InitOnceBeginInitialize", once, 2, pending, out) == 1 and emu.ptr(out) == 0x100


def test_a_known_folder_is_the_shells_folder(emu):
    folder, out = emu.alloc_bytes(uuid.UUID("f1b32785-6fba-4fcf-9d55-7b8e7f157091").bytes_le), emu.alloc(8)
    path = "C:\\WINDOWS\\Local Settings\\Application Data"
    if not filesystem.is_dir(emu, path.upper()):
        assert call(emu, "SHGetKnownFolderPath", folder, 0, 0, out) == 0x80070002 and emu.ptr(out) == 0
    for flags in (0x4000, 0x8000, 0, 0x400):  # not checked, made, then there, and its default path
        assert call(emu, "SHGetKnownFolderPath", folder, flags, 0, out) == 0
        assert wide(emu, emu.ptr(out), len(path) + 1) == path + "\0"


def test_a_programs_native_path_names_its_volume(emu):
    buffer, process = emu.alloc(600), call(emu, "GetCurrentProcess")
    path = winapi.module_file_name(emu, 0).decode("cp1252")
    native = "\\Device\\HarddiskVolume1" + path[2:]
    assert call(emu, "K32GetProcessImageFileNameW", process, buffer, 300) == len(native)
    assert wide(emu, buffer, len(native) + 1) == native + "\0"
    assert call(emu, "K32GetProcessImageFileNameW", process, buffer, len(native)) == 0 and emu.last_error == 122


def test_the_multithreaded_apartment_can_be_kept_without_a_thread(emu):
    iid, out, cookie = emu.alloc_bytes(uuid.UUID("000001ce-0000-0000-c000-000000000046").bytes_le), emu.alloc(8), emu.alloc(8)
    assert call(emu, "CoGetObjectContext", iid, out) == 0x800401F0
    assert call(emu, "CoIncrementMTAUsage", cookie) == 0
    assert call(emu, "CoGetObjectContext", iid, out) == 0
    assert call(emu, "CoDecrementMTAUsage", emu.ptr(cookie)) == 0
    assert call(emu, "CoGetObjectContext", iid, out) == 0x800401F0
    assert call(emu, "CoDecrementMTAUsage", emu.ptr(cookie)) == 0x80070057


def test_a_basic_search_leaves_out_the_short_names(emu):
    for name in ("A.TXT", "B.TXT"):
        emu.files["C:\\SEARCH\\" + name] = bytearray(b"x")
    pattern, data = text(emu, "C:\\SEARCH\\*.TXT"), emu.alloc(600)
    for level, short in ((0, "A.TXT"), (1, "")):
        handle = call(emu, "FindFirstFileExW", pattern, level, data, 0, 0, 2)
        assert wide(emu, data + 44, 6) == "A.TXT\0" and wide(emu, data + 564, 14).split("\0")[0] == short
        assert call(emu, "FindNextFileW", handle, data) == 1
        assert wide(emu, data + 44, 6) == "B.TXT\0" and bool(emu.u16(data + 564)) == bool(short)
        assert call(emu, "FindNextFileW", handle, data) == 0 and call(emu, "FindClose", handle) == 1


def test_a_thread_pool_timer_calls_back_when_its_time_is_up(emu):
    calls = []
    callback = winapi.stub(emu, "TEST", "timer", lambda emu, instance, *rest: calls.append(rest) or 0, 3)
    timer = call(emu, "CreateThreadpoolTimer", callback, 7, 0)
    after = lambda ms: emu.alloc_bytes(struct.pack("<q", -10000 * ms))  # noqa: E731
    call(emu, "SetThreadpoolTimer", timer, after(100), 0, 0)
    call(emu, "Sleep", 50)
    assert not calls
    call(emu, "Sleep", 100)
    assert calls == [(7, timer)]
    call(emu, "Sleep", 500)
    assert len(calls) == 1
    # one that repeats, until it is stopped
    call(emu, "SetThreadpoolTimer", timer, after(0), 100, 0)
    call(emu, "Sleep", 250)
    assert len(calls) == 4
    call(emu, "SetThreadpoolTimer", timer, 0, 0, 0)
    call(emu, "WaitForThreadpoolTimerCallbacks", timer, 1)
    call(emu, "Sleep", 500)
    assert len(calls) == 4
    call(emu, "CloseThreadpoolTimer", timer)


def test_a_display_names_parser_can_be_looked_up(emu):
    """Office 2021's MSO.DLL stops the program if URLMON.DLL doesn't have it."""
    library = call(emu, "LoadLibraryExA", emu.alloc_bytes(b"URLMON.DLL\0"), 0, 0x1000)
    assert library and call(emu, "GetProcAddress", library, emu.alloc_bytes(b"MkParseDisplayNameEx\0"))
