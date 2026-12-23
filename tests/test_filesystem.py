"""The disk's free space: a drive given a size fills as files grow, and a full disk refuses writes."""
import pytest

from windowsharness import filesystem, winapi
from windowsharness.winapi import HANDLERS


@pytest.fixture
def emu(emulator):
    if not hasattr(emulator, "_clean"):
        emulator._clean = emulator.snapshot()
    emulator.restore(emulator._clean)
    return emulator


def _str(emu, text):
    return emu.alloc_bytes(text.encode("cp1252") + b"\0")


def test_a_full_disk_refuses_a_write_that_needs_more_space_and_frees_space_when_files_shrink(emu):
    """A drive given a size (filesystem.set_free_space) fills as files grow, a cluster (4096 bytes) at a time. A
    write that needs more than is free fails whole with ERROR_DISK_FULL, as Windows and Wine's NtWriteFile fail it,
    and cutting or deleting a file gives its space back."""
    filesystem.set_free_space(emu, 2 * filesystem.CLUSTER)
    h = HANDLERS["CreateFileA"][0](emu, _str(emu, "C:\\FULL.DAT"), 0x40000000, 0, 0, 2, 0x80, 0)
    buf = emu.alloc(3 * filesystem.CLUSTER)
    written = emu.alloc(4)
    assert winapi.WriteFile(emu, h, buf, 2 * filesystem.CLUSTER, written, 0) == 1
    assert emu.u32(written) == 2 * filesystem.CLUSTER
    assert filesystem.free_space(emu) == (0, filesystem._capacities(emu)["C"])
    assert winapi.WriteFile(emu, h, buf, 1, written, 0) == 0
    assert emu.last_error == filesystem.ERROR_DISK_FULL and emu.u32(written) == 0
    assert len(emu.files["C:\\FULL.DAT"]) == 2 * filesystem.CLUSTER
    winapi.SetFilePointer(emu, h, 0, 0, 0)
    assert winapi.WriteFile(emu, h, buf, 100, written, 0) == 1  # an overwrite needs no new space
    winapi.SetFilePointer(emu, h, filesystem.CLUSTER, 0, 0)
    assert winapi.SetEndOfFile(emu, h) == 1
    assert filesystem.free_space(emu)[0] == filesystem.CLUSTER
    winapi.SetFilePointer(emu, h, 0, 0, 2)
    assert winapi.WriteFile(emu, h, buf, filesystem.CLUSTER, written, 0) == 1


def test_free_space_is_reported_as_the_drive_has_it(emu):
    p = emu.alloc(4 * 4)
    HANDLERS["GetDiskFreeSpaceA"][0](emu, _str(emu, "C:\\"), p, p + 4, p + 8, p + 12)
    assert (emu.u32(p), emu.u32(p + 4), emu.u32(p + 8)) == (8, 512, 0x40000)
    filesystem.set_free_space(emu, 5 * filesystem.CLUSTER + 100)
    HANDLERS["GetDiskFreeSpaceA"][0](emu, _str(emu, "C:\\"), p, p + 4, p + 8, p + 12)
    assert emu.u32(p + 8) == 5
    q = emu.alloc(24)
    HANDLERS["GetDiskFreeSpaceExA"][0](emu, _str(emu, "C:\\"), q, q + 8, q + 16)
    assert emu.read(q, 8) == (5 * filesystem.CLUSTER).to_bytes(8, "little")


def test_a_locked_range_refuses_reads_and_writes_through_other_opens(emu):
    """LockFile gives the locking process the range through the handle it locked with: a read or write that
    overlaps it through another open, or by another process, fails with ERROR_LOCK_VIOLATION, as Microsoft's
    documentation of LockFile, ReadFile and WriteFile says. A handle DuplicateHandle made shares the open file, and
    the lock with it."""
    from windowsharness import processes

    emu.files["C:\\LOCKED.DAT"] = bytearray(b"0123456789")
    name = _str(emu, "C:\\LOCKED.DAT")
    mine = HANDLERS["CreateFileA"][0](emu, name, 0xC0000000, 3, 0, 3, 0x80, 0)
    other = HANDLERS["CreateFileA"][0](emu, name, 0xC0000000, 3, 0, 3, 0x80, 0)
    assert winapi.LockFile(emu, mine, 4, 0, 2, 0) == 1
    buf, done = emu.alloc(16), emu.alloc(4)
    assert winapi.ReadFile(emu, mine, buf, 10, done, 0) == 1 and emu.u32(done) == 10
    assert winapi.ReadFile(emu, other, buf, 4, done, 0) == 1  # bytes 0-3: before the lock
    assert winapi.ReadFile(emu, other, buf, 1, done, 0) == 0  # byte 4
    assert emu.last_error == winapi.ERROR_LOCK_VIOLATION and emu.u32(done) == 0
    winapi.SetFilePointer(emu, other, 5, 0, 0)
    assert winapi.WriteFile(emu, other, buf, 1, done, 0) == 0 and emu.last_error == winapi.ERROR_LOCK_VIOLATION
    assert emu.files["C:\\LOCKED.DAT"] == bytearray(b"0123456789")
    assert HANDLERS["_lread"][0](emu, other, buf, 1) == winapi.HFILE_ERROR
    winapi.SetFilePointer(emu, other, 6, 0, 0)
    assert winapi.WriteFile(emu, other, buf, 4, done, 0) == 1  # bytes 6-9: after it
    p = emu.alloc(4)
    me = 0xFFFFFFFF  # GetCurrentProcess's pseudo-handle
    assert processes.DuplicateHandle(emu, me, mine, me, p, 0, 0, 2) == 1
    winapi.SetFilePointer(emu, emu.u32(p), 4, 0, 0)
    assert winapi.ReadFile(emu, emu.u32(p), buf, 2, done, 0) == 1  # the same open file as the lock's
    winapi.file_locks(emu)["C:\\LOCKED.DAT"].append((0x7777, 0, 0, 2))  # another program's lock
    winapi.SetFilePointer(emu, mine, 0, 0, 0)
    assert winapi.ReadFile(emu, mine, buf, 1, done, 0) == 0 and emu.last_error == winapi.ERROR_LOCK_VIOLATION
    assert winapi.UnlockFile(emu, mine, 4, 0, 2, 0) == 1
    winapi.SetFilePointer(emu, other, 4, 0, 0)
    assert winapi.ReadFile(emu, other, buf, 2, done, 0) == 1


def test_a_read_at_the_end_of_the_file_fails_only_with_an_overlapped(emu):
    """ReadFile at or past the end of a file: with no OVERLAPPED it succeeds and reads nothing; with one, as Outlook
    2010's MSPST32 reads, it fails with ERROR_HANDLE_EOF and leaves the OVERLAPPED and its event alone."""
    import struct

    emu.files["C:\\SHORT.DAT"] = bytearray(b"0123456789")
    h = HANDLERS["CreateFileA"][0](emu, _str(emu, "C:\\SHORT.DAT"), 0x80000000, 3, 0, 3, 0x40000080, 0)
    buf, done = emu.alloc(16), emu.alloc(4)
    winapi.SetFilePointer(emu, h, 10, 0, 0)
    assert winapi.ReadFile(emu, h, buf, 4, done, 0) == 1 and emu.u32(done) == 0
    event = HANDLERS["CreateEventA"][0](emu, 0, 1, 0, 0)
    for offset, result in ((6, 4), (10, None), (0xFFFFFFFE, None)):
        ov = emu.alloc_bytes(struct.pack("<5I", 0x103, 0x55, offset, 0, event))
        emu.put_u32(done, 0x77)
        if result is None:
            assert winapi.ReadFile(emu, h, buf, 4, done, ov) == 0
            assert emu.last_error == winapi.ERROR_HANDLE_EOF and emu.u32(done) == 0
            assert struct.unpack("<2I", emu.read(ov, 8)) == (0x103, 0x55)
            assert HANDLERS["WaitForSingleObject"][0](emu, event, 0) == 0x102  # WAIT_TIMEOUT
        else:
            assert winapi.ReadFile(emu, h, buf, 4, done, ov) == 1 and emu.u32(done) == result
            assert emu.read(buf, 4) == b"6789"
            HANDLERS["ResetEvent"][0](emu, event)


def test_an_empty_name_has_no_full_path(emu):
    """GetFullPathName gives 0 for an empty name (Wine's RtlGetFullPathName_U), not the current directory."""
    from windowsharness.winapi import HANDLERS

    buf = emu.alloc(520)
    assert HANDLERS["GetFullPathNameA"][0](emu, _str(emu, ""), 260, buf, 0) == 0
    assert HANDLERS["GetFullPathNameW"][0](emu, emu.alloc_bytes(b"\0\0"), 260, buf, 0) == 0


def test_a_shared_lock_lets_everyone_read_and_no_one_write(emu):
    """LockFileEx without LOCKFILE_EXCLUSIVE_LOCK, as SQLite locks its files."""
    import struct

    emu.files["C:\\SHARED.DAT"] = bytearray(b"0123456789")
    name = _str(emu, "C:\\SHARED.DAT")
    one, two = (HANDLERS["CreateFileA"][0](emu, name, 0xC0000000, 3, 0, 3, 0x80, 0) for _ in range(2))
    at_4 = emu.alloc_bytes(struct.pack("<5I", 0, 0, 4, 0, 0))
    lock, unlock = HANDLERS["LockFileEx"][0], HANDLERS["UnlockFileEx"][0]
    buf, done = emu.alloc(16), emu.alloc(4)
    assert lock(emu, one, 1, 0, 2, 0, at_4) == 1 and lock(emu, two, 1, 0, 2, 0, at_4) == 1
    assert lock(emu, two, 3, 0, 2, 0, at_4) == 0 and emu.last_error == winapi.ERROR_LOCK_VIOLATION
    for handle in (one, two):
        winapi.SetFilePointer(emu, handle, 4, 0, 0)
        assert winapi.ReadFile(emu, handle, buf, 2, done, 0) == 1 and emu.u32(done) == 2
        winapi.SetFilePointer(emu, handle, 4, 0, 0)
        assert winapi.WriteFile(emu, handle, buf, 1, done, 0) == 0 and emu.last_error == winapi.ERROR_LOCK_VIOLATION
    assert unlock(emu, one, 0, 2, 0, at_4) == 1
    assert unlock(emu, one, 0, 2, 0, at_4) == 0 and emu.last_error == winapi.ERROR_NOT_LOCKED
    assert unlock(emu, two, 0, 2, 0, at_4) == 1
    assert lock(emu, two, 3, 0, 2, 0, at_4) == 1 and lock(emu, one, 1, 0, 2, 0, at_4) == 0
    winapi.SetFilePointer(emu, one, 4, 0, 0)
    assert winapi.ReadFile(emu, one, buf, 1, done, 0) == 0


def test_the_file_pointer_moves_by_a_64_bit_distance(emu):
    import struct

    emu.files["C:\\LONG.DAT"] = bytearray(10)
    handle = HANDLERS["CreateFileA"][0](emu, _str(emu, "C:\\LONG.DAT"), 0xC0000000, 3, 0, 3, 0x80, 0)
    move, new = HANDLERS["SetFilePointerEx"][0], emu.alloc_bytes(b"\xff" * 8)
    assert move(emu, handle, 1, 1, new, 0) == 1 and struct.unpack("<Q", emu.read(new, 8)) == (0x100000001,)
    assert move(emu, handle, 0xFFFFFFFD, 0xFFFFFFFF, new, 2) == 1 and emu.u32(new) == 7
    assert move(emu, handle, 0xFFFFFFF8, 0xFFFFFFFF, new, 1) == 0 and emu.last_error == 131  # ERROR_NEGATIVE_SEEK
    assert emu.u32(new) == 7 and emu.handles[handle][1] == 7
    assert move(emu, 0x9999, 0, 0, new, 0) == 0 and emu.last_error == 6
