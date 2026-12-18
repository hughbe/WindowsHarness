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
