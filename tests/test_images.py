"""Programs' images kept in files (images.py), and what an emulator does with them."""
import os

import pytest

from windowsharness import binary, checkpoint, images
from windowsharness import emu as emu_module

BASE = 0x20000000


@pytest.fixture
def folder(tmp_path, monkeypatch):
    monkeypatch.setattr(images, "FOLDER", str(tmp_path / "images"))
    monkeypatch.setattr(images, "SPARE", 0)
    monkeypatch.setattr(emu_module, "_IMAGES", {})
    return tmp_path / "images"


def _data(size):
    return bytes(i * 7 % 251 for i in range(size))


def test_a_kept_image_reads_as_the_bytes_it_was_made_from(folder):
    data = _data(images.SMALLEST + 123)
    kept = images.keep((1, 2, 3, 4), BASE, data, len(data))
    found = images.find((1, 2, 3, 4), BASE)
    for image in (kept, found):
        assert len(image) == len(data)
        assert image[:] == data and image[5:900] == data[5:900] and image[-3:] == data[-3:]
        assert image[17] == data[17] and image[-1] == data[-1]
        for piece, start, end in ((data[70000:70009], 0, None), (data[:4], 1, None), (b"no such", 0, None),
                                  (data[600:640], 600, 640), (data[600:640], 600, 639), (b"", 9, None)):
            assert image.find(piece, start, end) == data.find(piece, start, end)


def test_find_sees_a_piece_that_crosses_the_parts_it_searches(folder):
    data = bytearray((1 << 20) + images.SMALLEST)
    data[(1 << 20) - 2:(1 << 20) + 2] = b"PIEC"
    assert images.keep((1,), None, bytes(data), len(data)).find(b"PIEC") == (1 << 20) - 2


def test_an_image_is_found_by_its_file_and_its_address(folder):
    data = _data(images.SMALLEST)
    images.keep((1, 2, 3, 4), BASE, data, len(data))
    assert images.find((1, 2, 3, 5), BASE) is None
    assert images.find((1, 2, 3, 4), BASE + 0x10000) is None
    assert images.find((1, 2, 3, 4), None) is None


def test_a_write_to_a_private_mapping_stays_there(folder):
    import ctypes

    data = _data(images.SMALLEST)
    image = images.keep((1,), BASE, data, len(data) + 0x3000)
    one, two = image.private(len(data) + 0x3000), image.private(len(data) + 0x3000)
    ctypes.memset(one.address, 0xEE, 0x2000)
    assert ctypes.string_at(one.address, 4) == b"\xEE" * 4
    assert ctypes.string_at(two.address, len(data) + 0x3000) == data + bytes(0x3000)
    assert image[:] == data and images.find((1,), BASE)[:] == data


def test_an_image_whose_file_is_gone_can_be_read_but_not_mapped_again(folder):
    data = _data(images.SMALLEST)
    image = images.keep((1,), BASE, data, len(data))
    os.unlink(image.path)
    assert image[:] == data and image.private(len(data)) is None and images.find((1,), BASE) is None


@pytest.mark.parametrize("damage", [lambda b: b[:-1], lambda b: b[:-16] + bytes(16), lambda b: b"",
                                    lambda b: b[:len(b) // 2]])
def test_a_damaged_file_isn_t_used(folder, damage):
    data = _data(images.SMALLEST)
    path = images.keep((1,), BASE, data, len(data)).path
    with open(path, "rb") as f:
        whole = f.read()
    os.unlink(path)  # the mapping above keeps the old file
    with open(path, "wb") as f:
        f.write(damage(whole))
    assert images.find((1,), BASE) is None


def test_small_images_and_a_full_disk_leave_the_image_in_memory(folder, monkeypatch):
    assert images.keep((1,), BASE, bytes(images.SMALLEST - 1), images.SMALLEST) is None
    monkeypatch.setattr(images, "SPARE", 1 << 60)
    assert images.keep((1,), BASE, bytes(images.SMALLEST), images.SMALLEST) is None
    assert os.listdir(folder) == []


def test_the_files_used_longest_ago_are_deleted_first(folder, monkeypatch):
    data = _data(images.SMALLEST)
    first = images.keep((1,), BASE, data, len(data))
    monkeypatch.setattr(images, "LIMIT", 3 * os.path.getsize(first.path))
    second = images.keep((2,), BASE, data, len(data))
    os.utime(first.path, (1000, 1000))
    os.utime(second.path, (500, 500))
    images.find((2,), BASE)  # used now
    images.keep((3,), BASE, data, len(data))
    images.keep((4,), BASE, data, len(data))
    assert [images.find((n,), BASE) is not None for n in (1, 2, 3, 4)] == [False, True, True, True]
    assert first[:] == data  # still mapped here


def _start():
    """A new emulator, and its whole memory."""
    emu = emu_module.Emulator()
    return emu, {(b, e, p): bytes(emu.uc.mem_read(b, emu.saved_end(b, e) - b + 1))
                 for b, e, p in emu.uc.mem_regions() if emu.saved_end(b, e) >= b}


def test_an_emulator_has_the_same_memory_either_way(folder, monkeypatch):
    with monkeypatch.context() as m:
        m.setattr(images, "SMALLEST", 1 << 60)
        emu, plain = _start()
    assert isinstance(emu.image, bytes)
    for run in ("written", "found"):
        monkeypatch.setattr(emu_module, "_IMAGES", {})
        emu, kept = _start()
        assert not isinstance(emu.image, bytes), run
        assert kept == plain
        saved = emu.image[:]
        emu.write(emu.base + 0x1000, b"changed")  # the program's own copy of the page
        assert emu.image[:] == saved == images.find(emu_module.host_file(str(binary.path())).identity, None)[:]


def test_a_checkpoint_puts_a_written_image_back(folder):
    emu = emu_module.Emulator()
    before = bytes(emu.read(emu.base + 0x1000, 16))
    saved = checkpoint.Checkpoint(emu)
    emu.write(emu.base + 0x1000, b"changed")
    saved.restore()
    assert bytes(emu.read(emu.base + 0x1000, 16)) == before and saved.unchanged()
