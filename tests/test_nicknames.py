"""Outlook's own load and save of the autocomplete list (nicknames.py), called without starting Outlook."""
import struct

import pytest

from windowsharness import nicknames, outlook2000_rules

TIME = struct.pack("<Q", 0x01DC73E5A0B4C000)
NICKNAME, WEIGHT, NUMBERS, ANSI = 0x6001001F, 0x60040003, 0x66011003, 0x3001001E
FILES = ("2002", "2003", "2007")


def prop(tag: int, union: bytes = b"", data: bytes = None) -> bytes:
    return struct.pack("<II", tag, 0) + union.ljust(8, b"\0") + (b"" if data is None else counted(data))


def counted(data: bytes) -> bytes:
    return struct.pack("<I", len(data)) + data


def rows(*names: str) -> bytes:
    """Rows of a nickname, a list of numbers (which has no data in the file), an ANSI name and a weight."""
    row = lambda name: struct.pack("<I", 4) + prop(NICKNAME, b"", name.encode("utf-16-le") + b"\0\0") + \
        prop(NUMBERS, b"\2") + prop(ANSI, b"", name.encode() + b"\0") + prop(WEIGHT, b"\7")
    return struct.pack("<I", len(names)) + b"".join(row(name) for name in names)


def data(version: str, *names: str) -> bytes:
    header = struct.pack("<III", 0xBAADF00D, *((10, 1) if version in FILES else (12, 0)))
    return header + rows(*names) + bytes(4) + TIME


@pytest.fixture(scope="module", params=[v for v in nicknames.VERSIONS if v != "2000"])
def outlook(request):
    return nicknames.emulator(request.param), request.param


def test_a_list_is_loaded_and_saved(outlook):
    emu, version = outlook
    names = nicknames.new(emu, version)
    assert names.load(data(version, "alice", "bob")) == 0
    loaded = names.rows()
    assert [[tag for tag, _ in row] for row in loaded] == [[NICKNAME, NUMBERS, ANSI | 1, WEIGHT]] * 2
    assert loaded[1][0][1] == loaded[1][2][1] == "bob".encode("utf-16-le")
    result, saved = names.save()
    assert result == 0
    header = {"2002": (10, 0), "2003": (10, 1), "2007": (10, 1)}.get(version, (12, 0))
    assert struct.unpack_from("<IIII", saved) == (0xBAADF00D, *header, 2)
    assert saved.endswith(bytes(4) if version == "2002" else bytes(4) + TIME)
    again = nicknames.new(emu, version)
    assert again.load(saved) == 0 and again.rows() == loaded


def test_other_versions_are_refused(outlook):
    emu, version = outlook
    names = nicknames.new(emu, version)
    good = data(version, "alice")
    assert names.load(good[:4] + struct.pack("<I", 11) + good[8:]) == 0x80004005
    assert names.rows() is None


def test_a_shorter_list_leaves_the_end_of_the_file(outlook):
    emu, version = outlook
    if version not in FILES:
        pytest.skip("a stream, not a file")
    names = nicknames.new(emu, version)
    names.load(data(version, "alice"))
    alone = names.save()[1]
    old = bytes(range(256)) * 2
    assert names.save(over=old) == (0, alone + old[len(alone):])


def test_outlook_2000_s_file():
    emu, session = outlook2000_rules.session()
    names = nicknames.NickList(emu, "2000", session)
    file = struct.pack("<II", 1, 2) + prop(0x6001001E, b"", b"Alice\0") + prop(WEIGHT, b"\7") + b"left over"
    assert (names.load(file), names.flags) == (0, 1)
    assert [tag for tag, _ in names.rows()[0]] == [0x6001001E, WEIGHT]
    result, saved = names.save()
    assert result == 0 and len(saved) == len(file) and saved.endswith(b"left over")
    names = nicknames.NickList(emu, "2000", session)
    assert (names.load(None), names.flags, names.rows()) == (0, 1, None)
