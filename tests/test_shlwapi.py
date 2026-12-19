"""SHLWAPI.DLL's path functions (shlwapi.py), as Wine's kernelbase gives them, and LoadLibrary finding the DLL only
where Internet Explorer 4.0 is installed."""

import pytest

from windowsharness import shlwapi, winapi
from windowsharness.emu import Emulator



@pytest.fixture
def emu():
    return Emulator()


def _load(emu):
    return winapi.LoadLibraryA(emu, emu.alloc_bytes(b"shlwapi.dll\0"))


def _call(emu, name, *args):
    handle = _load(emu)
    proc = winapi.GetProcAddress(emu, handle, emu.alloc_bytes(name.encode() + b"\0"))
    assert proc
    return emu.call(proc, *args)


def test_it_is_there_only_once_internet_explorer_4_is_installed(emu):
    assert _load(emu) == 0 and emu.last_error == winapi.ERROR_MOD_NOT_FOUND
    winapi.install_component(emu, shlwapi.INTERNET_EXPLORER_4)
    assert _load(emu)


@pytest.mark.parametrize("path, added", [(b"C:\\Office", b"C:\\Office\\"), (b"C:\\Office\\", b"C:\\Office\\"),
                                          (b"", b"")])
def test_path_add_backslash_adds_one_unless_there_is_one(emu, path, added):
    winapi.install_component(emu, shlwapi.INTERNET_EXPLORER_4)
    buf = emu.alloc(shlwapi.MAX_PATH)
    emu.write(buf, path + b"\0")
    end = _call(emu, "PathAddBackslashA", buf)
    assert emu.cstr(buf) == added and end == buf + len(added)


def test_path_add_backslash_fails_for_a_path_of_max_path_characters(emu):
    winapi.install_component(emu, shlwapi.INTERNET_EXPLORER_4)
    buf = emu.alloc(shlwapi.MAX_PATH + 1)
    emu.write(buf, b"a" * shlwapi.MAX_PATH + b"\0")
    assert _call(emu, "PathAddBackslashA", buf) == 0


@pytest.mark.parametrize("path, more, result", [
    (b"C:\\Profiles\\pat\\Application Data", b"Microsoft", b"C:\\Profiles\\pat\\Application Data\\Microsoft"),
    (b"C:\\Data\\", b"\\Outlook", b"C:\\Data\\Outlook"),
    (b"C:\\Data\\Mail", b"..\\Outlook", b"C:\\Data\\Outlook"),
    (b"C:\\Data", b"D:\\Other", b"D:\\Other"),
])
def test_path_append_joins_with_one_backslash_and_canonicalizes(emu, path, more, result):
    winapi.install_component(emu, shlwapi.INTERNET_EXPLORER_4)
    buf = emu.alloc(shlwapi.MAX_PATH)
    emu.write(buf, path + b"\0")
    assert _call(emu, "PathAppendA", buf, emu.alloc_bytes(more + b"\0")) == 1
    assert emu.cstr(buf) == result


@pytest.mark.parametrize("path, stripped", [(b"C:\\Windows\\outlook.nick", b"outlook.nick"),
                                             (b"C:\\Windows\\", b"Windows\\"), (b"name", b"name")])
def test_path_strip_path_leaves_the_file_name(emu, path, stripped):
    winapi.install_component(emu, shlwapi.INTERNET_EXPLORER_4)
    buf = emu.alloc_bytes(path + b"\0")
    _call(emu, "PathStripPathA", buf)
    assert emu.cstr(buf) == stripped


def test_str_cpy_w_copies_the_string_and_returns_the_destination(emu):
    winapi.install_component(emu, shlwapi.INTERNET_EXPLORER_4)
    dst = emu.alloc(32)
    assert _call(emu, "StrCpyW", dst, emu.alloc_bytes("Outlook\0".encode("utf-16-le"))) == dst
    assert bytes(emu.read(dst, 16)) == "Outlook\0".encode("utf-16-le")


def test_install_internet_explorer_gives_its_version_where_programs_read_it(emu):
    from windowsharness import registry

    shlwapi.install_internet_explorer(emu, "4.72.3110.8")
    assert _load(emu)
    table = registry.table(emu)
    values = table[table.find((0x80000002, "SOFTWARE\\Microsoft\\Internet Explorer"))]
    assert values["Version"][1] == b"4.72.3110.8\0"
