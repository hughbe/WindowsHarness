"""The registry's key security (registry.py): a key made read-only for the user, as an administrator's ACL granting
KEY_READ, and the access each call checks ("Registry Key Security and Access Rights", Microsoft Learn; Wine's
advapi32 and server/registry.c)."""

import os

import pytest

from windowsharness import binary, registry
from windowsharness.emu import Emulator
from windowsharness.winapi import HANDLERS

HKCU = 0x80000001
PROFILE = "Software\\Microsoft\\Windows NT\\CurrentVersion\\Windows Messaging Subsystem\\Profiles\\Outlook"


@pytest.fixture
def emu():
    emu = Emulator()
    registry.table(emu)[(HKCU, PROFILE + "\\0a0d020000000000c000000000000046")] = {
        "001e3001": (registry.REG_SZ, b"Personal Folders\0")}
    registry.read_only(emu, HKCU, PROFILE)
    return emu


def call(emu, name, *args):
    return HANDLERS[name][0](emu, *args)


def text(emu, s):
    return emu.alloc_bytes(s.encode("cp1252") + b"\0")


def opened(emu, name, sub, *args):
    out = emu.alloc(4)
    if name == "RegOpenKeyExA":
        err = call(emu, name, HKCU, text(emu, sub), 0, args[0], out)
    elif name == "RegCreateKeyExA":
        err = call(emu, name, HKCU, text(emu, sub), 0, 0, 0, args[0], 0, out, 0)
    else:
        err = call(emu, name, HKCU, text(emu, sub), out)
    return err, emu.u32(out)


def test_a_read_only_key_opens_for_reading_and_not_for_writing(emu):
    assert opened(emu, "RegOpenKeyExA", PROFILE, registry.KEY_READ)[0] == 0
    for access in (registry.KEY_WRITE, registry.KEY_SET_VALUE, registry.KEY_ALL_ACCESS, registry.GENERIC_WRITE):
        assert opened(emu, "RegOpenKeyExA", PROFILE, access)[0] == registry.ERROR_ACCESS_DENIED
        assert opened(emu, "RegCreateKeyExA", PROFILE, access)[0] == registry.ERROR_ACCESS_DENIED


def test_its_subkeys_are_read_only_too(emu):
    sub = PROFILE + "\\0a0d020000000000c000000000000046"
    assert opened(emu, "RegOpenKeyExA", sub, registry.KEY_ALL_ACCESS)[0] == registry.ERROR_ACCESS_DENIED
    assert opened(emu, "RegOpenKeyExA", sub, registry.KEY_QUERY_VALUE)[0] == 0


def test_reg_open_key_asks_for_maximum_allowed_and_then_can_only_read(emu):
    err, key = opened(emu, "RegOpenKeyA", PROFILE + "\\0a0d020000000000c000000000000046")
    assert err == 0
    size, data = emu.alloc(4), emu.alloc(64)
    emu.put_u32(size, 64)
    assert call(emu, "RegQueryValueExA", key, text(emu, "001e3001"), 0, 0, data, size) == 0
    assert emu.cstr(data) == b"Personal Folders"
    value = emu.alloc_bytes(b"Other\0")
    assert call(emu, "RegSetValueExA", key, text(emu, "001e3001"), 0, registry.REG_SZ, value, 6) \
        == registry.ERROR_ACCESS_DENIED
    assert call(emu, "RegDeleteValueA", key, text(emu, "001e3001")) == registry.ERROR_ACCESS_DENIED
    assert registry.table(emu)[(HKCU, PROFILE + "\\0a0d020000000000c000000000000046")]["001e3001"][1] \
        == b"Personal Folders\0"


def test_no_subkey_can_be_made_under_it(emu):
    assert opened(emu, "RegCreateKeyA", PROFILE + "\\f86ed2903a2b11d1b3c100a0c90a9e0c")[0] \
        == registry.ERROR_ACCESS_DENIED
    assert (HKCU, PROFILE + "\\f86ed2903a2b11d1b3c100a0c90a9e0c") not in registry.table(emu)


def test_a_handle_opened_for_values_only_can_t_enumerate_subkeys(emu):
    err, key = opened(emu, "RegOpenKeyExA", PROFILE, registry.KEY_QUERY_VALUE)
    name = emu.alloc(64)
    assert call(emu, "RegEnumKeyA", key, 0, name, 64) == registry.ERROR_ACCESS_DENIED


def test_other_keys_keep_full_access(emu):
    err, key = opened(emu, "RegCreateKeyExA", "Software\\Microsoft\\Office", registry.KEY_ALL_ACCESS)
    assert err == 0
    value = emu.alloc_bytes(b"1\0")
    assert call(emu, "RegSetValueExA", key, text(emu, "x"), 0, registry.REG_SZ, value, 2) == 0


@pytest.mark.skipif(not os.path.exists(os.path.join(binary.CACHE_DIR, "SELFREG.DLL"))
                    and not os.path.exists(binary.OUTLOOK97_ISO), reason="needs the Outlook 97 CD image (OUTLOOK97_ISO)")
def test_office_s_selfreg_dll_merges_an_srg_file_and_takes_it_out():
    """The CD's SelfReg.dll, which MSO97.DLL loads to register Office's .SRG files, run on one: RegistryAdd (a wide
    path) writes its keys, putting the file's folder for <product path> and the running program's name for
    <app name>, and leaving <BuildFlavor> as it is, as in OUTLOOK.SRG's ExcludeCustomDlls list; RegistryDelete
    takes the keys out again. Both return 0."""
    from windowsharness import winapi

    emu = Emulator()
    emu.libraries = {"SELFREG.DLL": binary.path("SELFREG.DLL")}
    emu.module_path = b"C:\\OFFICE\\OUTLOOK.EXE"
    assert winapi.load_library_now(emu, "SELFREG.DLL", emu.libraries["SELFREG.DLL"])
    exports = emu.module_named("SELFREG.DLL").exports
    emu.files["C:\\OFFICE\\T.SRG"] = bytearray(
        b'REGEDIT4\r\n[HKEY_CLASSES_ROOT\\CLSID\\{0006F005-0000-0000-C000-000000000046}\\LocalServer32]\r\n'
        b'@="<product path>\\\\OUTLOOK.EXE"\r\n[HKEY_LOCAL_MACHINE\\Software\\Test]\r\n'
        b'"List"="REG_SZ:A.DLL;<BuildFlavor>B.DLL"\r\n"App"="<app name>"\r\n')
    path = emu.alloc_bytes("C:\\Office\\T.SRG\0".encode("utf-16-le"))
    assert emu.call(exports["RegistryAdd"], path, 0) == 0
    server = (0x80000000, "CLSID\\{0006F005-0000-0000-C000-000000000046}\\LocalServer32")
    assert registry.table(emu)[server] == {"": (registry.REG_SZ, b"C:\\Office\\OUTLOOK.EXE\0")}
    assert registry.table(emu)[(0x80000002, "Software\\Test")] == {
        "List": (registry.REG_SZ, b"A.DLL;<BuildFlavor>B.DLL\0"), "App": (registry.REG_SZ, b"OUTLOOK.EXE\0")}
    assert emu.call(exports["RegistryDelete"], path, 0) == 0
    assert server not in registry.table(emu) and (0x80000002, "Software\\Test") not in registry.table(emu)


def _keys(emu, below):
    return sorted(path for _, path in registry.table(emu) if path.startswith(below))


@pytest.fixture
def tree(emu):
    for path in ("Tree", "Tree\\One", "Tree\\One\\Two", "Treetop"):
        registry.table(emu)[(HKCU, path)] = {"Value": (registry.REG_SZ, b"x\0")}
    return emu


def test_reg_delete_tree_deletes_a_subkey_and_all_under_it(tree):
    assert call(tree, "RegDeleteTreeA", HKCU, text(tree, "Tree")) == 0
    assert _keys(tree, "Tree") == ["Treetop"]
    assert call(tree, "RegDeleteTreeA", HKCU, text(tree, "Tree")) == registry.ERROR_FILE_NOT_FOUND


def test_reg_delete_tree_without_a_name_empties_the_key_and_keeps_it(tree):
    err, key = opened(tree, "RegOpenKeyExA", "Tree", registry.KEY_ALL_ACCESS)
    assert err == 0
    assert call(tree, "RegDeleteTreeW", key, 0) == 0
    assert _keys(tree, "Tree") == ["Tree", "Treetop"]
    assert registry.table(tree)[(HKCU, "Tree")] == {}
    assert registry.table(tree)[(HKCU, "Treetop")]


def test_reg_delete_tree_needs_the_right_to_delete(emu):
    assert call(emu, "RegDeleteTreeA", HKCU, text(emu, PROFILE)) == registry.ERROR_ACCESS_DENIED
    err, key = opened(emu, "RegOpenKeyExA", PROFILE, registry.KEY_READ)
    assert err == 0
    assert call(emu, "RegDeleteTreeA", key, 0) == registry.ERROR_ACCESS_DENIED
    assert _keys(emu, PROFILE)
