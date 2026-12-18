"""The registry's key security (registry.py): a key made read-only for the user, as an administrator's ACL granting
KEY_READ, and the access each call checks ("Registry Key Security and Access Rights", Microsoft Learn; Wine's
advapi32 and server/registry.c)."""

import pytest

from windowsharness import registry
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
