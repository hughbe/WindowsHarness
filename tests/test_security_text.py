"""Security descriptors written as text, in the security descriptor definition language ([MS-DTYP] 2.5.1)."""

import struct

import pytest

from windowsharness import security

INTERACTIVE = bytes.fromhex("010100000000000504000000")  # S-1-5-4
SYSTEM = bytes.fromhex("010100000000000512000000")  # S-1-5-18


def test_a_dacl_with_one_ace():
    """The string Office 2010's MSO.DLL gives for its shared objects: interactive users, with the rights 0x120001."""
    ace = struct.pack("<BBHI", 0, 0, 20, 0x120001) + INTERACTIVE
    acl = struct.pack("<BBHHH", 2, 0, 28, 1, 0) + ace
    assert security.security_descriptor("D:(A;;0x120001;;;IU)") == struct.pack("<BBH4I", 1, 0, 0x8004, 0, 0, 0, 20) + acl


def test_owner_group_flags_and_named_rights():
    data = security.security_descriptor("O:SYG:S-1-5-4D:P(A;OICI;GA;;;SY)(D;;CCDC;;;S-1-5-4)")
    _, _, control, owner, group, sacl, dacl = struct.unpack_from("<BBH4I", data)
    assert (control, sacl) == (0x8000 | 0x1000 | 0x4, 0)  # self-relative, protected, with a DACL
    assert data[owner:owner + 12] == SYSTEM and data[group:group + 12] == INTERACTIVE
    assert struct.unpack_from("<BBHHH", data, dacl) == (2, 0, 48, 2, 0)
    assert struct.unpack_from("<BBHI", data, dacl + 8) == (0, 0x3, 20, 0x10000000)
    assert struct.unpack_from("<BBHI", data, dacl + 28) == (1, 0, 20, 0x3)


@pytest.mark.parametrize("text", ["nonsense", "D:(A;;ZZ;;;IU)", "D:(A;;GA;;;nobody)", "D:(A;;GA;;IU)"])
def test_text_that_is_not_a_descriptor(text):
    with pytest.raises(ValueError):
        security.security_descriptor(text)


def test_the_api_allocates_the_descriptor(emulator):
    convert = emulator.import_slot("ADVAPI32.DLL", "ConvertStringSecurityDescriptorToSecurityDescriptorW")
    text = emulator.alloc_bytes("D:(A;;GA;;;SY)\0".encode("utf-16-le"))
    out = emulator.alloc(8)
    assert emulator.call(convert, text, 1, out, out + 4) == 1
    size = emulator.u32(out + 4)
    assert emulator.read(emulator.u32(out), size) == security.security_descriptor("D:(A;;GA;;;SY)")
    assert emulator.call(convert, text, 2, out, 0) == 0 and emulator.last_error == 1305  # ERROR_UNKNOWN_REVISION


def _token(emu, kind):
    """A handle to a copy of the process's token: a primary token (kind 1) or an impersonation token (kind 2)."""
    out = emu.alloc(8)
    assert security.OpenProcessToken(emu, 0xFFFFFFFF, 0xA, out) == 1
    assert security.DuplicateTokenEx(emu, emu.ptr(out), 0, 0, 2, kind, out) == 1
    return emu.ptr(out)


@pytest.mark.parametrize("dacl, desired, granted", [
    ("D:(A;;0x1;;;WD)", 0x1, 0x1),
    ("D:(A;;0x1;;;WD)", 0x2, None),
    ("D:(D;;0x1;;;WD)(A;;0x3;;;WD)", 0x1, None),  # the entry that denies comes first
    ("D:(A;;GA;;;WD)", 0x80000000, 0x120089),  # reading is what the mapping says it is
    ("D:(A;;0x3;;;WD)", 0x02000000, 0x3),  # as much as is allowed
    ("", 0x2, 0x2),  # no DACL
])
def test_access_check_goes_through_the_dacl_in_order(emulator, dacl, desired, granted):
    emu = emulator
    descriptor = emu.alloc_bytes(security.security_descriptor("O:SYG:SY" + dacl))
    mapping = emu.alloc_bytes(struct.pack("<4I", 0x120089, 0x120116, 0x1200A0, 0x1F01FF))
    privileges, size, out = emu.alloc(20), emu.alloc_bytes(struct.pack("<I", 20)), emu.alloc(8)
    assert security.AccessCheck(emu, descriptor, _token(emu, 2), desired, mapping, privileges, size, out, out + 4) == 1
    assert (emu.u32(out), emu.u32(out + 4)) == ((granted, 1) if granted else (0, 0))


def test_access_check_needs_an_impersonation_token(emulator):
    descriptor = emulator.alloc_bytes(security.security_descriptor("O:SYG:SYD:(A;;GA;;;WD)"))
    size = emulator.alloc_bytes(struct.pack("<I", 20))
    assert security.AccessCheck(emulator, descriptor, _token(emulator, 1), 1, emulator.alloc(16), emulator.alloc(20),
                                size, emulator.alloc(4), emulator.alloc(4)) == 0
    assert emulator.last_error == 1309  # ERROR_NO_IMPERSONATION_TOKEN


def test_a_file_on_a_fat_drive_belongs_to_everyone_and_has_no_dacl(emulator):
    emulator.files["C:\\A.TXT"] = b""
    owner, dacl, descriptor = emulator.alloc(8), emulator.alloc_bytes(b"\xFF" * 8), emulator.alloc(8)
    name = emulator.alloc_bytes("C:\\A.TXT\0".encode("utf-16-le"))
    assert security.GetNamedSecurityInfoW(emulator, name, 1, 5, owner, 0, dacl, 0, descriptor) == 0
    assert bytes(emulator.read(emulator.ptr(owner), 12)) == bytes.fromhex("010100000000000100000000")  # S-1-1-0
    assert emulator.ptr(dacl) == 0
    missing = emulator.alloc_bytes("C:\\B.TXT\0".encode("utf-16-le"))
    assert security.GetNamedSecurityInfoW(emulator, missing, 1, 5, owner, 0, dacl, 0, descriptor) == 2
