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
