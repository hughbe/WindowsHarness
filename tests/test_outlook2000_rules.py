"""Outlook 2000's own import of rules (outlook2000_rules.py), called without starting Outlook."""
import struct

import pytest

from windowsharness import outlook2000_rules

# A rules file with one rule, whose condition is "where my name is in the To box" (0xC8)
FILE = bytes.fromhex(
    "3cd00e00000000000000000000000000000000000000000002000000010000000100000001000e456c656d656e742030783030433801"
    "0000000000000000000000000000000400ffff00000c004352756c65456c656d656e7490010000010000000000000001000000018064"
    "0000000100000000000000010000000180c80000000000000001802d0100000000000000000000000000000000000050a9fac0000000"
    "00")


def with_condition(identifier: int) -> bytes:
    old = struct.pack("<I", 0xC8)
    assert FILE.count(old) == 1
    return FILE.replace(old, struct.pack("<I", identifier))


@pytest.fixture(scope="module")
def emu():
    return outlook2000_rules.emulator()


@pytest.mark.parametrize("identifier", [0xC8, 0xC9, 0xCA, 0xE7])
def test_a_condition_of_the_definition_table_loads(emu, identifier):
    assert outlook2000_rules.load_import(emu, with_condition(identifier)) == (0, 1)


@pytest.mark.parametrize("identifier", [0xD4, 0xD5, 0xDA, 0xDB])
def test_a_condition_that_isn_t_in_it_is_refused(emu, identifier):
    """The error is E_FAIL with bits that say where it was raised, which Import Rules takes off (0x3A885E40)."""
    result, _ = outlook2000_rules.load_import(emu, with_condition(identifier))
    assert result & 0x800FFFFF == 0x80004005
    assert outlook2000_rules.load_import(emu, FILE) == (0, 1)  # and the next file still loads


def test_no_licence_is_asked_for_and_nobody_is_registered(emu):
    assert "MsiCollectUserInfo" not in {event[0] for event in emu.events}
    assert not emu.state.get("product_users")
