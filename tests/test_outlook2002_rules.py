"""Outlook 2002's own rules load and save (outlook2002_rules.py), called without starting Outlook."""
import struct

import pytest

from windowsharness import outlook2002_rules
from windowsharness.outlook2002_rules import EXPORT, IMPORT, OWN, Rules

# A rules file with one empty rule, and Outlook 97's export of a "flag message" rule
OUTLOOK2002_FILE = bytes.fromhex(
    "40420f00804f1205000000000000000000000000010000000000000000000000010000000100000000000000010040420f00"
    "0a45006d007000740079002000520075006c0065000100000000000000000000000000000000000000360000000200ffff00"
    "000c004352756c65456c656d656e749001000001000000000000000100000001806400000001000000000000000100000000"
    "00000002000000000000000000000000000000")
OUTLOOK97_FILE = bytes.fromhex(
    "010025466f6c6c6f772075702077697468696e20312064617973094275696c64206173204920676f01000000000000000000"
    "00000300ffff00000c004352756c65456c656d656e7490010000010000000000000001000000018064000000010000000000"
    "00000100000001803101000001000000000000000100000009466f6c6c6f7720757000000000")
SHORT_READ = 0x800300FD


@pytest.fixture(scope="module")
def emu():
    return outlook2002_rules.emulator()


def test_a_file_comes_back_the_same(emu):
    rules = Rules(emu)
    assert rules.load(OUTLOOK2002_FILE, OWN) == (0, len(OUTLOOK2002_FILE))
    assert (rules.count, rules.stream_version, rules.writer_version & 0xFFFFFF) == (1, 1000000, 1200000)
    assert rules.save(1000000, OWN) == (0, OUTLOOK2002_FILE)


def test_outlook_isn_t_started_and_no_licence_is_asked_for(emu):
    names = {event[0] for event in emu.events}
    assert "MsiCollectUserInfo" not in names
    assert not emu.state.get("product_users")


def test_the_exports_for_outlook_98_and_2000_read_back(emu):
    rules = Rules(emu)
    rules.load(OUTLOOK2002_FILE, OWN)
    for version in (970812, 980413):
        result, data = rules.save(version, EXPORT)
        assert result == 0 and struct.unpack_from("<I", data)[0] == version
        assert Rules(emu).load(data, IMPORT) == (0, len(data))


def test_an_outlook_97_rule_exported_for_outlook_98_can_t_be_read_back(emu):
    """The header has the version asked for, but the rule is written in its own, 970102, without its Flags."""
    rules = Rules(emu)
    assert rules.load(OUTLOOK97_FILE, IMPORT) == (0, len(OUTLOOK97_FILE))
    for version in (970812, 980413):
        result, data = rules.save(version, EXPORT)
        assert result == 0 and struct.unpack_from("<I", data)[0] == version
        assert Rules(emu).load(data, IMPORT) == (SHORT_READ, len(data))
    result, data = rules.save(1000000, EXPORT)  # here each rule carries its own version
    assert result == 0 and Rules(emu).load(data, IMPORT) == (0, len(data))
