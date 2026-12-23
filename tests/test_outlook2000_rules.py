"""Outlook 2000's own functions that load and save rules (outlook2000_rules.py), called without starting Outlook."""
import struct

import pytest

from windowsharness import filesystem, outlook2000_rules, registry
from windowsharness.mapisys import HKCU, PROFILES_KEY
from windowsharness.outlook2000_rules import NO, RULES_FILE, YES, OwnRules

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


@pytest.fixture(scope="module")
def session():
    return outlook2000_rules.session()


@pytest.fixture
def own(session):
    """A function that puts `data` in Outlook's rules file (None: no file) and loads it: (the result, the rules)."""
    emu, mapi = session
    attributes = filesystem._attributes(emu)

    def load(data, delete=NO, read_only=False):
        emu.files.pop(RULES_FILE, None)
        if data is not None:
            emu.files[RULES_FILE] = bytearray(data)
        if read_only:
            attributes[RULES_FILE] = filesystem.FILE_ATTRIBUTE_READONLY
        rules = OwnRules(emu, mapi, delete)
        return rules.load(), rules
    yield load
    attributes.pop(RULES_FILE, None)
    emu.files.pop(RULES_FILE, None)


def test_own_rules_load(session, own):
    result, rules = own(FILE)
    assert (result, rules.count) == (1, 1)
    assert session[0].files[RULES_FILE] == FILE


def test_with_no_file_there_are_no_rules_and_a_save_makes_the_file(session, own):
    result, rules = own(None)
    assert (result, rules.count) == (1, 0)
    assert rules.save() == 0
    assert struct.unpack_from("<I", session[0].files[RULES_FILE])[0] == 970812


@pytest.mark.parametrize("data", [b"", FILE[:60], FILE[:-16], with_condition(0x2FF)])
def test_a_rules_file_that_can_t_be_read_is_deleted(session, own, data):
    result, rules = own(data)
    assert (result, rules.count) == (1, 0)
    assert RULES_FILE not in session[0].files


def test_a_read_only_one_is_kept(session, own):
    own(FILE[:60], read_only=True)
    assert session[0].files[RULES_FILE] == FILE[:60]


@pytest.mark.parametrize("answer, kept", [(YES, False), (NO, True)])
def test_a_file_of_a_newer_version_is_deleted_if_the_user_says_so(session, own, answer, kept):
    result, rules = own(struct.pack("<I", 1000000) + FILE[4:], answer)
    assert (result, rules.count) == ((0x80030104, 0) if kept else (1, 0))
    assert (RULES_FILE in session[0].files) == kept


def test_a_save_to_a_read_only_file_fails_and_leaves_it(session, own):
    _, rules = own(FILE, read_only=True)
    assert rules.save() & 0x800FFFFF == 0x80040102  # MAPI_E_NO_SUPPORT
    assert session[0].files[RULES_FILE] == FILE


def test_a_save_writes_nothing_when_the_profile_section_is_read_only(session, own):
    emu = session[0]
    _, rules = own(FILE)
    del emu.files[RULES_FILE]
    registry.read_only(emu, HKCU, PROFILES_KEY + "\\Outlook\\f86ed2903a4a11cfb57e524153480001")
    try:
        assert rules.save() == 0  # and no message
        assert RULES_FILE not in emu.files
    finally:
        emu.state["registry_read_only"].pop()
    assert rules.save() == 0
    assert RULES_FILE in emu.files


# Outlook 97's own file at version 970101, before document properties had their MatchIfMissing field
FILE_970101 = bytes.fromhex(
    "75cd0e00000000000000000000000000000000000000000002000000010000000100000001001356616c7565094275696c64"
    "206173204920676f0100000000000000010000000400ffff00000c004352756c65456c656d656e7490010000010000000000"
    "0000010000000180640000000100000000000000010000000180df000000010000000000000000020006417574686f721e00"
    "0f8001000000034b696d00000000000000000000000000000000010000000000000000000000c9451800201fe14006417574"
    "686f721e000f8001000000034b696d00000000000000000000000000000000010000000000000000000000c9451800201fe1"
    "400000000001802d010000000000000000000000000000c9451800201fe14000000000")


def test_document_properties_without_match_if_missing_are_saved_with_it(session, own):
    result, rules = own(FILE_970101)
    assert (result, rules.count) == (1, 1)
    assert rules.save() == 0
    saved = bytes(session[0].files[RULES_FILE])
    assert struct.unpack_from("<I", saved)[0] == 970812
    result, rules = own(saved)
    assert (result, rules.count) == (1, 1)
