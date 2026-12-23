"""Outlook 2002's own rules load and save (outlook2002_rules.py), called without starting Outlook."""
import struct

import pytest

from unicorn import x86_const

from windowsharness import forks, outlook2002_rules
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


OLDEST = 0x000F4240  # the stamp 1000000, with the index of 970102: the version word of a store's first rules
NEWEST = 0x030F4240
OFFER, ALERT = 0x34AC24BE, 0x348B2443  # (rules, window, BOOL *upgraded); the question it asks
NEEDS, ASK = 0x34AC2696, 0x34AC2BC8  # thiscall (rule, version, whether to ask); the question it asks
YES, NO, CANCEL = 6, 7, 2


def alone(work):
    [(_, result)] = forks.each([0], lambda _: work(), workers=1)
    assert not isinstance(result, forks.ChildError), result
    return result


def answer(emu, function, reply, arguments, asked, store=False):
    """Answer a question of Outlook's as the user would, without showing it."""
    def answered(emu):
        stack = emu.reg("esp")
        asked.append(emu.u32(stack + 4 + (12 if store else 0)))
        if store:
            emu.put_u32(emu.u32(stack + 4), reply)
        emu.uc.reg_write(x86_const.UC_X86_REG_EAX, 0 if store else reply)
        emu.uc.reg_write(x86_const.UC_X86_REG_ESP, stack + 4 + arguments)
        emu.uc.reg_write(x86_const.UC_X86_REG_EIP, emu.u32(stack))
    emu.watch(function, answered)


@pytest.mark.parametrize("word, after", [(0x020EF5BD, NEWEST), (0x000EF5BD, NEWEST), (OLDEST, OLDEST)])
def test_upgrade_now(emu, word, after):
    """It goes by the stamp and not the index, so rules at 1000000 with the index of 970102 stay as they are."""
    def work():
        rules = Rules(emu)
        assert rules.load(OUTLOOK2002_FILE, OWN)[0] == 0
        emu.put_u32(rules.address + outlook2002_rules.WRITER_VERSION, word)
        before = rules.rule_versions()
        rules.upgrade()
        return before, rules.writer_version, rules.rule_versions(), rules.default_export()
    before, writer, versions, export = alone(work)
    assert writer == after and versions == ([NEWEST] if after == NEWEST else before)
    assert export == (1000000 if after == NEWEST else 970102)


@pytest.mark.parametrize("reply, result, upgraded", [(YES, 0, 1), (NO, 1, 0), (CANCEL, 0x80040113, 0)])
def test_the_offer_to_upgrade(emu, reply, result, upgraded):
    def work():
        rules, asked, out = Rules(emu), [], emu.alloc(4)
        assert rules.load(OUTLOOK2002_FILE, OWN)[0] == 0
        emu.put_u32(rules.address + outlook2002_rules.WRITER_VERSION, 980413)
        answer(emu, ALERT, reply, 0, asked, store=True)
        error = emu.call(OFFER, rules.address, 0, out, this=0) & 0xFFFFFFFF
        return error, emu.u32(out), asked, rules.writer_version
    writer = NEWEST if upgraded else 980413
    assert alone(work) == (result, upgraded, [0x1A02A4], writer)


def test_rules_that_need_no_question(emu):
    """A store with no rules is upgraded without asking, and rules at 1000000 are left alone."""
    def work():
        asked, out, results = [], emu.alloc(4), []
        answer(emu, ALERT, YES, 0, asked, store=True)
        for data, word in ((None, 980413), (OUTLOOK2002_FILE, OLDEST)):
            rules = Rules(emu)
            if data:
                rules.load(data, OWN)
            emu.put_u32(rules.address + outlook2002_rules.WRITER_VERSION, word)
            results.append((emu.call(OFFER, rules.address, 0, out, this=0), emu.u32(out), rules.writer_version))
        return results, asked
    assert alone(work) == ([(0, 0, NEWEST), (1, 0, OLDEST)], [])


@pytest.mark.parametrize("word, version, reply, result, question, after", [
    (OLDEST, 980413, YES, 2, 0x1701E2, 0x020EF5BD), (OLDEST, 1000000, YES, 2, 0x1A02A6, NEWEST),
    (OLDEST, 980413, NO, 1, 0x1701E2, OLDEST), (NEWEST, 1000000, YES, 3, None, NEWEST)])
def test_an_element_that_needs_a_newer_version(emu, word, version, reply, result, question, after):
    """A new rule has the version word of its store, so it is asked about in a store's first session alone."""
    def work():
        rules, asked, window = Rules(emu), [], emu.alloc_bytes(bytes(0x100))
        assert rules.load(OUTLOOK2002_FILE, OWN)[0] == 0
        rule = emu.u32(rules.address + outlook2002_rules.RULES)
        emu.put_u32(rule + outlook2002_rules.RULE_VERSION, word)
        answer(emu, ASK, reply, 16, asked)
        return emu.call(NEEDS, rule, version, 1, this=window), asked, rules.rule_versions()
    assert alone(work) == (result, [question] if question else [], [after])


def test_a_store_s_first_rules_stay_at_the_oldest_index(emu):
    """The next load raises the store's word, but not the rule's."""
    def work():
        rules = Rules(emu)
        assert rules.load(OUTLOOK2002_FILE, OWN)[0] == 0
        rule = emu.u32(rules.address + outlook2002_rules.RULES)
        for at in (rules.address + outlook2002_rules.WRITER_VERSION, rule + outlook2002_rules.RULE_VERSION):
            emu.put_u32(at, OLDEST)
        again = Rules(emu)
        assert again.load(rules.save(1000000, OWN)[1], OWN)[0] == 0
        return rules.default_export(), again.default_export(), again.writer_version, again.rule_versions()
    assert alone(work) == (970102, 1000000, NEWEST, [OLDEST])
