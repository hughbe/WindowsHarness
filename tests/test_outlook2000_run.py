"""Outlook 2000's own functions that run rules on a message, find junk mail and write rules to an Exchange server, called
without starting Outlook (outlook2000_run.py)."""
import struct

import pytest

from windowsharness import forks, outlook2000_run, realmapi, rulemessages

# With "invoice" in the subject: mark it as personal. If it is junk mail: the same. Delete it.
SUBJECT = bytes.fromhex(
    "bdf50e0000000000000000000000000000000000000000000000000001000000010000000100075375626a6563740100"
    "00000000000000000000000000000400ffff00000c004352756c65456c656d656e749001000001000000000000000100"
    "00000180640000000100000000000000010000000180cd000000010000000000000007696e766f696365018038010000"
    "0100000000000000010000000000000002000000000000000000000000000000")
JUNK = bytes.fromhex(
    "bdf50e0000000000000000000000000000000000000000000000000001000000010000000100044a756e6b0100000000"
    "00000000000000000000000400ffff00000c004352756c65456c656d656e749001000001000000000000000100000001"
    "80640000000100000000000000010000000180eb00000001000000000000000c4a756e6b2053656e6465727301803801"
    "00000100000000000000010000000000000002000000000000000000000000000000")
DELETE = bytes.fromhex(
    "bdf50e00000000000000000000000000000000000000000000000000010000000100000001000644656c657465010000"
    "000000000000000000000000000300ffff00000c004352756c65456c656d656e74900100000100000000000000010000"
    "0001806400000001000000000000000100000001802d0100000000000000000000020000000000000000000000000000"
    "00")
PR_SUBJECT, PR_BODY, PR_SENSITIVITY, PR_JUNK = 0x0037001E, 0x1000001E, 0x00360003, 0x10830003


@pytest.fixture(scope="module")
def outlook():
    emu = outlook2000_run.emulator()
    return emu, outlook2000_run.Mailbox(emu)


def loaded(emu, data):
    rules = outlook2000_run.Rules(emu)
    assert rules.load(data) == 0 and rules.count == 1
    return rules


def run(outlook, data, subject, body="Hello", sender=("Bob", "bob@example.com")):
    """The new message, after the rules ran on it."""
    emu, box = outlook
    rulemessages.MESSAGES["Test"] = {PR_SUBJECT: subject, PR_BODY: body, "from": sender}
    try:
        message = rulemessages.make(emu, box.folder, "Test")
    finally:
        del rulemessages.MESSAGES["Test"]
    box.run(loaded(emu, data), message)
    return message


def value(emu, message, tag):
    try:
        return realmapi.get_prop(emu, message, tag)
    except Exception:  # the property isn't there
        return None


def test_a_rule_runs_on_the_messages_its_condition_matches(outlook):
    assert value(outlook[0], run(outlook, SUBJECT, "Your INVOICE"), PR_SENSITIVITY) == 1
    assert value(outlook[0], run(outlook, SUBJECT, "Hello"), PR_SENSITIVITY) != 1


def test_the_junk_filter_marks_the_message_before_the_rules_run(outlook):
    """OUTLAS9.DLL runs when a rule asks for its mark. It looks for the junk phrases in the body."""
    emu, junk = outlook[0], "Money back guarantee! extra income, for free! cards accepted"
    message = run(outlook, JUNK, "$$$", junk)
    assert (value(emu, message, PR_JUNK), value(emu, message, PR_SENSITIVITY)) == (1, 1)
    message = run(outlook, JUNK, "Hello")
    assert value(emu, message, PR_JUNK) is None and value(emu, message, PR_SENSITIVITY) != 1
    assert value(emu, run(outlook, SUBJECT, "$$$", junk), PR_JUNK) is None  # no rule asks


def test_a_rule_is_uploaded_and_read_back(outlook):
    emu, box = outlook

    def upload(data):
        server, back = outlook2000_run.Server(box), outlook2000_run.Rules(emu)
        assert server.upload(loaded(emu, data)) == 0
        [(_, [(_, row)])] = server.table.changes
        row = dict(row)
        return [a["type"] for a in row[0x668000FE][1]], server.read(back), back.count

    found = dict(forks.each([DELETE, SUBJECT], upload, workers=2))
    assert found[DELETE] == (["OP_MOVE"], 1, 1)
    assert found[SUBJECT][1:] == (1, 1)


ALPHA = ("CONTENT", 0x10001, PR_SUBJECT, (PR_SUBJECT, "alpha"))
EVERY_MESSAGE = ("EXIST", 0x001A001E)  # PR_MESSAGE_CLASS


@pytest.mark.parametrize("test", [
    ("COMPAREPROPS", 4, 0x0C1A001E, 0x0042001E), ("SIZE", 2, PR_SUBJECT, 10), ("EXIST", PR_SUBJECT)], ids=lambda t: t[0])
def test_some_inbox_assistant_conditions_are_left_out(outlook, test):
    """A rule with nothing else, even inside a RES_NOT, is converted to one for every message. Its form on the server shows
    what the converted rule has."""
    emu, box = outlook

    def convert(condition):
        server, rules = outlook2000_run.Server(box), outlook2000_run.Rules(emu)
        server.table.rows = [{
            0x66740014: n, 0x66760003: n, 0x66770003: 1, 0x667900FD: c, 0x6681001E: "MSFT:TDX Rules", 0x6682001E: name,
            0x668000FE: (1, [{"type": "OP_DELETE", "flavor": 0, "flags": 0}]), 0x66830003: 0,
            0x66840102: struct.pack("<II", 1, 7)} for n, name, c in ((1, "Tested", condition), (2, "Next", ALPHA))]
        result, shown = (server.convert(rules), rules.count), len(box.windows)
        assert server.upload(rules) == 0
        made = [dict(row) for _, change in server.table.changes for kind, row in change if kind == "add"]
        return result, shown, [(row[0x6682001E], row[0x66770003] & 1, row[0x667900FD]) for row in made]

    conditions = {"alone": test, "with another": ("AND", [ALPHA, test]), "not": ("NOT", test)}
    found = {how: dict(forks.each([how], lambda how: convert(conditions[how]), workers=1))[how] for how in conditions}
    every, alpha = [((2, 2), 0, [("Tested", 1, c), ("Next", 1, ALPHA)]) for c in (EVERY_MESSAGE, ALPHA)]
    assert found == {"alone": every, "with another": alpha, "not": every}
