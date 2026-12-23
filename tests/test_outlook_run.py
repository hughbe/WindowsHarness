"""Outlook's own functions that run rules on a message, in every version from 2002 (outlook2002_run.py and so on).

The rules are in the format of Outlook 2002, which every later version imports. All but PRINT and REDIRECT
mark the message as read.
"""
import importlib

import pytest

from windowsharness import realmapi, rulemessages
from windowsharness.emu import EmuError
from windowsharness.outlook2002_run import ARRIVED, IN_FOLDER, SENT

IMPORT = 2
VERSIONS = ("2002", "2003", "2007", "2010", "2013", "2016", "2019", "2021", "2024", "365")
# To me.
TO_ME = bytes.fromhex(
    "40420f000000140300000000000000000000000000000000000000000000000001000000010000000000000001004042"
    "0f000454006f004d00650001000000000000000000000000000000000000004a0000000400ffff00000c004352756c65"
    "456c656d656e74900100000100000000000000010000000180640000000100000000000000010000000180c800000000"
    "00000001804c010000000000000000000002000000000000000000000000000000")
# With "invoice" in the message header.
HEADER = bytes.fromhex(
    "40420f000000140300000000000000000000000000000000000000000000000001000000010000000000000001004042"
    "0f000648006500610064006500720001000000000000000000000000000000000000005d0000000400ffff00000c0043"
    "52756c65456c656d656e74900100000100000000000000010000000180640000000100000000000000010000000180e8"
    "00000001000000000000000769006e0076006f0069006300650001804c01000000000000000000000200000000000000"
    "0000000000000000")
# For messages that I send.
SENT_RULE = bytes.fromhex(
    "40420f000000140300000000000000000000000000000000000000000000000001000000010000000000000001004042"
    "0f0004530065006e0074000100000000000000000000000000000000000000400000000300ffff00000c004352756c65"
    "456c656d656e749001000001000000000000000400000001806400000001000000000000000100000001804c01000000"
    "0000000000000002000000000000000000000000000000")
REDIRECT = bytes.fromhex(
    "40420f000000140300000000000000000000000000000000000000000000000001000000010000000000000001004042"
    "0f0008520065006400690072006500630074000100000000000000000000000000000000000000540100000300ffff00"
    "000c004352756c65456c656d656e74900100000100000000000000010000000180640000000100000000000000010000"
    "000180440100000100000000000000010000000000000008000000f80000000300150c00000000010000000000000003"
    "00fe0f0000000006000000000000000201ff0f0000000031000000800000001f00013000000000b1000000000000001f"
    "00023000000000b9000000000000001f00033000000000c30000000000000002010b300000000015000000e300000003"
    "00003900000000000000000000000000000000812b1fa4bea310199d6e00dd010f540200000000426f6200534d545000"
    "626f62406578616d706c652e636f6d0042006f006200000053004d0054005000000062006f0062004000650078006100"
    "6d0070006c0065002e0063006f006d000000534d54503a424f42404558414d504c452e434f4d00010000000000000000"
    "00000002000000000000000000000000000000")
PRINT = bytes.fromhex(
    "40420f000000140300000000000000000000000000000000000000000000000001000000010000000000000001004042"
    "0f00055000720069006e0074000100000000000000000000000000000000000000400000000300ffff00000c00435275"
    "6c65456c656d656e74900100000100000000000000010000000180640000000100000000000000010000000180480100"
    "00000000000000000002000000000000000000000000000000")


@pytest.fixture(scope="module", params=VERSIONS)
def outlook(request):
    module = importlib.import_module(f"windowsharness.outlook{request.param}_run")
    emu = module.emulator()
    return module, module.Mailbox(emu)


def run(outlook, data, name, kind=ARRIVED):
    """Whether the rule marked a new message as read, and the lines it added to Outlook's windows."""
    module, box = outlook
    rules = module.Rules(box.emu)
    assert rules.load(data, IMPORT)[0] == 0
    message, before = rulemessages.make(box.emu, box.folder, name), len(box.windows)
    box.run(rules, message, kind)
    flags = realmapi.get_prop(box.emu, message, rulemessages.PR_MESSAGE_FLAGS)
    return bool(flags & rulemessages.MSGFLAG_READ), box.windows[before:]


def test_a_rule_runs_on_the_messages_its_condition_matches(outlook):
    assert run(outlook, TO_ME, "ToMe") == (True, [])
    assert run(outlook, TO_ME, "ToBob") == (False, [])


def test_the_message_header_is_searched_case_sensitively(outlook):
    """Outlook 2016 and later search with instructions that Unicorn gets wrong, so the processor has none."""
    assert run(outlook, HEADER, "Header") == (True, [])
    assert run(outlook, HEADER, "HeaderUpper") == (False, [])


def test_a_rule_for_sent_messages_runs_on_them_and_from_run_rules_now(outlook):
    assert [run(outlook, SENT_RULE, "Plain", kind)[0] for kind in (ARRIVED, SENT, IN_FOLDER)] == [False, True, True]


def test_an_action_that_fails_adds_a_line_to_rules_in_error(outlook):
    [(window, rule, text)] = run(outlook, REDIRECT, "Plain")[1]
    assert (window, rule) == ("Rules in Error", "Redirect") and text.endswith(("Run Rules Now.", "current mode."))


def test_an_action_that_needs_office_stops_before_office_starts(outlook):
    """Office's start-up asks for a licence, so nothing here runs it."""
    with pytest.raises(EmuError, match="office-start"):
        run(outlook, PRINT, "Plain")
