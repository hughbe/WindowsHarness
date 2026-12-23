"""Outlook's own functions that run rules on a message, in every version from 2002 (outlook2002_run.py and so on).

The rules are in the format of Outlook 2002, which every later version imports. The rules with a condition mark the
message as read.
"""
import importlib
import struct

import pytest

from windowsharness import clock, forks, realmapi, registry, rulemessages
from windowsharness.emu import EmuError
from windowsharness.mapisys import HKCU
from windowsharness.outlook2002_run import ARRIVED, IN_FOLDER, SENT

IMPORT = 2
VERSIONS = ("2002", "2003", "2007", "2010", "2013", "2016", "2019", "2021", "2024", "365")
REFUSES = tuple(f"outlook{version}_run" for version in ("2019", "2021", "2024", "365"))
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

# With the document property Author, which contains "Kim", and Count, which is 5.
DOCUMENT = bytes.fromhex(
    "40420f000000140300000000000000000000000000000000000000000000000001000000010000000000000001004042"
    "0f000442006f00740068000100000000000000000000000000000000000000d50000000400ffff00000c004352756c65"
    "456c656d656e74900100000100000000000000010000000180640000000100000000000000010000000180df00000001"
    "000000000000000002000641007500740068006f0072001f00008f00000000034b0069006d0000000000000000000000"
    "0000000000000100000000000000020000000000000000000000000000000543006f0075006e0074000300008f000000"
    "000000000000000000000500000000000000010000000000000002000000000000000000000000000000000000000180"
    "4c010000000000000000000002000000000000000000000000000000")
# Play C:\ding.wav; start C:\none.exe; reply with C:\reply.oft; forward to Bob as an attachment.
SOUND = bytes.fromhex(
    "40420f000000140300000000000000000000000000000000000000000000000001000000010000000000000001004042"
    "0f000553006f0075006e00640001000000000000000000000000000000000000005b0000000300ffff00000c00435275"
    "6c65456c656d656e74900100000100000000000000010000000180640000000100000000000000010000000180360100"
    "0001000000000000000b43003a005c00640069006e0067002e0077006100760000000000020000000000000000000000"
    "00000000")
START = bytes.fromhex(
    "40420f000000140300000000000000000000000000000000000000000000000001000000010000000000000001004042"
    "0f00055300740061007200740001000000000000000000000000000000000000005b0000000300ffff00000c00435275"
    "6c65456c656d656e74900100000100000000000000010000000180640000000100000000000000010000000180490100"
    "0001000000000000000b43003a005c006e006f006e0065002e0065007800650000000000020000000000000000000000"
    "00000000")
REPLY = bytes.fromhex(
    "40420f000000140300000000000000000000000000000000000000000000000001000000010000000000000001004042"
    "0f00055200650070006c00790001000000000000000000000000000000000000005d0000000300ffff00000c00435275"
    "6c65456c656d656e749001000001000000000000000100000001806400000001000000000000000100000001802f0100"
    "0001000000000000000c43003a005c007200650070006c0079002e006f00660074000000000002000000000000000000"
    "000000000000")
ATTACH = bytes.fromhex(
    "40420f000000140300000000000000000000000000000000000000000000000001000000010000000000000001004042"
    "0f001346006f0072007700610072006400410073004100740074006100630068006d0065006e00740001000000000000"
    "00000000000000000000000000540100000300ffff00000c004352756c65456c656d656e749001000001000000000000"
    "000100000001806400000001000000000000000100000001804701000001000000000000000100000000000000080000"
    "00f80000000300150c0000000001000000000000000300fe0f0000000006000000000000000201ff0f00000000310000"
    "00800000001f00013000000000b1000000000000001f00023000000000b9000000000000001f00033000000000c30000"
    "000000000002010b300000000015000000e30000000300003900000000000000000000000000000000812b1fa4bea310"
    "199d6e00dd010f540200000000426f6200534d545000626f62406578616d706c652e636f6d0042006f00620000005300"
    "4d0054005000000062006f00620040006500780061006d0070006c0065002e0063006f006d000000534d54503a424f42"
    "404558414d504c452e434f4d0001000000000000000000000002000000000000000000000000000000")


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


def test_document_properties_are_named_properties_and_all_must_match(outlook):
    """An Office document property is a named property in PS_PUBLIC_STRINGS."""
    assert run(outlook, DOCUMENT, "Document") == (True, [])
    assert run(outlook, DOCUMENT, "DocumentAuthorOnly") == (False, [])


def test_a_sound_is_played_and_not_again_within_10_seconds(outlook):
    """From Outlook 2010 on, the 10 seconds start even when the file wasn't there."""
    emu = outlook[1].emu
    assert "doesn't exist" in run(outlook, SOUND, "Plain")[1][0][2]
    emu.files["C:\\DING.WAV"] = bytearray(b"RIFF\x04\0\0\0WAVE")
    played, seen = emu.state.setdefault("sounds_played", []), []
    for wait in (0, 11, 0):
        clock.set_now(emu, clock.now(emu) + wait * 1_000_000)
        assert run(outlook, SOUND, "Plain")[1] == []
        seen.append(len(played))
    early = outlook[0].__name__.endswith(("2002_run", "2003_run", "2007_run"))
    assert seen == ([1, 2, 2] if early else [0, 1, 1]) and played[0][0] == "C:\\ding.wav"


def test_a_program_is_started(outlook):
    """Outlook 2019 and later refuse the action, unless a registry value allows it."""
    emu = outlook[1].emu
    emu.files["C:\\NONE.EXE"] = bytearray(b"MZ")
    lines = run(outlook, START, "Plain")[1]
    if outlook[0].__name__.endswith(REFUSES):
        assert lines[0][2] == "This action is not available in the current mode."
    else:
        assert lines == [] and ("ShellExecute", "open", "C:\\none.exe", "", "", 1) in emu.events


@pytest.mark.parametrize("action", [REPLY, ATTACH], ids=["reply", "attach"])
def test_an_action_that_needs_a_running_outlook_fails_and_starts_no_program(outlook, action):
    emu = outlook[1].emu
    before = len(emu.events)
    [(window, _, _)] = run(outlook, action, "Plain")[1]
    assert window == "Rules in Error"
    assert not [e for e in emu.events[before:] if e[0] in ("CreateProcess", "StartProgram")]


def test_an_action_that_needs_office_stops_before_office_starts(outlook):
    """Office's start-up asks for a licence, so nothing here runs it."""
    with pytest.raises(EmuError, match="office-start"):
        run(outlook, PRINT, "Plain")


# From RSS feeds with "News" in the title (Outlook 2007's format); an alert e-mail with the ID {ALERT-ID} (Outlook 2003's);
# the sender is in the address book "Contacts", whose entry ID here is 0000000001020304.
FEED = bytes.fromhex(
    "804f1200000014060000000000000000000000000000000000000000000000000100000001000000000000000100804f"
    "12000752005300530046006500650064000100000000000000000000000000000000000000570000000400ffff00000c"
    "004352756c65456c656d656e749001000001000000000000000100000001806400000001000000000000000100000001"
    "80f50000000100000000000000046e0065007700730001804c0100000000000000000000020000000000000000000000"
    "00000000")
ALERT = bytes.fromhex(
    "e0c81000000014040000000000000000000000000000000000000000000000000100000001000000000000000100e0c8"
    "10000741006c006500720074004900640001000000000000000000000000000000000000007b0000000400ffff00000c"
    "004352756c65456c656d656e749001000001000000000000000100000001806400000001000000000000000100000001"
    "80f3000000010000000000000016530074006f0063006b00200061006c0065007200740001007b0041004c0045005200"
    "54002d00490044007d0001804c010000000000000000000002000000000000000000000000000000")
ADDRESS_BOOK = bytes.fromhex(
    "40420f000000140300000000000000000000000000000000000000000000000001000000010000000000000001004042"
    "0f000b410064006400720065007300730042006f006f006b0001000000000000000000000000000000000000006b0000"
    "000400ffff00000c004352756c65456c656d656e74900100000100000000000000010000000180640000000100000000"
    "000000010000000180f000000001000000000000000800000000000000010203040843006f006e007400610063007400"
    "730001804c010000000000000000000002000000000000000000000000000000")
OFFICE = {"2007": "12.0", "2010": "14.0", "2013": "15.0"}


def _message(monkeypatch, name, props=(), **spec):
    monkeypatch.setitem(rulemessages.MESSAGES, name, {**dict(props), **spec})


def test_an_rss_condition_needs_the_setting_and_the_feeds_whole_name(outlook, monkeypatch):
    """The setting is EnableRulesOnAllRss under the version's own key. Office reads it once, so each half has its own copy
    of the machine."""
    module, box = outlook
    version = module.__name__.split("outlook")[1][:-4]
    if version in ("2002", "2003"):
        pytest.skip("the condition came with Outlook 2007")
    for name, feed in (("News", "NEWS"), ("Longer", "News today")):
        _message(monkeypatch, name, props={rulemessages.PR_MESSAGE_CLASS: "IPM.Post.Rss"}, named=[
            (rulemessages.PSETID_POST_RSS, rulemessages.RSS_SUBSCRIPTION, 0x001E, feed)])

    def matches(on):
        if on:
            path = f"Software\\Microsoft\\Office\\{OFFICE.get(version, '16.0')}\\Outlook\\Options\\RSS"
            registry.table(box.emu)[(HKCU, path)] = {"EnableRulesOnAllRss": (4, struct.pack("<I", 1))}
        return [run(outlook, FEED, name)[0] for name in ("News", "Longer")]

    assert dict(forks.each([False, True], matches, workers=2)) == {False: [False, False], True: [True, False]}


def test_an_alerts_id_is_searched_for_in_the_header_case_sensitively(outlook, monkeypatch):
    if outlook[0].__name__.endswith("outlook2002_run"):
        pytest.skip("the condition came with Outlook 2003")
    for name, header in (("Alert", "X-Alert: {ALERT-ID}\r\n"), ("Lower", "X-Alert: {alert-id}\r\n")):
        _message(monkeypatch, name, props={rulemessages.PR_TRANSPORT_MESSAGE_HEADERS: header})
    assert run(outlook, ALERT, "Alert")[0] and not run(outlook, ALERT, "Lower")[0]


def test_the_sender_is_looked_up_in_the_address_list_by_address_and_type(outlook, monkeypatch):
    """The Outlook Address Book with Bob in a contacts folder, in a copy of the machine whose session is opened again."""
    module, box = outlook
    emu, placeholder = box.emu, struct.pack("<I", 8) + bytes.fromhex("0000000001020304")
    _message(monkeypatch, "Bob", **{"from": ("Someone", "BOB@EXAMPLE.COM")})
    _message(monkeypatch, "OtherType", props={0x0C1E001E: "EX"}, **{"from": ("Bob", "bob@example.com")})
    _message(monkeypatch, "SameName", **{"from": ("Bob Example", "other@example.com")})

    def matches(_):
        contacts = realmapi.create_folder(emu, realmapi.ipm_subtree(emu, box.store), "Friends", "IPF.Contact")
        realmapi.create_contact(emu, contacts, "Bob Example", "bob@example.com")
        realmapi.add_contacts_list(emu, box.session, box.store, contacts, "Friends")
        box.session = realmapi.logon(emu, "Rules")
        emu.put_ptr(box._at(box.SESSION), box.session)
        [entry] = [r[realmapi.PR_ENTRYID] for r in realmapi.address_lists(emu, box.session) if r[realmapi.PR_DEPTH] == 1]
        data = ADDRESS_BOOK.replace(placeholder, struct.pack("<I", len(entry)) + entry)
        return [run(outlook, data, name)[0] for name in ("Bob", "OtherType", "SameName")]

    [(_, found)] = forks.each([0], matches, workers=1)
    assert found == [True, False, False]
