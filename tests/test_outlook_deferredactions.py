"""Outlook's own functions for a rule that the Exchange server hands back (deferredactions.py), and its bugs with a server
that fails, dates and custom actions, in every version from 2002. The rules are in the format of Outlook 2002, which every
later version imports.
"""
import importlib
import struct

import pytest

from windowsharness import deferredactions, forks, mapi, realmapi, rulemessages, serverrules, winapi
from windowsharness.emu import EmuError

IMPORT, EXPORT, FORMAT = 2, 4, 1000000
VERSIONS = ("2002", "2003", "2007", "2010", "2013", "2016", "2019", "2021", "2024", "365")
CUSTOM_ACTIONS = ("2002", "2003", "2007", "2010")  # the versions that run one
LOCAL_DATES = ("2019", "2021", "2024", "365")
NETWORK_ERROR = 0x80040115
MINUTE = 600_000_000
# Assign it to the categories Work and New.
CATEGORIZE = bytes.fromhex(
    "40420f000000140300000000000000000000000000000000000000000000000001000000010000000000000001004042"
    "0f000a430061007400650067006f00720069007a00650001000000000000000000000000000000000000005500000003"
    "00ffff00000c004352756c65456c656d656e749001000001000000000000000100000001806400000001000000000000"
    "000100000001803301000001000000000000000857006f0072006b003b004e0065007700000000000200000000000000"
    "0000000000000000")
# With "invoice" in the subject, and assigned to Work: mark it as read.
BOTH = bytes.fromhex(
    "40420f000000140300000000000000000000000000000000000000000000000001000000010000000000000001004042"
    "0f000442006f00740068000100000000000000000000000000000000000000740000000500ffff00000c004352756c65"
    "456c656d656e74900100000100000000000000010000000180640000000100000000000000010000000180cd00000001"
    "000000000000000769006e0076006f006900630065000180d700000001000000000000000457006f0072006b0001804c"
    "010000000000000000000002000000000000000000000000000000")
# With "invoice" in the subject, mark it as read.
SUBJECT = bytes.fromhex(
    "40420f000000140300000000000000000000000000000000000000000000000001000000010000000000000001004042"
    "0f00075300750062006a0065006300740001000000000000000000000000000000000000005d0000000400ffff00000c"
    "004352756c65456c656d656e749001000001000000000000000100000001806400000001000000000000000100000001"
    "80cd00000001000000000000000769006e0076006f0069006300650001804c0100000000000000000000020000000000"
    "00000000000000000000")
# Two rules: delete it, and show a New Item Alert.
TWO = bytes.fromhex(
    "40420f000000140300000000000000000000000000000000000000000000000001000000010000000000000002004042"
    "0f0006440065006c006500740065000100000000000000000000000000000000000000400000000300ffff00000c0043"
    "52756c65456c656d656e749001000001000000000000000100000001806400000001000000000000000100000001802d"
    "0100000000000040420f00044e0065007800740001000000000000000000000000000000000000003800000003000180"
    "900100000100000000000000010000000180640000000100000000000000010000000180370100000100000000000000"
    "000000000000000002000000000000000000000000000000")
# Received after 1 January 2007 00:00, mark it as read.
DATE = bytes.fromhex(
    "40420f000000140300000000000000000000000000000000000000000000000001000000010000000000000001004042"
    "0f000944006100740065004100660074006500720001000000000000000000000000000000000000006e0000000400ff"
    "ff00000c004352756c65456c656d656e7490010000010000000000000001000000018064000000010000000000000001"
    "0000000180e100000001000000000000000100000000000000000000006015e340000000000000000000000000000000"
    "0001804c010000000000000000000002000000000000000000000000000000")
# Perform a custom action: export 2 of C:\actions.dll.
CUSTOM = bytes.fromhex(
    "40420f000000140300000000000000000000000000000000000000000000000001000000010000000000000001004042"
    "0f000743007500730074006f006d0032000100000000000000000000000000000000000000880000000300ffff00000c"
    "004352756c65456c656d656e749001000001000000000000000100000001806400000001000000000000000100000001"
    "803f01000001000000000000001434002e0030003b0043003a005c0061006300740069006f006e0073002e0064006c00"
    "6c003b00320003540077006f000476003a002000310005560061006c0075006500000000000200000000000000000000"
    "0000000000")


@pytest.fixture(scope="module", params=VERSIONS)
def outlook(request):
    module = importlib.import_module(f"windowsharness.outlook{request.param}_run")
    box = module.Mailbox(module.emulator())
    return request.param, module, box, serverrules.Server(box, request.param)


def alone(work):
    """The result of `work` in a copy of the process, for work that ends Outlook or changes what later tests use."""
    [(_, result)] = forks.each([0], lambda _: work(), workers=1)
    assert not isinstance(result, forks.ChildError), result
    return result


def load(outlook, data):
    rules = outlook[1].Rules(outlook[2].emu)
    assert rules.load(data, IMPORT)[0] == 0
    return rules


def is_read(emu, message):
    return bool(realmapi.get_prop(emu, message, rulemessages.PR_MESSAGE_FLAGS) & rulemessages.MSGFLAG_READ)


def categories(box):
    names = realmapi.named_tags(box.emu, box.folder, rulemessages.PS_PUBLIC_STRINGS, ["Keywords"])
    return names[0] & 0xFFFF0000 | 0x101E


def hand_back(outlook, data, name, provider=None):
    """Upload the rule, and give Outlook the deferred action message the server would leave for a new message. Returns the
    message, opened again, and whether Outlook deleted the deferred action message."""
    version, _, box, server = outlook
    server.table.rows, server.table.changes = [], []
    assert server.upload(load(outlook, data)) == 0
    [(_, [(_, row)])] = server.table.changes
    mapi.actions(box.emu).clear()
    deferred = deferredactions.DeferredActions(box, version)
    message = rulemessages.make(box.emu, box.folder, name)
    deferred.run(dict(row), message, provider=provider)
    deleted = deferred.delete if version == "2007" else "DeleteMessages" in repr(mapi.actions(box.emu))
    entry_id = realmapi.get_prop(box.emu, message, deferredactions.PR_ENTRYID)
    return realmapi.open_entry(box.emu, box.store, entry_id), deleted


def test_a_rule_the_server_hands_back_runs_on_the_original_message(outlook):
    message, deleted = alone(lambda: _categories_after(outlook))
    assert sorted(message) == ["New", "Work"] and deleted


def _categories_after(outlook):
    message, deleted = hand_back(outlook, CATEGORIZE, "Plain")
    return [str(name) for name in realmapi.get_prop(outlook[2].emu, message, categories(outlook[2]))], deleted


def test_a_rule_of_another_program_is_left_alone(outlook):
    if outlook[0] == "2007":
        pytest.skip("the function that looks at the provider needs a started Outlook")
    assert not alone(lambda: hand_back(outlook, CATEGORIZE, "Plain", "Other")[1])


def test_the_conditions_are_tested_again_only_with_a_client_only_one(outlook):
    """With one, all of them are, also those the server has tested."""
    emu = outlook[2].emu
    ran = alone(lambda: [is_read(emu, hand_back(outlook, data, name)[0])
                         for data, name in ((SUBJECT, "Plain"), (BOTH, "Work"))])
    assert ran == [True, False]


def test_both_rules_are_turned_off_when_the_server_refuses_them(outlook):
    _, _, box, server = outlook

    def upload():
        server.table.ModifyTable = lambda emu, flags, p_list: NETWORK_ERROR
        rules = load(outlook, TWO)
        before, error = rules.save(FORMAT, EXPORT)[1], server.upload(rules)
        return error, enabled(before), enabled(rules.save(FORMAT, EXPORT)[1])

    assert alone(upload) == (0, [1, 1], [0, 0])


def enabled(data):
    """Whether each rule of TWO is on: the number after its name."""
    found = [data.index(name.encode("utf-16-le")) + 2 * len(name) for name in ("Delete", "Next")]
    return [struct.unpack_from("<I", data, at)[0] for at in found]


def test_a_person_condition_with_no_people_ends_outlook_when_uploaded(outlook):
    """Outlook has deleted the old rule by then."""
    _, module, box, server = outlook
    bob = b"SMTP:BOB@EXAMPLE.COM\0"

    def upload():
        server.table.rows = [{
            0x66740014: 1, 0x66760003: 10, 0x66770003: 1, 0x667900FD: ("PROPERTY", 4, 0x0C1D0102, (0x0C1D0102, bob)),
            0x668000FE: (1, [{"type": "OP_DELETE", "flavor": 0, "flags": 0}]), 0x6681001E: "RuleOrganizer",
            0x6682001F: "Theirs", 0x66830003: 0, 0x66840102: struct.pack("<IId", 1, 7, 43210.5)}]
        rules = module.Rules(box.emu)
        assert server.read(rules) == 0
        try:
            server.upload(rules)
        except EmuError as error:
            return "0xC0000005" in str(error), server.table.rows
        return None

    assert alone(upload) == (True, [])


def test_a_date_is_compared_in_utc_before_outlook_2019(outlook):
    version, _, box, _ = outlook

    def matches():
        winapi.set_time_zone(box.emu, 300, "UTC-5")
        rules, seen = load(outlook, DATE), []
        for minutes in (-1, 1, 299, 301):
            rulemessages.MESSAGES["At"] = {0x0E060040: rulemessages.JANUARY_2007 + minutes * MINUTE}
            message = rulemessages.make(box.emu, box.folder, "At")
            box.run(rules, message)
            seen.append(is_read(box.emu, message))
        return seen

    assert alone(matches) == ([False, False, False, True] if version in LOCAL_DATES else [False, True, True, True])


def test_an_emptied_element_ends_outlook_before_the_rules_are_written(outlook):
    rules, emu = load(outlook, SUBJECT), outlook[2].emu
    assert alone(lambda: _save_with_empty_slot(emu, rules, 0xCD)) == 1


def _save_with_empty_slot(emu, rules, element):
    size, seen, todo, pointers, holders = emu.pointer_size, {rules.address}, [rules.address], {}, []
    while todo and len(seen) < 4000:
        at = todo.pop(0)
        for offset in range(0, 0xC0, size):
            try:
                value = emu.ptr(at + offset)
                identifier = emu.u32(value + size) if 0x10000 < value < 1 << 33 and not value % 4 else None
            except Exception:  # not a pointer
                continue
            if identifier is None:
                continue
            pointers.setdefault(value, set()).add(at + offset)
            if identifier == element:
                holders.append(at + offset)
            if value not in seen:
                seen.add(value)
                todo.append(value)
    slots = {slot for holder in holders for slot in pointers.get(holder - size, ())}
    whole, ended = rules.save(FORMAT, EXPORT)[1], 0
    for slot in slots:  # one is the list's
        kept = emu.ptr(slot)
        emu.put_ptr(slot, 0)
        try:
            assert rules.save(FORMAT, EXPORT)[1] == whole
        except EmuError as error:
            ended += "0xC0000005" in str(error)
        emu.put_ptr(slot, kept)
    return ended


class Action(mapi.CustomAction):
    raises = False

    def Run(self, emu, *arguments):
        emu.events.append(("ran",))
        return winapi.HANDLERS["RaiseException"][0](emu, 0xE06D7363, 1, 0, 0) if self.raises else 0


def custom_action(outlook, raises):
    """Run the custom action, save the rules, load them again and run it again: the exports that Outlook asked for."""
    asked, emu = [], outlook[2].emu

    def export(number):
        return (lambda emu: (asked.append(number), Action(emu).address)[1]), 0

    Action.raises = raises
    winapi.FAKE_MODULES["ACTIONS.DLL"] = {1: export(1), 2: export(2)}
    data = CUSTOM
    for _ in range(2):
        rules = load(outlook, data)
        try:
            outlook[2].run(rules, rulemessages.make(emu, outlook[2].folder, "Plain"))
        except EmuError as error:
            return asked, "0xE06D7363" in str(error)
        data = rules.save(FORMAT, EXPORT)[1]
    return asked, False


def test_a_custom_action_loses_its_number_and_can_end_outlook(outlook):
    if outlook[0] not in CUSTOM_ACTIONS:
        pytest.skip("this version doesn't run custom actions")
    assert alone(lambda: custom_action(outlook, False)) == ([2, 1], False)
    assert alone(lambda: custom_action(outlook, True)) == ([2], True)
