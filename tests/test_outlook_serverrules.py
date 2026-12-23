"""Outlook's own functions that write rules to an Exchange server and read them back (serverrules.py), in every version from
2002. The rules are in the format of Outlook 2002, which every later version imports.
"""
import importlib
import struct

import pytest

from windowsharness import realmapi, serverrules

IMPORT, EXPORT, FORMAT = 2, 4, 1000000
VERSIONS = ("2002", "2003", "2007", "2010", "2013", "2016", "2019", "2021", "2024", "365")
(PR_RULE_ID, PR_RULE_SEQUENCE, PR_RULE_STATE, PR_RULE_CONDITION, PR_RULE_ACTIONS, PR_RULE_PROVIDER, PR_RULE_NAME, PR_RULE_LEVEL,
 PR_RULE_PROVIDER_DATA) = (0x66740014, 0x66760003, 0x66770003, 0x667900FD, 0x668000FE, 0x6681001E, 0x6682001F, 0x66830003,
                           0x66840102)
PR_ENTRYID, PR_IPM_WASTEBASKET_ENTRYID = 0x0FFF0102, 0x35E30102
ST_ENABLED, ST_EXIT_LEVEL = 0x1, 0x10
# With "invoice" in the subject, mark it as read.
SUBJECT = bytes.fromhex(
    "40420f000000140300000000000000000000000000000000000000000000000001000000010000000000000001004042"
    "0f00075300750062006a0065006300740001000000000000000000000000000000000000005d0000000400ffff00000c"
    "004352756c65456c656d656e749001000001000000000000000100000001806400000001000000000000000100000001"
    "80cd00000001000000000000000769006e0076006f0069006300650001804c0100000000000000000000020000000000"
    "00000000000000000000")
# Delete it.
DELETE = bytes.fromhex(
    "40420f000000140300000000000000000000000000000000000000000000000001000000010000000000000001004042"
    "0f0006440065006c006500740065000100000000000000000000000000000000000000400000000300ffff00000c0043"
    "52756c65456c656d656e749001000001000000000000000100000001806400000001000000000000000100000001802d"
    "010000000000000000000002000000000000000000000000000000")


@pytest.fixture(scope="module", params=VERSIONS)
def outlook(request):
    module = importlib.import_module(f"windowsharness.outlook{request.param}_run")
    box = module.Mailbox(module.emulator())
    return module, box, serverrules.Server(box, request.param)


def upload(outlook, data):
    """The row that uploading a file with one rule writes."""
    module, box, server = outlook
    rules, server.table.rows, server.table.changes = module.Rules(box.emu), [], []
    assert rules.load(data, IMPORT)[0] == 0 and server.upload(rules) == 0
    [(_, [(_, row)])] = server.table.changes
    return dict(row)


def read(outlook, row):
    """The rules file that the server's one row gives."""
    module, box, server = outlook
    rules, server.table.rows = module.Rules(box.emu), [{**row, PR_RULE_ID: 1}]
    assert server.read(rules) == 0 and rules.count == 1
    return rules.save(FORMAT, EXPORT)[1]


def has(data, element):
    return struct.pack("<HI", 0x8001, element) in data


def test_a_client_rule_is_uploaded_whole_in_a_deferred_action(outlook):
    row = upload(outlook, SUBJECT)
    assert row[PR_RULE_PROVIDER] == "RuleOrganizer2" and row[PR_RULE_STATE] == ST_ENABLED
    assert "CONTENT" in repr(row[PR_RULE_CONDITION]) and "invoice" in repr(row[PR_RULE_CONDITION])
    [action] = row[PR_RULE_ACTIONS][1]
    assert action["type"] == "OP_DEFER_ACTION" and b"CRuleElement" in action["data"]
    back = read(outlook, row)
    assert has(back, 0xCD) and has(back, 0x14C)


def test_delete_is_uploaded_as_a_move_to_deleted_items(outlook):
    """Outlook asks its own session object for the folder."""
    row, box = upload(outlook, DELETE), outlook[1]
    assert row[PR_RULE_PROVIDER] == "RuleOrganizer" and row[PR_RULE_STATE] == ST_ENABLED | ST_EXIT_LEVEL
    [action] = row[PR_RULE_ACTIONS][1]
    assert action["type"] == "OP_MOVE"
    assert action["folder"] == realmapi.get_prop(box.emu, box.store, PR_IPM_WASTEBASKET_ENTRYID)


def test_a_server_rule_that_moves_messages_is_read_with_its_folder(outlook):
    box = outlook[1]
    emu = box.emu
    folder, store = (realmapi.get_prop(emu, it, PR_ENTRYID) for it in (box.folder, box.store))
    action = {"type": "OP_MOVE", "flavor": 0, "flags": 0, "store": store, "folder": folder}
    back = read(outlook, {
        PR_RULE_SEQUENCE: 10, PR_RULE_STATE: ST_ENABLED, PR_RULE_CONDITION: ("BITMASK", 1, 0x0E070003, 0x10),
        PR_RULE_ACTIONS: (1, [action]), PR_RULE_PROVIDER: "RuleOrganizer", PR_RULE_NAME: "Theirs", PR_RULE_LEVEL: 0,
        PR_RULE_PROVIDER_DATA: struct.pack("<IId", 1, 7, 43210.5)})
    assert has(back, 0x12C) and folder in back and store in back
