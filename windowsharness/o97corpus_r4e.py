"""Outlook 97 corpus, round 4, group e: element IDs 0x00DA and 0x00DB ("sent to people or public group" as Cc, and
without), which no definition table has.

Convert_Assistant_SentToAsCc: Inbox Assistant rows whose Sent To also tests PR_RECIPIENT_TYPE; the type test makes
no element, so they convert to 0x00CC, never 0x00DA or 0x00DB. Elements_Load_*: a rules file with its 0x00CC changed
to 0x00DA or 0x00DB, with its AddressParameter or with none; Outlook 97 refuses both the same way, before it reads
anything after the ID.
"""

import struct
from typing import List

from .o97corpus import DELETE_IT, SENT_DIRECTLY, Case, RuleSpec
from .o97corpus_r3a import every, note, rules_file, shown
from .o97corpus_r3b import PR_MESSAGE_RECIPIENTS, PR_SEARCH_KEY, RELOP_EQ, got, person, row, rows
from .o97corpus_srv import _convert_start

PR_RECIPIENT_TYPE, MAPI_TO, MAPI_CC = 0x0C150003, 1, 2
BOB = "Bob Jones"


def cc_and(first: bool, kind: int = MAPI_CC):
    """Sent To Bob, with PR_RECIPIENT_TYPE = kind in the same RES_AND inside the RES_SUBRESTRICTION."""
    who = person(PR_SEARCH_KEY, BOB)
    is_cc = ("PROPERTY", RELOP_EQ, PR_RECIPIENT_TYPE, kind)

    def make(server):
        parts = [is_cc, who(server)] if first else [who(server), is_cc]
        return ("SUBRESTRICTION", PR_MESSAGE_RECIPIENTS, ("AND", parts))
    return make


CASE = Case(
    "Convert_Assistant_SentToAsCc", "Options",
    "Inbox Assistant rules testing a recipient's type with Sent To: PR_RECIPIENT_TYPE = MAPI_CC and Bob's search key "
    "in one RES_AND inside the RES_SUBRESTRICTION on PR_MESSAGE_RECIPIENTS (type first, and type second), "
    "PR_RECIPIENT_TYPE = MAPI_TO with Bob, and PR_RECIPIENT_TYPE = MAPI_CC alone: Yes converts them; the type test "
    "makes no element, so the first three become \"sent to Bob Jones\" (0x00CC), never 0x00DA or 0x00DB, and the "
    "last has no condition",
    [], start=_convert_start(),
    server_setup=rows(row("Cc Bob", cc_and(True)), row("Bob Cc", cc_and(False)), row("To Bob", cc_and(True, MAPI_TO)),
                      row("Cc only", ("SUBRESTRICTION", PR_MESSAGE_RECIPIENTS,
                                      ("PROPERTY", RELOP_EQ, PR_RECIPIENT_TYPE, MAPI_CC)))),
    expect=[got("Cc Bob", (0xCC, {"displayNames": [BOB]})), got("Bob Cc", (0xCC, {"displayNames": [BOB]})),
            got("To Bob", (0xCC, {"displayNames": [BOB]})), got("Cc only")])


SENT_TO = b"\x01\x80" + struct.pack("<I", 0xCC)      # the element's object tag (an object of the class already read)
DELETE = b"\x01\x80" + struct.pack("<I", 0x12D)      # the next element: "delete it"
BAD_FORMAT = "has a bad format."


def to_id(new_id: int, keep_parameter: bool):
    """The file with its one 0x00CC element given ID `new_id`; without `keep_parameter`, NumberOfParameters 0 and the
    AddressParameter's bytes taken out."""
    def change(data: bytes) -> bytes:
        at = data.index(SENT_TO)
        assert data.count(SENT_TO) == 1
        end = data.index(DELETE, at)
        head = data[:at] + b"\x01\x80" + struct.pack("<I", new_id)
        if keep_parameter:
            return head + data[at + 6:]
        return head + struct.pack("<I", 0) + data[end:]
    return change


def case(new_id: int, keep: bool) -> Case:
    name = f"Elements_Load_{new_id:04X}_{'Address' if keep else 'NoParameter'}"
    return Case(name, "Window", f"Outlook started with SentTo_Several's own copy, its 0x00CC changed to 0x{new_id:04X}"
                + (" with its AddressParameter left in place" if keep else ", NumberOfParameters 0 and no parameter")
                + ": refused with \"has a bad format.\" before anything after the ID is read; a rule is made and OK",
                [RuleSpec([SENT_DIRECTLY], [DELETE_IT], name="First")], starts_with="SentTo_Several", server_from="",
                profile_setup=rules_file(to_id(new_id, keep)), check=every(shown(BAD_FORMAT), note(name)))


LOAD_CASES = [case(i, k) for i in (0xDA, 0xDB) for k in (True, False)]


def cases() -> List[Case]:
    return [CASE] + LOAD_CASES
