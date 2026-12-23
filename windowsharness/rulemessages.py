"""Messages for running Outlook's rules on (outlook2002_run.py and the like): each differs from the first, PLAIN, in the
one or two things a condition can test. `make` puts one in a folder of the real mail store, as another program would.

The user is user@example.com (outlook2002_run.add_account). Bob sends every message unless it says otherwise.
"""
from __future__ import annotations

from typing import Dict, Tuple

from . import realmapi
from .mapisys import one_off_entry_id

PS_PUBLIC_STRINGS = bytes.fromhex("2903020000000000c000000000000046")
PSETID_COMMON = bytes.fromhex("0820060000000000c000000000000046")
PSETID_POST_RSS = bytes.fromhex("4120060000000000c000000000000046")
USER, BOB, ANN = ("Test User", "user@example.com"), ("Bob", "bob@example.com"), ("Ann", "ann@example.org")
TO, CC, BCC = 1, 2, 3
MSGFLAG_READ, MSGFLAG_UNSENT = 0x1, 0x8

DAY = 864_000_000_000  # in FILETIME units
JANUARY_2007 = 128_120_832_000_000_000  # 1 January 2007, 00:00 UTC

PR_MESSAGE_CLASS, PR_IMPORTANCE, PR_SENSITIVITY, PR_SUBJECT = 0x001A001E, 0x00170003, 0x00360003, 0x0037001E
PR_BODY, PR_TRANSPORT_MESSAGE_HEADERS, PR_MESSAGE_DELIVERY_TIME = 0x1000001E, 0x007D001E, 0x0E060040
PR_CLIENT_SUBMIT_TIME, PR_MESSAGE_FLAGS, PR_FLAG_STATUS = 0x00390040, 0x0E070003, 0x10900003
PR_JUNK, PR_RELEVANCE = 0x10830003, 0x10840003  # the junk-mail filter's verdict, and the relevance
KEYWORDS, ACCOUNT_NAME, ACCOUNT_STAMP, FLAG_REQUEST = "Keywords", 0x8580, 0x8581, 0x8530
RSS_SUBSCRIPTION = 0x8906  # the feed's name

# What each message has: "from" and "to" people, "named" properties, an "attachment", and any property by its tag.
MESSAGES: Dict[str, dict] = {
    "Plain": {},
    "NoRecipients": {"to": []},
    "ToMe": {"to": [(TO, USER)]},
    "ToMeAndAnn": {"to": [(TO, USER), (TO, ANN)]},
    "ToMeCcAnn": {"to": [(TO, USER), (CC, ANN)]},
    "CcMe": {"to": [(TO, ANN), (CC, USER)]},
    "BccMe": {"to": [(BCC, USER)]},
    "ToBob": {"to": [(TO, BOB)]},
    "CcBob": {"to": [(TO, ANN), (CC, BOB)]},
    "ToBobAndAnn": {"to": [(TO, BOB), (TO, ANN)]},
    "FromAnn": {"from": ANN},
    "FromMe": {"from": USER},
    "OnBehalfOfAnn": {"represents": ANN},
    "Subject": {PR_SUBJECT: "Your invoice"},
    "SubjectUpper": {PR_SUBJECT: "YOUR INVOICE"},
    "SubjectInside": {PR_SUBJECT: "Uninvoiced work"},
    "SubjectOther": {PR_SUBJECT: "A receipt"},
    "Body": {PR_BODY: "The invoice is attached."},
    "Header": {PR_TRANSPORT_MESSAGE_HEADERS: "Received: from invoice.example.com\r\nSubject: Hello\r\n"},
    "HeaderUpper": {PR_TRANSPORT_MESSAGE_HEADERS: "Received: from INVOICE.example.com\r\nSubject: Hello\r\n"},
    "High": {PR_IMPORTANCE: 2},
    "Low": {PR_IMPORTANCE: 0},
    "Normal": {PR_IMPORTANCE: 1},
    "Confidential": {PR_SENSITIVITY: 3},
    "Private": {PR_SENSITIVITY: 2},
    "Work": {"named": [(PS_PUBLIC_STRINGS, KEYWORDS, 0x101E, ["Work"])]},
    "WorkUpper": {"named": [(PS_PUBLIC_STRINGS, KEYWORDS, 0x101E, ["WORK"])]},
    "Homework": {"named": [(PS_PUBLIC_STRINGS, KEYWORDS, 0x101E, ["Homework"])]},
    "Home": {"named": [(PS_PUBLIC_STRINGS, KEYWORDS, 0x101E, ["Other", "Home"])]},
    "HomeAndWork": {"named": [(PS_PUBLIC_STRINGS, KEYWORDS, 0x101E, ["Home", "Work"])]},
    # A message with everything an action can clear: categories and a flag.
    "Busy": {PR_FLAG_STATUS: 2, "named": [(PS_PUBLIC_STRINGS, KEYWORDS, 0x101E, ["Home", "Work"]),
                                          (PSETID_COMMON, FLAG_REQUEST, 0x001E, "Follow up")]},
    # An Office document's properties, which Outlook posts in a folder with the document.
    "Document": {"named": [(PS_PUBLIC_STRINGS, "Author", 0x001E, "Kim Ellis"), (PS_PUBLIC_STRINGS, "Count", 0x0003, 5)]},
    "DocumentAuthorOnly": {"named": [(PS_PUBLIC_STRINGS, "Author", 0x001E, "Kim Ellis")]},
    "NetFolders": {PR_SUBJECT: "#NET FOLDERS# update"},
    "Junk": {PR_JUNK: 1},
    "Adult": {PR_JUNK: 2},
    "Relevance4": {PR_RELEVANCE: 4},
    "Relevance5": {PR_RELEVANCE: 5},
    "Relevance10": {PR_RELEVANCE: 10},
    "Relevance11": {PR_RELEVANCE: 11},
    "Attachment": {"attachment": b"text"},
    "Flagged": {PR_FLAG_STATUS: 2, "named": [(PSETID_COMMON, FLAG_REQUEST, 0x001E, "Follow up")]},
    "FlaggedCall": {PR_FLAG_STATUS: 2, "named": [(PSETID_COMMON, FLAG_REQUEST, 0x001E, "Call")]},
    "FlagDone": {PR_FLAG_STATUS: 1, "named": [(PSETID_COMMON, FLAG_REQUEST, 0x001E, "Follow up")]},
    "Size20K": {PR_BODY: "x" * 20_000},
    "Size200K": {PR_BODY: "x" * 200_000},
    "Before2007": {PR_MESSAGE_DELIVERY_TIME: JANUARY_2007 - 2 * DAY},
    "After2007": {PR_MESSAGE_DELIVERY_TIME: JANUARY_2007 + 2 * DAY},
    "OutOfOffice": {PR_MESSAGE_CLASS: "IPM.Note.Rules.OofTemplate.Microsoft"},
    "ReplyTemplate": {PR_MESSAGE_CLASS: "IPM.Note.Rules.ReplyTemplate.Microsoft"},
    "Vacation": {PR_MESSAGE_CLASS: "IPM.Note.Vacation"},
    "VacationLonger": {PR_MESSAGE_CLASS: "IPM.Note.Vacation.Long"},
    "MeetingRequest": {PR_MESSAGE_CLASS: "IPM.Schedule.Meeting.Request"},
    "MeetingCancelled": {PR_MESSAGE_CLASS: "IPM.Schedule.Meeting.Canceled"},
    "MeetingAccepted": {PR_MESSAGE_CLASS: "IPM.Schedule.Meeting.Resp.Pos"},
    "InfoPath": {PR_MESSAGE_CLASS: "IPM.InfoPathForm.Expenses"},
    "RSS": {PR_MESSAGE_CLASS: "IPM.Post.Rss", "from": ("news", "news"),
            "named": [(PSETID_POST_RSS, RSS_SUBSCRIPTION, 0x001E, "News")]},
    "Account": {"named": [(PSETID_COMMON, ACCOUNT_NAME, 0x001E, "mail.example.com"),
                          (PSETID_COMMON, ACCOUNT_STAMP, 0x001E, "1\1mail.example.com")]},
    "AccountHex": {"named": [(PSETID_COMMON, ACCOUNT_NAME, 0x001E, "mail.example.com"),
                             (PSETID_COMMON, ACCOUNT_STAMP, 0x001E, "00000001\1mail.example.com")]},
    "AccountNameOnly": {"named": [(PSETID_COMMON, ACCOUNT_NAME, 0x001E, "mail.example.com")]},
    "AccountOther": {"named": [(PSETID_COMMON, ACCOUNT_NAME, 0x001E, "other.example.com"),
                               (PSETID_COMMON, ACCOUNT_STAMP, 0x001E, "2\1other.example.com")]},
}


def _key(address: str) -> bytes:
    return f"SMTP:{address.upper()}\0".encode()


def _sender(person: Tuple[str, str], first: int) -> Dict[int, object]:
    """PR_SENDER_* (first 0x0C19) or PR_SENT_REPRESENTING_*: entry ID, name, type, address and search key."""
    name, address = person
    tags = {0x0C19: (0x0C190102, 0x0C1A001E, 0x0C1E001E, 0x0C1F001E, 0x0C1D0102),
            0x0041: (0x00410102, 0x0042001E, 0x0064001E, 0x0065001E, 0x003B0102)}[first]
    return dict(zip(tags, (one_off_entry_id(name, "SMTP", address), name, "SMTP", address, _key(address))))


def _recipient(kind: int, person: Tuple[str, str]) -> Dict[int, object]:
    name, address = person
    return {0x0C150003: kind, 0x3001001E: name, 0x3002001E: "SMTP", 0x3003001E: address, 0x300B0102: _key(address),
            0x0FFF0102: one_off_entry_id(name, "SMTP", address), 0x0FFE0003: 6}


def make(emu, folder: int, name: str) -> int:
    """Put message `name` in the folder; returns it, open."""
    spec = MESSAGES[name]
    sender = spec.get("from", BOB)
    props = {PR_MESSAGE_CLASS: "IPM.Note", PR_SUBJECT: "Hello", PR_BODY: "Text", PR_MESSAGE_FLAGS: 0,
             PR_MESSAGE_DELIVERY_TIME: JANUARY_2007 + 365 * DAY, PR_CLIENT_SUBMIT_TIME: JANUARY_2007 + 365 * DAY,
             **_sender(sender, 0x0C19), **_sender(spec.get("represents", sender), 0x0041),
             **{tag: value for tag, value in spec.items() if isinstance(tag, int)}}
    for guid, item, kind, value in spec.get("named", ()):
        props[realmapi.named_tags(emu, folder, guid, [item])[0] & 0xFFFF0000 | kind] = value
    message = realmapi.create_message(emu, folder, props, [_recipient(*r) for r in spec.get("to", [(TO, ANN)])])
    if "attachment" in spec:
        _attach(emu, message, spec["attachment"])
    return message


MESSAGE_CREATE_ATTACH, ATTACH_BY_VALUE = 16, 1


def _attach(emu, message: int, data: bytes) -> None:
    number, out = emu.alloc(4), emu.alloc(8)
    realmapi.check("CreateAttach", realmapi.vcall(emu, message, MESSAGE_CREATE_ATTACH, 0, 0, number, out))
    attachment = emu.ptr(out)
    realmapi.set_props(emu, attachment, {0x37050003: ATTACH_BY_VALUE, 0x3704001E: "notes.txt", 0x370B0003: 0xFFFFFFFF,
                                         0x37010102: data})
    realmapi.check("SaveChanges", realmapi.vcall(emu, attachment, realmapi.PROP_SAVE_CHANGES, 0))
    realmapi.vcall(emu, attachment, realmapi.UNKNOWN_RELEASE)
    realmapi.check("SaveChanges", realmapi.vcall(emu, message, realmapi.PROP_SAVE_CHANGES,
                                                 realmapi.KEEP_OPEN_READWRITE))
