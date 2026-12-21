"""Outlook 98's second round of corpus cases (o98corpus): Outlook 98's rules acting on mail, and its rules on the
Exchange server.

    python -m windowsharness.o98corpus_r2 --out DIR [--only NAME...] [--coverage FILE] [--jobs N]

Each case makes its rules in the Rules Wizard, as round 1 did (o98corpus_r1), saves them with OK, and then lets mail
arrive at the Exchange server (o97corpus_run.arrive) or sends mail (o97corpus_run.send) while Outlook 98 runs. Its
check says what happened to each message. What the rules did and what the server holds after the case are also
written as JSON to the folder in R2_NOTES (when it is set), one file per case, for the write-up.

Sections:
* Conditions and Exceptions: each received condition and exception, with a message it matches and one it doesn't.
  In the plain cases Personal Folders is the profile's default store, so the Exchange transport downloads each
  message to it and Outlook 98 runs the rules on it there itself; Update server is Manually, so nothing reaches the
  server. In the _Server cases the mailbox is the default store and the rules go to the server: the server runs
  what it can, and sends deferred action messages for the rest.
"""

from __future__ import annotations

import json
import os
import sys
from dataclasses import dataclass, field, replace
from typing import Callable, Dict, List, Optional, Sequence

from . import exstore, o97corpus as c, o98corpus
from .o97corpus import Case, RuleSpec
from .o97corpus_run import (BUDGET, BUSINESS, PR_MESSAGE_CC_ME, PR_MESSAGE_RECIP_ME, PR_MESSAGE_TO_ME,
                            PS_PUBLIC_STRINGS, PSETID_COMMON, after_ok, arrive, click_main_window, downloaded,
                            mail_is, received_by,
                            server_of)
from .o98corpus_r1 import MAILBOX_PATH, plain

PROJECTS = MAILBOX_PATH + ["Projects"]
ARCHIVE = ["Personal Folders", "Archive"]
NOTES = os.environ.get("R2_NOTES")

# Message properties the messages are given (MS-OXPROPS)
PR_SUBJECT, PR_BODY, PR_MESSAGE_CLASS = 0x0037001E, 0x1000001E, 0x001A001E
PR_IMPORTANCE, PR_SENSITIVITY = 0x00170003, 0x00360003
PR_TRANSPORT_MESSAGE_HEADERS = 0x007D001E
PR_FLAG_STATUS = 0x10900003
PR_MESSAGE_DELIVERY_TIME = 0x0E060040
PR_ATTACH_METHOD, PR_ATTACH_FILENAME, PR_ATTACH_DATA_BIN = 0x37050003, 0x3704001E, 0x37010102
PR_DISPLAY_NAME, PR_ADDRTYPE, PR_EMAIL_ADDRESS = 0x3001001E, 0x3002001E, 0x3003001E
PR_ENTRYID, PR_SEARCH_KEY, PR_RECIPIENT_TYPE = 0x0FFF0102, 0x300B0102, 0x0C150003
JUNK_PROPERTY = 0x10830003  # the junk-mail property Outlook 98 tests for 0x00EB and 0x00EC (spec 0x00EB, Junk mail)


# ----- what happened, for the write-up -------------------------------------------------------------------------------

def _note(name: str, **values) -> None:
    if not NOTES:
        return
    os.makedirs(NOTES, exist_ok=True)
    with open(os.path.join(NOTES, name + ".json"), "w", encoding="utf-8") as f:
        json.dump(values, f, indent=1, default=lambda v: v.hex() if isinstance(v, (bytes, bytearray)) else repr(v))


def _value(v):
    return bytes(v).hex() if isinstance(v, (bytes, bytearray)) else v


def server_rows(emu) -> List[dict]:
    """The RuleOrganizer rules on Kim's Inbox on the server: name, sequence, state, user flags, level, provider
    data, and the decoded condition and actions with their bytes, as the server holds them."""
    from . import exstore

    server = server_of(emu)
    inbox = server.store(server.mailboxes[0]).special[exstore.SPECIAL.index("Inbox")]
    rows = []
    for r in inbox.rules:
        if str(r.get(exstore.PR_RULE_PROVIDER, "")) != "RuleOrganizer":
            continue
        row = {"name": r.get(exstore.PR_RULE_NAME)}
        for key, tag in (("sequence", 0x66760003), ("state", 0x66770003), ("user_flags", 0x66780003),
                         ("level", 0x66830003), ("provider_data", 0x66840102)):
            if tag in r:
                row[key] = _value(r[tag])
        for key, tag in (("condition", exstore.PR_RULE_CONDITION), ("actions", exstore.PR_RULE_ACTIONS)):
            got = r.get(tag)
            row[key] = getattr(got, "decoded", got)
            row[key + "_raw"] = bytes(getattr(got, "raw", b"") or b"").hex()
        rows.append(row)
    return rows


def mail_sent(emu) -> List[dict]:
    """What left through the server: the SMTP connector's messages, and the messages in the other mailboxes'
    Inboxes, each by subject and class."""
    from . import exstore

    server = server_of(emu)
    out = []
    for props, table, _ in server.connectors.get("SMTP", []):
        p = exstore.with_subject(props)
        out.append({"via": "SMTP", "subject": p.get(PR_SUBJECT), "class": p.get(PR_MESSAGE_CLASS),
                    "to": [r.get(PR_DISPLAY_NAME) for r in table]})
    for mailbox in server.mailboxes[1:]:
        inbox = server.store(mailbox).special[exstore.SPECIAL.index("Inbox")]
        for m in inbox.messages:
            p = exstore.with_subject(m.props)
            out.append({"via": mailbox.alias, "subject": p.get(PR_SUBJECT), "class": p.get(PR_MESSAGE_CLASS)})
    return out


def mailbox_contents(emu) -> Dict[str, List[str]]:
    """The subjects in each folder of Kim's mailbox on the server that holds any."""
    from . import exstore

    server = server_of(emu)
    store = server.store(server.mailboxes[0])
    return {f.name: sorted(str(exstore.with_subject(m.props).get(PR_SUBJECT)) for m in f.messages)
            for f in store.folders.values() if f.messages}


def pst_contents(emu) -> Dict[str, List[str]]:
    """The subjects in each top folder of Personal Folders (the default store) that holds any, read through MAPI."""
    from . import realmapi as rm

    store = rm.default_store(emu, rm.shared_session(emu))
    out = {}
    for name, f in rm.folders_by_name(emu, store).items():
        rows = rm.contents(emu, f)
        if rows:
            out[name] = sorted(str(r.get(PR_SUBJECT)) for r in rows)
    return out


def noted(name: str, pst: bool = False, then: Optional[Callable] = None):
    """A check: what the case left (the folders' messages, the server's rows, the mail sent and the messages shown)
    noted for the write-up; then `then`'s problems."""
    def check(emu, built) -> List[str]:
        values = {"messages": built.messages, "server_rules": server_rows(emu), "sent": mail_sent(emu),
                  "mailbox": mailbox_contents(emu)}
        if pst:
            values["personal_folders"] = pst_contents(emu)
        _note(name, **values)
        return then(emu, built) if then is not None else []
    return check


def pst_holds(**wanted):
    """A check: the subjects of the messages in folders of Personal Folders (the default store), by folder name,
    read through MAPI as Outlook has them."""
    def check(emu, built) -> List[str]:
        got = pst_contents(emu)
        return [f"Personal Folders' {name} holds {got.get(name, [])!r}, not {sorted(subjects)!r}"
                for name, subjects in wanted.items() if got.get(name, []) != sorted(subjects)]
    return check


SYNC_LOG = "Synchronization Log: "  # the subject's start of the log Outlook 98 leaves in Deleted Items after an OST sync


def mailbox_holds(**wanted):
    """A check: the subjects of the messages in folders of Kim's mailbox on the server, by folder name. The
    synchronization log Outlook 98 itself puts in Deleted Items when it synchronizes its offline folder file isn't
    counted (the notes keep it)."""
    def check(emu, built) -> List[str]:
        got = {name: [s for s in subjects if not s.startswith(SYNC_LOG)]
               for name, subjects in mailbox_contents(emu).items()}
        return [f"the mailbox's {name} holds {got.get(name, [])!r}, not {sorted(subjects)!r}"
                for name, subjects in wanted.items() if got.get(name, []) != sorted(subjects)]
    return check


# ----- the messages ------------------------------------------------------------------------------------------------

@dataclass
class Mail:
    """A message for arrive: its subject, sender's mailbox, To and Cc mailboxes, more properties (by tag, or by a
    function of the store giving a named property's tag) and its attachments' properties. `me` is how Kim is among
    the recipients: MAPI_TO (1), MAPI_CC (2), or None for a Bcc recipient."""
    subject: str
    sender: str = "bob"
    to: Sequence[str] = ("kim",)
    cc: Sequence[str] = ()
    props: Dict = field(default_factory=dict)
    attachments: Sequence[dict] = ()
    me: Optional[int] = 1
    smtp_to: Sequence[str] = ()  # Internet addresses among the To recipients, after the mailboxes
    smtp_sender: Optional[str] = None  # an Internet sender in place of the mailbox

    def retitled(self, subject: str) -> "Mail":
        return replace(self, subject=subject)

    def extra(self, server) -> dict:
        """PidTagReceivedBy* and PidTagReceivedRepresenting* (received_by), PidTagMessageToMe, PidTagMessageCcMe
        and PidTagMessageRecipientMe as MS-OXOMSG 2.2.1.17-2.2.1.19 define them for the message's recipients, then
        the message's own properties."""
        store = server.store(server.mailboxes[0])
        props = {**received_by(server, "kim"), PR_MESSAGE_TO_ME: self.me == 1, PR_MESSAGE_CC_ME: self.me == 2,
                 PR_MESSAGE_RECIP_ME: self.me in (1, 2)}
        if self.smtp_sender:
            entry = internet(self.smtp_sender)
            for names in (exstore.SENDER, exstore.SENT_REPRESENTING):
                props.update({names[k]: entry[k] for k in names if k in entry})
        for tag, value in self.props.items():
            props[tag(store) if callable(tag) else tag] = value
        return props

    def step(self, settle: bool = True):
        rows = [{PR_DISPLAY_NAME: a, PR_ADDRTYPE: "SMTP", PR_EMAIL_ADDRESS: a, PR_RECIPIENT_TYPE: 1,
                 PR_ENTRYID: internet(a)["ENTRYID"], PR_SEARCH_KEY: internet(a)["SEARCH_KEY"]} for a in self.smtp_to]
        return arrive(self.subject, self.sender, self.to, self.cc, self.extra, settle=settle,
                      attachments=self.attachments, resolved=True, rows=rows)


def internet(address: str) -> dict:
    """An Internet address as a sender or recipient: SMTP, a one-off entry ID (MS-OXCDATA 2.2.5.1) and the search
    key ExchangeServer.sender makes for a mailbox, from the address type and address (o97corpus_r4y.from_lee)."""
    from . import exchange

    return {"NAME": address, "ADDRTYPE": "SMTP", "EMAIL": address,
            "ENTRYID": exchange.one_off_entry_id(address, "SMTP", address),
            "SEARCH_KEY": f"SMTP:{address}".upper().encode() + b"\0"}


def named(kind: int, key: tuple) -> Callable:
    """A named property's tag in a store (registered when the store has no ID for it yet), of type `kind`."""
    from . import exstore

    return lambda store: exstore.named_id(store.names, key) << 16 | kind


KEYWORDS = named(0x101E, (PS_PUBLIC_STRINGS, 1, "Keywords"))
AUTHOR = named(0x001E, (PS_PUBLIC_STRINGS, 1, "Author"))
FLAG_REQUEST = named(0x001E, (PSETID_COMMON, 0, 0x8530))  # PidLidFlagRequest (MS-OXOFLAG 2.2.1.9)
NOTES_TXT = {PR_ATTACH_METHOD: 1, PR_ATTACH_FILENAME: "NOTES.TXT", PR_ATTACH_DATA_BIN: b"Some notes.\r\n"}
OOF_CLASS = "IPM.Note.Rules.OofTemplate.Microsoft"  # the class 0x00DC tests (spec 0x00DC)
LONG_BODY = "The numbers are attached. " * 800  # about 20 KB


def filetime(year: int, month: int, day: int) -> int:
    import datetime

    delta = datetime.datetime(year, month, day) - datetime.datetime(1601, 1, 1)
    return (delta.days * 86400 + delta.seconds) * 10_000_000


@dataclass
class Test:
    """A received condition: a message it matches and one it doesn't, and its value in the rule (None for
    o98corpus_r1.plain's). Its exception (EXCEPTION_OF) is run with the same messages."""
    element: int
    match: Mail
    other: Mail
    value: Optional[c.Value] = None
    note: str = ""
    # On the server: "both", the server form matches both messages; "unknown", the server model can't test it
    server: str = ""
    server_note: str = ""
    first: Optional[Mail] = None  # a message that arrives before the two, which nothing moves


def tests() -> List[Test]:
    bob = c.people(c.BOB)
    return [
        Test(0xC8, Mail("To me"), Mail("Cc me", to=("bob",), cc=("kim",), me=2)),
        Test(0xC9, Mail("Only me"), Mail("Me and Bob", to=("kim", "bob"))),
        Test(0xE2, Mail("Cc me", to=("bob",), cc=("kim",), me=2), Mail("To me")),
        Test(0xE3, Mail("To me"), Mail("Bcc me", to=("bob",), me=None),
             server_note="its server form tests PR_MESSAGE_RECIP_ME, which MS-OXOMSG 2.2.1.19 makes true only for "
                         "a To or Cc recipient, so on the server only the first matches"),
        Test(0xCA, Mail("Cc me", to=("bob",), cc=("kim",), me=2), Mail("To me")),
        Test(0xCB, Mail("From Bob"), Mail("From Zoe", sender="zoe"), bob, "the value is Bob Jones"),
        Test(0xCC, Mail("To Bob", to=("kim", "bob")), Mail("To Kim"), bob, "the value is Bob Jones"),
        Test(0xE5, Mail("To Lee", smtp_to=("lee@example.com",)), Mail("To Bob", to=("kim", "bob")),
             c.words("example"), "the value is example; Lee is an SMTP recipient, and Bob's EX search key also "
                                 "holds EXAMPLE"),
        Test(0xE6, Mail("From Lee", smtp_sender="lee@example.com"), Mail("From Bob"), c.words("example"),
             "the value is example; Lee is an SMTP sender, and Bob's EX search key also holds EXAMPLE"),
        Test(0xCD, Mail("Monthly report"), Mail("Lunch plans")),
        Test(0xCE, Mail("Numbers", props={PR_BODY: "The report is attached."}), Mail("Lunch plans")),
        Test(0xCF, Mail("Numbers", props={PR_BODY: "The report is attached."}), Mail("Lunch plans")),
        Test(0xE8, Mail("With header", props={PR_TRANSPORT_MESSAGE_HEADERS:
                                              "Received: from mail\r\nX-Kind: report\r\n\r\n"}),
             Mail("Other header", props={PR_TRANSPORT_MESSAGE_HEADERS: "Received: from mail\r\n\r\n"})),
        Test(0xD0, Mail("Flagged", props={PR_FLAG_STATUS: 2, FLAG_REQUEST: "Follow up"}), Mail("Not flagged")),
        Test(0xD2, Mail("High", props={PR_IMPORTANCE: 2}), Mail("Normal", props={PR_IMPORTANCE: 1})),
        Test(0xD3, Mail("Confidential", props={PR_SENSITIVITY: 3}), Mail("Normal", props={PR_SENSITIVITY: 0})),
        Test(0xD7, Mail("Business", props={KEYWORDS: ["Business"]}), Mail("Personal", props={KEYWORDS: ["Personal"]})),
        Test(0xDC, Mail("Out of office", props={PR_MESSAGE_CLASS: OOF_CLASS}), Mail("Lunch plans")),
        Test(0xDE, Mail("Attached", attachments=[NOTES_TXT]), Mail("Lunch plans")),
        Test(0xDF, Mail("By Kim", props={AUTHOR: "Kim Ellis"}), Mail("By Bob", props={AUTHOR: "Bob Jones"}),
             note="Author (PS_PUBLIC_STRINGS) is Kim Ellis and Bob Jones"),
        Test(0xE0, Mail("Long", props={PR_BODY: LONG_BODY}), Mail("Short"), note="the long body is about 20 KB",
             server="unknown", server_note="its server form tests PR_MESSAGE_SIZE, which the server model doesn't "
                                           "keep (MS-OXCMSG 2.2.1.7 doesn't say how the server counts it), so "
                                           "only what Outlook uploads is recorded"),
        Test(0xE1, Mail("New", props={PR_MESSAGE_DELIVERY_TIME: filetime(1998, 6, 1)}),
             Mail("Old", props={PR_MESSAGE_DELIVERY_TIME: filetime(1997, 1, 2)}),
             note="PR_MESSAGE_DELIVERY_TIME is 1 June 1998 and 2 January 1997 (the machine's clock is in 1996)"),
        Test(0xE4, Mail("Vacation", props={PR_MESSAGE_CLASS: "IPM.Note.Vacation"}), Mail("Lunch plans"),
             first=Mail("Hello"),
             note="\"Hello\" arrives first: Outlook registers for Personal Folders' new-mail "
                  "notifications in a task its idle scheduler runs about 6 seconds after Outlook starts, and runs no "
                  "rule on mail delivered before then; here the first message came that early"),
        Test(0xEB, Mail("Junk", props={JUNK_PROPERTY: 1}), Mail("Lunch plans"),
             note="the junk-mail property 0x1083 is 1 on the first"),
        Test(0xEC, Mail("Adult", props={JUNK_PROPERTY: 2}), Mail("Lunch plans"),
             note="the junk-mail property 0x1083 is 2 on the first"),
    ]


# Each received condition's exception, as round 1 found them offered (0x00E8's is 0x0213; the junk-mail conditions
# have none)
EXCEPTION_OF = {0xC8: 0x1F4, 0xC9: 0x1F5, 0xE2: 0x20E, 0xE3: 0x20F, 0xCA: 0x1F6, 0xCB: 0x1F7, 0xCC: 0x1F8,
                0xE5: 0x211, 0xE6: 0x212, 0xCD: 0x1F9, 0xCE: 0x1FA, 0xCF: 0x1FB, 0xE8: 0x213, 0xD0: 0x1FC,
                0xD2: 0x1FE, 0xD3: 0x1FF, 0xD7: 0x203, 0xDC: 0x208, 0xDE: 0x20A, 0xDF: 0x20B, 0xE0: 0x20C,
                0xE1: 0x20D, 0xE4: 0x210}


def deliveries(mails: Sequence[Mail], pst: bool) -> List[Callable]:
    """Steps: each message arrives, and with `pst` is downloaded to Personal Folders."""
    steps: List[Callable] = []
    for m in mails:
        steps.append(m.step())
        if pst:
            steps += downloaded(m.subject)
    return steps


def condition_cases(pst: bool) -> List[Case]:
    """For each received condition, and for each exception: a rule moving the messages it applies to, then a message
    it matches and one it doesn't. With `pst`, Personal Folders is the default store, the folder is its Archive and
    Update server is Manually; otherwise the mailbox is, the folder is its Projects and the rules go to the server.
    An exception's rule is "with Budget in the subject" and the exception, and both its messages have Budget in
    their subjects: the one the exception matches stays in the Inbox."""
    target, where = (ARCHIVE, "Archive") if pst else (PROJECTS, "Projects")
    move = (0x12C, c.folder(target))
    out = []
    for test in tests():
        for kind in ("Conditions", "Exceptions"):
            element = test.element if kind == "Conditions" else EXCEPTION_OF.get(test.element)
            if element is None:
                continue
            tested = (element, test.value if test.value is not None else plain(element))
            if kind == "Conditions":
                rule = RuleSpec([tested], [move], name=f"Element 0x{element:04X}")
                match, other = test.match, test.other
                moved, kept = match, other
            else:
                rule = RuleSpec([BUDGET], [move], [tested], name=f"Element 0x{element:04X}")
                match = test.match.retitled("Budget " + test.match.subject)
                other = test.other.retitled("Budget " + test.other.subject)
                moved, kept = other, match
            name, section = f"0x{element:04X}" + ("" if pst else "_Server"), kind
            stem = f"{o98corpus.OUTLOOK98.prefix}_{section}_{name}"
            folders = {"Inbox": [kept.subject], where: [moved.subject]}
            server = "" if pst else test.server
            if server == "both":  # the server form matches both: a condition moves both, an exception keeps both
                both = [match.subject, other.subject]
                folders = {where: both, "Inbox": []} if kind == "Conditions" else {"Inbox": both, where: []}
            holds = pst_holds(**folders) if pst else mailbox_holds(**folders)
            if server == "unknown":
                holds = None
            store = ("Personal Folders the default store, Update server Manually" if pst
                     else "the mailbox the default store, the rules uploaded")
            covers = (f"{store}: `0x{element:04X}` in a rule that moves messages to {where}; \"{match.subject}\" "
                      f"(which the {kind[:-1].lower()} matches) and \"{other.subject}\" arrive"
                      + (f"; {test.note}" if test.note else "") + (f"; {test.server_note}" if server else ""))
            order = ([test.first] if test.first else []) + [match, other]
            if test.first:
                folders["Inbox"] = sorted(folders["Inbox"] + [test.first.subject])
                holds = pst_holds(**folders) if pst else mailbox_holds(**folders)
            out.append(Case(name, section, covers, [rule], after_ok(*deliveries(order, pst), manually=pst),
                            profile_setup=c.personal_folders_default if pst else None,
                            check=noted(stem, pst, holds)))
    return out


# ----- actions ------------------------------------------------------------------------------------------------------

def _short(v):
    if isinstance(v, (bytes, bytearray)):
        return bytes(v).hex() if len(v) <= 64 else bytes(v[:64]).hex() + f"... ({len(v)} bytes)"
    if isinstance(v, str) and len(v) > 200:
        return v[:200] + f"... ({len(v)} characters)"
    return v


def pst_messages(emu, subject: str) -> List[dict]:
    """Every message in a top folder of Personal Folders whose subject is `subject`: its folder and every property
    it has (IMessage::GetProps with no tags), by tag in hex."""
    from . import realmapi as rm

    store = rm.default_store(emu, rm.shared_session(emu))
    out = []
    for name, f in rm.folders_by_name(emu, store).items():
        for row in rm.contents(emu, f):
            if row.get(PR_SUBJECT) != subject:
                continue
            opened = rm.open_entry(emu, store, row[rm.PR_ENTRYID])
            count, got = emu.alloc(4), emu.alloc(4)
            rm.vcall(emu, opened, 5, 0, 0, count, got)  # IMessage::GetProps, all
            props = rm.props(emu, emu.u32(got), emu.u32(count))
            out.append({"folder": name, "props": {f"{t:08X}": _short(v) for t, v in sorted(props.items())}})
    return out


def mailbox_messages(emu, subject: str) -> List[dict]:
    """Every message in Kim's mailbox on the server whose subject is `subject`: its folder and properties, named
    properties by their names."""
    from . import exstore

    server = server_of(emu)
    store = server.store(server.mailboxes[0])
    names = {v: k for k, v in store.names.items()}
    out = []
    for f in store.folders.values():
        for m in f.messages:
            if exstore.with_subject(m.props).get(PR_SUBJECT) != subject:
                continue
            props = {}
            for t, v in sorted(m.props.items()):
                key = f"{t:08X}"
                if t >> 16 >= 0x8000 and (t >> 16) in names:
                    guid, kind, ident = names[t >> 16]
                    key = f"{guid.hex()}:{ident if kind else hex(ident)}:{t & 0xFFFF:04X}"
                props[key] = _short(v)
            out.append({"folder": f.name, "props": props})
    return out


def top_windows(emu) -> List[str]:
    """The titles of the visible top-level windows."""
    from . import user32

    return [w.text.decode("cp1252", "replace") for w in user32.windows(emu).values()
            if w.visible and not w.style & 0x40000000 and w.text]


def remember_windows(emu) -> None:
    """A step: the visible top-level windows' titles kept in emu.state["windows"] for the notes."""
    emu.state["windows"] = top_windows(emu)


def acted(name: str, pst: bool, subjects: Sequence[str], then: Optional[Callable] = None):
    """A check: noted's record, with every copy of each message in `subjects` and its properties, the sounds
    played, and the windows open; then `then`'s problems."""
    def check(emu, built) -> List[str]:
        values = {"messages": built.messages, "server_rules": server_rows(emu), "sent": mail_sent(emu),
                  "mailbox": mailbox_contents(emu), "windows": emu.state.get("windows", top_windows(emu)),
                  "sounds": emu.state.get("sounds_played", [])}
        if pst:
            values["personal_folders"] = pst_contents(emu)
        values["copies"] = {s: (pst_messages(emu, s) if pst else mailbox_messages(emu, s)) for s in subjects}
        _note(name, **values)
        return then(emu, built) if then is not None else []
    return check


def holds(pst: bool, **wanted):
    return pst_holds(**wanted) if pst else mailbox_holds(**wanted)


def prop_is(pst: bool, subject: str, tag: int, value):
    """A check: every copy of the message `subject` has the property `tag` equal to `value` (None: hasn't it)."""
    def check(emu, built) -> List[str]:
        copies = pst_messages(emu, subject) if pst else mailbox_messages(emu, subject)
        got = [m["props"].get(f"{tag:08X}") for m in copies]
        return [] if copies and all(g == value for g in got) else [f"{subject!r}: 0x{tag:08X} is {got}, not {value!r}"]
    return check


def prop_is_not(pst: bool, subject: str, tag: int, value):
    """A check: no copy of the message `subject` has the property `tag` equal to `value`."""
    def check(emu, built) -> List[str]:
        copies = pst_messages(emu, subject) if pst else mailbox_messages(emu, subject)
        got = [m["props"].get(f"{tag:08X}") for m in copies]
        return [] if copies and value not in got else [f"{subject!r}: 0x{tag:08X} is {got}"]
    return check


def sent_subject(*subjects: str):
    """A check: mail with each subject left through the server (mail_sent)."""
    def check(emu, built) -> List[str]:
        got = [m["subject"] for m in mail_sent(emu)]
        return [f"{s!r} wasn't sent ({got})" for s in subjects if s not in got]
    return check


def sent_out(*subjects: str):
    """A step: the user waits until mail with each subject has left through the server (mail_sent). MAPI's spooler
    sends what Outlook submits to Personal Folders' Outbox some time after the submission."""
    from . import outlook97

    def done(emu) -> bool:
        got = [m["subject"] for m in mail_sent(emu)]
        return all(s in got for s in subjects)
    return outlook97.until(done, f"{', '.join(map(repr, subjects))} sent")


def sound_played(path: str):
    def check(emu, built) -> List[str]:
        got = [w for w, _ in emu.state.get("sounds_played", [])]
        return [] if any(isinstance(w, str) and w.upper() == path.upper() for w in got) else [f"sounds {got}"]
    return check


def all_of(*checks: Callable):
    return lambda emu, built: [p for ch in checks for p in ch(emu, built)]


TEMPLATE = "C:\\TEMPLATES\\REPLY.OFT"
ABORTED = "abnormal program termination"  # the C run-time's message when abort() ends a program
CXX_EXCEPTION = 0xE06D7363  # the exception code of a C++ throw (Visual C++'s "msc" code)


def ends_by_abort(name: str, steps: Sequence[Callable]):
    """A check, and the user's last steps: `steps` (mail arriving or sent) make a rule run Microsoft's AdContac
    sample, which ends Outlook. The sample makes a contact through Outlook's object model, saves it, and moves it
    to the folder picked; with the default Contacts folder picked the move fails with "Can't move the items."
    (DISP_E_EXCEPTION), MFC throws COleDispatchException and nothing catches it. What happens then depends on the
    process's top-level exception filter (SetUnhandledExceptionFilter). The sample's C run-time sets one when it
    loads, which calls abort(): "Runtime Error! ... abnormal program termination" and exit code 3. But MSO97 sets
    its own filter around one of its routines and then sets none (the calls at MSO97.DLL+0x1250EC and +0x125171), so
    once that routine has run there is no filter, Windows reports the error, and the process ends with the exception's code.
    What the server holds and the messages shown go to the notes."""
    def check(emu, built) -> List[str]:
        from . import outlook97

        if built.errors:  # the case's own steps went wrong
            return []
        messages = len(emu.messages)
        events = len(emu.events)
        left = outlook97.drive(emu, list(steps))
        stopped = outlook97.resume(emu)
        seen = {"stopped": stopped.kind, "exit_code": getattr(emu, "exit_code", None), "steps_left": len(left),
                "messages": list(emu.messages[messages:]), "server_rules": server_rows(emu), "sent": mail_sent(emu),
                "mailbox": mailbox_contents(emu),
                "exceptions": [e for e in emu.events[events:]
                               if e[0] in ("RaiseException", "UnhandledExceptionFilter", "ApplicationErrorBox")]}
        _note(name, **seen)
        problems = []
        if stopped.kind != "exit":
            problems.append(f"Outlook didn't end: {stopped}")
        if not any(e[:2] == ("UnhandledExceptionFilter", CXX_EXCEPTION) for e in seen["exceptions"]):
            problems.append(f"no C++ exception reached the last handler: {seen['exceptions']}")
        aborted = any(ABORTED in m for m in seen["messages"])
        if (seen["exit_code"], aborted) not in ((3, True), (CXX_EXCEPTION, False)):
            problems.append(f"exit code {seen['exit_code']!r} with messages {seen['messages']}")
        return problems
    return check


def action_cases(pst: bool) -> List[Case]:
    """For each received action: "with Budget in the subject" and the action, then "Budget review" and "Lunch plans"
    arrive. With `pst` Personal Folders is the default store and Update server Manually, as condition_cases."""
    from .o97corpus_r4y import template_saved

    target, where = (ARCHIVE, "Archive") if pst else (PROJECTS, "Projects")
    budget, lunch = Mail("Budget review"), Mail("Lunch plans")
    flagged = Mail("Budget review", props={PR_FLAG_STATUS: 2, FLAG_REQUEST: "Follow up"})
    deliver = deliveries([budget, lunch], pst)
    from_lee = deliveries([replace(budget, smtp_sender=SENT_TO), replace(lunch, smtp_sender=SENT_TO)], pst)
    # each: (element, value, steps before the mail, the mail, check, what it covers)
    table = [
        (0x12C, c.folder(target), [], deliver, holds(pst, **{where: ["Budget review"], "Inbox": ["Lunch plans"]}),
         f"move it to {where}"),
        (0x139, c.folder(target), [], deliver,
         holds(pst, **{where: ["Budget review"], "Inbox": ["Budget review", "Lunch plans"]}),
         f"move a copy to {where}"),
        (0x12D, None, [], deliver, holds(pst, **{"Deleted Items": ["Budget review"], "Inbox": ["Lunch plans"]}),
         "delete it"),
        # Outlook forwards it as a new message "FW: ..."; the server's OP_FORWARD sends the message itself
        (0x12E, None, [], deliver, sent_subject("FW: Budget review" if pst else "Budget review"),
         "forward it to Alice Example (an SMTP contact)"),
        (0x12F, None, [template_saved(TEMPLATE)], from_lee, sent_subject("RE: Budget review"),
         "reply using C:\\TEMPLATES\\REPLY.OFT, an Outlook template saved by Outlook's object model before the mail; "
         "the mail from lee@example.com, an Internet sender"),
        # New Messages of Interest stays in front; a click in the explorer gives it the activation back
        (0x130, None, [], deliver + [remember_windows, click_main_window], None,
         "notify me using \"New mail from the boss\""),
        (0x131, None, [], deliver, prop_is(pst, "Budget review", PR_FLAG_STATUS, 2), "flag it for Follow up in 3 days"),
        (0x132, None, [], deliveries([flagged, lunch], pst), prop_is(pst, "Budget review", PR_FLAG_STATUS, None),
         "clear the Message flag, on Budget mail that arrives flagged (PR_FLAG_STATUS 2, PidLidFlagRequest "
         "\"Follow up\")"),
        (0x133, None, [], deliver, None, "assign it to the Business category"),
        (0x136, None, [], deliver, sound_played("C:\\WINDOWS\\MEDIA\\DING.WAV"), "play C:\\WINDOWS\\MEDIA\\DING.WAV"),
        (0x137, None, [], deliver, prop_is(pst, "Budget review", PR_IMPORTANCE, 2), "mark it as High importance"),
        (0x13F, None, [], deliver, None, "perform the custom action Add Sender to Contacts (Microsoft's AdContac)"),
        (0x142, None, [], deliver, None, "stop processing more rules, alone"),
    ]
    # the reply's other senders: Bob's mailbox (an Exchange address), and an Internet sender named Postmaster, which
    # the reply code (0x6E77145A) compares with "Postmaster", "Postman" and "Postoffice"
    postmaster = deliveries([replace(budget, smtp_sender="Postmaster@example.com")], pst)
    # The reply to Bob goes to his mailbox: Outlook resolves his DN with NspiResolveNames
    replies = [("0x012F_FromExchange", deliver, "the mail from Bob Jones's mailbox (an Exchange address)",
                sent_subject("RE: Budget review")),
               ("0x012F_FromPostmaster", postmaster + [sent_out("RE: Budget review")],
                "the mail from Postmaster@example.com", sent_subject("RE: Budget review"))]
    out = []
    for element, value, before, steps, then, text, *called in [row + (None,) for row in table] + [
            (0x12F, None, [template_saved(TEMPLATE)], steps, then, f"reply using {TEMPLATE}; {text}", n)
            for n, steps, text, then in replies]:
        name = (called[0] or f"0x{element:04X}") + ("" if pst else "_Server")
        stem = f"{o98corpus.OUTLOOK98.prefix}_Actions_{name}"
        rule = RuleSpec([BUDGET], [(element, value if value is not None else plain(element))],
                        name=f"Element 0x{element:04X}")
        store = ("Personal Folders the default store, Update server Manually" if pst
                 else "the mailbox the default store, the rules uploaded")
        covers = f"{store}: \"with Budget in the subject, {text}\"; \"Budget review\" and \"Lunch plans\" arrive"
        more = {}
        if called[0] == "0x012F_FromPostmaster" and not pst:
            # In Outlook's first session in the mailbox, after this reply has gone, Outlook reports "The operation
            # failed." when Alt opens its menus (SECOND_START's note), and the box takes its activation: the case is
            # run in Outlook's second session, which starts with Run_Category's rule ("with Budget in the subject,
            # assign it to the Business category") ahead of this one
            more = SECOND_START
            covers += "; in Outlook's second session, after Run_Category's"
        check = acted(stem, pst, ["Budget review", "Lunch plans", "FW: Budget review", "RE: Budget review"], then)
        if element == 0x13F:  # AdContac ends Outlook: the mail comes after the export, in the check
            check, steps = ends_by_abort(stem, steps), []
            covers += "; the sample ends Outlook (the C run-time's \"abnormal program termination\", exit code 3)"
        out.append(Case(name, "Actions", covers, [rule], after_ok(*before, *steps, manually=pst),
                        profile_setup=c.personal_folders_default if pst else None, check=check, **more))
    # "stop processing more rules": two rules for Budget mail, the first in the list "assign it to the Business
    # category" and stop, the second "mark it as High importance"
    for pst_ in (pst,):
        name = "Stop_TwoRules" + ("" if pst_ else "_Server")
        stem = f"{o98corpus.OUTLOOK98.prefix}_Actions_{name}"
        first = RuleSpec([BUDGET], [BUSINESS, (0x142, None)], name="First")
        second = RuleSpec([BUDGET], [(0x137, c.importance(2))], name="Second")
        out.append(Case(name, "Actions", f"two rules for Budget mail, the first in the list \"assign it to the "
                        f"Business category\" and \"stop processing more rules\", the second \"mark it as High "
                        f"importance\"; Budget mail arrives: the second doesn't run ({'Personal Folders' if pst_ else 'the mailbox'})",
                        [second, first], after_ok(*deliveries([budget], pst_), manually=pst_),
                        profile_setup=c.personal_folders_default if pst_ else None,
                        check=acted(stem, pst_, ["Budget review"],
                                    prop_is_not(pst_, "Budget review", PR_IMPORTANCE, 2))))
    return out


# ----- rules for sent mail -------------------------------------------------------------------------------------------

def sent_messages(emu, subject: str) -> List[dict]:
    """What was sent with this subject: what left through the server's SMTP connector, and what reached another
    mailbox's Inbox (its properties and recipients, folder "(sent)"), then the copies in Kim's mailbox
    (mailbox_messages)."""
    from . import exstore

    server = server_of(emu)
    found = [(props, table) for props, table, _ in server.connectors.get("SMTP", [])]
    for mailbox in server.mailboxes[1:]:
        found += [(m.props, m.recipients) for m in server.store(mailbox).special[exstore.SPECIAL.index("Inbox")].messages]
    out = []
    for props, table in found:
        p = exstore.with_subject(props)
        if p.get(PR_SUBJECT) == subject:
            out.append({"folder": "(sent)", "props": {f"{t:08X}": _short(v) for t, v in sorted(p.items())},
                        "recipients": [{f"{t:08X}": _short(v) for t, v in sorted(r.items())} for r in table]})
    return out + mailbox_messages(emu, subject)


def sent_noted(name: str, subjects: Sequence[str], then: Optional[Callable] = None):
    def check(emu, built) -> List[str]:
        _note(name, messages=built.messages, server_rules=server_rows(emu), sent=mail_sent(emu),
              mailbox=mailbox_contents(emu), sounds=emu.state.get("sounds_played", []),
              copies={s: sent_messages(emu, s) for s in subjects})
        return then(emu, built) if then is not None else []
    return check


def smtp_prop(subject: str, tag: int, value):
    """A check: the message sent by SMTP with this subject has `tag` equal to `value` (None: hasn't it)."""
    def check(emu, built) -> List[str]:
        got = [m["props"].get(f"{tag:08X}") for m in sent_messages(emu, subject) if m["folder"] == "(sent)"]
        return [] if got and all(g == value for g in got) else [f"{subject!r} went with 0x{tag:08X} {got}, not {value!r}"]
    return check


def smtp_cc(subject: str, *names: str):
    def check(emu, built) -> List[str]:
        sent = [m for m in sent_messages(emu, subject) if m["folder"] == "(sent)"]
        got = [[r.get(f"{PR_DISPLAY_NAME:08X}") for r in m["recipients"] if r.get(f"{PR_RECIPIENT_TYPE:08X}") == 2]
               for m in sent]
        return [] if got and all(g == list(names) for g in got) else [f"{subject!r} went with Cc {got}"]
    return check


SENT_TO = "lee@example.com"
PR_READ_RECEIPT_REQUESTED, PR_ORIGINATOR_DELIVERY_REPORT_REQUESTED = 0x0029000B, 0x0023000B
PR_DEFERRED_DELIVERY_TIME = 0x000F0040


# Outlook 98's first session in a mailbox deletes the Reminders search folder it has just made (its first-run step,
# OUTLLIB 0x6E40271A, while the mailbox's property 0x0358 lacks bit 1), and a message form opened later in that
# session opens the deleted folder and reports "The operation failed.". The sent-mail cases are therefore run in
# Outlook's second session, after Run_Category's.
SECOND_START = dict(starts_with="Run_Category")


def sent_cases() -> List[Case]:
    """Rules for sent mail: "with Budget in the subject" (or the element under test) and an action, then two
    messages written in Outlook's form to lee@example.com and sent."""
    from .o97corpus_run import send

    budget_sent = ("Budget numbers", "Lunch plans")
    sends = send(SENT_TO, budget_sent[0]) + [c.settled()] + send(SENT_TO, budget_sent[1]) + [c.settled()]
    out = []
    actions = [
        # in Outlook's second session the folder chooser names the mailbox by its display name
        (0x139, c.folder(["Mailbox - Kim Ellis", "Projects"]), None, "move a copy to Projects"),
        (0x131, None, None, "flag it for Follow up in 3 days"),
        (0x133, None, None, "assign it to the Business category"),
        (0x137, None, smtp_prop("Budget numbers", PR_IMPORTANCE, 2), "mark it as High importance"),
        (0x138, None, smtp_prop("Budget numbers", PR_SENSITIVITY, 3), "mark it as Confidential"),
        (0x13A, None, smtp_prop("Budget numbers", PR_READ_RECEIPT_REQUESTED, True), "notify me when it is read"),
        (0x13B, None, smtp_prop("Budget numbers", PR_ORIGINATOR_DELIVERY_REPORT_REQUESTED, True),
         "notify me when it is delivered"),
        (0x13C, c.people(c.BOB), smtp_cc("Budget numbers", "Bob Jones"), "Cc the message to Bob Jones"),
        (0x13E, None, None, "defer delivery by 30 minutes"),
        (0x13F, None, None, "perform the custom action Add Sender to Contacts"),
        (0x142, None, None, "stop processing more rules, alone"),
    ]
    for element, value, then, text in actions:
        name = f"0x{element:04X}_Sent"
        stem = f"{o98corpus.OUTLOOK98.prefix}_SentRules_{name}"
        rule = RuleSpec([BUDGET], [(element, value if value is not None else plain(element))], event="sent",
                        name=f"Element 0x{element:04X}")
        covers = (f"a rule for sent messages, \"with Budget in the subject, {text}\"; \"Budget numbers\" and "
                  f"\"Lunch plans\" written in Outlook's form to {SENT_TO} and sent")
        if element == 0x13F:  # AdContac ends Outlook as the first message is sent: that comes after the export
            out.append(Case(name, "SentRules", covers + "; the sample ends Outlook (\"abnormal program termination\", "
                            "exit code 3)", [rule], after_ok(), check=ends_by_abort(stem, sends), **SECOND_START))
            continue
        out.append(Case(name, "SentRules", covers, [rule], after_ok(*sends), check=sent_noted(stem, budget_sent, then),
                        **SECOND_START))
    # conditions and exceptions that a message typed in the form can show: who it is sent to, the words in the
    # subject and the body
    move = (0x137, c.importance(2))
    tests_ = [
        (0xCC, c.people(c.BOB), ("To Bob", "bob"), ("To Lee", SENT_TO)),
        (0xE5, c.words("example.org"), ("To Lee org", "lee@example.org"), ("To Lee com", SENT_TO)),
        (0xCD, None, ("Monthly report", SENT_TO), ("Lunch plans", SENT_TO)),
        (0xCF, None, ("Monthly report", SENT_TO), ("Lunch plans", SENT_TO)),
    ]
    exception = {0xCC: 0x1F8, 0xE5: 0x211, 0xCD: 0x1F9, 0xCF: 0x1FB}
    for element, value, (yes, yes_to), (no, no_to) in tests_:
        for kind, tested_id in (("Conditions", element), ("Exceptions", exception[element])):
            tested = (tested_id, value if value is not None else plain(tested_id))
            if kind == "Conditions":
                rule = RuleSpec([tested], [move], event="sent", name=f"Element 0x{tested_id:04X}")
                a, b = yes, no
                high, normal = a, b
            else:
                rule = RuleSpec([], [move], [tested], event="sent", name=f"Element 0x{tested_id:04X}")
                a, b = yes, no
                high, normal = b, a
            name = f"0x{tested_id:04X}_Sent"
            stem = f"{o98corpus.OUTLOOK98.prefix}_SentRules_{name}"
            steps = send(yes_to, a) + [c.settled()] + send(no_to, b) + [c.settled()]
            out.append(Case(name, "SentRules", f"a rule for sent messages, `0x{tested_id:04X}` ({kind[:-1].lower()}) "
                            f"and \"mark it as High importance\"; \"{a}\" sent to {yes_to} (which it matches) and "
                            f"\"{b}\" to {no_to}", [rule], after_ok(*steps), **SECOND_START,
                            check=sent_noted(stem, (a, b), all_of(smtp_prop(high, PR_IMPORTANCE, 2),
                                                                  smtp_prop(normal, PR_IMPORTANCE, 1)))))
    return out


# ----- Rules in Error, deferred actions and the server ---------------------------------------------------------------

def session_noted(name: str, pst: bool = False, then: Optional[Callable] = None):
    """A check: noted's record, with the dialogs Outlook showed (their resource names), the result windows kept by
    o97corpus_run.remember (visible, minimised, rows), the windows open, and the Deferred Action Folder's messages;
    then `then`'s problems."""
    def check(emu, built) -> List[str]:
        from . import exstore

        server = server_of(emu)
        daf = server.store(server.mailboxes[0]).special[exstore.SPECIAL.index("Deferred Action")]
        values = {"messages": built.messages, "server_rules": server_rows(emu), "sent": mail_sent(emu),
                  "mailbox": mailbox_contents(emu), "windows": top_windows(emu),
                  "dialogs": [e[1] for e in emu.events if e[0] == "DialogBox"],
                  "result_windows": emu.state.get("result_windows", {}),
                  "deferred": [{f"{t:08X}": _short(v) for t, v in sorted(m.props.items())} for m in daf.messages]}
        if pst:
            values["personal_folders"] = pst_contents(emu)
        _note(name, **values)
        return then(emu, built) if then is not None else []
    return check


def template_gone(emu) -> None:
    """A step: the reply template deleted, as from Windows Explorer."""
    emu.files.pop(TEMPLATE.upper(), None)


def results_closed(emu) -> None:
    """A step: the Rules in Error window closed with its own Close button, as Outlook 97's cases do, so that the
    explorer is active again for the Rules Wizard."""
    from . import user32
    from .o97corpus_run import RULES_IN_ERROR, _top

    win = _top(emu, RULES_IN_ERROR)
    if win is None or not win.visible:
        return
    ws = user32.windows(emu)
    button = next((h for h in win.children if ws[h].cls.name == "BUTTON" and ws[h].text == b"&Close"), None)
    if button is None:
        raise LookupError(f"no Close button in Rules in Error: {[ws[h].text for h in win.children]}")
    c._click_at(emu, button)


def error_cases() -> List[Case]:
    """Rules whose action fails: the folder they move to deleted, or the reply template deleted, before Budget mail
    arrives; in Personal Folders (Outlook 98 runs the rule) and in the mailbox (the server runs a move, and leaves a
    deferred action message for the reply). What Outlook shows (Rules in Error's rows) is kept, and the rules file
    Outlook saves next (the _Own copy) holds the rule's Enabled and RunError."""
    from .o97corpus_r4y import template_saved
    from .o97corpus_run import delete_mailbox_folder, remember

    out = []
    for pst in (True, False):
        target, where = (ARCHIVE, "Archive") if pst else (PROJECTS, "Projects")
        suffix = "" if pst else "_Server"
        store = ("Personal Folders the default store, Update server Manually" if pst
                 else "the mailbox the default store, the rules uploaded")
        mail = deliveries([Mail("Budget review")], pst) + [c.settled(), remember, results_closed]
        table = [
            ("MissingFolder", (0x12C, c.folder(target)), [delete_mailbox_folder(where)],
             f"\"with Budget in the subject, move it to {where}\", OK; {where} deleted, then Budget mail arrives"),
            ("MissingTemplate", (0x12F, plain(0x12F)), [template_saved(TEMPLATE), template_gone],
             f"\"with Budget in the subject, reply using {TEMPLATE}\", OK; the template saved and then deleted, "
             f"then Budget mail arrives"),
        ]
        for name, action, before, text in table:
            case = f"Error_{name}{suffix}"
            stem = f"{o98corpus.OUTLOOK98.prefix}_RulesInError_{case}"
            out.append(Case(case, "RulesInError", f"{store}: {text}",
                            [RuleSpec([BUDGET], [action], name="Budget")], after_ok(*before, *mail, manually=pst),
                            profile_setup=c.personal_folders_default if pst else None,
                            check=session_noted(stem, pst)))
    return out


def _deliver_while_closed(subject: str):
    """A server_setup: mail from outside delivered to Kim before Outlook starts, so the server runs Kim's rules on
    it while Outlook isn't running."""
    def setup(server):
        from .o97corpus_ui import DIRECT

        server.deliver("kim", {**DIRECT, PR_SUBJECT: subject})
    return setup


def inbox_categories(subject: str, wanted: Optional[List[str]]):
    """A check: every message with this subject in Kim's Inbox on the server has these categories (Keywords)."""
    def check(emu, built) -> List[str]:
        from .o97corpus_run import keywords

        server = server_of(emu)
        inbox = server.store(server.mailboxes[0]).special[exstore.SPECIAL.index("Inbox")]
        got = [keywords(server, m) for m in inbox.messages
               if exstore.with_subject(m.props).get(PR_SUBJECT) == subject]
        return [] if got and all(g == wanted for g in got) else [f"{subject!r} in the Inbox has categories {got}"]
    return check


def server_cases() -> List[Case]:
    """The server's side: rules uploaded with "Update server" at each of its values, Outlook started again with the
    server's rules (read back) or with none on the server (the conflict), and deferred action messages left while
    Outlook wasn't running."""
    from .o97corpus import (CONFLICT_CLIENT, CONFLICT_SERVER, IDOK, OPTIONS, UPDATE_AUTOMATICALLY, UPDATE_MANUALLY,
                            click)
    from .o97corpus_ui import UPDATE_NOW

    pre = o98corpus.OUTLOOK98.prefix
    wizard = list(o98corpus.OUTLOOK98.rules_wizard)
    move = RuleSpec([BUDGET], [(0x12C, c.folder(PROJECTS))], name="To Projects")
    out = [
        Case("Update_Manually", "Server", "the mailbox the default store: \"with Budget in the subject, move it to "
             "Projects\"; Options, Update server Manually, OK; OK: what reaches the server", [move],
             after_ok(manually=True), check=session_noted(f"{pre}_Server_Update_Manually")),
        Case("Update_Now", "Server", "the mailbox the default store: \"with Budget in the subject, move it to "
             "Projects\"; Options, Update server Manually, Update Now, OK; OK: what reaches the server", [move],
             [click(OPTIONS), click(UPDATE_MANUALLY), click(UPDATE_NOW), click(IDOK), click(IDOK)] + wizard,
             check=session_noted(f"{pre}_Server_Update_Now")),
        Case("Update_BackToAutomatically", "Server", "the mailbox the default store: \"with Budget in the subject, "
             "move it to Projects\"; Options, Update server Manually, OK; Options, Automatically, OK; OK: what "
             "reaches the server", [move],
             [click(OPTIONS), click(UPDATE_MANUALLY), click(IDOK), click(OPTIONS), click(UPDATE_AUTOMATICALLY),
              click(IDOK), click(IDOK)] + wizard,
             check=session_noted(f"{pre}_Server_Update_BackToAutomatically")),
        Case("Start_ReadBack", "Server", "Outlook started again after 0x012C_Server (a move to Projects, uploaded): "
             "it reads the server's rules as it starts; then Budget mail arrives", [],
             [*deliveries([Mail("Budget review")], False), c.settled()], starts_with="0x012C_Server",
             check=session_noted(f"{pre}_Server_Start_ReadBack")),
        Case("Start_Conflict_Client", "Server", "Outlook started again after 0x012C_Server, with no rules on the "
             "server (a new server): the client's and the server's rules differ when the Rules Wizard opens; Client",
             [], [c.settled()], start=wizard + [click(CONFLICT_CLIENT)], starts_with="0x012C_Server",
             server_from="", check=session_noted(f"{pre}_Server_Start_Conflict_Client")),
        Case("Start_Conflict_Server", "Server", "Outlook started again with 0x012C_Server's rules (a move to "
             "Projects, uploaded) and 0x0139_Server's server (a copy to Projects, uploaded from another session): the "
             "client's and the server's rules differ when the Rules Wizard opens; Server, which reads the server's "
             "rules back", [], [c.settled()], start=wizard + [click(CONFLICT_SERVER)], starts_with="0x012C_Server",
             server_from="0x0139_Server",
             check=session_noted(f"{pre}_Server_Start_Conflict_Server")),
        Case("Deferred_WhileClosed", "Server", "Outlook started again after 0x0133_Server (\"assign it to the "
             "Business category\", client-only, so the server leaves a deferred action message); Budget mail was "
             "delivered while Outlook wasn't running", [], [c.settled()], starts_with="0x0133_Server",
             server_setup=_deliver_while_closed("Budget review"),
             check=session_noted(f"{pre}_Server_Deferred_WhileClosed", then=inbox_categories("Budget review",
                                                                                               ["Business"]))),
        Case("Deferred_MoveWhileClosed", "Server", "Outlook started again after 0x0139_Server (\"move a copy to "
             "Projects\", which the server runs); Budget mail was delivered while Outlook wasn't running", [],
             [c.settled()], starts_with="0x0139_Server", server_setup=_deliver_while_closed("Budget review"),
             check=session_noted(f"{pre}_Server_Deferred_MoveWhileClosed")),
    ]
    return out


def _first_cases() -> List[Case]:
    budget = RuleSpec([BUDGET], [BUSINESS], name="Budget")
    return [
        Case("Run_Category", "Running", "\"with Budget in the subject, assign it to the Business category\" "
             "(client-only), OK; mail with another subject arrives while Outlook runs, then mail with Budget in it",
             [budget], after_ok(arrive("Lunch plans"), arrive("Budget review")),
             check=mail_is(Lunch_plans={"folder": "Inbox", "categories": None},
                           Budget_review={"folder": "Inbox", "categories": ["Business"]})),
    ]


def cases() -> List[Case]:
    return (_first_cases() + condition_cases(True) + condition_cases(False) + action_cases(True)
            + action_cases(False) + sent_cases() + error_cases() + server_cases())


SECTIONS = {
    "Running": "Rules made in the Rules Wizard and saved with OK, then mail arriving at the Exchange server while "
               "Outlook 98 runs: what the rule did to each message.",
    "Conditions": "Each received condition in a rule that moves the message. In the plain cases Personal Folders is "
                  "the default store, so mail is downloaded to it and Outlook 98 runs the rule there; Update server "
                  "is Manually, and a message that matches goes to Archive. In the `_Server` cases the mailbox is "
                  "the default store and the rule is uploaded: the server runs it, or sends a deferred action "
                  "message that Outlook 98 runs, and a message that matches goes to Projects.",
    "Actions": "Each received action in a rule \"with Budget in the subject\", in Personal Folders (run by "
               "Outlook 98) and, in the `_Server` cases, in the mailbox with the rules uploaded; \"Budget review\" "
               "and \"Lunch plans\" arrive.",
    "SentRules": "Rules for sent messages: messages written in Outlook 98's own form and sent through the Exchange "
                 "server, and what went out by the server's SMTP connector.",
    "RulesInError": "Rules whose action fails as Outlook 98 or the server runs it: what Outlook shows, and the rule's "
                    "Enabled and RunError in the rules file it saves next (the _Own copy).",
    "Server": "The rules on the Exchange server: what each \"Update server\" setting uploads, Outlook started again "
              "with the server's rules or with none there, and deferred action messages left while it wasn't running.",
    "Exceptions": "Each received exception, run as the conditions are, in a rule \"with Budget in the subject\": "
                  "the message the exception matches stays in the Inbox, and the other is moved.",
}

INTRO = list(o98corpus.INTRO) + [
    "This is the second round: Outlook 98's rules run on mail that arrives and mail it sends, and what it puts on "
    "the Exchange server. Each case's `check` says what happened to the messages.", ""]

ROUND2 = replace(o98corpus.OUTLOOK98, module="windowsharness.o98corpus_r2", cases=cases, intro=INTRO,
                 sections=SECTIONS)
CORPUS = ROUND2


if __name__ == "__main__":
    from windowsharness import o98corpus_r2  # the package's module, whose functions --jobs's workers find

    sys.exit(c.main(corpus=o98corpus_r2.ROUND2))
