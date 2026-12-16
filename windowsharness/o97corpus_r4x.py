"""Outlook 97 corpus cases from the fourth coverage round, group x (windowsharness.o97corpus): see
out/o97-coverage-round4/targets-x.json for the RULESWIZ.DLL branch sides they aim at (0x10000000-0x1002FFFF).

* The wizard's Cancel on a rule being modified, after a change: "Any changes made to this rule are not yet saved; do
  you really wish to discard these changes?", answered No and then Yes.
* Finish answered No to "This rule will be applied to every message you receive. Is this correct?", on the first
  page and on the last.
* "Create Rule" on a message in Projects, with < Back and Next, and with the move's folder changed to the Inbox.
* A rules file whose second rule is cut short, at start-up.
* Rules run on arriving mail: "sent to" matching a recipient, a cc:Mail recipient with a long address, people whose
  address in the rules file has no PR_SEARCH_KEY or no PR_RECIPIENT_TYPE (Outlook then compares display names), a
  move of a message with no sender name, two alerts left in New Messages of Interest at File > Exit, and a delay
  notification (REPORT.IPM.Note.Delayed) forwarded like any message.
* Rules Outlook 97 uploads, read back from the server (Server in the conflict dialog): "flagged for Call", the
  exceptions "except if flagged", "except if it has an attachment", "except if received in a date span", "except
  if words in the subject or body", and words in the sender's address longer than 255 characters.
* Inbox Assistant rows converted: From and Sent To with several people tested by name (RES_OR of RES_CONTENT);
  rows with tests the Inbox Assistant's dialogs don't write (words in the sender's search key, PR_SENDER_NAME
  tested with RES_PROPERTY, BMR_EQZ of MSGFLAG_HASATTACH, two flag tests, people tested by name); and search keys
  tested outside a person's comment, which give "from" and "sent to" with no people (saving them ends Outlook).
* Document properties (0x00DF) whose match fields are outside the dialog's lists, or with no properties at all, in
  a rules file Outlook didn't write itself: Outlook 97's own copy of an earlier case, changed before it starts.
  Also a short (PT_I2) number property, and an export whose NumberOfClasses falls across the 4096-byte boundary of
  the archive's buffer.
"""

from __future__ import annotations

import re
import struct
from typing import Callable, List

from .o97corpus import (BOB, CONFLICT_SERVER, DELETE, DELETE_IT, DESCRIPTION, IDCANCEL, IDYES, MODIFY, RULES_WIZARD,
                        SENT_DIRECTLY, SENT_EVENT, Built, Case, RuleSpec, Value, _control,
                        click, click_text, dates, expected, flag_listed, flag_typed, folder, settled, message, people,
                        press, words)
from .o97corpus_bc import (AFTER_CREATE_RULE, BACK, CREATE_RULE, EVERY_MESSAGE, FINISH, IDNO, NEXT, messages_shown,
                           new, rule, ticks)
from .o97corpus_file import exits
from .o97corpus_r3a import READ_ERROR, _expected_of, cut, every, rules_file, rulewiz_ini, shown
from .o97corpus_r3b import EVERY_RECEIVED, arrive_to, got, row, rows
from .o97corpus_run import (BUDGET, BUSINESS, NEW_MESSAGES, PR_ADDRTYPE, PR_EMAIL_ADDRESS, PR_RECIPIENT_TYPE,
                            after_ok, arrive, click_main_window, mail_is, recipient, remember, remembered, send)
from .o97corpus_srv import (FIRE_DAM_REPORT, FL_LOOSE_SUBSTRING, PR_DISPLAY_NAME, PR_MESSAGE_RECIPIENTS, PR_SENDER_NAME,
                            NOT_SUPPORTED, assistant_states, TO_DELETED_ITEMS, _convert_start, server_rules)
from .o97corpus_ui import mail_state

DISCARD = "do you really wish to discard these changes?"
PR_SEARCH_KEY, PR_RECORD_KEY = 0x300B0102, 0x0FF90102
PR_ROWID = 0x30000003


def _rule(name: str) -> RuleSpec:
    return RuleSpec([SENT_DIRECTLY], [DELETE_IT], name=name)


# ----- the wizard ---------------------------------------------------------------------------------------------------

def create_rule_in_projects(inbox: bool = False) -> Case:
    """o97corpus_r3c's CreateRule_InProjects, with < Back and Next on the actions page; with `inbox`, the move's folder
    changed to the Inbox before < Back."""
    from .o97corpus import MAILBOX_PATH, keys
    from .o97corpus_bc import SUBJECT
    from .o97corpus_run import BUDGET, after_ok, arrive
    from .o97corpus import ALT, CTRL, ENTER, ESC, HOME

    projects = MAILBOX_PATH + ["Projects"]
    move = RuleSpec([BUDGET], [(0x12C, folder(projects))], name="To Projects")
    go_to_projects = [keys(CTRL, ord("Y"))] + folder(projects).steps  # View > Go to Folder...
    create = [keys(HOME), keys(ENTER), keys(ALT), keys(ord("T")), keys(ord("C"))]
    if inbox:
        made = (ticks(0xCD) + [NEXT] + ticks((0x12C, folder(MAILBOX_PATH + ["Inbox"])))
                + [BACK, NEXT, NEXT, NEXT, FINISH, keys(ESC)])
        return Case("R4x_CreateRule_InProjects_InboxBackNext", "Rules", "as R4x_CreateRule_InProjects_BackNext, "
                    "with the move's folder changed from Projects (Create Rule's choice) to the Inbox before < Back "
                    "and Next: the actions page is built again with the move in the rule but not with the folder "
                    "Create Rule offered", [move], after_ok(arrive("Budget review"), settled(), *go_to_projects,
                                                            *create, *made, manually=True),
                    [rule([(0xCD, Value([], {"value": SUBJECT}))], [(0x12C, Value([], {"folderName": "Inbox"}))],
                          name=SUBJECT), expected(move)])
    made = ticks(0xCD) + [NEXT] + ticks(0x12C) + [BACK, NEXT, NEXT, NEXT, FINISH, keys(ESC)]
    return Case("R4x_CreateRule_InProjects_BackNext", "Rules", "\"with Budget in the subject, move it to Projects\" "
                "(Update server Manually), OK; Budget mail arrives and the rule moves it; Go to Folder (Ctrl+Y) "
                "Projects, the message opened and Tools > Create Rule: \"with Budget review in the subject\" ticked, "
                "Next, \"move it to the specified folder\" (which starts with Projects, the message's folder) "
                "ticked, < Back and Next again: the actions page lists Create Rule's move with it already in the "
                "rule; Next, Next, Finish", [move],
                after_ok(arrive("Budget review"), settled(), *go_to_projects, *create, *made, manually=True),
                [rule([(0xCD, Value([], {"value": SUBJECT}))], [(0x12C, Value([], {"folderName": "Projects"}))],
                      name=SUBJECT), expected(move)])


def _wizard_cases() -> List[Case]:
    first = _rule("First")
    return [
        Case("R4x_Cancel_Conditions", "Rules", "Modify, Next, \"which has an attachment\" ticked on the conditions "
             "page, and Cancel: \"Any changes made to this rule are not yet saved; do you really wish to discard "
             "these changes?\" No keeps the wizard open; Cancel again and Yes: the rule is as it was", [first],
             press(0, MODIFY) + [NEXT] + ticks(0xDE) + [click(IDCANCEL), click(IDCANCEL)],
             answers={DISCARD: [IDNO, IDYES]}, check=messages_shown(DISCARD, DISCARD)),
        Case("R4x_Cancel_Page1", "Rules", "Modify, \"When I send a message\" on the first page (Yes to \"Changing "
             "the event type...\"), and Cancel: Yes to \"...discard these changes?\": the rule is as it was",
             [first], press(0, MODIFY) + [click(SENT_EVENT), click(IDCANCEL)], answers={DISCARD: IDYES},
             check=messages_shown(DISCARD)),
        Case("R4x_Finish_EveryMessage_No", "Rules", "rulewiz.ini with DontResolve=1, nothing ticked on the "
             "conditions page, \"delete it\", and Finish on the last page: No to \"This rule will be applied to every "
             "message you receive. Is this correct?\" keeps the wizard open; Finish again and Yes",
             [RuleSpec(steps=new() + [NEXT, NEXT] + ticks(0x12D) + [NEXT, NEXT, FINISH, FINISH])],
             start=[rulewiz_ini("[RulesWizard]\r\nDontResolve=1\r\n")] + RULES_WIZARD,
             expect=[rule([], [DELETE_IT], name="delete it")], answers={EVERY_MESSAGE: [IDNO, IDYES]},
             check=messages_shown(EVERY_MESSAGE, EVERY_MESSAGE)),
        Case("R4x_Finish_Page1_No", "Rules", "New, Next with no condition (Yes to \"...every message...\"), "
             "\"delete it\", < Back twice and Finish on the first page: No to the question asked again keeps the "
             "wizard open; Finish again and Yes",
             [RuleSpec(steps=new() + [NEXT, NEXT] + ticks(0x12D) + [BACK, BACK, FINISH, FINISH])],
             expect=[rule([], [DELETE_IT], name="delete it")], answers={EVERY_RECEIVED: [IDYES, IDNO, IDYES]},
             check=messages_shown(EVERY_RECEIVED, EVERY_RECEIVED, EVERY_RECEIVED)),
        create_rule_in_projects(),
        create_rule_in_projects(inbox=True),
        Case("R4x_Startup_CutInSecondRule", "Window", "Outlook started with Window_Three's own copy cut short inside "
             "its second rule (after 0xC8 bytes, in its second element), so the first rule is loaded before the read "
             "fails: \"There was an error reading your rules...\"; a rule made and OK", [_rule("First")],
             starts_with="Three", server_from="", profile_setup=rules_file(cut(0xC8)), check=shown(READ_ERROR)),
    ]


# ----- rules run on mail --------------------------------------------------------------------------------------------

def long_cc_mail_and_kim(server) -> list:
    """To: Lee Park, a cc:Mail user (address type CCMAIL) whose address, "Park, Lee at Sales and Marketing
    Headquarters Office", makes a search key longer than Bob's, and Kim."""
    lee = {PR_DISPLAY_NAME: "Lee Park", PR_ADDRTYPE: "CCMAIL",
           PR_EMAIL_ADDRESS: "Park, Lee at Sales and Marketing Headquarters Office", PR_RECIPIENT_TYPE: 1}
    return [lee, recipient(server, "kim", 1)]


def without_search_keys(data: bytes) -> bytes:
    """The file with each address's PR_SEARCH_KEY (in its AdrEntry, AddressParameter.md) retagged PR_RECORD_KEY,
    another binary property, so the address has no search key."""
    return data.replace(struct.pack("<I", PR_SEARCH_KEY), struct.pack("<I", PR_RECORD_KEY))


def arrive_named(subject: str, name):
    """A step: o97corpus_run.arrive's Budget mail from Bob to Kim, with PR_SENDER_NAME `name` (None: the message has
    none)."""
    def step(emu):
        from . import exstore
        from .o97corpus_run import PR_BODY, PR_SUBJECT, _mailbox, server_of

        server = server_of(emu)
        props = {PR_SUBJECT: subject, PR_BODY: "The numbers are attached."}
        for names in (exstore.SENDER, exstore.SENT_REPRESENTING):
            props.update({names[k]: v for k, v in server.sender(_mailbox(server, "bob")).items()})
        props.pop(exstore.SENDER["NAME"])
        if name is not None:
            props[exstore.SENDER["NAME"]] = name
        emu.state.setdefault("arrived", {})[subject] = server.deliver("kim", props, [recipient(server, "kim", 1)])
        from .o97corpus import settled

        return settled()
    return step


def without_recipient_types(data: bytes) -> bytes:
    """The file with each address's PR_RECIPIENT_TYPE retagged PR_ROWID, another PT_LONG property, so the address
    has no recipient type."""
    return data.replace(struct.pack("<I", PR_RECIPIENT_TYPE), struct.pack("<I", PR_ROWID))


def _run_cases() -> List[Case]:
    to_bob = RuleSpec([(0xCC, people(BOB))], [BUSINESS], name="To Bob")
    from_and_to = RuleSpec([(0xCB, people(BOB)), (0xCC, people(BOB))], [BUSINESS], name="Bob to Bob")
    return [
        Case("R4x_Run_SentTo_Match", "Options", "\"sent to Bob Jones, assign it to the Business category\"; mail to "
             "Bob and Kim arrives: Bob's recipient row has his search key, which matches, and the mail gets the "
             "category", [to_bob], after_ok(arrive("To Bob", to=("bob", "kim"))),
             check=mail_is(To_Bob={"categories": ["Business"]})),
        Case("R4x_Run_SentTo_LongCcMail", "Options", "\"sent to Bob Jones, assign it to the Business category\"; "
             "mail to Lee Park (a cc:Mail address longer than Bob's DN) and Kim: Outlook compares the start of Lee's "
             "search key with Bob's without its last byte, and the mail doesn't match", [to_bob],
             after_ok(arrive_to("To Lee", long_cc_mail_and_kim)), check=mail_is(To_Lee={"categories": None})),
        Case("R4x_Run_SentTo_Cc", "Options", "\"sent to Bob Jones, assign it to the Business category\"; mail to "
             "Kim with Bob as Cc arrives: Outlook tests the To recipients first (no match), then the Cc recipients, "
             "where Bob's search key matches", [to_bob], after_ok(arrive("Cc Bob", cc=("bob",))),
             check=mail_is(Cc_Bob={"categories": ["Business"]})),
        Case("R4x_FromAndTo", "Options", "\"from Bob Jones and sent to Bob Jones, assign it to the Business "
             "category\"", [from_and_to]),
        Case("R4x_Run_NoSearchKey", "Options", "Outlook started with R4x_FromAndTo's own copy, each address's "
             "PR_SEARCH_KEY retagged PR_RECORD_KEY; mail from Bob to Bob and Kim arrives: with no search key "
             "Outlook compares the sender's and recipients' display names, and the mail gets the category", [],
             after_ok(arrive("Bob to Bob", to=("bob", "kim"))), starts_with="R4x_FromAndTo", server_from="",
             profile_setup=rules_file(without_search_keys), expect=[expected(from_and_to)],
             check=mail_is(Bob_to_Bob={"categories": ["Business"]})),
        Case("R4x_Run_NoRecipientType", "Options", "Outlook started with R4x_FromAndTo's own copy, each address's "
             "PR_RECIPIENT_TYPE retagged PR_ROWID; mail from Bob to Bob and Kim arrives: Outlook compares an address "
             "only when it has a recipient type, so neither \"from\" nor \"sent to\" matches, and the mail gets no "
             "category", [], after_ok(arrive("Bob to Bob", to=("bob", "kim"))), starts_with="R4x_FromAndTo",
             server_from="", profile_setup=rules_file(without_recipient_types), expect=[expected(from_and_to)],
             check=mail_is(Bob_to_Bob={"categories": None})),
        Case("R4x_AlertTwice_Exit", "Options", "two rules for Budget mail, \"notify me using Budget one\" and "
             "\"... Budget two\"; Budget mail arrives and New Messages of Interest lists it twice; then File > Exit "
             "with both rows still there",
             [RuleSpec([BUDGET], [(0x130, message("Budget one"))], name="One"),
              RuleSpec([BUDGET], [(0x130, message("Budget two"))], name="Two")],
             after_ok(arrive("Budget review"), settled(), click_main_window, settled(), remember),
             check=every(remembered(NEW_MESSAGES, minimized=True, rows=[["Bob Jones", "Budget review"]] * 2), exits)),
        Case("R4x_Run_MoveNoSenderName", "Options", "\"with Budget in the subject, move it to Archive\" (in "
             "Personal Folders), Update server Manually (so Outlook runs it); Budget mail arrives with no "
             "PR_SENDER_NAME, then Budget mail whose PR_SENDER_NAME is empty: Outlook copies each to Archive (a "
             "new message there, IMessage::CopyTo) and, as the copy's sender name is missing or empty, sets the "
             "copy's sender properties itself",
             [RuleSpec([BUDGET], [(0x12C, folder(["Personal Folders", "Archive"]))], name="Archive")],
             after_ok(arrive_named("Budget one", None), arrive_named("Budget two", ""), manually=True),
             check=mail_state("R4x_Run_MoveNoSenderName", pst={"Archive": ["Budget one", "Budget two"]})),
    ]


def _forward_cases() -> List[Case]:
    """o97corpus_fwd's forward rule (Forward_ShortSubject's), on a report whose class has a suffix other than .DR, .NDR,
    .IPNRN and .IPNNRN: Exchange's delay notification, REPORT.IPM.Note.Delayed."""
    from .o97corpus_fwd import (DELIVERED, PLAIN_START, PR_MESSAGE_CLASS, PR_SUBJECT, STARTS_WITH, _expect, deliver,
                                forwarded, header)
    from .o97corpus_run import PR_MESSAGE_TO_ME

    delayed = {**DELIVERED, PR_MESSAGE_TO_ME: True, PR_SUBJECT: "Report Delayed",
               PR_MESSAGE_CLASS: "REPORT.IPM.Note.Delayed"}
    return [Case("R4x_Forward_DelayedReport", "Options", "a delay notification (REPORT.IPM.Note.Delayed) arrives at "
                 "the forward rule: Outlook passes over only the four report classes it knows (.DR, .NDR, .IPNRN, "
                 ".IPNNRN), so this one is forwarded like any message", [], starts_with=STARTS_WITH,
                 server_setup=deliver(delayed), expect=_expect(),
                 check=forwarded(PLAIN_START + header(b"Report Delayed") + b"Hi there\\par\r\n}",
                                 ("", "FW: Report Delayed")))]


# ----- uploaded, read back ------------------------------------------------------------------------------------------

def server_restrictions(key: str):
    """A check that prints the server rules' names and restrictions, for the report; never a problem."""
    def check(emu, built: Built) -> List[str]:
        from . import exstore

        for r in server_rules()(emu):
            print(f"NOTE {key}: {r.get(exstore.PR_RULE_NAME)!r} {r.get(exstore.PR_RULE_CONDITION)!r}", flush=True)
        return []
    return check


def _upload_rules() -> List[RuleSpec]:
    return [RuleSpec([(0xD0, flag_typed("Call"))], [DELETE_IT], name="Flagged Call"),
            RuleSpec([SENT_DIRECTLY], [DELETE_IT], [(0x1FC, flag_listed(0, "Any"))], name="Not flagged"),
            RuleSpec([SENT_DIRECTLY], [DELETE_IT], [(0x1FC, flag_typed("Call"))], name="Not Call"),
            RuleSpec([(0xD0, flag_typed("Call"))], [DELETE_IT], [(0x1FC, flag_typed("Reply"))], name="Call not Reply"),
            RuleSpec([SENT_DIRECTLY], [DELETE_IT], [(0x20A, None)], name="No attachment"),
            RuleSpec([SENT_DIRECTLY], [DELETE_IT], [(0x1F6, None)], name="Not not to me"),
            RuleSpec([SENT_DIRECTLY], [DELETE_IT], [(0x20F, None)], name="Not to or cc"),
            RuleSpec([SENT_DIRECTLY], [DELETE_IT], [(0x20D, dates(("3/15/97", 35504.0), None))], name="Not dated"),
            RuleSpec([SENT_DIRECTLY], [DELETE_IT], [(0x1FB, words("report"))], name="Not report"),
            # 300 characters typed; the words box keeps 255
            RuleSpec([(0xE6, Value(words("a" * 300).steps, {"value": "a" * 255}))], [DELETE_IT],
                     name="Long address words")]


# "after 3/15/97" is uploaded as PR_MESSAGE_DELIVERY_TIME RELOP_GT 1997-03-15 23:59:59 (the end of the day), which
# reads back as that time: OLE date 35504 + 86399/86400
AFTER_READ_BACK = 35504.99998842592


def read_back(element):
    """An exception as Server reads it back: a date span's After is the end of the day uploaded."""
    number, value = element
    if number == 0x20D:
        return number, Value([], {**value.expect, "after": AFTER_READ_BACK})
    return element


def _read_back_cases() -> List[Case]:
    made = _upload_rules()
    return [
        Case("R4x_Upload_ReadBack", "Options", "uploaded: \"flagged for Call\", \"except if flagged for Any\", "
             "\"... for Call\", \"flagged for Call except if flagged for Reply\", \"except if it has an attachment\", "
             "\"except where my name is not in the To box\", \"except where my name is in the To or Cc box\", "
             "\"except if received after 3/15/97\", \"except if report in the subject or body\", and 300 characters "
             "of words in the sender's address", made, check=server_restrictions("R4x_Upload_ReadBack")),
        Case("R4x_ServerReadBack", "Options", "the server has R4x_Upload_ReadBack's rules; the profile has "
             "CreateRule_From's: Server drops that and reads each of the server's rules back from its restriction",
             [], start=RULES_WIZARD + [click(CONFLICT_SERVER)], starts_with="CreateRule_From",
             server_from="R4x_Upload_ReadBack",
             expect=[rule(r.conditions, [TO_DELETED_ITEMS], [read_back(e) for e in r.exceptions], name=r.name)
                     for r in reversed(made)]),
    ]


# ----- Inbox Assistant rows converted -------------------------------------------------------------------------------

def by_name(tag: int, *names: str):
    """People tested by name, as the Inbox Assistant writes them when it can't read their search keys (Exchange
    assistants §4): RES_CONTENT (FL_SUBSTRING | FL_IGNORECASE | FL_LOOSE) on `tag` for each, in a RES_OR when
    there are several."""
    tests = [("CONTENT", FL_LOOSE_SUBSTRING, tag, n) for n in names]
    return tests[0] if len(tests) == 1 else ("OR", tests)


PS_PUBLIC_STRINGS = struct.pack("<IHH", 0x00020329, 0, 0) + bytes.fromhex("c000000000000046")


def encode(spec) -> bytes:
    """A restriction in the ROP format (MS-OXCDATA 2.12), as o97corpus_srv.res, with ("EXIST", tag) (2.12.9)
    anywhere in the tree."""
    from .o97corpus_srv import _tagged, res

    kind = spec[0]
    if kind == "EXIST":
        return struct.pack("<BI", 8, spec[1])
    if kind in ("AND", "OR"):
        return struct.pack("<BH", 0 if kind == "AND" else 1, len(spec[1])) + b"".join(map(encode, spec[1]))
    if kind == "NOT":
        return b"\x02" + encode(spec[1])
    if kind == "SUBRESTRICTION":
        return struct.pack("<BI", 9, spec[1]) + encode(spec[2])
    if kind == "COMMENT":
        return (struct.pack("<BB", 10, len(spec[2])) + b"".join(_tagged(t, v) for t, v in spec[2])
                + (b"\x01" + encode(spec[1]) if spec[1] is not None else b"\x00"))
    return res(spec)


def encoded_row(name: str, condition: Callable) -> Callable:
    """o97corpus_r3b.row for a restriction encode() writes: an Inbox Assistant row ("delete it") whose condition is
    `condition(server)`."""
    def make(server) -> dict:
        from . import exstore
        from .o97corpus_srv import ia_row

        made = ia_row(name, ("COMMENT", None, []))
        raw = encode(condition(server))
        try:
            decoded = exstore.read_restriction(exstore.In(raw))
        except Exception:  # noqa: BLE001 - a restriction the model doesn't read is kept as the client sent it
            decoded = None
        made[exstore.PR_RULE_CONDITION] = exstore.Encoded(raw, decoded)
        return made
    return make


def author_is(server):
    """The Advanced dialog's document property Author, "Apollo" (Exchange assistants §5, Form properties): its
    RES_COMMENT (kind 2, "Show properties of" Document) around the form properties' RES_COMMENT (kind 4, "more than
    one" false) around RES_AND of RES_EXIST and RES_CONTENT (0x50001) on the property, whose tag is the ID Kim's
    mailbox gives the name Author in PS_PUBLIC_STRINGS."""
    from .o97corpus_ui import named_tag

    tag = named_tag(server.store(server.mailboxes[0]), PS_PUBLIC_STRINGS, "Author", 0x001E)
    test = ("AND", [("EXIST", tag), ("CONTENT", FL_LOOSE_SUBSTRING, tag, "Apollo")])
    return ("COMMENT", ("COMMENT", test, [(0x60000003, 4), (0x6001000B, False)]), [(0x60000003, 2), (0x68010003, 1)])


BMR_EQZ = 0
FL_SUBSTRING = 0x00000001  # as Outlook 97 uploads words in the sender's address (0x00E6)
LEE_KEY = b"SMTP:LEE@EXAMPLE.COM\0"  # a search key (MS-OXCMAIL: the address type, ":", the address upper-cased)


def _unusual_rows():
    """Inbox Assistant rows whose one test is a kind the Inbox Assistant's own dialogs don't write, as another client
    could write them into the rules table: each goes to Outlook's restriction converter on its own."""
    from .o97corpus_r3b import PR_MESSAGE_FLAGS, PR_SENDER_SEARCH_KEY, PR_SEARCH_KEY, RELOP_EQ, row
    return rows(row("Long sender words", ("CONTENT", FL_SUBSTRING, PR_SENDER_SEARCH_KEY, b"A" * 300)),
                row("Sender name", ("PROPERTY", RELOP_EQ, PR_SENDER_NAME, "Lee Park")),
                row("No attachment", ("BITMASK", BMR_EQZ, PR_MESSAGE_FLAGS, 0x10)),
                row("People by name", lambda server: ("OR", [named(server, "Bob Jones")] * 2)),
                row("Flagged twice", ("AND", [("PROPERTY", RELOP_EQ, PR_FLAG_STATUS, 2)] * 2)))


PR_FLAG_STATUS = 0x10900003


def _bare_keys():
    """Inbox Assistant rows testing a search key with RES_PROPERTY RELOP_EQ outside a person's RES_COMMENT: the sender's
    (PR_SENDER_SEARCH_KEY) and, outside a recipients' RES_SUBRESTRICTION, PR_SEARCH_KEY."""
    from .o97corpus_r3b import PR_SENDER_SEARCH_KEY, PR_SEARCH_KEY, RELOP_EQ, row
    return rows(row("Sender key", ("PROPERTY", RELOP_EQ, PR_SENDER_SEARCH_KEY, LEE_KEY)),
                row("Search key", ("PROPERTY", RELOP_EQ, PR_SEARCH_KEY, LEE_KEY)))


def named(server, display_name: str):
    """A person's RES_COMMENT as the Inbox Assistant writes it (o97corpus_r3b.person), around RES_PROPERTY RELOP_EQ on
    PR_SENDER_NAME instead of the search key."""
    from .o97corpus_r3b import PR_DISPLAY_TYPE, PR_ENTRYID, RELOP_EQ, entry

    props = entry(server, display_name)
    return ("COMMENT", ("PROPERTY", RELOP_EQ, PR_SENDER_NAME, display_name),
            [(0x60000003, 1), (0x00010102, props[PR_ENTRYID]), (0x0001001E, display_name),
             (PR_DISPLAY_TYPE, props[PR_DISPLAY_TYPE])])


def _convert_cases() -> List[Case]:
    return [
        Case("R4x_Convert_BareKeys", "Options", "Inbox Assistant rows testing a search key with "
             "RES_PROPERTY RELOP_EQ outside a person's RES_COMMENT, the sender's (PR_SENDER_SEARCH_KEY) and "
             "PR_SEARCH_KEY: Yes converts them to rules with no people, which are deleted in the window before Export "
             "and OK (saving them ends Outlook with an access violation); both rows are turned off", [],
             start=_convert_start(), window=press(0, DELETE) + press(0, DELETE), server_setup=_bare_keys(), expect=[],
             check=assistant_states({"Sender key": 0, "Search key": 0})),
        Case("R4x_Convert_Unusual", "Options", "Inbox Assistant rows, each with one test of a kind the Inbox "
             "Assistant's dialogs don't write: RES_CONTENT FL_SUBSTRING on PR_SENDER_SEARCH_KEY with 300 bytes, "
             "RES_PROPERTY on PR_SENDER_NAME, RES_BITMASK BMR_EQZ on PR_MESSAGE_FLAGS with "
             "MSGFLAG_HASATTACH, and a RES_OR of people's RES_COMMENTs around tests of "
             "PR_SENDER_NAME, and a RES_AND of two "
             "tests of PR_FLAG_STATUS: Yes converts them. The words become 254 bytes, lower-cased; the test of "
             "PR_SENDER_NAME is dropped, leaving the rule with no condition; BMR_EQZ of MSGFLAG_HASATTACH becomes the "
             "exception \"except if it has an attachment\"; the two flag tests become one \"flagged for Any\"; "
             "and the people tested by name give \"Inbox Assistant rule #4 failed to import due to a limitation "
             "of the import process.\"", [], start=_convert_start(), server_setup=_unusual_rows(),
             expect=[got("Long sender words", (0xE6, {"value": "a" * 254})), got("Sender name"),
                     rule([], [DELETE_IT], [(0x20A, None)], name="No attachment"),
                     got("Flagged twice", (0xD0, {"action": "Any"}))],
             check=messages_shown(FIRE_DAM_REPORT.format(4))),
        Case("R4x_Convert_ByName_Several", "Options", "Inbox Assistant rows with two people each, tested by name: "
             "From (RES_OR of RES_CONTENT on PR_SENDER_NAME) and Sent To (a RES_OR of a RES_SUBRESTRICTION on the "
             "recipients around RES_CONTENT on PR_DISPLAY_NAME for each): Yes converts them, Sent To with only its "
             "first person; and a row with the Advanced dialog's document property Author \"Apollo\", a test of a "
             "named property the converter doesn't know: \"Inbox Assistant rule #3 failed to import; its type is "
             "not supported.\"", [], start=_convert_start(),
             server_setup=rows(row("From two", by_name(PR_SENDER_NAME, "Lee Park", "Pat Kim")),
                               row("To two", ("OR", [("SUBRESTRICTION", PR_MESSAGE_RECIPIENTS,
                                                      by_name(PR_DISPLAY_NAME, n)) for n in ("Lee Park", "Pat Kim")])),
                               encoded_row("Author", author_is)),
             expect=[got("From two", (0xCB, {"displayNames": ["Lee Park", "Pat Kim"]})),
                     # the second person's "sent to" isn't added to a rule that has one (Convert_Assistant_People)
                     got("To two", (0xCC, {"displayNames": ["Lee Park"]}))],
             check=messages_shown(NOT_SUPPORTED.format(3))),
    ]


# ----- document properties outside the dialog's lists ---------------------------------------------------------------

def _string_end(data: bytes, p: int) -> int:
    """The end of an MFC CString (a BYTE length, or 0xFF and a WORD length, or 0xFFFF and a DWORD)."""
    n, p = data[p], p + 1
    if n == 0xFF:
        n, p = struct.unpack_from("<H", data, p)[0], p + 2
        if n == 0xFFFF:
            n, p = struct.unpack_from("<I", data, p)[0], p + 4
    return p + n


def _properties(data: bytes):
    """The first 0x00DF element's FormParameter (FormParameter.md): the offset of its NumberOfProperties, and for
    each DocumentProperty the offsets of StringMatch, NumberMatch, BoolMatch, DateMatch and its end."""
    at = data.find(struct.pack("<3I", 0xDF, 1, 0))
    if at < 0:
        raise ValueError("no 0x00DF element")
    count_at = _string_end(data, at + 12)
    p = count_at + 2
    found = []
    for _ in range(struct.unpack_from("<H", data, count_at)[0]):
        tag_at = _string_end(data, p)
        number_at = _string_end(data, tag_at + 8)
        end = number_at + 24 + 12 + 4
        found.append({"string": tag_at + 4, "number": number_at, "bool": number_at + 12, "date": number_at + 20,
                      "end": end})
        p = end
    return count_at, found


def match_set(field: str, value: int) -> Callable[[bytes], bytes]:
    """The file with the first document property's `field` match ("string", "number", "bool" or "date") set to
    `value`."""
    def change(data: bytes) -> bytes:
        at = _properties(data)[1][0][field]
        return data[:at] + struct.pack("<I", value) + data[at + 4:]
    return change


def short_number(data: bytes) -> bytes:
    """The file with the first document property's tag made PT_I2 (0x0002) and its NumberMatch 7."""
    at = _properties(data)[1][0]["string"] - 4  # the property's tag, before StringMatch
    return match_set("number", 7)(data[:at] + struct.pack("<H", 0x0002) + data[at + 2:])


EXPORT_AT = 4094  # where the export puts NumberOfClasses: 4093-4095 leave less than a DWORD in CArchive's 4096 bytes


def long_name(data: bytes) -> bytes:
    """The file (one rule, with a 0x00DF element) with the rule's name made longer, so that Export, which writes the
    rules without the file's 0x24-byte header, writes the 0x00DF parameter's NumberOfClasses at EXPORT_AT."""
    first = 0x26  # the first rule's name and template, a CString after the header and the rules' WORD count
    n = data[first]
    name, template = data[first + 1:first + 1 + n].split(b"\t")
    _count_at, found = _properties(data)
    at = found[-1]["end"] - 0x24  # NumberOfClasses in the export as the file stands
    total = EXPORT_AT - (at - (1 + n)) - 3  # a CString of 255 or more characters: 0xFF and a WORD length
    padded = name + b"x" * (total - n) + b"\t" + template
    return data[:first] + b"\xff" + struct.pack("<H", len(padded)) + padded + data[first + 1 + n:]


def export_class_count_at(offset: int, count: int):
    """A check: the export's 0x00DF parameter has NumberOfClasses `count` at `offset`, and its rule's name is "Value"
    and x's."""
    def check(emu, built: Built) -> List[str]:
        data = built.export or b""
        _count_at, found = _properties(b"\0" * 0x24 + data)
        at = found[-1]["end"] - 0x24 if found else None
        problems = [] if at == offset else [f"NumberOfClasses is at {at}, not {offset}"]
        if at is not None and data[at:at + 4] != struct.pack("<I", count):
            problems.append(f"NumberOfClasses is {data[at:at + 4].hex()}")
        if re.search(rb"\xff..Valuex{1000,}\t", data, re.S) is None:
            problems.append("the export's rule isn't named \"Value\" and x's")
        return problems
    return check


def no_properties(data: bytes) -> bytes:
    """The file with the 0x00DF element's DocumentProperty records taken out, and NumberOfProperties 0."""
    count_at, found = _properties(data)
    return data[:count_at] + struct.pack("<H", 0) + data[found[-1]["end"]:]


def criterion_row(index: int):
    """A step: the criterion at `index` double-clicked in the Document or Form Properties dialog's list (LBN_DBLCLK,
    which the dialog answers by putting the criterion back in its Field, Condition and Value boxes)."""
    from . import user32
    from .o97corpus_eg import CRITERIA

    def step(emu):
        hwnd = _control(emu, CRITERIA)
        height = max(1, user32.send(emu, hwnd, 0x01A1, 0))  # LB_GETITEMHEIGHT
        user32.send(emu, hwnd, 0x0197, index)  # LB_SETTOPINDEX
        user32.click(emu, hwnd, 40, height // 2, double=True)
    return step


# Modify, Next to the conditions page, and the value clicked in its description: the Document or Form Properties
# dialog
OPEN_PROPERTIES = press(0, MODIFY) + [NEXT, click_text(DESCRIPTION, "selected properties")]


def _property_cases() -> List[Case]:
    from .o97corpus import _value_cases

    cases = []
    for name, base, field, value, what in [
            ("Number7", "Property_Number_equals", "number", 7, "Pages with NumberMatch 7"),
            ("Text3", "Property_Text_is", "string", 3, "Title with StringMatch 3"),
            ("Date2", "Property_Date_before", "date", 2, "Creation Time with DateMatch 2")]:
        cases.append(Case(f"R4x_Property_{name}", "Values", f"Outlook started with {base}'s own copy, its document "
                          f"property {what} (outside the dialog's list of conditions); Modify, Next, and the value "
                          "clicked in the conditions page's description opens the Document or Form Properties "
                          "dialog; the criterion double-clicked in its list, Cancel, and Cancel in the wizard "
                          "(Yes to \"...discard these changes?\")", [],
                          OPEN_PROPERTIES + [criterion_row(0), click(IDCANCEL), click(IDCANCEL)],
                          answers={DISCARD: IDYES}, starts_with=base,
                          profile_setup=rules_file(match_set(field, value)),
                          expect=_expected_of(_value_cases, base)))
    cases.append(Case("R4x_Property_ShortNumber7", "Values", "Outlook started with Property_Number_equals's own "
                      "copy, its document property's tag made PT_I2 (a short number) with NumberMatch 7; Modify, "
                      "Next, the value clicked, the criterion double-clicked in the Document or Form Properties "
                      "dialog's list, Cancel, and Cancel in the wizard (Yes to \"...discard these changes?\")", [],
                      OPEN_PROPERTIES + [criterion_row(0), click(IDCANCEL), click(IDCANCEL)],
                      answers={DISCARD: IDYES}, starts_with="Property_Number_equals",
                      profile_setup=rules_file(short_number),
                      expect=_expected_of(_value_cases, "Property_Number_equals")))
    cases.append(Case("R4x_Export_ClassCountBoundary", "Values", "Outlook started with Property_TwoForms's own copy, "
                      "the rule's name made longer (\"Value\" and 3,800-odd x's) so that Export writes the 0x00DF "
                      "parameter's NumberOfClasses (2: Vacation Request's and Expense's classes) at byte 4094 of the "
                      "export, across the end of CArchive's 4096-byte buffer", [], starts_with="Property_TwoForms",
                      profile_setup=rules_file(long_name),
                      expect=[{k: v for k, v in r.items() if k != "name"}  # the name is checked by the check
                              for r in _expected_of(_value_cases, "Property_TwoForms")],
                      check=export_class_count_at(EXPORT_AT, 2)))
    cases.append(Case("R4x_Property_None", "Values", "Outlook started with Property_Number_equals's own copy, its "
                      "0x00DF parameter with no document properties (NumberOfProperties 0)", [],
                      starts_with="Property_Number_equals", profile_setup=rules_file(no_properties),
                      expect=_expected_of(_value_cases, "Property_Number_equals")))
    return cases


def cases() -> List[Case]:
    return _wizard_cases() + _run_cases() + _forward_cases() + _read_back_cases() + _convert_cases() + _property_cases()
