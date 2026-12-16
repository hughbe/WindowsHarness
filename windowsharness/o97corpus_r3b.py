"""Outlook 97 corpus cases from the third coverage round, group b (windowsharness.o97corpus): see
out/o97-coverage-round3/targets-b.json for the RULESWIZ.DLL branch sides they aim at (0x10020000-0x1002FFFF: the
restriction converter that reads the Inbox Assistant's rules and the server's rules back, the first page of the
new-rule wizard, and the tests and actions Outlook runs on a message).

* Inbox Assistant rules converted: the conditions as Exchange's Inbox Assistant writes them (the spec's Exchange
  assistants §4 and §5, as tests/test_emsuix.py reads them from the CD's EMSUIX32): people with their RES_COMMENT,
  "Sent directly to me" and "Copied (Cc) to me", the Advanced dialog's importance, dates, sizes and attachments, and
  "Only items that do not match" (a RES_NOT around the whole condition). The people are entries of the server's own
  directory (exchange.Directory), with their entry IDs and search keys, as the Inbox Assistant reads them.
* Rules Outlook 97 uploaded, read back from the server (Server in the conflict dialog), as o97corpus_srv's
  ServerReadBack cases do: a rule for each element whose server form no other case read back.
* The new-rule wizard's first page: Finish with no action answered No, and Finish with an action but no condition;
  Modify with the event changed and Next.
* Rules run on arriving mail: two "flag message" actions on one message, "from" against other senders, a message
  with an empty subject, and a message whose recipient table names someone else before Kim.
"""

from __future__ import annotations

import struct
from typing import Callable, List

from .o97corpus import (CONFLICT_SERVER, DELETE_IT, IDYES, RULES_WIZARD, SENT_DIRECTLY, SENT_EVENT, Case, RuleSpec,
                        _plain, click, flag_listed, folder, settled, message, people)
from .o97corpus_bc import BACK, EVENT_CHANGE, FINISH, IDNO, NEXT, NO_ACTION, messages_shown, named, new, rule, ticks
from .o97corpus_run import (BUDGET, BUSINESS, NEW_MESSAGES, after_ok, arrive, click_main_window, every,
                            flagged, mail_is, remember, remembered)
from .o97corpus_srv import (FL_LOOSE_SUBSTRING, LOCAL, NOT_SUPPORTED, TO_DELETED_ITEMS, PR_BODY, PR_DISPLAY_NAME, PR_MESSAGE_RECIPIENTS,
                            _convert_start, assistant, ia_row, res)
from .o97corpus_ui import RECEIVED_EVENT, mail_state

# ----- Inbox Assistant conditions (Exchange assistants §4, §5) ------------------------------------------------------

PR_SUBJECT, PR_IMPORTANCE, PR_SENSITIVITY = 0x0037001E, 0x00170003, 0x00360003
PR_MESSAGE_TO_ME, PR_MESSAGE_CC_ME = 0x0057000B, 0x0058000B
PR_SENDER_SEARCH_KEY, PR_SENDER_ENTRYID, PR_SEARCH_KEY = 0x0C1D0102, 0x0C190102, 0x300B0102
PR_MESSAGE_SIZE, PR_MESSAGE_DELIVERY_TIME, PR_MESSAGE_FLAGS = 0x0E080003, 0x0E060040, 0x0E070003
PR_ENTRYID, PR_DISPLAY_TYPE = 0x0FFF0102, 0x39000003
RELOP_LT, RELOP_LE, RELOP_GE, RELOP_EQ, RELOP_NE, RELOP_MEMBER_OF_DL = 0, 1, 3, 4, 5, 100
BMR_NEZ, MSGFLAG_HASATTACH = 1, 0x10


def _res(spec) -> bytes:
    """o97corpus_srv.res, with ("BITMASK", relation, tag, mask) (MS-OXCDATA 2.12.7) anywhere in the tree."""
    kind = spec[0]
    if kind == "BITMASK":
        return struct.pack("<BBII", 6, spec[1], spec[2], spec[3])
    if kind in ("AND", "OR"):
        return struct.pack("<BH", 0 if kind == "AND" else 1, len(spec[1])) + b"".join(map(_res, spec[1]))
    if kind == "NOT":
        return b"\x02" + _res(spec[1])
    if kind == "SUBRESTRICTION":
        return struct.pack("<BI", 9, spec[1]) + _res(spec[2])
    if kind == "COMMENT" and spec[1] is not None:
        return res(("COMMENT", None, spec[2]))[:-1] + b"\x01" + _res(spec[1])
    return res(spec)


def row(name: str, condition) -> Callable:
    """An Inbox Assistant row ("delete it") as o97corpus_srv.ia_row makes one, with `condition` (a restriction spec,
    or a function of the server for one that names the server's directory entries)."""
    def make(server) -> dict:
        from . import exstore

        spec = condition(server) if callable(condition) else condition
        made = ia_row(name, ("COMMENT", None, []))  # the row's other properties
        raw = _res(spec)
        try:
            decoded = exstore.read_restriction(exstore.In(raw))
        except Exception:  # noqa: BLE001 - a restriction the model doesn't read is kept as the client sent it
            decoded = None
        made[exstore.PR_RULE_CONDITION] = exstore.Encoded(raw, decoded)
        return made
    return make


def rows(*made: Callable):
    """A server_setup: these Inbox Assistant rows, in this order (o97corpus_srv.assistant)."""
    def setup(server):
        assistant(*[m(server) for m in made])(server)
    return setup


def entry(server, display_name: str) -> dict:
    """The server's directory entry with this display name (a mailbox, or the Sales Team list)."""
    return next(e.props for e in server.directory.entries if e.props[PR_DISPLAY_NAME] == display_name)


def person(test_tag: int, display_name: str, dl_member: bool = False):
    """A person's RES_COMMENT (Exchange assistants §4, kind 1: entry ID, display name, display type) around the test
    of their search key on `test_tag` (PR_SENDER_SEARCH_KEY for From, PR_SEARCH_KEY for Sent To); with `dl_member`
    (From, an Exchange distribution list), a RES_OR of PR_SENDER_ENTRYID RELOP_MEMBER_OF_DL and the search key."""
    def make(server):
        props = entry(server, display_name)
        test = ("PROPERTY", RELOP_EQ, test_tag, props[PR_SEARCH_KEY])
        if dl_member:
            test = ("OR", [("PROPERTY", RELOP_MEMBER_OF_DL, PR_SENDER_ENTRYID, props[PR_ENTRYID]), test])
        return ("COMMENT", test, [(0x60000003, 1), (0x00010102, props[PR_ENTRYID]), (0x0001001E, display_name),
                                  (PR_DISPLAY_TYPE, props[PR_DISPLAY_TYPE])])
    return make


def sender(display_name: str, dl_member: bool = False):
    return person(PR_SENDER_SEARCH_KEY, display_name, dl_member)


def sent_to(display_name: str):
    """Sent To: a RES_SUBRESTRICTION on PR_MESSAGE_RECIPIENTS around the person's comment."""
    test = person(PR_SEARCH_KEY, display_name)
    return lambda server: ("SUBRESTRICTION", PR_MESSAGE_RECIPIENTS, test(server))


def any_of(*parts):
    """Several people (or Sent To with "Sent directly to me"): a RES_OR."""
    return lambda server: ("OR", [p(server) if callable(p) else p for p in parts])


def advanced(test, show: int = 2):
    """The Advanced dialog's restriction in its RES_COMMENT (kind 2, "Show properties of" Folder)."""
    return ("COMMENT", test, [(0x60000003, 2), (0x68010003, show)])


def not_match(condition):
    """"Only items that do not match": a RES_NOT around the whole condition."""
    return lambda server: ("NOT", condition(server) if callable(condition) else condition)


def filetime(*date) -> int:
    import datetime

    return int((datetime.datetime(*date) - datetime.datetime(1601, 1, 1)).total_seconds() * 10 ** 7)


TO_ME = ("PROPERTY", RELOP_NE, PR_MESSAGE_TO_ME, False)
CC_ME = ("PROPERTY", RELOP_NE, PR_MESSAGE_CC_ME, False)
# Received from 1 March 1997 to 15 March 1997: the start of the first day, and 23:59:30 on the last (the harness's
# local time is UTC)
RECEIVED = ("AND", [("PROPERTY", RELOP_GE, PR_MESSAGE_DELIVERY_TIME, filetime(1997, 3, 1)),
                    ("PROPERTY", RELOP_LT, PR_MESSAGE_DELIVERY_TIME, filetime(1997, 3, 15, 23, 59, 30))])
# At least 5 KB and at most 10 KB
SIZE = ("AND", [("PROPERTY", RELOP_GE, PR_MESSAGE_SIZE, 5 * 1024 - 1023),
                ("PROPERTY", RELOP_LE, PR_MESSAGE_SIZE, 10 * 1024)])
ATTACHMENTS = ("BITMASK", BMR_NEZ, PR_MESSAGE_FLAGS, MSGFLAG_HASATTACH)


def importance_is(value: int):
    return ("PROPERTY", RELOP_EQ, PR_IMPORTANCE, value)


def sensitivity_is(value: int):
    return ("PROPERTY", RELOP_EQ, PR_SENSITIVITY, value)


def got(name: str, *elements) -> dict:
    """What the file should hold for a converted row: its name, its elements ((ID, value fields)...) and "delete
    it"."""
    ids = [e for e, _ in elements] + [0x12D]
    return {"name": name, "enabled": True, "event": "received", "elements": [f"0x{e:04X}" for e in ids],
            "values": {f"0x{e:04X}": v for e, v in elements if v}}


def _convert_cases() -> List[Case]:
    bob, zoe, team = "Bob Jones", "Zoë Ångström", "Sales Team"
    return [
        Case("Convert_Assistant_People", "Options", "Inbox Assistant rules with people as the Inbox Assistant writes "
             "them (each in its RES_COMMENT, from the server's directory): from Bob, from the Sales Team list (with "
             "its membership test), from Bob or Zoë, sent to Bob, sent to Bob or Zoë, and sent to Bob or sent "
             "directly to me: Yes converts each; of Sent To's two people only Bob is kept (the second \"sent to\" "
             "element isn't added to a rule that has one)", [], start=_convert_start(),
             server_setup=rows(row("From Bob", sender(bob)), row("From Sales", sender(team, dl_member=True)),
                               row("From two", any_of(sender(bob), sender(zoe))), row("To Bob", sent_to(bob)),
                               row("To two", any_of(sent_to(bob), sent_to(zoe))),
                               row("To Bob or me", any_of(sent_to(bob), TO_ME))),
             expect=[got("From Bob", (0xCB, {"displayNames": [bob]})),
                     got("From Sales", (0xCB, {"displayNames": [team]})),
                     got("From two", (0xCB, {"displayNames": [bob, zoe]})),
                     got("To Bob", (0xCC, {"displayNames": [bob]})),
                     got("To two", (0xCC, {"displayNames": [bob]})),
                     got("To Bob or me", (0xCC, {"displayNames": [bob]}), (0xC8, None))]),
        Case("Convert_Assistant_ToCc", "Options", "Inbox Assistant rules \"Sent directly to me\", \"Copied (Cc) to "
             "me\" and both (one RES_OR, Cc first): Yes converts them to \"where my name is in the To box\", \"... "
             "Cc box\" and \"... To or Cc box\"", [], start=_convert_start(),
             server_setup=rows(row("To me", TO_ME), row("Cc me", CC_ME), row("To or Cc me", ("OR", [CC_ME, TO_ME]))),
             expect=[got("To me", (0xC8, None)), got("Cc me", (0xE2, None)), got("To or Cc me", (0xE3, None))]),
        Case("Convert_Assistant_Advanced", "Options", "Inbox Assistant rules with the Advanced dialog's conditions: "
             "low and normal importance, personal sensitivity, received 1 to 15 March 1997, with attachments; and "
             "the Message body box, and \"hello; world\" in the Subject box (a RES_OR that is dropped): Yes "
             "converts each", [], start=_convert_start(),
             server_setup=rows(row("Low", advanced(importance_is(0))), row("Normal", advanced(importance_is(1))),
                               row("Personal", advanced(sensitivity_is(1))), row("March", advanced(RECEIVED)),
                               row("Attachments", advanced(ATTACHMENTS)),
                               row("Body", ("CONTENT", FL_LOOSE_SUBSTRING, PR_BODY, "budget")),
                               row("Hello world", ("OR", [("CONTENT", FL_LOOSE_SUBSTRING, PR_SUBJECT, "hello"),
                                                          ("CONTENT", FL_LOOSE_SUBSTRING, PR_SUBJECT, " world")]))),
             expect=[got("Low", (0xD2, {"rawImportance": 0})), got("Normal", (0xD2, {"rawImportance": 1})),
                     got("Personal", (0xD3, {"rawSensitivity": 1})), got("March", (0xE1, None)),
                     got("Attachments", (0xDE, None)), got("Body", (0xCE, {"value": "budget"})),
                     got("Hello world")]),
        Case("Convert_Assistant_NotMatch", "Options", "Inbox Assistant rules with \"Only items that do not match\" "
             "(a RES_NOT around the condition): not from Bob, not sent to Bob, not sent directly to me, not Cc to "
             "me, not To or Cc, and not the Advanced dialog's high importance, private sensitivity, size, dates or "
             "attachments: Yes converts from, To, Cc and To or Cc to their exceptions; Sent To (a RES_SUBRESTRICTION) "
             "and each Advanced condition (in its RES_COMMENT) put a second level under the RES_NOT, which Outlook "
             "counts as a second negated part: \"Inbox Assistant rule #n failed to import; its type is not "
             "supported.\"", [], start=_convert_start(),
             server_setup=rows(row("Not from", not_match(sender(bob))), row("Not to", not_match(sent_to(bob))),
                               row("Not to me", not_match(TO_ME)), row("Not cc", not_match(CC_ME)),
                               row("Not to or cc", not_match(("OR", [CC_ME, TO_ME]))),
                               row("Not high", not_match(advanced(importance_is(2)))),
                               row("Not private", not_match(advanced(sensitivity_is(2)))),
                               row("Not size", not_match(advanced(SIZE))),
                               row("Not March", not_match(advanced(RECEIVED))),
                               row("Not attachments", not_match(advanced(ATTACHMENTS)))),
             expect=[got("Not from", (0x1F7, {"displayNames": [bob]})), got("Not to me", (0x1F4, None)),
                     got("Not cc", (0x20E, None)), got("Not to or cc", (0x20F, None))],
             check=messages_shown(*[NOT_SUPPORTED.format(n) for n in (2, 6, 7, 8, 9, 10)])),
    ]


# ----- rules Outlook 97 uploaded, read back from the server --------------------------------------------------------

def _element(element: int, exception: bool = False) -> RuleSpec:
    """The rule an element case makes, named "Element 0x....": the element ("sent directly to me" beside an
    exception) and "delete it"."""
    tested = (element, _plain(element))
    if exception:
        return RuleSpec([SENT_DIRECTLY], [DELETE_IT], [tested], name=f"Element 0x{element:04X}")
    return RuleSpec([tested], [DELETE_IT], name=f"Element 0x{element:04X}")


def _read_back_cases() -> List[Case]:
    from .o97corpus import ALICE, BOB

    made = [_element(0xC9), _element(0xCA), _element(0xE2), _element(0xE3), _element(0xCF), _element(0xD0),
            _element(0xE6), _element(0x1F4, True), _element(0x1F5, True), _element(0x1F8, True),
            _element(0x1FE, True), _element(0x1FF, True), _element(0x20C, True), _element(0x20E, True),
            _element(0x210, True), _element(0x212, True), RuleSpec([(0xCC, people(ALICE, BOB))], [DELETE_IT],
                                                                    name="Sent to two")]
    return [
        Case("Upload_ReadBackSet", "Options", "uploaded: a rule for each of \"sent only to me\", \"where my name is "
             "not in the To box\", \"... in the Cc box\", \"... in the To or Cc box\", words in the subject or body, "
             "\"flagged for Any\", words in the sender's address, sent to two people, and the exceptions \"except if "
             "sent directly to me\", \"... sent only to me\", \"... sent to Alice\", \"... marked as high "
             "importance\", \"... marked as private\", \"... with a size between 10 and 100 KB\", \"... where my "
             "name is in the Cc box\", \"... uses the Vacation Request form\" and \"... with words in the "
             "sender's address\"",
             made),
        Case("ServerReadBack_Set", "Options", "the server has Upload_ReadBackSet's rules; the profile has "
             "CreateRule_From's: Server drops that and reads each of the server's rules back from its restriction",
             [], start=RULES_WIZARD + [click(CONFLICT_SERVER)], starts_with=LOCAL, server_from="Upload_ReadBackSet",
             # each rule's "delete it" comes back as "move it to Deleted Items" (the server's OP_MOVE), and Alice (a
             # Contacts entry) with her display name only
             expect=[rule(r.conditions, [TO_DELETED_ITEMS], r.exceptions, name=r.name) for r in reversed(made)]),
    ]


# ----- the new-rule wizard's first page ---------------------------------------------------------------------------

EVERY_RECEIVED = "This rule will be applied to every message you receive"


def _wizard_cases() -> List[Case]:
    return [
        Case("Finish_Page1_NoAction_No", "Rules", "New, and Finish at once on the first page: No to \"This rule does "
             "not specify an action...\", which keeps the wizard open; then a condition, an action, a name and "
             "Finish", [RuleSpec(steps=new() + [FINISH, NEXT] + ticks(0xC8) + [NEXT] + ticks(0x12D) + [NEXT, NEXT]
                                 + named("Kept") + [FINISH])],
             expect=[rule([SENT_DIRECTLY], [DELETE_IT], name="Kept")], answers={NO_ACTION: IDNO},
             check=messages_shown(NO_ACTION)),
        Case("Finish_Page1_NoCondition", "Rules", "New, Next with no condition (Yes to \"...every message...\"), "
             "\"delete it\" ticked, < Back twice and Finish on the first page: the first page asks again \"This rule "
             "will be applied to every message you receive. Is this correct?\" (Yes)",
             [RuleSpec(steps=new() + [NEXT, NEXT] + ticks(0x12D) + [BACK, BACK, FINISH])],
             expect=[rule([], [DELETE_IT], name="delete it")], check=messages_shown(EVERY_RECEIVED, EVERY_RECEIVED)),
        Case("Event_Sent_No", "Rules", "New, \"When I send a message\" (Yes to \"Changing the event type...\"), "
             "Next, \"which has an attachment\" ticked, < Back, \"When I receive a message...\" and No: Outlook puts "
             "the sent event back and its button takes the focus; then \"notify me when it is read\", a name and "
             "Finish: a rule for sent messages",
             [RuleSpec(steps=new() + [click(SENT_EVENT), NEXT] + ticks(0xDE) + [BACK, click(RECEIVED_EVENT), NEXT, NEXT]
                       + ticks(0x13A) + [NEXT, NEXT] + named("Sent") + [FINISH])],
             expect=[rule([(0xDE, None)], [(0x13A, None)], event="sent", name="Sent")],
             answers={EVENT_CHANGE: [IDYES, IDNO]}, check=messages_shown(EVENT_CHANGE, EVENT_CHANGE)),
    ]


# ----- rules run on arriving mail ---------------------------------------------------------------------------------

def _another_bob(server):
    """A server_setup: another mailbox, "Bobby Jones" (alias boc), whose DN differs from Bob Jones's (bob) only in
    its last letter. (Its name sorts after Bob Jones's, so that "Bob" typed in the address book still picks him.)"""
    from . import exchange

    mailbox = exchange.Mailbox("boc", "Bobby Jones", "boc@example.com")
    server.mailboxes.append(mailbox)
    server.directory.add(mailbox)


def arrive_to(subject: str, rows: Callable, sender: str = "bob"):
    """A step: o97corpus_run.arrive with the recipient table `rows(server)` (rows of recipient properties)."""
    def step(emu):
        from . import exstore
        from .o97corpus_run import PR_BODY as BODY, PR_SUBJECT as SUBJECT, _mailbox, server_of

        server = server_of(emu)
        props = {SUBJECT: subject, BODY: "The numbers are attached."}
        for names in (exstore.SENDER, exstore.SENT_REPRESENTING):
            props.update({names[k]: v for k, v in server.sender(_mailbox(server, sender)).items()})
        emu.state.setdefault("arrived", {})[subject] = server.deliver("kim", props, rows(server))
        from .o97corpus import settled

        return settled()
    return step


def cc_mail_and_kim(server) -> list:
    """To: Lee Park, a cc:Mail user reached through Exchange's connector for cc:Mail (address type CCMAIL, his
    address "Park, Lee at Sales", cc:Mail's "name at post office"), and Kim."""
    from .o97corpus_run import PR_ADDRTYPE, PR_EMAIL_ADDRESS, PR_RECIPIENT_TYPE, recipient

    lee = {PR_DISPLAY_NAME: "Lee Park", PR_ADDRTYPE: "CCMAIL", PR_EMAIL_ADDRESS: "Park, Lee at Sales",
           PR_RECIPIENT_TYPE: 1}
    return [lee, recipient(server, "kim", 1)]


def _run_cases() -> List[Case]:
    from .o97corpus import BOB

    from_bob = (0xCB, people(BOB))
    call = (0x131, flag_listed(0, "Call"))
    follow_up = (0x131, flag_listed(2, "Follow up", 3))
    return [
        Case("Run_FlagTwice", "Options", "two rules for Budget mail, \"flag message for Follow up in 3 days\" and, "
             "first in the list, \"... for Call\"; Budget mail arrives: both run, the second setting the flag's text "
             "again", [RuleSpec([BUDGET], [follow_up], name="Follow up"), RuleSpec([BUDGET], [call], name="Call")],
             after_ok(arrive("Budget review")), check=flagged("Budget review", "Follow up")),
        Case("Run_FromOthers", "Options", "\"from Bob Jones, assign it to the Business category\"; mail from Zoë, "
             "from Bobby Jones (a DN that differs in its last letter), from the 255-character mailbox, and from Bob: "
             "only Bob's matches", [RuleSpec([from_bob], [BUSINESS], name="Bob")],
             after_ok(arrive("From Zoe", sender="zoe"), arrive("From Jonas", sender="boc"),
                      arrive("From long", sender="long"), arrive("From Bob")),
             server_setup=_another_bob,
             check=mail_is(From_Zoe={"categories": None}, From_Jonas={"categories": None},
                           From_long={"categories": None}, From_Bob={"categories": ["Business"]})),
        Case("Run_EmptySubject", "Options", "\"with Budget in the subject, assign it to the Business category\"; "
             "mail with an empty subject arrives, then Budget mail: only the second matches",
             [RuleSpec([BUDGET], [BUSINESS], name="Budget")], after_ok(arrive(""), arrive("Budget review")),
             check=mail_is(Budget_review={"categories": ["Business"]})),
        Case("Run_MovePersonal", "Options", "\"with Budget in the subject, assign it to the Business category and "
             "move it to Archive\" (Archive in Personal Folders; client-only); Budget mail arrives: Outlook copies "
             "it to Archive (IMessage::CopyTo into a new message there) and deletes it from the Inbox",
             [RuleSpec([BUDGET], [BUSINESS, (0x12C, folder(["Personal Folders", "Archive"]))], name="Archive")],
             after_ok(arrive("Budget review")),
             check=every(mail_is(Budget_review={"folder": None}),
                         mail_state("Run_MovePersonal", pst={"Archive": ["Budget review"]}))),
        Case("Run_SentTo_CcMail", "Options", "\"sent to Bob Jones, assign it to the Business category\"; mail to "
             "Lee Park (a cc:Mail address, CCMAIL) and Kim arrives: Outlook tests Lee's row a second way, as cc:Mail "
             "(the start of his search key against Bob's without its last byte), and the mail doesn't match",
             [RuleSpec([(0xCC, people(BOB))], [BUSINESS], name="To Bob")],
             after_ok(arrive_to("To Lee", cc_mail_and_kim)), check=mail_is(To_Lee={"categories": None})),
        Case("Run_AlertTwice", "Options", "two rules for Budget mail, \"notify me using Budget one\" and \"... "
             "Budget two\"; Budget mail arrives: New Messages of Interest lists it twice, a row for each rule; a "
             "click in Outlook's main window minimises it",
             [RuleSpec([BUDGET], [(0x130, message("Budget one"))], name="One"),
              RuleSpec([BUDGET], [(0x130, message("Budget two"))], name="Two")],
             after_ok(arrive("Budget review"), settled(), click_main_window, settled(), remember),
             check=remembered(NEW_MESSAGES, minimized=True, rows=[["Bob Jones", "Budget review"]] * 2)),
        Case("ToMe_SecondRecipient", "Options", "\"sent directly to me, assign it to the Business category\"; mail "
             "to Zoë and Kim (both To, Zoë first), without PR_MESSAGE_TO_ME: Outlook looks through the recipient "
             "table past Zoë, and finds Kim", [RuleSpec([SENT_DIRECTLY], [BUSINESS], name="To me")],
             after_ok(arrive("To two", to=("zoe", "kim"))), check=mail_is(To_two={"categories": ["Business"]})),
    ]


def cases() -> List[Case]:
    return _convert_cases() + _read_back_cases() + _wizard_cases() + _run_cases()
