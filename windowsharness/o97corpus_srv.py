"""More Outlook 97 corpus cases (windowsharness.o97corpus): the Exchange server's side of the rules. Create Rule and the
window's OK when the server refuses the upload, the conflict between the profile's rules and the server's, rules
another Outlook left on the server read back, and Inbox Assistant rules converted.

The server is the harness's model (windowsharness.exchange). It refuses a write to a folder's rules table that would
take the folder's rules over its limit (`ExchangeServer.rules_size_limit`) with ecNotEnoughMemory, as MS-OXORULE
3.2.5.2 has a server do, and keeps none of the request's changes (its note 21).

Rules read back from the server are rules Outlook 97 itself uploaded: a case of the corpus is made as usual, and the
server it leaves is the server of the case that reads it back (Case.server_from), whose profile has other rules (the
Window case Three's), so that the Rules Wizard asks which to keep and Server is clicked.

Inbox Assistant rows are written as o97corpus.assistant_rules writes them: as another client writes a rule, with a
name and provider data, under the Inbox Assistant's provider ("MSFT:TDX Rules"), each restriction and action in the
ROP format of MS-OXCDATA 2.12 and MS-OXORULE 2.2.5, and the Inbox Assistant's RES_COMMENT forms as the spec's
Exchange assistants document gives them.
"""

from __future__ import annotations

import struct
from typing import Callable, List, Optional

from . import user32
from .o97corpus import (CONFLICT_CLIENT, CONFLICT_SERVER, CONVERT_NO, CONVERT_YES, DELETE_IT, IDOK, IDYES,
                        PR_SUBJECT, RULES_FILE, RULES_WIZARD, SENT_DIRECTLY, Case, RuleSpec, Value, _control,
                        _window_cases, click, converted, expected, rename, rule_steps, words)
from .o97corpus_bc import AFTER_CREATE_RULE, CREATE_RULE, FINISH, NEXT, messages_shown, rule, ticks

IDNO = 7

# Outlook 97's messages (RULESWIZ.DLL's strings 0xE748, 0xE890 and 0xE88F)
NOT_ENOUGH_SPACE = ("There is not enough space on the Microsoft Exchange Server to store your rules. To store more "
                    "rules, unload the Rules Wizard and delete any inactive rules with the Inbox Assistant.")
FAILED_TO_UPLOAD = ("There is not enough space on the Microsoft Exchange Server to store all of your rules. The rules "
                    "that failed to upload have been deactivated.")
NO_RULES_SELECTED = "There are no rules in your current selection"
# The Inbox Assistant conversion's report of a row it didn't convert
NOT_SUPPORTED = "Inbox Assistant rule #{} failed to import; its type is not supported."
TOO_COMPLEX = "Inbox Assistant rule #{} failed to import; it is too complex."
FORM_CONDITIONS = ("Inbox Assistant rule #{} failed to import; it contains form conditions whose import is not yet "
                   "supported.")

FIRE_DAM = "__%FIRE%DAM__"  # the name RULESWIZ.DLL hides (its string at 0x10072520)
FIRE_DAM_REPORT = "Inbox Assistant rule #{} failed to import due to a limitation of the import process."


# ----- the server ---------------------------------------------------------------------------------------------------

def _server(emu):
    """The Exchange server Outlook talks to, found from the emulator (as o97corpus_bc.deliver finds it)."""
    from . import exchange, rpcrt4

    return next(s for s in rpcrt4._servers(emu).values() if isinstance(s, exchange.ExchangeServer))


def _inbox(server):
    from . import exstore

    return server.store(server.mailboxes[0]).special[exstore.SPECIAL.index("Inbox")]


def full(server) -> None:
    """A server_setup: the server allows Kim's Inbox no more rules than it has (MS-OXORULE 3.2.5.2's limit on a
    folder's rules), so any upload that adds one is refused with ecNotEnoughMemory."""
    from . import exstore

    server.rules_size_limit = exstore.rules_size(_inbox(server).rules)


def room(emu) -> None:
    """A step: the server's limit on the rules lifted (space freed on it), from now on."""
    _server(emu).rules_size_limit = None


def server_rules(provider: str = "RuleOrganizer"):
    """The Inbox's server rules under `provider` (ignoring case), from the emulator's server."""
    def rules(emu):
        from . import exstore

        return [r for r in _inbox(_server(emu)).rules if str(r.get(exstore.PR_RULE_PROVIDER, "")).lower()
                == provider.lower()]
    return rules


def server_has(count: int, provider: str = "RuleOrganizer"):
    """A check: the Inbox has this many server rules under `provider` once the case is done."""
    def check(emu, built) -> List[str]:
        found = server_rules(provider)(emu)
        return [] if len(found) == count else [f"the server has {len(found)} {provider} rules, not {count}"]
    return check


def assistant_states(states: dict):
    """A check: PR_RULE_STATE of the Inbox Assistant rows, by name, once the case is done (0 turned off by the
    conversion, 1 left on)."""
    def check(emu, built) -> List[str]:
        from . import exstore

        found = {r.get(exstore.PR_RULE_NAME): r.get(exstore.PR_RULE_STATE) for r in _inbox(_server(emu)).rules
                 if str(r.get(exstore.PR_RULE_PROVIDER, "")).lower() == "msft:tdx rules"}
        return [] if all(found.get(k) == v for k, v in states.items()) else [f"assistant rows' states {found}"]
    return check


def checks(*each: Callable):
    """A check made of several."""
    def check(emu, built) -> List[str]:
        return [p for c in each for p in c(emu, built)]
    return check


# ----- the rules file as Outlook left it at a moment -----------------------------------------------------------------

def keep_file(key: str):
    """A step: the rules file as it is now, kept in emu.state[key]."""
    def step(emu):
        data = emu.files.get(RULES_FILE.upper())
        emu.state[key] = bytes(data) if data is not None else None
    return step


def _rule_fields(rwz: bytes, name: str):
    """(Enabled, RunError, ServerRule) of the rule named `name` in a 970102 rules file: its Name (a length byte, the
    name, a tab and the template) is followed by these three."""
    text = name.encode("cp1252") + b"\t"
    at = 38
    while True:
        at = rwz.index(text, at)
        length = rwz[at - 1]
        end = at + length
        if rwz[at:end].startswith(text):
            return struct.unpack_from("<III", rwz, end)
        at += 1


def kept_file(key: str, out_of_date: int, name: str, enabled: int, server_rule: int):
    """A check: the file kept at `key` has ServerRulesOutOfDate `out_of_date`, and the rule `name` has Enabled and
    ServerRule as given."""
    def check(emu, built) -> List[str]:
        data = emu.state.get(key)
        if data is None:
            return [f"no rules file at {key}"]
        header = struct.unpack_from("<8I", data, 4)
        enabled_, _error, server = _rule_fields(data, name)
        got = (header[4], enabled_, server)
        return [] if got == (out_of_date, enabled, server_rule) else [
            f"{key}: ServerRulesOutOfDate, Enabled, ServerRule {got}, not {(out_of_date, enabled, server_rule)}"]
    return check


# ----- Inbox Assistant rows -----------------------------------------------------------------------------------------

PR_MESSAGE_CLASS, PR_BODY = 0x001A001E, 0x1000001E
PR_SENDER_NAME, PR_DISPLAY_NAME, PR_MESSAGE_RECIPIENTS = 0x0C1A001E, 0x3001001E, 0x0E12000D
FL_SUBSTRING_IGNORECASE = 0x10001
FL_LOOSE_SUBSTRING = 0x50001  # FL_SUBSTRING | FL_IGNORECASE | FL_LOOSE, the Inbox Assistant's text tests


def _tagged(tag: int, value) -> bytes:
    """A TaggedPropertyValue (MS-OXCDATA 2.11.4)."""
    from . import exstore

    w = exstore.Out()
    w.u32(tag)
    w.value(tag & 0xFFFF, value)
    return bytes(w.data)


def res(spec) -> bytes:
    """A restriction in the ROP format (MS-OXCDATA 2.12, 2-byte counts in a standard rule): ("AND"/"OR", [...]),
    ("NOT", r), ("CONTENT", fuzzy, tag, value), ("PROPERTY", relop, tag, value), ("SUBRESTRICTION", tag, r),
    ("COMMENT", r or None, [(tag, value)...]), ("COMPARE", relop, tag, other tag), ("SIZE", relop, tag, size),
    ("EXIST", tag)."""
    kind = spec[0]
    if kind in ("AND", "OR"):
        return struct.pack("<BH", 0 if kind == "AND" else 1, len(spec[1])) + b"".join(map(res, spec[1]))
    if kind == "NOT":
        return b"\x02" + res(spec[1])
    if kind == "CONTENT":
        return struct.pack("<BII", 3, spec[1], spec[2]) + _tagged(spec[2], spec[3])
    if kind == "PROPERTY":
        return struct.pack("<BBI", 4, spec[1], spec[2]) + _tagged(spec[2], spec[3])
    if kind == "SUBRESTRICTION":
        return struct.pack("<BI", 9, spec[1]) + res(spec[2])
    if kind == "COMMENT":
        inner, values = spec[1], spec[2]
        return (struct.pack("<BB", 10, len(values)) + b"".join(_tagged(t, v) for t, v in values)
                + (b"\x01" + res(inner) if inner is not None else b"\x00"))
    if kind == "COMPARE":
        return struct.pack("<BBII", 5, *spec[1:])
    if kind == "SIZE":
        return struct.pack("<BBII", 7, *spec[1:])
    if kind == "EXIST":
        return struct.pack("<BI", 8, spec[1])
    raise ValueError(kind)


def subject_has(word: str):
    return ("CONTENT", FL_SUBSTRING_IGNORECASE, PR_SUBJECT, word)


def delete_action() -> bytes:
    """A RuleAction (MS-OXORULE 2.2.5) of one OP_DELETE."""
    from . import exstore

    return struct.pack("<H", 1) + struct.pack("<HBII", 9, exstore.OP_DELETE, 0, 0)


def defer_action(data: bytes) -> bytes:
    """A RuleAction of one OP_DEFER_ACTION with this ActionData: the Inbox Assistant's own client actions (an alert
    or a sound) are kept there as text (the spec's Exchange assistants §5)."""
    from . import exstore

    return struct.pack("<H", 1) + struct.pack("<HBII", 9 + len(data), exstore.OP_DEFER_ACTION, 0, 0) + data


def ia_row(name: Optional[str], condition, actions: Optional[bytes] = None, provider: str = "MSFT:TDX Rules",
           state: int = 1) -> dict:
    """An Inbox Assistant row: with `name` (None: no PR_RULE_NAME), the condition (a res() spec) and actions (default
    "delete it"), and provider data, as another client writes one (o97corpus.assistant_rules)."""
    from . import exstore

    raw_condition, raw_actions = res(condition), actions if actions is not None else delete_action()
    try:
        decoded = exstore.read_restriction(exstore.In(raw_condition))
    except Exception:  # a restriction the model doesn't read (an empty comment): kept as the client sent it
        decoded = None
    row = {exstore.PR_RULE_PROVIDER: provider, exstore.PR_RULE_STATE: state, exstore.PR_RULE_LEVEL: 0,
           exstore.PR_RULE_CONDITION: exstore.Encoded(raw_condition, decoded),
           exstore.PR_RULE_ACTIONS: exstore.Encoded(raw_actions, exstore.read_actions(exstore.In(raw_actions))),
           exstore.PR_RULE_PROVIDER_DATA: bytes(8)}
    if name is not None:
        row[exstore.PR_RULE_NAME] = name
    return row


def assistant(*rows: dict, refuse: bool = False):
    """A server_setup: these Inbox Assistant rows in Kim's Inbox, in this order (PR_RULE_SEQUENCE). With `refuse`,
    the server then allows no more rules than these (full)."""
    def setup(server):
        from . import exstore

        made = [{**r, exstore.PR_RULE_SEQUENCE: i} for i, r in enumerate(rows)]
        store = server.store(server.mailboxes[0])
        store.add_rules(_inbox(server), made)
        if refuse:
            full(server)
    return setup


def plain(word: str, name: Optional[str] = None) -> dict:
    """"with <word> in the subject, delete it", named "Delete <word>" (converted() is what Outlook makes of it)."""
    return ia_row(f"Delete {word}" if name is None else name, subject_has(word))


# ----- the cases ----------------------------------------------------------------------------------------------------

BOB = Value([], {"displayNames": ["Bob Jones"]})


def _convert_start() -> List[Callable]:
    return RULES_WIZARD + [click(CONVERT_YES), click(IDOK)]


def _create_rule() -> List[Callable]:
    """Create Rule on mail from Bob Jones: "from Bob Jones" and "delete it", Finish (o97corpus_bc)."""
    return CREATE_RULE + ticks(0xCB) + [NEXT] + ticks(0x12D) + [NEXT, NEXT, FINISH]


def _create_cases() -> List[Case]:
    first = RuleSpec([SENT_DIRECTLY], [DELETE_IT], name="First")
    from_bob = rule([(0xCB, BOB)], [DELETE_IT], name="Bob Jones")
    return [
        Case("CreateRule_Second", "Rules", "a rule made in the Rules Wizard and OK; then Create Rule on mail from Bob "
             "Jones (\"from Bob Jones\", \"delete it\"): the new rule goes at the top of the list, before the one "
             "already there", [],
             start=RULES_WIZARD + rule_steps(first) + [click(IDOK)] + _create_rule() + AFTER_CREATE_RULE,
             expect=[from_bob, expected(first)]),
        Case("CreateRule_ServerFull", "Options", "Create Rule (\"from Bob Jones\", \"delete it\") while the server "
             "refuses the upload: the long \"not enough space\" message, and the file saved with the rule on, "
             "ServerRule 0 and ServerRulesOutOfDate set; then the Rules Wizard and OK, whose upload is refused again: "
             "the rule is turned off, and ServerRulesOutOfDate cleared; the window opened again",
             [], [click(IDOK)] + RULES_WIZARD, start=_create_rule() + [keep_file("created")] + AFTER_CREATE_RULE,
             expect=[{**from_bob, "enabled": False}], own_header={"serverRulesOutOfDate": False}, server_setup=full,
             check=checks(messages_shown(NOT_ENOUGH_SPACE, FAILED_TO_UPLOAD),
                          kept_file("created", 1, "Bob Jones", 1, 0), server_has(0))),
        Case("CreateRule_RefusedThenWindow", "Options", "Create Rule while the server refuses the upload, as "
             "CreateRule_ServerFull; then space is freed on the server and the Rules Wizard opened: no conflict (no "
             "local server rules, an empty server), and the rule is uploaded as the window opens; OK, with nothing "
             "changed, writes no file, so the file still has ServerRulesOutOfDate set",
             [], start=_create_rule() + [keep_file("created"), room] + AFTER_CREATE_RULE, expect=[from_bob],
             own_header={"serverRulesOutOfDate": True}, server_setup=full,
             check=checks(messages_shown(NOT_ENOUGH_SPACE), kept_file("created", 1, "Bob Jones", 1, 0),
                          server_has(1))),
    ]


def _upload_cases() -> List[Case]:
    a = RuleSpec([SENT_DIRECTLY], [DELETE_IT], name="First")

    def upload(name, covers, exceptions=(), conditions=(SENT_DIRECTLY,)):
        return Case(name, "Options", covers, [RuleSpec(list(conditions), [DELETE_IT], list(exceptions), name="Upload")])

    return [
        Case("Upload_ServerFull", "Options", "a rule made and OK while the server refuses the upload: \"There is "
             "not enough space on the Microsoft Exchange Server to store all of your rules. The rules that failed "
             "to upload have been deactivated.\" The rule is saved turned off, with ServerRulesOutOfDate cleared; the "
             "window opened again", [a], [click(IDOK)] + RULES_WIZARD, expect=[{**expected(a), "enabled": False}],
             own_header={"serverRulesOutOfDate": False}, server_setup=full, check=checks(messages_shown(FAILED_TO_UPLOAD), server_has(0))),
        # The rules the read-back cases find on the server
        Case("Upload_TwoExceptions", "Options", "uploaded: sent directly to me, delete it, except if the subject "
             "contains \"report\" or the body contains \"draft\"",
             [RuleSpec([SENT_DIRECTLY], [DELETE_IT], [(0x1F9, words("report")), (0x1FA, words("draft"))],
                       name="Two exceptions")]),
        Case("Upload_ServerAndSent", "Options", "uploaded: a rule for sent messages made first and a rule for "
             "received messages after it, which New puts at the top: the list is a server rule, then a client one",
             [RuleSpec([(0xDE, None)], [(0x13A, None)], event="sent", name="Sent"),
              RuleSpec([SENT_DIRECTLY], [DELETE_IT], name="Received")]),
    ]


def _conflict_cases() -> List[Case]:
    three = [expected(r) for r in reversed(next(c for c in _window_cases() if c.name == "Three").rules)]
    sent_only = rule([(0xDE, None)], [(0x13A, None)], event="sent", name="Element 0x00DE")
    return [
        Case("Server_Conflict_Client_NoLocal", "Options", "the profile's only rule is for sent messages (not a "
             "server rule) and the server has Window_Three's rules: Client, and Yes to \"There are no rules in "
             "your current selection. Do you wish to proceed?\": the upload removes the server's old rules one row at "
             "a time and, with rows moving up as each goes, leaves one of the two (Outlook bugs §14)", [],
             start=RULES_WIZARD + [click(CONFLICT_CLIENT)], expect=[sent_only],
             answers={NO_RULES_SELECTED: IDYES}, starts_with="0x00DE_Sent", server_from="Three",
             check=checks(messages_shown(NO_RULES_SELECTED), server_has(1))),
        Case("Server_Conflict_Server_No", "Options", "the profile's rules (Window_Three's) and an empty server: "
             "Server, then No to \"There are no rules in your current selection\", which brings the question back; "
             "then Client, which uploads them", [], start=RULES_WIZARD + [click(CONFLICT_SERVER),
                                                                         click(CONFLICT_CLIENT)],
             expect=three, answers={NO_RULES_SELECTED: IDNO}, starts_with="Three", server_from="",
             check=checks(messages_shown(NO_RULES_SELECTED), server_has(2))),
        Case("Server_Conflict_Server_AllServer", "Options", "the profile's only rule is a server rule and the server "
             "is empty: Server, and Yes, which removes it, so the window opens with no rules", [],
             start=RULES_WIZARD + [click(CONFLICT_SERVER)], expect=[], answers={NO_RULES_SELECTED: IDYES},
             starts_with="0x00CD", server_from=""),
        Case("Server_Conflict_Server_ClientTail", "Options", "the profile's rules are a server rule and, after it, "
             "a rule for sent messages (Upload_ServerAndSent's), and the server is empty: Server, and Yes, which "
             "removes the server rule and keeps the other", [], start=RULES_WIZARD + [click(CONFLICT_SERVER)],
             expect=[rule([(0xDE, None)], [(0x13A, None)], event="sent", name="Sent")],
             answers={NO_RULES_SELECTED: IDYES}, starts_with="Upload_ServerAndSent", server_from=""),
        Case("Server_Conflict_Server_Embedded", "Options", "the profile's rule (CreateRule_From's, uploaded) and a "
             "server with the 0x0133 case's client-only rule, which Outlook uploaded with the whole rule in its "
             "provider data (version 2): Server, which drops the profile's rule and reads that one back from its "
             "provider data, with its template's name", [], start=RULES_WIZARD + [click(CONFLICT_SERVER)],
             expect=[rule([SENT_DIRECTLY], [(0x133, Value([], {"rawCategories": "Business"}))],
                          name="Element 0x0133")], starts_with=LOCAL, server_from="0x0133"),
    ]


# The profile the read-back cases start in: CreateRule_From's, whose one rule Outlook uploaded. Every case starts at
# the same moment of the harness's clock, so rules saved by two cases would have the same footer Timestamp and the
# same date in their provider data, which Outlook takes as the same rules (Server rules §6); the server's case is
# therefore made the day after CreateRule_From's (o97corpus.LATER_SESSION_US).
LOCAL = "CreateRule_From"


# "Delete it" goes to the server as a move to Deleted Items, and comes back as one (Server rules §5)
TO_DELETED_ITEMS = (0x12C, Value([], {"folderName": "Deleted Items"}))


def _read_back(name: str, source: str, covers: str, conditions=(), exceptions=(), rule_name=None,
               expect=None) -> Case:
    """The profile's rule (CreateRule_From's) and the server `source` left: Server, which drops the profile's rule
    (it was uploaded) and reads the server's rules back, converting each from its restriction and actions: here to
    `conditions` and `exceptions` with "move it to Deleted Items", with no template's name."""
    if expect is None:
        expect = [rule(conditions, [TO_DELETED_ITEMS], exceptions, name=rule_name or f"Element {source}")]
    return Case(name, "Options", f"the server has {covers}, which Outlook uploaded in the {source} case; the "
                "profile has CreateRule_From's rule: Server drops that and reads the server's rule back", [],
                start=RULES_WIZARD + [click(CONFLICT_SERVER)], expect=expect, starts_with=LOCAL, server_from=source)


def _read_back_cases() -> List[Case]:
    def v(**fields):
        return Value([], fields)

    alice = v(displayNames=["Alice Example (E-mail)"])
    return [
        _read_back("ServerReadBack_Importance", "0x00D2", "\"with high importance\"", [(0xD2, v(rawImportance=2))]),
        _read_back("ServerReadBack_FormClass", "0x00E4", "\"uses the Vacation Request form\"",
                   [(0xE4, v(name="Vacation Request", messageClass="IPM.Note.Vacation"))]),
        _read_back("ServerReadBack_OutOfOffice", "0x00DC", "\"which is an Out of Office message\" (a test of the "
                   "message class alone, which isn't read back: no rule is left)", expect=[]),
        _read_back("ServerReadBack_ToMe", "0x00C8", "\"sent directly to me\"", [SENT_DIRECTLY]),
        _read_back("ServerReadBack_Size", "0x00E0", "\"with a size between 10 and 100 KB\"",
                   [(0xE0, v(minimum=10, maximum=100))]),
        _read_back("ServerReadBack_Sensitivity", "0x00D3", "\"with confidential sensitivity\"",
                   [(0xD3, v(rawSensitivity=3))]),
        _read_back("ServerReadBack_SubjectException", "0x01F9", "\"except if the subject contains report\"",
                   [SENT_DIRECTLY], [(0x1F9, v(value="report"))]),
        _read_back("ServerReadBack_TwoExceptions", "Upload_TwoExceptions", "a rule with two exceptions",
                   [SENT_DIRECTLY], [(0x1F9, v(value="report")), (0x1FA, v(value="draft"))],
                   rule_name="Two exceptions"),
        _read_back("ServerReadBack_FromPeople", "0x00CB", "\"from Alice Example\" (a Contacts entry, which comes "
                   "back with her display name only)", [(0xCB, alice)]),
        _read_back("ServerReadBack_SentToPeople", "0x00CC", "\"sent to Alice Example\" (a Contacts entry, which "
                   "comes back with her display name only)", [(0xCC, alice)]),
    ]


def _convert_cases() -> List[Case]:
    from .o97corpus_ui import no_messages

    fifty = [f"word{i}" for i in range(51)]
    alpha = converted("alpha")
    left_out = {"Compare": ("COMPARE", 4, 0x0C1A001E, 0x0042001E), "Size": ("SIZE", 2, PR_SUBJECT, 10),
                "Exist": ("EXIST", PR_SUBJECT)}
    return [
        Case("Convert_LeftOut", "Options", "six Inbox Assistant rules with a RES_COMPAREPROPS (the sender is the one "
             "it was sent for), a RES_SIZE (of the subject) or a RES_EXIST (the subject), each alone and beside a test "
             "of the subject: Yes converts them all with no message and without those tests, so the first three have "
             "no condition", [], start=_convert_start(),
             expect=[{"name": name, "enabled": True, "event": "received", "elements": ["0x012D"]} for name in left_out]
             + [{**alpha, "name": f"{name} and subject"} for name in left_out],
             server_setup=assistant(*[ia_row(name, test) for name, test in left_out.items()], *[
                 ia_row(f"{name} and subject", ("AND", [subject_has("alpha"), test])) for name, test in left_out.items()]),
             check=no_messages, corpus=False),
        Case("Convert_Fifty", "Options", "51 Inbox Assistant rules on the server, converted (Yes): more than one "
             "batch of the rules table's rows", [], start=_convert_start(), expect=[converted(w) for w in fifty],
             server_setup=assistant(*[plain(w) for w in fifty])),
        Case("Convert_LowerCase", "Options", "two Inbox Assistant rules, the first under the provider \"msft:tdx "
             "rules\" (in lower case): Yes converts both, and turns off only the one in the right case", [],
             start=_convert_start(), expect=[converted("gamma"), alpha],
             server_setup=assistant(ia_row("Delete gamma", subject_has("gamma"), provider="msft:tdx rules"),
                                    plain("alpha")),
             check=assistant_states({"Delete gamma": 1, "Delete alpha": 0})),
        Case("Convert_EmptyComment", "Options", "three Inbox Assistant rules, the second's condition a RES_COMMENT "
             "with no properties: Yes converts the first and stops there, with no message", [],
             start=_convert_start(), expect=[alpha],
             server_setup=assistant(plain("alpha"), ia_row("Empty comment", ("COMMENT", subject_has("beta"), [])),
                                    plain("gamma")),
             check=assistant_states({"Delete alpha": 0, "Empty comment": 1, "Delete gamma": 1})),
        Case("Convert_NotSupported", "Options", "two Inbox Assistant rules, the second with two exceptions (two "
             "RES_NOTs): Yes converts the first and reports the second", [], start=_convert_start(), expect=[alpha],
             server_setup=assistant(plain("alpha"), ia_row("Two nots", ("AND", [
                 ("NOT", subject_has("a")), ("NOT", ("CONTENT", FL_SUBSTRING_IGNORECASE, PR_BODY, "b"))]))),
             check=messages_shown(NOT_SUPPORTED.format(2))),
        Case("Convert_TooComplex", "Options", "two Inbox Assistant rules, the second with the Advanced dialog's "
             "forms (a RES_COMMENT of forms): Yes converts the first and reports the second", [],
             start=_convert_start(), expect=[alpha],
             server_setup=assistant(plain("alpha"), ia_row("Forms", ("COMMENT", ("COMMENT", ("OR", [
                 ("CONTENT", 0x40002, PR_MESSAGE_CLASS, "IPM.Note.A")]), [(0x60000003, 3), (0x0001001E, "A")]),
                 [(0x60000003, 2), (0x68010003, 0)]))),
             check=messages_shown(TOO_COMPLEX.format(2))),
        Case("Convert_FormConditions", "Options", "two Inbox Assistant rules, the second a test of the message "
             "class: Yes converts the first and reports the second", [], start=_convert_start(), expect=[alpha],
             server_setup=assistant(plain("alpha"), ia_row("Class", ("PROPERTY", 4, PR_MESSAGE_CLASS,
                                                                       "IPM.Contact"))),
             check=messages_shown(FORM_CONDITIONS.format(2))),
        Case("Convert_PeopleByName", "Options", "two Inbox Assistant rules that test a person by name, as the Inbox "
             "Assistant writes them when it can't read the person's search key: RES_CONTENT on PR_SENDER_NAME "
             "(From) and on a recipient's PR_DISPLAY_NAME (Sent To): Yes converts them to \"from\" and \"sent to\" "
             "with that display name", [], start=_convert_start(),
             expect=[{"name": "From Lee", "enabled": True, "event": "received", "elements": ["0x00CB", "0x012D"],
                      "values": {"0x00CB": {"displayNames": ["Lee Park"]}}},
                     {"name": "To Lee", "enabled": True, "event": "received", "elements": ["0x00CC", "0x012D"],
                      "values": {"0x00CC": {"displayNames": ["Lee Park"]}}}],
             server_setup=assistant(
                 ia_row("From Lee", ("CONTENT", FL_LOOSE_SUBSTRING, PR_SENDER_NAME, "Lee Park")),
                 ia_row("To Lee", ("SUBRESTRICTION", PR_MESSAGE_RECIPIENTS,
                                   ("CONTENT", FL_LOOSE_SUBSTRING, PR_DISPLAY_NAME, "Lee Park"))))),
        Case("Convert_EmptyName", "Options", "an Inbox Assistant rule whose PR_RULE_NAME is empty: Yes converts it, "
             "and names it after its place", [], start=_convert_start(),
             expect=[{**alpha, "name": "Inbox Assistant rule #1"}], server_setup=assistant(plain("alpha", name=""))),
        Case("Convert_FireDam", "Options", f"two Inbox Assistant rules, the second named {FIRE_DAM}: Yes converts the "
             "first; the second is treated as not converted", [], start=_convert_start(), expect=[alpha],
             server_setup=assistant(plain("alpha"), plain("beta", name=FIRE_DAM)),
             check=checks(messages_shown(FIRE_DAM_REPORT.format(2)), assistant_states({"Delete alpha": 0, FIRE_DAM: 0}))),
        Case("Convert_InboxAssistant_AlertSound", "Options", "an Inbox Assistant rule with an alert and a sound "
             "(one OP_DEFER_ACTION): Yes converts it to \"play a sound\" and \"notify me\"", [],
             start=_convert_start(),
             expect=[{"name": "Alert", "enabled": True, "event": "received", "elements": ["0x00CD", "0x0136", "0x0130"],
                      "values": {"0x00CD": {"value": "alpha"}, "0x0136": {"path": "ding.wav"},
                                 "0x0130": {"message": "Hello"}}}],
             server_setup=assistant(ia_row("Alert", subject_has("alpha"), defer_action(b"nT=     8ding.wav;Hello\0")))),
        Case("Convert_InboxAssistant_ServerFull", "Options", "an Inbox Assistant rule converted (Yes) while the "
             "server allows no more rules: the converted rule's upload is refused, and it is saved turned off; the "
             "window opened again", [], [click(IDOK)] + RULES_WIZARD, start=_convert_start(),
             expect=[{**alpha, "enabled": False}], server_setup=assistant(plain("alpha"), refuse=True),
             check=checks(messages_shown(NOT_ENOUGH_SPACE), assistant_states({"Delete alpha": 0}), server_has(0))),
    ]


def keep_choice(emu) -> None:
    """A step: which of the conversion question's Yes and No is chosen, kept in emu.state["convert_choice"]."""
    emu.state["convert_choice"] = [user32.send(emu, _control(emu, ident), 0x00F0) for ident in (CONVERT_YES, CONVERT_NO)]


def choice_was_no(emu, built) -> List[str]:
    return [] if emu.state.get("convert_choice") == [0, 1] else [f"Yes, No checked: {emu.state.get('convert_choice')}"]


def _no_again() -> Case:
    a = RuleSpec([SENT_DIRECTLY], [DELETE_IT], name="First")
    return Case("Convert_InboxAssistant_NoAgain", "Options", "an Inbox Assistant rule on the server: No, and the "
                "window's OK with nothing changed; the Rules Wizard again, which asks again with No chosen: OK, and "
                "a rule made", [a],
                start=RULES_WIZARD + [click(CONVERT_NO), click(IDOK), click(IDOK)] + RULES_WIZARD
                + [keep_choice, click(IDOK)],
                server_setup=assistant(plain("alpha")), check=checks(choice_was_no, assistant_states({"Delete alpha": 1})))


def fire_dam_dropped(emu, built) -> List[str]:
    """A check: the first OK saved the hidden rule, and the last OK's file doesn't have it."""
    first, name = emu.state.get("first_ok") or b"", FIRE_DAM.encode("cp1252")
    problems = [] if name in first else ["the first OK didn't save the hidden rule"]
    return problems + (["the hidden rule is still in the file"] if name in (built.own or b"") else [])


def _name_cases() -> List[Case]:
    first = RuleSpec([SENT_DIRECTLY], [DELETE_IT], name="First")
    hidden = RuleSpec([(0xCD, words("secret"))], [DELETE_IT], name=FIRE_DAM)
    return [
        Case("Name_FireDam", "Rules", f"two rules, the second named {FIRE_DAM}, and OK; the window opened again, "
             "where that rule isn't listed, the other renamed, and OK, which drops it from the file", [first, hidden],
             [click(IDOK), keep_file("first_ok")] + RULES_WIZARD + rename(0, "Renamed"),
             expect=[{**expected(first), "name": "Renamed"}], check=fire_dam_dropped),
    ]


def cases() -> List[Case]:
    return (_create_cases() + _upload_cases() + _conflict_cases() + _read_back_cases()
            + _convert_cases() + [_no_again()] + _name_cases())
