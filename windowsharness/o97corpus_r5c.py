"""Outlook 97 corpus cases from the fifth coverage round, group c (windowsharness.o97corpus): see
out/o97-coverage-round5/targets-c.json for the RULESWIZ.DLL branch sides they aim at, and the long fields of the rules
file that spec/Rules.md marks as inferred.

Part 1: the sides where Outlook 97 ends with an access violation, or that earlier rounds skipped: converting an Inbox
Assistant rule with "Only unread items" (0x00DD) or with an action after OP_DELETE (0x013D), Modify on a rule none of
whose elements has a parameter, and a server upload of an address list whose only entry MAPI's helpers refused. Where
Outlook ends, the case first makes and saves a rule as usual, and its `check` then takes the user's last steps, which
end Outlook: it records the access violation (where, and what it read), the exit code, Windows' error report, the
messages shown, and what was or wasn't saved or uploaded.

Part 2: counts and strings at their widest. CArchive::WriteCount (0x10063C31) writes a count of 0xFFFF or more as
0xFFFF and a DWORD, and ReadCount (0x10063C97) reads either form; the CString writer (0x1006349F) writes a length of
0xFFFE or more as 0xFF, 0xFFFF and a DWORD, and the reader (0x10063620) takes a WORD of 0xFFFE as the Unicode marker.
The cases import files made by hand with such fields (o97corpus_r3c.g0's layout) and record what Export and OK write.
"""

from __future__ import annotations

import struct
from typing import Callable, List, Optional, Sequence, Tuple

from .o97corpus import (DELETE_IT, IDOK, MODIFY, RULES_FILE, RULES_WIZARD, SENT_DIRECTLY, Built, Case, RuleSpec,
                        click, current, expected, import_from, options, press, select_rule)
from .o97corpus import BOB, CONVERT_NO, CONVERT_YES, people
from .o97corpus_run import BUSINESS
from .o97corpus_r3a import A
from .o97corpus_r3c import DELETE_ELEMENT, HAND_MADE, MESSAGES, RECEIVED_EVENT, TO_ME, note_window, put_file
from .o97corpus_ui import _note

PREFERRED_BASE = 0x10000000  # RULESWIZ.DLL's ImageBase: the addresses in this module are the file's
STATUS_ACCESS_VIOLATION = 0xC0000005
SUFFIX = "\tBuild as I go"  # after a rule's name in the file: the wizard's template it was made from


# ----- Outlook ending: the user's last steps, taken in a check -------------------------------------------------------

def _file(emu, path: Optional[str] = None) -> Optional[bytes]:
    """The bytes of the file at `path` (None: Outlook's own rules file, in the corpus being made)."""
    data = emu.files.get((path or current().rules_file).upper())
    return bytes(data) if data is not None else None


def ends_outlook(name: str, steps: Sequence[Callable], fault: int, read: Optional[int], more: Optional[Callable] = None,
                 then: Sequence[tuple] = (), module: str = "RULESWIZ.DLL", preferred: int = PREFERRED_BASE):
    """A check, and the user's last steps: `steps` in Outlook, which end it. Outlook must end with
    STATUS_ACCESS_VIOLATION from a read of `read` (None: any address) by the instruction at `fault` (the file's
    address) of `module`, whose ImageBase is `preferred`,
    which no handler of Outlook's catches: Windows' UnhandledExceptionFilter is asked, and its error report is left on.
    `then` are the events that follow while Windows unwinds the stack before it ends the process (another access
    violation, say), as emu.events records them. The rules file must be as the case left it.
    `more(emu, built, seen)` adds its own problems (what the server holds, say). What was seen goes to the notes
    (O97CORPUS_NOTES)."""
    def check(emu, built: Built) -> List[str]:
        from . import outlook97

        if built.errors:  # the case's own steps went wrong: nothing to end
            return []
        before, events, messages = _file(emu), len(emu.events), len(emu.messages)
        left = outlook97.drive(emu, list(steps))
        stopped = outlook97.resume(emu)
        base = emu.module_named(module).base
        at = fault - preferred + base
        seen = {"stopped": stopped.kind, "exit_code": getattr(emu, "exit_code", None),
                "events": [e for e in emu.events[events:] if e[0] in ("AccessViolation", "UnhandledExceptionFilter",
                                                                       "ApplicationErrorBox")],
                "messages": list(emu.messages[messages:]), "steps_left": len(left),
                "rules_file_kept": _file(emu) == before, "base": base}
        problems = []
        if stopped.kind != "exit":
            problems.append(f"Outlook didn't end: {stopped}")
        if seen["exit_code"] != STATUS_ACCESS_VIOLATION:
            problems.append(f"exit code {seen['exit_code']!r}, not STATUS_ACCESS_VIOLATION")
        address = read
        if address is None and seen["events"] and seen["events"][0][:2] == ("AccessViolation", at):
            address = seen["events"][0][2]
        wanted = [("AccessViolation", at, address, 0), ("UnhandledExceptionFilter", STATUS_ACCESS_VIOLATION, at),
                  ("ApplicationErrorBox", STATUS_ACCESS_VIOLATION, at)]
        wanted += list(then)
        if seen["events"] != wanted:
            problems.append(f"events {seen['events']}, not {wanted}")
        if not seen["rules_file_kept"]:
            problems.append("the rules file changed")
        if more is not None:
            problems += more(emu, built, seen)
        _note(name, **seen)
        print(f"NOTE {name}: {seen}", flush=True)
        return problems
    return check


# ----- converting Inbox Assistant rules (0x10028D3A f, 0x100298DD j) -------------------------------------------------

# The Inbox Assistant's Edit Rule dialog (EMSUIX32 template 201) and its Advanced dialog
def mark_as_read() -> bytes:
    """A RuleAction (MS-OXORULE 2.2.5) of one OP_MARK_AS_READ (0x0B), which has no ActionData."""
    from . import exstore

    return struct.pack("<H", 1) + struct.pack("<HBII", 9, exstore.OP_MARK_AS_READ, 0, 0)


def assistant_left(states: dict, ruleorganizer: int):
    """A `more` for ends_outlook: the Inbox Assistant rows' PR_RULE_STATE by name, and the number of RuleOrganizer
    rules (Outlook 97's own, uploaded by the case's OK before the conversion), as the server holds them after."""
    def more(emu, built, seen) -> List[str]:
        from . import exstore
        from .o97corpus_srv import _inbox, _server

        rows = _inbox(_server(emu)).rules
        found = {r.get(exstore.PR_RULE_NAME): r.get(exstore.PR_RULE_STATE) for r in rows
                 if str(r.get(exstore.PR_RULE_PROVIDER, "")).lower() == "msft:tdx rules"}
        own = [r for r in rows if r.get(exstore.PR_RULE_PROVIDER) == "RuleOrganizer"]
        seen.update(assistant_states=found, ruleorganizer_rules=len(own))
        problems = [] if found == states else [f"the assistant rows' states are {found}, not {states}"]
        if len(own) != ruleorganizer:
            problems.append(f"the server has {len(own)} RuleOrganizer rules, not {ruleorganizer}")
        return problems
    return more


# Tools > Rules Wizard..., and Yes (or No) to "Would you like to convert these to Rules Wizard rules?", then OK
CONVERT_AGAIN = RULES_WIZARD + [click(CONVERT_YES), click(IDOK)]
NOT_NOW = RULES_WIZARD + [click(CONVERT_NO), click(IDOK)]
CONVERTER_FAULT = 0x1003B7CB  # reading a missing element definition (Outlook bugs §1)


def _convert_cases() -> List[Case]:
    from .o97corpus_r3b import advanced, row, rows
    from .o97corpus_srv import assistant, ia_row, plain, subject_has

    PR_MESSAGE_FLAGS = 0x0E070003

    name = "R5C_Convert_UnreadOnly_Ends"
    marked = "R5C_Convert_MarkAsRead_Ends"
    return [
        Case(name, "Options", "an Inbox Assistant row as another client writes it: the Advanced dialog's "
             "\"Only unread items\" (its RES_COMMENT around RES_BITMASK BMR_EQZ of MSGFLAG_READ on PR_MESSAGE_FLAGS, "
             "as EMSUIX32's own builder makes it, tests/test_emsuix.py) and Delete, made as round 3's rows are; "
             "with the Rules Wizard, No to converting it and rule A made and saved; then the "
             "Rules Wizard again and Yes: the RES_BITMASK of MSGFLAG_READ becomes 0x00DD, which isn't in Outlook "
             "97's table, and Outlook ends with an access violation; nothing is saved, and the rule stays on",
             [A], start=NOT_NOW,
             server_setup=rows(row("Unread only", advanced(("BITMASK", 0, PR_MESSAGE_FLAGS, 0x1)))),
             check=ends_outlook(name, CONVERT_AGAIN, CONVERTER_FAULT, 0x10,
                                more=assistant_left({"Unread only": 1}, 1))),
        Case(marked, "Options", "two Inbox Assistant rows on the server as another client writes them: \"with alpha "
             "in the subject, delete it\", then \"with beta in the subject\" and OP_MARK_AS_READ; No to converting "
             "them, rule A made and saved; then the Rules Wizard again and Yes: the second rule's action becomes "
             "0x013D and Outlook ends with an access violation before saving; the first rule has been turned off",
             [A], start=NOT_NOW,
             server_setup=assistant(plain("alpha"), ia_row("Mark beta read", subject_has("beta"), mark_as_read())),
             check=ends_outlook(marked, CONVERT_AGAIN, CONVERTER_FAULT, 0x10,
                                more=assistant_left({"Delete alpha": 0, "Mark beta read": 1}, 1))),
    ]


# ----- Modify on a rule with no parameter (0x1003F6CC f) ---------------------------------------------------------------

def _no_parameter_cases() -> List[Case]:
    name = "R5C_Import_NoParameters_Modify_Ends"
    made = put_file(HAND_MADE, g0([("No parameters" + SUFFIX, [TO_ME, DELETE_ELEMENT])]))
    return [
        Case(name, "Options", "rule A made and saved; the Rules Wizard again, Import Rules from a file made by hand "
             "whose rule is \"sent directly to me\" and \"delete it\" alone (no event 0x0190 or item type 0x0064, "
             "so no element has a parameter), and Modify on it: the wizard starts at its last page, whose "
             "PSN_SETACTIVE asks the sheet for its Finish button (0x4000) before the sheet's OnInitDialog has made "
             "it, and Outlook ends with an access violation. As Windows unwinds the stack before ending Outlook, "
             "the wizard's destructor (0x10038ED6) calls the virtual destructor of the object at its +0x9F4, whose "
             "vtable slot +4 here holds 0; the second access violation, at address 0, goes to Windows' filter "
             "again. Whether +0x9F4 holds the same value on Windows has not been checked",
             [A], check=ends_outlook(name, RULES_WIZARD + [made] + import_from(HAND_MADE) + [note_window(name)]
                                     + press(1, MODIFY), 0x1001B3BA, 0x1C,
                                     then=[("AccessViolation", 0, 0, 0),
                                           ("UnhandledExceptionFilter", STATUS_ACCESS_VIOLATION, 0),
                                           ("ApplicationErrorBox", STATUS_ACCESS_VIOLATION, 0)])),
    ]


# ----- an address list whose only entry MAPI's helpers refused (0x10044E35 f) ---------------------------------------

PR_RECIPIENT_TYPE = 0x0C150003
MAPI_TO = 1


def refused_address_list() -> bytes:
    """An AddressParameter (spec Parameters/AddressParameter.md) with one entry, whose one property is
    PR_RECIPIENT_TYPE (MAPI_TO) with the type PT_UNSPECIFIED (0x0000), a type MAPI's helpers refuse
    (OutlookBugs §17): Outlook 97 loads it with no message and keeps the entry with no property array. MatchAny 1, as
    Outlook 97 writes it for a condition, and IsCc 0."""
    value = struct.pack("<IIII", PR_RECIPIENT_TYPE & 0xFFFF0000, 0, MAPI_TO, 0)  # SPropValue: tag, pad, value
    return struct.pack("<II", 0, 1) + struct.pack("<III", 0, 1, len(value)) + value + struct.pack("<II", 1, 0)


REFUSED = "C:\\REFUSED.RWZ"
NO_ROOM = ("There is not enough space on the Microsoft Exchange Server to store all of your rules. The rules "
           "that failed to upload have been deactivated.")
BOB_TO_BOB = RuleSpec([(0xCB, people(BOB)), (0xCC, people(BOB))], [BUSINESS], name="Bob to Bob")
REFUSED_RULE = ("Sent to nobody" + SUFFIX, [RECEIVED_EVENT, MESSAGES, (0x00CC, None), DELETE_ELEMENT])


def note_server_rules(name: str):
    """A step that records the RuleOrganizer rules the server holds (their names, states, conditions and actions)
    and the messages shown, for the write-up."""
    def step(emu):
        from . import exstore
        from .o97corpus_srv import _inbox, _server

        rows = [{"name": r.get(exstore.PR_RULE_NAME), "state": r.get(exstore.PR_RULE_STATE),
                 "condition": getattr(r.get(exstore.PR_RULE_CONDITION), "decoded", None),
                 "condition_raw": bytes(getattr(r.get(exstore.PR_RULE_CONDITION), "raw", b"") or b"").hex(),
                 "actions": getattr(r.get(exstore.PR_RULE_ACTIONS), "decoded", None)}
                for r in _inbox(_server(emu)).rules if r.get(exstore.PR_RULE_PROVIDER) == "RuleOrganizer"]
        emu.state[f"r5c {name}"] = rows
        _note(name, server_rules=rows, messages=list(emu.messages))
        print(f"NOTE {name}: server rules {rows}; messages {emu.messages}", flush=True)
    return step


def uploads_refused(name: str):
    """A check, and the user's last steps: the Rules Wizard again, Import Rules from REFUSED (a plain rule, then one
    "sent to" an address list whose only entry Outlook 97 keeps with no property array, OutlookBugs §17), and the
    window's OK. The upload sends rule A and the plain rule, but not the third: the server has no room for it, so
    Outlook says so and turns it off. Then the save copies the entry and writes a size (0x10004800) and block that
    were never set: the memory file grows to that size, and copying that many bytes from the stack runs off its end
    at 0x1006539C, which nothing catches. The rules file is left as it was. (Where 256 MB can't be had, MFC throws
    CMemoryException instead, which OK catches and reports as "Out of memory.", and Outlook goes on.)"""
    def more(emu, built: Built, seen: dict) -> List[str]:
        note_server_rules(name)(emu)
        problems = []
        if seen["messages"] != [NO_ROOM]:
            problems.append(f"messages {seen['messages']}")
        held = [(r["name"], r["state"]) for r in emu.state.get(f"r5c {name}", [])]
        if held != [("First", 0x11), ("Plain", 0x11)]:
            problems.append(f"the server holds {held}")
        return problems

    steps = (RULES_WIZARD + [put_file(REFUSED, g0([("Plain" + SUFFIX, PLAIN), refused_rule()]))]
             + import_from(REFUSED) + [click(IDOK)])
    return ends_outlook(name, steps, 0x1006539C, None, more)


def empty_entry_first(export: bytes) -> bytes:
    """Outlook's export with an ADRENTRY with no properties (Reserved1 0, cValues 0, BlockSize 0) put before the one
    entry of its "sent to" (0x00CC) address list, whose NumberOfEntries becomes 2."""
    head = struct.pack("<IIII", 0x00CC, 1, 0, 1)  # the element ID, a parameter, Reserved, NumberOfEntries
    if export.count(head) != 1:
        raise ValueError("the export has no single \"sent to\" list of one entry")
    return export.replace(head, struct.pack("<IIII", 0x00CC, 1, 0, 2) + struct.pack("<III", 0, 0, 0))


def uploads_empty_entry(name: str):
    """A check, and the user's last steps: the Rules Wizard again, Import Rules from Outlook's own export of the
    case's rule with an empty entry put first in its "sent to" list (empty_entry_first), and the window's OK, which
    uploads the rules and saves the rules file. Outlook goes on with no message, keeps the empty entry in its own
    copy, and uploads both rules with the same restriction: the restriction of a list with one entry that has
    properties is built from that entry alone (0x10044DEC), skipping the empty one."""
    def check(emu, built: Built) -> List[str]:
        from . import outlook97
        from .o97corpus import IDOK

        if built.errors:
            return []
        before, shown, events = _file(emu), len(emu.messages), len(emu.events)
        steps = (RULES_WIZARD + [put_file(REFUSED, empty_entry_first(built.export))] + import_from(REFUSED)
                 + [click(IDOK), note_server_rules(name)])
        left = outlook97.drive(emu, steps)
        stopped = outlook97.resume(emu)
        seen = {"stopped": str(stopped), "exit_code": getattr(emu, "exit_code", None), "steps_left": len(left),
                "events": [e for e in emu.events[events:] if e[0] in ("AccessViolation", "UnhandledExceptionFilter",
                                                                       "ApplicationErrorBox", "CppException")],
                "messages": list(emu.messages[shown:]), "rules_file_kept": _file(emu) == before,
                "ruleswiz_base": emu.module_named("RULESWIZ.DLL").base}
        own = _file(emu) or b""
        seen["own_has_empty_entry"] = (struct.pack("<IIII", 0x00CC, 1, 0, 2) + struct.pack("<III", 0, 0, 0)) in own
        seen["own_rule_count"] = struct.unpack_from("<H", own, 4)[0] if len(own) > 6 else None
        seen["own_len"] = len(own)
        rows = emu.state.get(f"r5c {name}", [])
        seen["server_rows"] = [(r["name"], r["state"]) for r in rows]
        print(f"NOTE {name}: {seen}", flush=True)
        _note(name, **seen)
        problems = []
        if not seen["stopped"].startswith("idle") or seen["steps_left"] or seen["events"] or seen["messages"]:
            problems.append(f"Outlook didn't go on quietly: {seen['stopped']}, {seen['events']}, {seen['messages']}")
        if not seen["own_has_empty_entry"]:
            problems.append("Outlook's own copy lost the empty entry")
        if seen["server_rows"] != [("Bob to Bob", 1), ("Bob to Bob", 1)]:
            problems.append(f"the server holds {seen['server_rows']}")
        elif len({r["condition_raw"] for r in rows}) != 1:
            problems.append("the two uploaded rules' restrictions differ")
        return problems
    return check


def refused_rule():
    name, elements = REFUSED_RULE
    return name, [(e, refused_address_list()) if e == 0x00CC else (e, p) for e, p in elements]


def _refused_entry_cases() -> List[Case]:

    upload = "R5C_Upload_RefusedEntry_Ends"
    shown = "R5C_Import_RefusedEntry_Describe_Ends"
    empty = "R5C_Upload_EmptyFirstEntry"
    return [
        Case(empty, "Options", "\"from Bob Jones and sent to Bob Jones, assign it to the Business category\" made "
             "and saved; the Rules Wizard again, Import Rules from Outlook's own export with an address entry that "
             "has no properties (cValues 0) put before Bob in \"sent to\", and the window's OK: both rules are "
             "uploaded with the same restriction, built from Bob's entry alone, and Outlook's own copy keeps the "
             "empty entry", [BOB_TO_BOB], check=uploads_empty_entry(empty)),
        Case(upload, "Options", "rule A made and saved; the Rules Wizard again, Import Rules from a file made by hand "
             "whose first rule is plain (so Import doesn't describe the second) and whose second is \"sent to\" an "
             "address list with one entry, whose only property has a type MAPI's helpers refuse (OutlookBugs §17), "
             "and \"delete it\"; the window's OK: the first two rules are uploaded, the third doesn't fit on the "
             "server and is turned off, then the save copies 256 MB from the stack for the entry and Outlook ends "
             "with an access violation; the rules file is left as it was", [A],
             check=uploads_refused(upload)),
        Case(shown, "Options", "rule A made and saved; the Rules Wizard again, Import Rules from the same file, and "
             "its rule clicked in the window's list: describing \"sent to\" reads the entry's display name from its "
             "missing property array, and Outlook ends with an access violation",
             [A], check=ends_outlook(shown, RULES_WIZARD + [put_file(REFUSED, g0([refused_rule()]))]
                                     + import_from(REFUSED) + [select_rule(1)], 0x10010C59, 0)),
    ]


# ----- rules files made by hand: counts and strings in their wide forms ----------------------------------------------

def count(n: int, wide: bool = False) -> bytes:
    """A count as CArchive::WriteCount writes it (spec Rules §2.1): a WORD below 0xFFFF, else 0xFFFF and a DWORD.
    With `wide`, the 6-byte form for any count."""
    return struct.pack("<H", n) if n < 0xFFFF and not wide else struct.pack("<HI", 0xFFFF, n)


def archive_string(text: str, form: Optional[str] = None) -> bytes:
    """A CArchive string (spec Rules §2.2) of ANSI bytes: by default as the writer at 0x1006349F makes it (a byte
    below 0xFF, 0xFF and a WORD below 0xFFFE, else 0xFF, 0xFFFF and a DWORD); `form` "word" or "dword" forces one."""
    data = text.encode("cp1252")
    n = len(data)
    if form is None:
        form = "byte" if n < 0xFF else "word" if n < 0xFFFE else "dword"
    if form == "byte":
        return bytes([n]) + data
    if form == "word":
        return b"\xff" + struct.pack("<H", n) + data
    return b"\xff\xff\xff" + struct.pack("<I", n) + data


# One DocumentProperty record (spec Parameters/FormParameter.md) as Outlook 97 exports it for "Author contains Kim"
# (the first record in the corpus's Outlook97_Conditions_0x00DF.rwz): Field "Author", PropTag 0x800F001E, StringMatch 0, "Kim", the
# number, yes/no and date fields as the dialog leaves them, Unknown1 1, and MatchIfMissing 1.
AUTHOR_HAS_KIM = bytes.fromhex("06417574686f721e000f8000000000034b696d0000000000000000000000"
                               "0000000000010000000000000000000000a5443903201fe14001000000")


def properties_parameter(n: int, wide: bool = False) -> bytes:
    """A FormParameter (0x00DF's) with no forms, `n` copies of AUTHOR_HAS_KIM written with count(), and no message
    classes."""
    return struct.pack("<I", 0) + archive_string("") + count(n, wide) + AUTHOR_HAS_KIM * n + struct.pack("<I", 0)


Element = Tuple[int, Optional[bytes]]


def g0(rules: Sequence[Tuple[object, Sequence[Element]]], wide_counts: bool = False) -> bytes:
    """An Outlook 97 export (G0, spec §3.1), as o97corpus_r3c.g0 makes it, with the rule count and each rule's
    element count written by count(): a name given as bytes is the CArchive string as it is."""
    out = count(len(rules), wide_counts)
    first = True
    for name, elements in rules:
        out += (name if isinstance(name, bytes) else archive_string(name)) + struct.pack("<III", 1, 0, 0)
        out += count(len(elements), wide_counts)
        for ident, parameter in elements:
            out += (b"\xff\xff" + struct.pack("<HH", 0, 12) + b"CRuleElement") if first else b"\x01\x80"
            first = False
            out += struct.pack("<II", ident, 0 if parameter is None else 1) + (parameter or b"")
    return out


def string_forms(export: Optional[bytes]) -> List[Tuple[str, int]]:
    """The form (byte, word or dword) and length of each rule name made only of Ns and the suffix in a rules file:
    found by their first N."""
    found, data, at = [], export or b"", 0
    while True:
        at = data.find(b"NNNN", at)
        if at < 0:
            return found
        if at >= 7 and data[at - 7:at - 4] == b"\xff\xff\xff":
            found.append(("dword", struct.unpack_from("<I", data, at - 4)[0]))
        elif at >= 3 and data[at - 3] == 0xFF:
            found.append(("word", struct.unpack_from("<H", data, at - 2)[0]))
        else:
            found.append(("byte", data[at - 1]))
        at = data.index(b"\t", at)


PLAIN = [RECEIVED_EVENT, MESSAGES, TO_ME, DELETE_ELEMENT]  # "sent directly to me", "delete it"


def name_forms(name: str, wanted: List[Tuple[str, int]], export_only: bool = False):
    """A check: the rule names in the export (and in Outlook's own copy) are in these CArchive forms and lengths."""
    def check(emu, built: Built) -> List[str]:
        got = {"export": string_forms(built.export)}
        if not export_only:
            got["own"] = string_forms(built.own)
        _note(name, forms=got, messages=built.messages)
        print(f"NOTE {name}: {got}", flush=True)
        return [f"{which} names are {forms}, not {wanted}" for which, forms in got.items() if forms != wanted]
    return check


def _long_string_cases() -> List[Case]:
    lengths = [0xFFFD, 0xFFFE, 0xFFFF]  # whole strings: the Ns and the suffix
    names = ["N" * (n - len(SUFFIX)) for n in lengths]
    data = g0([(archive_string(n + SUFFIX, "dword"), PLAIN) for n in names])
    name = "R5C_Import_LongNames"
    return [
        Case(name, "Options", "Import Rules from a file made by hand of three rules \"sent directly to me, delete "
             "it\" whose names (with the tab and template) are 65,533, 65,534 and 65,535 characters, each written "
             "with a DWORD length (0xFF, 0xFFFF, then the DWORD): Export and OK write the first with 0xFF and a "
             "WORD, and the other two with the DWORD form, which the CString writer (0x1006349F) uses from 0xFFFE. "
             "Update server is set to Manually before OK: names this long don't fit in the server's space for rules",
             [], [put_file(HAND_MADE, data), *import_from(HAND_MADE)], options=options(update="manually"),
             expect=[expected(RuleSpec([SENT_DIRECTLY], [DELETE_IT], name=n)) for n in names],
             check=name_forms(name, [("word", 0xFFFD), ("dword", 0xFFFE), ("dword", 0xFFFF)])),
    ]


def counts_are_short(name: str):
    """A check: the export and Outlook's own copy write the rule count and each rule's element count as WORDs."""
    def check(emu, built: Built) -> List[str]:
        got = {}
        for which, data in (("export", built.export), ("own", built.own)):
            data = data or b""
            start = 0 if which == "export" else data.find(struct.pack("<H", 2), 0, 0x40)
            got[which] = data[start:start + 2].hex() if start >= 0 else None
        _note(name, counts=got)
        print(f"NOTE {name}: {got}", flush=True)
        return [] if got.get("export") == "0200" else [f"the counts were written as {got}"]
    return check


def _wide_count_cases() -> List[Case]:
    names = ["Wide one", "Wide two"]
    data = g0([(n + SUFFIX, PLAIN) for n in names], wide_counts=True)
    name = "R5C_Import_WideCounts"
    return [
        Case(name, "Options", "Import Rules from a file made by hand of two rules \"sent directly to me, delete it\" "
             "whose rule count and element counts are all written in WriteCount's 6-byte form (0xFFFF, then a "
             "DWORD), though they are small: ReadCount (0x10063C97) takes them, and Export and OK write them back as "
             "WORDs", [], [put_file(HAND_MADE, data), *import_from(HAND_MADE)],
             expect=[expected(RuleSpec([SENT_DIRECTLY], [DELETE_IT], name=n)) for n in names],
             check=counts_are_short(name)),
    ]


def property_counts(name: str, data: bytes, counts: Sequence[int]):
    """A check: Export writes the imported file back byte for byte, so each rule's NumberOfProperties is written as
    count() writes it (a WORD below 0xFFFF, else 0xFFFF and a DWORD), and Outlook's own copy holds the same counts."""
    def check(emu, built: Built) -> List[str]:
        own = built.own or b""
        forms = {n: (count(n) + AUTHOR_HAS_KIM) in own for n in counts}
        seen = {"export_same": built.export == data, "export_len": len(built.export or b""), "own_counts": forms}
        _note(name, **seen)
        print(f"NOTE {name}: {seen}", flush=True)
        problems = [] if seen["export_same"] else ["the export isn't the imported file"]
        problems += [f"Outlook's own copy doesn't write {n} as count() does" for n, ok in forms.items() if not ok]
        return problems
    return check


def _property_count_cases() -> List[Case]:
    counts = [0xFFFE, 0xFFFF]
    rules = [(f"Props {n}" + SUFFIX, [RECEIVED_EVENT, MESSAGES, (0x00DF, properties_parameter(n)), DELETE_ELEMENT])
             for n in counts]
    data = g0(rules)
    name = "R5C_Import_PropertyCounts"
    return [
        Case(name, "Options", "Import Rules from a file made by hand of two rules \"with selected properties of "
             "documents or forms, delete it\", whose 0x00DF parameters hold 65,534 and 65,535 copies of \"Author "
             "contains Kim\": the first count is written as a WORD (0xFFFE) and the second in WriteCount's 6-byte form "
             "(0xFFFF, then 65,535 as a DWORD). Export writes the file back byte for byte, and OK writes the same "
             "counts in Outlook's own copy. Update server is set to Manually: rules this big don't fit on the server",
             [], [put_file(HAND_MADE, data), *import_from(HAND_MADE)], options=options(update="manually"),
             expect=None, check=property_counts(name, data, counts), corpus=False),
    ]


def cases() -> List[Case]:
    return (_convert_cases() + _no_parameter_cases() + _refused_entry_cases() + _long_string_cases()
            + _wide_count_cases() + _property_count_cases())
