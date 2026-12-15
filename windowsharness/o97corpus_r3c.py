"""Outlook 97 corpus cases from the third coverage round, group c (windowsharness.o97corpus): see
out/o97-coverage-round3/targets-c.json for the RULESWIZ.DLL branch sides they aim at (the message wrapper, the code
that runs client rules, the wizard's Finish and its set-up, the rule descriptions, Import and the rules file's
reading).

Each case is a user's steps in Outlook 97's own windows, as o97corpus's cases are; see that module for the world the
cases run in and how they are written out. Some cases import a rules file made by hand (`g0`), in Outlook 97's own
export layout (spec/Rules.md §3.1, G0: a count, then each rule), with content Outlook 97 never writes but loads: a
rule with no event element, an event of 0, an element with no parameter, an element ID Outlook 97 doesn't know. Where
a case saves no rules file of its own (it changes no bytes), its `check` says what Outlook did.
"""

from __future__ import annotations

import struct
from dataclasses import replace
from typing import Callable, List, Optional, Sequence, Tuple

from . import user32
from .o97corpus import (DELETE, DELETE_IT, DOWN, ENTER, ESC, EXPORT_RULES, IDCANCEL, IDOK, MAILBOX_PATH, MODIFY,
                        OPTIONS, RULE_LIST, RULES_FILE, RULES_WIZARD, SENT_DIRECTLY, TAB, WINDOW_DESCRIPTION, Built,
                        Case, RuleSpec, _control, categories, click, click_text, describe_rules, expected, folder,
                        import_from, keys, message, press, replace_text, select_rule, toggle, words)
from .o97corpus_bc import (EVENT_CHANGE, EVERY_MESSAGE, FINISH, IDNO, NEXT, NO_ACTION, NOT_SET, messages_shown, named,
                           new, rule, ticks)
from .o97corpus_file import IMPROPER
from .o97corpus_ui import A, _note, no_messages, note_controls, shows
from .ruleswiz import DESCRIPTION

IDYES = 6
LEFT, UP, RIGHT = 0x25, 0x26, 0x27


def every(*checks: Callable):
    return lambda emu, built: [p for c in checks for p in c(emu, built)]


def note_window(case: str):
    """A step: Outlook's description of each rule in the Rules Wizard window now, and the messages it has shown,
    kept for the write-up (O97CORPUS_NOTES)."""
    def step(emu):
        describe_rules(emu)
        _note(case, descriptions=emu.state.get("descriptions"), messages=list(emu.messages))
    return step


def note_messages(case: str):
    """A check that keeps the messages Outlook showed and the window's descriptions for the write-up."""
    def check(emu, built: Built) -> List[str]:
        _note(case, messages=built.messages, descriptions=built.descriptions)
        return []
    return check


def note_rows(case: str, title: str):
    """A check that keeps the rows the result window `title` had when they were remembered (o97corpus_run.remember)."""
    def check(emu, built: Built) -> List[str]:
        _note(case, rows=emu.state.get("result_windows", {}).get(title), messages=built.messages)
        return []
    return check


# ----- rules files made by hand ------------------------------------------------------------------------------------

EVENT, ITEM_TYPE = 0x0190, 0x0064
RECEIVED, SENT = 1, 4  # the event parameter's flags (EventParameter)
MESSAGE = 1  # the item type parameter's "message"


def _string(text: str) -> bytes:
    """A CArchive string (spec §2.2): a length byte, or 0xFF and a WORD, then the ANSI bytes."""
    data = text.encode("cp1252")
    return (bytes([len(data)]) if len(data) < 0xFF else b"\xff" + struct.pack("<H", len(data))) + data


def flags_parameter(flags: int) -> bytes:
    """The parameter of the event (0x0190) and the item type (0x0064): a reserved DWORD (0) and the flags."""
    return struct.pack("<II", 0, flags)


Element = Tuple[int, Optional[bytes]]  # an element ID and its parameter's bytes, or None for none (count 0)


def g0(rules: Sequence[Tuple[object, Sequence[Element]]]) -> bytes:
    """An Outlook 97 export (G0, spec §3.1): the rule count, then each rule's name, Enabled 1, RunError 0 and
    ServerRule 0, its element count and its elements, each with its MFC object tag (the class descriptor for
    CRuleElement before the stream's first element, 0x8001 after it), its ID, its parameter count (1 if it has a
    parameter, else 0) and its parameter. A name given as bytes is the CArchive string as it is."""
    out = struct.pack("<H", len(rules))
    first = True
    for name, elements in rules:
        out += (name if isinstance(name, bytes) else _string(name)) + struct.pack("<IIIH", 1, 0, 0, len(elements))
        for ident, parameter in elements:
            out += (b"\xff\xff" + struct.pack("<HH", 0, 12) + b"CRuleElement") if first else b"\x01\x80"
            first = False
            out += struct.pack("<II", ident, 0 if parameter is None else 1) + (parameter or b"")
    return out


def names_exported(*names: str):
    """A check: the export holds each rule name as a plain ANSI CArchive string (a length byte and the bytes)."""
    def check(emu, built: Built) -> List[str]:
        export = built.export or b""
        return [f"the export lacks {n!r} as an ANSI string" for n in names
                if _string(n + "\tBuild as I go") not in export]
    return check


def put_file(path: str, data: bytes):
    """A step: the file `path` with these bytes on the disk, as a user copies one there."""
    def step(emu):
        emu.files[path.upper()] = bytearray(data)
    return step


HAND_MADE = "C:\\HANDMADE.RWZ"
RECEIVED_EVENT = (EVENT, flags_parameter(RECEIVED))
MESSAGES = (ITEM_TYPE, flags_parameter(MESSAGE))
TO_ME, DELETE_ELEMENT = (0x00C8, None), (0x012D, None)


def imported(elements: Sequence[Element], name: str = "Made by hand\tBuild as I go") -> List[Callable]:
    """Window steps: a file made by hand with one rule of these elements imported."""
    return [put_file(HAND_MADE, g0([(name, elements)]))] + import_from(HAND_MADE)


# ----- the wizard's Finish (0x100372xx: the conditions, actions and exceptions pages' PSN_WIZFINISH) -------------

def _finish_cases() -> List[Case]:
    from .o97corpus import _rule_cases

    every_message = next(c for c in _rule_cases() if c.name == "NoCondition").rules[0]
    plain = rule([SENT_DIRECTLY], [DELETE_IT], name="sent directly to me")
    return [
        Case("Finish_Conditions_NoAction_No", "Rules", "a condition ticked and Finish on the conditions page: No to "
             "\"This rule does not specify an action to be taken. Continue anyway?\" keeps the wizard on the page; "
             "Next, \"delete it\" and Finish",
             [RuleSpec(steps=new() + [NEXT] + ticks(0xC8) + [FINISH, NEXT] + ticks(0x12D) + [FINISH])],
             expect=[plain], answers={NO_ACTION: IDNO}, check=messages_shown(NO_ACTION)),
        Case("Modify_NoCondition_Finish", "Window", "Modify on a rule with no condition (NoCondition's) and Finish at "
             "on the conditions page: \"This rule will be applied to every message. Is this correct?\" (Yes)",
             [every_message], press(0, MODIFY) + [NEXT, note_controls("Modify_NoCondition_Finish"), FINISH],
             check=every(note_messages("Modify_NoCondition_Finish"),
                         messages_shown(EVERY_MESSAGE, EVERY_MESSAGE))),
        Case("Import_NoItemType_Finish", "Options", "a rule made by hand with the event and \"delete it\" only (no item "
             "type 0x0064 and no condition), imported after First; Modify on it, Next and Finish on the conditions "
             "page: \"This rule will be applied to every  you receive. Is this correct?\" (Yes; the item type's word "
             "is missing); then the rule deleted", [A],
             imported([RECEIVED_EVENT, DELETE_ELEMENT]) + press(1, MODIFY)
             + [NEXT, FINISH, note_window("Import_NoItemType_Finish")] + press(1, DELETE),
             check=every(note_messages("Import_NoItemType_Finish"),
                         messages_shown("This rule will be applied to every  you receive."))),
        Case("Modify_NoCondition_Finish_No", "Window", "Modify_NoCondition_Finish, answering No: the wizard stays; "
             "Finish again and Yes", [every_message], press(0, MODIFY) + [NEXT, FINISH, FINISH],
             answers={EVERY_MESSAGE: [IDYES, IDNO, IDYES]},
             check=messages_shown(EVERY_MESSAGE, EVERY_MESSAGE, EVERY_MESSAGE)),
    ]


# ----- the window: the third rule, an unset value at Export, an empty import --------------------------------------

UNSET_EXPORT = "C:\\UNSET.RWZ"


def _window_cases() -> List[Case]:
    b = RuleSpec([(0xCD, words("budget"))], [DELETE_IT], name="Second")
    c = RuleSpec([SENT_DIRECTLY], [DELETE_IT], name="Third")
    walk = [NEXT, NEXT, NEXT, NEXT, FINISH]
    business = RuleSpec([SENT_DIRECTLY], [(0x133, categories("Business", "Business"))], name="Category")
    return [
        Case("Modify_Third", "Window", "Modify on the third rule, through each page to Finish", [b, A, c],
             press(2, MODIFY) + walk),
        Case("Window_EditValue_Third", "Window", "a value of the third rule changed in the window's description: its "
             "words", [b, A, c], [select_rule(2), click_text(WINDOW_DESCRIPTION, "budget")]
             + replace_text(2701, "forecast") + [click(IDOK)],
             [expected(c), expected(A), expected(RuleSpec([(0xCD, words("forecast"))], [DELETE_IT], name="Second"))]),
        Case("Export_ValueUnset", "Options", "a rule's category emptied in the window's description (\";;\", which "
             "leaves it unset), then Options and Export Rules: \"A value in the Rule Description box has not been "
             "set.\", and nothing is exported; Options closed, the category set again",
             [business], [select_rule(0), click_text(WINDOW_DESCRIPTION, "Business")] + replace_text(1801, ";;")
             + [click(IDOK), click(OPTIONS),
                lambda emu: emu.state.__setitem__("file_dialog_paths", [UNSET_EXPORT]),
                click(EXPORT_RULES), click(IDCANCEL), click_text(WINDOW_DESCRIPTION, "(category)")]
             + replace_text(1801, "Business") + [click(IDOK)],
             [expected(business)],
             check=every(shows(NOT_SET), lambda emu, built: [f"{UNSET_EXPORT} was written"]
                         if UNSET_EXPORT in emu.files else [])),
        Case("Import_EmptyFile", "Options", "Import Rules from a file with no rules (G0's two bytes 00 00, which "
             "Outlook 97's Export never writes): nothing is added, nothing is said, and the selection is kept",
             [A], [put_file("C:\\EMPTY0.RWZ", b"\x00\x00")] + import_from("C:\\EMPTY0.RWZ")
             + [note_window("Import_EmptyFile")], check=no_messages),
    ]


# ----- rules made by hand, imported, then Modify ------------------------------------------------------------------

def unicode_string(text: str) -> bytes:
    """A CArchive string in its Unicode form (MFC's CString serialisation): 0xFF, the WORD 0xFFFE that marks it, then
    the length in characters (a byte, or 0xFF and a WORD) and the UTF-16LE characters."""
    data = text.encode("utf-16-le")
    n = len(text)
    return b"\xff\xfe\xff" + (bytes([n]) if n < 0xFF else b"\xff" + struct.pack("<H", n)) + data


def dword_string(text: str) -> bytes:
    """A CArchive string with its length as a DWORD: 0xFF, the WORD 0xFFFF, the DWORD length, the ANSI bytes (MFC
    writes this form only for strings of 0xFFFF bytes or more, but reads it for any)."""
    data = text.encode("cp1252")
    return b"\xff\xff\xff" + struct.pack("<I", len(data)) + data


def _hand_made_cases() -> List[Case]:
    cancel = [click(IDCANCEL)]
    delete = press(0, DELETE)

    def made(name, covers, elements, wizard):
        return Case(name, "Options", covers, [], imported(elements) + [note_window(name)] + press(0, MODIFY)
                    + wizard + [note_window(name + " after")] + delete, expect=[], check=note_messages(name))

    plain = [RECEIVED_EVENT, MESSAGES, TO_ME, DELETE_ELEMENT]
    return [
        Case("Import_StringForms", "Options", "Import Rules from a file made by hand with two rules whose names are "
             "CArchive strings in forms Outlook 97 never writes: \"Unicode r\u00e9sum\u00e9\" in the Unicode form "
             "(0xFF 0xFFFE, then UTF-16) and \"Long length\" with a DWORD length (0xFF 0xFFFF); both load, and "
             "Export writes them as plain ANSI strings", [],
             [put_file(HAND_MADE, g0([(unicode_string("Unicode r\u00e9sum\u00e9\tBuild as I go"), plain),
                                       (dword_string("Long length\tBuild as I go"), plain)])),
              *import_from(HAND_MADE), note_window("Import_StringForms")],
             [expected(RuleSpec([SENT_DIRECTLY], [DELETE_IT], name="Unicode r\u00e9sum\u00e9")),
              expected(RuleSpec([SENT_DIRECTLY], [DELETE_IT], name="Long length"))],
             check=every(no_messages, names_exported("Unicode r\u00e9sum\u00e9", "Long length"))),
        Case("Import_UnknownElement", "Options", "Import Rules from a file made by hand whose rule has an element ID "
             "Outlook 97 doesn't know (0x0213, a later version's): the import is refused", [A],
             imported([RECEIVED_EVENT, MESSAGES, TO_ME, (0x0213, None)]) + [note_window("Import_UnknownElement")],
             check=every(shows(IMPROPER), note_messages("Import_UnknownElement"))),
        made("Import_NoEvent_Modify", "a rule made by hand with no event element (0x0190): \"for each message\", "
             "\"sent directly to me\", \"delete it\"; imported, Modify, Next, then Cancel; the rule deleted",
             [MESSAGES, TO_ME, DELETE_ELEMENT], [NEXT] + cancel),
        made("Import_FirstNoParameter_Modify", "a rule made by hand whose first element has no parameter (\"sent "
             "directly to me\" before the event and the item type); imported, Modify and Cancel",
             [TO_ME, RECEIVED_EVENT, MESSAGES, DELETE_ELEMENT], cancel),
        made("Import_EventZero_Modify", "a rule made by hand whose event's flags are 0 (neither received nor sent); "
             "imported, Modify, Next and Cancel", [(EVENT, flags_parameter(0)), MESSAGES, TO_ME, DELETE_ELEMENT],
             [NEXT] + cancel),
        replace(made("Import_EventZero_Modify_No", "Import_EventZero_Modify, answering No to \"Changing the event "
                     "type will remove all conditions, actions and exceptions. Are you sure you wish this to "
                     "happen?\"; Next again, then Cancel",
                     [(EVENT, flags_parameter(0)), MESSAGES, TO_ME, DELETE_ELEMENT], [NEXT, NEXT] + cancel),
                answers={EVENT_CHANGE: IDNO}),
        made("Import_EventNoParameter_Modify", "a rule made by hand whose event element has no parameter (count 0); "
             "imported, Modify, Next and Cancel", [(EVENT, None), MESSAGES, TO_ME, DELETE_ELEMENT], [NEXT] + cancel),
        made("Import_SentReceivedOnly_Modify", "a rule made by hand for sent messages (event 4) with \"sent directly "
             "to me\", a condition only received messages have; imported, Modify and Next, then Cancel",
             [(EVENT, flags_parameter(SENT)), MESSAGES, TO_ME, DELETE_ELEMENT], [NEXT] + cancel),
    ]


# ----- the rule descriptions: keys, and a release on a value -------------------------------------------------------

def description_line(index: int, x: int = 4):
    """A step: a click on a line of the page's rule description, `x` pixels in from its left (plain text)."""
    def step(emu):
        hwnd = _control(emu, DESCRIPTION)
        height = max(1, user32.send(emu, hwnd, 0x01A1, 0))
        user32.click(emu, hwnd, x, index * height + height // 2)
    return step


def note_selection(case: str):
    """A step: the page's rule description lines and its selected line, kept for the write-up."""
    def step(emu):
        from .o97corpus import _list_items

        hwnd = _control(emu, DESCRIPTION)
        _note(case, lines=_list_items(emu, hwnd), cursel=user32.send(emu, hwnd, 0x0188, 0))  # LB_GETCURSEL
    return step


def press_then_onto(text: str):
    """A step: the left button pressed on the page just above the rule description (outside it, so nothing takes the
    capture), and the mouse moved, the button still down, onto the description's value `text` (its line becomes the
    selected one, as Outlook's description selects the value under the mouse)."""
    def step(emu):
        from .o97corpus_ui import _value_rect

        hwnd = _control(emu, DESCRIPTION)
        left, top, right, bottom = _value_rect(emu, hwnd, text)
        ox, oy = user32._screen_origin(emu, hwnd)
        x1, y1 = ox + (left + right) // 2, oy + (top + bottom) // 2
        x0, y0 = ox + 4, oy - 6
        if user32.window_at(emu, x0, y0) == hwnd:
            raise LookupError("the point above the description is in it")
        user32.mouse_input(emu, [(x0, y0, 0x0200, 0), (x0, y0, 0x0201, 1), (x1, y1, 0x0200, 1)])
        emu.state["r3c_pointer"] = (x1, y1)
    return step


def let_go(emu) -> None:
    """A step: the left button let go where the mouse is (press_then_onto's point), without moving it."""
    x, y = emu.state.pop("r3c_pointer")
    user32.mouse_input(emu, [(x, y, 0x0202, 0)])


def _description_cases() -> List[Case]:
    return [
        Case("Wizard_DescriptionKeys", "Rules", "keys in the page's rule description: \"sent directly to me\" (no "
             "value) ticked, its text clicked, Enter (no value to open) and Down (no value after it); then \"with "
             "specific words\" and \"from people\" ticked, Tab into the description (the first value selected), Right "
             "(the next value), Up (back), Left (none before it), and Escape, which cancels the wizard",
             [RuleSpec(steps=new() + [NEXT] + ticks(0xC8) + [description_line(0), keys(ENTER), keys(DOWN)]
                       + ticks(0xCD, 0xCB) + [keys(TAB), keys(RIGHT), keys(UP), keys(LEFT), keys(ESC)]), A],
             expect=[expected(A)], check=note_messages("Wizard_DescriptionKeys")),
        Case("Description_ReleaseOnValue", "Rules", "\"with specific words in the subject\" and \"from people or "
             "distribution list\" ticked, Tab into the rule description; the button pressed on the page above it and "
             "the mouse moved onto the words' value (which selects it), Up (which selects the people value), and the "
             "button let go without moving: the words dialog opens; then \"from people\" unticked",
             [RuleSpec(steps=new() + [NEXT] + ticks(0xCD, 0xCB) + [keys(TAB), press_then_onto("specific words"),
                                                       keys(UP), note_selection("Description_ReleaseOnValue"),
                                                       let_go]
                       + replace_text(2701, "budget") + [click(IDOK)] + ticks(0xCB) + [NEXT] + ticks(0x12D)
                       + [NEXT, NEXT] + named("Released") + [FINISH])],
             expect=[rule([(0xCD, words("budget"))], [DELETE_IT], name="Released")]),
        Case("Window_Empty_ClickDescription", "Window", "the Rules Wizard window with no rules: its empty rule "
             "description clicked, then its empty list of rules; then a rule made", [A],
             start=RULES_WIZARD + [click(WINDOW_DESCRIPTION), click(RULE_LIST),
                                   note_window("Window_Empty_ClickDescription")]),
    ]


# ----- the number box of the Document or Form Properties dialog (strtod's exponent) --------------------------------

def _number_cases() -> List[Case]:
    from .o97corpus_eg import INVALID_NUMBER, PAGES, _one, properties_dialog, refused_then
    from .o97corpus_ui import _pages_number

    return [Case(f"Property_Number_Syntax_{name}", "Values", f"Document properties: Pages \"{text}\" (an exponent "
                 "with leading zeros)", [_one(properties_dialog(refused_then(PAGES, 0, text, INVALID_NUMBER, "7")))],
                 check=_pages_number(text, kept))
            for name, text, kept in [("1eMinus005", "1e-005", 1), ("1e05", "1e05", 1)]]


# ----- the rules file's template folder (CArchive::ReadString) -----------------------------------------------------

def template_folder(text: bytes):
    """A profile_setup: Outlook's own copy (Template_Reopen's, whose footer names the template folder C:\\TEMPLATES)
    with the folder's string, a DWORD length and its bytes, made `text` by hand."""
    def setup(emu):
        old = struct.pack("<I", 12) + b"C:\\TEMPLATES"
        data = bytes(emu.files[RULES_FILE.upper()])
        if data.count(old) != 1:
            raise RuntimeError("the own copy doesn't name C:\\TEMPLATES once")
        emu.files[RULES_FILE.upper()] = bytearray(data.replace(old, struct.pack("<I", len(text)) + text))
    return setup


def note_footer(case: str):
    """A check that keeps the template folder Outlook's own copy names (the DWORD length and string after the last
    rule) for the write-up."""
    def check(emu, built: Built) -> List[str]:
        own = bytes(built.own or b"")
        at = own.find(b"C:\\TEMPLATES", own.find(b"Other.oft") + 1)
        _note(case, folder=own[at - 4:at + 16].hex() if at >= 4 else None)
        if at < 4:
            return ["Outlook's own copy names no template folder"]
        saved = own[at - 4:at + 12]
        return [] if saved == struct.pack("<I", 12) + b"C:\\TEMPLATES" else [f"the folder saved is {saved!r}"]
    return check


def _template_folder_cases() -> List[Case]:
    from . import o97corpus_eg

    made = next(c for c in o97corpus_eg.cases() if c.name == "Template_Reopen")
    expect = made.expect if made.expect is not None else [expected(r) for r in reversed(made.rules)]
    return [
        Case(f"Startup_TemplateFolder_{label}", "Window", f"Outlook started with Template_Reopen's own copy, its "
             f"template folder made by hand \"C:\\TEMPLATES{shown}\" (length {12 + len(end)}): the string is read up "
             "to the line break, which ends it; the rule turned off and on again, and OK saves the folder",
             [], toggle(0) + toggle(0), starts_with="Template_Reopen",
             profile_setup=template_folder(b"C:\\TEMPLATES" + end), expect=expect,
             check=note_footer(f"Startup_TemplateFolder_{label}"))
        for label, end, shown in (("CRLF", b"\r\n", "\\r\\n"), ("LF", b"\n", "\\n"))
    ]


# ----- deferred error messages, the alert window ---------------------------------------------------------------------

def rule_replaced(server) -> None:
    """A server_setup step: each rule in Kim's Inbox given a new PR_RULE_ID, as a client's RopModifyRules that
    deletes the rule and adds it again leaves it (the server gives each rule it adds its ID: exstore's
    RopModifyRules)."""
    from . import exstore

    store = server.store(next(m for m in server.mailboxes if m.alias == "kim"))
    inbox = store.special[exstore.SPECIAL.index("Inbox")]
    for r in inbox.rules:
        r[exstore.PR_RULE_ID] = store.next_id()


def _running_cases() -> List[Case]:
    from .o97corpus import _value_cases as value_cases
    from .o97corpus import idle
    from .o97corpus_run import (BUDGET, NEW_MESSAGES, RULES_IN_ERROR, after_ok, arrive, click_main_window, mail_is,
                                remember)
    from .o97corpus_ui import both, folder_gone, idle_, mail_state

    customers = [expected(next(c for c in value_cases() if c.name == "Move_Customers").rules[0])]
    gone = [r | {"enabled": False, "values": {k: v | ({"folderName": ""} if "folderName" in v else {})
                                              for k, v in r.get("values", {}).items()}} for r in customers]
    after_errors = [idle_(5), remember, click(text=b"&Close")] + RULES_WIZARD
    alert = RuleSpec([(0xCD, words("Alert"))], [(0x130, message("New alert"))], name="Alert")
    move = RuleSpec([BUDGET], [(0x12C, folder(MAILBOX_PATH + ["Projects"]))], name="To Projects")
    return [
        Case("DAM_DeferredError_RuleReplaced", "Options", "DAM_DeferredError, with the server's rule given a new "
             "PR_RULE_ID after it wrote the deferred error message (as a client that deletes and adds it again "
             "leaves it): Outlook finds no rule with the message's PR_RULE_ID, and Rules in Error names none",
             [], starts_with="Move_Customers", server_setup=both(folder_gone("Customers"), rule_replaced),
             start=after_errors, expect=gone, expect_own=customers,
             check=every(mail_state("DAM_DeferredError_RuleReplaced", 0),
                         note_rows("DAM_DeferredError_RuleReplaced", RULES_IN_ERROR))),
        Case("Run_AlertThenMove", "Options", "\"with Alert in the subject, notify me\" and \"with Budget in the "
             "subject, move it to Projects\", Update server Manually, OK; Alert mail arrives (New Messages of "
             "Interest lists it), then Budget mail, which the client moves: the alert window is told of the move",
             [alert, move], after_ok(arrive("Alert one"), idle(30), remember, note_rows_now("Run_AlertThenMove before"),
                                     arrive("Budget review"), idle(30), click_main_window, idle(5), remember,
                                     manually=True),
             check=every(in_folder("Projects", "Budget review"), note_rows("Run_AlertThenMove", NEW_MESSAGES))),
    ]


def _create_rule_cases() -> List[Case]:
    """Create Rule on a message in a folder other than the Inbox: the actions page's "move it to the specified folder"
    starts with the message's folder (0x1003DE0F)."""
    from .o97corpus import CTRL, ALT, HOME, Value
    from .o97corpus_bc import SUBJECT
    from .o97corpus_run import BUDGET, after_ok, arrive

    projects = MAILBOX_PATH + ["Projects"]
    move = RuleSpec([BUDGET], [(0x12C, folder(projects))], name="To Projects")
    go_to_projects = [keys(CTRL, ord("Y"))] + folder(projects).steps  # View > Go to Folder...
    create = [keys(HOME), keys(ENTER), keys(ALT), keys(ord("T")), keys(ord("C"))]
    made = (ticks(0xCD) + [NEXT] + ticks(0x12C) + [note_window("CreateRule_InProjects"), NEXT, NEXT, FINISH]
            + [keys(ESC)])
    return [
        Case("CreateRule_InProjects", "Rules", "\"with Budget in the subject, move it to Projects\" (client-only), "
             "Update server Manually, OK; Budget mail arrives and the rule moves it; Go to Folder (Ctrl+Y) Projects, "
             "the message opened and Tools > Create Rule: \"with Budget review in the subject\" and \"move it to "
             "the specified folder\", which starts with Projects, the message's folder", [move],
             after_ok(arrive("Budget review"), idle_(30), *go_to_projects, *create, *made, manually=True),
             [rule([(0xCD, Value([], {"value": SUBJECT}))], [(0x12C, Value([], {"folderName": "Projects"}))],
                   name=SUBJECT), expected(move)]),
    ]


def idle_(seconds: int):
    from .o97corpus import idle
    return idle(seconds)


def in_folder(name: str, subject: str):
    """A check: a folder of Kim's mailbox called `name` holds a message with this subject (a message the client moves
    is a new message there, MS-OXCROPS RopMoveCopyMessages)."""
    def check(emu, built: Built) -> List[str]:
        from .o97corpus_ui import _kim_store, _server_mail

        store = _kim_store(_server_mail(emu))
        held = [f.name for f in store.folders.values() for m in f.messages if m.props.get(0x0037001E) == subject]
        return [] if name in held else [f"{subject!r} is in {held}, not {name}"]
    return check


def note_rows_now(case: str):
    """A step: the rows the result windows had when last remembered, kept for the write-up."""
    def step(emu):
        _note(case, rows=emu.state.get("result_windows"))
    return step


def cases() -> List[Case]:
    return (_finish_cases() + _window_cases() + _hand_made_cases() + _description_cases() + _number_cases()
            + _template_folder_cases() + _running_cases() + _create_rule_cases())
