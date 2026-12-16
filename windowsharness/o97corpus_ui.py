"""Outlook 97 corpus cases for the Rules Wizard's user interface: the new-rule wizard's Finish and its questions on
pages the other cases didn't press it on, Modify and the window's description, the keyboard and mouse in the rule
descriptions and on the window's buttons, Create Rule on messages with more than a sender and subject, edges of the
Document or Form Properties and Deferred Delivery dialogs, the custom action's registration, and deferred action
messages that Outlook 97 handles, or leaves, as it starts.

Each case is a user's steps in Outlook 97's own windows, as o97corpus's cases are; see that module for the world the
cases run in and how they are written out. Where a case saves no rules file of its own (it changes no bytes), its
`check` says what Outlook did: the messages it showed, the window that has the focus, the mail on the server.
"""

from __future__ import annotations

import struct
from dataclasses import replace
from typing import Callable, List, Optional

from . import user32
from .o97corpus import (ALICE, ALT, COPY, DELETE, DELETE_IT, DELIVERED, DOWN, ENTER, ESC, HOME, IDCANCEL, IDOK,
                        MAILBOX_PATH, MODIFY, OPTIONS, PR_MESSAGE_TO_ME, PR_SUBJECT, RULES_WIZARD, SENT_DIRECTLY,
                        SENT_EVENT, SHIFT, TAB, UPDATE_MANUALLY, WINDOW_DESCRIPTION, Built, Case, RuleSpec, Value,
                        _click_list_item, _control, categories, click, click_text, custom_action, defer, expected,
                        folder, importance, keys, line_texts, people, press, replace_text, select_rule, settled, words)
from .o97corpus_bc import (AFTER_CREATE_RULE, BACK, EVENT_CHANGE, EVERY_MESSAGE, FINISH, IDNO, NEXT, NO_ACTION,
                           NOT_SET, PERSON, held, messages_shown, named, new, rule, set_value, ticks)
from .o97corpus_eg import (AUTHOR, CRITERIA, INVALID_NUMBER, PAGES, REMOVE, STATUS, WITH_FORMS, criteria_are,
                           criterion, every, forms_chosen, if_shown, mark, properties_dialog, refused_then, _criteria,
                           _one)
from .ruleswiz import DESCRIPTION

UPDATE_NOW = 3203  # Options' "Update Now"
RECEIVED_EVENT = 1103  # the first page's "When I receive a message in my Inbox"


def shows(*fragments: str) -> Callable:
    """A check: each message, by a piece of its text, was shown (in any order)."""
    def check(emu, built: Built) -> List[str]:
        return [f"Outlook didn't say {f!r} (it said {built.messages})" for f in fragments
                if not any(f in m for m in built.messages)]
    return check


CLIENT_ONLY = "is a client-only rule"


def no_message_with(text: str):
    """A check: no message Outlook showed had this piece of text."""
    def check(emu, built: Built) -> List[str]:
        return [f"a message with {text!r}: {m!r}" for m in built.messages if text in m]
    return check


def no_messages(emu, built: Built) -> List[str]:
    """A check: Outlook showed no message."""
    return [f"Outlook said {m!r}" for m in built.messages]


# ----- the new-rule wizard: Finish and its questions (range2 A, range3 D) ------------------------------------------

def _wizard_cases() -> List[Case]:
    cases: List[Case] = []

    def add(name, covers, steps, expect, answers=None, check=None, rules=None, section="Rules"):
        cases.append(Case(name, section, covers, (rules or []) + [RuleSpec(steps=steps)], expect=expect,
                          answers=answers or {}, check=check))

    plain = [rule([SENT_DIRECTLY], [DELETE_IT], name="Plain")]
    empty = [rule(name="after the message arrives")]
    # Finish with nothing ticked asks only about the action: "every message" is asked by the conditions page's
    # Next alone (Rule_Empty), and an empty rule is client-only
    only_action = every(messages_shown(NO_ACTION, CLIENT_ONLY), no_message_with(EVERY_MESSAGE))
    add("Finish_Conditions_Empty", "New, Next and Finish on the conditions page with nothing ticked: only \"This "
        "rule does not specify an action to be taken. Continue anyway?\" (Yes), not \"...every message...\"; the "
        "rule is client-only", new() + [NEXT, FINISH], empty, check=only_action)
    add("Finish_Page1_Empty", "New, and Finish at once on the first page: only \"This rule does not specify an "
        "action...\" (Yes)", new() + [FINISH], empty, check=only_action)
    add("Event_Finish", "a condition ticked, < Back, \"When I send a message\", and Finish (not Next): Yes to "
        "\"Changing the event type will remove all conditions...\", then to \"...does not specify an action...\": "
        "an empty rule for sent messages", new() + [NEXT] + ticks(0xC8) + [BACK, click(SENT_EVENT), FINISH],
        [rule(event="sent", name="after I send the message")],
        check=every(messages_shown(EVENT_CHANGE, NO_ACTION, CLIENT_ONLY), no_message_with(EVERY_MESSAGE)))
    add("Event_Finish_No", "a condition ticked, < Back, \"When I send a message\", and Finish: No to \"Changing the "
        "event type...\", and the wizard finishes the rule as it was, for received messages (Yes to \"...does not "
        "specify an action...\")", new() + [NEXT] + ticks(0xC8) + [BACK, click(SENT_EVENT), FINISH],
        [rule([SENT_DIRECTLY], name="sent directly to me")], {EVENT_CHANGE: IDNO},
        messages_shown(EVENT_CHANGE, NO_ACTION, CLIENT_ONLY))
    add("Event_No_Sent", "\"When I send a message...\" on a new rule, and No to \"Changing the event type...\": the rule "
        "stays for received messages; a condition, < Back, \"When I receive a message...\" (already chosen), and an "
        "action (\"mark it as high importance\")",
        new() + [click(SENT_EVENT), NEXT] + ticks(0xDE) + [BACK, click(RECEIVED_EVENT), NEXT, NEXT]
        + ticks((0x137, importance(2))) + [NEXT, NEXT] + named("Sent") + [FINISH],
        # No refused the first change to the sent event, so the rule was never for sent messages
        [rule([(0xDE, None)], [(0x137, importance(2))], event="received", name="Sent")],
        {EVENT_CHANGE: IDNO}, messages_shown(EVENT_CHANGE))
    add("Next_Unset_Exception", "\"except if from people\" ticked on the exceptions page and Next before it is set: "
        "refused, then set",
        new() + [NEXT] + ticks(0xC8) + [NEXT] + ticks(0x12D) + [NEXT] + ticks(0x1F7) + [NEXT]
        + set_value("people or distribution list", PERSON()) + [NEXT] + named("Exception") + [FINISH],
        [rule([SENT_DIRECTLY], [DELETE_IT], [(0x1F7, PERSON())], name="Exception")], check=messages_shown(NOT_SET))
    add("Finish_LaterUnset", "the first template (\"from\" and \"move it to the specified folder\") with its person "
        "set, then Finish on the conditions page while the folder isn't: refused, then the folder set",
        new(0) + [NEXT] + set_value("people or distribution list", PERSON()) + [FINISH, NEXT]
        + set_value("specified", folder(MAILBOX_PATH + ["Projects"])) + [NEXT, NEXT] + named("From") + [FINISH],
        [rule([(0xCB, PERSON())], [(0x12C, folder(MAILBOX_PATH + ["Projects"]))], name="From")],
        check=messages_shown(NOT_SET))
    return cases


# ----- Create Rule on messages with more than a sender and subject (range2 A, range3 E) ----------------------------

PSETID_COMMON = struct.pack("<IHH", 0x00062008, 0, 0) + bytes.fromhex("c000000000000046")
PS_PUBLIC_STRINGS = struct.pack("<IHH", 0x00020329, 0, 0) + bytes.fromhex("c000000000000046")
PR_IMPORTANCE, PR_SENSITIVITY, PR_FLAG_STATUS = 0x00170003, 0x00360003, 0x10900003
SUBJECT = "Budget review"


def deliver_with(extra: Optional[Callable] = None, to_kim: int = 1, subject: str = SUBJECT):
    """A step: mail from Bob Jones to Kim arriving at the Exchange server, as o97corpus_bc.deliver delivers it, with
    the properties `extra(store)` gives (a function of Kim's store, which names its named properties) and Kim as a
    recipient of type `to_kim` (PR_RECIPIENT_TYPE: MAPI_TO 1), or no recipients with 0 (as a message sent with
    everyone on Bcc arrives); then time for Outlook to show it."""
    def step(emu):
        from . import exchange, exstore, rpcrt4

        server = next(s for s in rpcrt4._servers(emu).values() if isinstance(s, exchange.ExchangeServer))
        bob, kim = (next(m for m in server.mailboxes if m.alias == a) for a in ("bob", "kim"))
        props = {0x0037001E: subject, 0x1000001E: "The numbers are attached."}  # PR_SUBJECT, PR_BODY
        for names in (exstore.SENDER, exstore.SENT_REPRESENTING):
            props.update({names[k]: v for k, v in server.sender(bob).items()})
        if extra is not None:
            props.update(extra(server.store(kim)))
        server.deliver("kim", props, [{0x3001001E: kim.display_name, 0x3002001E: "EX", 0x3003001E: server.dn(kim),
                                       0x0C150003: to_kim}] if to_kim else [])
        from .o97corpus import settled

        return settled()
    return step


def named_tag(store, guid: bytes, name, kind: int) -> int:
    """The tag of a named property in Kim's store (exstore.named_id: registered if the store has no ID for it):
    `name` an int is a LID (MNID_ID), a str a name (MNID_STRING)."""
    from . import exstore

    return exstore.named_id(store.names, (guid, 0 if isinstance(name, int) else 1, name)) << 16 | kind


def create_rule(extra: Optional[Callable], conditions, actions, to_kim: int = 1) -> List[Callable]:
    """The message opened from the Inbox and Tools > Create Rule..., each condition ticked (its value the message's),
    Next, the actions ticked, Next to the last page, Finish; then the message closed and the Rules Wizard opened."""
    return ([deliver_with(extra, to_kim), keys(HOME), keys(ENTER), keys(ALT), keys(ord("T")), keys(ord("C"))]
            + ticks(*conditions) + [NEXT] + ticks(*actions) + [NEXT, NEXT, FINISH] + AFTER_CREATE_RULE)


def _create_rule_cases() -> List[Case]:
    from .o97corpus_bc import CREATE_RULE

    bob = Value([], {"displayNames": ["Bob Jones"]})

    def made(name, covers, extra, conditions, actions, rule_name, to_kim=1, check=None):
        values = [(e, Value([], v) if v is not None else None) for e, v in conditions]
        acts = [(a, Value([], v) if v is not None else None) for a, v in actions]
        return Case(name, "Rules", covers, [], start=create_rule(extra, [e for e, _ in conditions],
                                                                 [a for a, _ in actions], to_kim),
                    expect=[rule(values, acts, name=rule_name)], check=check)

    def flag(store):
        return {named_tag(store, PSETID_COMMON, 0x8530, 0x001E): "Call", PR_FLAG_STATUS: 2}

    def keywords(store):
        return {named_tag(store, PS_PUBLIC_STRINGS, "Keywords", 0x101E): ["Business", "Personal"]}

    return [
        made("CreateRule_Importance", "Create Rule on a message of high importance (PR_IMPORTANCE 2): \"marked as "
             "high importance\" ticked, its value the message's, and \"delete it\"",
             lambda s: {PR_IMPORTANCE: 2}, [(0xD2, {"rawImportance": 2})], [(0x12D, None)], "high importance"),
        made("CreateRule_Sensitivity", "Create Rule on a private message (PR_SENSITIVITY 2): \"marked as private\" "
             "ticked, and \"delete it\"", lambda s: {PR_SENSITIVITY: 2}, [(0xD3, {"rawSensitivity": 2})],
             [(0x12D, None)], "private"),
        made("CreateRule_Flagged", "Create Rule on a message flagged \"Call\" (PidLidFlagRequest, PR_FLAG_STATUS 2): "
             "\"flagged for Call\" ticked, its value the message's, and \"delete it\"", flag,
             [(0xD0, {"action": "Call"})], [(0x12D, None)], "Call"),
        made("CreateRule_Categories", "Create Rule on a message with the categories Business and Personal (Keywords): "
             "\"assigned to the categories\" ticked, its value the message's, and \"delete it\"", keywords,
             # named after the condition's description, "assigned to Business and  Personal"
             [(0xD7, {"rawCategories": "Business; Personal"})], [(0x12D, None)], "Business and  Personal"),
        made("CreateRule_NoRecipients", "Create Rule on a message with no recipients (sent with everyone on Bcc): "
             "\"sent to\" gets no value of the message's; \"from Bob Jones\" ticked and \"delete it\"", None,
             [(0xCB, {"displayNames": ["Bob Jones"]})], [(0x12D, None)], "Bob Jones", to_kim=0),
        Case("CreateRule_Back", "Rules", "Create Rule on a received message: \"from Bob Jones\" ticked, Next, < Back "
             "(the condition is still ticked), Next, \"delete it\" and Finish", [],
             start=CREATE_RULE + ticks(0xCB) + [NEXT, BACK, NEXT] + ticks(0x12D) + [NEXT, NEXT, FINISH]
             + AFTER_CREATE_RULE, expect=[rule([(0xCB, bob)], [DELETE_IT], name="Bob Jones")]),
    ]


# ----- the Document or Form Properties dialog, and Deferred Delivery (range2 A, range4 C) --------------------------

def _value_cases() -> List[Case]:
    cases: List[Case] = []

    def criterion_row(index: int):
        return lambda emu: _click_list_item(emu, _control(emu, CRITERIA), index)

    cases.append(Case("Property_RemoveLast", "Values", "Document properties: two criteria added, the second selected "
                      "and Removed", [_one(properties_dialog(criterion(AUTHOR, 0, "Kim") + criterion(PAGES, 3, "10")
                                                             + [criterion_row(1), click(REMOVE)]))],
                      check=criteria_are(("", "fields", ["Author"]))))
    cases.append(Case("Property_RemoveOnly", "Values", "Document properties: one criterion added and Removed, leaving "
                      "the list empty; then another added",
                      [_one(properties_dialog(criterion(AUTHOR, 0, "Kim") + [criterion_row(0), click(REMOVE)]
                                              + criterion(PAGES, 3, "10")))],
                      check=criteria_are(("", "fields", ["Pages"]))))
    enum_rule = _one(properties_dialog(forms_chosen(STATUS) + criterion("Status Report/Priority", None, 2), (STATUS,)))
    cases.append(Case("Property_FormEnum_Copy", "Values", "Property_FormEnum's rule (a form's enumerated field, High) "
                      "copied with the window's Copy", [enum_rule], press(0, COPY),
                      [expected(enum_rule), expected(replace(enum_rule, name="Copy of Value", on=False))],
                      start=WITH_FORMS, check=_two_priorities))
    # Numbers on Pages (PT_LONG): each taken as the number Outlook 97 saved, or refused ("Invalid property
    # value(s); numeric value out of range") and 7 typed instead (None)
    for name, text, kept in [("Point5", ".5", 0), ("07", "07", 7), ("0e1", "0e1", None), ("PointE", ".e", None),
                             ("0Point05", "0.05", 0), ("1Point5e3", "1.5e3", 1), ("1ePlus3", "1e+3", 1),
                             ("1e3Plain", "1e3", 1), ("1eMinus0", "1e-0", 1), ("1ePlusX", "1e+x", 1),
                             ("26Nines", "9" * 26, None)]:
        said = f"refused, then 7" if kept is None else f"saved as {kept}"
        cases.append(Case(f"Property_Number_Syntax_{name}", "Values", f"Document properties: Pages \"{text}\", {said}",
                          [_one(properties_dialog(refused_then(PAGES, 0, text, INVALID_NUMBER, "7")))],
                          check=_pages_number(text, kept)))
    from .o97corpus_df import value_rule

    overflow = Value([mark] + replace_text(2001, "4294967295") + [click(IDOK)]
                     + [if_shown("Please enter", defer(30).steps)], {"minutes": 30})
    cases.append(Case("Defer_Overflow", "Values", "Defer delivery: \"4294967295\", the largest unsigned long, refused "
                      "(\"Please enter an integer between 1 and 120.\"); then 30", [value_rule(0x13E, overflow, "sent")],
                      check=shows("Please enter an integer between 1 and 120.")))
    return cases


def _note(case: str, **what) -> None:
    """What a case saw, for its write-up: a JSON line added to the file the environment's O97CORPUS_NOTES names,
    if it names one."""
    import json
    import os

    path = os.environ.get("O97CORPUS_NOTES")
    if path:
        with open(path, "a") as f:
            f.write(json.dumps({"case": case, **what}, default=repr) + "\n")


def _note_messages(case: str):
    def check(emu, built: Built) -> List[str]:
        _note(case, messages=built.messages)
        return []
    return check


def _pages_number(text: str, kept: Optional[int]):
    """A check: the export's Pages criterion holds `kept` (a PT_LONG's value is the second number), or, with None,
    Outlook refused the text and holds the 7 typed after."""
    def check(emu, built: Built) -> List[str]:
        found = [c for c in _criteria(built.export or b"") if c["field"] == "Pages"]
        _note(f"Property_Number_Syntax {text}", numbers=[(c["v1"], c["v2"], c["tag"]) for c in found],
              messages=built.messages)
        refused = any(INVALID_NUMBER in m for m in built.messages)
        problems = [f"Pages holds {[c['v2'] for c in found]}, not {7 if kept is None else kept}"
                    for c in found[:1] if c["v2"] != (7 if kept is None else kept)]
        if refused != (kept is None):
            problems.append(f"{text!r} was {'refused' if refused else 'taken'}")
        return problems if found else ["no Pages criterion"]
    return check


def _two_priorities(emu, built: Built) -> List[str]:
    found = [c for c in _criteria(built.export or b"") if c["field"] == "Priority"]
    _note("Property_FormEnum_Copy", criteria=found)
    return [] if len(found) == 2 else [f"{len(found)} Priority criteria, not 2"]


# ----- the Rules Wizard window: Modify and its description (range3 G) ----------------------------------------------

A = RuleSpec([SENT_DIRECTLY], [DELETE_IT], name="First")


def _window_cases() -> List[Case]:
    b = RuleSpec([(0xCD, words("budget"))], [DELETE_IT], name="Second")
    off = RuleSpec([SENT_DIRECTLY], [DELETE_IT], name="Off", on=False)
    walk = [NEXT, NEXT, NEXT, NEXT, FINISH]
    business = RuleSpec([SENT_DIRECTLY], [(0x133, categories("Business", "Business"))], name="Category")
    return [
        Case("Modify_Second", "Window", "Modify on the second rule, through each page to Finish", [A, b],
             press(1, MODIFY) + walk, [expected(b), expected(A)]),
        Case("Modify_Off", "Window", "Modify on a rule that is turned off, through each page to Finish", [off],
             press(0, MODIFY) + walk, [expected(off)]),
        Case("Modify_Rename", "Window", "Modify, and the name changed on the last page", [A],
             press(0, MODIFY) + [NEXT, NEXT, NEXT, NEXT] + named("Renamed") + [FINISH],
             [expected(replace(A, name="Renamed"))]),
        Case("Window_EditValue_Second", "Window", "a value of the second rule changed in the window's description: "
             "its words", [b, A], [select_rule(1), click_text(WINDOW_DESCRIPTION, "budget")]
             + replace_text(2701, "forecast") + [click(IDOK)],
             [expected(A), expected(replace(b, conditions=[(0xCD, words("forecast"))]))]),
        Case("Window_UnsetValue_UpdateNow", "Window", "Update server: Manually; a rule's category emptied in the "
             "window's description (\";;\", which leaves it unset); then Options and Update Now: \"A value in the Rule "
             "Description box has not been set.\"; OK, and the category set again", [business],
             [click(OPTIONS), click(UPDATE_MANUALLY), click(IDOK), select_rule(0),
              click_text(WINDOW_DESCRIPTION, "Business")] + replace_text(1801, ";;")
             + [click(IDOK), click(OPTIONS), click(UPDATE_NOW), click(IDOK),
                click_text(WINDOW_DESCRIPTION, "(category)")] + replace_text(1801, "Business") + [click(IDOK)],
             [expected(business)], check=shows(NOT_SET)),
    ]


# ----- the keyboard and the mouse (range1 G, range3 H) ------------------------------------------------------------

def note_controls(case: str):
    """A step: the active window's controls (ID, text, shown, enabled), kept for the write-up."""
    def step(emu):
        ws = user32.windows(emu)
        out = []

        def walk(h, depth):
            for c in ws[h].children:
                st = ws[c].__dict__.get("control", {})
                out.append((depth, hex(ws[c].menu), ws[c].cls.name, ws[c].text[:30], ws[c].visible, ws[c].enabled,
                            hex(ws[c].style), len(st.get("items", [])), st.get("cursel")))
                walk(c, depth + 1)
        walk(user32.GetActiveWindow(emu), 0)
        _note(case, controls=out)
    return step


def focus_is(ident: int, case: str):
    """A step: the control with the focus (its ID, text, class and style), kept for the write-up; `ident` is the one
    expected, 0 for any."""
    def step(emu):
        ws = user32.windows(emu)
        focus = user32.GetFocus(emu)
        w = ws.get(focus)
        _note(case, focus=w.menu if w else None, wanted=ident, text=w.text if w else None,
              items=len(w.__dict__.get("control", {}).get("items", [])) if w else None,
              style=hex(w.style) if w else None, cls=w.cls.name if w else None)
    return step


def _description_line(index: int, x: int = 4):
    """A step: a click on a line of the page's rule description, `x` pixels in from its left (plain text, not a
    value)."""
    def step(emu):
        hwnd = _control(emu, DESCRIPTION)
        height = max(1, user32.send(emu, hwnd, 0x01A1, 0))
        user32.click(emu, hwnd, x, index * height + height // 2)
    return step


def _value_rect(emu, hwnd: int, text: str):
    """The rectangle of the underlined value `text` in a rule description in view, in its client area."""
    wanted = text.encode("cp1252")
    for i, runs in sorted(line_texts(emu, hwnd).items()):
        if wanted in runs:
            data = user32.send(emu, hwnd, 0x0199, i)
            left, top, right, bottom = struct.unpack("<4i", emu.read(data + 0x2C, 16))
            scrolled = user32.send(emu, hwnd, 0x018E) * user32.send(emu, hwnd, 0x01A1, 0)
            return left, top - scrolled, right, bottom - scrolled
    raise LookupError(f"{text!r} isn't a value in view")


def drag_between(first: str, second: str):
    """A step: the left button pressed on one value of the page's rule description and let go on another."""
    def step(emu):
        hwnd = _control(emu, DESCRIPTION)
        a, b = _value_rect(emu, hwnd, first), _value_rect(emu, hwnd, second)
        user32.drag(emu, hwnd, ((a[0] + a[2]) // 2, (a[1] + a[3]) // 2), ((b[0] + b[2]) // 2, (b[1] + b[3]) // 2))
    return step


def hold_button(ident: int):
    """A step: the left button pressed on a button of the active window and held (the release is release_button)."""
    def step(emu):
        hwnd = _control(emu, ident)
        w, h = user32.windows(emu)[hwnd].client_size
        ox, oy = user32._screen_origin(emu, hwnd)
        user32.mouse_input(emu, [(ox + w // 2, oy + h // 2, 0x0200, 0), (ox + w // 2, oy + h // 2, 0x0201, 1)])
    return step


def release_button(ident: int):
    """A step: the left button let go over a button of the active window (after hold_button)."""
    def step(emu):
        hwnd = _control(emu, ident)
        w, h = user32.windows(emu)[hwnd].client_size
        ox, oy = user32._screen_origin(emu, hwnd)
        user32.mouse_input(emu, [(ox + w // 2, oy + h // 2, 0x0202, 0)])
    return step


def hover(ident: int, pause: Optional[float] = None):
    """A step: the mouse moved onto the middle of a control of the active window, and left there; with `pause`,
    the next step comes that many seconds later (the driver's usual pause otherwise)."""
    def step(emu):
        hwnd = _control(emu, ident)
        w, h = user32.windows(emu)[hwnd].client_size
        ox, oy = user32._screen_origin(emu, hwnd)
        user32.move_mouse(emu, ox + w // 2, oy + h // 2)
    if pause is not None:
        step.pause = pause
    return step


def hover_bare_sheet(emu) -> None:
    """A step: the mouse moved onto a part of the wizard's own window that no control covers (between its buttons),
    so the point is in the sheet itself."""
    sheet = user32.GetActiveWindow(emu)
    ox, oy = user32._screen_origin(emu, sheet)
    w, h = user32.windows(emu)[sheet].client_size
    spot = next(((ox + x, oy + y) for y in range(h - 2, 0, -2) for x in range(2, w, 2)
                 if user32.window_at(emu, ox + x, oy + y) == sheet), None)
    if spot is None:
        raise LookupError("no bare part of the wizard's window")
    user32.move_mouse(emu, *spot)


def mouse_off_wizard(emu) -> None:
    """A step: the mouse moved off the wizard, onto the Rules Wizard window it disables: no window of Outlook's
    hears of it (WindowFromPoint gives no disabled window)."""
    sheet = user32.windows(emu)[user32.GetActiveWindow(emu)]
    user32.move_mouse(emu, max(sheet.rect[0] - 5, 0), max(sheet.rect[1] - 5, 0))


def note_tip(label: str):
    """A step: the tip showing now and every tip shown so far, kept for the write-up."""
    def step(emu):
        from . import tooltips

        tips = [h for h, w in user32.windows(emu).items() if w.cls.name == tooltips.CLASS]
        _note("Wizard_Tooltips", label=label, showing=[tooltips.showing(emu, h) for h in tips],
              shown=[t for _, t in tooltips.shown(emu)])
    return step


def tips_shown(*texts: bytes):
    """A check: the tips shown, in order, were these."""
    def check(emu, built: Built) -> List[str]:
        from . import tooltips

        got = [t for _, t in tooltips.shown(emu)]
        return [] if got == list(texts) else [f"the tips shown were {got}, not {list(texts)}"]
    return check


def _keyboard_cases() -> List[Case]:
    plain = [rule([SENT_DIRECTLY], [DELETE_IT], name="Plain")]
    second = RuleSpec([SENT_DIRECTLY], [DELETE_IT], name="Second")
    projects = folder(MAILBOX_PATH + ["Projects"])
    return [
        Case("Window_Empty_Tab", "Window", "the only rule deleted, and the Rules Wizard window's controls tabbed "
             "through: the empty list of rules and the empty description each take the focus", [A],
             press(0, DELETE) + sum(([keys(TAB), focus_is(0, "Window_Empty_Tab")] for _ in range(6)), []),
             expect=[]),
        Case("Wizard_TabToValue", "Rules", "\"with budget in the subject\", then on the actions page \"move it to the "
             "specified folder\" ticked, Tab into the rule description (its first value is selected), Down to the "
             "folder's value and Enter, which opens the folder chooser", [RuleSpec(steps=new() + [NEXT]
             + ticks((0xCD, words("budget"))) + [NEXT] + ticks(0x12C) + [keys(TAB), keys(DOWN), keys(ENTER)]
             + projects.steps + [NEXT, NEXT] + named("Tabbed") + [FINISH])],
             expect=[rule([(0xCD, words("budget"))], [(0x12C, projects)], name="Tabbed")]),
        Case("Wizard_ShiftTabDescription", "Rules", "\"sent directly to me\" ticked (a description with no value), "
             "Tab, and Shift+Tab round the page and the wizard's buttons into the description from the control after it: "
             "the description passes the focus on each way", [RuleSpec(steps=new() + [NEXT]
             + ticks(0xC8) + [keys(TAB), focus_is(0, "Wizard_ShiftTabDescription Tab")]
             + held(SHIFT, *[step for _ in range(9) for step in
                             (keys(TAB), focus_is(0, "Wizard_ShiftTabDescription Shift+Tab"))])
             + [NEXT] + ticks(0x12D) + [NEXT, NEXT]
             + named("Plain") + [FINISH])], expect=plain),
        Case("Description_ClickPlainText", "Rules", "a click on the rule description's text that isn't a value (its "
             "first line): nothing opens", [RuleSpec(steps=new() + [NEXT] + ticks(0xC8) + [_description_line(0),
                                                                                          _description_line(1)]
             + [NEXT] + ticks(0x12D) + [NEXT, NEXT] + named("Plain") + [FINISH])], expect=plain, check=no_messages),
        Case("Description_DragToOtherValue", "Rules", "\"with specific words in the subject\" and \"from people\" "
             "ticked, the button pressed on one value and let go on the other: the second's dialog opens",
             [RuleSpec(steps=new() + [NEXT] + ticks(0xCD, 0xCB) + [drag_between("specific words",
                                                                               "people or distribution list")]
                       + people(ALICE).steps + set_value("specific words", words("budget")) + [NEXT] + ticks(0x12D)
                       + [NEXT, NEXT] + named("Dragged") + [FINISH])],
             expect=[rule([(0xCB, people(ALICE)), (0xCD, words("budget"))], [DELETE_IT], name="Dragged")]),
        Case("Wizard_OwnButton_Pressed", "Rules", "the wizard's owner-drawn button (0x4001, left of Cancel) held "
             "down with the mouse and let go", [RuleSpec(steps=new() + [note_controls("Wizard_OwnButton page1"),
             hold_button(0x4001), note_controls("Wizard_OwnButton held"), release_button(0x4001),
             note_controls("Wizard_OwnButton released"), NEXT] + ticks(0xC8) + [NEXT] + ticks(0x12D) + [NEXT, NEXT]
             + named("Plain") + [FINISH])], expect=plain, check=_note_messages("Wizard_OwnButton_Pressed")),
        Case("Wizard_Tooltips", "Rules", "the mouse left on the wizard's controls (EnableToolTips): on its own "
             "button (0x4001) but moved off the wizard before the tip's delay; on 0x4001 for a second; on Next, on "
             "the first page's list and on a bare part of the wizard; on 0x4001 again and a key pressed; then left "
             "there past the tip's autopop delay. The tip \"Office Assistant\" shows each time the mouse rests on "
             "0x4001",
             [RuleSpec(steps=new() + [
                 hover(0x4001, pause=0.2), mouse_off_wizard, wait_(1), note_tip("left before the delay"),
                 hover(0x4001), wait_(1), note_tip("own button"),
                 hover(0x3024), wait_(1), note_tip("Next"),
                 hover(1001), wait_(1), note_tip("list"),
                 hover_bare_sheet, wait_(1), note_tip("bare sheet"),
                 hover(0x4001), wait_(1), keys(0x10), note_tip("Shift pressed"),
                 hover(0x3024), hover(0x4001), wait_(7), note_tip("autopop"),
                 NEXT] + ticks(0xC8) + [NEXT] + ticks(0x12D) + [NEXT, NEXT] + named("Plain") + [FINISH])],
             expect=plain, check=tips_shown(*[b"Office Assistant"] * 3)),
    ]


# ----- the custom action's registration (range2 B) -----------------------------------------------------------------

CUSTOM_ACTIONS = "SOFTWARE\\Microsoft\\Exchange\\Client\\Custom Actions"
ADCONTAC_VALUE = "AddSenderToContacts"


def registered(data: Optional[str]):
    """A step: the custom action's registration (HKLM\\...\\Custom Actions, "AddSenderToContacts") changed to `data`,
    or removed with None, as a user's setup or uninstall leaves it. The DLL's own path is put for "<dll>"."""
    def step(emu):
        from . import filesystem, registry

        key = next(k for k in registry.table(emu) if k[0] == 0x80000002 and k[1].lower() == CUSTOM_ACTIONS.lower())
        values = registry.table(emu)[key]
        name = next((n for n in values if n.lower() == ADCONTAC_VALUE.lower()), ADCONTAC_VALUE)
        if data is None:
            values.pop(name, None)
        else:
            text = data.replace("<dll>", filesystem.system_directory(emu) + "\\AdContac.DLL")
            values[name] = (1, text.encode("cp1252") + b"\0")  # REG_SZ
    return step


GOOD = "4.0;<dll>;1"
SELECT_CUSTOM_ACTION = b"Select Custom Action"


def closed_to(title: bytes):
    """A step: the windows over the one titled `title` closed with Escape, one at a time, as the user closes them."""
    def step(emu):
        from .o97corpus import _active

        if _active(emu).text != title:
            getattr(emu.on_idle, "steps", [])[0:0] = [keys(ESC), closed_to(title)]
    return step


def _custom_action_cases() -> List[Case]:
    from .o97corpus_df import again, value_rule

    cases: List[Case] = []
    chosen = custom_action()
    cases.append(Case("CustomAction_NoChoice", "Values", "Perform a custom action: OK in Select Custom Action with no "
                      "action chosen, which leaves the value unset; then chosen",
                      [value_rule(0x13F, Value([click(IDOK), again("a custom action")] + chosen.steps, chosen.expect))],
                      check=_note_messages("CustomAction_NoChoice")))
    cases.append(Case("CustomAction_Uninstalled", "Window", "a custom action chosen and the rule made; the action's "
                      "registration then removed, its value opened again in the window, and OK",
                      [value_rule(0x13F, chosen)],
                      [registered(None), select_rule(0), click_text(WINDOW_DESCRIPTION, "AddSenderToContacts"),
                       note_controls("CustomAction_Uninstalled dialog"), click(IDOK), registered(GOOD)],
                      check=_note_messages("CustomAction_Uninstalled")))
    for name, data, covers in [("BadLocation", "3.0;<dll>;1", "a registration for another version (\"3.0;...\")"),
                               ("BadLocation_NoSemicolon", "4.0<dll>;1", "\"4.0\" without the \";\" after it"),
                               ("MissingDll", "4.0;C:\\WINDOWS\\SYSTEM\\Missing.dll;1", "a DLL that isn't there"),
                               ("BadOrdinal", "4.0;<dll>;99", "an ordinal the DLL doesn't export")]:
        cases.append(Case(f"CustomAction_{name}", "Values", f"Perform a custom action, with {covers} registered "
                          "before the Rules Wizard opens: the action picked and Change... pressed, then whatever "
                          "opened closed and the dialog cancelled; the registration put right and the action chosen",
                          [value_rule(0x13F, Value([keys(DOWN), click(1904), mark, closed_to(SELECT_CUSTOM_ACTION),
                                                    click(IDCANCEL), registered(GOOD), again("a custom action")]
                                                   + chosen.steps, chosen.expect))],
                          start=[registered(data)] + RULES_WIZARD, check=_note_messages(f"CustomAction_{name}")))
    return cases


# ----- deferred action messages (range2 C) -------------------------------------------------------------------------
# The rules these start with are other cases' own copies, uploaded to the server by OK: 0x0133's ("sent directly to
# me", "assign it to the Business category", client-only: the server rule is an OP_DEFER_ACTION), Move_Personal's
# and Copy_Personal's (a folder in Personal Folders, which the server can't reach, so it leaves the OP_MOVE or
# OP_COPY in a deferred action message: MS-OXORULE 3.2.5.1.2) and Move_Customers' (a mailbox folder).

PR_RULE_PROVIDER = 0x6681001E  # PidTagRuleProvider, as exstore names it
DIRECT = {**DELIVERED, PR_MESSAGE_TO_ME: True}  # mail from outside, sent directly to Kim
OTHER_PROFILE = "0123456789ABCDEF0011223344556677"  # a profile GUID, as 32 hex digits, that isn't this profile's


def _kim_store(server):
    return server.store(next(m for m in server.mailboxes if m.alias == "kim"))


def _deferred(server) -> list:
    from . import exstore

    return list(_kim_store(server).special[exstore.SPECIAL.index("Deferred Action")].messages)


def delivered(provider: Optional[str] = None, subject: str = "Hello"):
    """A server_setup: mail from outside, sent directly to Kim, delivered while Outlook isn't running; the server's
    rules run on it. With `provider`, each deferred action message it left then names that provider
    (PR_RULE_PROVIDER), as another client's rule, or another profile's, would have."""
    def setup(server):
        server.deliver("kim", {**DIRECT, PR_SUBJECT: subject})
        if provider is not None:
            for dam in _deferred(server):
                dam.props[PR_RULE_PROVIDER] = provider
    return setup


def folder_gone(name: str):
    """A server_setup: the mailbox folder `name` (under Top of Information Store) deleted, as another client deletes
    it (RopDeleteFolder), then delivered()'s mail."""
    def setup(server):
        from . import exstore

        store = _kim_store(server)
        top = store.special[exstore.SPECIAL.index("Top of Information Store")]
        gone = next(f for f in top.children if f.name == name)

        def remove(f):
            for child in list(f.children):
                remove(child)
            store.folders.pop(f.fid, None)
        remove(gone)
        top.children.remove(gone)
        delivered()(server)
    return setup


def pst_folder_gone(name: str):
    """A profile_setup: the Personal Folders folder `name` deleted through MAPI, as Outlook's Delete does."""
    def setup(emu):
        from . import realmapi as rm

        rm.initialize(emu)
        session = rm.logon(emu, "Outlook")
        row = next(r for r in rm.stores(emu, session) if r[rm.PR_DISPLAY_NAME] == "Personal Folders")
        top = rm.ipm_subtree(emu, rm.open_store(emu, session, row[rm.PR_ENTRYID]))
        found = next(r for r in rm.subfolders(emu, top) if r[rm.PR_DISPLAY_NAME] == name)
        rm.delete_folder(emu, top, found[rm.PR_ENTRYID])
        rm.logoff(emu, session)
        rm.uninitialize(emu)
    return setup


def both(*setups: Callable) -> Callable:
    return lambda target: [s(target) for s in setups]


def no_transport_flags(emu) -> None:
    """A profile_setup: the profile without PR_PROFILE_TRANSPORT_FLAGS (0x66050003) in MAPI's global profile section
    ({13DBB0C8-AA05-101A-9BB0-00AA002FC45A}), as a hand-edited profile has it: the value removed from the section's
    registry key."""
    from . import registry

    for (root, path), values in registry.table(emu).items():
        if "13dbb0c8aa05101a9bb000aa002fc45a" in path.lower() and "\\profiles\\outlook\\" in path.lower():
            for name in [n for n in values if n.lower() == "00036605"]:  # as MAPI keeps it: type, then ID
                del values[name]


def arrives(subject: str):
    """A step: mail sent directly to Kim arriving at the server while Outlook runs, and Outlook settled after it
    (o97corpus.settled)."""
    def step(emu):
        from . import exchange, rpcrt4
        from .o97corpus import settled


        server = next(s for s in rpcrt4._servers(emu).values() if isinstance(s, exchange.ExchangeServer))
        server.deliver("kim", {**DIRECT, PR_SUBJECT: subject})
        return settled()
    return step


def _server_mail(emu):
    from . import exchange, rpcrt4

    return next(s for s in rpcrt4._servers(emu).values() if isinstance(s, exchange.ExchangeServer))


def mail_state(case: str, deferred_left: Optional[int] = None, mailbox=None, pst=None):
    """A check: with `deferred_left`, that many deferred action or error messages are left in the Deferred Action
    Folder; with `mailbox`, the mailbox's messages with a subject are these (folder, subject, categories); with
    `pst`, these Personal Folders folders hold these subjects ({folder: [subject, ...]})."""
    def check(emu, built: Built) -> List[str]:
        server = _server_mail(emu)
        store = _kim_store(server)
        keywords = store.names.get((PS_PUBLIC_STRINGS, 1, "Keywords"))
        mail = [(f.name, m.props.get(PR_SUBJECT), m.props.get(keywords << 16 | 0x101E) if keywords else None)
                for f in store.folders.values() for m in f.messages if m.props.get(PR_SUBJECT)]
        left = [(m.props.get(0x001A001E), m.props.get(PR_RULE_PROVIDER)) for m in _deferred(server)]
        _note(case, mail=mail, deferred=left, messages=built.messages, pst=_pst_mail(emu),
              windows=emu.state.get("result_windows"))
        problems = []
        if deferred_left is not None and len(left) != deferred_left:
            problems.append(f"{len(left)} deferred messages left, not {deferred_left}: {left}")
        if mailbox is not None and sorted(mail, key=repr) != sorted(mailbox, key=repr):
            problems.append(f"the mailbox holds {mail}, not {mailbox}")
        if pst is not None:
            held = dict((f, s) for f, s in _pst_mail(emu) if isinstance(s, list))
            problems += [f"Personal Folders' {f} holds {held.get(f)}, not {s}" for f, s in pst.items()
                         if held.get(f) != s]
        return problems
    return check


def _pst_mail(emu) -> list:
    """The messages in each folder of Personal Folders, by subject (read through Outlook's own MAPI session)."""
    from . import realmapi as rm

    try:
        session = rm.shared_session(emu)
        row = next(r for r in rm.stores(emu, session) if r[rm.PR_DISPLAY_NAME] == "Personal Folders")
        top = rm.ipm_subtree(emu, rm.open_store(emu, session, row[rm.PR_ENTRYID]))
        out = []
        for f in rm.subfolders(emu, top):
            folder_ = rm.open_entry(emu, rm.open_store(emu, session, row[rm.PR_ENTRYID]), f[rm.PR_ENTRYID])
            out.append((f[rm.PR_DISPLAY_NAME], [r.get(PR_SUBJECT) for r in rm.contents(emu, folder_)]))
        return out
    except Exception as exc:  # noqa: BLE001  (a note only)
        return [repr(exc)]


def _dam_cases() -> List[Case]:
    from .o97corpus_run import RULES_IN_ERROR, remember, remembered

    # Outlook opens Rules in Error as it starts: its rows kept, then its own Close, then the Rules Wizard
    after_errors = [settled(), remember, click(text=b"&Close")] + RULES_WIZARD
    from .o97corpus import _element_cases, _value_cases as value_cases, personal_folders_default
    from .o97corpus_run import downloaded

    def made(name):
        return next(c for c in _element_cases() + value_cases() if c.name == name)

    category = [expected(made("0x0133").rules[0])]
    personal = [expected(made("Move_Personal").rules[0])]
    copy_personal = [expected(made("Copy_Personal").rules[0])]
    customers = [expected(made("Move_Customers").rules[0])]

    def folder_gone_in_window(rules: List[dict]) -> List[dict]:
        """The rules as the window saves them once it has found their move's folder gone: turned off, with the
        folder emptied (RulesWizard §4)."""
        return [r | {"enabled": False, "values": {k: v | ({"folderName": ""} if "folderName" in v else {})
                                                  for k, v in r.get("values", {}).items()}} for r in rules]
    return [
        Case("DAM_OtherProvider", "Options", "DAM_Waiting with the deferred action message's provider the Inbox "
             "Assistant's (\"MSFT:TDX Rules\"): the Rules Wizard leaves it, and the mail gets no category; Exchange's "
             "own extension takes it, says \" The rule is too complex to be implemented.\" and deletes it", [],
             start=[settled()] + RULES_WIZARD, starts_with="0x0133", server_setup=delivered("MSFT:TDX Rules"),
             expect=category,
             check=every(mail_state("DAM_OtherProvider", 0, [("Inbox", "Hello", None)]),
                         shows("The rule is too complex to be implemented."))),
        Case("DAM_OtherProfile", "Options", "DAM_Waiting with the deferred action message's provider \"RuleOrganizer\" "
             "and another profile's GUID: Outlook leaves it, and the mail gets no category", [], starts_with="0x0133",
             server_setup=delivered("RuleOrganizer" + OTHER_PROFILE), expect=category,
             check=mail_state("DAM_OtherProfile", 1, [("Inbox", "Hello", None)])),
        Case("DAM_MoveToPersonal", "Options", "Outlook started with Move_Personal's rule (sent directly to me, move it "
             "to Archive in Personal Folders), uploaded; mail delivered while it wasn't running left a deferred action "
             "message with the OP_MOVE, which Outlook does as it starts", [], starts_with="Move_Personal",
             server_setup=delivered(), expect=personal,
             check=mail_state("DAM_MoveToPersonal", 0, [], {"Archive": ["Hello"]})),
        Case("DAM_CopyToPersonal", "Options", "DAM_MoveToPersonal with Copy_Personal's rule (move a copy to Archive): "
             "the OP_COPY", [], starts_with="Copy_Personal", server_setup=delivered(), expect=copy_personal,
             check=mail_state("DAM_CopyToPersonal", 0, [("Inbox", "Hello", None)], {"Archive": ["Hello"]})),
        Case("DAM_MoveFolderDeleted", "Options", "DAM_MoveToPersonal with Archive deleted from Personal Folders before "
             "Outlook starts: the move fails, the mail stays in the Inbox, and Outlook opens Rules in Error with "
             "\"Server-Requested Client Action\", \"  MoveCopy, Unable to create dest msg.\"", [],
             starts_with="Move_Personal", server_setup=delivered(), profile_setup=pst_folder_gone("Archive"),
             start=after_errors, expect=folder_gone_in_window(personal), expect_own=personal,
             check=every(mail_state("DAM_MoveFolderDeleted", 0, [("Inbox", "Hello", None)]),
                        remembered(RULES_IN_ERROR, rows=[["Server-Requested Client Action",
                                                          "  MoveCopy, Unable to create dest msg."]]))),
        Case("DAM_DeferredError", "Options", "Outlook started with Move_Customers' rule (sent directly to me, move it "
             "to Customers), uploaded; Customers deleted by another client and mail delivered: the server's move "
             "fails and it leaves a deferred error message, which Outlook shows in Rules in Error (the rule's name, "
             "\"Folder to move/copy to doesn't exist\") and deletes", [], starts_with="Move_Customers",
             server_setup=folder_gone("Customers"), start=after_errors, expect=folder_gone_in_window(customers), expect_own=customers,
             check=every(mail_state("DAM_DeferredError", 0, [("Inbox", "Hello", None)]),
                        remembered(RULES_IN_ERROR, rows=[["Value", "Folder to move/copy to doesn't exist"]]))),
        Case("DAM_RescanTwice", "Options", "Outlook started with 0x0133's rule and Personal Folders the default "
             "store; mail arrives twice while it runs, so it looks for deferred action messages again (the "
             "transport's flags it read the first time kept); both are downloaded to Personal Folders", [],
             start=[arrives("First"), *downloaded("First"), arrives("Second"), *downloaded("Second")] + RULES_WIZARD,
             starts_with="0x0133", profile_setup=personal_folders_default, expect=category,
             check=mail_state("DAM_RescanTwice", 0, [], {"Inbox": ["First", "Second"]})),
        Case("DAM_NoTransportFlags", "Options", "DAM_NotDefaultStore in a profile without PR_PROFILE_TRANSPORT_FLAGS in "
             "its global section: the transport doesn't download the mail to Personal Folders, and Outlook handles "
             "the deferred action message in the mailbox as it starts (the mail gets its category there)", [],
             start=[settled()] + RULES_WIZARD, starts_with="0x0133",
             profile_setup=both(personal_folders_default, no_transport_flags), server_setup=delivered(),
             expect=category,
             check=mail_state("DAM_NoTransportFlags", 0, [("Inbox", "Hello", ["Business"])], {"Inbox": []})),
    ]


def wait_(seconds: float):
    """A step that does nothing, followed by `seconds` of the machine's time: for a test about a delay (a tooltip's
    initial and autopop delays)."""
    def step(emu):
        pass

    step.pause = seconds
    return step

def cases() -> List[Case]:
    return (_wizard_cases() + _create_rule_cases() + _value_cases() + _window_cases() + _keyboard_cases()
            + _custom_action_cases() + _dam_cases())

