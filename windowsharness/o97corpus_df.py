"""More Outlook 97 corpus cases (windowsharness.o97corpus): the Rules Wizard window's own buttons and keys, and the edges of
the value dialogs: values refused and then given again, values set and then changed, dialogs cancelled.

Where Outlook refuses what was typed (a message box, or a beep), the case goes on as a user would, with a value
Outlook takes, so that each case still makes its files; the messages Outlook showed are checked (`shows`) and
kept in the corpus's list.
"""

from __future__ import annotations

from dataclasses import replace
from typing import Callable, List, Sequence

from .o97corpus import (ALT, BOB, COPY, DELETE, DELETE_IT, DOWN, ENTER, IDCANCEL, IDOK, IDYES, MAILBOX_PATH, MOVE_UP,
                        RENAME, RENAME_BOX, RULE_LIST, SENT_DIRECTLY, VACATION, WINDOW_DESCRIPTION, Case, Person,
                        RuleSpec, Value, _click_list_item, _control, click, click_text, custom_action, dates, defer,
                        expected, folder, form, importance, keys, people, pick, press, rename, replace_text,
                        rule_steps, select_rule, sensitivity, size, tick_box, words)
from .ruleswiz import DESCRIPTION

DELETE_KEY = 0x2E


def shows(*fragments: str) -> Callable:
    """A check: each of the messages, by a piece of its text, was shown."""
    def check(emu, built) -> List[str]:
        return [f"Outlook didn't say {f!r}" for f in fragments if not any(f in m for m in built.messages)]
    return check


def again(text: str) -> Callable:
    """A step: the value `text` clicked again in the new-rule wizard's rule description (an unset value shows its
    placeholder, such as "specific words"; a set one, what it was set to)."""
    return click_text(DESCRIPTION, text)


def value_rule(element: int, value: Value, event: str = "received") -> RuleSpec:
    """A rule holding `element` with its value, made as o97corpus's Values cases make theirs: a condition with no
    value and "delete it" (or, for sent messages, "where I am..." and "notify me...") round the element."""
    page = 0 if element < 0x12C else 1 if element < 0x1F4 else 2
    pages = [[], [], []]
    pages[page] = [(element, value)]
    if page != 0:
        pages[0] = [SENT_DIRECTLY] if event == "received" else [(0xDE, None)]
    if page != 1:
        pages[1] = [DELETE_IT] if event == "received" else [(0x13A, None)]
    return RuleSpec(*pages, event=event, name="Value")


IDNO = 7
PAB_FILE = "C:\\WINDOWS\\MAILBOX.PAB"


def personal_list(emu) -> None:
    """The profile with a Personal Address Book (MSPST32's own service), and in it a personal distribution list,
    Friends, of two one-off addresses, made through MAPI as its New Entry makes them."""
    from . import realmapi as rm

    rm.initialize(emu)
    rm.add_pab(emu, "Outlook", PAB_FILE)
    session = rm.logon(emu, "Outlook")
    rm.create_personal_list(emu, session, "Friends", [("Carol Smith", "SMTP", "carol@example.com"),
                                                      ("Dan Brown", "SMTP", "dan@example.com")])
    rm.logoff(emu, session)
    rm.uninitialize(emu)


# ----- D. the Rules Wizard window ----------------------------------------------------------------------------------

def _window_cases() -> List[Case]:
    a = RuleSpec([SENT_DIRECTLY], [DELETE_IT], name="First")
    b = RuleSpec([(0xCD, words("budget"))], [(0x137, importance(2))], name="Second")
    c = RuleSpec([(0xDE, None)], [(0x13A, None)], event="sent", name="Third")
    d = RuleSpec([(0xC9, None)], [DELETE_IT], name="Fourth")
    long_named = RuleSpec([SENT_DIRECTLY], [DELETE_IT], name="Alexandra Montgomery-Smith")

    def rule(spec, name=None, on=None):
        out = expected(spec)
        if name is not None:
            out["name"] = name
        if on is not None:
            out["enabled"] = on
        return out

    def refused_rename(index: int, typed_: str, then: str) -> List[Callable]:
        """Rename with `typed_`, which Outlook refuses ("The rule must have a name"), then `then`."""
        return (press(index, RENAME) + replace_text(RENAME_BOX, typed_) + [click(IDOK)]
                + replace_text(RENAME_BOX, then) + [click(IDOK)])

    def click_check_box(index: int):
        """A step: a rule's check box in the window's list clicked with the mouse (MFC's CCheckListBox toggles it
        when the click is within the box's width, plus 2, of the left edge)."""
        return lambda emu: _click_list_item(emu, _control(emu, RULE_LIST), index, x=4)

    alt_n = replace(b, steps=[keys(ALT, ord("N"))] + rule_steps(b)[1:])  # the window's accelerator for New...
    return [
        Case("Window_Rename_Empty", "Window", "a rule renamed to nothing: \"The rule must have a name\", and then "
             "renamed", [a, b], refused_rename(1, "", "Renamed"), [rule(b), rule(a, "Renamed")],
             check=shows("The rule must have a name")),
        Case("Window_Rename_Spaces", "Window", "a rule renamed to spaces alone: \"The rule must have a name\", and "
             "then renamed", [a, b], refused_rename(1, "   ", "Renamed"), [rule(b), rule(a, "Renamed")],
             check=shows("The rule must have a name")),
        Case("Window_Rename_LeadingSpace", "Window", "a rule renamed to a name starting with spaces, kept as typed",
             [a, b], rename(1, "  Leading"), [rule(b), rule(a, "  Leading")]),
        Case("Window_Delete_LongName", "Window", "a rule with a name of more than 22 characters deleted: the "
             "question shortens the name", [long_named, b], press(1, DELETE), [rule(b)],
             check=shows('Delete rule "')),
        Case("Window_MoveUp_Fourth", "Window", "the fourth of four rules moved up", [a, b, c, d], press(3, MOVE_UP),
             [rule(d), rule(c), rule(a), rule(b)]),
        Case("Window_Rename_Third", "Window", "the third rule renamed", [a, b, c], rename(2, "Renamed"),
             [rule(c), rule(b), rule(a, "Renamed")]),
        Case("Window_Copy_Third", "Window", "the third rule copied eight times in a row: the window's list of rules "
             "takes more room for its eleventh", [a, b, c], press(2, COPY) * 8,
             [rule(c), rule(b), rule(a)] + [rule(a, "Copy of First", False)] * 8),
        Case("Window_EditValue", "Window", "a value changed in the window's own rule description: the words of the "
             "top rule", [a, b], [select_rule(0), click_text(WINDOW_DESCRIPTION, "budget")]
             + replace_text(2701, "forecast") + [click(IDOK)],
             [rule(replace(b, conditions=[(0xCD, words("forecast"))])), rule(a)]),
        Case("Window_TurnOff_Click", "Window", "a rule turned off with a mouse click on its check box", [a, b],
             [click_check_box(0)], [rule(b, on=False), rule(a)]),
        Case("Window_AltN", "Window", "New... by the window's accelerator, Alt+N", [alt_n], None, [rule(b)]),
        Case("Window_DelKey", "Window", "Delete by its key, Del", [a, b], [select_rule(1), keys(DELETE_KEY)],
             [rule(b)]),
    ]


# ----- F. the value dialogs ----------------------------------------------------------------------------------------

def _value_cases() -> List[Case]:
    cases: List[Case] = []

    def add(name: str, covers: str, element: int, steps: List[Callable], expect: dict, event: str = "received",
            messages: Sequence[str] = (), before: Sequence[Callable] = ()):
        value = Value(list(steps), expect, list(before))
        cases.append(Case(name, "Values", covers, [value_rule(element, value, event)],
                          check=shows(*messages) if messages else None))

    # Categories (dialog 2308)
    add("Categories_Empty", "Categories: nothing typed, refused (\"The message category must have a description\"); "
        "then Business", 0xD7, replace_text(1801, "") + [click(IDOK)] + replace_text(1801, "Business") + [click(IDOK)],
        {"rawCategories": "Business"}, messages=["The message category must have a description"])
    add("Categories_Semicolons", "Categories: \";;\", which tidies to nothing and leaves the value unset; then "
        "Business", 0xD7, replace_text(1801, ";;") + [click(IDOK), again("category")] + replace_text(1801, "Business")
        + [click(IDOK)], {"rawCategories": "Business"})

    # Flag message (dialog 2316): the flag's text, and its days
    def flag_then(first: List[Callable], then: List[Callable]) -> List[Callable]:
        return first + [click(IDOK)] + then + [click(IDOK)]

    add("Flag_Blank", "Flag message: the flag emptied, refused (\"The message flag must have a description\"); then "
        "Follow up", 0x131, flag_then(replace_text(1700, ""), [pick(1700, 2)]), {"action": "Follow up", "days": 1},
        messages=["The message flag must have a description"])
    add("Flag_LeadingSpace", "Flag message: a flag typed with a space before it", 0x131,
        replace_text(1700, " Call back") + replace_text(2603, "1") + [click(IDOK)], {"action": " Call back", "days": 1})
    for name, text, covers in [("DaysLetter", "1a", "a letter in the days"),
                               ("DaysHuge", "9999999999", "more days than an int holds"),
                               ("366Days", "366", "366 days")]:
        add(f"Flag_{name}", f"Flag message: {covers}, refused (\"Please enter a whole number between 0 and 365.\"); "
            "then 1 day", 0x131, flag_then([pick(1700, 2)] + replace_text(2603, text), replace_text(2603, "1")),
            {"action": "Follow up", "days": 1}, messages=["Please enter a whole number between 0 and 365."])

    # Values set and then opened again, and changed
    add("Flagged_Reopen", "Flagged for: Follow up, then opened again and changed to Call", 0xD0,
        [pick(1700, 3), click(IDOK), again("Follow up"), pick(1700, 1), click(IDOK)], {"action": "Call"})
    add("Flag_Reopen", "Flag message: Follow up in 3 days, then opened again and changed to Call in 5", 0x131,
        [pick(1700, 2)] + replace_text(2603, "3") + [click(IDOK), again("Follow up within 3 days"), pick(1700, 0)]
        + replace_text(2603, "5") + [click(IDOK)], {"action": "Call", "days": 5})
    names = ["Normal", "Personal", "Private", "Confidential"]
    for i in (1, 2, 3):
        add(f"Sensitivity_Reopen{names[i]}", f"Marked as sensitivity: {names[i]}, then opened again (it shows "
            f"{names[i]}) and OK", 0xD3, sensitivity(i).steps + [again(names[i].lower()), click(IDOK)],
            {"rawSensitivity": i})
    for i, text in ((0, "Low"), (2, "High")):
        add(f"Importance_Reopen{text}", f"Marked as importance: {text}, then opened again (it shows {text}) and OK",
            0xD2, importance(i).steps + [again(f"{text.lower()} importance"), click(IDOK)], {"rawImportance": i})
    both = dates(("1/1/97", 35431.0), ("12/31/97", 35795.0))
    add("Dates_Reopen", "Date received: after and before, then opened again (it shows both) and OK", 0xE1,
        both.steps + [again("after 1/1/97 and before 12/31/97"), click(IDOK)], both.expect)
    add("CustomAction_Again", "Perform a custom action: chosen, then opened again and OK", 0x13F,
        custom_action().steps + [again("AddSenderToContacts"), click(IDOK)], custom_action().expect)
    add("Move_Twice", "Move it to: Projects, then opened again and changed to Customers", 0x12C,
        folder(MAILBOX_PATH + ["Projects"]).steps + [again("Projects")] + folder(MAILBOX_PATH + ["Customers"]).steps,
        {"folderName": "Customers"})

    # Choosers cancelled: the value stays unset, and is then chosen
    add("From_Cancel", "From: the address book cancelled, then Bob Jones chosen", 0xCB,
        [click(text=b"Cancel"), again("people or distribution list")] + people(BOB).steps,
        {"displayNames": [BOB.name]})
    add("Move_Cancel", "Move it to: the folder chooser cancelled, then Projects chosen", 0x12C,
        [click(IDCANCEL), again("specified")] + folder(MAILBOX_PATH + ["Projects"]).steps, {"folderName": "Projects"})
    add("Form_Cancel", "Uses the form: the form chooser cancelled, then Vacation Request chosen", 0xE4,
        [click(IDCANCEL), again("(form name)")] + form(VACATION).steps,
        {"name": VACATION.name, "messageClass": VACATION.message_class})

    # Folders
    add("Move_StoreTop", "Move it to: the top of the mailbox itself", 0x12C, folder(MAILBOX_PATH).steps,
        {"folderName": MAILBOX_PATH[0]})

    def announcements(emu):
        """A public folder, Announcements, in All Public Folders, that Kim may read but doesn't own
        (PidTagMemberRights ReadAny | FolderVisible, MS-OXCPERM 2.2.7): the server's PidTagAccess for it has Read
        and not Modify."""
        from . import exstore
        from .o97corpus import world

        server = world()[1]
        public = server.public_store()
        if not any(f.props.get(exstore.PR_DISPLAY_NAME) == "Announcements" for f in public.folders.values()):
            made = public.folder("Announcements", public.special[1])
            made.permissions = {"kim": exstore.RIGHTS_READ_ANY | exstore.RIGHTS_FOLDER_VISIBLE,
                                "": exstore.RIGHTS_READ_ANY | exstore.RIGHTS_FOLDER_VISIBLE}
    add("Move_NoRights", "Move it to: a public folder Kim may only read, refused (\"You don't have appropriate "
        "permissions for this folder.\"); then Projects", 0x12C,
        folder(["Public Folders", "All Public Folders", "Announcements"]).steps + [again("specified")]
        + folder(MAILBOX_PATH + ["Projects"]).steps, {"folderName": "Projects"},
        messages=["You don't have appropriate permissions for this folder."], before=[announcements])

    # Words (dialog 2317): nothing typed is as Cancel
    add("Words_EmptyOK", "Specific words: OK with nothing typed, which leaves the value unset; then report", 0xCD,
        replace_text(2701, "") + [click(IDOK), again("specific words")] + words("report").steps, {"value": "report"})

    # Message Size (dialog 2315): its boxes take six digits at most, and digits alone; at most below at least
    add("Size_Letter", "Size: \"1a0\" typed at least, whose letter is refused with a beep, and 100 at most", 0xE0,
        replace_text(2502, "1a0") + replace_text(2505, "100") + [click(IDOK)], {"minimum": 10, "maximum": 100})
    add("Size_SevenDigits", "Size: seven digits typed at most, whose last is refused with a beep", 0xE0,
        replace_text(2502, "1") + replace_text(2505, "1234567") + [click(IDOK)], {"minimum": 1, "maximum": 123456})
    add("Size_MostBelowLeast", "Size: at least 500 and at most 100, refused (\"Please enter an integer between 500 "
        "and 999999.\"); then at most 1000", 0xE0, size(500, 100).steps + replace_text(2505, "1000") + [click(IDOK)],
        {"minimum": 500, "maximum": 1000}, messages=["Please enter an integer between"])

    # Deferred Delivery (dialog 2310): refused, then 30; or kept as Outlook reads it
    for name, text, message in [("Letters", "abc", "Please enter a positive integer."),
                                ("Minus", "-5", "Please enter an integer between 1 and 120."),
                                ("Huge", "99999999999", "Please enter an integer between 1 and 120."),
                                ("0", "0", "Please enter an integer between 1 and 120."),
                                ("121", "121", "Please enter an integer between 1 and 120.")]:
        add(f"Defer_{name}", f"Defer delivery: \"{text}\", refused (\"{message}\"); then 30", 0x13E,
            replace_text(2001, text) + [click(IDOK)] + defer(30).steps, {"minutes": 30}, "sent", [message])
    add("Defer_Trailing", "Defer delivery: \"30 min\", a word after the number, refused (\"Please enter a positive "
        "integer.\"); then 30", 0x13E, replace_text(2001, "30 min") + [click(IDOK)] + defer(30).steps, {"minutes": 30},
        "sent", ["Please enter a positive integer."])
    add("Defer_Plus", "Defer delivery: \"+5\", taken as 5", 0x13E, replace_text(2001, "+5") + [click(IDOK)],
        {"minutes": 5}, "sent")
    add("Defer_Spaces", "Defer delivery: \" 30 \", taken as 30", 0x13E, replace_text(2001, " 30 ") + [click(IDOK)],
        {"minutes": 30}, "sent")

    # Date Received (dialog 2318)
    after_box, after_date, before_box, before_date = 2801, 2803, 2805, 2807
    add("Dates_Invalid", "Date received: \"someday\" after, refused (\"Please enter a valid date.\"); then 3/15/97",
        0xE1, [tick_box(after_box)] + replace_text(after_date, "someday") + [click(IDOK)]
        + replace_text(after_date, "3/15/97") + [click(IDOK)], {"hasAfter": True, "hasBefore": False, "after": 35504.0},
        messages=["Please enter a valid date."])
    add("Dates_Reversed", "Date received: before earlier than after, refused (\"Please enter a date in the 'Before' "
        "box that is after\"); then before 12/31/98", 0xE1, dates(("12/31/97", 35795.0), ("1/1/97", 35431.0)).steps[:-1]
        + [click(IDOK)] + replace_text(before_date, "12/31/98") + [click(IDOK)],
        {"hasAfter": True, "hasBefore": True, "after": 35795.0, "before": 36160.0},
        messages=["Please enter a date in the 'Before' box that is after"])
    add("Dates_Untick", "Date received: after ticked and typed, then unticked; before 12/31/97", 0xE1,
        [tick_box(after_box)] + replace_text(after_date, "1/1/97") + [tick_box(after_box), tick_box(before_box)]
        + replace_text(before_date, "12/31/97") + [click(IDOK)], {"hasAfter": False, "hasBefore": True, "before": 35795.0})
    add("Dates_UntickBefore", "Date received: after 1/1/97, and before ticked and typed, then unticked", 0xE1,
        [tick_box(after_box)] + replace_text(after_date, "1/1/97") + [tick_box(before_box)]
        + replace_text(before_date, "12/31/97") + [tick_box(before_box), click(IDOK)],
        {"hasAfter": True, "hasBefore": False, "after": 35431.0})
    add("Dates_Weekday", "Date received: \"Mon 3/17/97\", a weekday before the date", 0xE1,
        [tick_box(after_box)] + replace_text(after_date, "Mon 3/17/97") + [click(IDOK)],
        {"hasAfter": True, "hasBefore": False, "after": 35506.0})
    add("Dates_Trailing", "Date received: \"3/17/97 xyz\", a word after the date", 0xE1,
        [tick_box(after_box)] + replace_text(after_date, "3/17/97 xyz") + [click(IDOK)],
        {"hasAfter": True, "hasBefore": False, "after": 35506.0})
    add("Dates_Feb29", "Date received: 2/29/96, then opened again and OK", 0xE1,
        dates(("2/29/96", 35124.0), None).steps + [again("after 2/29/96"), click(IDOK)],
        {"hasAfter": True, "hasBefore": False, "after": 35124.0})
    add("Dates_1901", "Date received: 1/1/1901", 0xE1, dates(("1/1/1901", 367.0), None).steps,
        {"hasAfter": True, "hasBefore": False, "after": 367.0})
    add("Dates_1900", "Date received: 1/1/1900", 0xE1, dates(("1/1/1900", 2.0), None).steps,
        {"hasAfter": True, "hasBefore": False, "after": 2.0})
    add("Dates_Before1900", "Date received: after 12/1/1899 and before 12/15/1899, both before OLE's day 0 "
        "(12/30/1899), refused (\"Please enter a date in the 'Before' box that is after 12/1/99 .\", and so is "
        "1/1/1900); then before 1/1/2000, which is taken", 0xE1,
        dates(("12/1/1899", -29.0), ("12/15/1899", -15.0)).steps + replace_text(before_date, "1/1/2000")
        + [click(IDOK)], {"hasAfter": True, "hasBefore": True, "after": -29.0, "before": 36526.0},
        messages=["Please enter a date in the 'Before' box that is after 12/1/99 ."])
    add("Dates_Year10000", "Date received: 1/1/10000 after, which Outlook takes without a message, keeping the date "
        "the box had", 0xE1, [tick_box(after_box)] + replace_text(after_date, "1/1/10000") + [click(IDOK)],
        {"hasAfter": True, "hasBefore": False})

    # A personal distribution list (the Personal Address Book's): Outlook asks, in a dialog of its own (Add Personal
    # Distribution List, whose buttons are IDYES and IDNO), whether to use its members instead
    friends = Person("Personal Address Book", "Fri", "Friends")

    def answer_list(button: int):
        """A step: the question's text (its edit box, 3000) kept with Outlook's messages, and the button clicked."""
        def step(emu):
            from . import user32

            emu.messages.append(user32.windows(emu)[_control(emu, 3000)].text.decode("cp1252"))
            click(button)(emu)
        return step

    for answer, members, then in ((IDYES, ["Carol Smith", "Dan Brown"], []),
                                  (IDNO, [BOB.name], [again("people or distribution list")] + people(BOB).steps)):
        name = "Yes" if answer == IDYES else "No"
        covers = ("its members are used" if answer == IDYES else "the value is left unset, and Bob Jones is then "
                  "chosen")
        value = Value(people(friends).steps + [answer_list(answer)] + then, {"displayNames": members})
        cases.append(Case(f"From_PersonalList_{name}", "Values", "From: a personal distribution list, Friends, "
                          f"answered {name} to \"'Friends' is a personal distribution list that may not be used with "
                          f"this feature\": {covers}", [value_rule(0xCB, value)],
                          check=shows("is a personal distribution list"), profile_setup=personal_list))

    # Select Custom Action (dialog 2309): Change... twice
    add("CustomAction_ChangeTwice", "Perform a custom action: its Change... dialog opened twice", 0x13F,
        [keys(DOWN), click(1904), keys(DOWN), keys(ENTER), click(1904), keys(DOWN), keys(ENTER), click(IDOK)],
        custom_action().expect)
    return cases


def cases() -> List[Case]:
    return _window_cases() + _value_cases()
