"""Outlook 98's third round (o98corpus_r3): making rules in the new-rule wizard, Create Rule, and the Rules Wizard
window's buttons."""

from __future__ import annotations

from dataclasses import replace
from typing import List

from . import o97corpus as c, o97corpus_bc as bc
from .o97corpus import (Case, DELETE_IT, RuleSpec, SENT_DIRECTLY, Value, categories, click, expected, folder, keys,
                        people, words)
from .o97corpus_bc import BACK, FINISH, IDNO, NEXT, messages_shown, named, no_message, rule, set_value, ticks
from .o97corpus_file import every
from .o98corpus import menu_item, open_menu, row_runs
from .o98corpus_r1 import MAILBOX_PATH, plain
from .o98corpus_r2 import FLAG_REQUEST, KEYWORDS, Mail, PR_FLAG_STATUS, PR_IMPORTANCE, PR_SENSITIVITY
from .o98corpus_r3 import (ARRIVE, ASSIGN_CONTENT, ASSIGN_SENT, DELETE_CONVERSATION, FLAG_FROM, MOVE_CONTENT, MOVE_FROM,
                           MOVE_SENT, NOTIFY_IMPORTANT, NOT_SET, SENT, STOP_ALL, W, new, noting, pick_type)

PROJECTS = MAILBOX_PATH + ["Projects"]
STOP = 0x0142
EVERY_MESSAGE, NO_ACTION = bc.EVERY_MESSAGE, bc.NO_ACTION
TYPE_CHANGE = "Changing the template will discard previously specified information."
DISCARD = "Any changes made to this rule are not yet saved; do you really wish to discard these changes?"


def quiet(emu, built) -> List[str]:
    """A check: Outlook showed no message but the one that says a rule is client-only."""
    return [f"Outlook said {m!r}" for m in built.messages if "is a client-only rule" not in m]


# ----- the types of rule on the first page ---------------------------------------------------------------------------

# Each type of rule but the first two, which start with nothing: its index in the list, the event it sets, and the
# elements it starts with, each with the text its value shows in the description and the value to fill in
def _types():
    person, budget = (lambda: people(c.BOB)), (lambda: words("budget"))
    move, business = (lambda: folder(PROJECTS)), (lambda: categories("Business", "Business"))
    who = "people or distribution list"
    return [
        (MOVE_FROM, "MoveFromSomeone", "received", [(0xCB, who, person)], [(0x12C, "specified", move)]),
        (NOTIFY_IMPORTANT, "NotifyImportant", "received", [(0xC8, None, None), (0xD2, None, None)],
         [(0x130, "a specific message", lambda: c.message("Important mail"))]),
        (MOVE_CONTENT, "MoveContent", "received", [(0xCF, "specific words", budget)], [(0x12C, "specified", move)]),
        (DELETE_CONVERSATION, "DeleteConversation", "received", [(0xCD, "specific words", budget)],
         [(0x12D, None, None)]),
        (FLAG_FROM, "FlagFromSomeone", "received", [(0xCB, who, person)],
         [(0x131, "action in a number of days", lambda: plain(0x131))]),
        (ASSIGN_SENT, "AssignSent", "sent", [(0xCC, who, person)], [(0x133, "category", business)]),
        (ASSIGN_CONTENT, "AssignContent", "received", [(0xCF, "specific words", budget)],
         [(0x133, "category", business)]),
        (MOVE_SENT, "MoveSent", "sent", [(0xCC, who, person)], [(0x139, "specified", move)]),
        (STOP_ALL, "StopAll", "received", [], [(STOP, None, None)]),
    ]


def type_cases() -> List[Case]:
    cases = []
    for index, name, event, conditions, actions in _types():
        spec = bc.template_rule(index, event, conditions, actions, f"Type {name}", new=new)
        expect = expected(spec)
        if index == NOTIFY_IMPORTANT:  # "marked as high importance" is set by the type
            expect["values"]["0x00D2"] = {"rawImportance": 2}
        cases.append(Case(f"Type_{name}", "Rules", f"a rule of the first page's type #{index}, the values it leaves "
                          "unset filled in", [spec], expect=[expect]))
    return cases


# ----- the wizard's pages --------------------------------------------------------------------------------------------

def saved_nothing(emu, built) -> List[str]:
    """A check: Outlook's own rules file, as own_file noted it at two points, was the same at both."""
    noted = emu.state.get("noted", {})
    return [] if "own_after" in noted and noted.get("own_before") == noted["own_after"] else [
        "Outlook wrote its own rules file"]


def own_file(emu):
    """What Outlook's own rules file holds now, as hex, or None when there is none."""
    data = emu.files.get(c.current().rules_file.upper())
    return None if data is None else bytes(data).hex()


def _page_cases() -> List[Case]:
    """Outlook 97's cases for the wizard's pages (o97corpus_bc.page_cases) in Outlook 98's wizard, and Outlook 98's
    own."""
    cases = bc.page_cases(new=new, move_from=MOVE_FROM, not_set=NOT_SET, no_category="category", mailbox=MAILBOX_PATH)
    plain_rule = [rule([SENT_DIRECTLY], [DELETE_IT], name="Plain")]
    first = RuleSpec([SENT_DIRECTLY], [DELETE_IT], name="First")

    def add(name, covers, steps, expect, answers=None, check=None, rules=()):
        cases.append(Case(name, "Rules", covers, list(rules) + [RuleSpec(steps=steps)], expect=expect,
                          answers=answers or {}, check=check))

    made = new() + [NEXT] + ticks(0xC8) + [NEXT] + ticks(0x12D) + [NEXT] + ticks(0x1F5)
    valued = new() + [NEXT] + ticks((0xCD, words("budget"))) + [NEXT] + ticks(0x12D)
    sent = [NEXT] + ticks(0xDE) + [NEXT] + ticks(0x13A) + [NEXT, NEXT] + named("Sent") + [FINISH]
    sent_rule = [rule([(0xDE, None)], [(0x13A, None)], event="sent", name="Sent")]
    # Another type of rule picked after the rule was begun. Outlook asks only when the rule holds a value that was
    # filled in and the type picked holds none (0x6E78C44D-0x6E78C461)
    add("Type_ToSent", "a condition, an action and an exception with no values ticked, < Back to the first page and "
        "\"Check messages after sending\" picked: the rule is emptied without a question, and made again for sent "
        "messages", made + [BACK, BACK, BACK] + pick_type(SENT) + sent, sent_rule, check=quiet)
    add("Type_ToAnother", "a condition ticked, < Back and \"Delete a conversation\" picked: the type's elements take the "
        "condition's place without a question", new() + [NEXT] + ticks(0xC8) + [BACK] + pick_type(DELETE_CONVERSATION)
        + [NEXT] + set_value("specific words", words("budget")) + [NEXT, NEXT, NEXT] + named("Conversation")
        + [FINISH], [rule([(0xCD, words("budget"))], [DELETE_IT], name="Conversation")], check=quiet)
    add("Type_ToSent_Yes", "\"with budget in the subject\" and an action ticked, < Back and \"Check messages after "
        "sending\" picked: Yes to \"Changing the template will discard previously specified information...\"",
        valued + [BACK, BACK] + pick_type(SENT) + sent, sent_rule, check=messages_shown(TYPE_CHANGE))
    add("Type_ToSent_No", "\"with budget in the subject\" and an action ticked, < Back and \"Check messages after "
        "sending\" picked: No, and the rule is kept", valued + [BACK, BACK] + pick_type(SENT)
        + [NEXT, NEXT, NEXT, NEXT] + named("Plain") + [FINISH],
        [rule([(0xCD, words("budget"))], [DELETE_IT], name="Plain")], answers={TYPE_CHANGE: IDNO},
        check=messages_shown(TYPE_CHANGE))
    add("Type_Same", "\"with budget in the subject\" ticked, < Back and the type already picked clicked again: the rule "
        "is kept", valued + [BACK, BACK] + pick_type(ARRIVE) + [NEXT, NEXT, NEXT, NEXT] + named("Plain") + [FINISH],
        [rule([(0xCD, words("budget"))], [DELETE_IT], name="Plain")], check=quiet)
    # Finish with nothing ticked, on the first two pages
    only_action = every(messages_shown(NO_ACTION, "client-only rule"), no_message(EVERY_MESSAGE))
    empty = [rule(name="after the message arrives")]
    add("Finish_Page1_Empty", "New and Finish at once: only \"This rule does not specify an action...\" (Yes)",
        new() + [FINISH], empty, check=only_action)
    add("Finish_Conditions_Empty", "New, Next and Finish with nothing ticked: only \"This rule does not specify an "
        "action...\" (Yes)", new() + [NEXT, FINISH], empty, check=only_action)
    add("Finish_Sent_Empty", "\"Check messages after sending\" and Finish at once", new(SENT) + [FINISH],
        [rule(event="sent", name="after I send the message")], check=only_action)
    add("Finish_Unset_Off", "the first type with values (\"Move new messages from someone\"), \"Turn on this rule\" "
        "can't be reached with a value unset: Finish on the first page refused, Cancel", new(MOVE_FROM)
        + [FINISH, click(c.IDCANCEL)], [expected(first)], check=messages_shown(NOT_SET), rules=[first])
    add("Next_Unset_Exception", "\"except if from people\" ticked on the exceptions page and Next before it is set: "
        "refused, then set", new() + [NEXT] + ticks(0xC8) + [NEXT] + ticks(0x12D) + [NEXT] + ticks(0x1F7) + [NEXT]
        + set_value("people or distribution list", people(c.BOB)) + [NEXT] + named("Exception") + [FINISH],
        [rule([SENT_DIRECTLY], [DELETE_IT], [(0x1F7, people(c.BOB))], name="Exception")],
        check=messages_shown(NOT_SET))
    add("Finish_LaterUnset", "\"Move new messages from someone\" with its person set, then Finish on the conditions "
        "page while the folder isn't: refused, then the folder set", new(MOVE_FROM) + [NEXT]
        + set_value("people or distribution list", people(c.BOB)) + [FINISH, NEXT]
        + set_value("specified", folder(PROJECTS)) + [NEXT, NEXT] + named("From") + [FINISH],
        [rule([(0xCB, people(c.BOB))], [(0x12C, folder(PROJECTS))], name="From")], check=messages_shown(NOT_SET))
    # Stop processing more rules in a rule whose condition the server can't test: asked by the window's OK
    stop_all = "This client rule has a condition that applies to all messages.  The action 'stop processing more rules' will prevent all remaining server rules from firing."
    business = categories("Business", "Business")
    for answer, name in ((c.IDYES, "Yes"), (IDNO, "No")):
        spec = RuleSpec([(0xD7, business)], [DELETE_IT, (STOP, None)], name="Stop")
        then = [] if answer == c.IDYES else [click(c.MODIFY), NEXT, NEXT] + ticks(STOP) + [NEXT, NEXT, FINISH]
        cases.append(Case(
            f"Stop_ClientCondition_{name}", "Rules", "\"assigned to Business\", which the server's rule can't test, with "
            f"\"stop processing more rules\": the window's OK asks about the server's rules, and {name}"
            + ("" if not then else ", which goes back to the window; then the action unticked and OK"), [spec],
            [click(c.IDOK)] + then + [click(c.IDOK)] * bool(then) + W,
            [expected(spec if not then else replace(spec, actions=[DELETE_IT]))],
            answers={"will prevent all remaining server rules": answer}, check=messages_shown(stop_all)))
    add("Stop_ClientAction", "a client-only rule for every message with \"stop processing more rules\": only the "
        "question about every message is asked", new() + [NEXT, NEXT] + ticks((0x133, business), STOP) + [NEXT, NEXT]
        + named("Stop") + [FINISH], [rule([], [(0x133, business), (STOP, None)], name="Stop")],
        check=every(messages_shown(EVERY_MESSAGE), no_message("will prevent all remaining")))
    # Cancel on each page: nothing is asked, and no rule is added
    walk = [[], [NEXT], ticks(0xC8) + [NEXT], ticks(0x12D) + [NEXT], ticks(0x1F5) + [NEXT] + named("Gone")]
    for page, label in enumerate(("Types", "Conditions", "Actions", "Exceptions", "Last")):
        steps = new() + [s for part in walk[:page + 1] for s in part]
        add(f"Cancel_{label}", f"Cancel on the wizard's page {page + 1}, after the pages before it were filled in: "
            "nothing is asked and no rule is added", steps + [click(c.IDCANCEL)], [expected(first)],
            check=quiet, rules=[first])
    # Back from the last page to the first and on again, with the rule turned off on the way
    add("Back_ToFirst_Off", "\"Turn on this rule\" cleared and a name typed, < Back to the first page, Next to the last "
        "again and Finish: the elements and the name are kept, and the box is ticked again", made + [NEXT] + named("Kept")
        + [click(c.TURN_ON), BACK, BACK, BACK, BACK, NEXT, NEXT, NEXT, NEXT, FINISH],
        [rule([SENT_DIRECTLY], [DELETE_IT], [(0x1F5, None)], name="Kept")])
    return cases


def _name_cases() -> List[Case]:
    """The name Outlook gives a rule when none is typed, and names typed."""
    def add(name, covers, spec, expect=None, check=None, rules=()):
        cases.append(Case(name, "Rules", covers, list(rules) + [spec], expect=expect, check=check))

    cases: List[Case] = []
    business = categories("Business", "Business")
    bob = people(c.BOB)
    for label, conditions, actions, exceptions, event, default in [
            ("Plain", [SENT_DIRECTLY, (0xCD, words("budget"))], [DELETE_IT], [], "received", "sent directly to me"),
            ("Words", [(0xCD, words("budget"))], [DELETE_IT], [], "received", "budget"),
            ("Person", [(0xCB, bob), (0xD7, business)], [DELETE_IT], [], "received", "Bob Jones"),
            ("People", [(0xCB, people(c.BOB, c.TEAM))], [DELETE_IT], [], "received", None),
            ("Category", [(0xD7, business)], [DELETE_IT], [], "received", "Business"),
            ("LongWords", [(0xCD, words("w" * 300))], [DELETE_IT], [], "received", None),
            ("Action", [], [DELETE_IT, (STOP, None)], [(0x1F4, None)], "received", "delete it"),
            ("Folder", [], [(0x12C, folder(PROJECTS))], [], "received", None),
            ("Exception", [], [], [(0x1F4, None)], "received", None),
            ("Sent", [], [(0x13A, None)], [], "sent", "notify me when it is read")]:
        spec = RuleSpec(conditions, actions, exceptions, event=event, expect_name=default)
        add(f"Name_Default_{label}", "the name Outlook gives a rule", spec)
    first = RuleSpec([SENT_DIRECTLY], [DELETE_IT], name="Same")
    second = RuleSpec([(0xCD, words("budget"))], [DELETE_IT], name="Same")
    add("Name_Duplicate", "two rules with one name: both are kept, and nothing is asked", second,
        check=quiet, rules=[first])
    long_name = RuleSpec([SENT_DIRECTLY], [DELETE_IT], name="N" * 300)
    add("Name_300", "a name of 300 characters typed: the first 256 are kept", long_name,
        expect=[expected(long_name) | {"name": "N" * 256}])
    add("Name_AccentsEuro", "a name outside ASCII", RuleSpec([SENT_DIRECTLY], [DELETE_IT], name="Règle spéciale €"))
    reserved = RuleSpec([SENT_DIRECTLY], [DELETE_IT], name="#NET FOLDERS#")
    cases.append(Case("Name_Reserved", "Rules", "a rule named #NET FOLDERS#, the name of Outlook's own rule: Outlook "
                      "takes it for its own rule, and turns it off in its own copy", [reserved],
                      expect_own=[expected(reserved) | {"enabled": False}]))
    add("Off", "a rule with \"Turn on this rule\" cleared", RuleSpec([SENT_DIRECTLY], [DELETE_IT], name="Off", on=False))
    return cases


# ----- Create Rule ---------------------------------------------------------------------------------------------------

# The message opened from the Inbox (Home, Enter), and Actions > Create Rule... in its window: the wizard opens at its
# second page. Once it has finished, Escape closes the message and the Rules Wizard is opened.
CREATE = [keys(c.HOME), keys(c.ENTER), open_menu(b"Actions"), menu_item(b"Create Rule...")]
AFTER_CREATE = [keys(c.ESC)] + W
SUBJECT = "Budget review"


def offered(emu) -> List[tuple]:
    """The conditions page's list: each row's plain and underlined text."""
    return row_runs(emu, c._control(emu, c.CHOICES))


def create_cases() -> List[Case]:
    bob = Value([], {"displayNames": ["Bob Jones"]})
    cases: List[Case] = []

    def add(name, covers, mail, conditions, actions, rule_name=None, steps=None, check=None, answers=None,
            expect=None):
        """Create Rule on `mail`: the conditions ticked (their values the message's), Next, the actions ticked, Next
        to the last page and Finish. The rules file is noted as Finish leaves it."""
        values = [(e, Value([], v) if v is not None else None) for e, v in conditions]
        acts = [a if isinstance(a, tuple) else (a, None) for a in actions]
        fill = steps or (ticks(*[e for e, _ in conditions]) + [NEXT] + ticks(*actions) + [NEXT, NEXT, FINISH])
        start = ([mail.step()] + CREATE + [noting("offered", offered), noting("own_before", own_file)] + fill
                 + [noting("own_after", own_file)] + AFTER_CREATE)
        cases.append(Case(f"CreateRule_{name}", "Rules", "Create Rule on a received message: " + covers, [], start=start,
                          expect=[rule(values, acts, name=rule_name)] if expect is None else expect, check=check,
                          answers=answers or {}))

    def saved_at_finish(emu, built) -> List[str]:
        noted = emu.state.get("noted", {})
        return [] if noted.get("own_before") != noted.get("own_after") else ["Finish didn't write Outlook's own rules file"]

    delete = [0x12D]
    from_bob = [(0xCB, {"displayNames": ["Bob Jones"]})]
    subject = {"value": SUBJECT}
    add("From", "\"from Bob Jones\" and \"delete it\"", Mail(SUBJECT), from_bob, delete, "Bob Jones", check=saved_at_finish)
    add("SentTo", "\"sent to Kim Ellis\"", Mail(SUBJECT), [(0xCC, {"displayNames": ["Kim Ellis"]})], delete, "Kim Ellis")
    add("SentTo_Several", "\"sent to\" on a message to Kim and Bob, with Zoe on Cc",
        Mail(SUBJECT, to=("kim", "bob"), cc=("zoe",)), [(0xCC, None)], delete)
    add("Subject", "\"with Budget review in the subject\"", Mail(SUBJECT), [(0xCD, subject)], delete, SUBJECT)
    add("SubjectOrBody", "\"with Budget review in the subject or body\"", Mail(SUBJECT), [(0xCF, subject)], delete, SUBJECT)
    add("Reply", "\"with ... in the subject\" on a message whose subject starts with RE:", Mail("RE: " + SUBJECT),
        [(0xCD, subject)], delete, "RE: " + SUBJECT)
    add("NoSubject", "a message with no subject", Mail(""), from_bob, delete, "Bob Jones")
    add("Importance", "\"marked as high importance\" on a message of high importance", Mail(SUBJECT, props={PR_IMPORTANCE: 2}),
        [(0xD2, {"rawImportance": 2})], delete, "high importance")
    add("Sensitivity", "\"marked as private\" on a private message", Mail(SUBJECT, props={PR_SENSITIVITY: 2}),
        [(0xD3, {"rawSensitivity": 2})], delete, "private")
    add("Flagged", "\"flagged for Call\" on a message flagged Call", Mail(SUBJECT, props={PR_FLAG_STATUS: 2, FLAG_REQUEST: "Call"}),
        [(0xD0, {"action": "Call"})], delete, "Call")
    add("Categories", "\"assigned to\" on a message with the categories Business and Personal",
        Mail(SUBJECT, props={KEYWORDS: ["Business", "Personal"]}), [(0xD7, {"rawCategories": "Business; Personal"})], delete)
    add("ClientOnly", "\"from Bob Jones\" and \"assign it to the Business category\"", Mail(SUBJECT), from_bob,
        [(0x133, categories("Business", "Business"))], "Bob Jones", check=messages_shown("is a client-only rule"))
    add("Nothing", "no condition ticked, Yes to \"...every message...\", and \"delete it\"", Mail(SUBJECT), [], delete, "delete it",
        check=messages_shown(EVERY_MESSAGE))
    add("ToTypes", "< Back to the types of rule, \"Delete a conversation\" picked: its subject is not the message's",
        Mail(SUBJECT), [(0xCD, {"value": "report"})], delete, "Conversation",
        steps=[BACK] + pick_type(DELETE_CONVERSATION) + [noting("types", lambda emu: c.line_texts(
            emu, c._control(emu, c.DESCRIPTION), every=True)), NEXT] + set_value("specific words", words("report"))
        + [NEXT, NEXT, NEXT] + named("Conversation") + [FINISH])
    first = RuleSpec([SENT_DIRECTLY], [DELETE_IT], name="First")
    cases.append(Case("CreateRule_Cancel", "Rules", "Create Rule on a received message, \"from Bob Jones\" ticked, and Cancel: "
                      "nothing is asked, no rule is made and Outlook's own rules file isn't written", [first],
                      start=[Mail(SUBJECT).step(), noting("own_before", own_file)] + CREATE + ticks(0xCB)
                      + [click(c.IDCANCEL), noting("own_after", own_file)]
                      + AFTER_CREATE, check=saved_nothing))
    lunch = RuleSpec([(0xCD, words("lunch"))], [DELETE_IT], name="Lunch")
    cases.append(Case("CreateRule_OnTop", "Rules", "a rule saved with OK, then Create Rule on a received message: the new rule "
                      "is first", [lunch], [click(c.IDOK), Mail(SUBJECT).step()] + CREATE + ticks(0xCB) + [NEXT]
                      + ticks(0x12D) + [NEXT, NEXT, FINISH] + AFTER_CREATE,
                      [rule([(0xCB, bob)], [DELETE_IT], name="Bob Jones"), expected(lunch)]))
    return cases


# ----- the Rules Wizard window ---------------------------------------------------------------------------------------

def window_cases() -> List[Case]:
    """Outlook 97's cases for the window (o97corpus and o97corpus_df) in Outlook 98's, and Outlook 98's own."""
    from . import o97corpus_df as df

    cases = [replace(case, name=case.name.replace("Window_", ""))
             for case in c._window_cases() + df._window_cases()]
    a = RuleSpec([SENT_DIRECTLY], [DELETE_IT], name="First")
    b = RuleSpec([(0xCD, words("budget"))], [(0x137, c.importance(2))], name="Second")
    d = RuleSpec([(0xCB, people(c.BOB))], [(0x12C, folder(PROJECTS))], name="Third")
    off = replace(a, name="Off", on=False)
    exception = replace(a, exceptions=[(0x1F4, None)], name="Exception")
    walk = [NEXT, NEXT, NEXT, NEXT, FINISH]

    def renamed(spec, name):
        return expected(replace(spec, name=name))

    def add(name, covers, rules, steps, expect, answers=None, check=None):
        cases.append(Case(name, "Window", covers, rules, steps, expect, answers=answers or {}, check=check))

    add("Cancel_New", "a rule made and the window's Cancel: nothing is asked, the rule is gone when the window opens "
        "again, and the rules file isn't written", [a], [noting("own_before", own_file), click(c.IDCANCEL),
                                                          noting("own_after", own_file)] + W, [],
        check=every(saved_nothing, no_message("save changes")))
    add("Cancel_Edits", "two rules saved with OK; the window opened again, one renamed, one deleted and Cancel: both "
        "are back when the window opens again", [a, d], [click(c.IDOK)] + W + c.rename(0, "Renamed")
        + c.press(1, c.DELETE) + [click(c.IDCANCEL)] + W, [expected(d), expected(a)],
        check=no_message("save changes"))
    add("Delete_No", "Delete and No to its question: the rule stays", [a], c.press(0, c.DELETE), [expected(a)],
        answers={"Delete rule": IDNO}, check=messages_shown('Delete rule "First"?'))
    add("Copy_OfCopy", "a rule copied, and its copy copied", [a], c.press(0, c.COPY) + c.press(1, c.COPY),
        [expected(a), expected(replace(a, name="Copy of First", on=False)),
         expected(replace(a, name="Copy of Copy of First", on=False))])
    add("Rename_Same", "a rule renamed to another rule's name: nothing is asked", [a, b], c.rename(0, "First"),
        [renamed(b, "First"), expected(a)])
    add("Rename_Cancel", "Rename, a name typed and Cancel", [a], c.press(0, c.RENAME)
        + c.replace_text(c.RENAME_BOX, "Renamed") + [click(c.IDCANCEL)], [expected(a)])
    add("Modify_Walk", "Modify on a rule with values, through each page to Finish", [d], c.press(0, c.MODIFY) + walk,
        [expected(d)])
    add("Modify_Order", "Modify on a rule with two conditions and two actions: each page lists the rule's own elements "
        "first", [replace(d, conditions=[(0xCD, words("budget")), (0xDE, None)],
                          actions=[(0x137, c.importance(2)), (STOP, None)])],
        c.press(0, c.MODIFY) + [NEXT, noting("conditions", offered), NEXT, noting("actions", offered), FINISH],
        [rule([(0xCD, words("budget")), (0xDE, None)], [(0x137, c.importance(2)), (STOP, None)], name="Third")])
    add("Modify_Second", "Modify on the second rule, through each page to Finish: it stays second", [a, b],
        c.press(1, c.MODIFY) + walk, [expected(b), expected(a)])
    add("Modify_Off", "Modify on a rule that is turned off, through each page to Finish", [off],
        c.press(0, c.MODIFY) + walk, [expected(off)])
    add("Modify_Exception", "Modify on a rule with an exception, through each page to Finish", [exception],
        c.press(0, c.MODIFY) + walk, [expected(exception)])
    add("Modify_Finish", "Modify, and Finish at once on the first page", [d], c.press(0, c.MODIFY) + [FINISH],
        [expected(d)])
    add("Modify_Rename", "Modify, and the name changed on the last page", [a], c.press(0, c.MODIFY) + [NEXT] * 4
        + named("Renamed") + [FINISH], [renamed(a, "Renamed")])
    add("Modify_Elements", "Modify: the condition unticked and another ticked, an action added", [a],
        c.press(0, c.MODIFY) + [NEXT] + ticks(0xC8, 0xC9) + [NEXT] + ticks(STOP) + [NEXT, NEXT, FINISH],
        [rule([(0xC9, None)], [DELETE_IT, (STOP, None)], name="First")])
    add("Modify_Type", "Modify, and \"Check messages after sending\" picked on the first page: the rule is emptied "
        "without a question, and so is its name, so that Finish is off on the last page until a name is typed", [a],
        c.press(0, c.MODIFY) + pick_type(SENT) + [NEXT] + ticks(0xDE) + [NEXT] + ticks(0x13A) + [NEXT, NEXT, FINISH]
        + named("Now sent") + [FINISH], [rule([(0xDE, None)], [(0x13A, None)], event="sent", name="Now sent")],
        check=quiet)
    for name, answer, then, kept in (("Yes", c.IDYES, [], a), ("No", IDNO, [NEXT, NEXT, FINISH],
                                                               replace(a, conditions=[(0xC9, None)]))):
        add(f"Modify_Cancel_{name}", "Modify, the condition unticked, another ticked, and Cancel: \"Any changes made to "
            f"this rule are not yet saved; do you really wish to discard these changes?\", {name}"
            + ("" if not then else ", and the wizard goes on to Finish"), [a],
            c.press(0, c.MODIFY) + [NEXT] + ticks(0xC8, 0xC9) + [NEXT, click(c.IDCANCEL)] + then, [expected(kept)],
            answers={DISCARD: answer}, check=messages_shown(DISCARD))
    add("Modify_Cancel_Unchanged", "Modify and Cancel at once, with nothing changed: nothing is asked", [a], c.press(0, c.MODIFY)
        + [click(c.IDCANCEL)], [expected(a)], check=quiet)
    add("EditValue_Second", "a value of the second rule changed in the window's description: its words", [b, a],
        [c.select_rule(1), c.click_text(c.WINDOW_DESCRIPTION, "budget")] + c.replace_text(2701, "forecast")
        + [click(c.IDOK)], [expected(a), expected(replace(b, conditions=[(0xCD, words("forecast"))]))])
    category = RuleSpec([SENT_DIRECTLY], [(0x133, categories("Business", "Business"))], name="Category")
    add("Unset_OK", "a rule's category emptied in the window's description (\";;\", which leaves it unset), and OK: "
        "refused, and the category set again", [category], [noting("own_before", own_file), c.select_rule(0), c.click_text(
            c.WINDOW_DESCRIPTION, "Business")] + c.replace_text(1801, ";;") + [click(c.IDOK), click(c.IDOK),
        noting("own_after", own_file), c.click_text(c.WINDOW_DESCRIPTION, "category")]
        + c.replace_text(1801, "Business") + [click(c.IDOK)], [expected(category)],
        check=every(messages_shown(NOT_SET), saved_nothing))
    return cases


def cases() -> List[Case]:
    return type_cases() + _page_cases() + _name_cases() + create_cases() + window_cases()
