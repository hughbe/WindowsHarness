"""Outlook 97 corpus cases for the new-rule wizard's pages (its templates, Back, Finish on each page, the questions it
asks and the values it refuses), for Modify, and for Create Rule on a received message.

Each case is a user's steps in Outlook 97's own wizard, as o97corpus's cases are; see that module for the world the
cases run in and how they are written out.
"""

from __future__ import annotations

import re
from typing import Callable, List, Sequence

from .o97corpus import (ALICE, ALT, CTRL, Case, DELETE_IT, DESCRIPTION, DOWN, HOME, IDCANCEL, MAILBOX_PATH, MODIFY,
                        NAME, NEW, RULES_WIZARD, RuleSpec, SENT_DIRECTLY, SENT_EVENT, TAB, TEMPLATES, Value, _page_steps,
                        categories, click, click_text, expected, flag_listed, folder, keys, message, people, press,
                        replace_text, words)

IDNO = 7
F1 = 0x70
# The wizard's buttons, by their text: Finish is the wizard's own (0x4000), shown and enabled on every page
NEXT, BACK, FINISH = click(text=b"&Next >"), click(text=b"< &Back"), click(text=b"Finish")

NOT_SET = "A value in the Rule Description box has not been set."
EVERY_MESSAGE = "Is this correct?"
NO_ACTION = "Continue anyway?"
EVENT_CHANGE = "Changing the event type"


def set_value(text: str, value: Value) -> List[Callable]:
    """Steps: click the underlined value `text` in the page's rule description, and fill in its dialog."""
    return value.before + [click_text(DESCRIPTION, text)] + value.steps


def new(template: int = 1) -> List[Callable]:
    """New... in the window, and the template picked from the first page's list (1 is "Build as I go")."""
    return [click(NEW), click(TEMPLATES), keys(HOME)] + [keys(DOWN)] * template


def ticks(*elements) -> List[Callable]:
    """Tick each element on the page shown (an int, or (element, value) to fill its value in too)."""
    return _page_steps([e if isinstance(e, tuple) else (e, None) for e in elements])


def named(name: str) -> List[Callable]:
    return replace_text(NAME, name)


def rule(conditions=(), actions=(), exceptions=(), event="received", name=None, on=True) -> dict:
    """What the file should hold for a rule: as o97corpus.expected gives it."""
    return expected(RuleSpec(conditions, actions, exceptions, event=event, name=name, on=on))


def messages_shown(*wanted: str):
    """A check: each of these pieces of text was in a message Outlook showed, in this order. Runs of spaces count
    as one: a message in the Office Assistant's balloon is read from the words MSO97.DLL draws (outlook97.
    balloon_text), which keeps no count of the spaces between them."""
    def words(text: str) -> str:
        return re.sub(" +", " ", text)

    def check(emu, built) -> List[str]:
        shown = list(built.messages)
        problems = []
        at = 0
        for text in wanted:
            found = next((i for i in range(at, len(shown)) if words(text) in words(shown[i])), None)
            if found is None:
                problems.append(f"no message with {text!r} (shown: {shown})")
            else:
                at = found + 1
        return problems
    return check


def no_message(text: str):
    """A check: no message Outlook showed had this piece of text."""
    def check(emu, built) -> List[str]:
        return [f"a message with {text!r}: {m!r}" for m in built.messages if text in m]
    return check


# ----- B. the new-rule wizard's pages ----------------------------------------------------------------------------

# The templates (Rules Wizard §5): their index in the first page's list, their name, the event they set, and the
# values to fill in on the conditions and actions pages, by the text the description underlines.
PERSON = lambda: people(ALICE)  # noqa: E731
TEMPLATE_CASES = [
    (0, "MoveFromSomeone", "received", [(0xCB, "people or distribution list", PERSON)],
     [(0x12C, "specified", lambda: folder(MAILBOX_PATH + ["Projects"]))]),
    (2, "MoveSentToList", "received", [(0xCC, "people or distribution list", PERSON)],
     [(0x12C, "specified", lambda: folder(MAILBOX_PATH + ["Projects"]))]),
    (3, "NotifyImportant", "received", [(0xC8, None, None), (0xD2, None, None)],
     [(0x130, "a specific message", lambda: message("Important mail"))]),
    (4, "MoveContent", "received", [(0xCF, "specific words", lambda: words("budget"))],
     [(0x12C, "specified", lambda: folder(MAILBOX_PATH + ["Projects"]))]),
    (5, "DeleteConversation", "received", [(0xCD, "specific words", lambda: words("budget"))], [(0x12D, None, None)]),
    (6, "FlagFromSomeone", "received", [(0xCB, "people or distribution list", PERSON)],
     [(0x131, "action in a number of days", lambda: flag_listed(2, "Follow up", 3))]),
    (7, "AssignSent", "sent", [(0xCC, "people or distribution list", PERSON)],
     [(0x133, "(category)", lambda: categories("Business", "Business"))]),
    (8, "AssignContent", "received", [(0xCF, "specific words", lambda: words("budget"))],
     [(0x133, "(category)", lambda: categories("Business", "Business"))]),
    (9, "MoveSent", "sent", [(0xCC, "people or distribution list", PERSON)],
     [(0x139, "specified", lambda: folder(MAILBOX_PATH + ["Projects"]))]),
    (10, "NotifyPrivate", "received", [(0xD3, None, None)],
     [(0x130, "a specific message", lambda: message("Private mail"))]),
]


def template_rule(index: int, event: str, conditions, actions, name: str, new: Callable = new) -> RuleSpec:
    """A rule made from a template: the template picked (`new(index)`), the values it starts with filled in on their
    pages (the conditions', then the actions'), the name typed, Finish."""
    steps = new(index) + [NEXT]
    for _, text, value in conditions:
        if text is not None:
            steps += set_value(text, value())
    steps.append(NEXT)
    for _, text, value in actions:
        if text is not None:
            steps += set_value(text, value())
    steps += [NEXT, NEXT] + named(name) + [FINISH]

    def elements(page):
        return [(e, value() if value is not None else None) for e, _, value in page]
    return RuleSpec(elements(conditions), elements(actions), event=event, name=name, steps=steps)


def _template_cases() -> List[Case]:
    cases = []
    for index, name, event, conditions, actions in TEMPLATE_CASES:
        spec = template_rule(index, event, conditions, actions, f"Template {name}")
        expect = expected(spec)
        if index == 3:  # "marked as high importance" is set by the template
            expect["values"]["0x00D2"] = {"rawImportance": 2}
        if index == 10:  # "marked as private"
            expect["values"]["0x00D3"] = {"rawSensitivity": 2}
        cases.append(Case(f"Template_{name}", "Rules", f"a rule from the template #{index}, its values filled in",
                          [spec], expect=[expect]))
    return cases


def page_cases(new: Callable = new, move_from: int = 0, not_set: str = NOT_SET,
               no_category: str = "(category)", mailbox: Sequence[str] = MAILBOX_PATH) -> List[Case]:
    """The cases of the wizard's pages that Outlook 97 and Outlook 98 share: Back, the questions, unset values, Finish
    on each page, the name, Cancel and the keyboard. `new(template)` starts a rule, `move_from` is the template
    "Move new messages from someone", `not_set` is the start of the message for a value not set, `no_category` is what
    the description shows for a category not set, and `mailbox` the path of Kim's mailbox in the folder chooser."""
    W = lambda: words("budget")  # noqa: E731
    cases: List[Case] = []

    def add(name, covers, steps, expect, answers=None, check=None, rules=None):
        spec = RuleSpec(steps=steps)
        cases.append(Case(name, "Rules", covers, (rules or []) + [spec], expect=expect, answers=answers or {},
                          check=check))

    plain = [rule([SENT_DIRECTLY], [DELETE_IT], name="Plain")]
    # Back
    add("Back_Conditions", "a condition ticked, Next, < Back, Next, and an action ticked",
        new() + [NEXT] + ticks(0xC8) + [NEXT, BACK, NEXT] + ticks(0x12D) + [NEXT, NEXT] + named("Plain") + [FINISH],
        plain)
    add("Back_Exception", "an exception ticked, Next, < Back to the exceptions, and Finish there",
        new() + [NEXT] + ticks(0xC8) + [NEXT] + ticks(0x12D) + [NEXT] + ticks(0x1F4) + [NEXT, BACK, FINISH],
        [rule([SENT_DIRECTLY], [DELETE_IT], [(0x1F4, None)], name="sent directly to me")])
    add("Untick", "two conditions ticked, and the first unticked",
        new() + [NEXT] + ticks(0xC8, 0xC9) + ticks(0xC8) + [NEXT] + ticks(0x12D) + [NEXT, NEXT] + named("Plain")
        + [FINISH], [rule([(0xC9, None)], [DELETE_IT], name="Plain")])
    # The questions Next asks
    add("NoCondition_No", "Next with no condition, and No to \"This rule will be applied to every message you "
        "receive. Is this correct?\": a condition is ticked then",
        new() + [NEXT, NEXT] + ticks(0xC8) + [NEXT] + ticks(0x12D) + [NEXT, NEXT] + named("Plain") + [FINISH],
        plain, {EVERY_MESSAGE: IDNO}, messages_shown(EVERY_MESSAGE))
    add("NoAction_Yes", "Finish with no action, and Yes to \"This rule does not specify an action to be taken. "
        "Continue anyway?\"",
        new() + [NEXT] + ticks(0xC8) + [NEXT, NEXT, NEXT] + named("No action") + [FINISH],
        [rule([SENT_DIRECTLY], name="No action")], check=messages_shown(NO_ACTION))
    add("NoAction_No", "Finish with no action, and No to \"Continue anyway?\": back to the actions, one ticked, and "
        "Finish again",
        new() + [NEXT] + ticks(0xC8) + [NEXT, NEXT, NEXT] + named("Plain") + [FINISH, BACK, BACK] + ticks(0x12D)
        + [FINISH], plain, {NO_ACTION: IDNO}, messages_shown(NO_ACTION))
    add("Rule_Empty", "nothing ticked on any page, and Yes to both questions: the name is the event's",
        new() + [NEXT, NEXT, NEXT, NEXT, FINISH], [rule(name="after the message arrives")],
        check=messages_shown(EVERY_MESSAGE, NO_ACTION))
    # Values not set
    add("Next_Unset", "\"with specific words in the subject\" ticked and Next before its words are set: refused, "
        "then set",
        new() + [NEXT] + ticks(0xCD) + [NEXT] + set_value("specific words", W()) + [NEXT] + ticks(0x12D)
        + [NEXT, NEXT] + named("Words") + [FINISH],
        [rule([(0xCD, W())], [DELETE_IT], name="Words")], check=messages_shown(not_set))
    add("Finish_Unset", "Finish with \"from\" not set (the first template's) on the first page and on the "
        "conditions page, and with its folder not set on the actions page: each refused, then the value set",
        new(move_from) + [FINISH, NEXT, FINISH] + set_value("people or distribution list", PERSON()) + [NEXT, FINISH]
        + set_value("specified", folder(list(mailbox) + ["Projects"])) + [NEXT, NEXT] + named("From") + [FINISH],
        [rule([(0xCB, PERSON())], [(0x12C, folder(list(mailbox) + ["Projects"]))], name="From")],
        check=messages_shown(not_set, not_set, not_set))
    business = categories("Business", "Business")
    personal = categories("Personal", "Personal")
    add("Finish_ValueEmptied", "the category changed to \";;\" on the last page, which leaves it not set: Finish "
        "refused, then the category set again",
        new() + [NEXT] + ticks(0xC8) + [NEXT] + ticks((0x133, business)) + [NEXT, NEXT]
        + set_value("Business", categories(";;", "")) + [FINISH] + set_value(no_category, personal) + [FINISH],
        [rule([SENT_DIRECTLY], [(0x133, personal)], name="sent directly to me")],
        check=messages_shown(not_set, "is a client-only rule"))
    # Finish on each page
    add("Finish_Conditions", "Finish on the conditions page, back from the actions",
        new() + [NEXT] + ticks(0xC8) + [NEXT] + ticks(0x12D) + [BACK, FINISH],
        [rule([SENT_DIRECTLY], [DELETE_IT], name="sent directly to me")])
    add("Finish_Actions", "Finish on the actions page",
        new() + [NEXT] + ticks(0xC8) + [NEXT] + ticks(0x12D) + [FINISH],
        [rule([SENT_DIRECTLY], [DELETE_IT], name="sent directly to me")])
    add("Finish_Exceptions", "Finish on the exceptions page",
        new() + [NEXT] + ticks(0xC8) + [NEXT] + ticks(0x12D) + [NEXT] + ticks(0x1F5) + [FINISH],
        [rule([SENT_DIRECTLY], [DELETE_IT], [(0x1F5, None)], name="sent directly to me")])
    add("Finish_Page1", "Finish on the first page, after the condition and action were ticked",
        new() + [NEXT] + ticks(0xC8) + [NEXT] + ticks(0x12D) + [BACK, BACK, FINISH],
        [rule([SENT_DIRECTLY], [DELETE_IT], name="sent directly to me")])
    # The name
    add("Name_Cleared", "the name emptied: Finish is disabled, so clicking it does nothing; then a name typed",
        new() + [NEXT] + ticks(0xC8) + [NEXT] + ticks(0x12D) + [NEXT, NEXT] + named("") + [FINISH]
        + named("Named") + [FINISH], [rule([SENT_DIRECTLY], [DELETE_IT], name="Named")],
        check=no_message("This rule must have a name"))
    add("Name_Spaces", "a name of spaces only and Finish: \"This rule must have a name...\", then a name typed",
        new() + [NEXT] + ticks(0xC8) + [NEXT] + ticks(0x12D) + [NEXT, NEXT] + named("   ") + [FINISH]
        + named("Named") + [FINISH], [rule([SENT_DIRECTLY], [DELETE_IT], name="Named")],
        check=messages_shown("This rule must have a name"))
    add("Name_LeadingSpace", "a name with spaces before it",
        new() + [NEXT] + ticks(0xC8) + [NEXT] + ticks(0x12D) + [NEXT, NEXT] + named("  Leading") + [FINISH],
        [rule([SENT_DIRECTLY], [DELETE_IT], name="  Leading")])
    add("ClientOnly_LongName", "a client-only rule with a long name: the message shortens it",
        new() + [NEXT] + ticks(0xC8) + [NEXT] + ticks((0x133, categories("Business", "Business"))) + [NEXT, NEXT]
        + named("Alexandra Montgomery-Smith") + [FINISH],
        [rule([SENT_DIRECTLY], [(0x133, categories("Business", "Business"))], name="Alexandra Montgomery-Smith")],
        check=messages_shown("Alexandra Montgomery-..."))
    # Cancel, Help and the keyboard
    first = RuleSpec([SENT_DIRECTLY], [DELETE_IT], name="Plain")
    add("Wizard_Cancel", "a rule made, then New, a condition ticked and Cancel: no rule added",
        new() + [NEXT] + ticks(0xC8) + [click(IDCANCEL)], plain, rules=[first])
    add("Tick_Click", "an element ticked with the mouse on its check box",
        new() + [NEXT, tick_by_click(0xC8), NEXT] + ticks(0x12D) + [NEXT, NEXT] + named("Plain") + [FINISH], plain)
    add("Wizard_CtrlTab", "Ctrl+Tab on the conditions page (Ctrl held down while the wizard takes Tab), then the "
        "rule made",
        new() + [NEXT] + held(CTRL, keys(TAB)) + ticks(0xC8) + [NEXT] + ticks(0x12D) + [NEXT, NEXT] + named("Plain")
        + [FINISH], plain)
    return cases


def _event_cases() -> List[Case]:
    cases: List[Case] = []
    plain = [rule([SENT_DIRECTLY], [DELETE_IT], name="Plain")]

    def add(name, covers, steps, expect, answers=None, check=None):
        cases.append(Case(name, "Rules", covers, [RuleSpec(steps=steps)], expect=expect, answers=answers or {},
                          check=check))

    # The event changed after the rule was: No keeps the rule, Yes empties it
    add("Event_No", "a condition ticked, < Back, \"When I send a message\", and No to \"Changing the event type will "
        "remove all conditions...\": the rule is kept",
        new() + [NEXT] + ticks(0xC8) + [BACK, click(SENT_EVENT), NEXT, NEXT] + ticks(0x12D) + [NEXT, NEXT]
        + named("Plain") + [FINISH], plain, {EVENT_CHANGE: IDNO}, messages_shown(EVENT_CHANGE))
    add("Event_ClearAll", "a condition, an action and an exception ticked, then \"When I send a message\" and Yes: "
        "the rule is emptied, and made again for sent messages",
        new() + [NEXT] + ticks(0xC8) + [NEXT] + ticks(0x12D) + [NEXT] + ticks(0x1F4) + [BACK, BACK, BACK,
                                                                                         click(SENT_EVENT), NEXT]
        + ticks(0xDE) + [NEXT] + ticks(0x13A) + [NEXT, NEXT] + named("Sent") + [FINISH],
        [rule([(0xDE, None)], [(0x13A, None)], event="sent", name="Sent")], check=messages_shown(EVENT_CHANGE))
    add("Event_FromTemplate", "the template \"Move messages sent to a distribution list\" picked, then \"When I send "
        "a message\" and Yes: the template's condition and action are removed",
        new(2) + [click(SENT_EVENT), NEXT] + ticks(0xDE) + [NEXT] + ticks(0x13A) + [NEXT, NEXT] + named("Sent")
        + [FINISH],
        [rule([(0xDE, None)], [(0x13A, None)], event="sent", name="Sent")], check=messages_shown(EVENT_CHANGE))
    return cases


def _window_cases() -> List[Case]:
    return [Case("Window_F1", "Window", "F1 in the Rules Wizard window, after a rule was made: its accelerator "
                 "asks for Help", [RuleSpec([SENT_DIRECTLY], [DELETE_IT], name="Plain")], [keys(F1)],
                 [rule([SENT_DIRECTLY], [DELETE_IT], name="Plain")])]


def held(key: int, *steps: Callable) -> List[Callable]:
    """Steps: `key` pressed and held while the other steps are taken, each once Outlook has taken what came before
    (so it sees the key down, in GetKeyState and GetAsyncKeyState alike), then let go."""
    from . import user32

    return ([lambda emu: user32.key_event(emu, key, False)] + list(steps)
            + [lambda emu: user32.key_event(emu, key, True)])


def tick_by_click(element: int):
    """A step: click the element's check box (the square at the left of its row) in the page's check list."""
    def step(emu):
        from .o97corpus import CHOICES, _click_list_item, _control, _offered

        hwnd = _control(emu, CHOICES)
        _click_list_item(emu, hwnd, _offered(emu).index(element), x=7)
    return step


# ----- C. Modify and Create Rule ---------------------------------------------------------------------------------

def _modify_cases() -> List[Case]:
    from .o97corpus import _rule_cases

    sent = next(r for c in _rule_cases() if c.name == "Sent_Everything" for r in c.rules)
    conversation = template_rule(5, "received", [(0xCD, "specific words", lambda: words("budget"))],
                                 [(0x12D, None, None)], "Conversation")
    exception = RuleSpec([SENT_DIRECTLY], [DELETE_IT], [(0x1F4, None)], name="Exception")
    walk = [NEXT, NEXT, NEXT, NEXT, FINISH]
    return [
        Case("Modify_Sent", "Window", "Modify on the rule with every element for sent messages, through each page "
             "to Finish", [sent], press(0, MODIFY) + walk),
        Case("Modify_Template", "Window", "Modify on a rule made from \"Delete a conversation\", through each page "
             "to Finish", [conversation], press(0, MODIFY) + walk),
        Case("Modify_Exception", "Window", "Modify on a rule with an exception, through each page to Finish",
             [exception], press(0, MODIFY) + walk),
    ]


ESC, ENTER = 0x1B, 0x0D
SUBJECT = "Budget review"


def deliver(subject: str = SUBJECT):
    """A step: mail from Bob Jones to Kim arriving at the Exchange server (its sender and represented sender Bob's
    mailbox, as the server makes them), which tells Outlook; then time for Outlook to show it in the Inbox. The
    server is the one Outlook talks to, found from the emulator: o97corpus run as a program (or in --jobs workers)
    is another copy of the module from the one imported here, with its own world."""
    def step(emu):
        from . import exchange, exstore, rpcrt4

        server = next(s for s in rpcrt4._servers(emu).values() if isinstance(s, exchange.ExchangeServer))
        bob, kim = (next(m for m in server.mailboxes if m.alias == a) for a in ("bob", "kim"))
        props = {0x0037001E: subject, 0x1000001E: "The numbers are attached."}  # PR_SUBJECT, PR_BODY
        for names in (exstore.SENDER, exstore.SENT_REPRESENTING):
            props.update({names[k]: v for k, v in server.sender(bob).items()})
        server.deliver("kim", props, [{0x3001001E: kim.display_name, 0x3002001E: "EX", 0x3003001E: server.dn(kim),
                                       0x0C150003: 1}])  # PR_RECIPIENT_TYPE MAPI_TO
        from .o97corpus import settled

        return settled()
    return step


# The message opened from the Inbox (Home, Enter), and Tools > Create Rule... in its window (Alt, T, C): the wizard
# opens at the conditions page. Once it has finished, Escape closes the message and Tools > Rules Wizard... opens the
# window, where the case goes on as the others do.
CREATE_RULE = [deliver(), keys(HOME), keys(ENTER), keys(ALT), keys(ord("T")), keys(ord("C"))]
AFTER_CREATE_RULE = [keys(ESC)] + list(RULES_WIZARD)


def _create_rule_cases() -> List[Case]:
    bob = Value([], {"displayNames": ["Bob Jones"]})
    subject = Value([], {"value": SUBJECT})
    business = categories("Business", "Business")

    def made(conditions, actions, name=None, check=None):
        """The conditions ticked (their values are the message's), the actions ticked, Next to the last page, and
        Finish."""
        steps = (CREATE_RULE + ticks(*[e for e, _ in conditions]) + [NEXT] + ticks(*actions) + [NEXT, NEXT, FINISH]
                 + AFTER_CREATE_RULE)
        acts = [a if isinstance(a, tuple) else (a, None) for a in actions]
        return dict(rules=[], start=steps, expect=[rule(conditions, acts, name=name)], check=check)

    return [
        Case("CreateRule_From", "Rules", "Create Rule on a message received from Bob Jones: \"from Bob Jones\" and "
             "\"delete it\"", **made([(0xCB, bob)], [0x12D], name="Bob Jones")),
        Case("CreateRule_Subject", "Rules", "Create Rule on a received message: \"with Budget review in the "
             "subject\" and \"delete it\"", **made([(0xCD, subject)], [0x12D], name=SUBJECT)),
        Case("CreateRule_ClientOnly", "Rules", "Create Rule on a received message: \"from Bob Jones\" and \"assign it "
             "to the Business category\", a client-only rule",
             **made([(0xCB, bob)], [(0x133, business)], name="Bob Jones",
                    check=messages_shown('"Bob Jones," is a client-only rule'))),
    ]


def cases() -> List[Case]:
    return _template_cases() + page_cases() + _event_cases() + _window_cases() + _modify_cases() + _create_rule_cases()
