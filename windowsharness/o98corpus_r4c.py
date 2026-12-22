"""The Exchange client's Inbox Assistant and Out of Office Assistant in Outlook 98 (EMSUIX32.DLL 8.1.2174.0), opened from
its Tools menu, and the switch between the Inbox Assistant and the Rules Wizard: the cases of o98corpus_r4's Assistants
section. The rows are checked against what the assistants of Outlook 97's version (5.0.1457.3) write, with that version's
own cases (o97corpus_r6d)."""

from __future__ import annotations

from dataclasses import replace
from typing import Callable, List, Sequence

from . import o97corpus as c, o97corpus_r6d as ia, o97corpus_srv as srv, o98corpus, user32
from .o97corpus import (Case, CONVERT_NO, CONVERT_YES, IDCANCEL, IDOK, RuleSpec, click, expected, keys,
                        words)
from .o97corpus_bc import messages_shown
from .o97corpus_file import every
from .o97corpus_r6d import (ADVANCED, ALERT, ALERT_ACTION, ALERT_TEXT, AT_LEAST, AT_MOST, ATTACHMENTS, CC_ME, CHECK_NAMES, CUSTOM,
                            CUSTOM_LIST, DELETE, DELETE_RULE, EDIT_RULE, EXIT, FORWARD, FORWARD_BOX, FROM_BOX, IMPORTANCE,
                            INBOX_PROVIDER, MOVE, MOVE_FOLDER, MOVE_UP, REPLY, SENT_TO_BOX, SPACE, ST_ENABLED, ST_EXIT_LEVEL,
                            SUBJECT_BOX, TO_ME, Rule, check_box, choose_folder, edit_rule, fill, flat, pick, select_rule, subject,
                            subject_rule, to_wastebasket)
from .o97corpus_run import BUDGET, BUSINESS, arrive, mail_is
from .o98corpus_r3 import W, noting
from .o98corpus_r3c import USE_ASSISTANT, assistant_rows, in_outlook_98, rows_left, rules_now, settings, shown

SECTION = "Assistants"
STEP = (lambda emu: None)  # lets Outlook finish what the last step started


def tools(command: str) -> List[Callable]:
    """Tools > `command`: Alt and T, and the command clicked."""
    return [o98corpus.to_front, STEP, keys(c.ALT), keys(ord("T")), STEP, o98corpus.menu_item(command.encode()), STEP, STEP]


def note_tools(key: str) -> List[Callable]:
    """The Tools menu's commands with dialogs, and the Settings value, kept for the note; the menu is closed again."""
    return [o98corpus.to_front, STEP, keys(c.ALT), keys(ord("T")), STEP,
            noting(key, lambda emu: [t for t in o98corpus.menu_texts(emu) if t.endswith("...")]), noting(key + "_settings", settings),
            keys(27), keys(27), STEP]


INBOX_ASSISTANT, OUT_OF_OFFICE = tools("Inbox Assistant..."), tools("Out of Office Assistant...")

# Options' Other tab, its Advanced Options, and the Add-In Manager with its list of add-ins
ADVANCED_OPTIONS, ADD_IN_MANAGER, ADD_INS = 4356, 4355, 4624


def other_tab(emu) -> None:
    from . import propsheet

    sheet = propsheet.sheets(emu)[-1]
    sheet.select([sheet.title(i) for i in range(len(sheet.pages))].index(b"Other"))


def add_ins(emu) -> List:
    """The add-ins the Add-In Manager lists, each with whether it is ticked."""
    return [(text.decode("cp1252"), state == 1) for text, state in user32.windows(emu)[c._control(emu, ADD_INS)].control["items"]]


def tick_rules_wizard(emu) -> None:
    """A step: the box beside Rules Wizard in the Add-In Manager's list clicked."""
    index = [name for name, _ in add_ins(emu)].index("Rules Wizard")
    c._click_list_item(emu, c._control(emu, ADD_INS), index, x=8)


def switch(key: str) -> List[Callable]:
    """Tools > Options > Other > Advanced Options... > Add-In Manager..., the box beside Rules Wizard clicked, and OK in each."""
    return (tools("Options...") + [other_tab, STEP, click(ADVANCED_OPTIONS), STEP, click(ADD_IN_MANAGER), STEP,
                                   noting(key + "_before", add_ins), tick_rules_wizard, STEP]
            + [click(IDOK), STEP] * 3 + note_tools(key))


TO_ASSISTANT, TO_WIZARD = switch("to_assistant"), switch("to_wizard")
NO = [click(CONVERT_NO), click(IDOK), STEP]
YES = [click(CONVERT_YES), click(IDOK), STEP]


def menu_is(key: str, present: str, absent: str, bit: bool):
    """A check: note_tools(key) saw `present` in the Tools menu and not `absent`, and the bit 0x4000 of the DWORD at offset 12
    of the Settings value was `bit`."""
    def check(emu, built) -> List[str]:
        import struct

        noted = emu.state["noted"]
        got, value = noted[key], noted[key + "_settings"][0]
        problems = [] if present in got and absent not in got else [f"{key}: the Tools menu has {got}"]
        on = bool(struct.unpack_from("<I", value, 12)[0] & 0x4000)
        return problems + ([] if on == bit else [f"{key}: the bit 0x4000 is {on}"])
    return check


SWITCHED = every(menu_is("to_assistant", "Inbox Assistant...", "Rules Wizard...", False),
                 menu_is("to_wizard", "Rules Wizard...", "Inbox Assistant...", True))


# ----- the Inbox Assistant ----------------------------------------------------------------------------------------------

def hers(condition, acts=to_wastebasket, **more) -> Rule:
    """A rule as the Inbox Assistant saves it: on, and with Delete also ST_EXIT_LEVEL."""
    more.setdefault("state", ST_ENABLED | (ST_EXIT_LEVEL if acts is to_wastebasket else 0))
    return Rule(condition, acts, provider=INBOX_PROVIDER, **more)


def edit_rule_to_front(emu) -> None:
    """A step: a click in the Edit Rule dialog, which isn't active after the reply template's window has closed."""
    windows = user32.windows(emu)
    user32.click(emu, next(h for h, w in windows.items() if w.cls.name == "#DIALOG" and w.visible and w.text == b"Edit Rule"), 2, 2)


def inbox_cases() -> List[Case]:
    cases: List[Case] = []

    def add(name, covers, steps, *rules, answers=None, messages=None, templates=None, asked=True, end=(click(IDOK),)):
        """The Inbox Assistant chosen in the Add-In Manager and opened, `steps` in its window and OK; then the Rules Wizard
        chosen again and opened, with No to converting the rules when it asks."""
        said = [*messages, c.NO_RULES_TO_EXPORT] if messages is not None else None
        holds = ia.holds("saved", *rules, provider_start=INBOX_PROVIDER, messages=said, templates=templates)
        cases.append(Case(name, SECTION, "Tools > Inbox Assistant...: " + covers, [], [], [],
                          start=TO_ASSISTANT + INBOX_ASSISTANT + [noting("window", shown)] + flat(*steps) + list(end)
                          + [STEP, ia.remember("saved", INBOX_PROVIDER)] + TO_WIZARD + W + (NO if asked else []),
                          check=every(holds, SWITCHED), answers=answers or {}))
    alpha, beta = subject_rule("alpha"), subject_rule("beta")
    a, b = hers(subject("alpha")), hers(subject("beta"))
    add("Inbox_Open", "nothing changed and OK", [], asked=False)
    add("Inbox_Delete", "Subject \"alpha\" and Delete", [alpha], a)
    add("Inbox_Conditions", "From Bob Jones, Sent To the Sales Team, Sent directly to me, Copied (Cc) to me, Subject \"hello; world\" and "
        "Message body \"text\", and Delete", [edit_rule(fill(FROM_BOX, "Bob"), CHECK_NAMES, fill(SENT_TO_BOX, "Sales"), CHECK_NAMES,
                                                       check_box(TO_ME), check_box(CC_ME), fill(SUBJECT_BOX, "hello; world"),
                                                       fill(ia.BODY_BOX, "text"), check_box(DELETE))],
        hers(lambda server: ("AND", [subject("hello", " world"), ("CONTENT", ia.LOOSE, ia.PR_BODY, "text"), ia.sender("Bob Jones")(server),
                                     ("OR", [ia.CC_ME_TEST, ia.TO_ME_TEST, ia.sent_to("Sales Team")(server)])])))
    size = lambda op, kb: ("PROPERTY", op, ia.PR_MESSAGE_SIZE, kb)  # noqa: E731
    add("Inbox_Advanced", "Advanced: at least 5 and at most 9 K, only items with attachments, and high importance; Delete",
        [edit_rule(click(ADVANCED), fill(AT_LEAST, "5"), fill(AT_MOST, "9"), check_box(ATTACHMENTS), check_box(IMPORTANCE),
                   click(IDOK), check_box(DELETE))],
        hers(ia.advanced(("AND", [size(ia.RELOP_GE, 5 * 1024 - 1023), size(ia.RELOP_LE, 9 * 1024),
                                  ("BITMASK", ia.BMR_NEZ, ia.PR_MESSAGE_FLAGS, ia.MSGFLAG_HASATTACH),
                                  ("PROPERTY", ia.RELOP_EQ, ia.PR_IMPORTANCE, 2)]), ia.SELECTED_FORMS)))
    hello = fill(SUBJECT_BOX, "hello")
    add("Inbox_Move", "Move to Projects, and \"Do not process subsequent rules\"",
        [edit_rule(hello, check_box(MOVE), click(MOVE_FOLDER), choose_folder(*ia.MAILBOX, "Projects"), check_box(EXIT))],
        hers(subject("hello"), lambda server, seen: ia.actions(ia.to_folder(server, ia.OP_MOVE, ia._folder(server, "Projects").fid)),
             state=ST_ENABLED | ST_EXIT_LEVEL))
    add("Inbox_Move_Personal", "Move to Personal Folders' Archive, which needs this computer",
        [edit_rule(hello, check_box(MOVE), click(MOVE_FOLDER), choose_folder("Microsoft Exchange", "Personal Folders", "Archive"))],
        hers(subject("hello"), ia.to_personal_folder(ia.OP_MOVE), client=True))
    add("Inbox_Forward", "Forward to Bob Jones, Method Leave message intact",
        [edit_rule(hello, check_box(FORWARD), fill(FORWARD_BOX, "Bob"), CHECK_NAMES, pick(ia.METHOD, 1))],
        hers(subject("hello"), ia.forward_to(["Bob Jones"], 3)))
    add("Inbox_Reply", "Reply with, Template..., the template written and saved",
        [edit_rule(hello, check_box(REPLY), keys(c.ALT, ord("M")), keys(c.ALT, ord("J")), ia.typed_text("Away"), keys(0x09),
                   ia.typed_text("Back soon"), keys(0x1B), edit_rule_to_front)],
        hers(subject("hello"), ia._reply_template), answers={"save changes": c.IDYES})
    add("Inbox_Alert", "Alert with, Action..., text \"Hello\", which needs this computer",
        [edit_rule(hello, check_box(ALERT), click(ALERT_ACTION), fill(ALERT_TEXT, "Hello"), click(IDOK))],
        hers(subject("hello"), ia.actions(ia.action(ia.OP_DEFER_ACTION, ia.alert_data(True, "", "Hello"))), client=True))
    add("Inbox_Custom", "Custom, AdContac's action", [edit_rule(hello, check_box(CUSTOM), pick(CUSTOM_LIST, 0))],
        hers(subject("hello"), ia.actions(ia.action(ia.OP_DEFER_ACTION, ia.custom_data(b"AddSenderToContacts"))), client=True))
    add("Inbox_Two", "two rules added, alpha then beta: the new one goes at the top", [alpha, beta], b, a.but(sequence=105))
    add("Inbox_MoveUp", "two rules, and Move Up on the second", [alpha, beta, select_rule(1), click(MOVE_UP)], a, b.but(sequence=105))
    add("Inbox_Edit", "a rule saved with OK; the assistant opened again, its subject changed to gamma and the rule turned off "
        "with Space, OK", [alpha, click(IDOK), STEP, INBOX_ASSISTANT, select_rule(0), click(EDIT_RULE), fill(SUBJECT_BOX, "gamma"),
                           click(IDOK), select_rule(0), keys(SPACE)], hers(subject("gamma"), state=ST_EXIT_LEVEL), asked=False)
    add("Inbox_DeleteRule", "two rules saved; the assistant opened again and the top one deleted, with Yes",
        [alpha, beta, click(IDOK), STEP, INBOX_ASSISTANT, select_rule(0), click(DELETE_RULE)], a.but(sequence=105),
        messages=["Are you sure you wish to delete the rule?"])
    add("Inbox_Cancel", "a rule added, Cancel and Yes", [alpha], asked=False, end=(click(IDCANCEL),),
        messages=["Some rules have been modified, but have not yet been saved, do you really wish to discard your changes?"])
    return cases


# ----- the Out of Office Assistant --------------------------------------------------------------------------------------

OUT_OF_OFFICE_CASES = ("Oof_OutOfOffice_Reply", "Oof_No_Text", "Oof_Rule_And_Reply", "Oof_Back_In_Office", "Oof_On_At_Start_Yes",
                       "Oof_On_At_Start_No", "Oof_Subject", "Oof_From_Two", "Oof_SentTo_Or_ToMe", "Oof_Anded", "Oof_Move_Projects",
                       "Oof_Forward_Attachment", "Oof_Alert_Text", "Oof_Two_Rules", "Oof_Saved_Then_Edited",
                       "Oof_Saved_Then_Deleted", "Oof_Cancel", "Oof_No_Condition", "Oof_Advanced_Not_Match")


def opened_in_outlook_98(steps: Sequence[Callable]) -> List[Callable]:
    """Outlook 97's steps with Outlook 98's ways of opening the Out of Office Assistant and the Rules Wizard."""
    out: List[Callable] = []
    at, old = 0, ia.OOF_ASSISTANT
    while at < len(steps):
        if len(steps) - at >= len(old) and all(x is y for x, y in zip(steps[at:at + len(old)], old)):
            out += OUT_OF_OFFICE
            at += len(old)
        else:
            out.append(steps[at])
            at += 1
    return in_outlook_98(out)


def out_of_office_cases() -> List[Case]:
    found = {case.name.replace("R6D_", ""): case for case in (
        *ia._oof_state_cases(), *ia._condition_cases(), *ia._action_cases(), *ia._list_cases(), *ia._advanced_cases(),
        *ia._more_oof_cases())}
    return [replace(found[name], name=name, section=SECTION, covers="Tools > Out of Office Assistant..., as Outlook 97's case: "
                    + found[name].covers, start=opened_in_outlook_98(found[name].start)) for name in OUT_OF_OFFICE_CASES]


# ----- the Rules Wizard and the assistants' rules -----------------------------------------------------------------------

def wizard_cases() -> List[Case]:
    cases: List[Case] = []

    def add(name, covers, start, expect, check, **more):
        cases.append(Case(name, SECTION, covers, [], [], expect, start=start, check=check, **more))
    alpha = subject_rule("alpha")
    made = TO_ASSISTANT + INBOX_ASSISTANT + alpha + [click(IDOK), STEP]
    question = [noting("question", shown)]
    add("Wizard_Yes", "a rule made in the Inbox Assistant (Subject alpha, Delete); the Rules Wizard chosen in the Add-In Manager and "
        "opened: it asks to convert the rule. With Yes nothing is converted or shown, and the rule stays on: the assistant's rule has "
        "no PR_RULE_PROVIDER_DATA", made + TO_WIZARD + W + question + YES, [], every(SWITCHED, lambda emu, built: []
        if emu.messages == [c.NO_RULES_TO_EXPORT] else [f"Outlook showed {emu.messages}"], lambda emu, built: []
        if len(assistant_rows(emu)) == 1 and rules_now(emu)[0][2] & ST_ENABLED else [f"the server has {rules_now(emu)}"]))
    add("Wizard_No", "the same, with No: the rule stays on the server", made + TO_WIZARD + W + question + NO, [], every(SWITCHED,
        lambda emu, built: [] if len(assistant_rows(emu)) == 1 else [f"the server has {assistant_rows(emu)}"]))
    add("Wizard_Off", "the same, with the rule turned off in the Inbox Assistant", TO_ASSISTANT + INBOX_ASSISTANT + alpha
        + [select_rule(0), keys(SPACE), click(IDOK), STEP] + TO_WIZARD + W + question, [], SWITCHED)
    add("Wizard_OutOfOffice", "a rule and an AutoReply text made in the Out of Office Assistant, and the Rules Wizard: nothing is asked, "
        "and OK leaves both on the server", OUT_OF_OFFICE + [check_box(ia.OUT_OF_OFFICE)] + fill(ia.REPLY_TEXT, "Away") + alpha
        + [click(IDOK), STEP, noting("on_server", rules_now)] + W + question, [],
        lambda emu, built: [] if len(assistant_rows(emu)) >= 1 and len(rules_now(emu)) >= 2 else [f"the server has {rules_now(emu)}"])
    # "I want to use the Inbox Assistant instead", and the Add-In Manager after it
    instead = W + [noting("question", shown), click(CONVERT_NO), click(USE_ASSISTANT), click(IDOK), STEP, click(IDOK), STEP]
    add("Instead", "an Inbox Assistant rule on the server: No, \"I want to use the Inbox Assistant instead\" and OK, and the Rules Wizard "
        "window's OK; the Tools menu; the Add-In Manager, where the box beside Rules Wizard is empty, and is ticked; the Rules Wizard "
        "asks again", instead + note_tools("to_assistant") + TO_WIZARD + W + NO, [],
        every(SWITCHED, lambda emu, built: [] if dict(emu.state["noted"]["to_wizard_before"])["Rules Wizard"] is False
              else ["the box beside Rules Wizard was ticked"], rows_left(Delete_alpha=1)), server_setup=srv.assistant(srv.plain("alpha")))
    add("Instead_Edit", "the same choice, and the Inbox Assistant opened: it lists the rule, whose OP_DELETE isn't one of its "
        "actions; its subject is changed and Delete ticked. The row keeps its name and provider data, and Yes in the Rules Wizard "
        "converts it", instead + INBOX_ASSISTANT + [select_rule(0), click(EDIT_RULE)] + fill(SUBJECT_BOX, "gamma")
        + [check_box(DELETE), click(IDOK), click(IDOK), STEP,
           noting("on_server", lambda emu: srv._inbox(srv._server(emu)).rules)] + TO_WIZARD + W + YES,
        [expected(RuleSpec([(0xCD, words("gamma"))], [srv.TO_DELETED_ITEMS, (0x142, None)], name="Delete alpha"))],
        every(menu_is("to_wizard", "Rules Wizard...", "Inbox Assistant...", True), rows_left()),
        answers={"invalid actions": c.IDYES}, server_setup=srv.assistant(srv.plain("alpha")))
    # what becomes of the Rules Wizard's own rules while the Inbox Assistant is chosen
    category = RuleSpec([BUDGET], [BUSINESS], name="Budget")
    cases.append(Case("Own_Rules", SECTION, "a client-only rule made in the Rules Wizard and saved; the Inbox Assistant chosen in the "
                      "Add-In Manager and opened, which lists nothing; Budget mail arrives; then the Rules Wizard chosen and opened: "
                      "its rules are still there", [category], [click(IDOK), STEP] + TO_ASSISTANT + INBOX_ASSISTANT
                      + [noting("listed", lambda emu: user32.send(emu, c._control(emu, ia.RULE_LIST), 0x018B)), click(IDCANCEL), STEP,
                         arrive("Budget review")] + TO_WIZARD + W, [expected(category)],
                      check=every(messages_shown("is a client-only rule"), SWITCHED,
                                  mail_is(Budget_review={"folder": "Inbox", "categories": ["Business"]}))))
    return cases


def cases() -> List[Case]:
    return inbox_cases() + out_of_office_cases() + wizard_cases()
