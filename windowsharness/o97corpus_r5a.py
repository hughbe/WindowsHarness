"""Outlook 97 corpus cases from the fifth coverage round, group a (windowsharness.o97corpus): the Office Assistant
in the Rules Wizard.

The Rules Wizard asks MSO97.DLL's Assistant (IOutlookExtCallback::GetOfficeCharacter) to help with it as an Office
wizard: StartWizard shows the teaser balloon "Would you like help with this feature?", the wizard's own Office
Assistant button turns that help off and on, and each page then has a tip balloon. A message the wizard shows goes
to the Assistant's balloon only while the Assistant is shown and its "Display alerts" option is on; otherwise it is
a message box.

* Assistant_Teaser_Yes: the teaser's "Yes, please provide help" (event 3, ShowHelp), the tip on the next page, and
  the Office Assistant button, which closes the tip and hides the Assistant.
* Assistant_Button_Twice: the Office Assistant button pressed twice, the second time with the Assistant's help off,
  then "Help with this feature" in the balloon it shows (events 1 and 3).
* Assistant_Alerts_On and Assistant_Alerts_Off: a value left unset on the conditions page, with "Display alerts" on
  (a balloon) and turned off in the Assistant's own Options dialog first (a message box).

Each case is a user's steps in Outlook 97's own windows, as o97corpus's are, and checks what was shown.
"""

from __future__ import annotations

from typing import Callable, Dict, List, Optional, Tuple

from . import outlook97, user32
from .o97corpus import ALT, DELETE_IT, ENTER, RULES_WIZARD, SENT_DIRECTLY, Built, Case, RuleSpec, keys, words
from .o97corpus_bc import FINISH, NEXT, named, new, rule, set_value, ticks

TEASER = "Would you like help with this feature?"  # mso7enu.dll's, with "Yes, please provide help" and "No, don't
# provide help now"
HELP_KIND = "What kind of help would you like?"  # with "Help with this feature" and "Help with something else"
WELCOME_TIP = "Welcome to the Rules Wizard."  # the tip for the first page (RULESWIZ.DLL's strings)
CONDITIONS_TIP = "Conditions"  # the tip for the conditions page
NOT_SET_LINES = ("A value in the Rule Description box has not been set.\n"
                 "To set a value, click underlined words at the bottom of the Rules Wizard.")

# ----- the Assistant and its balloons -------------------------------------------------------------------------------


def balloons(emu) -> List[Tuple[int, str, str]]:
    """The balloons shown: (window, heading, body with its lines joined by spaces)."""
    found = []
    for h, w in user32.windows(emu).items():
        if w.cls.name.upper() == "MSOBALLOON" and w.visible:
            heading, body = outlook97.balloon_text(emu, h)
            found.append((h, heading, " ".join(body)))
    return found


def assistant_shown(emu) -> bool:
    """Whether the Assistant's character is on the screen: a shown MSOASSISTANT window (MSO97 keeps a second one
    off the screen, at x -10000)."""
    return any(w.visible and w.cls.name.upper() == "MSOASSISTANT" and w.rect[0] > -10000
               for w in user32.windows(emu).values())


NOTES: Dict[str, Dict[str, dict]] = {}  # case name -> tag -> what the case's steps saw


def note(case: str, tag: str) -> Callable:
    """A step: keep the balloons shown and whether the Assistant is shown, for the case's check."""
    def step(emu):
        NOTES.setdefault(case, {})[tag] = {"balloons": [(heading, body) for _, heading, body in balloons(emu)],
                                           "assistant": assistant_shown(emu)}
    return step


def saw(case: str, wanted: Dict[str, Tuple[List[Tuple[str, str]], Optional[bool]]]) -> Callable:
    """A check: at each tag, the balloons shown were these (heading, the start of the body), and the Assistant was
    shown or not (None: either)."""
    def check(emu, built: Built) -> List[str]:
        problems = []
        seen = NOTES.get(case, {})
        for tag, (shown, asst) in wanted.items():
            got = seen.get(tag)
            if got is None:
                problems.append(f"{tag}: not reached")
                continue
            if len(got["balloons"]) != len(shown) or any(
                    heading != h or not body.startswith(b) for (heading, body), (h, b) in zip(got["balloons"], shown)):
                problems.append(f"{tag}: balloons {got['balloons']}, not {shown}")
            if asst is not None and got["assistant"] != asst:
                problems.append(f"{tag}: the Assistant {'is' if got['assistant'] else 'is not'} shown")
        return problems
    return check


def label(text: str, index: int) -> Callable:
    """A step: click the index'th label (a round, owner-drawn button) of the balloon whose heading or body has the
    text, as the user does."""
    def step(emu):
        ws = user32.windows(emu)
        for h, heading, body in balloons(emu):
            if text in body or text in heading:
                labels = [k for k in ws[h].children if ws[k].visible and ws[k].cls.name.upper() == "BUTTON"
                          and ws[k].style & 0xF == 0xB and ws[k].text != b"OK"]  # BS_OWNERDRAW
                w, hh = ws[labels[index]].client_size
                user32.click(emu, labels[index], w // 2, hh // 2)
                return
        raise LookupError(f"no balloon with {text!r}: {balloons(emu)}")
    return step


def balloon_button(text: bytes) -> Callable:
    """A step: click the shown balloon's button with this text (its & left out)."""
    def step(emu):
        ws = user32.windows(emu)
        for h, w in ws.items():
            if w.visible and w.cls.name.upper() == "MSOBALLOON":
                for k in w.children:
                    if ws[k].visible and ws[k].text.replace(b"&", b"") == text:
                        cw, ch = ws[k].client_size
                        user32.click(emu, k, cw // 2, ch // 2)
                        return
        raise LookupError(f"no balloon button {text!r}")
    return step


def click_assistant(emu) -> None:
    """A step: click the Assistant's character, which shows its "What would you like to do?" balloon."""
    for h, w in user32.windows(emu).items():
        if w.visible and w.cls.name.upper() == "MSOASSISTANT" and w.rect[0] > -10000:
            cw, ch = w.client_size
            user32.click(emu, h, cw // 2, ch // 2)
            return
    raise LookupError("the Assistant isn't shown")


def wizard_click(ident: int = 0, text: Optional[bytes] = None) -> Callable:
    """A step: click a control of the Rules Wizard (the shown #PROPSHEET) by its ID or text with the mouse. This
    also works while a balloon is the active window: the click activates the wizard (WM_MOUSEACTIVATE)."""
    def step(emu):
        ws = user32.windows(emu)
        for top, w in ws.items():
            if w.style & 0x40000000 or not w.visible or w.cls.name != "#PROPSHEET":  # WS_CHILD
                continue
            found = []

            def walk(h):
                for c in ws[h].children:
                    if ws[c].visible:
                        if (text is None and ws[c].menu == ident) or (text is not None and ws[c].text == text):
                            found.append(c)
                        walk(c)
            walk(top)
            if found:
                cw, ch = ws[found[0]].client_size
                user32.click(emu, found[0], cw // 2, ch // 2)
                return
        raise LookupError(f"no wizard control {ident or text!r}")
    return step


ASSISTANT_BUTTON = wizard_click(0x4001)  # the wizard's own Office Assistant button
WIZARD_NEXT = wizard_click(text=b"&Next >")


def drawn_texts(emu) -> List[str]:
    """The texts the active window draws when painted: Office's SDM dialogs (BOSA_SDM_MSO96) have no child
    windows to read."""
    h = user32.GetActiveWindow(emu)
    user32.invalidate(emu, h)
    start = len(emu.gdi_log)
    user32.send(emu, h, 0x000F)  # WM_PAINT
    return [a[1].decode("cp1252", "replace") for n, _hdc, a, _t in emu.gdi_log[start:] if n == "Text" and a[1].strip()]


def note_options(case: str) -> Callable:
    """A step: keep the active window's class, title and drawn texts, for the case's check."""
    def step(emu):
        h = user32.GetActiveWindow(emu)
        w = user32.windows(emu).get(h)
        NOTES.setdefault(case, {})["options"] = {"class": w.cls.name if w else None, "title": w.text if w else None,
                                                 "texts": drawn_texts(emu)}
    return step


def options_dialog(case: str) -> Callable:
    """A check: the Assistant's Options dialog was shown, with its Display alerts box."""
    def check(emu, built: Built) -> List[str]:
        got = NOTES.get(case, {}).get("options")
        if not got or got["class"] != "BOSA_SDM_MSO96" or got["title"] != b"Office Assistant" \
                or "Display alerts" not in got["texts"]:
            return [f"the Office Assistant's Options dialog wasn't shown: {got}"]
        return []
    return check


def message_was(text: str) -> Callable:
    """A check: Outlook showed this message and no other. A message box keeps the line feed; the Assistant's balloon
    shows a space for it (RULESWIZ.DLL changes it before DoAlert)."""
    def check(emu, built: Built) -> List[str]:
        if list(built.messages) != [text]:
            return [f"messages {list(built.messages)}, not {[text]}"]
        return []
    return check


def both(*checks: Callable) -> Callable:
    def check(emu, built: Built) -> List[str]:
        return [p for c in checks for p in c(emu, built)]
    return check


# ----- cases ---------------------------------------------------------------------------------------------------------

PLAIN = [rule([SENT_DIRECTLY], [DELETE_IT], name="Plain")]
PLAIN_REST = ticks(0xC8) + [NEXT] + ticks(0x12D) + [NEXT, NEXT] + named("Plain") + [FINISH]  # sent directly to me
WORDS = [rule([(0xCD, words("budget"))], [DELETE_IT], name="Words")]


def words_rule() -> List[Callable]:
    """New rule: "with specific words in the subject", Next with its value unset (the message), then the value."""
    return (new() + [NEXT] + ticks(0xCD) + [NEXT] + set_value("specific words", words("budget")) + [NEXT]
            + ticks(0x12D) + [NEXT, NEXT] + named("Words") + [FINISH])


def cases() -> List[Case]:
    teaser = ("Office Assistant", TEASER)
    welcome = (WELCOME_TIP, "With this wizard, you can automate actions for messages.")
    conditions = (CONDITIONS_TIP, "In this step, you specify the conditions you want Outlook to check for")
    name = "Assistant_Teaser_Yes"
    yes = Case(
        name, "Rules", "the teaser's Yes, please provide help; the tip on the next page; the Office Assistant button",
        [RuleSpec(steps=new() + [note(name, "page 1"), label(TEASER, 0), note(name, "yes"), WIZARD_NEXT,
                                 note(name, "conditions"), ASSISTANT_BUTTON, note(name, "button")] + PLAIN_REST)],
        expect=PLAIN,
        check=saw(name, {"page 1": ([teaser], True), "yes": ([welcome], True), "conditions": ([conditions], True),
                         "button": ([], False)}))
    name = "Assistant_Button_Twice"
    twice = Case(
        name, "Rules", "the Office Assistant button twice, then Help with this feature",
        [RuleSpec(steps=new() + [note(name, "page 1"), ASSISTANT_BUTTON, note(name, "off"), ASSISTANT_BUTTON,
                                 note(name, "on"), label(HELP_KIND, 0), note(name, "help"), WIZARD_NEXT,
                                 note(name, "conditions")] + PLAIN_REST)],
        expect=PLAIN,
        check=saw(name, {"page 1": ([teaser], True), "off": ([], False),
                         "on": ([("Office Assistant", HELP_KIND)], True), "help": ([welcome], True),
                         "conditions": ([conditions], True)}))
    alerts_on = Case(
        "Assistant_Alerts_On", "Rules", "a value left unset with Display alerts on: the Assistant's balloon",
        [RuleSpec(steps=words_rule())], expect=WORDS, check=message_was(NOT_SET_LINES.replace("\n", " ")))
    name = "Assistant_Alerts_Off"
    alerts_off = Case(
        name, "Rules", "Display alerts turned off in the Office Assistant's Options, then a value left unset",
        [RuleSpec(steps=words_rule())], expect=WORDS,
        start=[click_assistant, balloon_button(b"Options"), note_options(name), keys(ALT, ord("D")), keys(ENTER)]
        + RULES_WIZARD,
        check=both(options_dialog(name), message_was(NOT_SET_LINES)))
    return [yes, twice, alerts_on, alerts_off]
