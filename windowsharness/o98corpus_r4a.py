"""Outlook 98's junk filter: the cases of o98corpus_r4's JunkFilter section.

The filter is turned on in the Organize pane (Tools > Organize > Junk E-Mail), a web page the harness can't show without
Internet Explorer 4. organize98 gives Outlook the commands the page's buttons send, so what Outlook does with them is run,
and the page itself isn't."""

from __future__ import annotations

from dataclasses import replace
from typing import Callable, Dict, List, Optional, Sequence

from . import o97corpus as c, o98corpus, organize98 as org
from .o97corpus import CONFLICT_CLIENT, Case, RuleSpec, click, expected
from .o97corpus_bc import IDNO, NEXT, messages_shown
from .o97corpus_file import every
from .o97corpus_run import BUDGET, BUSINESS, after_ok, downloaded
from .o98corpus_r2 import JUNK_PROPERTY, PR_BODY, Mail, deliveries, holds, prop_is
from .o98corpus_r3 import W, new, noting
from .o98corpus_r3b import SAVED, dialog_to_front, on_conflict
from .o98corpus_r4 import flags_are

SECTION = "JunkFilter"
PST = dict(profile_setup=c.personal_folders_default)
STEP = (lambda emu: None)  # lets Outlook finish what the last step started
FOLDER = "C:\\WINDOWS\\Application Data\\Microsoft\\Outlook\\"
JUNK_LIST, ADULT_LIST, EXCEPTIONS = "Junk Senders.txt", "Adult Content Senders.txt", "Exception List.txt"
OPTIONS_KEY = "Software\\Microsoft\\Office\\8.0\\Outlook\\"
DISABLING = "Deleting or disabling this rule may cause junk e-mail coloring not to work properly.  Would you like to continue anyway?"
# The Rules Wizard opened after the feature was turned off, which uploads the rules and may leave a row the wizard then says
# conflicts with them (the rows of an upload are deleted from a table that drops them at once): Client
OPEN = W + [on_conflict(CONFLICT_CLIENT), STEP]
NOT_ON = "You must first turn on the junk e-mail feature. To set this option, click Organize, and then click Junk E-mail."
ADDED = "The senders of the selected messages have been added to your Junk E-mailers list."
HOW = ("(turned on with the command the Organize pane's Turn on button sends Outlook; the pane isn't shown, as the "
       "harness has no Internet Explorer 4)")

JUNK, ADULT, EXCEPTION = "Junk E-mail Rule", "Adult Content Rule", "Exception List"
JUNK_WORDS, ADULT_WORDS = "extra income", "must be 18"  # one phrase from each of the filter's two lists of words


def rule(name: str, on: bool = True, **more) -> dict:
    elements = {JUNK: ["0x00EB", "0x012C"], ADULT: ["0x00EC", "0x012C"], EXCEPTION: ["0x00E9", "0x0143"]}
    return {"name": name, "enabled": on, "event": "received", "elements": elements[more.pop("like", name)],
            "values": {}, **more}


# ----- the Organize pane's commands -------------------------------------------------------------------------------------

LINK = {"junk": "changejunkemail", "adult": "changeadult"}


def picks(kind: str, how: int, folder: int = org.JUNK_FOLDER) -> Callable:
    """A step: "move" or "color", and the folder, picked in the page's lists for Junk (or Adult Content) messages."""
    def step(emu):
        page = emu.state.setdefault("organize_page", org.Page())
        page.picked[f"{kind}_action_sel"], page.picked[f"{kind}_action_folder"] = how, folder
    return step


def follows(link: str) -> List[Callable]:
    """Steps: the page's link outlcmd://<link>, with the page as the steps before left it."""
    return [lambda emu: org.command(link, emu.state.setdefault("organize_page", org.Page()))(emu), STEP]


def turn_on(kind: str = "junk", how: int = org.COLOR, folder: int = org.JUNK_FOLDER) -> List[Callable]:
    return [picks(kind, how, folder)] + follows(LINK[kind] + "/turnon/")


def turn_off(kind: str = "junk") -> List[Callable]:
    return follows(LINK[kind] + "/turnoff/")


def make_folder(name: str) -> List[Callable]:
    """Create New Folder: the name, OK, and No to a shortcut in the Outlook Bar."""
    return [noting("new_folder_dialog", o98corpus_dialog)] + c.replace_text(4097, name) \
        + [click(1), STEP, noting("shortcut_question", o98corpus_dialog), click(4353), STEP, STEP]


def o98corpus_dialog(emu) -> List:
    """The active dialog's title and the text of what it shows."""
    from . import user32

    windows = user32.windows(emu)
    dialog = windows[user32.GetActiveWindow(emu)]
    return [dialog.text.decode("cp1252")] + [windows[h].text.decode("cp1252") for h in dialog.children
                                             if windows[h].visible and windows[h].text]


MOVE_JUNK = turn_on(how=org.MOVE) + make_folder("Junk E-mail")
MOVE_ADULT = turn_on("adult", org.MOVE) + make_folder("Junk E-mail")
MOVE_BOTH = MOVE_JUNK + turn_on("adult", org.MOVE)  # the folder is there by then


# ----- what the filter leaves behind ------------------------------------------------------------------------------------

def list_files(emu) -> Dict[str, str]:
    """The three lists' files, as they are on the disk."""
    return {path: bytes(data).decode("cp1252") for path, data in emu.files.items()
            if path.endswith((JUNK_LIST.upper(), ADULT_LIST.upper(), EXCEPTIONS.upper()))}


def switches(emu) -> Dict[str, object]:
    """The registry's values the feature uses: FiddledWithJunkEmail and Disable, and the profile's 000b0371 (property
    0x0371000B), the filter's switch."""
    from . import registry

    names = {"fiddledwithjunkemail", "disable", "000b0371"}
    return {f"{path}\\{name}": bytes(value[1]).hex() for (root, path), values in registry.table(emu).items()
            for name, value in values.items() if name.lower() in names}


def state(emu) -> Dict[str, object]:
    return {"lists": list_files(emu), "switches": switches(emu),
            "page": [name for name, on in emu.state.get("organize_page", org.Page()).shown.items() if on]}


NOTE = noting("filter", state)


def lists_are(**wanted: Optional[bytes]):
    """A check: the lists' files (junk, adult and exceptions), None for one that isn't there."""
    names = {"junk": JUNK_LIST, "adult": ADULT_LIST, "exceptions": EXCEPTIONS}

    def check(emu, built) -> List[str]:
        got = {k: emu.files.get((FOLDER + name).upper()) for k, name in names.items()}
        return [f"{names[k]} holds {got[k]!r}, not {want!r}" for k, want in wanted.items()
                if (None if got[k] is None else bytes(got[k])) != want]
    return check


def filter_is(on: bool):
    """A check: the profile's switch for the filter."""
    def check(emu, built) -> List[str]:
        got = [v for k, v in switches(emu).items() if k.endswith("000b0371")]
        return [] if got == (["0100"] if on else ["0000"]) or (not got and not on) else [f"the switch is {got}"]
    return check


def list_file(name: str, data: bytes) -> Callable:
    """A step: one of the lists' files written, as by Notepad."""
    def step(emu):
        emu.files[(FOLDER + name).upper()] = bytearray(data)
    return step


def disabled(emu) -> None:
    """A step: JunkEmail\\Disable set to 1 in the user's registry, as with the Registry Editor."""
    import struct

    from . import registry

    registry.table(emu).setdefault((0x80000001, OPTIONS_KEY + "JunkEmail"), {})["Disable"] = (4, struct.pack("<I", 1))


# ----- making the rules -------------------------------------------------------------------------------------------------

def making_cases() -> List[Case]:
    cases: List[Case] = []

    def add(name: str, covers: str, steps: Sequence[Callable], rules: Sequence[dict], own_flags: dict, *checks, window=(),
            export_flags: Optional[dict] = None, on: Optional[bool] = True, pst: bool = True, **more):
        flags = flags_are(own=own_flags, **({"export": export_flags} if export_flags is not None else {}))
        checks = [flags, *checks] + ([filter_is(on)] if on is not None else [])
        cases.append(Case(name, SECTION, covers + (" " + HOW if steps else ""), [], list(window), list(rules),
                          start=list(steps) + [NOTE] + OPEN, check=every(*checks), **(PST if pst else {}), **more))

    color = {EXCEPTION: [1, 1, 0x20]}
    add("On_Color", "Junk messages turned on with the page's default, \"color\": only the rule Exception List is made, "
        "with Flags 0x20", turn_on(), [rule(EXCEPTION)], color, export_flags=color)
    add("On_Move", "Junk messages turned on with \"move\" and the folder Junk E-Mail, which doesn't exist: Create New "
        "Folder with its name typed, and No to a shortcut in the Outlook Bar", MOVE_JUNK,
        [rule(JUNK), rule(EXCEPTION)], {JUNK: [1, 1, 0x08], **color}, export_flags={JUNK: [1, 1, 0x08], **color})
    add("On_Move_Deleted", "Junk messages turned on with \"move\" and Deleted Items", turn_on(how=org.MOVE, folder=org.DELETED_ITEMS),
        [rule(JUNK), rule(EXCEPTION)], {JUNK: [1, 1, 0x08], **color})
    add("On_Move_OtherFolder", "Junk messages turned on with \"move\" and Other Folder..., with Archive picked",
        turn_on(how=org.MOVE, folder=org.OTHER_FOLDER) + c.folder(["Personal Folders", "Archive"]).steps + [STEP],
        [rule(JUNK), rule(EXCEPTION)], {JUNK: [1, 1, 0x08], **color})
    add("Adult_On_Color", "Adult Content messages turned on with \"color\"", turn_on("adult"), [rule(EXCEPTION)], color)
    add("Adult_On_Move", "Adult Content messages turned on with \"move\" and the page's Junk E-Mail folder, which is made",
        MOVE_ADULT, [rule(ADULT), rule(EXCEPTION)], {ADULT: [1, 1, 0x10], **color}, export_flags={ADULT: [1, 1, 0x10]})
    both = {JUNK: [1, 1, 0x08], ADULT: [1, 1, 0x10], **color}
    add("Both_On_Move", "Junk messages turned on with \"move\", then Adult Content messages: the folder made "
        "for the first is used, and Adult Content Rule is put first", MOVE_BOTH,
        [rule(ADULT), rule(JUNK), rule(EXCEPTION)], both, export_flags=both)
    off = {JUNK: [0, 0, 0x08], EXCEPTION: [0, 0, 0x20]}
    add("Off", "Junk messages turned on with \"move\", then off: the rules stay, turned off", MOVE_JUNK + turn_off(),
        [rule(JUNK, False), rule(EXCEPTION, False)], off, on=False)
    add("One_Off", "both turned on with \"move\", then Junk messages off: the filter and Exception List stay on",
        MOVE_BOTH + turn_off(), [rule(ADULT), rule(JUNK, False), rule(EXCEPTION)],
        {JUNK: [0, 0, 0x08], ADULT: [1, 1, 0x10], **color})
    add("On_Again", "Junk messages turned on with \"move\", off and on again: the same rules are turned on, and no folder is "
        "asked for", MOVE_JUNK + turn_off() + follows(LINK["junk"] + "/turnon/"), [rule(JUNK), rule(EXCEPTION)],
        {JUNK: [1, 1, 0x08], **color})
    add("Change_ToColor", "Junk messages turned on with \"move\", then \"color\" picked in the page's list",
        MOVE_JUNK + [picks("junk", org.COLOR)] + follows(LINK["junk"] + "/action/"),
        [rule(JUNK, False), rule(EXCEPTION)], {JUNK: [0, 0, 0x08], **color})
    add("Change_ToMove", "Junk messages turned on with \"color\", then \"move\" picked in the page's list, with Deleted Items",
        turn_on() + [picks("junk", org.MOVE, org.DELETED_ITEMS)] + follows(LINK["junk"] + "/action/"),
        [rule(JUNK), rule(EXCEPTION)], {JUNK: [1, 1, 0x08], **color})
    add("Change_Folder", "Junk messages turned on with \"move\", then Deleted Items picked as the folder",
        MOVE_JUNK + [picks("junk", org.MOVE, org.DELETED_ITEMS)] + follows(LINK["junk"] + "/folder/"),
        [rule(JUNK), rule(EXCEPTION)], {JUNK: [1, 1, 0x08], **color})
    add("Folder_Named", "Junk messages turned on with \"move\", the new folder named Spam, then Adult Content messages: Spam "
        "isn't the page's folder, so a folder is asked for again", turn_on(how=org.MOVE) + make_folder("Spam") + MOVE_ADULT,
        [rule(ADULT), rule(JUNK), rule(EXCEPTION)], both)
    add("Folder_Cancel", "Junk messages turned on with \"move\" and Create New Folder cancelled: the feature is off again, and "
        "Exception List is left, turned off", turn_on(how=org.MOVE) + [click(c.IDCANCEL), STEP], [rule(EXCEPTION, False)],
        {EXCEPTION: [0, 0, 0x20]}, on=False)

    # the Rules Wizard's window with the rules
    named = {"Mine": [1, 1, 0x08], **color}
    add("Rename", "Junk messages turned on with \"move\", and the rule renamed in the Rules Wizard: it keeps its Flags, by "
        "which Outlook finds it, so turning the feature off turns it off", MOVE_JUNK + W + c.rename(0, "Mine") + [click(c.IDOK), STEP]
        + turn_off(), [rule("Mine", False, like=JUNK), rule(EXCEPTION, False)], {"Mine": [0, 0, 0x08], EXCEPTION: [0, 0, 0x20]},
        on=False)
    add("Copy", "both turned on with \"move\", and Junk E-mail Rule copied in the Rules Wizard: the copy has Flags 0",
        MOVE_BOTH, [rule(ADULT), rule(JUNK), rule(EXCEPTION), rule("Copy of " + JUNK, False, like=JUNK)],
        {**both, "Copy of " + JUNK: [0, 0, 0]}, window=[c.select_rule(1), click(c.COPY)])
    add("Delete", "Junk E-mail Rule deleted in the Rules Wizard, and the feature turned off and on again with Deleted Items: the "
        "rule is made again", MOVE_JUNK + W + c.press(0, c.DELETE) + [click(c.IDOK), STEP] + turn_off()
        + turn_on(how=org.MOVE, folder=org.DELETED_ITEMS), [rule(JUNK), rule(EXCEPTION)], {JUNK: [1, 1, 0x08], **color},
        answers={"Delete rule": c.IDYES})
    add("Toggle", "Junk E-mail Rule and Exception List turned off in the Rules Wizard's list: the filter's own switch stays on",
        MOVE_JUNK, [rule(JUNK, False), rule(EXCEPTION, False)], off, window=c.toggle(0) + c.toggle(1) + [dialog_to_front])
    add("Toggle_No", "Exception List turned off in the list, and No to Outlook's question", turn_on(), [rule(EXCEPTION)], color,
        messages_shown(DISABLING), window=c.toggle(0) + [dialog_to_front], answers={"Deleting or disabling": IDNO})
    add("MoveDown", "Exception List moved above Junk E-mail Rule", MOVE_JUNK, [rule(EXCEPTION), rule(JUNK)],
        {JUNK: [1, 1, 0x08], **color}, window=c.press(1, c.MOVE_UP))
    add("Import", "both turned on with \"move\", exported, all three rules deleted, and the file imported: their Flags come from "
        "the file", MOVE_BOTH, [rule(ADULT), rule(JUNK), rule(EXCEPTION)], both,
        window=c.export_to(SAVED) + (c.press(0, c.DELETE) + [dialog_to_front]) * 3 + c.import_from(SAVED),
        answers={"Delete rule": c.IDYES})
    add("Mailbox_Color", "the mailbox the default store: Junk messages turned on with \"color\"", turn_on(), [rule(EXCEPTION)],
        color, pst=False)
    add("Mailbox_Both", "the mailbox the default store: both turned on with \"move\"", MOVE_BOTH,
        [rule(ADULT), rule(JUNK), rule(EXCEPTION)], both, pst=False)
    return cases



# ----- which messages the filter marks ----------------------------------------------------------------------------------

def marks(pst: bool = True, **wanted: Optional[int]):
    """A check: the junk-mail property (0x1083) of each message, by its subject with _ for a space; None: it has none."""
    return every(*(prop_is(pst, subject.replace("_", " "), JUNK_PROPERTY, value) for subject, value in wanted.items()))


def mail(subject: str, text: str = "Lunch at noon.", **more) -> Mail:
    return Mail(subject, props={PR_BODY: text, **more.pop("props", {})}, **more)


def lee(subject: str, text: str = "Lunch at noon.") -> Mail:
    return mail(subject, text, smtp_sender="lee@example.com")


def filter_cases() -> List[Case]:
    cases: List[Case] = []

    def add(name: str, covers: str, start: Sequence[Callable], mails: Sequence[Mail], wanted: Dict[str, Optional[int]], *checks,
            rules: Sequence[dict] = (rule(EXCEPTION),), pst: bool = True, made: Sequence[RuleSpec] = (), window=(), **more):
        cases.append(Case(name, SECTION, covers + " " + HOW, list(made), list(window) or after_ok(*deliveries(mails, pst)), list(rules),
                          start=list(start) + [NOTE] + OPEN, check=every(marks(pst, **wanted), *checks), **(PST if pst else {}), **more))

    junk, adult, both = (mail("Junk words", JUNK_WORDS), mail("Adult words", ADULT_WORDS),
                         mail("Both words", f"{ADULT_WORDS}, {JUNK_WORDS}"))
    words = [mail("Plain"), junk, adult, both, mail("In capitals", JUNK_WORDS.upper()), mail(f"{JUNK_WORDS} subject")]
    marked = {"Plain": None, "Junk_words": 1, "Adult_words": 2, "Both_words": 1, "In_capitals": 1,
              f"{JUNK_WORDS} subject": None}
    add("Words", "Junk messages turned on with \"color\": messages with no word of the filter's lists, with one of the junk "
        "list's, one of the adult list's, one of each, one in capitals, and a word of the list for the body in the subject only",
        turn_on(), words, marked, holds(True, Inbox=[m.subject for m in words]))
    add("Words_AdultOnly", "only Adult Content messages turned on: the filter still looks for both kinds", turn_on("adult"),
        [mail("Plain"), junk, adult], {"Plain": None, "Junk_words": 1, "Adult_words": 2})
    add("Words_Off", "the same messages with the feature never turned on", [], [mail("Plain"), junk, adult],
        {"Plain": None, "Junk_words": None, "Adult_words": None}, rules=())
    add("Words_TurnedOff", "the same messages with Junk messages turned on, then off", turn_on() + turn_off(),
        [mail("Plain"), junk, adult], {"Plain": None, "Junk_words": None, "Adult_words": None}, rules=[rule(EXCEPTION, False)])
    add("Words_Disabled", "Junk messages turned on, and JunkEmail\\Disable set to 1 in the registry", turn_on() + [disabled],
        [mail("Plain"), junk, adult], {"Plain": None, "Junk_words": None, "Adult_words": None})
    add("Subject_Pairs", "Junk messages turned on: a subject with one half of a pair the filter's list has, and with both",
        turn_on(), [mail("Lunch!"), mail("Lunch is free"), mail("Lunch is free!")],
        {"Lunch!": None, "Lunch_is_free": None, "Lunch_is_free!": 1})
    add("Digits", "Junk messages turned on: senders whose addresses start with 7 and with 8 digits", turn_on(),
        [mail("Seven", smtp_sender="1234567@example.org"), mail("Eight", smtp_sender="12345678@example.org")],
        {"Seven": None, "Eight": 1})
    add("Moved", "both turned on with \"move\": the messages are marked and moved", MOVE_BOTH, [mail("Plain"), junk, adult, both],
        {"Plain": None, "Junk_words": 1, "Adult_words": 2, "Both_words": 1},
        holds(True, **{"Inbox": ["Plain"], "Junk E-mail": ["Junk words", "Adult words", "Both words"]}),
        rules=[rule(ADULT), rule(JUNK), rule(EXCEPTION)])
    add("Moved_JunkOnly", "only Junk messages turned on, with \"move\": a message marked 2 stays", MOVE_JUNK,
        [mail("Plain"), junk, adult], {"Plain": None, "Junk_words": 1, "Adult_words": 2},
        holds(True, **{"Inbox": ["Plain", "Adult words"], "Junk E-mail": ["Junk words"]}), rules=[rule(JUNK), rule(EXCEPTION)])
    add("Mailbox_Moved", "the mailbox the default store: both turned on with \"move\"", MOVE_BOTH, [mail("Plain"), junk, adult],
        {"Plain": None, "Junk_words": 1, "Adult_words": 2},
        holds(False, **{"Inbox": ["Plain"], "Junk E-mail": ["Junk words", "Adult words"]}),
        rules=[rule(ADULT), rule(JUNK), rule(EXCEPTION)], pst=False)

    # the lists of senders
    add("List_Junk", "Junk Senders.txt with a whole address and a domain, and messages from that address, one that ends the "
        "same way, the domain, a host in the domain, and another", turn_on()
        + [list_file(JUNK_LIST, b"lee@example.com\r\nexample.net\r\n")],
        [lee("Whole"), mail("Ends the same", smtp_sender="shirlee@example.com"), mail("Domain", smtp_sender="ann@example.net"),
         mail("Host", smtp_sender="ann@mail.example.net"), mail("Another", smtp_sender="ann@example.org")],
        {"Whole": 1, "Ends_the_same": 1, "Domain": 1, "Host": 1, "Another": None})
    add("List_Part", "Junk Senders.txt with a part of an address that it neither starts nor ends with", turn_on()
        + [list_file(JUNK_LIST, b"l.examp\r\n")], [mail("Holds it", smtp_sender="ann@mail.example.net"),
                                                    mail("Another", smtp_sender="ann@example.org")],
        {"Holds_it": 1, "Another": None})
    add("List_Form", "Junk Senders.txt written by hand in capitals, with lines that end with LF only, an empty line and no end of "
        "line after the last", turn_on() + [list_file(JUNK_LIST, b"LEE@EXAMPLE.COM\n\nexample.net")],
        [lee("Capitals"), mail("Last line", smtp_sender="ann@example.net"), mail("Another", smtp_sender="ann@example.org")],
        {"Capitals": 1, "Last_line": 1, "Another": None})
    add("List_Adult", "Adult Content Senders.txt with an address: marked 2, unless the junk words are in the message too",
        turn_on() + [list_file(ADULT_LIST, b"lee@example.com\r\n")], [lee("Listed"), lee("Listed junk", JUNK_WORDS)],
        {"Listed": 2, "Listed_junk": 1})
    add("List_JunkAndAdult", "an address in both Junk Senders.txt and Adult Content Senders.txt", turn_on()
        + [list_file(JUNK_LIST, b"lee@example.com\r\n"), list_file(ADULT_LIST, b"lee@example.com\r\n")], [lee("Listed twice")],
        {"Listed_twice": 1})
    add("List_Exception", "Exception List.txt with an address, which is in Junk Senders.txt too: nothing from it is marked",
        turn_on() + [list_file(EXCEPTIONS, b"lee@example.com\r\n"), list_file(JUNK_LIST, b"lee@example.com\r\n")],
        [lee("Excepted"), lee("Excepted junk", JUNK_WORDS), lee("Excepted adult", ADULT_WORDS), junk],
        {"Excepted": None, "Excepted_junk": None, "Excepted_adult": None, "Junk_words": 1})
    add("List_Exception_Off", "Exception List.txt with an address, and the rule Exception List turned off in the Rules Wizard: the "
        "filter reads the file whatever the rule", turn_on() + [list_file(EXCEPTIONS, b"lee@example.com\r\n")],
        [lee("Excepted junk", JUNK_WORDS), junk], {"Excepted_junk": None, "Junk_words": 1},
        window=c.toggle(0) + [dialog_to_front] + after_ok(*deliveries([lee("Excepted junk", JUNK_WORDS), junk], True))
        + [on_conflict(CONFLICT_CLIENT), STEP], rules=[rule(EXCEPTION, False)])

    # the two conditions in a rule made in the wizard, with the filter on and off
    archive = c.folder(["Personal Folders", "Archive"])
    for name, element, value, body in (("Junk", 0xEB, 1, JUNK_WORDS), ("Adult", 0xEC, 2, ADULT_WORDS)):
        spec = RuleSpec([(element, None)], [(0x12C, archive)], name="Mine")
        there = mail("Set before", props={JUNK_PROPERTY: value})
        mails = [mail("Plain"), mail("Has words", body), there]
        text = "suspected to be junk e-mail" if element == 0xEB else "containing adult content"
        for how, what, start, runs in (("On", "the feature turned on with \"color\"", turn_on(), True),
                                       ("NotOn", "the feature never turned on: the filter runs because of the rule", [], True),
                                       ("Disabled", "JunkEmail\\Disable set to 1 once the rule is made: the filter doesn't run", [],
                                        False)):
            end = after_ok(*([] if runs else [disabled]), *deliveries(mails, True))
            add(f"Condition_{name}_{how}", f"a rule made in the wizard, \"{text}...\", move it to Archive, with {what}; a message with a "
                f"word of the filter's list, and one that came with 0x1083 = {value}", start, mails,
                {"Plain": None, "Has_words": value if runs else None, "Set_before": value},
                holds(True, Archive=["Has words", "Set before"] if runs else ["Set before"]), made=[spec],
                window=end, rules=[expected(spec)] + ([rule(EXCEPTION)] if start else []))
        off = replace(spec, on=False)
        add(f"Condition_{name}_RuleOff", "the same rule, turned off: the filter doesn't run", [], mails[:2],
            {"Plain": None, "Has_words": None}, made=[off], rules=[expected(off)])
    category = RuleSpec([BUDGET], [BUSINESS], name="Budget")
    add("Other_Rule", "the feature never turned on, and a client-only rule without a junk-mail condition: the filter doesn't run", [],
        [mail("Plain"), junk], {"Plain": None, "Junk_words": None}, made=[category], rules=[expected(category)])
    gone = turn_on() + W + c.press(0, c.DELETE) + [dialog_to_front, click(c.IDOK), STEP]
    add("No_Rules", "Junk messages turned on, and Exception List, Outlook's only rule, deleted in the Rules Wizard: with no rules, the "
        "filter doesn't run, though it is still switched on", gone, [mail("Plain"), junk], {"Plain": None, "Junk_words": None},
        messages_shown(DISABLING), filter_is(True), rules=())
    add("No_Exception_Rule", "the same, and then a client-only rule without a junk-mail condition made: the filter runs", gone,
        [mail("Plain"), junk], {"Plain": None, "Junk_words": 1}, messages_shown(DISABLING), filter_is(True), made=[category],
        rules=[expected(category)])
    before = [mail("Was junk", props={JUNK_PROPERTY: 1}), mail("Was adult", props={JUNK_PROPERTY: 2}),
              mail("Was junk with adult words", ADULT_WORDS, props={JUNK_PROPERTY: 1})]
    add("Set_Before", "Junk messages turned on, and messages that arrive with 0x1083 already set", turn_on(), before,
        {"Was_junk": 1, "Was_adult": 2, "Was_junk_with_adult_words": 2})
    return cases


# ----- the lists' dialogs and the Actions menu --------------------------------------------------------------------------

def message_picked(emu) -> None:
    """A step: the first message in the Inbox's view clicked."""
    from . import user32

    grid = next(h for h, w in user32.windows(emu).items() if w.cls.name == "SUPERGRID" and w.visible)
    user32.click(emu, grid, 60, 30)


def junk_menu(item: str) -> List[Callable]:
    """Actions > Junk E-mail > `item`, with the Inbox's first message picked."""
    return [o98corpus.to_front, STEP, message_picked, STEP, o98corpus.open_menu(b"Actions"), STEP, o98corpus.menu_item(b"Junk E-mail"),
            STEP, noting("menu", o98corpus.menu_texts), o98corpus.menu_item(item.encode()), STEP]


LIST, ADD, EDIT, DELETE_ENTRY, SENDER_BOX = 1503, 1500, 1502, 1501, 1504
ADD_JUNK, ADD_ADULT = "Add to Junk Senders list", "Add to Adult Content Senders list"


def entries(emu) -> List[str]:
    """The entries the edit dialog lists."""
    from . import user32

    return [text.decode("cp1252") for text, _ in user32.windows(emu)[c._control(emu, LIST)].control["items"]]


def sender_typed(text: str) -> List[Callable]:
    return [STEP, noting("sender_dialog", o98corpus_dialog)] + c.replace_text(SENDER_BOX, text) + [click(1), STEP]


def list_cases() -> List[Case]:
    cases: List[Case] = []
    hello = [Mail("Hello").step()] + downloaded("Hello")

    def add(name, covers, steps, *checks, rules=(rule(EXCEPTION),), pst=True, **more):
        cases.append(Case(name, SECTION, covers + (" " + HOW if rules else ""), [], [], list(rules),
                          start=list(steps) + [NOTE] + OPEN, check=every(*checks), **(PST if pst else {}), **more))

    for kind, item in (("Junk", ADD_JUNK), ("Adult", ADD_ADULT)):
        add(f"Menu_{kind}_NotOn", f"Actions > Junk E-mail > {item} before the feature is turned on", hello + junk_menu(item),
            messages_shown(NOT_ON), lists_are(junk=None, adult=None, exceptions=None), rules=())
    bob = b"/o=Example/ou=Site/cn=Recipients/cn=bob\r\n"
    add("Menu_Junk", f"Junk messages turned on, and Actions > Junk E-mail > {ADD_JUNK} on a message from Bob Jones: Sender with "
        "his address, OK, and OK in Edit Junk Senders; his next message is marked", turn_on() + hello + junk_menu(ADD_JUNK)
        + [noting("sender", o98corpus_dialog), click(1), STEP, noting("edit_dialog", o98corpus_dialog), noting("entries", entries),
           click(1), STEP, noting("added", o98corpus_dialog), click(1), STEP] + deliveries([Mail("Bob again")], True),
        lists_are(junk=bob, adult=None, exceptions=None), marks(Hello=None, Bob_again=1))
    add("Menu_Adult", f"the same with {ADD_ADULT}: his next message is marked 2", turn_on() + hello + junk_menu(ADD_ADULT)
        + [noting("sender", o98corpus_dialog), click(1), STEP, noting("edit_dialog", o98corpus_dialog), noting("entries", entries),
           click(1), STEP, noting("added", o98corpus_dialog), click(1), STEP] + deliveries([Mail("Bob again")], True),
        lists_are(junk=None, adult=bob, exceptions=None), marks(Hello=None, Bob_again=2))
    edit = follows("junkemaildialog/")
    add("Dialog_Junk", "the page's link to Edit Junk Senders: two entries added, the first edited, a third added and deleted, OK",
        turn_on() + edit + [noting("dialog", o98corpus_dialog), click(ADD)] + sender_typed("zoe@example.com") + [click(ADD)]
        + sender_typed("example.net") + [lambda emu: c._click_list_item(emu, c._control(emu, LIST), 0), click(EDIT)]
        + sender_typed("lee@example.com") + [click(ADD)] + sender_typed("gone.example")
        + [noting("three", entries), lambda emu: c._click_list_item(emu, c._control(emu, LIST), entries(emu).index("gone.example")),
           click(DELETE_ENTRY), STEP, noting("entries", entries), click(1), STEP],
        lambda emu, built: [] if sorted(list_files(emu).get((FOLDER + JUNK_LIST).upper(), "").split("\r\n"))
        == ["", "example.net", "lee@example.com"] else [f"the list is {list_files(emu)}"])
    add("Dialog_Cancel", "Edit Junk Senders: an entry added and Cancel: no file is written", turn_on() + edit + [click(ADD)]
        + sender_typed("lee@example.com") + [click(c.IDCANCEL), STEP], lists_are(junk=None, adult=None, exceptions=None))
    add("Dialog_Adult", "the page's link to Edit Adult Content Senders: an entry added and OK", turn_on()
        + follows("adultcontentdialog/") + [noting("dialog", o98corpus_dialog), click(ADD)] + sender_typed("lee@example.com")
        + [click(1), STEP], lists_are(junk=None, adult=b"lee@example.com\r\n", exceptions=None))
    cases.append(Case("Dialog_Exception", SECTION, "Junk messages turned on; \"Exception List\" clicked in the rule's description in the "
                      "Rules Wizard, an entry added and OK: the entry is in the file, and the rule holds only the list's name " + HOW,
                      [], [c.select_rule(0), c.click_text(c.WINDOW_DESCRIPTION, EXCEPTION), STEP, noting("dialog", o98corpus_dialog),
                           click(ADD)] + sender_typed("lee@example.com") + [click(1), STEP, NOTE], [rule(EXCEPTION)], start=turn_on() + W,
                      check=every(lists_are(junk=None, adult=None, exceptions=b"lee@example.com\r\n"),
                                  flags_are(own={EXCEPTION: [1, 1, 0x20]})), **PST))
    # what the wizard offers with the feature disabled
    def offers(shown: bool):
        def check(emu, built) -> List[str]:
            got = emu.state["noted"]["offered"]
            return [] if [i in got for i in (0xEB, 0xEC)] == [shown] * 2 and 0xE4 in got else [f"it offered {got}"]
        return check
    for name, covers, start, shown in (
            ("Offered_Disabled", "the wizard's conditions with JunkEmail\\Disable set to 1 in the registry: \"suspected to be junk "
             "e-mail\" and \"containing adult content\" are left out", [disabled], False),
            ("Offered_On", "the wizard's conditions with the feature turned on: both are offered, and none for Exception List",
             turn_on(), True)):
        add(name, covers, start + W + new() + [NEXT, noting("offered", o98corpus._outllib_offered), click(c.IDCANCEL),
                                               click(c.IDCANCEL)], offers(shown), rules=[rule(EXCEPTION)] if shown else ())
    menu = hello + [disabled] + junk_menu(ADD_JUNK)
    add("Menu_Disabled", "Actions > Junk E-mail with JunkEmail\\Disable set to 1 before the menu is opened", menu, rules=())
    return cases


def cases() -> List[Case]:
    return making_cases() + filter_cases() + list_cases()
