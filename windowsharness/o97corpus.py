"""A corpus of Outlook 97 rules files, each made by Outlook 97's own Rules Wizard (RULESWIZ.DLL) and saved by its own
code: Export Rules writes the export (G0), and OK writes its own copy (G1, 970102).

Each case works the Rules Wizard window as a user would: New... for each rule, ticking elements and filling in their
values in Outlook's own dialogs, then the window's own buttons (Copy, Delete, Move Up, Rename...). The cases are a
list worked down section by section, so that everything Outlook 97 can write is in it:

    Elements    every element the new-rule wizard offers, alone, for received and for sent messages
    Values      every choice and edge of each value's dialog (words, categories, flags, sizes, dates...)
    Rules       a rule's name, "Turn on this rule", the templates, and several elements at once
    Window      several rules, their order, Copy, Delete, Rename, turning a rule off
    Options     the Options dialog's settings
    Loaded      rules only loading can give Outlook 97 (a hidden element), saved again by Outlook

Everything Outlook reaches through MAPI is real: Windows Messaging's MAPI32, Personal Folders (MSPST32) and the
Outlook Address Book (CONTAB32), the CD's Exchange client (EMSMDB32, EMSABP32), and AdContac.dll as the custom
action. The forms are installed in the local forms registry by EMSUIX32's own InstallForm, from .cfg files. Only
the Exchange server the client talks to is the harness's model (windowsharness.exchange), built from MS-OXCRPC and the
other Exchange protocol documents.

    python -m windowsharness.o97corpus --out DIR [--only NAME...] [--coverage FILE]

writes DIR/<section>/Outlook97_<name>.rwz (the export) and Outlook97_<name>_Own.rwz (Outlook's own copy) for each
case, DIR/Outlook97Corpus.json (what each case typed in, for the reader's tests) and DIR/Outlook97Corpus.md (the list).

The runner is shared with later Outlook releases' corpora: a Corpus says what differs (the world, the rules file,
how the Rules Wizard opens and what its pages offer, the cases), and use() picks the one a process makes.
"""

from __future__ import annotations

import argparse
import json
import os
import struct
import sys
import time
import traceback
from dataclasses import dataclass, field, replace
from typing import Callable, Dict, List, NamedTuple, Optional, Sequence, Tuple

from . import exchange, threads, user32
from .binary import CACHE_DIR
from .mapi import FormSpec
from .ruleswiz import CHOICES, DESCRIPTION, IDCANCEL, IDOK, NAME, TURN_ON

# ----- the world the cases run in: real Outlook 97 on real MAPI ---------------------------------------------------
# Outlook 97 (OUTLOOK.EXE, OUTLLIB, RULESWIZ) runs on Windows Messaging's own MAPI (MAPI32, MSPST32, CONTAB32) and
# Exchange's client (EMSMDB32, EMSABP32, EMSUI32) against the Exchange server model (windowsharness.exchange). The profile
# has Kim's mailbox (the default store), a Personal Folders file and the Outlook Address Book.

ESC, TAB, ENTER, SHIFT, CTRL, ALT, SPACE, END, HOME, DOWN = 0x1B, 0x09, 0x0D, 0x10, 0x11, 0x12, 0x20, 0x23, 0x24, 0x28
IDYES = 6
# The user's Outlook folder (%APPDATA%\Microsoft\Outlook), whose files a later session on the machine finds
USER_FILES = "C:\\WINDOWS\\APPLICATION DATA\\MICROSOFT\\OUTLOOK\\"
RULES_FILE, EXPORT_FILE, PST_FILE = "C:\\WINDOWS\\OUTLOOK.RWZ", "C:\\EXPORT.RWZ", "C:\\WINDOWS\\PERSONAL.PST"
LONG_NAME = "L" * 255

# Mailboxes in the server's directory: (alias, display name, SMTP address)
MAILBOXES = [("kim", "Kim Ellis", "kim@example.com"), ("bob", "Bob Jones", "bob@example.com"),
             ("zoe", "Zoë Ångström", "zoe@example.com"), ("long", LONG_NAME, "long@example.com")]
# Folders made in Kim's mailbox, under Top of Information Store, and in Personal Folders
MAILBOX_PATH = ["Mailbox - Kim Ellis"]  # the mailbox's top in Outlook's folder chooser
MAILBOX_FOLDERS = ["Projects", "Customers", "Projets été 1997", "Q" * 255]
PST_FOLDERS = ["Archive", "Old mail"]
# The answers to Outlook's questions, by a piece of their text: Yes to each
NO_RULES_TO_EXPORT = "There are no rules defined for export."
ANSWERS = {"Is this correct?": IDYES, "Continue anyway?": IDYES, "Changing the event type": IDYES,
           "Are you sure": IDYES, "Delete rule": IDYES}


def _new_world(server: Optional[exchange.ExchangeServer] = None, mailbox: bool = True, windows95: bool = False,
               ansi_code_page: Optional[int] = None, release=None):
    """Outlook 97 (or another `release`, an outlook97.Release, whose Rules Wizard is part of Outlook) as a user's
    machine has it, up to the profile; returns the emulator and the server. With
    `server` (one that a world made before, from exchange.restore), the machine is made against it as it is.
    Without `mailbox`, the profile has no Exchange mailbox: Personal Folders is its only store. With `windows95`, the
    machine is Windows 95, with Outlook as setup installs it there; with `ansi_code_page`, the machine's ANSI code
    page is that (outlook97.emulator)."""
    from . import exstore, outlook97, realmapi as rm

    more = {"outlook": release} if release is not None else {}
    emu = outlook97.emulator(profile=None, real_mapi=True, windows95=windows95, ansi_code_page=ansi_code_page, **more)
    if release is None or release.install is None:  # a Windows Installer package has put it in place already
        outlook97.install_exchange_client(emu)
    if server is not None:
        exchange.install(emu, server)
    else:
        server = exchange.install(emu, exchange.ExchangeServer(
            mailboxes=[exchange.Mailbox(*m) for m in MAILBOXES], connectors={"SMTP": []}))
        server.directory.add_distribution_list("sales", "Sales Team", [server.mailboxes[0], server.mailboxes[1]])
        store = server.store(server.mailboxes[0])
        top = store.special[exstore.SPECIAL.index("Top of Information Store")]
        for name in MAILBOX_FOLDERS:
            store.folder(name, top)
    rm.initialize(emu)
    if release is None or release.install is None:
        install_forms(emu)  # Outlook 2000's own forms code needs Outlook running (Corpus.first_steps)
    rm.create_empty_profile(emu, "Outlook")
    if mailbox:
        rm.add_exchange(emu, "Outlook", "EXCHANGE1", "kim")
    rm.add_service(emu, "Outlook", "MSPST MS", "Personal Folders",
                   {rm.PR_PST_PATH: PST_FILE, rm.PR_DISPLAY_NAME: "Personal Folders"})
    rm.add_service(emu, "Outlook", "CONTAB", "Outlook Address Book", {})
    session = rm.logon(emu, "Outlook")
    row = next(r for r in rm.stores(emu, session) if r[rm.PR_DISPLAY_NAME] == "Personal Folders")
    personal = rm.ipm_subtree(emu, rm.open_store(emu, session, row[rm.PR_ENTRYID]))
    for name in PST_FOLDERS:
        rm.create_folder(emu, personal, name)
    rm.logoff(emu, session)
    rm.uninitialize(emu)
    if release is None:
        outlook97.install_rules_wizard(emu)
    outlook97.install_custom_action(emu, "AdContac.DLL", "ADCONTAC.REG", "D:\\WINNT\\SYSTEM32")
    return emu, server


def _contact(emu):
    """A step: Alice Example in Kim's Contacts, with one SMTP address, as Outlook's contact form saves one."""
    from . import realmapi as rm

    store = rm.default_store(emu, rm.shared_session(emu))
    rm.create_contact(emu, rm.folders_by_name(emu, store)["Contacts"], "Alice Example", "alice@example.com")


def delete_alice(emu):
    from . import realmapi as rm

    store = rm.default_store(emu, rm.shared_session(emu))
    contacts = rm.folders_by_name(emu, store)["Contacts"]
    rows = [r for r in rm.contents(emu, contacts) if "Alice Example" in (r.get(rm.PR_DISPLAY_NAME), r.get(PR_SUBJECT))]
    if not rows:
        raise LookupError("Alice isn't in Contacts")
    rm.delete_messages(emu, contacts, [r[rm.PR_ENTRYID] for r in rows])


@dataclass
class Corpus:
    """What the runner does differently for one Outlook release's corpus."""
    prefix: str  # the start of each file's stem and of the manifest's name: "Outlook97"
    module: str  # the module that defines it and its cases, which --jobs's workers import
    # new_world(server, mailbox, windows95, ansi_code_page) -> (emulator, server): the machine up to the profile
    new_world: Callable
    rules_file: str  # Outlook's own copy of the rules, which OK writes and Outlook reads as it starts
    rules_wizard: List[Callable]  # the steps that open the Rules Wizard window from Outlook's main window
    wizard_module: str  # the DLL whose code is the Rules Wizard, for coverage
    wizard_range: Callable  # wizard_range(module) -> (first address, end): the part of its code that is counted
    offered: Callable  # offered(emu) -> the element IDs the wizard page's check list offers, in its order
    # value_point(emu, description list, line, text=None) -> (x, y): where to click the line's underlined value, or,
    # with `text`, the one on the line that is `text`
    value_point: Callable
    # file_dialog(path, button) -> steps: click the button (Export Rules, Import Rules) and give its file dialog `path`
    file_dialog: Callable
    first_page: Callable  # first_page(spec) -> the steps on the wizard's first page: the template and the event
    cases: Callable  # cases() -> List[Case]
    timings: str  # the file that keeps how long each case took
    intro: List[str]  # the listing's opening paragraphs
    sections: Dict[str, str]  # each section's description in the listing
    # deferred_done(emu) -> whether Outlook has nothing in hand from the Deferred Action Folder, for settled(); None
    # is Outlook 97's: the Inbox Assistant's extension handles the folder on a timer (deferred_actions_handled)
    deferred_done: Optional[Callable] = None
    # Each case's wall-clock limit in seconds (build): a case still running after it stops with FAIL, naming the call
    # it was in and the window Outlook showed. Outlook 97's slowest case takes about 16 minutes on a loaded Mac. The
    # environment variable WINDOWSHARNESS_CASE_SECONDS (main's --case-seconds) overrides it.
    case_seconds: Optional[float] = 1800.0
    every_case: Optional[Callable] = None  # every_case(emu, built) -> problems, checked after each case, as Case.check
    first_steps: Optional[List[Callable]] = None  # what the user does in Outlook to make the world; None: [_contact]
    # ends_itself(stopped) -> whether Outlook ended the way it does on a machine as the corpus has it, whatever the user
    # does (Outlook 2000's licence verification). A session it ends once its own steps are done hasn't failed: the
    # case's `ended` says so, and the files are the last ones that were finished.
    ends_itself: Optional[Callable] = None


_CURRENT: List[Corpus] = []  # the corpus this process makes (use), the Outlook 97 one unless another is picked


def use(corpus: Corpus) -> None:
    """Make `corpus` the one this process's runner works on."""
    if _CURRENT != [corpus]:
        _CURRENT[:] = [corpus]
        _WORLD.clear()


def current() -> Corpus:
    if not _CURRENT:
        _CURRENT.append(OUTLOOK97)
    return _CURRENT[0]


_WORLD = {}
# With --coverage, world()'s start of Outlook is counted too: RULESWIZ.DLL's start-up (its rules-file load) runs there
COUNT_STARTUP = [False]


def _count_from_load(emu, started: dict) -> None:
    """The Rules Wizard's coverage (RULESWIZ.DLL's, for Outlook 97) taken from when Outlook loads its DLL, as
    started["cov"]."""
    load = emu.load_module
    stem = current().wizard_module.upper().rsplit(".", 1)[0]

    def load_module(path, names, data_only=False):
        base = load(path, names, data_only)
        if not data_only and stem in (n.upper() for n in names) and "cov" not in started:
            started["cov"] = _ruleswiz_coverage(emu, emu.module(base))
        return base
    emu.load_module = load_module


def world(windows95: Optional[bool] = None):
    """The emulator, the server, and a checkpoint of Outlook idle at its Inbox with the world made: made once per
    process, and put back before each case. A world on the other Windows (`windows95`) is made afresh in its place;
    None takes the world there is, or makes one on Windows NT."""
    from . import checkpoint, outlook97

    if _WORLD and windows95 is not None and _WORLD["windows95"] != windows95:
        _WORLD.clear()
    windows95 = bool(windows95)
    if not _WORLD:
        emu, server = current().new_world(windows95=windows95)
        emu.message_answers = dict(ANSWERS)
        outlook97.drive(emu, current().first_steps or [_contact])
        started: dict = {}
        if COUNT_STARTUP[0]:
            _count_from_load(emu, started)
        stopped = outlook97.start(emu)
        if stopped.kind != "idle":
            raise RuntimeError(f"Outlook didn't start: {stopped}")
        if "cov" in started:
            started["cov"].stop()
            emu.__dict__.pop("load_module", None)
        _WORLD.update(emu=emu, server=server, saved=checkpoint.Checkpoint(emu, server), windows95=windows95,
                      startup=dict(started["cov"].blocks) if "cov" in started else None)
    return _WORLD["emu"], _WORLD["server"], _WORLD["saved"]


@dataclass
class Person:
    """Someone picked in MAPI's address book: the list they are in, what is typed to find them, and the display
    name the address book gives."""
    container: str
    typed: str
    name: str


ALICE = Person("Contacts", "Alice", "Alice Example (E-mail)")  # the Outlook Address Book names each address
BOB = Person("Global Address List", "Bob", "Bob Jones")
TEAM = Person("Global Address List", "Sales", "Sales Team")
ZOE = Person("Global Address List", "Zo", "Zoë Ångström")
LONG = Person("Global Address List", "LLL", LONG_NAME)

VACATION = FormSpec("Vacation Request", "IPM.Note.Vacation", [(0x0002, "Days"), (0x0003, "Total"), (0x000B, "Approved"),
                                                              (0x001E, "Reason"), (0x0040, "Start")])
EXPENSE = FormSpec("Expense Report", "IPM.Note.Expense", [(0x0003, "Amount")])
FORMS = [(VACATION, "Ask for days off"), (EXPENSE, "Claim expenses")]


FORMS_FOLDER = "C:\\FORMS"


def form_cfg(spec: FormSpec, comment: str) -> bytes:
    """A form configuration file (MAPI's .cfg format) for the form: its [Description] (message class, display name,
    comment, icons, version, locale, Hidden=0), the platforms it runs on, and a [Property.x] section for each field,
    a named property in PS_PUBLIC_STRINGS under the field's name, which is also its display name."""
    lines = ["[Description]", f"MessageClass={spec.message_class}",
             "DesignerRuntimeGuid={0006F020-0000-0000-C000-000000000046}",
             "CLSID={00061033-0000-0000-C000-000000000046}", f"DisplayName={spec.name}", "Category=Standard",
             "Subcategory=Form", f"Comment={comment}", "LargeIcon=ipml.ico", "SmallIcon=ipms.ico", "VersionMajor=1",
             "VersionMinor=0", "Locale=enu", "Hidden=0", "Owner=Kim Ellis", "ComposeInFolder=0", "",
             "[Platforms]", "Platform2=NTx86", "Platform9=Chicago", "", "[Platform.NTx86]", "CPU=ix86",
             "OSVersion=WinNT3.5", "", "[Platform.Chicago]", "CPU=ix86", "OSVersion=Win95", "", "[Properties]"]
    lines += [f"Property{k}={name}" for k, (_, name) in enumerate(spec.fields, 1)] + [""]
    for prop_type, name in spec.fields:
        lines += [f"[Property.{name}]", f"Type={prop_type}", "NmidPropset={00020329-0000-0000-C000-000000000046}",
                  f"NmidString={name}", f"DisplayName={name}", "SpecialType=0", ""]
    lines += ["[Verbs]", "Verb1=1", "", "[Verb.1]", "DisplayName=&Open", "Code=0", "Flags=0", "Attribs=2", ""]
    return "\r\n".join(lines).encode("cp1252")


def install_forms(emu) -> None:
    """The forms, installed in the local forms registry (Application Forms) from their .cfg files by EMSUIX32's own
    IMAPIFormContainer::InstallForm, as a form's setup does. MAPI must be initialised."""
    from . import binary, outlook97

    paths = []
    for spec, comment in FORMS:
        folder = f"{FORMS_FOLDER}\\{spec.message_class.rsplit('.', 1)[-1].upper()}"
        for icon in ("ipml.ico", "ipms.ico"):
            with open(binary.path(icon), "rb") as f:
                emu.files[f"{folder}\\{icon}".upper()] = bytearray(f.read())
        emu.files[f"{folder}\\FORM.CFG"] = bytearray(form_cfg(spec, comment))
        paths.append(f"{folder}\\FORM.CFG")
    results = outlook97.install_forms(emu, paths)
    if any(result for _, result in results):
        raise RuntimeError(f"installing the forms failed: {results}")


# ----- steps: what a user does, one action at a time ----------------------------------------------------------------
# Each step is taken when Outlook next waits for input (outlook97.drive). A step that depends on what Outlook shows
# then (which line of the rule description is new, say) works it out when it is taken.

def choose(emu, dialog: int, ident: int, index: int) -> None:
    """A dialog's drop-down entry picked as a user picks one (user32.pick_from_combo)."""
    user32.pick_from_combo(emu, user32.GetDlgItem(emu, dialog, ident), index)


def _active(emu):
    ws = user32.windows(emu)
    active = user32.GetActiveWindow(emu)
    if active not in ws:
        raise LookupError("no window is active: Outlook has closed its windows")
    return ws[active]


def _control(emu, ident: int, text: Optional[bytes] = None) -> int:
    """The visible control `ident` (or with `text`) in the active window: on a wizard, the current page's."""
    ws = user32.windows(emu)
    found = []

    def walk(h):
        for c in ws[h].children:
            if ws[c].visible:
                if (text is None and ws[c].menu == ident) or (text is not None and ws[c].text == text):
                    found.append(c)
                walk(c)
    walk(user32.GetActiveWindow(emu))
    if not found:
        raise LookupError(f"no control {ident or text!r} in {_active(emu).text!r}")
    return found[0]


def has_control(emu, ident: int) -> bool:
    """Whether the active window has a visible control `ident`."""
    try:
        return bool(_control(emu, ident))
    except LookupError:
        return False


def _click_at(emu, hwnd: int, x: Optional[int] = None, y: Optional[int] = None) -> None:
    w, h = user32.windows(emu)[hwnd].client_size
    user32.click(emu, hwnd, w // 2 if x is None else x, h // 2 if y is None else y)


def click(ident: int = 0, text: Optional[bytes] = None):
    """A step: click a control of the active window, by its ID or its text."""
    return lambda emu: _click_at(emu, _control(emu, ident, text))


def typed(text: str):
    return lambda emu: user32.type_text(emu, text)


def keys(*held: int):
    return lambda emu: user32.press(emu, *held)


def replace_text(ident, text: str):
    """Steps: click into an edit box (by its ID, or a function giving the ID once the dialog is up), select what it
    holds (Home, Shift+End) and type over it."""
    def select(emu):
        _click_at(emu, _control(emu, ident(emu) if callable(ident) else ident))
        user32.press(emu, HOME)
        user32.press(emu, SHIFT, END)
    return [select] + ([typed(text)] if text else [keys(0x2E)])  # Delete when there is nothing to type


def _list_items(emu, hwnd: int) -> list:
    return [user32.send(emu, hwnd, 0x0199, i) for i in range(user32.send(emu, hwnd, 0x018B))]  # LB_GETITEMDATA


def _click_list_item(emu, hwnd: int, index: int, x: int = 40) -> None:
    """Scroll a list box so its item is in view, as with its scroll bar, and click the item."""
    height = max(1, user32.send(emu, hwnd, 0x01A1, 0))  # LB_GETITEMHEIGHT
    rows = max(1, user32.windows(emu)[hwnd].client_size[1] // height)
    top = user32.send(emu, hwnd, 0x018E)  # LB_GETTOPINDEX
    if not top <= index < top + rows:
        top = max(0, index - rows + 1) if index >= top else index
        user32.send(emu, hwnd, 0x0197, top)  # LB_SETTOPINDEX
    user32.click(emu, hwnd, x, (index - top) * height + height // 2)


# The new-rule wizard's pages: the check list of elements (1000) and the rule description (1001), whose lines keep
# the rectangle of their underlined value (at +0x2C of each line's item data) once drawn.

def _offered(emu) -> list:
    return current().offered(emu)


def _ruleswiz_offered(emu) -> list:
    """The element IDs RULESWIZ.DLL's check list offers."""
    hwnd = _control(emu, CHOICES)
    # MFC's CCheckListBox answers LB_GETITEMDATA with the program's own data (the element's entry), not its wrapper
    return [emu.u32(emu.u32(entry + 12) + 4) for entry in _list_items(emu, hwnd)]  # entry → definition → ID


def tick(element: int, state: dict) -> List[Callable]:
    """Steps: click the check list's top row (its text, which selects it and gives the list the focus), then Home,
    Down to the element and Space, remembering the description's lines first."""
    def first(emu):
        state["before"] = set(_list_items(emu, _control(emu, DESCRIPTION)))
        hwnd = _control(emu, CHOICES)
        _click_list_item(emu, hwnd, user32.send(emu, hwnd, 0x018E), x=60)  # LB_GETTOPINDEX

    def keys_(emu):
        user32.press(emu, HOME)
        for _ in range(_offered(emu).index(element)):
            user32.press(emu, DOWN)
        user32.press(emu, SPACE)
    return [first, keys_]


def scroll_to_new(state: dict):
    """A step: find the description's new line (the element sorts into its place, Rules §5.4) and scroll it into
    view; the next step clicks it, once the description has been drawn again."""
    def step(emu):
        hwnd = _control(emu, DESCRIPTION)
        data = _list_items(emu, hwnd)
        state["line"] = next(i for i, d in enumerate(data) if d not in state["before"])
        top = user32.send(emu, hwnd, 0x018E)
        height = max(1, user32.send(emu, hwnd, 0x01A1, 0))
        rows = max(1, user32.windows(emu)[hwnd].client_size[1] // height)
        if not top <= state["line"] < top + rows:
            user32.send(emu, hwnd, 0x0197, max(0, state["line"] - rows + 1))  # LB_SETTOPINDEX
            user32.send(emu, hwnd, 0x000F)  # WM_PAINT: drawn again, as Windows does once it has scrolled
    return step


def click_new_value(state: dict):
    """A step: click the middle of the new line's underlined value (Corpus.value_point)."""
    def step(emu):
        hwnd = _control(emu, DESCRIPTION)
        user32.click(emu, hwnd, *current().value_point(emu, hwnd, state["line"]))
    return step


def _ruleswiz_value_point(emu, hwnd: int, line: int, _text: Optional[bytes] = None) -> Tuple[int, int]:
    """The middle of a description line's underlined value (a line has one), in the list's client area: RULESWIZ.DLL
    keeps the value's rectangle at +0x2C of the line's item data once the line is drawn."""
    data = user32.send(emu, hwnd, 0x0199, line)
    left, top, right, bottom = struct.unpack("<4i", emu.read(data + 0x2C, 16))
    # The value's rectangle is kept from the top of the whole list: less the lines scrolled off the top
    scrolled = user32.send(emu, hwnd, 0x018E) * user32.send(emu, hwnd, 0x01A1, 0)
    return (left + right) // 2, (top + bottom) // 2 - scrolled


# ----- values: what is done in an element's dialog, and what the file should then hold ------------------------------

@dataclass
class Value:
    """An element's value: `steps` work its dialog once it is open (Outlook's or MAPI's), and `expect` is what the
    reader should then find in the parameter, by the library's field names. `before` are steps taken before its
    line is clicked (a file to pick, say)."""
    steps: List[Callable] = field(default_factory=list)
    expect: Dict[str, object] = field(default_factory=dict)
    before: List[Callable] = field(default_factory=list)


def pick(ident: int, index: int):
    """A step: a drop-down list's entry picked, as a user picks one (choose)."""
    return lambda emu: choose(emu, user32.GetActiveWindow(emu), ident, index)


def tick_box(ident: int):
    """A step: a check box clicked."""
    return click(ident)


def _rules_dialog(steps: List[Callable], expect: dict) -> Value:
    """A value in one of the Rules Wizard's own dialogs: its steps, then OK."""
    return Value(steps + [click(IDOK)], expect)


# The box for a word in Outlook 97's and 98's dialog, which holds one, and Outlook 2000's box and its Add button
WORD, NEW_WORD, ADD_WORD = 2701, 6908, 6910


def add_word(emu) -> None:
    """A step: Add, in the dialog that keeps a list of words (Outlook 2000's). The dialog for one word has no list."""
    if has_control(emu, ADD_WORD):
        click(ADD_WORD)(emu)


def words(text: str, *more: str) -> Value:
    """A word or phrase typed for an element that searches for words, or several in Outlook 2000's dialog."""
    steps: List[Callable] = []
    for word in (text,) + more:
        steps += replace_text(lambda emu: WORD if has_control(emu, WORD) else NEW_WORD, word) + [add_word]
    return _rules_dialog(steps, {"value": text})


def categories(typed_: str, kept: str) -> Value:
    return _rules_dialog(replace_text(1801, typed_), {"rawCategories": kept})


def flag_listed(index: int, text: str, days: Optional[int] = None) -> Value:
    steps = [pick(1700, index)] + (replace_text(2603, str(days)) if days is not None else [])
    expect = {"action": text}
    if days is not None:
        expect["days"] = days
    return _rules_dialog(steps, expect)


def flag_typed(text: str, days: Optional[int] = None) -> Value:
    steps = replace_text(1700, text) + (replace_text(2603, str(days)) if days is not None else [])
    expect = {"action": text}
    if days is not None:
        expect["days"] = days
    return _rules_dialog(steps, expect)


def importance(index: int) -> Value:
    return _rules_dialog([pick(2201, index)], {"rawImportance": index})


def sensitivity(index: int) -> Value:
    return _rules_dialog([pick(2401, index)], {"rawSensitivity": index})


def size(least: Optional[int], most: Optional[int]) -> Value:
    steps: List[Callable] = []
    expect = {}
    if least is not None:
        steps += replace_text(2502, str(least))
        expect["minimum"] = least
    if most is not None:
        steps += replace_text(2505, str(most))
        expect["maximum"] = most
    return _rules_dialog(steps, expect)


def dates(after: Optional[Tuple[str, float]], before: Optional[Tuple[str, float]]) -> Value:
    """After and Before, each (as typed, its OLE date) or None to leave its box unticked: the box ticked, then the
    date typed."""
    steps: List[Callable] = []
    for bound, box, text in ((after, 2801, 2803), (before, 2805, 2807)):
        if bound:
            steps += [tick_box(box)] + replace_text(text, bound[0])
    expect = {"hasAfter": bool(after), "hasBefore": bool(before)}
    if after:
        expect["after"] = after[1]
    if before:
        expect["before"] = before[1]
    return _rules_dialog(steps, expect)


def message(text: str) -> Value:
    """The Notification Message box is a multiline edit control without ES_WANTRETURN: a new line is typed as
    Ctrl+Enter, since Enter is the dialog's OK."""
    first, *rest = text.split("\r\n")
    steps = replace_text(2301, first)
    for line in rest:
        steps += [keys(CTRL, ENTER)] + ([typed(line)] if line else [])
    return _rules_dialog(steps, {"message": text})


def defer(minutes: int) -> Value:
    return _rules_dialog(replace_text(2001, str(minutes)), {"minutes": minutes})


SHOW_NAMES = 116  # MAPI's address book dialog: "Show Names from the:"


def owner_drawn_items(emu, combo: int) -> List[bytes]:
    """The texts of an owner-drawn combo box's items, as its owner draws them when its list is shown: Windows sends
    the owner WM_DRAWITEM (ODT_COMBOBOX, ODA_DRAWENTIRE) for each item, and the text drawn is read from GDI."""
    from .winapi import HANDLERS

    ws = user32.windows(emu)
    hdc = HANDLERS["GetDC"][0](emu, combo)
    texts = []
    for i in range(user32.send(emu, combo, 0x0146)):  # CB_GETCOUNT
        start = len(emu.gdi_log)
        draw = emu.alloc(48)
        emu.write(draw, struct.pack("<7I4iI", 3, ws[combo].menu, i, 1, 0, combo, hdc, 0, 0, 200, 16,
                                    user32.send(emu, combo, 0x0150, i)))  # CB_GETITEMDATA
        user32.send(emu, ws[combo].parent, 0x002B, ws[combo].menu, draw)  # WM_DRAWITEM
        texts.append(b"".join(e[2][1] for e in emu.gdi_log[start:] if e[0] == "Text"))
    return texts


TYPE_NAME = 101  # MAPI's address book: "Type Name or Select from List:"


def people(*entries: Person) -> Value:
    """MAPI's address book (WMSUI32): for each person, the list they are in from "Show Names from the:", a click in
    "Type Name or Select from List:" (picking the list took the focus) and their name typed there over what it
    holds (which selects them in the list), and the dialog's one "->" button; then OK."""
    steps: List[Callable] = []
    for person in entries:
        def show(emu, container=person.container):
            items = [t.decode("cp1252") for t in owner_drawn_items(emu, _control(emu, SHOW_NAMES))]
            choose(emu, user32.GetActiveWindow(emu), SHOW_NAMES, items.index(container))

        def arrow(emu):
            ws = user32.windows(emu)
            button = next(c for c in ws[user32.GetActiveWindow(emu)].children
                          if ws[c].cls.name == "BUTTON" and ws[c].text.endswith(b"->"))
            _click_at(emu, button)
        # what is left in the box from the last person is selected and typed over
        steps += [show, click(TYPE_NAME), keys(HOME), keys(SHIFT, END), typed(person.typed), arrow]
    return Value(steps + [click(text=b"OK")], {"displayNames": [p.name for p in entries]})


def folder(path: Sequence[str]) -> Value:
    """Outlook's folder chooser: open each folder of `path` in its tree, from the top, and select the last; then OK."""
    def pick(emu):
        from . import treeview

        ws = user32.windows(emu)
        tree = next(c for c in ws[user32.GetActiveWindow(emu)].children if ws[c].cls.name.upper() == "SYSTREEVIEW32")
        win = ws[tree]
        handle = 0
        for depth, name in enumerate(path):
            t = treeview._tree(emu, win)
            handle = next(h for h in treeview._visible(t) if treeview._depth(t, t["items"][h]) == depth
                          and treeview.text_of(emu, win, h).decode("cp1252") == name)
            if depth < len(path) - 1:
                treeview.expand(emu, win, handle, 2, user=True)  # TVE_EXPAND, as a click on its +
        treeview.select(emu, win, 9, handle, cause=1)  # TVGN_CARET, TVC_BYMOUSE
    return Value([pick, click(IDOK)], {"folderName": path[-1]})


FORM_LIST = 6124  # MAPI's form chooser: the forms in the library shown, by name


FORM_LIBRARIES = 6129  # MAPI's form chooser: its list of libraries


def drawn_rows(emu, hwnd: int) -> Dict[bytes, int]:
    """The rows a list shows, by their text, with the y each is drawn at, as it draws them when painted: for
    WMSUI32's own list (WMSUIVLB), whose rows aren't otherwise readable. It draws on from its top row past its
    bottom edge, so only rows wholly inside the window are kept."""
    user32.invalidate(emu, hwnd)
    start = len(emu.gdi_log)
    user32.send(emu, hwnd, 0x000F)  # WM_PAINT
    drawn = [(args[0][1], args[1]) for name, _hdc, args, _transform in emu.gdi_log[start:]
             if name == "Text" and args[1].strip()]
    height = drawn[1][0] - drawn[0][0] if len(drawn) > 1 else 16
    bottom = user32.windows(emu)[hwnd].client_size[1]
    return {text: y for y, text in drawn if 0 <= y and y + height <= bottom}


def click_row(ident: int, text: str, ctrl: bool = False):
    """A step: click the row of a WMSUI32 list that shows `text` (with Ctrl held, to add it to the selection),
    scrolled to as with the scroll bar: to the top (WM_VSCROLL, SB_TOP), then down a line at a time (SB_LINEDOWN)
    until the row is shown."""
    def step(emu):
        hwnd = _control(emu, ident)
        user32.send(emu, hwnd, 0x0115, 6, 0)  # SB_TOP
        rows, seen = drawn_rows(emu, hwnd), []
        while text.encode("cp1252") not in rows:
            seen.append(list(rows))
            user32.send(emu, hwnd, 0x0115, 1, 0)  # SB_LINEDOWN
            rows = drawn_rows(emu, hwnd)
            if list(rows) == seen[-1] or len(seen) > 200:
                raise LookupError(f"{text!r} isn't in the list: {list(rows)}")
        if ctrl:
            emu.state.setdefault("keys_down", set()).add(CTRL)
        user32.click(emu, hwnd, 20, rows[text.encode("cp1252")] + 4)
        if ctrl:
            emu.state["keys_down"].discard(CTRL)
    return step


def line_texts(emu, hwnd: int, every: bool = False) -> Dict[int, List[bytes]]:
    """The runs of text each line of an owner-drawn list box in view draws, by its index: each line drawn as the
    list draws it on WM_PAINT (WM_DRAWITEM to its owner, with the line's rectangle). With `every`, the lines below
    the view too, as if the list were tall enough to show them."""
    from . import dialogs
    from .winapi import HANDLERS

    win = user32.windows(emu)[hwnd]
    st = win.control
    hdc = HANDLERS["GetDC"][0](emu, hwnd)
    line, top = max(1, st.get("height", 13)), st.get("top", 0)
    texts = {}
    for i in range(top, len(st["items"])):
        y = (i - top) * line
        if y >= win.client_size[1] and not every:
            break
        start = len(emu.gdi_log)
        dialogs._draw_item(emu, win, st, dialogs.ODT_LISTBOX, i, 0, hdc, (0, y, win.client_size[0], y + line),
                           st["items"][i][1])
        texts[i] = [args[1] for name, _h, args, _t in emu.gdi_log[start:] if name == "Text"]
    HANDLERS["ReleaseDC"][0](emu, hwnd, hdc)
    return texts


def describe_rules(emu) -> None:
    """A step: Outlook's own description of each rule in the Rules Wizard window, as the window draws it when the
    rule is selected (LB_SETCURSEL and LBN_SELCHANGE, as a click sends), one string per line with its runs joined.
    Kept in emu.state["descriptions"], one list of lines per rule in the window's order. Does nothing when the
    window isn't the active one."""
    try:
        rules, description = _control(emu, RULE_LIST), _control(emu, WINDOW_DESCRIPTION)
    except LookupError:
        return
    window = user32.windows(emu)[rules].parent
    selected = user32.send(emu, rules, 0x0188)  # LB_GETCURSEL
    found = []
    for index in range(user32.send(emu, rules, 0x018B)):  # LB_GETCOUNT
        user32.send(emu, rules, 0x0186, index)  # LB_SETCURSEL
        user32.send(emu, window, 0x0111, (1 << 16) | RULE_LIST, rules)  # WM_COMMAND, LBN_SELCHANGE
        lines = line_texts(emu, description, every=True)
        found.append([user32.ansi_text(emu, b"".join(runs)) for _i, runs in sorted(lines.items())])
    if 0 <= selected < len(found):  # the selection as it was
        user32.send(emu, rules, 0x0186, selected)
        user32.send(emu, window, 0x0111, (1 << 16) | RULE_LIST, rules)
    emu.state["descriptions"] = found


def click_text(ident: int, text: str):
    """A step: click the underlined value `text` in a rule description (by its ID): the first line that draws it as
    a run of its own, scrolled into view as with the scroll bar, clicked in the middle of its value."""
    def step(emu):
        hwnd = _control(emu, ident)
        wanted = text.encode("cp1252")
        user32.send(emu, hwnd, 0x0197, 0)  # LB_SETTOPINDEX: from the top
        seen = {}
        while True:
            texts = line_texts(emu, hwnd)
            seen.update(texts)
            found = next((i for i, runs in sorted(texts.items()) if wanted in runs), None)
            if found is not None:
                break
            last = max(texts) if texts else 0
            if last + 1 >= user32.send(emu, hwnd, 0x018B):  # LB_GETCOUNT
                raise LookupError(f"{text!r} isn't a value in {ident}: {seen}")
            user32.send(emu, hwnd, 0x0197, user32.send(emu, hwnd, 0x018E) + 1)
        user32.send(emu, hwnd, 0x000F)  # WM_PAINT: drawn again where it now is
        user32.click(emu, hwnd, *current().value_point(emu, hwnd, found, wanted))
    return step


def pick_library(ident: int, name: bytes):
    """A step: a library picked from the chooser's list of them."""
    def step(emu):
        combo = _control(emu, ident)
        items = [i[0] for i in user32.windows(emu)[combo].control["items"]]
        user32.pick_from_combo(emu, combo, items.index(name))
    return step


def form(spec: FormSpec) -> Value:
    """MAPI's form chooser: Application Forms from its libraries, the form's row clicked; then OK."""
    return Value([pick_library(FORM_LIBRARIES, FORMS_LIBRARY), click_row(FORM_LIST, spec.name), click(IDOK)],
                 {"name": spec.name, "messageClass": spec.message_class})


def file_path(path: str) -> Value:
    """The Open dialog (Windows' common dialog): the path typed into File name, then Enter."""
    def ready(emu):
        emu.files[path.upper()] = bytearray(b"x")
        emu.state["file_dialog_paths"] = [path]
    return Value([], {"path": path}, [ready])


def custom_action() -> Value:
    """Select Custom Action lists the actions installed: Microsoft's AdContac sample. Change... opens its own dialog,
    where the first contact folder is picked; then OK, and OK."""
    return Value([keys(DOWN), click(1904), keys(DOWN), keys(ENTER), click(IDOK)],
                 {"name": "AddSenderToContacts", "value": "Add Sender to Contacts"})


FIELD, CONDITION, ADD_TO_LIST = 2104, 2107, 2114  # the Document or Form Properties dialog
VALUE_BOXES = (2109, 2110, 2111, 2113)  # the value box the field's type shows: text, number, date, yes/no


def _menu_pick(path: str):
    """A popup menu choice (user32.TrackPopupMenu): the item at `path`, submenus by name joined with "/"."""
    def pick(emu, items):
        parts = path.split("/")
        for part in parts[:-1]:
            subs = [i["sub"] for i in items if i["text"].decode("cp1252").replace("&", "") == part]
            if not subs:
                raise LookupError(f"no {part!r} in the menu: {[i['text'] for i in items]}")
            items = user32.menus(emu)[subs[0]]
        found = [i["id"] for i in items if i["text"].decode("cp1252").replace("&", "") == parts[-1]]
        if not found:
            raise LookupError(f"no {parts[-1]!r} in the menu: {[i['text'] for i in items]}")
        return found[0]
    return lambda emu: emu.state.__setitem__("popup_menu_choice", lambda items: pick(emu, items))


def properties(*criteria, forms: Sequence[FormSpec] = ()) -> Value:
    """Criteria in the Document or Form Properties dialog, each (Field menu path, condition index, value): the
    field picked from the Field button's menu, its condition and value, then Add to List. "Forms..." in the menu
    opens MAPI's form chooser, where `forms` are picked. Then OK."""
    steps: List[Callable] = []
    for path, condition, text in criteria:
        steps += [_menu_pick(path), click(FIELD)]
        if path == "Forms...":
            steps += choose_forms(forms)
            continue
        if condition is not None:
            steps.append(pick(CONDITION, condition))
        if text is not None:
            def shown_box(emu):
                h = user32.GetActiveWindow(emu)
                ws = user32.windows(emu)
                return next(i for i in VALUE_BOXES if ws[user32.GetDlgItem(emu, h, i)].visible)
            steps += replace_text(shown_box, text)
        steps.append(click(ADD_TO_LIST))
    # Outlook 97 joins the forms' names with "; " (FormParameter), which the reader splits at the ";"
    names = "; ".join(f.name for f in forms).split(";")
    return Value(steps + [click(IDOK)], {"forms": names} if forms else {})


SELECT_LIBRARY, SELECT_LIST, SELECT_ADD, SELECT_CLOSE = 6091, 6084, 6080, 1  # MAPI's Select Forms dialog
FORMS_LIBRARY = b"Application Forms"  # the local forms registry, where install_forms puts the forms


def choose_forms(forms: Sequence[FormSpec]) -> List[Callable]:
    """MAPI's Select Forms dialog: Application Forms picked from the list of libraries (it starts at the Inbox's),
    then each form's row clicked and "Add ->"; then Close."""
    steps: List[Callable] = [pick_library(SELECT_LIBRARY, FORMS_LIBRARY)]
    for spec in forms:
        steps += [click_row(SELECT_LIST, spec.name), click(SELECT_ADD)]
    return steps + [click(SELECT_CLOSE)]


# ----- rules and cases --------------------------------------------------------------------------------------------

Element = Tuple[int, Optional[Value]]


@dataclass
class RuleSpec:
    """A rule made with New...: its template (1 is "Build as I go"), event, elements with their values, and its
    name (None keeps the name Outlook gives it) and "Turn on this rule"."""
    conditions: Sequence[Element] = ()
    actions: Sequence[Element] = ()
    exceptions: Sequence[Element] = ()
    event: str = "received"
    template: int = 1
    name: Optional[str] = None
    on: bool = True
    expect_name: Optional[str] = None  # the name the file should hold, when Outlook gives it
    steps: Optional[List[Callable]] = None  # the wizard worked otherwise than page by page (Back, Finish early...):
    # its steps from New... to Finish, which then stand in for those rule_steps gives


@dataclass
class Case:
    name: str
    section: str
    covers: str
    rules: Sequence[RuleSpec]
    window: Optional[List[Callable]] = None  # steps in the window, after the rules are made
    expect: Optional[List[dict]] = None  # the rules the file should hold, when `window` changes them
    own_header: Optional[dict] = None  # the settings Outlook's own copy should hold, when the case changes them
    options: Optional[List[Callable]] = None  # steps in the Options dialog, which then takes OK
    answers: Dict[str, int] = field(default_factory=dict)  # replies to Outlook's questions other than ANSWERS'
    start: Optional[List[Callable]] = None  # what opens the Rules Wizard, when not Tools > Rules Wizard...
    check: Optional[Callable] = None  # check(emu, built) -> problems, for what the files alone don't show
    # The name of a case whose own copy is the profile's rules file (RULES_FILE) when Outlook starts: Outlook is
    # started afresh with it for this case, which then starts with those rules.
    starts_with: Optional[str] = None
    server_from: Optional[str] = None  # the case whose server it starts with, if not starts_with's; "" a new one
    mailbox: bool = True  # False: a profile with no Exchange mailbox (Outlook started afresh in it for this case)
    server_setup: Optional[Callable] = None  # server_setup(server): what other clients left on the server first
    # profile_setup(emu): more made in the profile through MAPI (a service added, say) before Outlook starts, which
    # is then started afresh for the case
    profile_setup: Optional[Callable] = None
    # The rules Outlook's own copy should hold, when they differ from the export's (`expect`)
    expect_own: Optional[List[dict]] = None
    windows95: bool = False  # True: on Windows 95, with Outlook as setup installs it there (outlook97.emulator)
    # False: a check whose files are too big to keep (megabytes); it is run and checked, but no file is written
    corpus: bool = True
    # The machine's ANSI code page, its system locale's, when not 1252 (932: Japanese Windows NT 4.0); Outlook is
    # started afresh on such a machine for the case
    ansi_code_page: Optional[int] = None
    later: Sequence["Session"] = ()  # sessions of Outlook after the one that makes the rules (Session)


@dataclass
class Session:
    """A session of Outlook after the one that made a case's rules, for what is short enough to do in one (Outlook
    2000 without a product key is ended soon after it starts). Outlook starts the next day on a new machine with what
    the case's first session left (_left), and `steps` are taken; then, with `export`, the Rules Wizard is opened
    again and Export Rules and OK make the files that take the place of the case's. Every session starts from the
    first one's leftovers, so none depends on another."""
    name: str
    steps: Sequence[Callable]
    check: Optional[Callable] = None  # check(emu, built) -> problems, for this session
    export: bool = True
    ends: Optional[str] = None  # how the session is to end, when a rule ends Outlook: part of the stop's text
    may_leave: int = 0  # how many of `steps` may not have been taken when Outlook ends itself (Corpus.ends_itself)
    server_setup: Optional[Callable] = None  # server_setup(server): what happened there since the first session
    setup: Optional[Callable] = None  # setup(emu): done on the machine before Outlook starts (a file deleted, say)
    start: Optional[List[Callable]] = None  # what opens the Rules Wizard for the export, when not the corpus's way


def _page_steps(elements: Sequence[Element]) -> List[Callable]:
    """Tick each element, and fill in its value straight away: its line is the description's new one."""
    steps: List[Callable] = []
    for element, value in elements:
        state: dict = {}
        steps += tick(element, state)
        if value is not None:
            steps += value.before + [scroll_to_new(state), click_new_value(state)] + value.steps
    return steps


def rule_steps(spec: RuleSpec) -> List[Callable]:
    """New... in the Rules Wizard window, then the wizard's pages: the type of rule (its template from the list, then
    "When I send a message" for a rule for sent messages), the conditions, actions and exceptions, the name and
    "Turn on this rule", and Finish."""
    if spec.steps is not None:
        return list(spec.steps)
    steps: List[Callable] = [click(NEW)] + current().first_page(spec)
    for elements in (spec.conditions, spec.actions, spec.exceptions):
        steps += [click(text=b"&Next >")] + _page_steps(elements)
    steps.append(click(text=b"&Next >"))
    if spec.name is not None:
        steps += replace_text(NAME, spec.name)
    if not spec.on:
        steps.append(click(TURN_ON))
    return steps + [click(text=b"Finish")]


def expected(spec: RuleSpec) -> dict:
    def values(elements):
        return {f"0x{e:04X}": v.expect for e, v in elements if v is not None and v.expect}
    return {"name": spec.name if spec.name is not None else spec.expect_name, "enabled": spec.on,
            "event": spec.event,
            "elements": [f"0x{e:04X}" for e, _ in (*spec.conditions, *spec.actions, *spec.exceptions)],
            "values": {**values(spec.conditions), **values(spec.actions), **values(spec.exceptions)}}


@dataclass
class Built:
    export: Optional[bytes]
    own: Optional[bytes]
    messages: List[str]
    errors: List[str]
    descriptions: Optional[List[List[str]]] = None  # Outlook's own, of each rule in the window (describe_rules)
    ended: int = 0  # the machine's clock (clock.now) when the case's steps were done
    programs: List[dict] = field(default_factory=list)  # the programs the case's steps asked Windows to start
    cut: List[str] = field(default_factory=list)  # the sessions Outlook ended itself (Corpus.ends_itself), and when


def _event_marks(emu) -> dict:
    """How many events each process on the machine has recorded so far, to find the ones a case adds."""
    from . import processes

    return {pid: len(other.events) for pid, other in processes.processes(emu).items()}


def started_programs(emu, marks: dict) -> List[dict]:
    """The programs any process asked Windows to start (CreateProcess, WinExec, ShellExecute) since `marks`:
    the command, the file found for it (None when there was none), whether the run let it run as a process of its
    own, and the process that asked."""
    from . import processes

    out = []
    for pid, other in sorted(processes.processes(emu).items()):
        for event in other.events[marks.get(pid, 0):]:
            if event and event[0] == "StartProgram":
                _, command, path = event
                out.append({"command": command, "file": path, "ran": bool(path) and processes.may_run(other, path),
                            "process": processes.process_id(other)})
    return out


def file_problems(case: Case, built: Built) -> List[str]:
    """What went wrong making a case's files. With no rules, Export Rules says "There are no rules defined for
    export." and writes nothing, so then only Outlook's own copy is made."""
    problems = list(built.errors)
    if built.export is None and (case.expect != [] or NO_RULES_TO_EXPORT not in built.messages):
        problems.append("Export Rules wrote nothing")
    if built.own is None:
        problems.append("OK saved nothing")
    return problems


RULES_WIZARD = [keys(ALT), keys(ord("T")), keys(ord("Z"))]  # Tools > Rules Wizard...


def _ruleswiz_first_page(spec: RuleSpec) -> List[Callable]:
    """Outlook 97's first page: the template from the list, then "When I send a message" for a rule for sent
    messages."""
    steps: List[Callable] = [click(TEMPLATES), keys(HOME)] + [keys(DOWN)] * spec.template
    return steps + ([click(SENT_EVENT)] if spec.event == "sent" else [])


def case_steps(case: Case) -> List[Callable]:
    """Tools, Rules Wizard; each rule with New...; the window's own buttons; Options, Export Rules (to EXPORT_FILE)
    and Cancel, unless the case is about Options' settings, which then takes OK; and OK, which saves Outlook's own
    copy."""
    steps: List[Callable] = list(case.start) if case.start is not None else list(current().rules_wizard)
    for spec in case.rules:
        steps += rule_steps(spec)
    return steps + list(case.window or []) + export_steps(case.options)


def export_steps(options: Optional[List[Callable]] = None) -> List[Callable]:
    """From the Rules Wizard window: Options, Export Rules (to EXPORT_FILE) and Cancel, or `options` and OK; and the
    window's OK."""
    def export(emu):
        emu.files.pop(EXPORT_FILE.upper(), None)
    steps = [describe_rules, click(OPTIONS), export] + current().file_dialog(EXPORT_FILE, EXPORT_RULES)
    return steps + list(options or []) + [click(IDOK if options else IDCANCEL), click(IDOK)]


def text_section(module) -> Tuple[int, int]:
    """The addresses of a module's .text section: all of RULESWIZ.DLL's code is the Rules Wizard's."""
    text = next(s for s in module.pe.sections if s.Name.rstrip(b"\0") == b".text")
    return module.base + text.VirtualAddress, module.base + text.VirtualAddress + text.Misc_VirtualSize


def _ruleswiz_coverage(emu, module):
    """Branch coverage of the Rules Wizard's code (windowsharness.coverage), from now on: the part of its module
    the corpus counts (Corpus.wizard_range)."""
    from . import coverage as branch_coverage

    start, end = current().wizard_range(module)
    return branch_coverage.BranchCoverage(emu, start, end, module)


# A session that starts with what another case left (its rules, profile or server) is a later session, the next day.
# Outlook 97 stores the time it saves rules to the second and takes equal times on the profile's rules and the
# server's as the same rules (ServerRules §6); the harness runs code in no time, so a session started at once would
# save at the same second as the one before it.
LATER_SESSION_US = 24 * 3600 * 1_000_000


def _later(ended: Optional[int]) -> Optional[int]:
    return None if ended is None else ended + LATER_SESSION_US


# The machine and server of the last case Outlook was started afresh for
_FRESH: dict = {}


def _fresh(case: Case) -> bool:
    """Whether Outlook is started afresh for the case, on a machine of its own, rather than in world()."""
    return (case.starts_with is not None or not case.mailbox or case.profile_setup is not None
            or case.ansi_code_page is not None)


class _Left(NamedTuple):
    """What a session of Outlook left (_left): the rules file, the registry's profile keys, a copy of the server
    (exchange.snapshot), the clock when its steps were done, and the user's other files."""
    own: Optional[bytes] = None
    profile: dict = {}
    server: Optional[object] = None
    ended: Optional[int] = None
    files: Dict[str, bytes] = {}


def _left(built: "Built", emu, server, personal: bool = False) -> _Left:
    """What a built case's session left: Outlook's own copy of the rules, the profile's registry keys, a copy of the
    server, the clock when its steps were done, and the other files in the user's Outlook folder (USER_FILES: Outlook
    98's offline folder file, which the profile names), and with `personal` the Personal Folders file."""
    from . import registry

    profiles = "Windows Messaging Subsystem\\Profiles\\"
    profile = {key: dict(values) for key, values in registry.table(emu).items() if profiles in key[1]}
    files = {name: bytes(emu.files[name]) for name in emu.files
             if name.startswith(USER_FILES) or personal and name == PST_FILE.upper()}
    return _Left(built.own, profile, exchange.snapshot(server), built.ended, files)


def _left_by(source: str, start_after: Optional[int] = None, windows95: bool = False) -> _Left:
    """Case `source` made as usual (its steps taken after `start_after` on the machine's clock, if given), and what
    it left (_left)."""
    case = replace(next(c for c in current().cases() if c.name == source), windows95=windows95)
    built = build(case, start_after=start_after)
    if built.own is None:
        raise RuntimeError(f"{source} saved no rules to start with")
    emu, server = (_FRESH["emu"], _FRESH["server"]) if _fresh(case) else world(windows95)[:2]
    return _left(built, emu, server)


def _started_with(case: Case, coverage: Optional[dict]):
    """For a case Outlook is started afresh for: one that starts with rules, or has a profile without the mailbox.
    Case.starts_with is made as usual, then a new world with what it left (the rules file, the profile, and the
    server unless case.server_from names another case, or "" for the server world() starts with), with
    case.server_setup done to its server, and Outlook started in it, so that it loads the rules as it starts. Outlook 97 reads its
    rules file only for a profile with its rules' section, which it makes when it first saves rules
    (ruleswiz.RulesWizard.load). With `coverage`, RULESWIZ.DLL's coverage is taken from when it is loaded. Returns
    (the emulator, the coverage)."""
    left = _Left(*_left_by(case.starts_with, windows95=case.windows95)) if case.starts_with else _Left()
    if case.server_from is not None:
        # the server's rules were saved in a session of their own, the day after the one that left the profile
        if case.server_from:
            other = _Left(*_left_by(case.server_from, start_after=_later(left.ended), windows95=case.windows95))
            left = left._replace(server=other.server, ended=other.ended)
        else:
            left = left._replace(server=None)
    return _start_from(case, left, coverage, case.server_setup, case.profile_setup)


def _start_from(case: Case, left: _Left, coverage: Optional[dict], server_setup: Optional[Callable],
                setup: Optional[Callable]):
    """Outlook started on a new machine with what `left` holds, the day after the session that left it, with
    `server_setup` done to the server and `setup` to the machine first. Returns (the emulator, the coverage)."""
    import gc

    from . import clock, outlook97, registry

    _FRESH.clear()
    gc.collect()  # the machine of the last such case, 100 to 200 MB whose objects refer to each other
    emu, made = current().new_world(exchange.restore(left.server) if left.server is not None else None, case.mailbox,
                                    case.windows95, case.ansi_code_page)
    _FRESH.update(emu=emu, server=made)
    if left.ended is not None:  # this session follows the ones whose leftovers it starts with, the next day
        clock.advance_to(emu, _later(left.ended))
    emu.message_answers = dict(ANSWERS)
    for name, data in left.files.items():
        emu.files[name] = bytearray(data)
    if left.own is not None:
        emu.files[current().rules_file.upper()] = bytearray(left.own)
    registry.table(emu).update(left.profile)
    if server_setup is not None:
        server_setup(made)
    if setup is not None:
        setup(emu)
    started = {}
    if coverage is not None:
        _count_from_load(emu, started)
    # a server a case left has Alice already; a profile without the mailbox has no Contacts on the server
    has_alice = left.server is not None or not case.mailbox
    outlook97.drive(emu, [s for s in current().first_steps or [_contact] if s is not _contact or not has_alice])
    stopped = outlook97.start(emu)
    if stopped.kind != "idle":
        raise RuntimeError(f"Outlook didn't start: {stopped}")
    return emu, started.get("cov")


def case_seconds() -> Optional[float]:
    """How long a case may run (Corpus.case_seconds), or WINDOWSHARNESS_CASE_SECONDS when it is set ("" or "0":
    no limit)."""
    given = os.environ.get("WINDOWSHARNESS_CASE_SECONDS")
    if given is not None:
        return float(given) if given not in ("", "0") else None
    return current().case_seconds


def build(case: Case, coverage: Optional[dict] = None, start_after: Optional[int] = None) -> Built:
    """Run the case's steps in Outlook, put back as world() made it. With `coverage` (a dict), the blocks of
    RULESWIZ.DLL's code that ran are added to it (windowsharness.coverage). With `start_after` (a time on the
    machine's clock), Outlook waits until then before the steps: the user comes back to it later."""
    from . import clock, outlook97

    cov = None
    fresh = _fresh(case)
    if coverage is not None:
        COUNT_STARTUP[0] = True
    if fresh:
        emu, cov = _started_with(case, coverage)
        server = _FRESH["server"]
    else:
        emu, server, saved = world(case.windows95)
        if coverage is not None:  # Outlook's start, which world() made it at
            for address, n in (_WORLD["startup"] or {}).items():
                coverage[address] = max(coverage.get(address, 0), n)
        saved.restore()
        if case.server_setup is not None:
            case.server_setup(server)
    # the case's own replies first, as the first piece of text found answers; a list of replies is used up in turn
    emu.message_answers = {k: list(v) if isinstance(v, list) else v for k, v in case.answers.items()}
    for fragment, answer in ANSWERS.items():
        emu.message_answers.setdefault(fragment, answer)
    if not fresh:
        emu.files.pop(current().rules_file.upper(), None)
    if coverage is not None and cov is None:
        cov = _ruleswiz_coverage(emu, emu.module_named(current().wizard_module))
    if start_after is not None:
        clock.advance_to(emu, start_after)
    errors = []
    marks = _event_marks(emu)
    steps = outlook97.drive(emu, case_steps(case))
    emu.set_deadline(case_seconds(), f"case {case.name}")
    try:
        stopped = outlook97.resume(emu)
        cut = ["the first session, once OK was pressed"] if not steps and _ended_itself(stopped) else []
        if stopped.kind != "idle" and not cut:
            errors.append(str(stopped))
        if steps:
            shown = user32.windows(emu).get(user32.GetActiveWindow(emu))
            errors.append(f"{len(steps)} steps not taken; Outlook shows {shown.text if shown else None!r}")
        export, own = emu.files.get(EXPORT_FILE.upper()), emu.files.get(current().rules_file.upper())
        built = Built(bytes(export) if export is not None else None, bytes(own) if own is not None else None,
                      list(emu.messages), errors, emu.state.get("descriptions"), clock.now(emu), cut=cut)
        if current().every_case is not None:
            built.errors += current().every_case(emu, built)
        if case.check is not None:  # counted too: a check can work Outlook further (File > Exit, say)
            built.errors += case.check(emu, built)
        built.programs = started_programs(emu, marks)
    finally:
        emu.set_deadline(None)
        if cov is not None:
            cov.stop()
            for address, n in cov.blocks.items():
                coverage[address] = max(coverage.get(address, 0), n)
    if case.later and built.own is not None:
        left = _left(built, emu, server, personal=True)
        for session in case.later:
            _later_session(case, session, left, built, coverage)
    return built


def _ended_itself(stopped) -> bool:
    return current().ends_itself is not None and current().ends_itself(stopped)


def _later_session(case: Case, session: Session, left: _Left, built: Built, coverage: Optional[dict]) -> None:
    """One of the case's later sessions (Session), from what its first one left. Its problems are added to `built`,
    and with `export` its files take the place of `built`'s; the messages it showed are added too."""
    from . import outlook97

    try:
        emu, cov = _start_from(case, left, coverage, session.server_setup, session.setup)
    except RuntimeError as failed:
        built.errors.append(f"{session.name}: {failed}")
        return
    for fragment, answer in case.answers.items():
        emu.message_answers[fragment] = answer
    emu.files.pop(EXPORT_FILE.upper(), None)
    marks = _event_marks(emu)
    after = (list(session.start if session.start is not None else current().rules_wizard) + export_steps()
             if session.export else [])
    steps = list(session.steps) + after
    here = Built(None, None, emu.messages, [])
    steps = outlook97.drive(emu, steps)
    emu.set_deadline(case_seconds(), f"case {case.name}, {session.name}")
    try:
        stopped = outlook97.resume(emu)
        cut = _ended_itself(stopped) and session.ends is None and len(steps) <= len(after) + session.may_leave
        if session.ends is not None:
            if session.ends not in str(stopped):
                here.errors.append(f"ended with {stopped}, not {session.ends}")
            built.cut.append(f"{session.name}, by {session.ends}")
            cut = True
        elif cut:
            built.cut.append(f"{session.name}, " + (f"with {len(steps)} steps left" if steps else "at its end"))
        elif stopped.kind != "idle":
            here.errors.append(str(stopped))
        if steps and not cut:
            shown = user32.windows(emu).get(user32.GetActiveWindow(emu))
            here.errors.append(f"{len(steps)} steps not taken; Outlook shows {shown.text if shown else None!r}")
        export, own = emu.files.get(EXPORT_FILE.upper()), emu.files.get(current().rules_file.upper())
        here.export, here.own = bytes(export) if export is not None else None, bytes(own) if own is not None else None
        if current().every_case is not None:
            here.errors += current().every_case(emu, here)
        if session.check is not None:
            here.errors += session.check(emu, here)
        here.programs = started_programs(emu, marks)
    finally:
        emu.set_deadline(None)
        if cov is not None:
            cov.stop()
            for address, n in cov.blocks.items():
                coverage[address] = max(coverage.get(address, 0), n)
    if session.export and here.export is not None and here.own is not None and not steps:
        built.export, built.own, built.descriptions = here.export, here.own, emu.state.get("descriptions")
    built.messages += [m for m in here.messages if m not in built.messages]
    built.programs += here.programs
    built.errors += [f"{session.name}: {problem}" for problem in here.errors]


# ----- the window's own buttons ------------------------------------------------------------------------------------

NEW, COPY, MODIFY, RENAME, DELETE, MOVE_UP, MOVE_DOWN, OPTIONS = 1004, 1005, 1006, 1007, 1008, 1009, 1010, 1011
RULE_LIST = 1000  # the window's list of rules, each with its check box
WINDOW_DESCRIPTION = 1001  # the window's rule description, whose underlined values open their dialogs
TEMPLATES, SENT_EVENT = 1101, 1105
EXPORT_RULES, IMPORT_RULES, UPDATE_MANUALLY, UPDATE_AUTOMATICALLY, PROMPT = 3205, 3206, 3201, 3202, 3207
RENAME_BOX = 3401


def select_rule(index: int):
    """A step: click a rule's name in the window's list."""
    return lambda emu: _click_list_item(emu, _control(emu, RULE_LIST), index, x=60)


def press(index: int, button: int) -> List[Callable]:
    return [select_rule(index), click(button)]


def rename(index: int, name: str) -> List[Callable]:
    return press(index, RENAME) + replace_text(RENAME_BOX, name) + [click(IDOK)]


def toggle(index: int) -> List[Callable]:
    """Turn a rule on or off in the window's list: select it and press Space, as on its check box."""
    return [select_rule(index), keys(SPACE)]


def answer_file_dialog(*paths: Optional[str]):
    """A step: the paths to give the next file dialogs, in turn (comdlg32); None is Cancel."""
    return lambda emu: emu.state.__setitem__("file_dialog_paths", list(paths))


def export_to(path: str) -> List[Callable]:
    """Options, Export Rules to `path` (removed first), and Cancel."""
    return ([click(OPTIONS), lambda emu: emu.files.pop(path.upper(), None)]
            + current().file_dialog(path, EXPORT_RULES) + [click(IDCANCEL)])


def import_from(path: str) -> List[Callable]:
    """Options, Import Rules from `path`, and Cancel."""
    return [click(OPTIONS)] + current().file_dialog(path, IMPORT_RULES) + [click(IDCANCEL)]


def _common_file_dialog(path: str, button: int) -> List[Callable]:
    """Steps: the button that opens Windows' common file dialog (comdlg32), which is given `path`."""
    return [answer_file_dialog(path), click(button)]


def options(update: Optional[str] = None, prompt: Optional[bool] = None) -> List[Callable]:
    """In the Options dialog: "Update server" Manually or Automatically, and "Prompt to convert Inbox Assistant
    rules" clicked to change it."""
    steps: List[Callable] = []
    if update:
        steps.append(click(UPDATE_MANUALLY if update == "manually" else UPDATE_AUTOMATICALLY))
    if prompt is not None:
        def set_prompt(emu):
            box = _control(emu, PROMPT)
            if bool(user32.send(emu, box, 0x00F0)) != prompt:  # BM_GETCHECK
                _click_at(emu, box)
        steps.append(set_prompt)
    return steps


# ----- the list ----------------------------------------------------------------------------------------------------

DELETE_IT = (0x12D, None)  # an action with no value, for rules whose element under test is a condition or exception
SENT_DIRECTLY = (0xC8, None)  # a condition with no value, so that a rule isn't "for every message"

# What each element's value is set to when the element is tested alone: something plain.
PLAIN: Dict[int, Value] = {}


def _plain(element: int) -> Optional[Value]:
    kind = PLAIN_KINDS.get(element)
    return kind() if kind else None


PLAIN_KINDS: Dict[int, Callable[[], Value]] = {
    **{e: (lambda: people(ALICE)) for e in (0xCB, 0xCC, 0x12E, 0x13C, 0x1F7, 0x1F8)},
    **{e: (lambda: words("report")) for e in (0xCD, 0xCE, 0xCF, 0xE5, 0xE6, 0x1F9, 0x1FA, 0x1FB, 0x211, 0x212)},
    **{e: (lambda: flag_listed(0, "Any")) for e in (0xD0, 0x1FC)},
    0x131: lambda: flag_listed(2, "Follow up", 3),
    **{e: (lambda: importance(2)) for e in (0xD2, 0x137, 0x1FE)},
    **{e: (lambda: sensitivity(3)) for e in (0xD3, 0x138, 0x1FF)},
    **{e: (lambda: categories("Business", "Business")) for e in (0xD7, 0x133, 0x203)},
    **{e: (lambda: properties(("Document fields/Author", 0, "Kim"))) for e in (0xDF, 0x20B)},
    **{e: (lambda: size(10, 100)) for e in (0xE0, 0x20C)},
    **{e: (lambda: dates(("3/15/97", 35504.0), None)) for e in (0xE1, 0x20D)},
    **{e: (lambda: form(VACATION)) for e in (0xE4, 0x210)},
    **{e: (lambda: folder(MAILBOX_PATH + ["Projects"])) for e in (0x12C, 0x139)},
    0x12F: lambda: file_path("C:\\TEMPLATES\\Reply.oft"),
    0x130: lambda: message("New mail from the boss"),
    0x136: lambda: file_path("C:\\WINDOWS\\MEDIA\\Ding.wav"),
    0x13E: lambda: defer(30),
    0x13F: lambda: custom_action(),
}

# The elements the new-rule wizard offers, page by page, for each event (read from the wizard itself; see
# offered_elements()).
RECEIVED = ([0xC8, 0xC9, 0xE2, 0xE3, 0xCA, 0xCB, 0xCC, 0xE5, 0xE6, 0xCD, 0xCE, 0xCF, 0xD0, 0xD2, 0xD3, 0xD7, 0xDC, 0xDE,
             0xDF, 0xE0, 0xE1, 0xE4],
            [0x12C, 0x139, 0x12D, 0x12E, 0x12F, 0x130, 0x131, 0x132, 0x133, 0x136, 0x137, 0x13F],
            [0x1F4, 0x1F5, 0x20E, 0x20F, 0x1F6, 0x1F7, 0x1F8, 0x211, 0x212, 0x1F9, 0x1FA, 0x1FB, 0x1FC, 0x1FE, 0x1FF,
             0x203, 0x208, 0x20A, 0x20B, 0x20C, 0x20D, 0x210])
SENT = ([0xCC, 0xE5, 0xCD, 0xCE, 0xCF, 0xD2, 0xD3, 0xD7, 0xDE, 0xDF, 0xE0, 0xE4],
        [0x139, 0x131, 0x133, 0x137, 0x138, 0x13A, 0x13B, 0x13C, 0x13E, 0x13F],
        [0x1F8, 0x211, 0x1F9, 0x1FA, 0x1FB, 0x1FE, 0x1FF, 0x203, 0x20A, 0x20B, 0x20C, 0x210])
PAGES = ("Conditions", "Actions", "Exceptions")


def _element_cases(received: Sequence[Sequence[int]] = RECEIVED, sent: Sequence[Sequence[int]] = SENT,
                   plain: Optional[Callable[[int], Optional[Value]]] = None) -> List[Case]:
    """One case for each element the wizard offers (`received` and `sent`: page by page, for each event), alone on
    its page with its plain value (`plain`, _plain by default)."""
    plain = plain or _plain
    cases = []
    for event, offered in (("received", received), ("sent", sent)):
        for page, elements in enumerate(offered):
            for element in elements:
                tested = (element, plain(element))
                pages = [[], [], []]
                pages[page] = [tested]
                if page != 0:
                    pages[0] = [SENT_DIRECTLY] if event == "received" else [(0xDE, None)]
                if page != 1:
                    pages[1] = [DELETE_IT] if event == "received" else [(0x13A, None)]
                suffix = "" if event == "received" else "_Sent"
                cases.append(Case(f"0x{element:04X}{suffix}", PAGES[page],
                                  f"`0x{element:04X}` alone on its page, in a rule for {event} messages",
                                  [RuleSpec(*pages, event=event, name=f"Element 0x{element:04X}")]))
    return cases


def _value_cases() -> List[Case]:
    def one(element: int, value: Value, event: str = "received"):
        page = 0 if element < 0x12C else 1 if element < 0x1F4 else 2
        pages = [[], [], []]
        pages[page] = [(element, value)]
        if page != 0:
            pages[0] = [SENT_DIRECTLY] if event == "received" else [(0xDE, None)]
        if page != 1:
            pages[1] = [DELETE_IT] if event == "received" else [(0x13A, None)]
        return RuleSpec(*pages, event=event, name="Value")

    cases = []

    def add(name, covers, element, value, event="received"):
        cases.append(Case(name, "Values", covers, [one(element, value, event)]))

    # Words (dialog 2317): one phrase, kept as typed
    for name, text, covers in [
        ("Words_Phrase", "quarterly sales report", "a phrase of several words"),
        ("Words_Semicolon", "alpha; beta", "a semicolon, which Outlook 97 keeps as part of the phrase"),
        ("Words_Accents", "Café crème à €5", "characters outside ASCII (Windows-1252)"),
        ("Words_Spaces", "  padded  ", "spaces before and after"),
        ("Words_Quotes", "\"quoted\" 'text'", "quotation marks"),
        ("Words_One", "x", "one character"),
        ("Words_Long", "w" * 255, "255 characters"),
    ]:
        add(name, f"Words: {covers}", 0xCD, words(text))
    # Categories (dialog 2308)
    for name, typed, kept, covers in [
        ("Categories_Several", "Business;Personal", "Business;Personal", "two names"),
        ("Categories_Tidied", "  Alpha ;; Beta, Gamma;  ", "Alpha;Beta, Gamma", "spaces and empty names, tidied"),
        ("Categories_Accents", "Réunion;Übersicht", "Réunion;Übersicht", "characters outside ASCII"),
        ("Categories_Long", "C" * 255, "C" * 255, "a 255-character name"),
    ]:
        add(name, f"Categories: {covers}", 0xD7, categories(typed, kept))
    # Flagged for (dialog 2307): every flag listed, and one typed in
    flags = ["Any", "Call", "Do not Forward", "Follow up", "For Your Information", "Forward", "No Response Necessary",
             "Read", "Reply", "Reply to All", "Review"]
    for i, text in enumerate(flags):
        add(f"Flagged_{text.replace(' ', '')}", f"Flagged for: \"{text}\"", 0xD0, flag_listed(i, text))
    add("Flagged_Typed", "Flagged for: a flag typed in", 0xD0, flag_typed("Call back Kim"))
    # Flag message (dialog 2316): every flag, and the days
    for i, text in enumerate(flags[1:]):
        add(f"Flag_{text.replace(' ', '')}", f"Flag message: \"{text}\" in 1 day", 0x131, flag_listed(i, text, 1))
    add("Flag_Typed", "Flag message: a flag typed in", 0x131, flag_typed("Chase invoice", 2))
    for days in (0, 30, 365):
        add(f"Flag_{days}Days", f"Flag message: by {days} days", 0x131, flag_listed(2, "Follow up", days))
    # Importance and sensitivity: every choice, for the condition and the actions
    for i, text in enumerate(["Low", "Normal", "High"]):
        add(f"Importance_{text}", f"Marked as importance: {text}", 0xD2, importance(i))
        add(f"MarkImportance_{text}", f"Mark it as importance: {text}", 0x137, importance(i))
    for i, text in enumerate(["Normal", "Personal", "Private", "Confidential"]):
        add(f"Sensitivity_{text}", f"Marked as sensitivity: {text}", 0xD3, sensitivity(i))
        add(f"MarkSensitivity_{text}", f"Mark it as sensitivity: {text}", 0x138, sensitivity(i), "sent")
    # Size (dialog 2315)
    for least, most in [(1, 1), (1, 999999), (500, 500), (999999, 999999)]:
        add(f"Size_{least}_{most}", f"Size: at least {least} KB, at most {most} KB", 0xE0, size(least, most))
    # Date received (dialog 2318)
    add("Dates_Before", "Date received: before only", 0xE1, dates(None, ("12/31/97", 35795.0)))
    add("Dates_Both", "Date received: after and before", 0xE1, dates(("1/1/97", 35431.0), ("12/31/97", 35795.0)))
    add("Dates_Early", "Date received: 1 January 1980", 0xE1, dates(("1/1/80", 29221.0), None))
    # Notification message (dialog 2313)
    add("Message_Accents", "Notify me using: characters outside ASCII", 0x130, message("Réunion à 15h"))
    add("Message_Lines", "Notify me using: two lines", 0x130, message("First line\r\nSecond line"))
    add("Message_Long", "Notify me using: 255 characters", 0x130, message("m" * 255))
    # Defer delivery (dialog 2310)
    for minutes in (1, 120):
        add(f"Defer_{minutes}", f"Defer delivery: {minutes} minutes", 0x13E, defer(minutes), "sent")
    # People (the address book)
    for name, entries, covers in [
        ("People_Exchange", (BOB,), "a mailbox from the Exchange directory"),
        ("People_List", (TEAM,), "a distribution list"),
        ("People_Several", (ALICE, BOB, TEAM), "three people"),
        ("People_Accents", (ZOE,), "a name and address outside ASCII"),
        ("People_Long", (LONG,), "a 255-character name"),
    ]:
        add(f"From_{name.split('_')[1]}", f"From: {covers}", 0xCB, people(*entries))
        add(f"Forward_{name.split('_')[1]}", f"Forward it to: {covers}", 0x12E, people(*entries))
    add("SentTo_Several", "Sent to: three people", 0xCC, people(ALICE, BOB, TEAM))
    add("Cc_Several", "Cc the message to: three people", 0x13C, people(ALICE, BOB, TEAM), "sent")
    add("ExceptFrom_Several", "Except if from: three people", 0x1F7, people(ALICE, BOB, TEAM))
    add("ExceptSentTo_Several", "Except if sent to: three people", 0x1F8, people(ALICE, BOB, TEAM))
    # Folders
    for name, path, covers in [
        ("Customers", MAILBOX_PATH + ["Customers"], "another mailbox folder"),
        ("Accents", MAILBOX_PATH + ["Projets été 1997"], "a folder name outside ASCII"),
        ("LongName", MAILBOX_PATH + ["Q" * 255], "a 255-character folder name"),
        ("Inbox", MAILBOX_PATH + ["Inbox"], "a mailbox's own Inbox"),
        ("Personal", ["Personal Folders", "Archive"], "a folder in Personal Folders, not the mailbox"),
    ]:
        add(f"Move_{name}", f"Move it to: {covers}", 0x12C, folder(path))
        add(f"Copy_{name}", f"Move a copy to: {covers}", 0x139, folder(path))
    # Forms
    add("Form_Expense", "Uses the form: another form", 0xE4, form(EXPENSE))
    # Files: reply template and sound
    for name, path in [("Accents", "C:\\Modèles\\Réponse.oft"), ("Long", "C:\\" + "D" * 200 + "\\Reply.oft")]:
        add(f"Template_{name}", f"Reply using: a path {name.lower()}", 0x12F, file_path(path))
    add("Sound_Long", "Play a sound: a long path", 0x136, file_path("C:\\" + "S" * 200 + "\\Ding.wav"))
    # Document and form properties (dialog 2311)
    text_fields = ["Author", "Category", "Comments", "Company", "Document Subject", "Edit Time", "Keywords",
                   "Last Author", "Manager", "Presentation Format", "Revision Number", "Template", "Title"]
    number_fields = ["Bytes", "Characters", "Hidden Slides", "Lines", "Multimedia Clips", "Notes", "Pages",
                     "Paragraphs", "Slides", "Words"]
    date_fields = ["Creation Time", "Last Saved Time", "Printed"]
    for f in text_fields:
        add(f"Property_{f.replace(' ', '')}", f"Document field {f}", 0xDF, properties((f"Document fields/{f}", 1, "Kim")))
    for f in number_fields:
        add(f"Property_{f.replace(' ', '')}", f"Document field {f}", 0xDF, properties((f"Document fields/{f}", 3, "1000")))
    for f in date_fields:
        add(f"Property_{f.replace(' ', '')}", f"Document field {f}", 0xDF, properties((f"Document fields/{f}", 0, "3/15/97")))
    for i, c in enumerate(["contains", "is", "doesnt_contain"]):
        add(f"Property_Text_{c}", f"A text field's condition \"{c}\"", 0xDF, properties(("Document fields/Title", i, "Plan")))
    for i, c in enumerate(["equals", "not_equal", "at_most", "at_least", "more_than", "less_than"]):
        add(f"Property_Number_{c}", f"A number field's condition \"{c}\"", 0xDF, properties(("Document fields/Pages", i, "7")))
    for i, c in enumerate(["before", "after"]):
        add(f"Property_Date_{c}", f"A date field's condition \"{c}\"", 0xDF,
            properties(("Document fields/Creation Time", i, "1/1/97")))
    add("Property_Several", "Three criteria at once", 0xDF,
        properties(("Document fields/Author", 0, "Kim"), ("Document fields/Pages", 3, "10"),
                   ("Document fields/Printed", 1, "6/1/97")))
    add("Property_Accents", "A text value outside ASCII", 0xDF, properties(("Document fields/Title", 0, "Résumé")))
    for name, kind, condition, text in [("Short", "Days", 0, "5"), ("Long", "Total", 3, "100"),
                                        ("Text", "Reason", 0, "holiday"), ("Date", "Start", 1, "7/4/97")]:
        add(f"Property_Form{name}", f"A form's field of type {name.lower()}", 0xDF,
            properties(("Forms...", None, None), (f"Vacation Request/{kind}", condition, text), forms=(VACATION,)))
    add("Property_TwoForms", "Two forms chosen", 0xDF,
        properties(("Forms...", None, None), ("Vacation Request/Days", 0, "5"), forms=(VACATION, EXPENSE)))
    return cases


def _rule_cases() -> List[Case]:
    def rule(**kw):
        return RuleSpec([SENT_DIRECTLY], [DELETE_IT], **kw)

    cases = [
        Case("Name_Default", "Rules", "the name Outlook gives a rule", [RuleSpec([SENT_DIRECTLY], [DELETE_IT],
                                                                               expect_name="sent directly to me")]),
        Case("Name_Accents", "Rules", "a name outside ASCII", [rule(name="Règle spéciale €")]),
        Case("Name_Long", "Rules", "a 255-character name", [rule(name="N" * 255)]),
        Case("Off", "Rules", "a rule with \"Turn on this rule\" cleared", [rule(name="Off", on=False)]),
        Case("NoCondition", "Rules", "a rule for every message", [RuleSpec([], [DELETE_IT], name="Every message")]),
        Case("Sent_NoCondition", "Rules", "a rule for every message sent",
             [RuleSpec([], [(0x13A, None)], event="sent", name="Every message sent")]),
        Case("EveryCondition", "Rules", "every condition for received messages, in one rule",
             [RuleSpec([(e, _plain(e)) for e in RECEIVED[0]], [DELETE_IT], name="Every condition")]),
        Case("EveryAction", "Rules", "every action for received messages, in one rule",
             [RuleSpec([SENT_DIRECTLY], [(e, _plain(e)) for e in RECEIVED[1]], name="Every action")]),
        Case("EveryException", "Rules", "every exception for received messages, in one rule",
             [RuleSpec([SENT_DIRECTLY], [DELETE_IT], [(e, _plain(e)) for e in RECEIVED[2]], name="Every exception")]),
        Case("Sent_Everything", "Rules", "every condition, action and exception for sent messages, in one rule",
             [RuleSpec(*[[(e, _plain(e)) for e in page] for page in SENT], event="sent", name="Everything sent")]),
    ]
    return cases


def _window_cases() -> List[Case]:
    """New puts each rule at the top of the list, so rules made a, b, c are listed c, b, a; the window's buttons
    then work on the list as shown ([Rules Wizard §8] in the spec)."""
    a = RuleSpec([SENT_DIRECTLY], [DELETE_IT], name="First")
    b = RuleSpec([(0xCD, words("budget"))], [(0x137, importance(2))], name="Second")
    c = RuleSpec([(0xDE, None)], [(0x13A, None)], event="sent", name="Third")

    def rule(spec, name=None, on=None):
        out = expected(spec)
        if name is not None:
            out["name"] = name
        if on is not None:
            out["enabled"] = on
        return out

    return [
        Case("Three", "Window", "three rules: each new one goes to the top", [a, b, c]),
        Case("MoveUp", "Window", "the last rule moved up", [a, b, c], press(2, MOVE_UP), [rule(c), rule(a), rule(b)]),
        Case("MoveDown", "Window", "the first rule moved down", [a, b, c], press(0, MOVE_DOWN),
             [rule(b), rule(c), rule(a)]),
        Case("Copy", "Window", "a rule copied: \"Copy of\" its name, at the end, turned off", [a, b], press(1, COPY),
             [rule(b), rule(a), rule(a, "Copy of First", False)]),
        Case("Delete", "Window", "the middle rule deleted", [a, b, c], press(1, DELETE), [rule(c), rule(a)]),
        Case("DeleteAll", "Window", "the only rule deleted: Export Rules says \"There are no rules defined for "
             "export.\", so there is only Outlook's own copy", [a], press(0, DELETE), []),
        Case("Rename", "Window", "a rule renamed", [a, b], rename(1, "Renamed"), [rule(b), rule(a, "Renamed")]),
        Case("TurnOff", "Window", "a rule turned off in the list", [a, b], toggle(0), [rule(b, on=False), rule(a)]),
        Case("TurnOn", "Window", "a rule made off, turned on in the list",
             [RuleSpec([SENT_DIRECTLY], [DELETE_IT], name="Was off", on=False)], toggle(0),
             [rule(RuleSpec([SENT_DIRECTLY], [DELETE_IT], name="Was off"))]),
        Case("Many", "Window", "twenty rules", [RuleSpec([(0xCD, words(f"word {i}"))], [DELETE_IT], name=f"Rule {i}")
                                                for i in range(20)]),
    ]


def _option_cases() -> List[Case]:
    a = RuleSpec([SENT_DIRECTLY], [DELETE_IT], name="First")
    return [
        Case("Update_Automatically", "Options", "Update server: Automatically", [a], options=options(update="automatically"),
             own_header={"serverUpdateMode": 2, "serverRulesOutOfDate": False}),  # OK uploaded the rules
        Case("Update_Manually", "Options", "Update server: Manually", [a], options=options(update="manually"),
             own_header={"serverUpdateMode": 1, "serverRulesOutOfDate": True}),
        Case("Prompt_Off", "Options", "\"Prompt to convert Inbox Assistant rules\" cleared", [a], options=options(prompt=False),
             own_header={"promptToConvertInboxAssistantRules": False, "serverUpdateMode": 2, "serverRulesOutOfDate": False}),
        Case("Prompt_On", "Options", "\"Prompt to convert Inbox Assistant rules\" ticked", [a], options=options(prompt=True),
             own_header={"promptToConvertInboxAssistantRules": True, "serverUpdateMode": 2, "serverRulesOutOfDate": False}),
    ]


FIRST_EXPORT = "C:\\FIRST.RWZ"


def same_as_first_export(emu, built: Built) -> List[str]:
    """A check: the export is byte for byte the first one (FIRST_EXPORT)."""
    first = emu.files.get(FIRST_EXPORT.upper())
    if first is None:
        return ["the first export wasn't written"]
    return [] if built.export == bytes(first) else ["the second export differs from the first"]


def _loading_cases() -> List[Case]:
    """Rules Outlook 97 reads back: imported from an export, opened again in the window, and loaded at start-up."""
    everything = [r for c in _rule_cases() if c.name in ("EveryCondition", "EveryAction", "EveryException",
                                                         "Sent_Everything") for r in c.rules]
    everything.append(RuleSpec([(0xDF, properties(("Document fields/Author", 0, "Kim"), ("Document fields/Pages", 3, "10"),
                                                  ("Document fields/Printed", 1, "6/1/97")))], [DELETE_IT],
                               name="Three criteria"))
    a = RuleSpec([SENT_DIRECTLY], [DELETE_IT], name="First")
    b = RuleSpec([(0xCD, words("budget"))], [(0x137, importance(2))], name="Second")
    moved = RuleSpec([SENT_DIRECTLY], [(0x12C, folder(MAILBOX_PATH + ["Customers"]))], name="To Customers")

    def delete_customers(emu):
        from . import realmapi as rm

        store = rm.default_store(emu, rm.shared_session(emu))
        top = rm.ipm_subtree(emu, store)
        row = next(r for r in rm.subfolders(emu, top) if r[rm.PR_DISPLAY_NAME] == "Customers")
        rm.delete_folder(emu, top, row[rm.PR_ENTRYID])

    return [
        Case("Import_Everything", "Options", "every element exported, every rule deleted, and the export imported: "
             "the second export is the first, byte for byte", everything,
             export_to(FIRST_EXPORT) + [step for _ in everything for step in press(0, DELETE)]
             + import_from(FIRST_EXPORT), check=same_as_first_export),
        Case("Window_Reopen", "Window", "two rules, OK, and the window opened again: the rules Outlook holds are "
             "listed, and OK saves them again", [a, b], [click(IDOK)] + RULES_WIZARD),
        Case("Window_Reopen_Rename", "Window", "two rules, OK, the window opened again and a rule renamed", [a, b],
             [click(IDOK)] + RULES_WIZARD + rename(0, "Renamed"), [expected(b) | {"name": "Renamed"}, expected(a)]),
        Case("Move_FolderDeleted", "Window", "a rule moving to Customers, OK; Customers deleted, and the window "
             "opened again: the rule is listed turned off, its folder unset, and OK says \"A value in the Rule "
             "Description box has not been set\". The folder chosen again (Projects) in the window's description, "
             "and the rule turned on", [moved],
             [click(IDOK), delete_customers] + RULES_WIZARD + [click(IDOK), click_text(WINDOW_DESCRIPTION, "specified")]
             + folder(MAILBOX_PATH + ["Projects"]).steps + toggle(0),
             [expected(RuleSpec([SENT_DIRECTLY], [(0x12C, folder(MAILBOX_PATH + ["Projects"]))], name="To Customers"))]),
    ]


def _startup_cases() -> List[Case]:
    window_three = next(c for c in _window_cases() if c.name == "Three")
    return [
        Case("Startup_Load", "Window", "Outlook started with a rules file (Window_Three's own copy): it loads the "
             "rules as it starts, and the window lists them", [], starts_with="Three",
             expect=[expected(r) for r in reversed(window_three.rules)]),
    ]


CONVERT_YES, CONVERT_NO, DO_NOT_PROMPT = 3301, 3302, 3303  # dialog 2323, "Rules Wizard has detected active Inbox
# Assistant rules located on the Microsoft Exchange Server.  Would you like to convert these to Rules Wizard rules?"
CONFLICT_CLIENT, CONFLICT_SERVER = 1, 3  # dialog 234: "Rules created in this profile conflict with rules on the
# Microsoft Exchange Server. Only one set of rules can be saved.  Which rules do you want to save?" (and Cancel)
PR_SUBJECT, PR_MESSAGE_TO_ME = 0x0037001E, 0x0057000B
# Mail from someone outside, as it arrives at the server: PR_SUBJECT, PR_BODY, sent representing and sender
DELIVERED = {PR_SUBJECT: "Hello", 0x1000001E: "Hi there", 0x0042001E: "Lee Park", 0x0C1A001E: "Lee Park",
             0x0C1E001E: "SMTP", 0x0C1F001E: "lee@example.com"}


def personal_folders_default(emu) -> None:
    """A profile_setup: Personal Folders made the profile's default store (IMAPISession::SetDefaultStore), so that
    EMSMDB32's transport downloads new mail from the mailbox to it."""
    from . import realmapi as rm

    rm.initialize(emu)
    session = rm.logon(emu, "Outlook")
    row = next(r for r in rm.stores(emu, session) if r[rm.PR_DISPLAY_NAME] == "Personal Folders")
    rm.set_default_store(emu, session, row[rm.PR_ENTRYID])
    rm.logoff(emu, session)
    rm.uninitialize(emu)


def settled():
    """A step: the user waits until Outlook has taken in what the Exchange server told it: every notification
    fetched (new mail, a table changed), and Outlook done with the deferred action messages it handles
    (Corpus.deferred_done; for Outlook 97, the Inbox Assistant's extension, outlook97.deferred_actions_handled).
    The machine runs on, from one thing due to the next, until then: a transport's downloads, the extension's
    ticks."""
    from . import outlook97
    from .o97corpus_run import server_of

    done = current().deferred_done or outlook97.deferred_actions_handled
    return outlook97.until(lambda emu: server_of(emu).notifications_fetched() and done(emu),
                           "Outlook settled after the server's news")


def assistant_rules(*subjects: str):
    """A server_setup: Inbox Assistant rules in Kim's Inbox, one for each subject: "with <subject> in the subject,
    delete it", turned on, under the Inbox Assistant's provider ("MSFT:TDX Rules"). Each is written as another
    client writes a rule with a name and provider data (as tests/test_o97_real_conversion.py's rows): the real
    Inbox Assistant (EMSUIX32) writes neither PR_RULE_NAME nor PR_RULE_PROVIDER_DATA, and Outlook 97 converts none
    of its rules. The condition is a RES_CONTENT (FL_SUBSTRING | FL_IGNORECASE) on PR_SUBJECT and the action an
    OP_DELETE, in the ROP format of MS-OXCDATA 2.12 and MS-OXORULE 2.2.5."""
    def setup(server):
        from . import exstore

        rows = []
        for i, subject in enumerate(subjects):
            value = exstore.Out()
            value.u32(PR_SUBJECT), value.value(0x001E, subject)
            condition = struct.pack("<BII", 3, 0x10001, PR_SUBJECT) + bytes(value.data)
            actions = struct.pack("<H", 1) + struct.pack("<HBII", 9, exstore.OP_DELETE, 0, 0)
            rows.append({exstore.PR_RULE_PROVIDER: "MSFT:TDX Rules", exstore.PR_RULE_NAME: f"Delete {subject}",
                         exstore.PR_RULE_STATE: 1, exstore.PR_RULE_SEQUENCE: i, exstore.PR_RULE_LEVEL: 0,
                         exstore.PR_RULE_CONDITION: exstore.Encoded(condition,
                                                                    exstore.read_restriction(exstore.In(condition))),
                         exstore.PR_RULE_ACTIONS: exstore.Encoded(actions, exstore.read_actions(exstore.In(actions))),
                         exstore.PR_RULE_PROVIDER_DATA: bytes(8)})
        store = server.store(server.mailboxes[0])
        store.add_rules(store.special[exstore.SPECIAL.index("Inbox")], rows)
    return setup


def converted(subject: str) -> dict:
    """The rule Outlook 97 makes of an assistant_rules rule: its name, "with <subject> in the subject", "delete it"."""
    return {"name": f"Delete {subject}", "enabled": True, "event": "received", "elements": ["0x00CD", "0x012D"],
            "values": {"0x00CD": {"value": subject}}}


def _server_cases() -> List[Case]:
    """The Options dialog's server settings, and what the Exchange server holds: Inbox Assistant rules to convert,
    rules that conflict with the profile's, and rules uploaded to it."""
    a = RuleSpec([SENT_DIRECTLY], [DELETE_IT], name="First")
    rule_a = expected(a)
    manually = [click(OPTIONS), click(UPDATE_MANUALLY), click(IDOK)]
    automatically = [click(OPTIONS), click(UPDATE_AUTOMATICALLY), click(IDOK)]

    three = [expected(r) for r in reversed(next(c for c in _window_cases() if c.name == "Three").rules)]
    conflict = dict(starts_with="Three", server_from="")  # the server as world() starts it: no rules
    ten = [f"word{i}" for i in range(10)]
    forward_category = RuleSpec([SENT_DIRECTLY], [(0x12E, people(BOB)), (0x133, categories("Business", "Business"))],
                                name="Forward and file")
    eleven = [RuleSpec([(0xCD, words(f"word {i}"))], [DELETE_IT], name=f"Rule {i}") for i in range(11)]

    def upload(name, covers, exceptions=(), conditions=(SENT_DIRECTLY,)):
        return Case(name, "Options", covers, [RuleSpec(list(conditions), [DELETE_IT], list(exceptions), name="Upload")])

    return [
        Case("Options_ManualToAuto", "Options", "Update server: Manually, OK; then Automatically, which updates "
             "the server at once", [a], manually, options=options(update="automatically"),
             own_header={"serverUpdateMode": 2, "serverRulesOutOfDate": False}),
        Case("Options_Reopen", "Options", "Update server: Manually, OK; the Options dialog opened again and "
             "cancelled", [a], manually + [click(OPTIONS), click(IDCANCEL)],
             own_header={"serverUpdateMode": 1, "serverRulesOutOfDate": True}),
        Case("Options_OutOfDate", "Options", "Update server: Manually, a rule made and OK (the server's rules out of "
             "date); the window opened again, Automatically, OK, and the window opened again", [a],
             manually + [click(IDOK)] + RULES_WIZARD + automatically + [click(IDOK)] + RULES_WIZARD,
             own_header={"serverUpdateMode": 2, "serverRulesOutOfDate": False}),
        Case("Convert_InboxAssistant_Yes", "Options", "an Inbox Assistant rule on the server, converted: Yes to "
             "\"Would you like to convert these to Rules Wizard rules?\"", [],
             start=RULES_WIZARD + [click(CONVERT_YES), click(IDOK)], expect=[converted("alpha")],
             server_setup=assistant_rules("alpha")),
        Case("Convert_InboxAssistant_No", "Options", "an Inbox Assistant rule on the server, not converted: No",
             [a], start=RULES_WIZARD + [click(CONVERT_NO), click(IDOK)], server_setup=assistant_rules("alpha")),
        Case("Convert_InboxAssistant_DontPrompt", "Options", "an Inbox Assistant rule on the server, not "
             "converted: No and \"Do not prompt me again\"", [a],
             start=RULES_WIZARD + [click(CONVERT_NO), click(DO_NOT_PROMPT), click(IDOK)],
             server_setup=assistant_rules("alpha"), own_header={"promptToConvertInboxAssistantRules": False}),
        Case("Convert_InboxAssistant_Ten", "Options", "ten Inbox Assistant rules on the server, converted (Yes), "
             "with \"Importing Inbox Rules\" shown", [],
             start=RULES_WIZARD + [click(CONVERT_YES), click(IDOK)], expect=[converted(w) for w in ten],
             server_setup=assistant_rules(*ten)),
        Case("Server_Conflict_Client", "Options", "the profile's rules (Window_Three's, uploaded) and a server that "
             "has none: Client, which uploads them", [], start=RULES_WIZARD + [click(CONFLICT_CLIENT)], expect=three,
             **conflict),
        Case("Server_Conflict_Server", "Options", "the profile's rules (Window_Three's, uploaded) and a server that "
             "has none: Server, and Yes to \"There are no rules in your current selection. Do you wish to "
             "proceed?\": the rules for received messages go, and the one for sent messages, which isn't on the "
             "server, stays", [], start=RULES_WIZARD + [click(CONFLICT_SERVER)], expect=three[:1],
             answers={"There are no rules in your current selection": IDYES}, **conflict),
        Case("Server_Conflict_Cancel", "Options", "the profile's rules differ from the server's: Cancel, so the "
             "window doesn't open; then the Rules Wizard again, and Client", [],
             start=RULES_WIZARD + [click(IDCANCEL)] + RULES_WIZARD + [click(CONFLICT_CLIENT)], expect=three,
             **conflict),
        upload("ExceptSize_AtMostOnly_Upload", "uploaded: except if the size is at most 100 KB (at least left "
               "unset)", [(0x20C, size(None, 100))]),
        upload("ExceptSize_AtLeastOnly_Upload", "uploaded: except if the size is at least 10 KB. With At most left "
               "at 0, OK says \"Please enter an integer between 10 and 999999.\", so At most is then 999999",
               [(0x20C, Value(replace_text(2502, "10") + [click(IDOK)] + replace_text(2505, "999999") + [click(IDOK)],
                              {"minimum": 10, "maximum": 999999}))]),
        upload("ExceptDates_BeforeOnly_Upload", "uploaded: except if received before 12/31/97",
               [(0x20D, dates(None, ("12/31/97", 35795.0)))]),
        upload("ExceptDates_Both_Upload", "uploaded: except if received after 1/1/97 and before 12/31/97",
               [(0x20D, dates(("1/1/97", 35431.0), ("12/31/97", 35795.0)))]),
        upload("Dates_Feb29_2000_Upload", "uploaded: received after 2/29/2000",
               conditions=[(0xE1, dates(("2/29/2000", 36585.0), None))]),
        upload("Dates_Before1900_Upload", "uploaded: received after 1/1/1850. Before 1/1/1851 was refused first "
               "(\"Please enter a date in the 'Before' box that is after 1/1/50 .\"), so Before is then cleared",
               conditions=[(0xE1, Value(dates(("1/1/1850", -18260.0), ("1/1/1851", -17895.0)).steps
                                        + [tick_box(2805), click(IDOK)], {"hasAfter": True, "hasBefore": False,
                                                                           "after": -18260.0}))]),
        Case("People_DeletedContact_Upload", "Options", "a rule from Alice (a Contacts entry); her contact deleted "
             "before OK uploads it", [RuleSpec([(0xCB, people(ALICE))], [DELETE_IT], name="From Alice")],
             [delete_alice]),
        Case("DAM_Waiting", "Options", "Outlook started with the 0x0133 case's rule (sent directly to me, assign "
             "it to a category), which it uploaded as a client-only server rule; mail delivered while Outlook wasn't "
             "running left a deferred action message, which Outlook handles as it starts", [],
             starts_with="0x0133", server_setup=lambda server: server.deliver("kim", {**DELIVERED, PR_MESSAGE_TO_ME: True}),
             expect=[expected(next(c for c in _element_cases() if c.name == "0x0133").rules[0])]),
        Case("DAM_NotDefaultStore", "Options", "DAM_Waiting with Personal Folders the default store: the deferred "
             "action message isn't handled at start; the transport downloads the mail to Personal Folders and "
             "back-patches it, and Outlook then handles it on the downloaded copy", [],
             start=[settled()] + RULES_WIZARD, starts_with="0x0133", profile_setup=personal_folders_default,
             server_setup=lambda server: server.deliver("kim", {**DELIVERED, PR_MESSAGE_TO_ME: True}),
             expect=[expected(next(c for c in _element_cases() if c.name == "0x0133").rules[0])]),
        Case("ForwardCategory_Upload", "Options", "a client-only rule uploaded: sent directly to me, forward it to "
             "Bob and assign it to a category", [forward_category]),
        Case("Forward_ShortSubject", "Options", "Outlook started with ForwardCategory_Upload's rule; mail with the "
             "subject \"Hi\" delivered while it wasn't running left a deferred action message, and Outlook forwards "
             "it as it starts (\"FW: \" is longer than the subject)", [], starts_with="ForwardCategory_Upload",
             server_setup=lambda server: server.deliver("kim", {**DELIVERED, PR_SUBJECT: "Hi", PR_MESSAGE_TO_ME: True}),
             expect=[expected(forward_category)]),
        Case("Upload_ManyAgain", "Options", "eleven rules uploaded with OK; the window opened again, a rule renamed "
             "and OK: with more than ten rules, the upload shows \"Updating the server\" and first removes the rules "
             "the server has", eleven, [click(IDOK)] + RULES_WIZARD + rename(0, "Renamed"),
             [{**expected(eleven[-1]), "name": "Renamed"}] + [expected(r) for r in reversed(eleven[:-1])]),
        Case("Profile_PSTOnly", "Options", "a profile with no Exchange mailbox (Personal Folders only): OK has no "
             "server to update, and the server's rules are left out of date", [a], mailbox=False,
             own_header={"serverUpdateMode": 2, "serverRulesOutOfDate": True}),
    ]


# Modules with more cases, each a `cases() -> List[Case]` built from this module's helpers. They are kept apart so
# that several people (or agents) can add cases at once without editing the same file.
EXTRA_CASE_MODULES = ("o97corpus_bc", "o97corpus_df", "o97corpus_eg", "o97corpus_run", "o97corpus_fwd", "o97corpus_srv",
                      "o97corpus_file", "o97corpus_ui", "o97corpus_r3a", "o97corpus_r3b", "o97corpus_r3c",
                      "o97corpus_r3d", "o97corpus_r4x", "o97corpus_r4y",
                      "o97corpus_r4e", "o97corpus_r4f", "o97corpus_r5a", "o97corpus_r5b", "o97corpus_r5c",
                      "o97corpus_r6a", "o97corpus_r6b", "o97corpus_r6c", "o97corpus_r6d",
                      "o97corpus_r7e", "o97corpus_r7f", "o97corpus_r7g", "o97corpus_r7w")


def cases() -> List[Case]:
    """The cases of the corpus this process makes."""
    return current().cases()


def outlook97_cases() -> List[Case]:
    import importlib

    extra: List[Case] = []
    for name in EXTRA_CASE_MODULES:
        try:
            module = importlib.import_module("." + name, __package__)
        except ModuleNotFoundError as exc:
            if exc.name != f"{__package__}.{name}":
                raise
            continue
        extra += module.cases()
    return (_element_cases() + _value_cases() + _rule_cases() + _window_cases() + _option_cases()
            + _loading_cases() + _startup_cases() + _server_cases() + extra)


# ----- writing it out ----------------------------------------------------------------------------------------------

SECTIONS = {
    "Conditions": "Every condition the new-rule wizard offers, alone. `_Sent` cases are in a rule for sent messages.",
    "Actions": "Every action the new-rule wizard offers, alone. `_Sent` cases are in a rule for sent messages.",
    "Exceptions": "Every exception the new-rule wizard offers, alone. `_Sent` cases are in a rule for sent messages.",
    "Values": "Every choice and edge of each value's dialog.",
    "Rules": "A rule's name, \"Turn on this rule\", a rule for every message, and every element at once.",
    "Window": "The Rules Wizard window's own buttons, and the window opened again or at start-up on rules Outlook "
              "already holds. New puts each rule at the top of the list.",
    "Options": "The Options dialog, Import Rules, and the Exchange server: Inbox Assistant rules converted, the "
               "conflict between the profile's rules and the server's, rules uploaded, and deferred action messages. "
               "Outlook's own copy keeps the settings; the export doesn't.",
}


INTRO = ["Rules files made by Outlook 97's own Rules Wizard (`RULESWIZ.DLL` 97.04.30), run in the emulator harness "
         "(`windowsharness/o97corpus.py`). Each case is a user's steps in the wizard and its window. "
         "`Outlook97_<section>_<case>.rwz` is what Export Rules wrote, and `_Own.rwz` is Outlook 97's own copy, "
         "which OK writes. `Outlook97Corpus.json` says what was typed in for each case.", "",
         "Outlook 97 ran on real MAPI: Windows Messaging's MAPI32, Personal Folders and the Outlook Address Book, "
         "the CD's Exchange client, and `AdContac.dll` as the custom action. The forms were installed by MAPI's "
         "own form installer. Only the Exchange server is the harness's model, built from the Exchange protocol "
         "documents.", ""]


def listing(todo: Sequence[Case], manifest: dict) -> str:
    """The list of cases, for the corpus's folder."""
    corpus = current()
    out = [f"# {corpus.prefix[:7]} {corpus.prefix[7:]} corpus", ""] + list(corpus.intro)
    for section, text in corpus.sections.items():
        rows = [c for c in todo if c.section == section]
        if not rows:
            continue
        out += [f"## {section}", "", text, "", "| Case | What it covers |", "|---|---|"]
        out += [f"| `{c.name}` | {c.covers} |" for c in rows]
        out.append("")
    return "\n".join(out)


def _make(case: Case, out_dir: str, blocks: Optional[dict]) -> Tuple[str, dict]:
    """Build one case, write its files, print ok or FAIL, and return its manifest entry."""
    built = build(case, coverage=blocks)
    folder_path = os.path.join(out_dir, case.section)
    os.makedirs(folder_path, exist_ok=True)
    stem = f"{current().prefix}_{case.section}_{case.name}"
    problems = file_problems(case, built)
    if not case.corpus:
        print(f"{'FAIL' if problems else 'ok  '} {stem} (not kept)" + (f"  {problems}" if problems else ""), flush=True)
        return stem, {"problems": problems, "corpus": False, "programs": built.programs}
    if built.export is not None:
        open(os.path.join(folder_path, stem + ".rwz"), "wb").write(built.export)
    if built.own is not None:
        open(os.path.join(folder_path, stem + "_Own.rwz"), "wb").write(built.own)
    # New puts each rule at the top of the list
    rules = case.expect if case.expect is not None else [expected(r) for r in reversed(case.rules)]
    entry = {"section": case.section, "covers": case.covers, "rules": rules, "messages": built.messages,
             "problems": problems}
    if case.own_header:
        entry["ownHeader"] = case.own_header
    if case.expect_own is not None:
        entry["ownRules"] = case.expect_own
    if built.descriptions is not None:
        entry["descriptions"] = built.descriptions
    if case.ansi_code_page is not None:  # the code page of the files' strings
        entry["ansiCodePage"] = case.ansi_code_page
    if built.programs:
        entry["programs"] = built.programs
    if built.cut:
        entry["endedItself"] = built.cut
    print(f"{'FAIL' if problems else 'ok  '} {stem}" + (f"  {problems} messages {built.messages[-3:]}" if problems
                                                        else "") + (f"  ended itself: {built.cut}" if built.cut
                                                                    else ""), flush=True)
    return stem, entry


def _make_safely(case: Case, out_dir: str, blocks: Optional[dict]) -> Tuple[str, dict]:
    """_make, with an exception reported as the case's problem (FAIL and its traceback), not raised."""
    try:
        return _make(case, out_dir, blocks)
    except Exception:
        stem = f"{current().prefix}_{case.section}_{case.name}"
        problem = "raised " + traceback.format_exc()
        print(f"FAIL {stem}  {problem}", flush=True)
        return stem, {"problems": [problem], "corpus": case.corpus}
    finally:
        threads.end_parked()  # a case's threads still waiting inside a callback hold a host thread each


# One worker process's cases by name, and whether to count coverage, set up once by _start_worker.
_WORKER: dict = {}


def _start_worker(with_coverage: bool, module: str = "windowsharness.o97corpus") -> None:
    """A worker's start: the corpus of `module` (its CORPUS) picked, and its cases by name."""
    import importlib

    use(importlib.import_module(module).CORPUS)
    COUNT_STARTUP[0] = with_coverage
    _WORKER.update(by_name={c.name: c for c in cases()}, coverage=with_coverage)


def _make_in_worker(name: str, out_dir: str) -> Tuple[str, dict, Optional[dict], float]:
    """One case in a --jobs worker: its manifest entry, the blocks it ran, and how long it took."""
    blocks = {} if _WORKER["coverage"] else None
    started = time.monotonic()
    stem, entry = _make_safely(_WORKER["by_name"][name], out_dir, blocks)
    return stem, entry, blocks, time.monotonic() - started


# How long each case took last time, so that --jobs starts the slowest first: with the cases dealt out in order, one
# long case started last keeps the run going after every other worker has finished.
TIMINGS = os.path.join(CACHE_DIR, "o97corpus-timings.json")


def _read_timings() -> Dict[str, float]:
    try:
        with open(current().timings) as f:
            return json.load(f)
    except (OSError, ValueError):
        return {}


def _slowest_first(todo: List[Case], timings: Dict[str, float]) -> List[Case]:
    """The cases in the order --jobs starts them: those not timed before, then the rest, slowest first."""
    return sorted(todo, key=lambda c: -timings.get(c.name, float("inf")))


def _make_in_parallel(todo: List[Case], out_dir: str, jobs: int, blocks: Optional[dict]) -> Dict[str, dict]:
    """Build the cases in `jobs` worker processes. Each worker takes the next case when it finishes one, slowest
    first by the last run's timings (cases not timed before go first), and the run prints its progress every 5%."""
    import multiprocessing
    from concurrent.futures import ProcessPoolExecutor, as_completed

    timings = _read_timings()
    order = _slowest_first(todo, timings)
    manifest: Dict[str, dict] = {}
    step = max(1, len(order) // 20)
    with ProcessPoolExecutor(jobs, mp_context=multiprocessing.get_context("spawn"), initializer=_start_worker,
                             initargs=(blocks is not None, current().module)) as pool:
        futures = {pool.submit(_make_in_worker, c.name, out_dir): c.name for c in order}
        for done, future in enumerate(as_completed(futures), 1):
            stem, entry, case_blocks, seconds = future.result()
            manifest[stem] = entry
            timings[futures[future]] = round(seconds, 1)
            for address, n in (case_blocks or {}).items():
                blocks[address] = max(blocks.get(address, 0), n)
            if done % step == 0 or done == len(order):
                print(f"progress: {done} of {len(order)} cases ({100 * done // len(order)}%)", flush=True)
    os.makedirs(os.path.dirname(current().timings), exist_ok=True)
    with open(current().timings, "w") as f:
        json.dump(timings, f, indent=0, sort_keys=True)
    return manifest


def _outlook97_world(*args, **kwargs):
    return _new_world(*args, **kwargs)


OUTLOOK97 = Corpus(
    prefix="Outlook97", module="windowsharness.o97corpus", new_world=_outlook97_world, rules_file=RULES_FILE,
    rules_wizard=RULES_WIZARD, wizard_module="RULESWIZ.DLL", wizard_range=text_section, offered=_ruleswiz_offered,
    value_point=_ruleswiz_value_point, file_dialog=_common_file_dialog, first_page=_ruleswiz_first_page,
    cases=outlook97_cases, timings=TIMINGS, intro=INTRO, sections=SECTIONS)
CORPUS = OUTLOOK97


def main(argv=None, corpus: Optional[Corpus] = None) -> int:
    """Make the corpus (Outlook 97's, or `corpus`)."""
    if corpus is not None:
        use(corpus)
    parser = argparse.ArgumentParser(description=__doc__.split("\n\n")[0])
    parser.add_argument("--out", required=True)
    parser.add_argument("--only", nargs="*")
    parser.add_argument("--coverage", help="write the blocks of the Rules Wizard's code that ran to this file (JSON)")
    parser.add_argument("--jobs", type=int, default=1, help="build the cases in this many processes at once")
    parser.add_argument("--case-seconds", type=float,
                        help="stop a case that runs longer than this, as FAIL (0: no limit; default: the corpus's)")
    args = parser.parse_args(argv)
    if args.case_seconds is not None:  # the --jobs workers inherit it
        os.environ["WINDOWSHARNESS_CASE_SECONDS"] = str(args.case_seconds) if args.case_seconds else "0"
    blocks = {} if args.coverage else None
    COUNT_STARTUP[0] = blocks is not None
    todo = [c for c in cases() if not args.only or c.name in args.only]
    names = [c.name for c in todo]
    assert len(set(names)) == len(names), "case names must be unique"
    manifest: Dict[str, dict] = {}
    if args.jobs > 1 and len(todo) > 1:
        manifest = _make_in_parallel(todo, args.out, args.jobs, blocks)
    else:
        for case in todo:
            stem, entry = _make_safely(case, args.out, blocks)
            manifest[stem] = entry
    failed = [stem for stem, entry in manifest.items() if entry["problems"]]
    manifest = {stem: entry for stem, entry in manifest.items() if entry.get("corpus", True)}
    todo = [c for c in todo if c.corpus]
    if not args.only:
        with open(os.path.join(args.out, f"{current().prefix}Corpus.json"), "w", encoding="utf-8") as out:
            json.dump(manifest, out, indent=1, ensure_ascii=False, sort_keys=True)
            out.write("\n")
        with open(os.path.join(args.out, f"{current().prefix}Corpus.md"), "w", encoding="utf-8") as out:
            out.write(listing(todo, manifest))
    if blocks is not None:
        with open(args.coverage, "w") as out:
            json.dump({"blocks": {str(a): n for a, n in blocks.items()}}, out)
    started: Dict[str, List[str]] = {}
    for stem, entry in manifest.items():
        for program in entry.get("programs", ()):
            key = f"{program['file'] or program['command']} ({'ran' if program['ran'] else 'not run'})"
            started.setdefault(key, []).append(stem)
    for key, stems in sorted(started.items()):
        print(f"started {key}: {len(stems)} cases, e.g. {stems[0]}")
    print(f"{len(names) - len(failed)} of {len(names)} cases made")
    return 1 if failed else 0


if __name__ == "__main__":
    # Run as the package's module, not as __main__: the extra case modules import windowsharness.o97corpus, and a second
    # copy of this module would build a second world (and --jobs's workers would load this file twice).
    from windowsharness import o97corpus

    sys.exit(o97corpus.main())
