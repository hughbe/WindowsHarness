"""Outlook 98's third round (o98corpus_r3): its rules files. Export Rules and Import Rules with their file dialogs,
saves that fail, rules files that end early, have a version stamp Outlook 98 doesn't know or aren't rules files, and
how the name of Outlook's own file is made from the profile's.

Outlook 98 opens the file it saves with CreateFile(GENERIC_READ | GENERIC_WRITE, FILE_SHARE_READ | FILE_SHARE_DELETE,
CREATE_ALWAYS) and writes each field with a WriteFile of its own. Before it opens its own file, to read it or to save
it, it copies the profile's file in the Windows folder, where Outlook 97 keeps it, to its own folder unless a file is
there already (CopyFile with bFailIfExists, 0x6E4547A4).
"""

from __future__ import annotations

import struct
from dataclasses import replace
from typing import Callable, List

from . import o97corpus as c, o97corpus_bc as bc
from .o97corpus import (Case, DELETE_IT, EXPORT_RULES, IMPORT_RULES, OPTIONS, RuleSpec, SENT_DIRECTLY, click, expected,
                        keys, people, words)
from .o97corpus_bc import IDNO, messages_shown, no_message
from .o97corpus_eg import file_is, put_file
from .o97corpus_file import closes, copy_file, device_profile, every, holds_open, read_only
from .o97corpus_r6a import (both, disk_full, export_starts, file_size, kept_file, locks, remember_start, space_freed,
                            unlocks)
from .o98corpus import FILE_NAME, RULES_FILE
from .o98corpus_r3 import NET_FOLDERS, W, noting, remember

FIRST = RuleSpec([SENT_DIRECTLY], [DELETE_IT], name="First")
SECOND = RuleSpec([(0xCD, words("budget"))], [DELETE_IT], name="Second")
THIRD = RuleSpec([(0xCB, people(c.BOB))], [DELETE_IT], name="Third")
THREE = [FIRST, SECOND, THIRD]
IMPROPER = "The file you are trying to import has an improper format. No rules were added."
SAVED = "C:\\SAVED.RWZ"
OUTLOOK_FOLDER = RULES_FILE.rsplit("\\", 1)[0]
WINDOWS_FILE = "C:\\WINDOWS\\OUTLOOK.RWZ"  # where Outlook 97 keeps the rules of the profile "Outlook"


def listed(specs) -> List[dict]:
    """What the window lists after the rules were made in this order: each new one goes to the top."""
    return [expected(r) for r in reversed(specs)]


# ----- steps ---------------------------------------------------------------------------------------------------------

def path_typed(path: str) -> List[Callable]:
    """In an Office file dialog: `path` typed into File name over what it holds, then Enter."""
    return c.replace_text(FILE_NAME, path) + [keys(c.ENTER)]


def dialog(button: int, *steps: Callable) -> List[Callable]:
    """Options, the button that opens a file dialog, `steps` in it, and the Options dialog's Cancel."""
    return [click(OPTIONS), click(button), *steps, click(c.IDCANCEL)]


def changed(path: str, change: Callable[[bytes], bytes]):
    """A step (or a profile_setup): the file `path` rewritten as `change(its bytes)`."""
    def step(emu):
        emu.files[path.upper()] = bytearray(change(bytes(emu.files[path.upper()])))
    return step


def moved(source: str, target: str):
    """A step (or a profile_setup): the file at `source` moved to `target`."""
    def step(emu):
        emu.files[target.upper()] = emu.files.pop(source.upper())
    return step


def keep_now(path: str):
    """A profile_setup: the file `path` as it is now kept with the case's note (o98corpus_r3.write_note), for
    OutlookRulesReader's tests of what its library does with it."""
    def step(emu):
        remember(emu, damaged=bytes(emu.files[path.upper()]))
    return step


keep = keep_now  # the same as a step


def shown_window(emu) -> List[str]:
    """The text of the active window and of each control in it."""
    from . import user32

    windows, active = user32.windows(emu), user32.GetActiveWindow(emu)

    def under(hwnd: int) -> bool:
        while hwnd in windows and hwnd != active:
            hwnd = windows[hwnd].parent
        return hwnd == active
    return [win.text.decode("cp1252", "replace") for hwnd, win in windows.items() if win.text and under(hwnd)]


# Outlook 97's Back_Conditions ("sent directly to me", "delete it", named "Plain<tab>Build as I go"), as its Export
# Rules wrote it (no header) and as its own copy (version 970102).
OUTLOOK_97_EXPORT = bytes.fromhex(
    "010013506c61696e094275696c64206173204920676f0100000000000000000000000400ffff00000c004352756c65456c65"
    "6d656e74900100000100000000000000010000000180640000000100000000000000010000000180c8000000000000000180"
    "2d01000000000000")
OUTLOOK_97_OWN = bytes.fromhex(
    "76cd0e000000000000000000000000000000000000000000020000000100000001000000010013506c61696e094275696c64"
    "206173204920676f0100000000000000010000000400ffff00000c004352756c65456c656d656e7490010000010000000000"
    "0000010000000180640000000100000000000000010000000180c80000000000000001802d01000000000000000000000000"
    "0000c9451800201fe14000000000")


# ----- damaged files ---------------------------------------------------------------------------------------------------

STAMP_LAST = 970812  # Outlook 98's own version stamp
COUNT_AT = 36  # the G1 header at 970812: the WORD that counts the rules


def stamped(version: int):
    return lambda data: struct.pack("<I", version) + data[4:]


def one_more_rule(data: bytes, more: int = 1) -> bytes:
    count = struct.unpack_from("<H", data, COUNT_AT)[0]
    return data[:COUNT_AT] + struct.pack("<H", count + more) + data[COUNT_AT + 2:]


def cut_after(text: bytes, more: int):
    """The file cut `more` bytes after where `text` first ends."""
    return lambda data: data[:data.index(text) + len(text) + more]


# Each damage: its name, what it is, the change, and what Outlook 98 makes of the file. Import doesn't read the footer,
# so it adds the rules of a file damaged only there (FOOTER), which Outlook refuses as its own file.
REFUSED, ADDED, NOTHING, FOOTER = "refused", "added", "nothing", "footer"
BAD_SCHEMA = "There was an error reading your rules: bad schema"
DAMAGE = [
    ("Empty", "of 0 bytes", lambda data: b"", REFUSED),
    ("Text", "that holds text", lambda data: b"These are not rules.\r\n", REFUSED),
    ("CutHeader", "cut after 20 bytes, in the header", lambda data: data[:20], REFUSED),
    ("CutNoRules", "cut after the count of rules", lambda data: data[:COUNT_AT + 2], REFUSED),
    ("CutRule", "cut in the last rule's elements", cut_after(b"First", 40), REFUSED),
    ("CutName", "cut in the last rule's name", lambda data: data[:data.index(b"First") + 2], REFUSED),
    ("CutFooter", "without its last 20 bytes, the whole footer", lambda data: data[:-20], FOOTER),
    ("CutLast4", "without its last 4 bytes", lambda data: data[:-4], FOOTER),
    ("Trailing", "with 11 more bytes after its end", lambda data: data + b"extra bytes", ADDED),
    ("CountOver", "whose count of rules is one too many", one_more_rule, FOOTER),
    ("CountUnder", "whose count of rules is one too few", lambda data: one_more_rule(data, -1), FOOTER),
    ("Stamp0", "with the version stamp 0", stamped(0), NOTHING),
    ("Stamp960705", "with the version stamp 960705, one below the first Outlook 98 takes", stamped(960705), REFUSED),
    ("Stamp970813", "with the version stamp 970813, one above Outlook 98's own", stamped(970813), REFUSED),
    ("Stamp1000000", "with the version stamp 1000000, Outlook 2002's", stamped(1000000), REFUSED),
    ("Stamp970102", "with the version stamp changed to 970102, Outlook 97's, and the rest as Outlook 98 wrote it",
     stamped(970102), REFUSED),
]


# ----- cases ---------------------------------------------------------------------------------------------------------

def add_to(cases: List[Case]):
    def add(name, covers, rules, window, expect=None, answers=None, check=None, **more):
        cases.append(Case(name, "Files", covers, rules, window, expect, answers=answers or {}, check=check, **more))
    return add


REPLACE = "already exists. Do you want to replace the existing file?"
FULL, HELD, READONLY = "C:\\FULL.RWZ", "C:\\HELD.RWZ", "C:\\READONLY.RWZ"
ESCAPE = [keys(27)]
LONG = RuleSpec([(0xCD, words("w" * 255))], [DELETE_IT], name="Long " + "N" * 195)
COPIES = 7  # with them, the export and Outlook's own copy are each over 4096 bytes


def dialog_to_front(emu) -> None:
    """A step: when no window of Outlook's is active, a click in the dialog on top. Outlook disables the dialog itself
    around the message that a file couldn't be written, so when the message closes Windows has no window of Outlook's
    to give the activation to (user32.modal_box_closed), and the user clicks the dialog."""
    from . import user32

    if not user32.GetActiveWindow(emu):
        windows = user32.windows(emu)
        dialog = [h for h, w in windows.items() if w.cls.name == "#DIALOG" and w.visible and w.enabled
                  and w.text in (b"Options", b"Rules Wizard")]
        if dialog:
            user32.click(emu, dialog[-1], 2, 2)


def leave_dialog(emu) -> None:
    """A step: Escape in the file dialog when it is still open."""
    from . import user32

    if not user32.GetActiveWindow(emu):
        dialog_to_front(emu)
    elif c.has_control(emu, FILE_NAME):
        emu.on_idle.steps[0:0] = ESCAPE + [leave_dialog]


def absent(path: str):
    def check(emu, built) -> List[str]:
        return [f"{path} is there"] if path.upper() in emu.files else []
    return check


def export_cases() -> List[Case]:
    cases: List[Case] = []
    add = add_to(cases)
    title = noting("dialog", shown_window)
    add("Export_Cancel", "Export Rules and Cancel in its file dialog: nothing is written", [FIRST],
        dialog(EXPORT_RULES, title, *ESCAPE), check=no_message(""))
    add("Export_NoExtension", "Export Rules to a name without an extension: .rwz is added", [FIRST],
        dialog(EXPORT_RULES, *path_typed("C:\\PLAIN")), check=every(file_is("C:\\PLAIN.RWZ", same_as_export=True), absent("C:\\PLAIN")))
    add("Export_OtherExtension", "Export Rules to a name with the extension .txt: .rwz is added", [FIRST],
        dialog(EXPORT_RULES, *path_typed("C:\\RULES.TXT")), check=file_is("C:\\RULES.TXT.RWZ", same_as_export=True))
    add("Export_Overwrite_Yes", "Export Rules over a file that is there: asks, Yes", [FIRST],
        [put_file(SAVED, b"old")] + dialog(EXPORT_RULES, *path_typed(SAVED)), answers={REPLACE: c.IDYES},
        check=every(messages_shown(REPLACE), file_is(SAVED, same_as_export=True)))
    add("Export_Overwrite_No", "Export Rules over a file that is there: asks, No, which goes back to the file dialog, "
        "and Cancel", [FIRST], [put_file(SAVED, b"old")] + dialog(EXPORT_RULES, *path_typed(SAVED), title, leave_dialog),
        answers={REPLACE: IDNO}, check=every(messages_shown(REPLACE), file_is(SAVED, b"old")))
    add("Export_ReadOnly", "Export Rules over a read-only file", [FIRST],
        [put_file(READONLY, b"old", read_only=True)] + dialog(EXPORT_RULES, *path_typed(READONLY), leave_dialog),
        answers={REPLACE: c.IDYES}, check=file_is(READONLY, b"old"))
    add("Export_HeldOpen", "Export Rules over a file another program has open for reading, sharing only reading",
        [FIRST], [put_file(HELD, b"old"), holds_open(HELD, access=1, share=1)]
        + dialog(EXPORT_RULES, *path_typed(HELD), leave_dialog) + [closes(HELD)], answers={REPLACE: c.IDYES},
        check=every(file_is(HELD, b"old"), messages_shown("it is read-only or someone else has it open.")))
    add("Export_MissingFolder", "Export Rules to a folder that isn't there", [FIRST],
        dialog(EXPORT_RULES, *path_typed("C:\\NOWHERE\\A.RWZ"), leave_dialog),
        check=every(absent("C:\\NOWHERE\\A.RWZ"), messages_shown("isn't accessible")))
    add("Export_DiskFull", "Export Rules on a full disk; then room is made", [FIRST],
        [disk_full(0)] + dialog(EXPORT_RULES, *path_typed(FULL), leave_dialog) + [space_freed], check=file_size(FULL, 0))
    add("Export_DiskFull_CutShort", f"a rule and {COPIES} copies (over 4096 bytes) exported with room for one "
        "cluster: the file ends with the last field that fits", [LONG], c.press(0, c.COPY) * COPIES + [disk_full(4096)]
        + dialog(EXPORT_RULES, *path_typed(FULL), leave_dialog) + [space_freed], long_and_copies(),
        check=export_starts(FULL, 4094))
    return cases


def import_cases() -> List[Case]:
    cases: List[Case] = []
    add = add_to(cases)
    save = c.export_to(SAVED)
    two = [FIRST, SECOND]
    title = noting("dialog", shown_window)
    add("Import_Cancel", "Import Rules and Cancel in its file dialog", [FIRST], dialog(IMPORT_RULES, title, *ESCAPE),
        check=no_message(""))
    add("Import_Missing", "Import Rules from a name that isn't there", [FIRST],
        dialog(IMPORT_RULES, *path_typed("C:\\NOTHERE.RWZ"), title, leave_dialog))
    add("Import_MissingFolder", "Import Rules from a folder that isn't there", [FIRST],
        dialog(IMPORT_RULES, *path_typed("C:\\NOWHERE\\A.RWZ"), leave_dialog), check=messages_shown("isn't accessible"))
    add("Import_ReadOnly", "Import Rules from a read-only file", two, save + [read_only(SAVED)]
        + dialog(IMPORT_RULES, *path_typed(SAVED), leave_dialog) + [read_only(SAVED, False)], listed(two) * 2, check=no_message(""))
    add("Import_HeldOpen", "Import Rules from a file another program has open for writing, sharing only reading",
        two, save + [holds_open(SAVED, access=3, share=1)] + dialog(IMPORT_RULES, *path_typed(SAVED), leave_dialog)
        + [closes(SAVED)], listed(two), check=messages_shown(IMPROPER))
    add("Import_HeldOpen_Alone", "Import Rules from a file another program has open, sharing nothing", two,
        save + [holds_open(SAVED, access=3, share=0)] + dialog(IMPORT_RULES, *path_typed(SAVED), leave_dialog)
        + [closes(SAVED)], listed(two), check=messages_shown(IMPROPER))
    add("Import_ByteLocked", "Import Rules from a file whose first 16 bytes another program has locked", two,
        save + [locks(SAVED, 0, 16)] + dialog(IMPORT_RULES, *path_typed(SAVED), leave_dialog) + [unlocks(SAVED)],
        listed(two), check=messages_shown(IMPROPER))
    add("Import_OwnCopy", "Import Rules from Outlook's own copy of the rules, saved with OK: `#NET FOLDERS#` comes "
        "in with them", two, [click(c.IDOK), copy_file(RULES_FILE, SAVED)] + W
        + dialog(IMPORT_RULES, *path_typed(SAVED), leave_dialog), listed(two) * 2)
    plain = [{"name": "Plain", "enabled": True, "event": "received",
              "elements": ["0x00C8", "0x012D"], "values": {}}]
    for name, what, data in (("Outlook97", "Outlook 97's Export Rules wrote (Outlook 97's corpus's Back_Conditions)", OUTLOOK_97_EXPORT),
                             ("Outlook97Own", "Outlook 97 saved as its own rules file", OUTLOOK_97_OWN)):
        add(f"Import_{name}", f"Import Rules from a file {what}", [FIRST],
            [put_file(SAVED, data)] + dialog(IMPORT_RULES, *path_typed(SAVED), leave_dialog), listed([FIRST]) + plain)
    for name, what, change, outcome in DAMAGE:
        check = messages_shown(IMPROPER) if outcome == REFUSED else no_message("")
        rules = listed(two)
        if outcome in (ADDED, FOOTER):  # the imported rules go to the end
            rules = rules + (rules[:1] if name == "CountUnder" else rules)
        if name == "CountOver":  # the third rule is read from the footer's bytes
            rules = rules + [{"name": "", "enabled": False, "event": "received", "elements": [], "values": {}}]
        add(f"Import_{name}", f"two rules exported, and Import Rules from the file {what}", two,
            save + [changed(SAVED, change), keep(SAVED)] + dialog(IMPORT_RULES, *path_typed(SAVED), leave_dialog), rules,
            check=check)
    return cases


NOT_SAVED = "The operation failed. An object could not be found."


def unsaved(emu, built) -> List[str]:
    """A check: OK said it couldn't save, and Outlook's rules file is what it was (remember_start)."""
    return messages_shown(NOT_SAVED)(emu, built) + kept_file(RULES_FILE)(emu, built)


def save_cases() -> List[Case]:
    cases: List[Case] = []
    add = add_to(cases)
    renamed = [expected(FIRST) | {"name": "Renamed"}]
    again = [click(c.IDOK)] + W + c.rename(0, "Renamed")
    kept = listed([FIRST])
    add("Save_ReadOnly", "a rule, OK; Outlook's rules file made read-only, the window opened again, the rule renamed, "
        "and OK", [FIRST], [click(c.IDOK), read_only(RULES_FILE), remember_start(RULES_FILE)] + W + c.rename(0, "Renamed"),
        renamed, expect_own=kept, check=unsaved)
    for name, what, access, share in (
            ("HeldOpen", "open for reading, sharing only reading", 1, 1),
            ("HeldOpen_Alone", "open, sharing nothing", 3, 0),
            ("HeldOpen_Shared", "open for reading, sharing reading and writing", 1, 3)):
        works = share == 3
        add(f"Save_{name}", f"as Save_ReadOnly, with the file {what} in another program", [FIRST],
            [click(c.IDOK), holds_open(RULES_FILE, access=access, share=share), remember_start(RULES_FILE)] + W
            + c.rename(0, "Renamed"), renamed, expect_own=renamed if works else kept,
            check=no_message("") if works else unsaved)
    add("Save_DiskFull_First", "a rule, and the first OK on a full disk: the file Outlook made as it started, with only "
        "`#NET FOLDERS#`, already has the one cluster the rule needs", [FIRST], [], options=[disk_full(0)],
        check=no_message(""))
    add("Save_DiskFull_Rewrite", "a rule, OK; the rule renamed on a full disk, and OK: the new copy needs no more "
        "clusters than the old one", [FIRST], again, renamed, options=[disk_full(0)], check=no_message(""))
    add("Save_DiskFull_Grows", f"a rule, OK; copied {COPIES} times (over 4096 bytes), the disk filled up, and OK: the "
        "file is cut short and the window stays open; room made, and the rules exported", [LONG],
        [click(c.IDOK)] + W + c.press(0, c.COPY) * COPIES
        + [disk_full(0), click(c.IDOK), dialog_to_front, noting("window", shown_window), noting("size", own_size),
           keep(RULES_FILE), space_freed], shifted(long_and_copies()),
        expect_own=shifted(long_and_copies(), saved=True), check=messages_shown(ACCESS_DENIED))
    second_off = [expected(SECOND) | {"enabled": False}, expected(FIRST) | {"name": "Renamed"}]
    add("Save_ReadOnly_Again", "two rules, the second turned off, OK; Outlook's rules file made read-only, the "
        "window opened again, the first rule renamed and OK, which can't save; the file made writable and the rules exported and saved", [FIRST, replace(SECOND, on=False)],
        [click(c.IDOK), read_only(RULES_FILE)] + W + c.rename(1, "Renamed")
        + [click(c.IDOK), dialog_to_front, noting("window", shown_window), read_only(RULES_FILE, False)],
        shifted(second_off), expect_own=shifted(second_off, saved=True), check=messages_shown(NOT_SAVED))
    return cases


ACCESS_DENIED = ("Access is denied. Make sure the disk is not full or write-protected and that the file is not being "
                 "used.")


def shifted(rules: List[dict], saved: bool = False) -> List[dict]:
    """What the window holds after OK couldn't save `rules`. Outlook put its own rule `#NET FOLDERS#` at the top of its
    list for the save and left it there, but the list box's boxes stay as they were: Outlook's next Export or OK reads
    each rule's box from the row of the rule before it, and the last one's from a row that isn't there
    (LB_GETITEMDATA gives LB_ERR), which it saves as Enabled 3. In its own copy (`saved`) its rule is off as usual."""
    on = [r["enabled"] for r in rules]
    return ([NET_FOLDERS | {"enabled": not saved and on[0]}]
            + [r | {"enabled": was} for r, was in zip(rules, on[1:])] + [rules[-1] | {"enabled": True, "enabledValue": 3}])


def own_size(emu) -> int:
    return len(emu.files.get(RULES_FILE.upper(), b""))


def long_and_copies() -> List[dict]:
    return [expected(LONG)] + [expected(LONG) | {"name": "Copy of " + LONG.name, "enabled": False}] * COPIES


def on_conflict(button: int):
    """A step: `button` in "Rules created in this profile conflict with rules on the server", when the Rules Wizard
    asks it as it opens."""
    def step(emu):
        asked = any("conflict with" in text for text in shown_window(emu))
        remember(emu, conflict=asked)
        if asked:
            emu.on_idle.steps[0:0] = [click(button)]
    return step


def startup_cases() -> List[Case]:
    from .o97corpus import CONFLICT_CLIENT
    from .o97corpus_run import arrive

    cases: List[Case] = []
    add = add_to(cases)
    add("Two", "two rules saved with OK, for the cases Outlook starts with them in", [FIRST, SECOND], [])
    first, second = listed([FIRST]), listed([FIRST, SECOND])
    third = listed([THIRD])
    before = [c.settled(), noting("messages_at_start", lambda emu: list(emu.messages)),
              noting("own_at_start", lambda emu: emu.files.get(RULES_FILE.upper()))]

    def started(name, what, setup, kept: bool, own=None, check=None, **more):
        """Outlook started with Two's rules file changed by `setup`; the window opened (Client if it asks about a
        conflict), a rule made, and OK."""
        add(f"Startup_{name}", f"Outlook started with the rules file of Two {what}; then a rule and OK", [THIRD], [],
            third + second if kept else third, expect_own=own, starts_with="Two", profile_setup=setup, check=check,
            start=before + W + [noting("window", shown_window), on_conflict(CONFLICT_CLIENT)], **more)

    def gone(emu):
        emu.files.pop(RULES_FILE.upper(), None)
    started("Missing", "gone", gone, False)
    started("Missing_NoServerRules", "gone, and no rules on the server", gone, False, server_from="")
    started("ReadOnly", "read-only", both(read_only(RULES_FILE), remember_start(RULES_FILE)), True, second,
            check=unsaved)
    started("HeldOpen", "open for reading and writing in another program, which shares both",
            both(holds_open(RULES_FILE, access=3, share=3), remember_start(RULES_FILE)), False, second,
            check=unsaved)
    started("HeldOpen_Alone", "open in another program that shares nothing",
            both(holds_open(RULES_FILE, access=3, share=0), remember_start(RULES_FILE)), False, second,
            check=unsaved)
    for name, what, change, outcome in DAMAGE:
        started(name, what, both(changed(RULES_FILE, change), keep_now(RULES_FILE)), outcome == ADDED,
                check=no_message("") if outcome == ADDED else messages_shown(BAD_SCHEMA))
    add("Startup_Text_Mail", "Outlook started with text in place of its rules file, and mail arriving before the Rules "
        "Wizard opens: when Outlook says it can't read the rules", [THIRD], [], third, starts_with="Two",
        profile_setup=changed(RULES_FILE, lambda data: b"These are not rules.\r\n"),
        start=[c.settled(), arrive("Lunch plans"), noting("messages_after_mail", lambda emu: list(emu.messages)),
               noting("own_after_mail", lambda emu: emu.files.get(RULES_FILE.upper()))] + W
        + [on_conflict(CONFLICT_CLIENT)], check=messages_shown(BAD_SCHEMA))
    plain = [{"name": "Plain", "enabled": True, "event": "received",
              "elements": ["0x00C8", "0x012D"], "values": {}}]

    def outlook_97(own_too: bool):
        def setup(emu):
            if not own_too:
                gone(emu)
            put_file(WINDOWS_FILE, OUTLOOK_97_OWN)(emu)
        return setup
    add("Startup_Outlook97File", "Outlook started with no rules file of its own and Outlook 97's rules file in the "
        "Windows folder: Outlook 98 copies it to its own folder and reads it; then a rule and OK", [THIRD], [], third + plain,
        starts_with="Two", server_from="", profile_setup=outlook_97(False),
        start=before + W + [noting("window", shown_window), on_conflict(CONFLICT_CLIENT)], check=file_is(WINDOWS_FILE, OUTLOOK_97_OWN))
    add("Startup_Outlook97File_BesideOwn", "the same with its own rules file there too: Outlook 97's isn't used",
        [THIRD], [], third + second, starts_with="Two", profile_setup=outlook_97(True),
        start=before + W + [noting("window", shown_window), on_conflict(CONFLICT_CLIENT)], check=file_is(WINDOWS_FILE, OUTLOOK_97_OWN))
    return cases


def profile_cases() -> List[Case]:
    cases: List[Case] = []
    add = add_to(cases)

    def saved_in(file: str):
        """A check: OK saved the rules to `file` in Outlook's folder, and no other rules file is there. It is then
        the case's own copy."""
        def check(emu, built) -> List[str]:
            there = [path.rsplit("\\", 1)[1] for path in emu.files if path.endswith(".RWZ") and "MICROSOFT" in path]
            built.own = bytes(emu.files.get(f"{OUTLOOK_FOLDER}\\{file}".upper(), b"")) or None
            return [] if there == [file.upper()] else [f"rules files {there}, not {file}"]
        return check
    for name, profile, file, what in (
            ("Punctuation", "Mr. Smith, Jr.", "Mr  Smith  Jr .RWZ", "each . and , replaced with a space"),
            ("Forbidden", 'A"B*C/D:E<F>G?H|I+J-K', "A B C D E F G H I+J-K.RWZ", "each character a file name can't hold "
             "replaced with a space, and + and - kept"),
            ("COM1", "COM1", "COM_.RWZ", "a device name's last character replaced with _"),
            ("NUL", "NUL", "NU_.RWZ", "a device name's last character replaced with _"),
            ("LPT1Colon", "LPT1:", "LPT1_.RWZ", "a device name's last character, a colon, replaced with _"),
            ("CON", "CON", "CO_.RWZ", "a device name's last character replaced with _"),
            ("SmallNul", "nul", "nul.RWZ", "the device names are tested in capitals"),
            ("Long", "P" * 64, "P" * 64 + ".RWZ", "64 characters, the longest MAPI takes")):
        add(f"Profile_{name}", f"a rule, in a profile named \"{profile}\": the rules file is {file} ({what})", [FIRST],
            [], profile_setup=device_profile(profile), check=saved_in(file))

    def two_files(emu, built) -> List[str]:
        built.own = bytes(emu.files.get(f"{OUTLOOK_FOLDER}\\SECOND.RWZ", b"")) or None
        return kept_file(RULES_FILE)(emu, built) + ([] if built.own else ["SECOND.RWZ wasn't written"])
    add("Profile_Two", "Outlook started in a second profile of a user whose first profile has rules: the second has "
        "none, and its rules are saved in a file of its own", [THIRD], [], starts_with="Two", server_from="",
        profile_setup=both(device_profile("Second"), remember_start(RULES_FILE)), check=two_files)
    return cases


def cases() -> List[Case]:
    return export_cases() + import_cases() + save_cases() + startup_cases() + profile_cases()
