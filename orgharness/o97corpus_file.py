"""Outlook 97 corpus cases for loading and saving rules files: Outlook started with its rules file missing, with a
template folder in it, or with no rule that runs on arriving mail; Import and Export of long strings, large files,
files another program has open and files with no rules; Outlook's own copy read-only; File > Exit; and a profile
whose name is a device name.

Each case is a user's steps in Outlook 97's own Rules Wizard, as o97corpus's cases are; see that module for the world
the cases run in and how they are written out. Another program holding a file open is the machine's table of open
files (winapi.file_opens) with an entry for a process that isn't Outlook's.
"""

from __future__ import annotations

import struct
from typing import Callable, List, Optional, Tuple

from . import user32
from .o97corpus import (ALT, DELETE, ESC, DELETE_IT, EXPORT_RULES, FIRST_EXPORT, IDCANCEL, IDOK, MAILBOX_PATH, OPTIONS,
                        IDYES, RULES_FILE, RULES_WIZARD, SENT_DIRECTLY, WINDOW_DESCRIPTION, Built, Case, RuleSpec,
                        answer_file_dialog, click, click_text, expected, export_to, folder, import_from, keys, press,
                        rename, replace_text, same_as_first_export, toggle, words)
from .o97corpus_eg import export_dialog, file_is, save_as

OTHER_PROGRAM = 0x7777  # the process id of a program other than Outlook, for the files it holds open


def holds_open(path: str, access: int = 3, share: int = 0):
    """A step: another program opens `path` with `access` (FILE_SHARE_* bits: 1 read, 2 write) sharing `share` with
    others (0: none, as CreateFile with dwShareMode 0)."""
    def step(emu):
        from . import filesystem, winapi

        winapi.file_opens(emu).setdefault(filesystem.full_path(emu, path), []).append(
            (OTHER_PROGRAM, 0, access, share))
    return step


def closes(path: str):
    """A step: the other program closes `path`."""
    def step(emu):
        from . import filesystem, winapi

        opens = winapi.file_opens(emu).get(filesystem.full_path(emu, path), [])
        opens[:] = [entry for entry in opens if entry[0] != OTHER_PROGRAM]
    return step


def copy_file(source: str, target: str):
    """A step: a copy of `source` made at `target` (as the user copies it in Explorer)."""
    def step(emu):
        emu.files[target.upper()] = bytearray(emu.files[source.upper()])
    return step


def read_only(path: str, on: bool = True):
    """A step: the file's read-only attribute set (or cleared), as its Properties in Explorer set it."""
    def step(emu):
        from . import filesystem

        attributes = filesystem._attributes(emu)
        full = filesystem.full_path(emu, path)
        if on:
            attributes[full] = attributes.get(full, 0) | filesystem.FILE_ATTRIBUTE_READONLY
        else:
            attributes[full] = attributes.get(full, 0) & ~filesystem.FILE_ATTRIBUTE_READONLY
    return step


def every(*checks: Callable):
    def check(emu, built: Built) -> List[str]:
        return [p for c in checks for p in c(emu, built)]
    return check


def shown(*fragments: str):
    """A check: Outlook showed a message with each piece of text."""
    def check(emu, built: Built) -> List[str]:
        return [f"no message with {f!r}: {built.messages}" for f in fragments
                if not any(f in m for m in built.messages)]
    return check


def not_shown(*fragments: str):
    def check(emu, built: Built) -> List[str]:
        return [f"a message with {f!r}: {built.messages}" for f in fragments if any(f in m for m in built.messages)]
    return check


def file_holds(path: str, *pieces: bytes, absent: tuple = ()):
    """A check: the file `path` holds each piece of bytes, and none of `absent`."""
    def check(emu, built: Built) -> List[str]:
        data = emu.files.get(path.upper())
        if data is None:
            return [f"{path} wasn't written"]
        data = bytes(data)
        return ([f"{path} lacks {p!r}" for p in pieces if p not in data]
                + [f"{path} holds {p!r}" for p in absent if p in data])
    return check


def rule_header(data: bytes, index: int = 0) -> Tuple[str, int, int, int]:
    """An export's (G0) rule `index`: its name, Enabled, RunError and ServerRule. Only for rules with no elements
    before it that this doesn't walk: index 0."""
    assert index == 0
    p = 2
    n = data[p]
    p += 1
    if n == 0xFF:
        n = struct.unpack_from("<H", data, p)[0]
        p += 2
    name = data[p:p + n].decode("cp1252")
    return (name, *struct.unpack_from("<III", data, p + n))


def first_rule_is(path: str, enabled: int, run_error: int):
    """A check: the export at `path` has its first rule with these Enabled and RunError."""
    def check(emu, built: Built) -> List[str]:
        data = emu.files.get(path.upper())
        if data is None:
            return [f"{path} wasn't written"]
        name, got_enabled, got_error, _ = rule_header(bytes(data))
        return [] if (got_enabled, got_error) == (enabled, run_error) else [
            f"{path}'s rule {name!r} has Enabled {got_enabled} and RunError {got_error}"]
    return check


def _rule(name: str, on: bool = True) -> RuleSpec:
    return RuleSpec([SENT_DIRECTLY], [DELETE_IT], name=name, on=on)


A = _rule("First")


# ----- loading at start-up -------------------------------------------------------------------------------------------

def _startup_cases() -> List[Case]:
    from . import o97corpus

    def rules_of(name: str) -> List[dict]:
        from . import o97corpus_eg

        case = next(c for c in o97corpus._rule_cases() + o97corpus_eg.cases() if c.name == name)
        return case.expect if case.expect is not None else [expected(r) for r in reversed(case.rules)]

    def no_rules_file(emu):
        emu.files.pop(RULES_FILE.upper(), None)

    return [
        Case("Startup_FileMissing", "Window", "Outlook started in a profile it has saved rules in (Window_Three's), "
             "with the rules file gone: the loader falls back to the profile's own copy (0x60030102), which Outlook "
             "97 never writes, so the window opens with no rules (the server is a new one, with no rules to "
             "conflict with). OK there, with no rules and nothing changed, writes no file, so a rule is made, which OK saves", [A],
             starts_with="Three", server_from="", profile_setup=no_rules_file),
        Case("Startup_Load_TemplateDirectory", "Window", "Outlook started with Template_Reopen's own copy, whose "
             "footer has a template folder: the folder is read as Outlook starts, and OK saves it again",
             [], starts_with="Template_Reopen", expect=rules_of("Template_Reopen"),
             check=file_holds(RULES_FILE, b"C:\\TEMPLATES")),
        Case("Startup_NoArrivalRule", "Window", "Outlook started with Rules_Off's own copy, whose only rule is off: "
             "no rule runs on arriving mail, so Outlook sets up no new-mail handler", [], starts_with="Off",
             expect=rules_of("Off")),
    ]


# ----- saving --------------------------------------------------------------------------------------------------------

def _save_cases() -> List[Case]:
    renamed = expected(A) | {"name": "Renamed"}
    return [
        Case("Save_ReadOnly", "Window", "a rule, OK; OUTLOOK.RWZ made read-only, the window opened again, the rule "
             "renamed and OK: Outlook can neither delete nor make the file, says nothing, and the file keeps the "
             "old name (the export has the new one)", [A],
             [click(IDOK), read_only(RULES_FILE)] + RULES_WIZARD + rename(0, "Renamed"), [renamed],
             check=every(file_holds(RULES_FILE, b"First\t", absent=(b"Renamed",)), lambda emu, built: (
                 [] if built.export and b"Renamed\t" in built.export else ["the export lacks the new name"]))),
    ]


# ----- Import and Export ---------------------------------------------------------------------------------------------

LOCKED = "C:\\LOCKED.RWZ"
IMPROPER = "The file you are trying to import has an improper format. No rules were added."
EMPTY = "C:\\EMPTY.RWZ"


def _import_cases() -> List[Case]:
    from . import o97corpus

    long_rule = RuleSpec([(0xCD, words("w" * 300))], [DELETE_IT], name="N" * 255)
    forms = next(c for c in o97corpus._value_cases() if c.name == "Property_TwoForms").rules
    moved = RuleSpec([SENT_DIRECTLY], [(0x12C, folder(MAILBOX_PATH + ["Customers"]))], name="To Customers")
    projects = RuleSpec([SENT_DIRECTLY], [(0x12C, folder(MAILBOX_PATH + ["Projects"]))], name="To Customers")

    def delete_customers(emu):
        from . import realmapi as rm

        store = rm.default_store(emu, rm.shared_session(emu))
        top = rm.ipm_subtree(emu, store)
        row = next(r for r in rm.subfolders(emu, top) if r[rm.PR_DISPLAY_NAME] == "Customers")
        rm.delete_folder(emu, top, row[rm.PR_ENTRYID])

    def round_trip(rules: List[RuleSpec]) -> List[Callable]:
        """Export to FIRST_EXPORT, every rule deleted, and the export imported."""
        return export_to(FIRST_EXPORT) + [s for _ in rules for s in press(0, DELETE)] + import_from(FIRST_EXPORT)

    return [
        Case("Import_LongStrings", "Options", "a 255-character name and 300-character words exported, the rule "
             "deleted, and the export imported: each string's length is read back from its 0xFF prefix and WORD; "
             "the second export is the first, byte for byte", [long_rule], round_trip([long_rule]),
             check=same_as_first_export),
        Case("Import_PropertyForms", "Options", "Property_TwoForms's rule (two forms chosen) exported, deleted and "
             "imported: the form parameter's message classes are read back", list(forms), round_trip(list(forms)),
             check=same_as_first_export),
        Case("Import_Locked", "Options", "Import Rules from a file another program has open for writing, letting "
             "others only read it: the Open dialog takes it (its own check only reads), but Outlook's open, which "
             "denies writing to others, fails with a sharing violation, and Outlook says \"The file you are trying "
             "to import has an improper format. No rules were added.\"; the rules are as they were", [A],
             export_to(LOCKED) + [holds_open(LOCKED, access=3, share=1)] + import_from(LOCKED) + [closes(LOCKED)],
             check=shown(IMPROPER)),
        Case("Import_OwnCopy", "Options", "a rule, deleted and OK, so that Outlook's own copy (version 970102) has "
             "no rules; that copy imported into a window with a rule: \"The file you are trying to import has an "
             "improper format. No rules were added.\", and the rule is kept", [A],
             press(0, DELETE) + [click(IDOK), copy_file(RULES_FILE, EMPTY)] + RULES_WIZARD
             + o97corpus.rule_steps(A) + import_from(EMPTY), [expected(A)], check=shown(IMPROPER)),
        Case("Import_FolderDeleted", "Options", "a rule moving to Customers exported and deleted; Customers deleted, "
             "and the export imported: the rule comes in turned off, its folder unset (the second export shows "
             "it); then Projects chosen in the window's description and the rule turned on", [moved],
             export_to(FIRST_EXPORT) + press(0, DELETE) + [delete_customers] + import_from(FIRST_EXPORT)
             + export_to("C:\\IMPORTED.RWZ") + [click_text(WINDOW_DESCRIPTION, "specified")]
             + folder(MAILBOX_PATH + ["Projects"]).steps + toggle(0), [expected(projects)],
             check=first_rule_is("C:\\IMPORTED.RWZ", enabled=0, run_error=1)),
        Case("Export_ShareViolation", "Options", "Export Rules over a .rwz file another program has open, sharing "
             "nothing: Yes to replacing it, then the Save As dialog's sharing violation (CDN_SHAREVIOLATION to "
             "Outlook's hook, which leaves the dialog's own warning); then another name", [A],
             export_to(LOCKED) + [holds_open(LOCKED)]
             + export_dialog(*save_as(LOCKED), *save_as("C:\\Second.rwz")) + [closes(LOCKED)],
             answers={"already exists": IDYES},
             check=every(shown("This file is in use"), file_is("C:\\Second.rwz", same_as_export=True))),
    ]


# ----- leaving Outlook -----------------------------------------------------------------------------------------------

def exits(emu, built: Built) -> List[str]:
    """A check, and the user's last steps: File > Exit in Outlook's main window. Outlook ends, and the rules file
    isn't written again (only OK, Create Rule and Import write it)."""
    from . import outlook97

    before = emu.files.get(RULES_FILE.upper())
    before = bytes(before) if before is not None else None
    outlook97.drive(emu, [keys(ALT), keys(ord("F")), keys(ord("X"))])
    stopped = outlook97.resume(emu)
    problems = [] if stopped.kind == "exit" else [f"Outlook didn't end: {stopped}"]
    after = emu.files.get(RULES_FILE.upper())
    if (bytes(after) if after is not None else None) != before:
        problems.append("File > Exit wrote the rules file")
    return problems


def _exit_cases() -> List[Case]:
    return [Case("Exit", "Window", "a rule, OK, and File > Exit: RULESWIZ's extension objects are released as "
                 "Outlook ends, and the rules file isn't written again", [A], check=exits)]


# ----- buffer boundaries ---------------------------------------------------------------------------------------------
# MFC's CArchive reads Outlook's own copy at start-up, and OK writes it, through a 0x200-byte buffer: a DWORD (or WORD,
# or double) that crosses the buffer's end makes it refill (FillBuffer) or write out (Flush) in the middle of the
# field. The rules below have names whose lengths put a buffer end inside chosen fields: the address list's counts
# and sizes, the rule header's Enabled, RunError and ServerRule, the event and item type, the document properties'
# fields, the folder's entry ID sizes, the dates, the 0xFF length prefix of a long name, and the footer. The bytes
# are what Outlook always writes; only where the buffer ends inside them differs. The lengths were found by laying
# the files out from the element cases' own copies (each element alone, as Outlook wrote it) and checking where the
# buffer ends fell.

def component(kind: str, length: int) -> RuleSpec:
    """An element case's rule (o97corpus's _element_cases: the element alone, with its plain value), named with
    `length` Ns: "from" (0x00CB), "props" (0x00DF), "form" (0x00E4), "importance" (0x00D2), "dates" (0x00E1),
    "move" (0x012C) and "defer" (0x013E, for sent mail)."""
    from .o97corpus import _plain

    name = "N" * length
    condition = {"from": 0xCB, "props": 0xDF, "form": 0xE4, "importance": 0xD2, "dates": 0xE1}
    if kind in condition:
        return RuleSpec([(condition[kind], _plain(condition[kind]))], [DELETE_IT], name=name)
    if kind == "move":
        return RuleSpec([SENT_DIRECTLY], [(0x12C, _plain(0x12C))], name=name)
    if kind == "defer":
        return RuleSpec([(0xDE, None)], [(0x13E, _plain(0x13E))], event="sent", name=name)
    raise ValueError(kind)


# Each file's rules in file order (the window's order), as (kind, name length); New puts each rule at the top, so
# they are made last first.
BOUNDARY_FILES = {
    "Footer": [("importance", 1), ("props", 239), ("props", 227), ("from", 93), ("from", 89), ("move", 243),
               ("from", 94), ("from", 67), ("importance", 120), ("props", 252), ("props", 211), ("props", 244),
               ("from", 63), ("importance", 120), ("importance", 219)],
    "Timestamp": [("importance", 1), ("move", 225), ("props", 255), ("props", 255), ("importance", 120),
                  ("props", 238), ("importance", 238), ("importance", 120), ("from", 195), ("importance", 120),
                  ("importance", 120), ("importance", 120), ("importance", 120), ("importance", 233)],
    "Addresses": [("importance", 1), ("props", 255), ("props", 249), ("importance", 120), ("props", 218),
                  ("importance", 238), ("importance", 120), ("from", 206), ("props", 149), ("from", 232),
                  ("importance", 120), ("importance", 120), ("importance", 120), ("importance", 1)],
}


def _boundary_cases() -> List[Case]:
    cases = []
    for label, layout in BOUNDARY_FILES.items():
        rules = [component(kind, n) for kind, n in reversed(layout)]
        name = f"Boundary_{label}"
        cases.append(Case(name, "Window", f"{len(rules)} rules whose names put the ends of OK's 0x200-byte write "
                          f"buffer inside chosen fields of Outlook's own copy ({label})", rules))
        cases.append(Case(f"Startup_Load_{name}", "Window", f"Outlook started with {name}'s own copy: the ends of "
                          "the start-up load's 0x200-byte read buffer fall inside the same fields", [],
                          starts_with=name, expect=[expected(r) for r in reversed(rules)]))
    return cases


# ----- a profile named after a device -----------------------------------------------------------------------------

def device_profile(name: str):
    """A profile_setup: a second profile, `name`, with the same services as the first (Kim's mailbox, Personal
    Folders and the Outlook Address Book), made the default, so Outlook starts in it."""
    def setup(emu):
        from . import realmapi as rm
        from .o97corpus import PST_FILE

        rm.initialize(emu)
        rm.create_empty_profile(emu, name)
        rm.add_exchange(emu, name, "EXCHANGE1", "kim")
        rm.add_service(emu, name, "MSPST MS", "Personal Folders",
                       {rm.PR_PST_PATH: PST_FILE, rm.PR_DISPLAY_NAME: "Personal Folders"})
        rm.add_service(emu, name, "CONTAB", "Outlook Address Book", {})
        rm.uninitialize(emu)
    return setup


def saved_as(path: str):
    """A check: OK saved Outlook's own copy to `path` (the profile's rules file) and not to OUTLOOK.RWZ. The copy at
    `path` is then the case's own copy."""
    def check(emu, built: Built) -> List[str]:
        data = emu.files.get(path.upper())
        problems = [] if data is not None else [f"{path} wasn't written"]
        if RULES_FILE.upper() in emu.files:
            problems.append(f"{RULES_FILE} was written")
        if data is not None:
            built.own = bytes(data)
        return problems
    return check


def _profile_cases() -> List[Case]:
    return [
        Case(f"Profile_{name}", "Window", f"a rule, in a profile named \"{name}\", a device name: the rules file is "
             f"{file}, the name's last character replaced with _", [A], profile_setup=device_profile(name),
             check=saved_as(f"C:\\WINDOWS\\{file}"))
        for name, file in (("COM1", "COM_.RWZ"), ("CON", "CO_.RWZ"))
    ]


def cases() -> List[Case]:
    return _startup_cases() + _save_cases() + _import_cases() + _exit_cases() + _profile_cases() + _boundary_cases()
