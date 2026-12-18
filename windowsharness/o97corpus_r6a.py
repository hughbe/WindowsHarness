"""Outlook 97 corpus cases from the sixth coverage round, group a: the rules file meeting disk and file errors
(windowsharness.o97corpus).

Outlook 97 saves its own copy (OK in the Rules Wizard window, and Create Rule) by deleting the rules file, making it
again with CreateFile(CREATE_NEW) and writing the whole stream with one WriteFile; it doesn't look at what that gives
back, so a save that fails says nothing. It reads the file at start-up with CreateFile(GENERIC_READ,
FILE_SHARE_READ), GetFileSize and one ReadFile; when any of them fails it reads the profile's own copy instead,
which Outlook 97 never writes, and so starts with no rules. Export Rules and Import Rules go through MFC's CFile and
CArchive (a 0x1000-byte buffer), and an MFC file exception there ends in a message.

* Disk full (filesystem.set_free_space). The sizes come from the files: rule First's own copy is 164 bytes and its
  export 108, one 4096-byte cluster each; rule Long's own copy is 621 bytes, each copy of it (Copy) adds 555, and with
  seven copies the own copy (4506 bytes) and the export (4450) are each over 4096 bytes, two clusters.
  - R6a_Save_DiskFull_First: the first save on a full disk: the new, empty file is made, the write fails, and a
    file of 0 bytes is left. R6a_Startup_EmptyFile starts Outlook with that file.
  - R6a_Save_DiskFull_Rewrite: a save on a full disk that replaces a file of the same size: the delete frees the
    cluster the new copy needs, so the save works.
  - R6a_Save_DiskFull_Grows: a save on a full disk whose new copy needs a cluster more than the old one: the old
    file is deleted, and a file of 0 bytes is left.
  - R6a_Export_DiskFull: Export Rules to a full disk (a file of 0 bytes is left), and R6a_Export_DiskFull_CutShort
    with room for one cluster (the export's first 4096 bytes are left).
* Files another program holds open, or has locked part of (winapi.file_opens, winapi.file_locks):
  - R6a_Startup_Locked and R6a_Startup_Locked_Held: OUTLOOK.RWZ open in another program for writing when Outlook
    starts; it closes it before OK, or keeps it open.
  - R6a_Startup_ByteLocked: another program has locked the start of OUTLOOK.RWZ (LockFile) when Outlook starts.
  - R6a_Startup_ReadOnly: OUTLOOK.RWZ read-only when Outlook starts.
  - R6a_Export_HeldOpen: Export Rules over a file another program has open for reading, sharing only reading.
  - R6a_Import_ByteLocked: Import Rules from a file another program has locked part of.
  - R6a_Import_HeldOpen: Import Rules from a file another program has open, sharing nothing.
"""

from __future__ import annotations

from typing import Callable, Dict, List, Optional

from .o97corpus import (CONFLICT_CLIENT, CONFLICT_SERVER, COPY, DELETE_IT, EXPORT_RULES, IDCANCEL, IDOK, IDYES,
                        IMPORT_RULES, OPTIONS, RULES_FILE, RULES_WIZARD, SENT_DIRECTLY, Built, Case, RuleSpec,
                        answer_file_dialog, click, expected, export_to, import_from, press, rename, words)
from .o97corpus_eg import put_file, save_as
from .o97corpus_file import OTHER_PROGRAM, closes, every, file_holds, holds_open, not_shown, read_only, shown

FIRST = RuleSpec([SENT_DIRECTLY], [DELETE_IT], name="First")
LONG = RuleSpec([(0xCD, words("w" * 255))], [DELETE_IT], name="Long " + "N" * 195)
NO_RULES_SELECTED = "There are no rules in your current selection"  # "... Do you wish to proceed?"
COPIES = 7  # copies of LONG: with them, Outlook's own copy (4506 bytes) and the export (4450) are each over 4096


def _copy_of(spec: RuleSpec) -> dict:
    """What Copy makes of a rule: "Copy of" its name, at the end of the list, turned off."""
    return expected(spec) | {"name": "Copy of " + spec.name, "enabled": False}


def _rules_of(name: str) -> List[dict]:
    """The rules one of o97corpus's window cases' files holds, in the window's order."""
    from . import o97corpus

    case = next(c for c in o97corpus._window_cases() if c.name == name)
    return case.expect if case.expect is not None else [expected(r) for r in reversed(case.rules)]


# ----- steps --------------------------------------------------------------------------------------------------------

NOTES: Dict[str, Dict[str, object]] = {}  # case name -> what its steps saw


def disk_full(free: int = 0):
    """A step: drive C: fills up, other programs' files leaving `free` bytes (whole clusters) beside what is on it
    now. The sizes of the files then on C: are kept, so that the case's check can say which files changed."""
    def step(emu):
        from . import filesystem

        filesystem.set_free_space(emu, free)
        emu.state["r6a_sizes"] = {path: len(data) for path, data in emu.files.items() if path[:1] == "C"}
    return step


def space_freed(emu) -> None:
    """A step: the user deletes other files, so that C: has room again (1 GB free)."""
    from . import filesystem

    filesystem.set_free_space(emu, filesystem.DEFAULT_FREE)


def locks(path: str, start: int, count: int):
    """A step: another program, which has `path` open for reading and shares reading and writing, locks `count`
    bytes from `start` with LockFile."""
    def step(emu):
        from . import filesystem, winapi

        full = filesystem.full_path(emu, path)
        winapi.file_opens(emu).setdefault(full, []).append((OTHER_PROGRAM, 0, 1, 3))
        winapi.file_locks(emu).setdefault(full, []).append((OTHER_PROGRAM, 0, start, start + count))
    return step


def unlocks(path: str):
    """A step: the other program unlocks what it locked in `path` and closes it."""
    def step(emu):
        from . import filesystem, winapi

        full = filesystem.full_path(emu, path)
        for table in (winapi.file_locks(emu), winapi.file_opens(emu)):
            held = table.get(full, [])
            held[:] = [entry for entry in held if entry[0] != OTHER_PROGRAM]
    return step


def remember_start(path: str):
    """A step: the file as it is now, kept for kept_file."""
    def step(emu):
        data = emu.files.get(path.upper())
        emu.state.setdefault("r6a_start", {})[path.upper()] = bytes(data) if data is not None else None
    return step


def both(*steps: Callable):
    def step(emu):
        for s in steps:
            s(emu)
    return step


def import_dialog(*steps: Callable) -> List[Callable]:
    """Options, Import Rules, and `steps` in the Open dialog it opens (no stand-in answers it); then the Options
    dialog's Cancel."""
    return [click(OPTIONS), answer_file_dialog(), click(IMPORT_RULES), *steps, click(IDCANCEL)]


# ----- checks -------------------------------------------------------------------------------------------------------

def noted(name: str):
    """A check that never fails: what the case left on C: (each file changed since disk_full, with its size before
    and after) and the messages Outlook showed, printed as a NOTE line for the report."""
    def check(emu, built: Built) -> List[str]:
        before = emu.state.get("r6a_sizes", {})
        after = {path: len(data) for path, data in emu.files.items() if path[:1] == "C"}
        changed = {path: (before.get(path), after.get(path)) for path in set(before) | set(after)
                   if before and before.get(path) != after.get(path)}
        NOTES[name] = {"changed": changed, "messages": list(built.messages)}
        rules = emu.files.get(RULES_FILE.upper())
        print(f"NOTE {name}: rules file {len(rules) if rules is not None else None} bytes; export "
              f"{len(built.export) if built.export is not None else None} bytes; changed on C: {changed}; "
              f"messages {built.messages}", flush=True)
        return []
    return check


def file_size(path: str, size: Optional[int] = None, more_than: Optional[int] = None):
    """A check: `path` exists, and is `size` bytes (or more than `more_than`)."""
    def check(emu, built: Built) -> List[str]:
        data = emu.files.get(path.upper())
        if data is None:
            return [f"{path} isn't there"]
        if size is not None and len(data) != size:
            return [f"{path} is {len(data)} bytes, not {size}"]
        if more_than is not None and len(data) <= more_than:
            return [f"{path} is {len(data)} bytes, not more than {more_than}"]
        return []
    return check


def export_starts(path: str, size: int):
    """A check: `path` holds the first `size` bytes of the case's export (the one made after it, with room)."""
    def check(emu, built: Built) -> List[str]:
        data = emu.files.get(path.upper())
        if data is None or built.export is None:
            return [f"{path} or the export is missing"]
        return [] if bytes(data) == built.export[:size] else [
            f"{path} ({len(data)} bytes) isn't the export's first {size} bytes"]
    return check


def kept_file(path: str):
    """A check: `path` is what it was when remember_start saw it."""
    def check(emu, built: Built) -> List[str]:
        start = emu.state.get("r6a_start", {}).get(path.upper())
        now = emu.files.get(path.upper())
        return [] if start is not None and now is not None and bytes(now) == start else [
            f"{path} changed: {len(start or b'')} bytes at start, {len(now or b'')} now"]
    return check


def unchanged(path: str, data: bytes):
    def check(emu, built: Built) -> List[str]:
        now = emu.files.get(path.upper())
        return [] if now is not None and bytes(now) == data else [f"{path} changed"]
    return check


# ----- the cases ----------------------------------------------------------------------------------------------------

FULL = "C:\\FULL.RWZ"
HELD = "C:\\HELD.RWZ"
BYTE_LOCKED = "C:\\LOCKRNG.RWZ"
EXCLUSIVE = "C:\\EXCL.RWZ"
LONG_AND_COPIES = [expected(LONG)] + [_copy_of(LONG)] * COPIES


def _save_cases() -> List[Case]:
    return [
        Case("R6a_Save_DiskFull_First", "Window", "a rule, and OK on a full disk, the first save: Outlook makes the "
             "file (CREATE_NEW), its one WriteFile fails with ERROR_DISK_FULL, and nothing is said; a file of 0 bytes "
             "is left", [FIRST], options=[disk_full(0)], expect_own=[],
             check=every(file_size(RULES_FILE, 0), not_shown("disk", "Disk"), noted("R6a_Save_DiskFull_First"))),
        Case("R6a_Startup_EmptyFile", "Window", "Outlook started with the 0-byte rules file R6a_Save_DiskFull_First "
             "left; then a rule and OK", [FIRST], starts_with="R6a_Save_DiskFull_First",
             check=noted("R6a_Startup_EmptyFile")),
        Case("R6a_Save_DiskFull_Rewrite", "Window", "a rule, OK; the window opened again, the rule renamed, the disk "
             "filled up, and OK: deleting the old file frees the cluster the new one needs, so the save works",
             [FIRST], [click(IDOK)] + RULES_WIZARD + rename(0, "Renamed"),
             [expected(FIRST) | {"name": "Renamed"}], options=[disk_full(0)],
             check=every(file_holds(RULES_FILE, b"Renamed\t"), noted("R6a_Save_DiskFull_Rewrite"))),
        Case("R6a_Save_DiskFull_Grows", "Window", f"a rule of 621 bytes, OK (one cluster); the window opened "
             f"again, the rule copied {COPIES} times (over 4096 bytes), the disk filled up, and OK: the old file is "
             "deleted, the new one made, its write fails, and a file of 0 bytes is left", [LONG],
             [click(IDOK)] + RULES_WIZARD + press(0, COPY) * COPIES, LONG_AND_COPIES, options=[disk_full(0)],
             expect_own=[],
             check=every(file_size(RULES_FILE, 0), not_shown("disk", "Disk"), noted("R6a_Save_DiskFull_Grows"))),
    ]


def _export_cases() -> List[Case]:
    return [
        Case("R6a_Export_DiskFull", "Options", "Export Rules on a full disk: CFile::Write's WriteFile fails with "
             "ERROR_DISK_FULL, MFC's file exception, and its message; then room is made and the rules exported again",
             [FIRST], [disk_full(0)] + export_to(FULL) + [space_freed],
             check=every(file_size(FULL, 0), noted("R6a_Export_DiskFull"))),
        Case("R6a_Export_DiskFull_CutShort", "Options", f"a rule and {COPIES} copies (an export over 4096 bytes) "
             "exported with room for one cluster: the archive's first 4096 bytes are written, the rest isn't",
             [LONG], press(0, COPY) * COPIES + [disk_full(4096)] + export_to(FULL) + [space_freed], LONG_AND_COPIES,
             check=every(export_starts(FULL, 4096), noted("R6a_Export_DiskFull_CutShort"))),
        Case("R6a_Export_HeldOpen", "Options", "Export Rules over a file another program has open for reading, "
             "sharing only reading: the Save As dialog's own test passes, Yes to replacing it, and Outlook's "
             "CFile::Open for writing fails with a sharing violation", [FIRST],
             [put_file(HELD, b"held"), holds_open(HELD, access=1, share=1), click(OPTIONS), answer_file_dialog(),
              click(EXPORT_RULES), *save_as(HELD), click(IDCANCEL), closes(HELD)],
             answers={"already exists": IDYES},
             check=every(shown("it is read-only or opened by someone else"), unchanged(HELD, b"held"),
                         noted("R6a_Export_HeldOpen"))),
    ]


def _import_cases() -> List[Case]:
    return [
        Case("R6a_Import_ByteLocked", "Options", "a rule exported; another program locks the export's first 16 "
             "bytes (LockFile), and Import Rules reads it: CFile::Read's ReadFile fails with ERROR_LOCK_VIOLATION, "
             "and the rules are unchanged", [FIRST],
             export_to(BYTE_LOCKED) + [locks(BYTE_LOCKED, 0, 16)] + import_from(BYTE_LOCKED) + [unlocks(BYTE_LOCKED)],
             check=noted("R6a_Import_ByteLocked")),
        Case("R6a_Import_HeldOpen", "Options", "Import Rules from a file another program has open, sharing nothing: "
             "the Open dialog's sharing violation; then Cancel", [FIRST],
             export_to(EXCLUSIVE) + [holds_open(EXCLUSIVE, access=3, share=0)]
             + import_dialog(*save_as(EXCLUSIVE), click(IDCANCEL)) + [closes(EXCLUSIVE)],
             check=noted("R6a_Import_HeldOpen")),
    ]


def _startup_cases() -> List[Case]:
    from .o97corpus_srv import TO_DELETED_ITEMS

    three = _rules_of("Three")  # [sent, received, received]: the two for received messages are on the server
    # "delete it" went to the server as a move to Deleted Items, and comes back as one (Server rules §5)
    first_from_server = expected(RuleSpec([SENT_DIRECTLY], [TO_DELETED_ITEMS], name="First"))
    return [
        Case("R6a_Startup_Locked", "Window", "Outlook started with Window_Three's rules file open in another program "
             "for reading and writing (sharing both): Outlook's open, which shares only reading, fails, and it starts "
             "with no rules; the Rules Wizard then finds the server's rules conflict with the profile's (none): "
             "Client, and Yes to \"There are no rules in your current selection. Do you wish to proceed?\"; the "
             "program closes the file, and a rule and OK replace the file", [FIRST],
             [closes(RULES_FILE)], start=RULES_WIZARD + [click(CONFLICT_CLIENT)], starts_with="Three",
             profile_setup=holds_open(RULES_FILE, access=3, share=3), answers={NO_RULES_SELECTED: IDYES},
             check=noted("R6a_Startup_Locked")),
        Case("R6a_Startup_Locked_Held", "Window", "as R6a_Startup_Locked, but Server in the conflict (the two rules "
             "for received messages come back from the server, \"delete it\" as a move to Deleted Items), and the "
             "program keeps the file open: OK can't delete it, and the file keeps Window_Three's rules", [FIRST],
             start=RULES_WIZARD + [click(CONFLICT_SERVER)], expect=[expected(FIRST), three[1], first_from_server],
             expect_own=three,
             starts_with="Three",
             profile_setup=both(holds_open(RULES_FILE, access=3, share=3), remember_start(RULES_FILE)),
             check=every(kept_file(RULES_FILE), noted("R6a_Startup_Locked_Held"))),
        Case("R6a_Startup_ByteLocked", "Window", "Outlook started with the first 16 bytes of Window_Three's rules file "
             "locked by another program that has it open for reading (LockFile): the open works, ReadFile fails "
             "with ERROR_LOCK_VIOLATION, and Outlook starts with no rules; Client in the conflict with the server; "
             "OK can't delete the file, which keeps Window_Three's rules", [FIRST],
             start=RULES_WIZARD + [click(CONFLICT_CLIENT)], expect_own=three, starts_with="Three",
             answers={NO_RULES_SELECTED: IDYES},
             profile_setup=both(locks(RULES_FILE, 0, 16), remember_start(RULES_FILE)),
             check=every(kept_file(RULES_FILE), noted("R6a_Startup_ByteLocked"))),
        Case("R6a_Startup_ReadOnly", "Window", "Outlook started with Window_Three's rules file read-only: it reads "
             "it, and OK can't replace it", [FIRST], starts_with="Three",
             profile_setup=both(read_only(RULES_FILE), remember_start(RULES_FILE)),
             expect=[expected(FIRST)] + three, expect_own=three,
             check=every(kept_file(RULES_FILE), noted("R6a_Startup_ReadOnly"))),
    ]


PR_BODY = 0x1000001E
BIG_BODY = "The numbers are attached. " * 20000  # 520,000 characters: Personal Folders must grow to hold it


def pst_noted(name: str):
    """A check that never fails: Personal Folders' folders and their messages, the Rules in Error window's rows
    (o97corpus_run.remember), and what noted() prints."""
    def check(emu, built: Built) -> List[str]:
        from .o97corpus_ui import _pst_mail

        print(f"NOTE {name}: Personal Folders {_pst_mail(emu)}; windows {emu.state.get('result_windows')}",
              flush=True)
        return noted(name)(emu, built)
    return check


def _run_cases() -> List[Case]:
    from .o97corpus import folder, settled
    from .o97corpus_run import BUDGET, RULES_IN_ERROR, after_ok, arrive, mail_is, remember, remembered

    archive = RuleSpec([BUDGET], [(0x12C, folder(["Personal Folders", "Archive"]))], name="Archive")
    big = arrive("Budget review", extra=lambda server: {PR_BODY: BIG_BODY})
    return [
        Case("R6a_Run_MovePersonal_DiskFull", "Options", "\"with Budget in the subject, move it to Archive\" "
             "(Archive in Personal Folders; client-only); the disk fills up, and Budget mail with a 520,000-character "
             "body arrives: Personal Folders can't make the copy, the Rules in Error window lists \"MoveCopy, Unable "
             "to create dest msg.\", and the mail stays in the Inbox; then room is made, Close, and the window opened "
             "again", [archive],
             after_ok(disk_full(0), big, settled(), remember, space_freed, click(text=b"&Close")),
             check=every(mail_is(Budget_review={"folder": "Inbox"}),
                         remembered(RULES_IN_ERROR, rows=[["Server-Requested Client Action",
                                                          "  MoveCopy, Unable to create dest msg."]]),
                         pst_noted("R6a_Run_MovePersonal_DiskFull"))),
        Case("R6a_Run_MovePersonal_BigBody", "Options", "R6a_Run_MovePersonal_DiskFull with room on the disk: the "
             "520,000-character mail is moved to Archive", [archive], after_ok(disk_full(1 << 30), big, settled()),
             check=every(mail_is(Budget_review={"folder": None}), pst_noted("R6a_Run_MovePersonal_BigBody"))),
    ]


def cases() -> List[Case]:
    return _save_cases() + _export_cases() + _import_cases() + _startup_cases() + _run_cases()
