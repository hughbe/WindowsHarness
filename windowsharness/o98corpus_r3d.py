"""Outlook 98's third round (o98corpus_r3): what was known only from its code. The date span's edges, the elements its
Rules Wizard can't make but a rules file can hold, and actions that fail as they run.
"""

from __future__ import annotations

import struct
from dataclasses import replace
from typing import Callable, List

from . import o97corpus as c, o98corpus_r2 as r2
from .o97corpus import Case, RuleSpec
from .o97corpus_bc import messages_shown
from .o97corpus_file import every
from .o97corpus_ui import wait_
from .o97corpus_run import BUDGET, BUSINESS, after_ok, delete_mailbox_folder, remember as remember_results
from .o98corpus_r1 import plain
from .o98corpus_r2 import ARCHIVE, Mail, PR_MESSAGE_DELIVERY_TIME, PROJECTS, deliveries, holds
from .o98corpus import RULES_FILE
from .o98corpus_r3 import W, noting
from .o98corpus_r3b import changed
from .o98corpus_r3c import results

PST = dict(profile_setup=c.personal_folders_default)
WHERE = {True: "Personal Folders the default store, Update server Manually",
         False: "the mailbox the default store, the rules uploaded"}


# ----- the date span's edges -------------------------------------------------------------------------------------------

AFTER_DAY, BEFORE_DAY = ("3/15/97", 35504.0), ("3/20/97", 35509.0)
# Messages by their PR_MESSAGE_DELIVERY_TIME: the day of March 1997 and the second of it (the machine's zone is UTC)
EDGES = [("15 noon", 15, 43200), ("15 23.58.29", 15, 86309), ("15 23.58.30", 15, 86310), ("15 23.59.00", 15, 86340),
         ("15 23.59.01", 15, 86341), ("16 00.00.00", 16, 0), ("18 noon", 18, 43200), ("19 23.59.59", 19, 86399),
         ("20 00.00.00", 20, 0), ("20 00.00.29", 20, 29), ("20 00.00.30", 20, 30), ("20 noon", 20, 43200)]


def edge_mail() -> List[Mail]:
    from .o97corpus_r7e import filetime

    return [Mail(name, props={PR_MESSAGE_DELIVERY_TIME: filetime(1997, 3, day, second)}) for name, day, second in EDGES]


def date_cases() -> List[Case]:
    """Outlook's own test takes each time to the nearest whole minute, and matches from 23:59 of the After day to 00:00
    of the Before day, both included. The server form it uploads is after 23:59:00 and before 00:00:00."""
    cases = []
    names = [name for name, _, _ in EDGES]

    def span(first: str, last: str) -> List[str]:
        return names[names.index(first):names.index(last) + 1]
    late, early = names[-1], names[0]
    matches = {("After", True): span("15 23.58.30", late), ("After", False): span("15 23.59.01", late),
               ("Before", True): span(early, "20 00.00.29"), ("Before", False): span(early, "19 23.59.59"),
               ("Both", True): span("15 23.58.30", "20 00.00.29"),
               ("Both", False): span("15 23.59.01", "19 23.59.59")}
    for name, bounds in [("After", (AFTER_DAY, None)), ("Before", (None, BEFORE_DAY)), ("Both", (AFTER_DAY, BEFORE_DAY))]:
        for pst in (True, False):
            matched = matches[name, pst]
            target, where = (ARCHIVE, "Archive") if pst else (PROJECTS, "Projects")
            text = {"After": "after 3/15/97", "Before": "before 3/20/97", "Both": "between 3/15/97 and 3/20/97"}[name]
            cases.append(Case(
                f"Dates_{name}" + ("" if pst else "_Server"), "Running",
                f"{WHERE[pst]}: \"received {text}, move it to {where}\"; {len(EDGES)} messages with a "
                "PR_MESSAGE_DELIVERY_TIME of March 1997, their subjects the day and the time (UTC, the machine's zone)",
                [RuleSpec([(0xE1, c.dates(*bounds))], [(0x12C, c.folder(target))], name="Dates")],
                after_ok(*deliveries(edge_mail(), pst), manually=pst),
                check=holds(pst, **{where: matched, "Inbox": [n for n in names if n not in matched]}),
                **(PST if pst else {})))
    return cases


# ----- actions that fail -----------------------------------------------------------------------------------------------

def file_gone(path: str):
    """A step: the file at `path` deleted, as from Windows Explorer."""
    def step(emu):
        emu.files.pop(path.upper())
    return step


def dll_gone(emu) -> None:
    """A step: the custom action's DLL deleted from the system folder; its registration stays."""
    from . import filesystem

    emu.files.pop((filesystem.system_directory(emu) + "\\AdContac.DLL").upper())
    emu.libraries.pop("ADCONTAC.DLL", None)


def sounds(emu) -> List:
    return list(emu.state.get("sounds_played", []))


def session(pst: bool, *setups: Callable):
    """Case arguments: `setups` done before Outlook starts, with Personal Folders the default store when `pst`."""
    def setup(emu):
        for do in ([c.personal_folders_default] if pst else []) + list(setups):
            do(emu)
    return dict(profile_setup=setup)


def error_row(text: str):
    """A check: Rules in Error listed the rule "Budget" with `text`, once."""
    def check(emu, built) -> List[str]:
        got = emu.state.get("noted", {}).get("results")
        wanted = {"Rules in Error": (True, False, [["Budget", text]])}
        return [] if got == wanted else [f"the result windows were {got}, not {wanted}"]
    return check


def lists(messages: List[dict]) -> List:
    """Each message's folder and its properties that are lists of strings (its categories, when it has any)."""
    return [(m["folder"], [v for v in m["props"].values() if isinstance(v, list)]) for m in messages]


def categories_are(*wanted: str):
    """A check: the one copy of the message noted had these categories, or none."""
    def check(emu, built) -> List[str]:
        got = emu.state.get("noted", {}).get("categories")
        right = [("Inbox", [list(wanted)] if wanted else [])]
        return [] if got == right else [f"the message's folder and categories were {got}, not {right}"]
    return check


def no_error_row(emu, built) -> List[str]:
    """A check: Outlook showed neither Rules in Error nor New Messages of Interest."""
    got = emu.state.get("noted", {}).get("results")
    return [f"the result windows were {got}"] if got else []


def failing_cases() -> List[Case]:
    from .o98corpus_r2 import results_closed

    cases = []

    def mail(pst: bool, *more: str) -> List[Callable]:
        return [*deliveries([Mail(subject) for subject in ("Budget review", *more)], pst), c.settled(), remember_results, noting("results", results),
                noting("sounds", sounds), results_closed, noting("sent", r2.mail_sent),
                noting("mailbox", r2.mailbox_contents)] + (
                    [noting("personal_folders", r2.pst_contents),
                     noting("categories", lambda emu: lists(r2.pst_messages(emu, "Budget review")))] if pst else
                    [noting("categories", lambda emu: lists(r2.mailbox_messages(emu, "Budget review")))])

    def add(name: str, pst: bool, action, before: List[Callable], text: str, check=None, actions=None, off=False):
        """Budget mail after the steps `before`, which make the action fail: the result windows' rows, what became of
        the message, and the files with the rule's Enabled and RunError. With `off`, the failure turns the rule off."""
        rule = RuleSpec([BUDGET], actions or [action], name="Budget")
        cases.append(Case(f"Fails_{name}" + ("" if pst else "_Server"), "Running",
                          f"{WHERE[pst]}: \"with Budget in the subject, {text}, then Budget mail arrives",
                          [rule], after_ok(*before, *mail(pst), manually=pst),
                          [c.expected(rule) | {"enabled": False}] if off else None, check=check,
                          expect_own=[c.expected(rule)] if off else None, **(PST if pst else {})))

    for pst in (True, False):
        target, where = (ARCHIVE, "Archive") if pst else (PROJECTS, "Projects")
        gone = [delete_mailbox_folder(where)]
        end = "" if pst else "_Server"
        add("CopyMissingFolder", pst, (0x139, c.folder(target)), gone, f"move a copy to {where}\", OK; {where} deleted",
            error_row('Cannot copy to the "Archive" folder.' if pst else "Folder to move/copy to doesn't exist"), off=True)
        add("MissingSound", pst, (0x136, plain(0x136)), [file_gone("C:\\WINDOWS\\MEDIA\\DING.WAV")],
            "play C:\\WINDOWS\\MEDIA\\DING.WAV\", OK; the file deleted", no_error_row)
        add("MissingFolder_AndCategory", pst, None, gone,
            f"move it to {where} and assign it to the Business category\", OK; {where} deleted",
            every(error_row(f'Cannot move to the "{where}" folder.'), categories_are("Business")), actions=[(0x12C, c.folder(target)), BUSINESS], off=True)
        # The wizard loads the custom action's DLL when its options are chosen, so the DLL is taken away before
        # Outlook's next session, in which nothing has loaded it
        custom = RuleSpec([BUDGET], [(0x13F, plain(0x13F))], name="Budget")
        cases.append(Case(f"Custom_Made{end}", "Running", f"{WHERE[pst]}: \"with Budget in the subject, perform the custom "
                          "action Add Sender to Contacts\", OK, for the case that starts with it", [custom],
                          after_ok(manually=pst), **(PST if pst else {})))
        cases.append(Case(f"Fails_MissingCustomAction{end}", "Running", f"{WHERE[pst]}: Outlook started with "
                          f"Custom_Made{end}'s rule and AdContac.dll deleted from the system folder; Budget mail arrives",
                          [], expect=[c.expected(custom)], start=mail(pst) + W, starts_with=f"Custom_Made{end}",
                          check=no_error_row, **session(pst, dll_gone)))
    # Outlook runs a rule's actions in an order of its own, in which only "delete it" comes after a copy. The action that
    # succeeds turns the rule on again after the one that failed, so the second message is deleted too. The Rules Wizard,
    # opened after the mail, turns a rule off itself when its folder is gone.
    for name, delete, inbox, deleted in [("Fails_Copy_ThenDelete", [c.DELETE_IT], [], ["Budget again", "Budget review"]),
                                         ("Fails_Copy_Twice", [], ["Budget again", "Budget review"], [])]:
        rule = RuleSpec([BUDGET], [(0x139, c.folder(ARCHIVE)), *delete], name="Budget")
        cases.append(Case(name, "Running", f"{WHERE[True]}: \"with Budget in the subject, move a copy to Archive"
                          f"{' and delete it' if delete else ''}\", OK; Archive deleted, then two Budget messages arrive",
                          [rule], after_ok(delete_mailbox_folder("Archive"), *mail(True, "Budget again"), manually=True),
                          [c.expected(rule) | {"enabled": False}], expect_own=[c.expected(rule)],
                          check=every(error_row('Cannot copy to the "Archive" folder.'),
                                      r2.pst_holds(**{"Inbox": inbox, "Deleted Items": deleted})), **PST))
    both = RuleSpec([BUDGET], [BUSINESS, (0x139, c.folder(ARCHIVE))], name="Budget")
    cases.append(Case("CategoryCopy_Made", "Running", f"{WHERE[True]}: \"with Budget in the subject, assign it to the Business "
                      "category and move a copy to Archive\", OK, for the case that starts with it", [both],
                      after_ok(manually=True), **PST))
    cases.append(Case("ActionOrder", "Running", f"{WHERE[True]}: Outlook started with CategoryCopy_Made's rules file, its two "
                      "actions the other way round: Export Rules writes them in Outlook's own order", [],
                      expect=[c.expected(both)], starts_with="CategoryCopy_Made", check=category_first,
                      **session(True, changed(RULES_FILE, actions_swapped))))
    forward = RuleSpec([BUDGET], [(0x12E, plain(0x12E))], name="Budget")
    cases.append(Case("Forward_DeletedContact", "Running", f"{WHERE[True]}: \"with Budget in the subject, forward it to Alice "
                      "Example\", OK; Alice's contact deleted, then Budget mail arrives", [forward],
                      after_ok(c.delete_alice, *mail(True), wait_(120), noting("later", r2.pst_contents), manually=True), check=r2.sent_subject("FW: Budget review"),
                      **PST))
    bob = RuleSpec([BUDGET], [(0x12E, c.people(c.BOB))], name="Budget")
    cases.append(Case("Forward_Mailbox_Made", "Running", f"{WHERE[True]}: \"with Budget in the subject, forward it to Bob "
                      "Jones\", OK, for the case that starts with it", [bob], after_ok(manually=True), **PST))
    cases.append(Case("Fails_Forward_Mailbox", "Running", f"{WHERE[True]}: Outlook started with Forward_Mailbox_Made's rules file, "
                      "Bob's X.500 name changed to one the Exchange server doesn't have; Budget mail arrives", [],
                      expect=[c.expected(bob)], start=mail(True) + [wait_(120), noting("later", r2.pst_contents)] + W,
                      starts_with="Forward_Mailbox_Made",
                      **session(True, changed(RULES_FILE, lambda data: replaced(data, b"cn=bob", b"cn=zed")))))
    return cases


OWN_FOOTER = 20  # the bytes after the last rule in Outlook 98's own rules file


def actions_swapped(data: bytes) -> bytes:
    """Outlook's own rules file whose one rule ends with a category action (0x0133) and a copy action (0x0139), with
    the two the other way round."""
    first, second = data.index(b"\x01\x80\x33\x01\0\0"), data.index(b"\x01\x80\x39\x01\0\0")
    end = len(data) - OWN_FOOTER
    return data[:first] + data[second:end] + data[first:second] + data[end:]


def category_first(emu, built) -> List[str]:
    """A check: the export has the category action before the copy, and Outlook's own file the copy first."""
    def order(data: bytes) -> bool:
        return data.index(b"\x01\x80\x33\x01\0\0") < data.index(b"\x01\x80\x39\x01\0\0")
    return [] if (order(built.export), order(built.own)) == (True, False) else ["the actions weren't put in order"]


def replaced(data: bytes, old: bytes, new: bytes) -> bytes:
    if old not in data:
        raise ValueError(f"{old!r} isn't in the rules file")
    return data.replace(old, new)


# ----- elements the Rules Wizard can't make ----------------------------------------------------------------------------

UNKNOWN = [0x00D4, 0x00D5, 0x00DA, 0x00DB, 0x00DD, 0x0200, 0x0201, 0x0206, 0x0207, 0x0209, 0x013D]
BASE, PATCHED = "C:\\BASE.RWZ", "C:\\E{:04X}.RWZ"
EXCEPTION_LIST, JUNK_SENDERS = b"\0\0\0\0\x0eException List", b"\0\0\0\0\x0cJunk Senders"  # SendersListParameters


def element_changed(old: int, new: int, parameter: bytes = b""):
    """A change to a rules file: its one element `old`, which has no parameter, made `new` with `parameter`."""
    def change(data: bytes) -> bytes:
        record = struct.pack("<II", old, 0)
        at = data.index(record)
        return data[:at] + struct.pack("<II", new, 1 if parameter else 0) + parameter + data[at + 8:]
    return change


def imported_with(old: int, new: int, parameter: bytes = b"") -> List[Callable]:
    """Steps: Import Rules from a copy of BASE with its element `old` made `new`."""
    path = PATCHED.format(new)

    def write(emu):
        emu.files[path] = bytearray(element_changed(old, new, parameter)(bytes(emu.files[BASE])))
    return [write] + c.import_from(path)


def hidden_cases() -> List[Case]:
    from .o97corpus_r6b import NO_SPACE
    from .o98corpus_r3b import BAD_SCHEMA, IMPROPER, on_conflict

    base = RuleSpec([c.SENT_DIRECTLY], [c.DELETE_IT], name="First")
    made = c.expected(base)

    def with_ids(*elements: str) -> dict:
        return made | {"elements": list(elements), "values": {}}
    hidden = [(0xC8, 0xE7, b""), (0xC8, 0xE9, EXCEPTION_LIST), (0x12D, 0x140, b""), (0x12D, 0x141, b""),
              (0x12D, 0x143, b"")]

    def elements(old: int, new: int) -> dict:
        return with_ids(f"0x{new:04X}", "0x012D") if old == 0xC8 else with_ids("0x00C8", f"0x{new:04X}")
    cases = [
        Case("Import_UnknownIDs", "Loaded", "a rule exported, and copies of the export with one element's ID changed "
             "to one Outlook 98 doesn't define, each imported: " + ", ".join(f"`0x{i:04X}`" for i in UNKNOWN), [base],
             c.export_to(BASE) + [step for new in UNKNOWN for step in
                                  imported_with(0x12D if new == 0x13D else 0xC8, new)],
             check=messages_shown(*[IMPROPER] * len(UNKNOWN))),
        Case("Import_Hidden", "Loaded", "a rule exported, and copies of the export with one element made one that "
             "Outlook 98 defines but its Rules Wizard doesn't offer (`0x00E7`, `0x00E9`, `0x0140`, `0x0141`, `0x0143`), "
             "each imported; OK, which uploads them, but for the one with `0x0140`", [base],
             c.export_to(BASE) + [step for change in hidden for step in imported_with(*change)],
             [made] + [elements(old, new) for old, new, _ in hidden], check=messages_shown(NO_SPACE),
             expect_own=[made] + [elements(old, new) | {"enabled": new != 0x140} for old, new, _ in hidden]),
        Case("Import_0x00EA", "Loaded", "a rule exported, and two copies of the export with \"sent directly to me\" made "
             "`0x00EA`, one with a SendersListParameter (Junk Senders) and one with no parameter, imported: both become "
             "`0x00EB`", [base], c.export_to(BASE) + imported_with(0xC8, 0xEA, JUNK_SENDERS) + imported_with(0xC8, 0xEA),
             [made] + [with_ids("0x00EB", "0x012D")] * 2),
        Case("Startup_UnknownID", "Loaded", "Outlook started with the rules file of Two, the `0x00C8` in it made `0x00D4`; "
             "the window opened (Client in the conflict), and OK with a rule made", [replace(base, name="New")],
             expect=[made | {"name": "New"}], starts_with="Two", start=W + [on_conflict(c.CONFLICT_CLIENT)],
             profile_setup=changed(RULES_FILE, element_changed(0xC8, 0xD4)), check=messages_shown(BAD_SCHEMA)),
    ]
    junk = r2.JUNK_PROPERTY
    mails = [Mail("#NET FOLDERS# one"), Mail("Re: #NET FOLDERS#"), Mail("#net folders#"), Mail("Junk", props={junk: 1}), Mail("Adult", props={junk: 2}),
             Mail("Exception", props={junk: 3}), Mail("Not junk", props={junk: 0})]
    # 0x00E7 looks for a subject that starts with #NET FOLDERS#, and 0x00E9 matches every message (its case in the test's
    # jump table, 0x6E408F07, answers 1)
    gone = {0xE7: ["#NET FOLDERS# one"], 0xE9: [m.subject for m in mails]}
    for old, new, parameter in hidden:
        rule = f"\"sent directly to me, delete it\" with its {'condition' if old == 0xC8 else 'action'} made `0x{new:04X}`"
        cases.append(Case(f"Run_0x{new:04X}", "Loaded", f"{WHERE[True]}: {rule} by Import Rules, the rule it was made from "
                          "deleted, and OK; messages with the subjects #NET FOLDERS# one, Re: #NET FOLDERS# and #net folders#, and with each value of the "
                          "junk-mail property (0x1083) arrive", [base],
                          c.export_to(BASE) + imported_with(old, new, parameter) + c.press(0, c.DELETE)
                          + after_ok(*deliveries(mails, True), c.settled(), remember_results, noting("results", results),
                                     noting("personal_folders", r2.pst_contents), manually=True),
                          [elements(old, new)], check=r2.pst_holds(**{"Deleted Items": gone.get(new, [])}), **PST))
    return cases


def cases() -> List[Case]:
    return date_cases() + failing_cases() + hidden_cases()
