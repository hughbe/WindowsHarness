"""Outlook 97 corpus cases from the fourth coverage round's findings agent (windowsharness.o97corpus): cases that
settle three things round 3 saw but didn't prove.

* An imported rule that differs from the one it replaces only in TimeParameter's HasAfter/HasBefore (0x020D), and
  the same with the dates moved too: what the Rules Wizard window's OK uploads.
* Alice (Contacts) in "sent to" (0x00CC) and its exception (0x01F8), uploaded and read back from the server: what
  Outlook 97 holds and shows for her.
* Three or more failing rules, from a client move to a deleted folder and from a deferred action message: the order
  of the rows in Rules in Error.

Each case is a user's steps in Outlook 97's own windows, as o97corpus's are. Cases may also trace RULESWIZ.DLL: the
`traced` step records each time chosen addresses run (with ECX and the first stack arguments), for the report.
"""

from __future__ import annotations

import os
import struct
import zlib
from typing import Callable, Dict, List, Tuple

from . import user32
from .o97corpus import (ALICE, DELETE, DELETE_IT, SENT_DIRECTLY, Built, Case, RuleSpec, Value, dates, expected,
                        export_to, import_from, people, press)
from .o97corpus import settled
from .o97corpus_r3d import patched

OUT = os.path.join("out", "o97-coverage-round4", "findings")

# ----- tracing RULESWIZ.DLL ----------------------------------------------------------------------------------------

PREFERRED_BASE = 0x10000000  # RULESWIZ.DLL's ImageBase, which the addresses in this module are against
TRACE: List[Tuple[str, int, List[int]]] = []  # (name, ECX, the first stack arguments) in the order they ran


def traced(names: Dict[int, str], args: int = 3):
    """A step: from now on, each time one of the RULESWIZ.DLL addresses in `names` runs (a function's first
    instruction, so the stack holds the return address then the arguments), TRACE gets (its name, ECX, the
    return address and `args` arguments). TRACE is emptied."""
    def step(emu):
        from unicorn.x86_const import UC_X86_REG_ECX, UC_X86_REG_ESP

        TRACE.clear()
        module = emu.module_named("RULESWIZ.DLL")
        delta = module.base - PREFERRED_BASE  # where the loader put it; addresses here are the file's
        for address, name in names.items():
            def hit(emu, name=name):
                esp = emu.uc.reg_read(UC_X86_REG_ESP)
                ret, *rest = struct.unpack(f"<{args + 1}I", emu.read(esp, 4 * (args + 1)))
                TRACE.append((name, emu.uc.reg_read(UC_X86_REG_ECX), [ret - delta, *rest]))
            emu.watch(address + delta, hit)
    return step


def trace_note(key: str, path: str = ""):
    """A check: TRACE written to OUT/<key>.trace (and printed), for the report; never a problem."""
    def check(emu, built: Built) -> List[str]:
        os.makedirs(OUT, exist_ok=True)
        lines = [f"{name} ecx={ecx:08X} " + " ".join(f"{v:08X}" for v in args) for name, ecx, args in TRACE]
        with open(os.path.join(OUT, key + ".trace"), "w") as f:
            f.write("\n".join(lines) + "\n")
            f.write(f"messages {built.messages}\n")
        print(f"NOTE {key}: {len(lines)} traced calls; messages {built.messages}", flush=True)
        return []
    return check


def every(*checks: Callable):
    return lambda emu, built: [p for c in checks for p in c(emu, built)]


# ----- finding 1: a rule that differs only in TimeParameter's HasAfter/HasBefore ----------------------------------

DATES_FILE = "C:\\R4FDATES.RWZ"
UPLOAD = {
    0x1003B107: "SetModified",  # the window's "rules changed" flag (+0x348) and the time
    0x100383C2: "OkSave",  # OK with the flag set: Enabled from the check boxes, UpdateServer if automatic, Save
    0x1003A9AF: "UpdateServer",
    0x10042E2F: "UploadRule",
    0x1003A339: "Import",
}


def server_rows(key: str, count: int):
    """A check: the Inbox has `count` RuleOrganizer server rules once the case is done; each rule's name, state,
    condition, actions and provider data are written to OUT/dumps/<key>.json."""
    def check(emu, built: Built) -> List[str]:
        import json

        from .o97corpus_srv import server_rules

        found = server_rules()(emu)
        os.makedirs(os.path.join(OUT, "dumps"), exist_ok=True)
        with open(os.path.join(OUT, "dumps", key + ".json"), "w") as f:
            json.dump([{f"0x{t:08X}": (v.hex() if isinstance(v, bytes) else repr(v)) for t, v in r.items()}
                       for r in found], f, indent=1)
        return [] if len(found) == count else [f"the server has {len(found)} rules, not {count}"]
    return check


def _dates_cases() -> List[Case]:
    from .o97corpus_run import after_ok

    zero = struct.pack("<I", 0)
    after, before = struct.pack("<d", 35431.0), struct.pack("<d", 35795.0)
    made = dates(("1/1/97", 35431.0), ("12/31/97", 35795.0))
    rule = RuleSpec([SENT_DIRECTLY], [DELETE_IT], [(0x20D, made)], name="Upload")
    flags_only = Value([], {"hasAfter": False, "hasBefore": False, "after": 35431.0, "before": 35795.0})
    moved = Value([], {"hasAfter": False, "hasBefore": False, "after": 35462.0, "before": 35765.0})
    # TimeParameter: Reserved, HasAfter, After (Status, then the date), HasBefore, Before
    clear_flags = ((after, zero * 2 + after, -8), (before, zero * 2 + before, -8))
    move = ((after, zero * 2 + struct.pack("<d", 35462.0), -8), (before, zero * 2 + struct.pack("<d", 35765.0), -8))

    def case(name, covers, value, changes, uploaded=False, delete=True):
        target = DATES_FILE.replace(".RWZ", f"{zlib.crc32(name.encode()) % 10000:04d}.RWZ")
        steps = ([traced(UPLOAD)] + (after_ok() if uploaded else []) + export_to(DATES_FILE)
                 + (press(0, DELETE) if delete else []) + [patched(DATES_FILE, target, *changes)]
                 + import_from(target))
        imported = expected(RuleSpec([SENT_DIRECTLY], [DELETE_IT], [(0x20D, value)], name="Upload"))
        return Case(name, "Options", covers, [rule], steps,
                    expect=[imported] if delete else [expected(rule), imported],
                    check=every(server_rows(name, 1 if delete else 2), trace_note(name)))

    made_text = ("\"sent directly to me, delete it, except if received between 1/1/97 and 12/31/97\"")
    first_ok = (made_text + ", OK (uploaded with both dates), the Rules Wizard again: the rule exported, deleted, "
                "and the export imported ")
    return [
        case("R4F_Dates_FlagsOnly", made_text + " exported, deleted, and the export imported with only HasAfter and "
             "HasBefore set to 0 (the dates kept); OK uploads", flags_only, clear_flags),
        case("R4F_Dates_Moved", "as R4F_Dates_FlagsOnly, with the dates moved too (2/1/97 and 11/30/97)", moved,
             move),
        case("R4F_Dates_Same", "as R4F_Dates_FlagsOnly, with nothing changed: the export imported as it is",
             expected_value(made), ()),
        case("R4F_Dates_FlagsOnly_Uploaded", first_ok + "with only HasAfter and HasBefore set to 0; OK uploads it "
             "again, with no date test", flags_only, clear_flags, uploaded=True),
        case("R4F_Dates_Moved_Uploaded", first_ok + "with HasAfter and HasBefore 0 and the dates moved; OK uploads "
             "it again, with no date test", moved, move, uploaded=True),
        case("R4F_Dates_Same_Uploaded", first_ok + "as it is; OK uploads it again, with the dates", expected_value(made),
             (), uploaded=True),
        case("R4F_Dates_FlagsOnly_Added", first_ok + "with only HasAfter and HasBefore set to 0, without deleting the "
             "rule first: both rules are kept and uploaded", flags_only, clear_flags, uploaded=True, delete=False),
    ]


def expected_value(value: Value) -> Value:
    """The value a rule made with `value` holds."""
    return Value([], dict(value.expect))


# ----- finding 2: Alice (a Contacts entry) uploaded and read back --------------------------------------------------

def descriptions_note(key: str):
    """A check: the window's description of each rule (o97corpus.describe_rules, taken before Export Rules) written
    to OUT/<key>.descriptions; never a problem."""
    def check(emu, built: Built) -> List[str]:
        os.makedirs(OUT, exist_ok=True)
        with open(os.path.join(OUT, key + ".descriptions"), "w") as f:
            for lines in built.descriptions or []:
                f.write(" |".join(lines) + "\n")
        return []
    return check


ALICE_RULES = [
    RuleSpec([(0xCC, people(ALICE))], [DELETE_IT], name="Sent to Alice"),
    RuleSpec([SENT_DIRECTLY], [DELETE_IT], [(0x1F8, people(ALICE))], name="Except Alice"),
    RuleSpec([SENT_DIRECTLY], [(0x12E, people(ALICE))], name="Forward to Alice"),
]


def _alice_cases() -> List[Case]:
    from .o97corpus import CONFLICT_SERVER, RULES_WIZARD, click
    from .o97corpus_bc import rule
    from .o97corpus_srv import LOCAL, TO_DELETED_ITEMS

    alice = Value([], {"displayNames": [ALICE.name]})
    back = [rule([(0xCC, alice)], [TO_DELETED_ITEMS], name="Sent to Alice"),
            rule([SENT_DIRECTLY], [TO_DELETED_ITEMS], [(0x1F8, alice)], name="Except Alice"),
            rule([SENT_DIRECTLY], [(0x12E, alice)], name="Forward to Alice")]
    return [
        Case("R4F_Alice_Upload", "Options", "uploaded: Alice Example (a Contacts entry, picked in the address book) in "
             "\"sent to\" (0x00CC), \"except if sent to\" (0x01F8) and \"forward it to\" (0x012E)", ALICE_RULES,
             check=every(server_rows("R4F_Alice_Upload", 3), descriptions_note("R4F_Alice_Upload"))),
        Case("R4F_Alice_ReadBack", "Options", "the server has R4F_Alice_Upload's rules; the profile has "
             "CreateRule_From's: Server drops that and reads each of the server's rules back from its restriction "
             "and actions", [], start=RULES_WIZARD + [click(CONFLICT_SERVER)], starts_with=LOCAL,
             server_from="R4F_Alice_Upload", expect=list(reversed(back)),
             check=every(server_rows("R4F_Alice_ReadBack", 4), descriptions_note("R4F_Alice_ReadBack"))),
    ]


# ----- finding 3: the order of the rows in Rules in Error ---------------------------------------------------------

# The two result windows' row adders, each LVM_INSERTITEMA at iItem 0 and then LVM_SETITEMA for the second column:
# Rules in Error's (the rule's name and the error's text) and New Messages of Interest's (a message's sender and
# subject)
ERRORS = {0x100186A5: "RulesInError.AddRow", 0x10032041: "NewMessages.AddRow",
          0x1003E516: "App.ReportRuleError"}  # (rule name, text): adds the row, then shows Rules in Error on top


def client_if_asked(emu) -> None:
    """A step: Client (1), if the Rules Wizard asks about the conflict between the profile's rules and the server's
    (dialog 234: its rules were saved since the last upload, with Update server Manually), so the window opens."""
    from .o97corpus import CONFLICT_CLIENT, RULE_LIST, _control, click

    try:
        _control(emu, RULE_LIST)
    except LookupError:
        print(f"NOTE conflict dialog: {user32.windows(emu)[user32.GetActiveWindow(emu)].text!r}", flush=True)
        click(CONFLICT_CLIENT)(emu)


def snapshot(label: str, title: str = "Rules in Error"):
    """A step: the rows of Outlook's window `title` now (top to bottom, as LVM_GETITEMTEXTA gives each index), kept
    under `label` for rows_are."""
    def step(emu):
        from .o97corpus_run import _list_rows, _top

        win = _top(emu, title)
        emu.state.setdefault("r4f_rows", {})[label] = None if win is None else (win.visible, _list_rows(emu, win))
    return step


def rows_are(key: str, **wanted: List[List[str]]):
    """A check: each snapshot's rows are `wanted[label]`; all the snapshots are written to OUT/<key>.rows."""
    def check(emu, built: Built) -> List[str]:
        got = emu.state.get("r4f_rows", {})
        os.makedirs(OUT, exist_ok=True)
        with open(os.path.join(OUT, key + ".rows"), "w") as f:
            for label, rows in got.items():
                f.write(f"{label}: {rows!r}\n")
        problems = []
        for label, rows in wanted.items():
            have = got.get(label)
            if have is None or have[1] != rows:
                problems.append(f"{label}: Rules in Error lists {have!r}, not {rows!r}")
        return problems
    return check


def _error_cases() -> List[Case]:
    from .o97corpus import MAILBOX_PATH, RULES_WIZARD, folder, settled, rule_steps
    from .o97corpus_r3a import original_deleted
    from .o97corpus_run import BUDGET, after_ok, arrive, click_main_window, delete_mailbox_folder
    from .o97corpus_ui import both, delivered

    long_name = "Q" * 255
    # Made in this order, so the window lists them Zulu, Alpha, Mike (New puts each rule at the top), and they run
    # in that order: neither their names' order nor the window's is the order the failures come in
    made = [RuleSpec([BUDGET], [(0x12C, folder(MAILBOX_PATH + [name]))], name=rule)
            for rule, name in (("Mike", long_name), ("Alpha", "Projets été 1997"), ("Zulu", "Projects"))]
    failed = [[rule, f"Cannot move to the '{name}' folder."]
              for rule, name in (("Mike", long_name), ("Alpha", "Projets été 1997"), ("Zulu", "Projects"))]
    gone = [delete_mailbox_folder(name) for name in ("Projects", "Projets été 1997", long_name)]
    # Budget mail with Kim only in Cc: the profile's uploaded rule ("sent directly to me") doesn't take it
    budget = arrive("Budget review", to=("bob",), cc=("kim",))
    # Mail with Kim the To recipient, PR_MESSAGE_TO_ME set as delivered() sets it: the server model doesn't work it out
    # from the recipients (see the report)
    to_kim = arrive("Hello again", extra=lambda server: {0x0057000B: True})
    last = RuleSpec([SENT_DIRECTLY], [DELETE_IT], name="Last")
    # every rule deleted (the three moves and the starting case's "Value"), and one made, so the files are plain
    replaced = [client_if_asked] + [step for _ in range(4) for step in press(0, DELETE)] + rule_steps(last)
    srca = ["Server-Requested Client Action", "  MoveCopy, Unable to create dest msg."]
    return [
        Case("R4F_Errors_ClientThenServer", "Options", "Outlook started with Move_Customers' rule (sent directly to "
             "me, move it to Customers; uploaded). Three rules for Budget mail made (Mike to the 255-Q folder, Alpha "
             "to Projets été 1997, Zulu to Projects; the window lists Zulu, Alpha, Mike), Update server Manually, "
             "OK; the three folders deleted, Budget mail arrives (Kim in Cc) and the client's three moves fail; "
             "then Customers deleted and mail sent directly to Kim arrives: the server's move fails and leaves a "
             "deferred error message. Rules in Error's rows each time", made,
             [traced(ERRORS)] + after_ok(*gone, budget, settled(), snapshot("client"), delete_mailbox_folder("Customers"),
                                         to_kim, settled(), snapshot("server"), click_main_window,
                                         manually=True)
             + replaced, expect=[expected(last)], starts_with="Move_Customers",
             check=every(rows_are("R4F_Errors_ClientThenServer", client=failed,
                                  server=[["Value", "Folder to move/copy to doesn't exist"]] + failed),
                         trace_note("R4F_Errors_ClientThenServer"))),
        Case("R4F_Errors_DamThenClient", "Options", "Outlook started with Move_Personal's rule (sent directly to me, "
             "move it to Archive in Personal Folders; uploaded, handed back to Outlook), mail delivered while it "
             "wasn't running and then deleted by another client, its deferred action message left: Rules in Error "
             "opens as Outlook starts with \"Server-Requested Client Action\". Left open, the Rules Wizard: three rules "
             "for Budget mail as R4F_Errors_ClientThenServer's, Update server Manually, OK; the folders deleted and "
             "Budget mail arrives (Kim in Cc): the three client moves fail", made,
             [traced(ERRORS)] + after_ok(*gone, budget, settled(), snapshot("client"), click_main_window,
                                         manually=True) + replaced,
             expect=[expected(last)], starts_with="Move_Personal",
             server_setup=both(delivered(), original_deleted("Hello")),
             start=[settled(), snapshot("start"), click_main_window] + RULES_WIZARD,
             check=every(rows_are("R4F_Errors_DamThenClient", start=[srca], client=failed + [srca]),
                         trace_note("R4F_Errors_DamThenClient"))),
    ]


# ----- PR_RULE_SEQUENCE across uploads -----------------------------------------------------------------------------

SEQUENCE_COUNTER = 0x10084D64  # RULESWIZ.DLL's static: each uploaded row's PR_RULE_SEQUENCE, then incremented (0x10035D14)


def sequences(label: str):
    """A step: the server's RuleOrganizer rows now (name, PR_RULE_SEQUENCE) and RULESWIZ's counter, kept under
    `label` for sequences_are."""
    def step(emu):
        from .o97corpus_srv import server_rules

        module = emu.module_named("RULESWIZ.DLL")
        counter = struct.unpack("<I", emu.read(module.base + SEQUENCE_COUNTER - PREFERRED_BASE, 4))[0]
        rows = sorted((r.get(0x66760003), r.get(0x6682001E)) for r in server_rules()(emu))
        emu.state.setdefault("r4f_sequences", {})[label] = (rows, counter)
    return step


def sequences_are(key: str, **wanted):
    """A check: each label's server rows (sequence, name) and counter are `wanted[label]`; all are written to
    OUT/<key>.sequences."""
    def check(emu, built: Built) -> List[str]:
        got = emu.state.get("r4f_sequences", {})
        os.makedirs(OUT, exist_ok=True)
        with open(os.path.join(OUT, key + ".sequences"), "w") as f:
            for label, value in got.items():
                f.write(f"{label}: rows {value[0]!r} counter {value[1]}\n")
        return [f"{label}: {got.get(label)!r}, not {value!r}" for label, value in wanted.items()
                if got.get(label) != value]
    return check


def _sequence_cases() -> List[Case]:
    from .o97corpus import IDOK, OPTIONS, click, rule_steps
    from .o97corpus_run import after_ok
    from .o97corpus_ui import UPDATE_NOW

    def named(name):
        return RuleSpec([SENT_DIRECTLY], [DELETE_IT], name=name)

    a, b, c = named("A"), named("B"), named("C")
    # Window 1: A made, Options > Update Now (the first upload), B made, OK (the second upload, from the same window
    # session); window 2: C made, and the case's OK (the third upload, after the window was closed and opened again)
    window = ([sequences("start"), click(OPTIONS), click(UPDATE_NOW), click(IDOK), sequences("update now")]
              + rule_steps(b) + after_ok(sequences("ok")) + rule_steps(c))
    return [
        Case("R4F_Sequence_ThreeUploads", "Options", "PR_RULE_SEQUENCE across uploads in one Outlook session: \"A\" "
             "made and Options > Update Now (A uploaded); \"B\" made and OK (B and A uploaded again from the same "
             "window); the Rules Wizard again, \"C\" made and OK (C, B, A uploaded). RULESWIZ numbers the rows from a "
             "static counter (0x10084D64) that nothing resets, so the sequences go on 0; 1, 2; 3, 4, 5", [a], window,
             expect=[expected(c), expected(b), expected(a)],
             check=every(lambda emu, built: sequences("end")(emu) or [], sequences_are(
                 "R4F_Sequence_ThreeUploads", start=([], 0), **{"update now": ([(0, "A")], 1)},
                 ok=([(1, "B"), (2, "A")], 3),
                 # one old row is left: Outlook 97 removes only every other old row (Outlook bugs §14)
                 end=([(2, "A"), (3, "C"), (4, "B"), (5, "A")], 6)))),
    ]


def cases() -> List[Case]:
    return _dates_cases() + _alice_cases() + _error_cases() + _sequence_cases()
