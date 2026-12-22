"""Outlook 98's third round of corpus cases (o98corpus): how rules are made and edited in its Rules Wizard, the
window's buttons, its rules files (Export, Import and its own), the Exchange server unavailable or holding another
client's rules, the Inbox Assistant conversion, and what was known only from Outlook 98's code.

    python -m windowsharness.o98corpus_r3 --out DIR [--only NAME...] [--coverage FILE] [--jobs N]

The cases are in one module per area: o98corpus_r3a (the wizard, the window and Create Rule), o98corpus_r3b (files),
o98corpus_r3c (the server and the conversion), o98corpus_r3d (values and failing actions) and o98corpus_r3e (Outlook 97's
bugs). This module has what they share. Outlook 97's cases (o97corpus's modules) are used where their steps are the same in
Outlook 98.

What each case saw (every message Outlook showed, the descriptions, the rules files on the disk, the server's rows, and what
the area's checks note) is written as JSON to the folder in R3_NOTES (when it is set), one file per case, for the write-up.
"""

from __future__ import annotations

import json
import os
import struct
import sys
from dataclasses import replace
from typing import Callable, Dict, List

from . import o97corpus as c, o98corpus

NOTES = os.environ.get("R3_NOTES") or os.environ.get("R4_NOTES")  # the folder the notes go to, when set
W = list(o98corpus.OUTLOOK98.rules_wizard)  # Tools > Rules Wizard...

# The first page's list: the two events, then the templates
ARRIVE, SENT, MOVE_FROM, NOTIFY_IMPORTANT, MOVE_CONTENT, DELETE_CONVERSATION, FLAG_FROM, ASSIGN_SENT, ASSIGN_CONTENT, \
    MOVE_SENT, STOP_ALL = range(11)
NOT_SET = "A value in the 'Rule description' box has not been set."


def new(template: int = ARRIVE) -> List[Callable]:
    """New... in the window, and the type of rule at `template` picked from the first page's list."""
    return [c.click(c.NEW)] + pick_type(template)


def pick_type(template: int) -> List[Callable]:
    """The type of rule at `template` clicked in the first page's list. (Outlook takes each type the selection passes
    over as picked, so going to it with the arrow keys would change the rule several times.)"""
    return [lambda emu: c._click_list_item(emu, c._control(emu, c.TEMPLATES), template)]


def remember(emu, **values) -> None:
    """Values for the case's note, besides what every case's note has."""
    emu.state.setdefault("noted", {}).update(values)


def noting(key: str, value: Callable):
    """A step: what `value(emu)` gives now, kept under `key` for the case's note."""
    def step(emu):
        remember(emu, **{key: value(emu)})
    return step


def write_note(name: str, values: Dict) -> None:
    if not NOTES:
        return
    os.makedirs(NOTES, exist_ok=True)
    damaged = values.pop("damaged", None)
    if damaged is not None:  # the file the case damaged, for the library's tests, in a folder beside the notes'
        folder = os.path.join(os.path.dirname(os.path.abspath(NOTES)), "Damaged")
        os.makedirs(folder, exist_ok=True)
        with open(os.path.join(folder, name + "_Damaged.rwz"), "wb") as f:
            f.write(damaged)
    with open(os.path.join(NOTES, name + ".json"), "w", encoding="utf-8") as f:
        json.dump(values, f, indent=1, default=lambda v: v.hex() if isinstance(v, (bytes, bytearray)) else repr(v))


NET_FOLDERS = {"name": "#NET FOLDERS#", "enabled": False, "elements": ["0x00E7", "0x0141"]}  # Outlook's own rule


def rules_problems(data: bytes, wanted: List[Dict], label: str, encoding: str = "cp1252") -> List[str]:
    """How a rules file Outlook 98 wrote (a G1 stream at 970812) differs from the rules `wanted` (o97corpus.expected's
    dicts) in their number, names, order, whether each is on, and their elements. The values aren't read here:
    OutlookRulesReader's tests check them against the manifest. A rule's record starts with its name and Enabled, and
    each element's with the CRuleElement class reference 0x8001 (or, for the file's first, the class itself) and its
    ID."""
    count = struct.unpack_from("<H", data, 36)[0] if len(data) >= 38 else None
    if count != len(wanted):
        return [f"{label} holds {count} rules, not {len(wanted)}"]
    problems, at, starts = [], 38, []
    for rule in wanted:
        name = rule["name"]
        if not name:  # a name the case leaves to Outlook, or an empty one, which can't be looked for
            return problems
        text = name.encode(encoding)
        size = bytes([len(text)]) if len(text) < 0xFF else b"\xff" + struct.pack("<H", len(text))
        found = data.find(size + text + struct.pack("<I", rule.get("enabledValue", rule["enabled"])), at)
        if found < 0:
            return problems + [f"{label} has no {name!r} (enabled: {rule['enabled']}) in its place"]
        starts.append(found)
        at = found + len(text) + 5
    for rule, start, end in zip(wanted, starts, starts[1:] + [len(data)]):
        record = data[start:end]
        for element in rule["elements"]:
            ident = struct.pack("<I", int(element, 16))
            if b"\x01\x80" + ident not in record and b"CRuleElement" + ident not in record:
                problems.append(f"{label}'s {rule['name']!r} has no {element}")
        got = record.count(b"\x01\x80") + record.count(b"CRuleElement") - 2  # its 0x0190 and 0x0064
        if got != len(rule["elements"]):
            problems.append(f"{label}'s {rule['name']!r} has {got} elements, not {len(rule['elements'])}")
    return problems


def _files_problems(case: c.Case, built) -> List[str]:
    """How the case's export and Outlook's own copy differ from the rules the case expects. The own copy starts with
    Outlook's `#NET FOLDERS#`, except when it was saved with "Update Exchange server" set to Manually."""
    wanted = case.expect if case.expect is not None else [c.expected(r) for r in reversed(case.rules)]
    encoding = f"cp{case.ansi_code_page}" if case.ansi_code_page else "cp1252"
    problems = rules_problems(built.export, wanted, "the export", encoding) if built.export is not None else []
    if built.own is not None:
        own = case.expect_own if case.expect_own is not None else wanted
        if b"#NET FOLDERS#" in built.own[38:60] and (not own or own[0]["name"] != NET_FOLDERS["name"]):
            own = [NET_FOLDERS] + own
        problems += rules_problems(built.own, own, "Outlook's own copy", encoding)
    return problems


def _with_note(case: c.Case) -> c.Case:
    """The case, with its files checked against the rules it expects, and what it saw written to its note once its own
    check has run."""
    then = case.check

    def check(emu, built) -> List[str]:
        from . import o98corpus_r3c
        from .o98corpus_r2 import server_rows

        problems = then(emu, built) if then is not None else []
        problems += _files_problems(case, built)
        values = {"messages": built.messages, "descriptions": built.descriptions, "ended": built.ended,
                  "files": {path: len(data) for path, data in emu.files.items() if path.endswith(".RWZ")},
                  **emu.state.get("noted", {})}
        if case.mailbox:
            try:
                values["server_rules"] = server_rows(emu)
                values["other_server_rules"] = o98corpus_r3c.assistant_rows(emu)
            except StopIteration:  # no Exchange server
                pass
        write_note(f"{c.current().prefix}_{case.section}_{case.name}", values)
        return problems
    return replace(case, check=check)


def cases() -> List[c.Case]:
    from . import o98corpus_r3a, o98corpus_r3b, o98corpus_r3c, o98corpus_r3d, o98corpus_r3e

    return [_with_note(case) for module in (o98corpus_r3a, o98corpus_r3b, o98corpus_r3c, o98corpus_r3d,
                                                  o98corpus_r3e)
            for case in module.cases()]


SECTIONS = {
    "Rules": "Rules made in the new-rule wizard: each type of rule on its first page with the elements it starts with, "
             "Back, Cancel and Finish on each page, values not set, and the rule's name; and Create Rule... in the "
             "Actions menu of a received message's window.",
    "Window": "The Rules Wizard window's buttons: Copy, Modify, Rename, Delete, Move Up, Move Down, a rule turned on "
              "or off in the list, and Cancel.",
    "Files": "Rules files: Export Rules and Import Rules with their file dialogs, damaged files and Outlook 97's, saves "
             "that fail, and the name of Outlook's own file for each profile.",
    "Unavailable": "The Exchange server unavailable when Outlook starts, when the Rules Wizard opens, at OK, during the "
                   "upload and when a rule runs.",
    "OtherClients": "Rules other clients wrote on the server: read back under Outlook's own provider, and left alone "
                    "under others.",
    "Conversion": "The Inbox Assistant's rules on the server when the Rules Wizard opens: its question, and what each "
                  "rule becomes.",
    "Running": "Rules as mail arrives: the date span with messages at its edges, and actions that fail.",
    "Loaded": "Rules files with elements the Rules Wizard can't make: those Outlook 98 defines but doesn't offer, and "
              "those it doesn't define.",
    "OldBugs": "What makes Outlook 97's bugs appear (OutlookBugs.md), done in Outlook 98.",
}

INTRO = list(o98corpus.INTRO) + [
    "This is the third round: making and editing rules, the Rules Wizard window, rules files, the Exchange server "
    "unavailable or holding another client's rules, and the Inbox Assistant conversion.", ""]

ROUND3 = replace(o98corpus.OUTLOOK98, module="windowsharness.o98corpus_r3", cases=cases, intro=INTRO,
                 sections=SECTIONS)
CORPUS = ROUND3


if __name__ == "__main__":
    from windowsharness import o98corpus_r3  # the package's module, whose functions --jobs's workers find

    sys.exit(c.main(corpus=o98corpus_r3.ROUND3))
