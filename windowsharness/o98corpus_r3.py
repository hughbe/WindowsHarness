"""Outlook 98's third round of corpus cases (o98corpus): how rules are made and edited in its Rules Wizard, the
window's buttons, its rules files (Export, Import and its own), the Exchange server unavailable or holding another
client's rules, the Inbox Assistant conversion, and what was known only from Outlook 98's code.

    python -m windowsharness.o98corpus_r3 --out DIR [--only NAME...] [--coverage FILE] [--jobs N]

The cases are in one module per area: o98corpus_r3a (the wizard, the window and Create Rule), o98corpus_r3b (files),
o98corpus_r3c (the server and the conversion) and o98corpus_r3d (values, failing actions and Outlook 97's bugs). This
module has what they share. Outlook 97's cases (o97corpus's modules) are used where their steps are the same in
Outlook 98.

What each case saw (every message Outlook showed, the descriptions, the server's rows, and what the area's checks
note) is written as JSON to the folder in R3_NOTES (when it is set), one file per case, for the write-up.
"""

from __future__ import annotations

import json
import os
import sys
from dataclasses import replace
from typing import Callable, Dict, List

from . import o97corpus as c, o98corpus

NOTES = os.environ.get("R3_NOTES")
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
    with open(os.path.join(NOTES, name + ".json"), "w", encoding="utf-8") as f:
        json.dump(values, f, indent=1, default=lambda v: v.hex() if isinstance(v, (bytes, bytearray)) else repr(v))


def _with_note(case: c.Case) -> c.Case:
    """The case, with what it saw written to its note once its own check has run."""
    then = case.check

    def check(emu, built) -> List[str]:
        from .o98corpus_r2 import server_rows

        problems = then(emu, built) if then is not None else []
        values = {"messages": built.messages, "descriptions": built.descriptions, "ended": built.ended,
                  **emu.state.get("noted", {})}
        if case.mailbox:
            try:
                values["server_rules"] = server_rows(emu)
            except StopIteration:  # no Exchange server
                pass
        write_note(f"{c.current().prefix}_{case.section}_{case.name}", values)
        return problems
    return replace(case, check=check)


def cases() -> List[c.Case]:
    from . import o98corpus_r3a

    return [_with_note(case) for module in (o98corpus_r3a,) for case in module.cases()]


SECTIONS = {
    "Rules": "Rules made in the new-rule wizard: each type of rule on its first page with the elements it starts with, "
             "Back, Cancel and Finish on each page, values not set, and the rule's name; and Create Rule... in the "
             "Actions menu of a received message's window.",
    "Window": "The Rules Wizard window's buttons: Copy, Modify, Rename, Delete, Move Up, Move Down, a rule turned on "
              "or off in the list, and Cancel.",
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
