"""Outlook 98's fourth round of corpus cases (o98corpus): its junk filter, the server rules with an out-of-office reply
or a bounce, the Exchange client's Inbox Assistant and Out of Office Assistant in Outlook 98, mail exactly at the bounds
of a size range, and a server whose rules table keeps its rows.

    python -m windowsharness.o98corpus_r4 --out DIR [--only NAME...] [--coverage FILE] [--jobs N]

The cases are in one module per area, o98corpus_r4a to o98corpus_r4e, and are checked and noted as the third round's
are (o98corpus_r3); the notes go to the folder in R4_NOTES."""

from __future__ import annotations

import struct
import sys
from dataclasses import replace
from typing import Dict, List, Optional

from . import o97corpus as c, o98corpus, o98corpus_r3 as r3


def rule_flags(data: bytes, names) -> Dict[str, Optional[List[int]]]:
    """{name: [Enabled, ServerRule, Flags]} of each of these rules in a file Outlook 98 wrote (a G1 stream at 970812), or
    None for one that isn't in it. A rule's record is its name, Enabled, RunError, ServerRule and Flags."""
    found: Dict[str, Optional[List[int]]] = {}
    for name in names:
        text = name.encode("cp1252")
        at = data.find(bytes([len(text)]) + text)
        found[name] = None if at < 0 else [struct.unpack_from("<I", data, at + 1 + len(text) + n)[0] for n in (0, 8, 12)]
    return found


def flags_are(**wanted):
    """A check: these fields of Outlook's own copy and of the export: {name: Flags}, given as own={...}, export={...}."""
    def check(emu, built) -> List[str]:
        problems = []
        for label, rules in wanted.items():
            got = rule_flags(getattr(built, label) or b"", rules)
            problems += [f"{label}: {name!r} has [Enabled, ServerRule, Flags] {got[name]}, not {want}"
                         for name, want in rules.items() if got[name] != want]
        return problems
    return check


def cases() -> List[c.Case]:
    from . import o98corpus_r4a, o98corpus_r4b, o98corpus_r4c, o98corpus_r4d, o98corpus_r4e

    modules = (o98corpus_r4a, o98corpus_r4b, o98corpus_r4c, o98corpus_r4d, o98corpus_r4e)
    return [r3._with_note(case) for module in modules for case in module.cases()]


SECTIONS = {
    "JunkFilter": "Outlook 98's junk filter (OUTLAS.DLL): the rules Outlook makes when Junk E-mail or Adult Content is "
                  "turned on in the Organize pane, its lists of senders, which messages it marks, and the conditions "
                  "\"suspected to be junk e-mail\" and \"containing adult content\" with it on and off.",
    "ServerActions": "Server rules with an out-of-office reply or a bounce, which Outlook 98 has no action for: converted "
                     "from the Inbox Assistant, and read back with Server in the conflict dialog.",
    "Assistants": "The Exchange client's Inbox Assistant and Out of Office Assistant opened from Outlook 98's Tools menu, the rows they "
                  "write, and the switch between the Inbox Assistant and the Rules Wizard in the Add-In Manager.",
    "SizeBounds": "Mail exactly at the bounds of \"with a size in a specific range\" and of its exception.",
    "KeptRows": "A server whose rules table keeps the rows it had when it was opened (KeepsRows_), beside one whose table drops a deleted "
                "row at once (DropsRows_): the Inbox Assistant conversion, and what an upload leaves of Outlook's old rules.",
}

INTRO = list(o98corpus.INTRO) + [
    "This is the fourth round: the junk filter, the server rules with an out-of-office reply or a bounce, the Inbox "
    "Assistant and the Out of Office Assistant opened from Outlook 98's menu, mail exactly at the bounds of a size range, "
    "and a server whose rules table keeps its rows.", ""]

ROUND4 = replace(o98corpus.OUTLOOK98, module="windowsharness.o98corpus_r4", cases=cases, intro=INTRO, sections=SECTIONS)
CORPUS = ROUND4


if __name__ == "__main__":
    from windowsharness import o98corpus_r4  # the package's module, whose functions --jobs's workers find

    sys.exit(c.main(corpus=o98corpus_r4.ROUND4))
