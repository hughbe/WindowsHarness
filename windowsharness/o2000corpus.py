"""A corpus of Outlook 2000 rules files, each made by Outlook 2000's own Rules Wizard (in OUTLLIB.DLL 9.0, which
rwiz1.ecf names) and saved by its own code: Export Rules writes the export, and OK writes Outlook's own copy.

The runner is o97corpus's (Case, RuleSpec, the steps, build, the parallel runner, the manifest, coverage), and the way
to work OUTLLIB's Rules Wizard is o98corpus's; this module gives them what differs for Outlook 2000: the world, where
OUTLLIB 9.0 keeps its definitions, and the cases (o2000corpus_r1).

    python -m windowsharness.o2000corpus --out DIR [--only NAME...] [--coverage FILE] [--jobs N]

writes DIR/<section>/Outlook2000_<name>.rwz (the export), Outlook2000_<name>_Own.rwz (Outlook's own copy),
DIR/Outlook2000Corpus.json and DIR/Outlook2000Corpus.md.
"""

from __future__ import annotations

import dataclasses
import os
import sys
from functools import partial
from typing import List, Optional

from . import exchange, o97corpus as c, o98corpus, processes, user32
from .binary import CACHE_DIR


def new_world(server: Optional[exchange.ExchangeServer] = None, mailbox: bool = True, windows95: bool = False,
              ansi_code_page: Optional[int] = None):
    """Outlook 2000 with Corporate or Workgroup mail support as a user's machine has it, up to the profile, as Outlook
    97's corpus makes it (o97corpus._new_world); returns the emulator and the server."""
    from . import outlook2000

    return c._new_world(server, mailbox, windows95, ansi_code_page, release=outlook2000.OUTLOOK2000)


# OUTLLIB 9.0.0.2711's definition tables: conditions, actions, exceptions. The texts are in OUTLLIBR.DLL.
DEFINITIONS = o98corpus.Definitions(0x3A420000, ((0x3A497648, 29), (0x3A497AD0, 28), (0x3A497F30, 24)), "OUTLLIBR.DLL")


def assistant_seen(emu) -> None:
    """A step: assistant_shown's answer now, kept for a case in which Outlook may have ended by the time it is
    checked."""
    emu.state["assistant"] = _assistant_problems(emu)


def assistant_shown(emu, _built) -> List[str]:
    """What is wrong when the Office Assistant isn't shown."""
    return emu.state["assistant"] if "assistant" in emu.state else _assistant_problems(emu)


# Where MSO9.DLL's licence verification ends the program: its idle task 0x30946E2D calls 0x30CD0E95, whose
# TerminateProcess (at 0x30CD0ED4) returns here. MSO9.DLL has one more TerminateProcess, at 0x30BA6A27.
LICENCE_CHECK_ENDS = 0x30CD0EDA


def ended_by_licence_check(stopped) -> bool:
    """Whether Outlook was ended by Office's licence verification, which finds no registry information made from a
    product key (outlook2000.REGISTERED_TO): by TerminateProcess(1), called from that check."""
    return (stopped.kind == "exit" and "TerminateProcess(1)" in str(stopped)
            and getattr(stopped, "caller", 0) == LICENCE_CHECK_ENDS)


def _assistant_problems(emu) -> List[str]:
    """The Assistant's server (AGENTSVR.EXE, Microsoft Agent) runs as a process of its own, and the character is its
    visible AGENTANIM window."""
    running = [p for p in processes.processes(emu).values() if (p.module_path or b"").upper().endswith(b"AGENTSVR.EXE")
               and not getattr(p, "ended", False)]
    shown = [w for w in user32.windows(emu).values() if w.cls.name.upper() == "AGENTANIM" and w.visible]
    return [] if running and shown else ["the Office Assistant isn't shown"]


def cases() -> List[c.Case]:
    from . import o2000corpus_r1

    return o2000corpus_r1.cases()


INTRO = ["Rules files made by Outlook 2000's own Rules Wizard (in `OUTLLIB.DLL` 9.0.0.2711), run in the emulator "
         "harness (`windowsharness/o2000corpus.py`). Each case is a user's steps in the wizard and its window. "
         "`Outlook2000_<section>_<case>.rwz` is what Export Rules wrote, before OK, and `_Own.rwz` is Outlook 2000's "
         "own copy, which OK writes, in `%APPDATA%\\Microsoft\\Outlook\\<profile name>.RWZ`. Its own copy starts "
         "with a rule of its own, `#NET FOLDERS#` (`0x00E7` and `0x0141`, turned off), which Export Rules leaves out. "
         "`Outlook2000Corpus.json` says what was typed in for each case; its `rules` are the export's, and its "
         "`ownRules` the own copy's when they differ.", "",
         "Outlook 2000 was installed as its Windows Installer package says for Corporate or Workgroup mail support on "
         "Windows NT 4.0, with its own MAPI and Exchange client, and `AdContac.dll` as the custom action. The Office "
         "Assistant was shown in every case. Only the Exchange server is the harness's model, built from the Exchange "
         "protocol documents. No product key was used, so Office's licence verification shows \"Required registry "
         "information is missing and this application cannot run.\" as Outlook starts, in every case.", ""]

SECTIONS = {
    "Conditions": "Every condition the new-rule wizard offers, alone. `_Sent` cases are in a rule for sent messages.",
    "Actions": "Every action the new-rule wizard offers, alone. `_Sent` cases are in a rule for sent messages.",
    "Exceptions": "Every exception the new-rule wizard offers, alone. `_Sent` cases are in a rule for sent messages.",
    "Rules": "The other types of rule on the wizard's first page, a rule with no conditions, and \"stop processing "
             "more rules\".",
    "Options": "Export then Import, the rules file Outlook keeps itself, and an Outlook 97 file imported.",
    "Versions": "The version stamp: several words in one element, a file for Outlook 98, files of Outlook 98 and of "
                "other stamps imported, and files with elements only Outlook 2000 and later have.",
}

OUTLOOK2000 = dataclasses.replace(
    o98corpus.OUTLOOK98, prefix="Outlook2000", module="windowsharness.o2000corpus", new_world=new_world,
    offered=partial(o98corpus._outllib_offered, layout=DEFINITIONS), cases=cases,
    first_steps=[c.install_forms, c._contact], every_case=assistant_shown, ends_itself=ended_by_licence_check, intro=INTRO,
    sections=SECTIONS, timings=os.path.join(CACHE_DIR, "o2000corpus-timings.json"))
CORPUS = OUTLOOK2000


if __name__ == "__main__":
    from windowsharness import o2000corpus  # the package's module, whose functions --jobs's workers find

    sys.exit(c.main(corpus=o2000corpus.OUTLOOK2000))
