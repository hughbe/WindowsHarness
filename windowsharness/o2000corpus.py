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

from . import exchange, o97corpus as c, o98corpus
from .binary import CACHE_DIR


def new_world(server: Optional[exchange.ExchangeServer] = None, mailbox: bool = True, windows95: bool = False,
              ansi_code_page: Optional[int] = None):
    """Outlook 2000 with Corporate or Workgroup mail support as a user's machine has it, up to the profile, as Outlook
    97's corpus makes it (o97corpus._new_world); returns the emulator and the server."""
    from . import outlook2000

    return c._new_world(server, mailbox, windows95, ansi_code_page, release=outlook2000.OUTLOOK2000)


# OUTLLIB 9.0.0.2711's definition tables: conditions, actions, exceptions. The texts are in OUTLLIBR.DLL.
DEFINITIONS = o98corpus.Definitions(0x3A420000, ((0x3A497670, 28), (0x3A497AD0, 28), (0x3A497F30, 24)), "OUTLLIBR.DLL")


def cases() -> List[c.Case]:
    from . import o2000corpus_r1

    return o2000corpus_r1.cases()


OUTLOOK2000 = dataclasses.replace(
    o98corpus.OUTLOOK98, prefix="Outlook2000", module="windowsharness.o2000corpus", new_world=new_world,
    offered=partial(o98corpus._outllib_offered, layout=DEFINITIONS), cases=cases,
    first_steps=[c.install_forms, c._contact],
    timings=os.path.join(CACHE_DIR, "o2000corpus-timings.json"))
CORPUS = OUTLOOK2000


if __name__ == "__main__":
    from windowsharness import o2000corpus  # the package's module, whose functions --jobs's workers find

    sys.exit(c.main(corpus=o2000corpus.OUTLOOK2000))
