"""Outlook 2000's first round of corpus cases (o2000corpus)."""

from __future__ import annotations

from typing import List, Optional

from . import o97corpus as c, o98corpus, o98corpus_r1 as r1

# The elements the new-rule wizard offers, page by page, for each event, read from the wizard's check lists: Outlook
# 98's, with the six actions Outlook 2000 adds.
NEW_ACTIONS = [0x14A, 0x147, 0x148, 0x144, 0x146, 0x149]
RECEIVED = (r1.RECEIVED[0], [0x12C, 0x139, 0x12D, 0x14A, 0x12E, 0x147, 0x148, 0x144, 0x12F, 0x146, 0x130, 0x131, 0x132,
                             0x133, 0x136, 0x149, 0x137, 0x13F, 0x142], r1.RECEIVED[2])
SENT = r1.SENT


def plain(element: int) -> Optional[c.Value]:
    if element in (0x147, 0x144):
        return c.people(c.ALICE)
    if element == 0x149:
        return o98corpus.office_file("C:\\WINDOWS\\NOTEPAD.EXE")
    return r1.plain(element)


def cases() -> List[c.Case]:
    return c._element_cases(RECEIVED, SENT, plain)
