"""The functions of Microsoft 365's classic Outlook that run rules on a message, called on their own, as
outlook2019_run.py does for Outlook 2019's.
"""
from __future__ import annotations

from . import outlook2019_rules, outlook2019_run, realmapi
from .outlook2002_run import ARRIVED, IN_FOLDER, SENT  # noqa: F401 - what a message is, for callers
from .outlook365_rules import OUTLOOK365, Rules  # noqa: F401

RUNS = outlook2019_run.Runs(
    classes=0x1400211F0, profile_name=0x142805D90, open_profile=0x1402497C8,
    closing=0x142802E70, job=0x140B9A9D0, run=0x140B9ADFC, free_job=0x14098066C,
    rules_in_error=0x141063988, new_items=0x1411B2FDC, office_start=0x1403F9D24)
# One step of Outlook's start, which it describes as "Required for opening DRM messages": it makes an object of MSO.DLL's
# that a new mail item must have, or Outlook ends itself. It reads its settings, and nothing about a licence for Office.
RIGHTS_MANAGEMENT = 0x14048B520


def emulator():
    """Microsoft 365's classic Outlook's rules emulator, ready to run rules too."""
    emu = outlook2019_run.emulator("365", OUTLOOK365, RUNS)
    emu.call(outlook2019_rules.at(emu, RIGHTS_MANAGEMENT), 0, budget=realmapi.BUDGET)
    return emu


class Mailbox(outlook2019_run.Mailbox):
    def __init__(self, emu):
        super().__init__(emu, OUTLOOK365, RUNS)
