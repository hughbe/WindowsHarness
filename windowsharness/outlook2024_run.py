"""The functions of Outlook 2024 that run rules on a message, called on their own, as outlook2019_run.py
does for Outlook 2019's.
"""
from __future__ import annotations

from . import outlook2019_run
from .outlook2002_run import ARRIVED, IN_FOLDER, SENT  # noqa: F401 - what a message is, for callers
from .outlook2024_rules import OUTLOOK2024, Rules  # noqa: F401

RUNS = outlook2019_run.Runs(
    classes=0x140281234, profile_name=0x14248A8D0, open_profile=0x14044D668,
    closing=0x142487988, job=0x140863D70, run=0x14098E0C0, free_job=0x140863D00,
    rules_in_error=0x14172E568, new_items=0x1417408DC, office_start=0x140351D90)


def emulator():
    """Outlook 2024's rules emulator, ready to run rules too."""
    return outlook2019_run.emulator("2024", OUTLOOK2024, RUNS)


class Mailbox(outlook2019_run.Mailbox):
    def __init__(self, emu):
        super().__init__(emu, OUTLOOK2024, RUNS)
