"""The functions of Outlook 2021 that run rules on a message, called on their own, as outlook2019_run.py
does for Outlook 2019's.
"""
from __future__ import annotations

from . import outlook2019_run
from .outlook2002_run import ARRIVED, IN_FOLDER, SENT  # noqa: F401 - what a message is, for callers
from .outlook2021_rules import OUTLOOK2021, Rules  # noqa: F401

RUNS = outlook2019_run.Runs(
    classes=(0x1422BA860, 0x14227C7C0, 0x141D3E2D0), profile_name=0x1422B9628, open_profile=0x1402D3824,
    closing=0x142293BF8, job=0x14156166C, run=0x1415633C0, free_job=0x1415617D0,
    rules_in_error=0x14156A5C0, new_items=0x141586B00, office_start=0x14039C4B4)


def emulator():
    """Outlook 2021's rules emulator, ready to run rules too."""
    return outlook2019_run.emulator("2021", OUTLOOK2021, RUNS)


class Mailbox(outlook2019_run.Mailbox):
    def __init__(self, emu):
        super().__init__(emu, OUTLOOK2021, RUNS)
