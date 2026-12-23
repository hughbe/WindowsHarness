"""Outlook 2003's own functions that run rules on a message, called on their own, as outlook2002_run.py does for Outlook
2002's.

The account manager is in MSMAPI32.DLL and registered as setup registers it (mailaccounts.py). OUTLLIB keeps the open
profile's name twice, for looking up the user's addresses (PROFILE_NAME) and for opening accounts (ACCOUNTS), and
Outlook's start sets both from the session's profile (at 0x3005D7F1).
"""
from __future__ import annotations

from . import mailaccounts, messaging, outlook2002_run, outlook2003_rules
from .outlook2002_run import ARRIVED, IN_FOLDER, SENT  # noqa: F401 - what a message is, for callers
from .outlook2003_rules import BUDGET, PROFILE, Rules  # noqa: F401

PROFILE_NAME, COPY_STRING = 0x30700BD8, 0x3005CC9C
ACCOUNTS, OPEN_PROFILE = 0x30700D90, 0x3005DAEA  # thiscall (the profile's name)


def emulator():
    """outlook2003_rules.emulator, ready to run rules too."""
    emu = outlook2003_rules.emulator()
    emu.libraries["OUTLRPC.DLL"] = messaging.path("2003", "OUTLRPC.DLL")  # asked whether a message is open in a window
    mailaccounts.register(emu)
    mailaccounts.add(emu, PROFILE)
    name = emu.alloc_bytes(PROFILE.encode() + b"\0")
    emu.put_u32(PROFILE_NAME, emu.call(COPY_STRING, name, budget=BUDGET))
    emu.call(OPEN_PROFILE, name, this=ACCOUNTS, budget=BUDGET)
    return emu


class Mailbox(outlook2002_run.Mailbox):
    SESSION = outlook2003_rules.SESSION
    JOB, RUN, FREE_JOB, JOB_SIZE = 0x305FC972, 0x305FD62E, 0x305FBFDE, 0x4C  # thiscall
    JOB_REST, RUN_ARGUMENTS = (0, 0, 0), (0, 1, 0, 0)
    OFFICE_START = 0x3005A381
    RULES_IN_ERROR = 0x306237DC  # thiscall (the rule's name, the error's text)
    NEW_ITEMS, NEW_ITEMS_ARGUMENTS, NEW_ITEMS_TEXT = 0x306236FD, 4, 2  # (the session, the message, the text, a flag)
