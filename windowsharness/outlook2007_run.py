"""Outlook 2007's own functions that run rules on a message, called on their own, as outlook2003_run.py does for Outlook
2003's. The account manager is in OLMAPI32.DLL.
"""
from __future__ import annotations

from . import mailaccounts, messaging, outlook2002_run, outlook2007_rules
from .outlook2002_run import ARRIVED, IN_FOLDER, SENT  # noqa: F401 - what a message is, for callers
from .outlook2007_rules import BUDGET, PROFILE, Rules  # noqa: F401

PROFILE_NAME, COPY_STRING = 0x30A7FA04, 0x30024CFF  # what Outlook's start sets from the session's profile (0x30025D71)
ACCOUNTS, OPEN_PROFILE = 0x30A73910, 0x30025EBF  # thiscall (the profile's name)


def emulator():
    """outlook2007_rules.emulator, ready to run rules too."""
    emu = outlook2007_rules.emulator()
    emu.libraries["OUTLRPC.DLL"] = messaging.path("2007", "OUTLRPC.DLL")  # asked whether a message is open in a window
    mailaccounts.register(emu)
    mailaccounts.add(emu, PROFILE)
    name = emu.alloc_bytes(PROFILE.encode() + b"\0")
    emu.put_u32(PROFILE_NAME, emu.call(COPY_STRING, name, budget=BUDGET))
    emu.call(OPEN_PROFILE, name, this=ACCOUNTS, budget=BUDGET)
    return emu


class Mailbox(outlook2002_run.Mailbox):
    SESSION = outlook2007_rules.SESSION
    JOB, RUN, FREE_JOB, JOB_SIZE = 0x3065469F, 0x30342202, 0x30568D36, 0x34  # thiscall
    JOB_REST, RUN_ARGUMENTS = (0, 0, 0), (0, 1, 0, 0)
    OFFICE_START = 0x3002060B
    RULES_IN_ERROR = 0x303B1CAE  # thiscall (the rule's name, the error's text)
    NEW_ITEMS, NEW_ITEMS_ARGUMENTS, NEW_ITEMS_TEXT = 0x304DEE5F, 4, 2  # (the session, the message, the text, a flag)
