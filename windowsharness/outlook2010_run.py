"""Outlook 2010's own functions that run rules on a message, called on their own, as outlook2003_run.py does for Outlook
2003's. The account manager is in OLMAPI32.DLL.
"""
from __future__ import annotations

from . import mailaccounts, messaging, outlook2002_run, outlook2010_rules
from .winapi import HANDLERS
from .outlook2002_run import ARRIVED, IN_FOLDER, SENT  # noqa: F401 - what a message is, for callers
from .outlook2010_rules import BUDGET, PROFILE, Rules  # noqa: F401

PROFILE_NAME, COPY_STRING = 0x30D0DC84, 0x3001035F  # what Outlook's start sets from the session's profile (0x3002929E)
ACCOUNTS, OPEN_PROFILE = 0x30D07758, 0x30029462  # thiscall (the profile's name)
CLOSING = 0x30D0E538  # an event that Outlook's start makes (0x300289B2) and its end sets: a run without one stops
SET_CLASSES, CLASSES = 0x30008D9D, 0x30D255D8  # what Outlook's start calls (0x3000828B) to set its own classes' table


def emulator():
    """outlook2010_rules.emulator, ready to run rules too."""
    emu = outlook2010_rules.emulator()
    emu.libraries["OUTLRPC.DLL"] = messaging.path("2010", "OUTLRPC.DLL")  # asked whether a message is open in a window
    emu.call(SET_CLASSES, CLASSES, budget=BUDGET)
    mailaccounts.register(emu)
    mailaccounts.add(emu, PROFILE)
    name = emu.alloc_bytes(PROFILE.encode() + b"\0")
    emu.put_u32(PROFILE_NAME, emu.call(COPY_STRING, name, budget=BUDGET))
    emu.call(OPEN_PROFILE, name, this=ACCOUNTS, budget=BUDGET)
    emu.put_u32(CLOSING, HANDLERS["CreateEventA"][0](emu, 0, 1, 0, 0))
    return emu


class Mailbox(outlook2002_run.Mailbox):
    SESSION = outlook2010_rules.SESSION
    JOB, RUN, FREE_JOB, JOB_SIZE = 0x301605AC, 0x3016063F, 0x30162E37, 0x34  # thiscall
    JOB_REST, RUN_ARGUMENTS = (0, 0), (0, 1, 0, 0)
    RULES_IN_ERROR = 0x30A1AAD3  # thiscall (the rule's name, the error's text)
    ALERT_TEXT = 0x14  # where an alert has its text
    OFFICE_START = 0x300264DB
    NEW_ITEMS, NEW_ITEMS_ARGUMENTS, NEW_ITEMS_TEXT = 0x30A1AD99, 4, 0  # thiscall (the alert, two texts, the time)

    def _item_text(self, argument: int) -> str:
        return outlook2002_run._text(self.emu, self.emu.ptr(argument + self.ALERT_TEXT))
