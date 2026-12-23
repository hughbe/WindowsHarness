"""Outlook 2013's own functions that run rules on a message, called on their own, as outlook2010_run.py does for Outlook
2010's.
"""
from __future__ import annotations

from . import mailaccounts, messaging, outlook2010_run, outlook2013_rules
from .outlook2002_run import ARRIVED, IN_FOLDER, SENT  # noqa: F401 - what a message is, for callers
from .outlook2013_rules import BUDGET, PROFILE, Rules  # noqa: F401
from .winapi import HANDLERS

PROFILE_NAME, COPY_STRING = 0x0130541C, 0x00420247  # what Outlook's start sets from the session's profile (0x004344ED)
ACCOUNTS, OPEN_PROFILE = 0x012DCEC8, 0x004346A6  # thiscall (the profile's name)
CLOSING = 0x01303308  # an event that Outlook's start makes (0x00433C64) and its end sets: a run without one stops
SET_CLASSES, CLASSES = 0x00410E0B, 0x01300048  # what Outlook's start calls (0x004102E0) to set its own classes' table


def emulator():
    """outlook2013_rules.emulator, ready to run rules too."""
    emu = outlook2013_rules.emulator()
    messaging.install_outlrpc(emu, "2013")  # asked whether a message is open in a window
    emu.call(SET_CLASSES, CLASSES, budget=BUDGET)
    mailaccounts.register(emu)
    mailaccounts.add(emu, PROFILE)
    name = emu.alloc_bytes(PROFILE.encode() + b"\0")
    emu.put_u32(PROFILE_NAME, emu.call(COPY_STRING, name, budget=BUDGET))
    emu.call(OPEN_PROFILE, name, this=ACCOUNTS, budget=BUDGET)
    emu.put_u32(CLOSING, HANDLERS["CreateEventA"][0](emu, 0, 1, 0, 0))
    return emu


class Mailbox(outlook2010_run.Mailbox):
    SESSION = outlook2013_rules.SESSION
    JOB, RUN, FREE_JOB, JOB_SIZE = 0x00EDF5AD, 0x00EDF6C1, 0x00EDF638, 0x34  # thiscall
    RULES_IN_ERROR = 0x00F0626A  # stdcall (the rule's name, the error's text)
    NEW_ITEMS = 0x00F0D8AB  # stdcall (the alert, two texts, the time)
    OFFICE_START = 0x0043252F
