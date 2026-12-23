"""Outlook 2016's own functions that run rules on a message, called on their own, as outlook2013_run.py does for Outlook
2013's. This is the 64-bit build, so functions take their arguments in registers.
"""
from __future__ import annotations

from unicorn.x86_const import (UC_X86_REG_R8, UC_X86_REG_R9, UC_X86_REG_RAX, UC_X86_REG_RCX, UC_X86_REG_RDX,
                               UC_X86_REG_RIP, UC_X86_REG_RSP)

from . import mailaccounts, messaging, outlook2010_run, outlook2016_rules, realmapi
from .outlook2002_run import ARRIVED, IN_FOLDER, SENT  # noqa: F401 - what a message is, for callers
from .outlook2016_rules import BUDGET, PROFILE, Rules, _call, at  # noqa: F401
from .winapi import HANDLERS

PROFILE_NAME, COPY_STRING = 0x141D70980, 0x14002DBE0  # what Outlook's start sets from the profile (0x14004540E)
ACCOUNTS, OPEN_PROFILE = 0x141D71170, 0x140045644  # (the account manager, the profile's name)
CLOSING = 0x141D69C60  # an event that Outlook's start makes (0x140044C81) and its end sets: a run without one stops
SET_CLASSES, CLASSES = 0x14001E284, 0x141D610D0  # what Outlook's start sets its own classes with (0x14001DA99)


def ready(emu, version: str, profile_name: int, copy_string: int, accounts: int, open_profile: int, closing: int,
          set_classes: int, classes: int):
    """Make a started 64-bit rules emulator ready to run rules too, with the version's addresses for the names above."""
    messaging.install_outlrpc(emu, version)  # asked whether a message is open in a window
    emu.libraries["RICHED20.DLL"] = messaging.path(version, "RICHED20.DLL")  # OLMAPI32.DLL needs Office's own
    _call(emu, set_classes, at(emu, classes))
    mailaccounts.register(emu, realmapi.library(emu).lower())
    mailaccounts.add(emu, PROFILE)
    name = emu.alloc_bytes(PROFILE.encode() + b"\0")
    emu.put_ptr(at(emu, profile_name), emu.call(at(emu, copy_string), name, budget=BUDGET))
    _call(emu, open_profile, at(emu, accounts), name)
    emu.put_ptr(at(emu, closing), HANDLERS["CreateEventA"][0](emu, 0, 1, 0, 0))
    return emu


def emulator():
    """outlook2016_rules.emulator, ready to run rules too."""
    return ready(outlook2016_rules.emulator(), "2016", PROFILE_NAME, COPY_STRING, ACCOUNTS, OPEN_PROFILE, CLOSING,
                 SET_CLASSES, CLASSES)


class Mailbox(outlook2010_run.Mailbox):
    SESSION = outlook2016_rules.SESSION
    JOB, RUN, FREE_JOB, JOB_SIZE = 0x140FFEE8C, 0x141000FD8, 0x140FFEFD0, 0x60
    RULES_IN_ERROR = 0x141037F68  # (the rule's name, the error's text)
    NEW_ITEMS = 0x141041E40  # (the alert, two texts, the time)
    ALERT_TEXT = 0x28
    OFFICE_START = 0x140043250

    def _at(self, address: int) -> int:
        return at(self.emu, address)

    def _call(self, function: int, this: int, *args: int) -> int:
        return _call(self.emu, function, this, *args)

    def _returned(self, count: int, note) -> None:
        """Return 0 from the function that is starting, which has `count` arguments (up to four)."""
        emu, registers = self.emu, (UC_X86_REG_RCX, UC_X86_REG_RDX, UC_X86_REG_R8, UC_X86_REG_R9)
        self.windows.append(note(*(emu.uc.reg_read(register) for register in registers[:count])))
        stack = emu.uc.reg_read(UC_X86_REG_RSP)
        emu.uc.reg_write(UC_X86_REG_RAX, 0)
        emu.uc.reg_write(UC_X86_REG_RSP, stack + 8)
        emu.uc.reg_write(UC_X86_REG_RIP, emu.ptr(stack))
