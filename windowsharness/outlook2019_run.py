"""Outlook 2019's own functions that run rules on a message, called on their own, as outlook2016_run.py does for Outlook
2016's. Outlook 2021, 2024 and Microsoft 365 have the same functions at other addresses (Runs).
"""
from __future__ import annotations

from typing import NamedTuple, Optional, Tuple, Union

from . import mailaccounts, messaging, outlook2016_run, outlook2019_rules, realmapi
from .outlook2002_run import ARRIVED, IN_FOLDER, SENT  # noqa: F401 - what a message is, for callers
from .outlook2019_rules import OUTLOOK2019, PROFILE, Addresses, Rules, _call, at  # noqa: F401
from .winapi import HANDLERS


class Runs(NamedTuple):
    """Where one version of OUTLOOK.EXE has what running rules uses."""
    # Outlook's start puts the address of the table of its own classes in a global, and in each class of the table the
    # class factory's functions: (the global, the table, the functions). A version with a function for that gives it.
    classes: Union[Tuple[int, int, int], int]
    profile_name: int  # Outlook's start copies the session's profile's name here
    open_profile: int  # and opens the profile's accounts with this function, (unused, the name)
    closing: int  # an event that the end of Outlook sets: a run without one stops
    job: int
    run: int
    free_job: int
    rules_in_error: int
    new_items: int
    office_start: int


def emulator(version: str = "2019", addresses: Addresses = OUTLOOK2019, runs: Optional[Runs] = None):
    """The version's rules emulator, ready to run rules too."""
    runs = runs or RUNS2019
    emu = outlook2019_rules.start(version, addresses)
    messaging.install_outlrpc(emu, version)  # asked whether a message is open in a window
    emu.libraries["RICHED20.DLL"] = messaging.path(version, "RICHED20.DLL")  # OLMAPI32.DLL needs Office's own
    if isinstance(runs.classes, int):
        _call(emu, runs.classes)
    else:
        pointer, table, functions = (at(emu, address) for address in runs.classes)
        emu.put_ptr(pointer, table)
        while emu.ptr(table):
            emu.put_ptr(emu.ptr(table), functions)
            table += emu.pointer_size
    mailaccounts.register(emu, realmapi.library(emu).lower())
    mailaccounts.add(emu, PROFILE)
    name = emu.alloc_bytes(PROFILE.encode() + b"\0")
    emu.put_ptr(at(emu, runs.profile_name), name)
    _call(emu, runs.open_profile, 0, name)
    emu.put_ptr(at(emu, runs.closing), HANDLERS["CreateEventA"][0](emu, 0, 1, 0, 0))
    return emu


class Mailbox(outlook2016_run.Mailbox):
    JOB_SIZE = 0x80  # more than any of the versions uses

    def __init__(self, emu, addresses: Addresses = OUTLOOK2019, runs: Optional[Runs] = None):
        runs = runs or RUNS2019
        self.SESSION, self.JOB, self.RUN, self.FREE_JOB = addresses.session, runs.job, runs.run, runs.free_job
        self.RULES_IN_ERROR, self.NEW_ITEMS, self.OFFICE_START = runs.rules_in_error, runs.new_items, runs.office_start
        super().__init__(emu)


RUNS2019 = Runs(classes=(0x1424EC188, 0x1424BC990, 0x141CCAF50), profile_name=0x1424EB130,
                open_profile=0x140240980, closing=0x1424CE9C0,
                job=0x14155B210, run=0x14155D420, free_job=0x14155B39C, rules_in_error=0x141597554,
                new_items=0x1415A213C, office_start=0x14020970C)
