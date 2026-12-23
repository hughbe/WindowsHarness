"""Outlook 2013's own functions that load and save rules, called on their own, as outlook2010_rules.py does for
Outlook 2010's.

Outlook 2013 keeps its rules code in OUTLOOK.EXE (15.0.4420.1017), so that is the program the machine holds, but it
isn't started: its entry point never runs, and nothing here asks for a licence. The functions need the same things
made ready as Outlook 2010's: the C run-time library's set-up and the program's static objects, a MAPI session on the
main thread, and the steps of Outlook's start-up that load OUTLLIBR.DLL and set up MSO.DLL.

A rules collection is loaded from an IStream and saved to one, with the arguments of outlook2010_rules.py.
"""
from __future__ import annotations

from typing import Tuple

from . import forks, messaging, outlook2007_rules, realmapi
from .outlook2003_rules import BUDGET, EXPORT, IMPORT, OWN, _stream  # noqa: F401 - the modes, for callers
from .winapi import HANDLERS

VERSIONS = (970812, 980413, 1000000, 0x140000)  # the export types: Outlook 98, 2000, 2002 and 2010

# _initterm_e and _initterm, which OUTLOOK.EXE imports from MSVCR100.DLL, with the tables its entry point gives them.
RUNTIME_SETUP = (0x00401F91, 0x00401F1C, 0x00401F2C)
STATIC_OBJECTS = (0x004020BD, 0x00401DC8, 0x00401F18)
# Three of the 42 steps of Outlook's start-up (the table at 0x012FF8E0), each stdcall with three arguments these don't
# use: 14 gives MSO.DLL (ordinal 9880) the list of Outlook's own resource DLLs, 15 loads OUTLLIBR.DLL through it and
# keeps its handle and the ANSI code page, and 16 starts MSO.DLL itself (ordinal 8412). MSPST32.DLL can't open a store
# until the last has run, as MSO's idle tasks aren't there.
START_STEPS = (0x00414AC3, 0x00414B0C, 0x00415056)
INSTANCES = (0x012E2048, 0x012E204C, 0x01304FD0)  # the program's instance, set before them
SESSION, MAIN_THREAD, TEMPLATE_FOLDER = 0x01303F90, 0x01304FE0, 0x013063E4
SET_STRING = 0x00416A11  # thiscall (wide text)
NEW_COLLECTION, FREE_COLLECTION, COLLECTION_SIZE = 0x00570EE1, 0x00571483, 0x6C  # thiscall
RULE_COUNT = 0x10
LOAD = 0x00EF10EF  # thiscall (unused, IStream *, mode)
SAVE = 0x00EF1986  # thiscall (IStream *, version, mode)
PROFILE = "Rules"


def emulator():
    """OUTLOOK.EXE, not started, with its MAPI logged on to a new profile with a Personal Folders file."""
    emu = messaging.emulator("2013", "OUTLOOK.EXE")
    emu.libraries["RICHED20.DLL"] = messaging.path("2013", "RICHED20.DLL")  # OLMAPI32.DLL needs Office's own
    emu.log_apis = False  # nothing here reads the log, and thousands of files make millions of calls
    realmapi.initialize(emu)
    if emu.call(*RUNTIME_SETUP, budget=BUDGET):
        raise RuntimeError("the C run-time library's set-up failed")
    emu.call(*STATIC_OBJECTS, budget=BUDGET)
    emu.libraries["OUTLLIBR.DLL"] = messaging.path("2013", "OUTLLIBR.DLL")
    for address in INSTANCES:
        emu.put_u32(address, emu.base)
    emu.put_u32(MAIN_THREAD, HANDLERS["GetCurrentThreadId"][0](emu))
    for step in START_STEPS:
        if emu.call(step, 0, 0, 0, budget=BUDGET):
            raise RuntimeError(f"Outlook's start-up step at 0x{step:08X} failed")
    realmapi.create_profile(emu, PROFILE, "C:\\RULES.PST")
    emu.put_u32(SESSION, realmapi.logon(emu, PROFILE))
    emu.renew_engines(forks.WORK_CODE_BUFFER)  # the start-up's translated code won't run again
    return emu


class Rules(outlook2007_rules.Rules):
    """A rules collection, as Outlook 2013 holds it, with its versions where Outlook 2003 has them."""

    def __init__(self, emu):
        self.emu, self.address = emu, emu.alloc(COLLECTION_SIZE)
        emu.write(self.address, bytes(COLLECTION_SIZE))
        emu.call(NEW_COLLECTION, this=self.address, budget=BUDGET)

    def load(self, data: bytes, mode: int) -> Tuple[int, int]:
        """Load `data`: the HRESULT, and how many bytes were read."""
        self.emu.call(SET_STRING, self.emu.alloc_bytes(b"\0\0"), this=TEMPLATE_FOLDER, budget=BUDGET)
        stream = _stream(self.emu, data)
        result = self.emu.call(LOAD, 0, stream.address, mode, this=self.address, budget=BUDGET) & 0xFFFFFFFF
        read = stream.pos
        stream.Release(self.emu)
        return result, read

    def save(self, version: int, mode: int) -> Tuple[int, bytes]:
        """Save at `version`: the HRESULT, and the bytes written."""
        stream = _stream(self.emu)
        result = self.emu.call(SAVE, stream.address, version, mode, this=self.address, budget=BUDGET) & 0xFFFFFFFF
        data = bytes(stream._get())
        stream.Release(self.emu)
        return result, data

    def free(self) -> None:
        self.emu.call(FREE_COLLECTION, this=self.address, budget=BUDGET)

    count = property(lambda self: self._field(RULE_COUNT))
