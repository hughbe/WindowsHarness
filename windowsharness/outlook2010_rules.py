"""Outlook 2010's own functions that load and save rules, called on their own, as outlook2007_rules.py does for
Outlook 2007's.

Outlook 2010 keeps its rules code in OUTLOOK.EXE (14.0.4760.1000), so that is the program the machine holds, but it
isn't started: its entry point never runs, and nothing here asks for a licence. The functions need the same things
made ready as Outlook 2007's: the C run-time library's set-up and the program's static objects, a MAPI session on the
main thread, and OUTLLIBR.DLL's handle.

A rules collection is loaded from an IStream and saved to one, with the arguments of outlook2003_rules.py, except that
the loader takes no element mask.
"""
from __future__ import annotations

from typing import Tuple

from . import forks, messaging, outlook2007_rules, realmapi
from .outlook2003_rules import BUDGET, EXPORT, IMPORT, OWN, _stream  # noqa: F401 - the modes, for callers
from .winapi import HANDLERS, load_library_now

VERSIONS = (970812, 980413, 1000000, 0x140000)  # the export types: Outlook 98, 2000, 2002 and 2010

# _initterm_e and _initterm, which OUTLOOK.EXE imports from MSVCR90.DLL, with the tables its entry point gives them.
RUNTIME_SETUP = (0x30002BB5, 0x30002B30, 0x30002B40)
STATIC_OBJECTS = (0x30002DAE, 0x300020CC, 0x30002B2C)
SESSION, MAIN_THREAD, TEMPLATE_FOLDER = 0x30D352FC, 0x30D0E580, 0x30D361B4
RESOURCES = (0x30D0E574, 0x30D0D63C)  # Outlook keeps OUTLLIBR.DLL's handle twice
SET_STRING = 0x3000AA00  # thiscall (wide text)
NEW_COLLECTION, FREE_COLLECTION, COLLECTION_SIZE = 0x3015BB84, 0x3015C2AA, 0x6C  # thiscall
RULE_COUNT = 0x10
LOAD = 0x302E66CD  # thiscall (unused, IStream *, mode)
SAVE = 0x3015E14E  # thiscall (IStream *, version, mode)
PROFILE = "Rules"


def emulator():
    """OUTLOOK.EXE, not started, with its MAPI logged on to a new profile with a Personal Folders file."""
    emu = messaging.emulator("2010", "OUTLOOK.EXE")
    emu.log_apis = False  # nothing here reads the log, and thousands of files make millions of calls
    realmapi.initialize(emu)
    if emu.call(*RUNTIME_SETUP, budget=BUDGET):
        raise RuntimeError("the C run-time library's set-up failed")
    emu.call(*STATIC_OBJECTS, budget=BUDGET)
    emu.libraries["OUTLLIBR.DLL"] = messaging.path("2010", "OUTLLIBR.DLL")
    resources = load_library_now(emu, "OUTLLIBR.DLL", emu.libraries["OUTLLIBR.DLL"])
    for handle in RESOURCES:
        emu.put_u32(handle, resources)
    realmapi.create_profile(emu, PROFILE, "C:\\RULES.PST")
    emu.put_u32(SESSION, realmapi.logon(emu, PROFILE))
    emu.put_u32(MAIN_THREAD, HANDLERS["GetCurrentThreadId"][0](emu))
    emu.renew_engines(forks.WORK_CODE_BUFFER)  # the start-up's translated code won't run again
    return emu


class Rules(outlook2007_rules.Rules):
    """A rules collection, as Outlook 2010 holds it, with its versions where Outlook 2003 has them."""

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
