"""Outlook 2007's own functions that load and save rules, called on their own, as outlook2003_rules.py does for
Outlook 2003's.

Outlook 2007 keeps its rules code in OUTLOOK.EXE (12.0.4518.1014), so that is the program the machine holds, but it
isn't started: its entry point never runs, and nothing here asks for a licence. The functions need only what Outlook's
start would have made ready for them:

* the C run-time library's set-up and the program's static objects, which the entry point makes first
  (RUNTIME_SETUP, STATIC_OBJECTS);
* a MAPI session, which looks up the names of document properties ("with selected properties of documents or forms") in
  the default store: here a new profile with a Personal Folders file. Outlook uses its session on the thread that
  started it (MAIN_THREAD), and makes another on any other thread;
* OUTLLIBR.DLL's handle, for texts in the resources.

A rules collection is loaded from an IStream and saved to one, with the arguments of outlook2003_rules.py.
"""
from __future__ import annotations

from typing import Tuple

from . import forks, messaging, outlook2003_rules, realmapi
from .outlook2003_rules import BUDGET, ELEMENTS, EXPORT, IMPORT, OWN, _stream  # noqa: F401 - the modes, for callers
from .winapi import HANDLERS, load_library_now

VERSIONS = (970812, 980413, 1000000, 1200000)  # the export types: Outlook 98, 2000, 2002 and 2007

# _initterm_e and _initterm, which OUTLOOK.EXE imports from MSVCR80.DLL, with the tables its entry point gives them.
RUNTIME_SETUP = (0x3000220D, 0x3000218C, 0x30002198)
STATIC_OBJECTS = (0x300023F8, 0x30001FEC, 0x30002188)
SESSION, MAIN_THREAD, TEMPLATE_FOLDER = 0x30A7F2BC, 0x30A80C14, 0x30AA96DC
RESOURCES = (0x30A80BC8, 0x30A7EF64)  # Outlook keeps OUTLLIBR.DLL's handle twice
EMPTY_STRING = 0x30004B34  # thiscall
NEW_COLLECTION, FREE_COLLECTION, COLLECTION_SIZE = 0x309BAFBB, 0x309F3661, 0x68  # thiscall
LOAD = 0x3078BA67  # thiscall (unused, IStream *, mode, elements)
SAVE = 0x309AD4F1  # thiscall (IStream *, version, mode)
PROFILE = "Rules"


def emulator():
    """OUTLOOK.EXE, not started, with its MAPI logged on to a new profile with a Personal Folders file."""
    emu = messaging.emulator("2007", "OUTLOOK.EXE")
    emu.log_apis = False  # nothing here reads the log, and thousands of files make millions of calls
    realmapi.initialize(emu)
    if emu.call(*RUNTIME_SETUP, budget=BUDGET):
        raise RuntimeError("the C run-time library's set-up failed")
    emu.call(*STATIC_OBJECTS, budget=BUDGET)
    emu.libraries["OUTLLIBR.DLL"] = messaging.path("2007", "OUTLLIBR.DLL")
    resources = load_library_now(emu, "OUTLLIBR.DLL", emu.libraries["OUTLLIBR.DLL"])
    for handle in RESOURCES:
        emu.put_u32(handle, resources)
    realmapi.create_profile(emu, PROFILE, "C:\\RULES.PST")
    emu.put_u32(SESSION, realmapi.logon(emu, PROFILE))
    emu.put_u32(MAIN_THREAD, HANDLERS["GetCurrentThreadId"][0](emu))
    emu.renew_engines(forks.WORK_CODE_BUFFER)  # the start-up's translated code won't run again
    return emu


class Rules(outlook2003_rules.Rules):
    """A rules collection, as Outlook 2007 holds it, with its fields where Outlook 2003 has them."""

    def __init__(self, emu):
        self.emu, self.address = emu, emu.alloc(COLLECTION_SIZE)
        emu.write(self.address, bytes(COLLECTION_SIZE))
        emu.call(NEW_COLLECTION, this=self.address, budget=BUDGET)

    def load(self, data: bytes, mode: int) -> Tuple[int, int]:
        """Load `data`: the HRESULT, and how many bytes were read."""
        self.emu.call(EMPTY_STRING, this=TEMPLATE_FOLDER, budget=BUDGET)
        stream = _stream(self.emu, data)
        result = self.emu.call(LOAD, 0, stream.address, mode, ELEMENTS, this=self.address, budget=BUDGET) & 0xFFFFFFFF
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
