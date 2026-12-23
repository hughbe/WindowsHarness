"""Outlook 2003's own functions that load and save rules, called on their own, as outlook2002_rules.py does for
Outlook 2002's.

Outlook isn't started: OUTLOOK.EXE isn't on the machine, and nothing here asks for a licence. The machine is the one
messaging.py makes with Outlook 2003's MAPI. The functions are in OUTLLIB.DLL (11.0.5608), and need only what Outlook's
start would have made ready for them:

* the table of MAPI functions, which OUTLLIB's own routine fills before it calls MAPIInitialize (START_MAPI);
* the list of Outlook's settings, which it gives MSO.DLL to read them from the registry with (SETTINGS): loading "play
  a sound" reads one;
* a MAPI session, which looks up the names of document properties ("with selected properties of documents or forms") in
  the default store: here a new profile with a Personal Folders file. OUTLLIB uses its session on the thread that
  started it (MAIN_THREAD), and makes another on any other thread;
* OUTLLIBR.DLL's handle, for texts in the resources.

A rules collection is loaded from an IStream and saved to one, with the modes of outlook2002_rules.py. Unlike Outlook
2002's, the load is also told which set of elements to keep: every caller in OUTLLIB asks for ELEMENTS.
"""
from __future__ import annotations

from typing import Tuple

from . import forks, messaging, outlook2002_rules, realmapi
from .outlook2002_rules import BUDGET, EXPORT, IMPORT, OWN, _stream  # noqa: F401 - the modes, for callers
from .winapi import HANDLERS, load_library_now

VERSIONS = (970812, 980413, 1000000, 1100000)  # the export types: Outlook 98, 2000, 2002 and 2003

START_MAPI = 0x3004C889  # (MAPIINIT *): fills the table of MAPI functions, then MAPIInitialize
SESSION, MAIN_THREAD, TEMPLATE_FOLDER = 0x306FF6FC, 0x30700AE8, 0x30701C80
RESOURCES = (0x30700AD4, 0x307032AC)  # OUTLLIB keeps OUTLLIBR.DLL's handle twice
# MSO.DLL's function that takes a program's list of settings, by its export ordinal, and what Outlook's start gives it
# (at 0x300450DB).
SETTINGS, OUTLOOK_SETTINGS = 1608, (0x30045318, 0x3004A8B0, 0x391, 0x160)
EMPTY_STRING = 0x3004E4BB  # thiscall
NEW_COLLECTION, FREE_COLLECTION, COLLECTION_SIZE = 0x300C3BF4, 0x300C4920, 0x60  # thiscall
LOAD = 0x3061929B  # thiscall (unused, IStream *, mode, elements)
SAVE = 0x30619600  # thiscall (IStream *, version, mode)
ELEMENTS = 2
PROFILE = "Rules"


def emulator():
    """OUTLLIB.DLL with its MAPI ready, logged on to a new profile with a Personal Folders file."""
    emu = messaging.emulator("2003")
    emu.log_apis = False  # nothing here reads the log, and thousands of files make millions of calls
    realmapi.initialize(emu)
    for name in ("MSO.DLL", "OUTLLIB.DLL", "OUTLLIBR.DLL"):
        emu.libraries[name] = messaging.path("2003", name)
        if not emu.module_named(name) and not load_library_now(emu, name, emu.libraries[name]):
            raise RuntimeError(f"{name}'s DllMain failed")
    emu.call(emu.module_named("MSO.DLL").exports[SETTINGS], *OUTLOOK_SETTINGS, budget=BUDGET)
    emu.call(START_MAPI, 0, budget=BUDGET)
    for handle in RESOURCES:
        emu.put_u32(handle, emu.module_named("OUTLLIBR.DLL").base)
    realmapi.create_profile(emu, PROFILE, "C:\\RULES.PST")
    emu.put_u32(SESSION, realmapi.logon(emu, PROFILE))
    emu.put_u32(MAIN_THREAD, HANDLERS["GetCurrentThreadId"][0](emu))
    emu.renew_engines(forks.WORK_CODE_BUFFER)  # the start-up's translated code won't run again
    return emu


class Rules(outlook2002_rules.Rules):
    """A rules collection, as Outlook 2003's OUTLLIB.DLL holds it."""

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

    stream_version = property(lambda self: self._field(0x48))
    writer_version = property(lambda self: self._field(0x4C))
