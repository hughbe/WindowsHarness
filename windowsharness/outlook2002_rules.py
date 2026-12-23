"""Outlook 2002's own functions that load and save rules, called on their own.

Outlook isn't started: no code of OUTLOOK.EXE runs beyond being mapped, and nothing here asks for a licence. The
functions are in OUTLLIB.DLL (10.0.2627), and need only what Outlook's start would have made ready for them:

* the table of MAPI functions, which OUTLLIB's own routine fills before it calls MAPIInitialize (START_MAPI);
* a MAPI session, which looks up the names of document properties ("with selected properties of documents or
  forms") in the default store: here a new profile with a Personal Folders file;
* OUTLLIBR.DLL's handle, for texts in the resources.

A rules collection is loaded from an IStream and saved to one, with a mode that says what the stream is: Outlook's
own copy (OWN), a file being imported (IMPORT) or one being exported (EXPORT). The two loads differ. The footer's
template folder is one string for the whole of Outlook, so a load that leaves it out keeps the last one; `load` empties
it first, as it is when Outlook starts.
"""
from __future__ import annotations

from typing import List, Tuple

from . import forks, ole32, outlook2002, realmapi
from .winapi import HANDLERS, load_library_now

OWN, IMPORT, EXPORT = 0, 2, 4
VERSIONS = (970812, 980413, 1000000)  # the export types: Outlook 98, Outlook 2000 and Outlook 2002

START_MAPI = 0x345F5ABD  # (MAPIINIT *): fills the table of MAPI functions, then MAPIInitialize
SESSION, RESOURCES, TEMPLATE_FOLDER = 0x34B8468C, 0x34B91F18, 0x34B85F18
EMPTY_STRING = 0x345F7ACB  # thiscall
NEW_COLLECTION, FREE_COLLECTION, COLLECTION_SIZE = 0x3463EA33, 0x3463F069, 0x58  # thiscall
LOAD = 0x34AB9841  # thiscall (unused, IStream *, mode)
SAVE = 0x34AB9CC9  # thiscall (IStream *, version, mode)
UPGRADE = 0x34ABA443  # thiscall (version): raises the rules to a version
INDEXED_STAMP = 0x34AB9648  # thiscall (): the stamp at the index in WRITER_VERSION
RULES, RULE_SIZE, RULE_VERSION = 0x04, 0x80, 0x58  # where a collection has its rules, a rule's size, and its version word
RULE_COUNT, STREAM_VERSION, WRITER_VERSION = 0x08, 0x3C, 0x40  # fields of a collection
BUDGET = 200_000_000
PROFILE = "Rules"


def emulator(session: bool = True):
    """OUTLLIB.DLL with its MAPI ready, and logged on to a new profile unless `session` is false."""
    emu = outlook2002.emulator(profile=None)
    emu.log_apis = False  # nothing here reads the log, and thousands of files make millions of calls
    realmapi.initialize(emu)
    emu.call(START_MAPI, 0, budget=BUDGET)
    emu.put_u32(RESOURCES, load_library_now(emu, "OUTLLIBR.DLL", emu.libraries["OUTLLIBR.DLL"]))
    if session:
        realmapi.create_profile(emu, PROFILE, "C:\\RULES.PST")
        emu.put_u32(SESSION, realmapi.logon(emu, PROFILE))
    emu.renew_engines(forks.WORK_CODE_BUFFER)  # the start-up's translated code won't run again
    return emu


def _stream(emu, data: bytes = b"") -> ole32.HGlobalStream:
    block = HANDLERS["GlobalAlloc"][0](emu, ole32.GMEM_MOVEABLE, len(data))
    if data:
        emu.write(HANDLERS["GlobalLock"][0](emu, block), data)
    stream = ole32.HGlobalStream(emu, block, True)
    stream.size = len(data)
    return stream


class Rules:
    """A rules collection, as OUTLLIB.DLL holds it."""

    def __init__(self, emu):
        self.emu, self.address = emu, emu.alloc(COLLECTION_SIZE)
        emu.write(self.address, bytes(COLLECTION_SIZE))
        emu.call(NEW_COLLECTION, this=self.address, budget=BUDGET)

    def load(self, data: bytes, mode: int) -> Tuple[int, int]:
        """Load `data`: the HRESULT, and how many bytes were read."""
        self.emu.call(EMPTY_STRING, this=TEMPLATE_FOLDER, budget=BUDGET)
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

    def upgrade(self, version: int = 1000000) -> None:
        """What "Upgrade Now" does to the rules."""
        self.emu.call(UPGRADE, version, this=self.address, budget=BUDGET)

    def rule_versions(self) -> List[int]:
        """Each rule's version word: a stamp, and in the top byte its index in Outlook's table of stamps."""
        first = self.emu.u32(self.address + RULES)
        return [self.emu.u32(first + RULE_SIZE * i + RULE_VERSION) for i in range(self.count)]

    def default_export(self) -> int:
        """The version that Export Rules' first file type writes."""
        return self.emu.call(INDEXED_STAMP, this=self.address, budget=BUDGET)

    def free(self) -> None:
        self.emu.call(FREE_COLLECTION, this=self.address, budget=BUDGET)

    def _field(self, offset: int) -> int:
        return self.emu.u32(self.address + offset)

    count = property(lambda self: self._field(RULE_COUNT))
    stream_version = property(lambda self: self._field(STREAM_VERSION))
    writer_version = property(lambda self: self._field(WRITER_VERSION))
