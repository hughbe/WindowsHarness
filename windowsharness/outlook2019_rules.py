"""Outlook 2019's own functions that load and save rules, called on their own, as outlook2016_rules.py does for
Outlook 2016's.

Outlook 2019 keeps its rules code in OUTLOOK.EXE (16.0.12026.20320), so that is the program the machine holds, but it
isn't started: its entry point never runs, and nothing here asks for a licence. This is the 64-bit build. The addresses
here are the file's own, and outlook2016_rules.at moves them. The functions need the same things made ready as Outlook
2016's.

The function that loads a collection has lost the argument Outlook 2016's doesn't use.
"""
from __future__ import annotations

from typing import Tuple

from . import messaging, outlook2016_rules, realmapi
from .outlook2003_rules import BUDGET, EXPORT, IMPORT, OWN, _stream  # noqa: F401 - the modes, for callers
from .outlook2016_rules import VERSIONS, at  # noqa: F401 - for callers
from .winapi import HANDLERS, load_library_now

# _initterm_e and _initterm, which OUTLOOK.EXE imports from the Universal C Runtime, with the tables its entry point
# gives them.
RUNTIME_SETUP = (0x14037DAB1, 0x141B37378, 0x141B373A8)
STATIC_OBJECTS = (0x14037DB13, 0x141B33328, 0x141B37370)
# Outlook 2016's three steps of Outlook's start-up (outlook2016_rules.START_STEPS).
START_STEPS = (0x140375800, 0x140359D10, 0x14028A210)
INSTANCES = (0x1424EB258, 0x14249A320, 0x14249A328)  # the program's instance, set before them
SESSION, MAIN_THREAD, TEMPLATE_FOLDER = 0x1424EA598, 0x1424EAEF8, 0x1424F0148
IN_MAIN = 0x1424DDBB8  # how many calls of Outlook's main function are running: without one, OLMAPI32.DLL won't start MAPI
SET_STRING = 0x1400F8BF0  # (string, wide text, its length)
NEW_COLLECTION, COLLECTION_SIZE = 0x140343A30, 0x98
RELEASE = 0x140343950  # a collection counts its references, and the last to go frees it
RULE_COUNT, STREAM_VERSION, WRITER_VERSION = 0x20, 0x70, 0x74
LOAD = 0x141573DD4  # (collection, IStream *, mode)
SAVE = 0x141574EF8  # (collection, IStream *, version, mode)
PROFILE = "Rules"


def _call(emu, function: int, *args: int) -> int:
    return emu.call(at(emu, function), *args, budget=BUDGET) & 0xFFFFFFFF


def emulator():
    """OUTLOOK.EXE, not started, with its MAPI logged on to a new profile with a Personal Folders file."""
    emu = messaging.emulator("2019", "OUTLOOK.EXE")
    emu.put_u32(at(emu, IN_MAIN), 1)
    realmapi.initialize(emu)
    servicing = messaging.path("2019", "OUTLOOKSERVICING.DLL")
    emu.libraries["OUTLOOKSERVICING.DLL"] = servicing
    emu.files[messaging.OUTLOOK2016_FOLDER + "\\OUTLOOKSERVICING.DLL"] = bytearray(messaging.read("2019", "OUTLOOKSERVICING.DLL"))
    if not load_library_now(emu, "OUTLOOKSERVICING.DLL", servicing):
        raise RuntimeError("OUTLOOKSERVICING.DLL didn't load")
    if _call(emu, RUNTIME_SETUP[0], *(at(emu, table) for table in RUNTIME_SETUP[1:])):
        raise RuntimeError("the C run-time library's set-up failed")
    _call(emu, STATIC_OBJECTS[0], *(at(emu, table) for table in STATIC_OBJECTS[1:]))
    emu.libraries["OUTLLIBR.DLL"] = messaging.path("2019", "OUTLLIBR.DLL")
    for address in INSTANCES:
        emu.put_ptr(at(emu, address), emu.base)
    emu.put_u32(at(emu, MAIN_THREAD), HANDLERS["GetCurrentThreadId"][0](emu))
    for step in START_STEPS:
        if _call(emu, step, 0, 0, 0):
            raise RuntimeError(f"Outlook's start-up step at 0x{step:X} failed")
    realmapi.create_profile(emu, PROFILE, "C:\\RULES.PST")
    emu.put_ptr(at(emu, SESSION), realmapi.logon(emu, PROFILE))
    return emu


class Rules(outlook2016_rules.Rules):
    """A rules collection, as Outlook 2019 holds it."""

    def __init__(self, emu):
        self.emu, self.address = emu, emu.alloc(COLLECTION_SIZE)
        emu.write(self.address, bytes(COLLECTION_SIZE))
        _call(emu, NEW_COLLECTION, self.address)

    def load(self, data: bytes, mode: int) -> Tuple[int, int]:
        """Load `data`: the HRESULT, and how many bytes were read."""
        _call(self.emu, SET_STRING, at(self.emu, TEMPLATE_FOLDER), self.emu.alloc_bytes(b"\0\0"), 0)
        stream = _stream(self.emu, data)
        result = _call(self.emu, LOAD, self.address, stream.address, mode)
        read = stream.pos
        stream.Release(self.emu)
        return result, read

    def save(self, version: int, mode: int) -> Tuple[int, bytes]:
        """Save at `version`: the HRESULT, and the bytes written."""
        stream = _stream(self.emu)
        result = _call(self.emu, SAVE, self.address, stream.address, version, mode)
        data = bytes(stream._get())
        stream.Release(self.emu)
        return result, data

    def free(self) -> None:
        _call(self.emu, RELEASE, self.address)

    count = property(lambda self: self._field(RULE_COUNT))
    stream_version = property(lambda self: self._field(STREAM_VERSION))
    writer_version = property(lambda self: self._field(WRITER_VERSION))
