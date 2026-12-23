"""Outlook 2016's own functions that load and save rules, called on their own, as outlook2013_rules.py does for
Outlook 2013's.

Outlook 2016 keeps its rules code in OUTLOOK.EXE (16.0.4266.1001), so that is the program the machine holds, but it
isn't started: its entry point never runs, and nothing here asks for a licence. This is the 64-bit build, so the machine
is a 64-bit one, and the program is moved below 4 GB (emu.PROGRAM_64): the addresses here are the file's own, and `at`
moves them. The functions need the same things made ready as Outlook 2013's: the C run-time library's set-up and the
program's static objects, a MAPI session on the main thread, and the steps of Outlook's start-up that load OUTLLIBR.DLL
and set up Office's shared code.

A rules collection is loaded from an IStream and saved to one, with the arguments of outlook2010_rules.py.
"""
from __future__ import annotations

from typing import Tuple

from . import forks, messaging, outlook2013_rules, realmapi
from .outlook2003_rules import BUDGET, EXPORT, IMPORT, OWN, _stream  # noqa: F401 - the modes, for callers
from .winapi import HANDLERS

VERSIONS = (970812, 980413, 1000000, 0x140000)  # the export types: Outlook 98, 2000, 2002 and 2010

IMAGE_BASE = 0x140000000
# _initterm_e and _initterm, which OUTLOOK.EXE imports from the Universal C Runtime, with the tables its entry point
# gives them.
RUNTIME_SETUP = (0x14001C048, 0x14157F170, 0x14157F1A0)
STATIC_OBJECTS = (0x14001C08C, 0x14157EB80, 0x14157F168)
# Three steps of Outlook's start-up. The first gives Office's shared code the list of Outlook's own resource DLLs, the
# second loads OUTLLIBR.DLL through it and keeps its handle and the ANSI code page, and the third starts the shared code.
START_STEPS = (0x14002223C, 0x140022280, 0x140022844)
INSTANCES = (0x141D71568, 0x141D75130, 0x141D75138)  # the program's instance, set before them
SESSION, MAIN_THREAD, TEMPLATE_FOLDER = 0x141D6E2F0, 0x141D71080, 0x141D72368
SET_STRING = 0x1400242B8  # (string, wide text, its length)
NEW_COLLECTION, COLLECTION_SIZE = 0x14019F024, 0x90
RELEASE = 0x1401A0650  # a collection counts its references, and the last to go frees it
RULE_COUNT, STREAM_VERSION, WRITER_VERSION = 0x20, 0x68, 0x6C
LOAD = 0x141017FE8  # (collection, unused, IStream *, mode)
SAVE = 0x141018C20  # (collection, IStream *, version, mode)
PROFILE = "Rules"


def at(emu, address: int) -> int:
    """Where one of OUTLOOK.EXE's own addresses is on this machine."""
    return address - IMAGE_BASE + emu.base


def _call(emu, function: int, *args: int) -> int:
    return emu.call(at(emu, function), *args, budget=BUDGET) & 0xFFFFFFFF


def emulator():
    """OUTLOOK.EXE, not started, with its MAPI logged on to a new profile with a Personal Folders file."""
    emu = messaging.emulator("2016", "OUTLOOK.EXE")
    emu.log_apis = False  # nothing here reads the log, and thousands of files make millions of calls
    realmapi.initialize(emu)
    if _call(emu, RUNTIME_SETUP[0], *(at(emu, table) for table in RUNTIME_SETUP[1:])):
        raise RuntimeError("the C run-time library's set-up failed")
    _call(emu, STATIC_OBJECTS[0], *(at(emu, table) for table in STATIC_OBJECTS[1:]))
    emu.libraries["OUTLLIBR.DLL"] = messaging.path("2016", "OUTLLIBR.DLL")
    for address in INSTANCES:
        emu.put_ptr(at(emu, address), emu.base)
    emu.put_u32(at(emu, MAIN_THREAD), HANDLERS["GetCurrentThreadId"][0](emu))
    for step in START_STEPS:
        if _call(emu, step, 0, 0, 0):
            raise RuntimeError(f"Outlook's start-up step at 0x{step:X} failed")
    realmapi.create_profile(emu, PROFILE, "C:\\RULES.PST")
    emu.put_ptr(at(emu, SESSION), realmapi.logon(emu, PROFILE))
    emu.renew_engines(forks.WORK_CODE_BUFFER)  # the start-up's translated code won't run again
    return emu


class Rules(outlook2013_rules.Rules):
    """A rules collection, as Outlook 2016 holds it."""

    def __init__(self, emu):
        self.emu, self.address = emu, emu.alloc(COLLECTION_SIZE)
        emu.write(self.address, bytes(COLLECTION_SIZE))
        _call(emu, NEW_COLLECTION, self.address)

    def load(self, data: bytes, mode: int) -> Tuple[int, int]:
        """Load `data`: the HRESULT, and how many bytes were read."""
        _call(self.emu, SET_STRING, at(self.emu, TEMPLATE_FOLDER), self.emu.alloc_bytes(b"\0\0"), 0)
        stream = _stream(self.emu, data)
        result = _call(self.emu, LOAD, self.address, 0, stream.address, mode)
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
