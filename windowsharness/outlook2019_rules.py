"""Outlook 2019's own functions that load and save rules, called on their own, as outlook2016_rules.py does for
Outlook 2016's.

Outlook 2019 keeps its rules code in OUTLOOK.EXE (16.0.12026.20320), so that is the program the machine holds, but it
isn't started: its entry point never runs, and nothing here asks for a licence. This is the 64-bit build. The addresses
here are the file's own, and outlook2016_rules.at moves them. The functions need the same things made ready as Outlook
2016's.

The function that loads a collection has lost the argument Outlook 2016's doesn't use.
"""
from __future__ import annotations

from dataclasses import dataclass
from typing import Tuple

from . import forks, messaging, outlook2016_rules, realmapi
from .emu import HostFile
from .outlook2003_rules import BUDGET, EXPORT, IMPORT, OWN, _stream  # noqa: F401 - the modes, for callers
from .outlook2016_rules import VERSIONS, at  # noqa: F401 - for callers
from .winapi import HANDLERS, load_library_now


@dataclass(frozen=True)
class Addresses:
    """Where a version's OUTLOOK.EXE keeps what is used here."""

    # _initterm_e and _initterm, which OUTLOOK.EXE imports from the Universal C Runtime, with the tables its entry point
    # gives them.
    runtime_setup: Tuple[int, int, int]
    static_objects: Tuple[int, int, int]
    start_steps: Tuple[int, int, int]  # Outlook 2016's three steps of Outlook's start-up (outlook2016_rules.START_STEPS)
    instances: Tuple[int, int, int]  # the program's instance, set before them
    session: int
    main_thread: int
    template_folder: int
    in_main: int  # how many calls of Outlook's main function are running: without one, OLMAPI32.DLL won't start MAPI
    set_string: int  # (string, wide text, its length)
    new_collection: int
    release: int  # a collection counts its references, and the last to go frees it
    load: int  # (collection, IStream *, mode)
    save: int  # (collection, IStream *, version, mode)


OUTLOOK2019 = Addresses(
    runtime_setup=(0x14037DAB1, 0x141B37378, 0x141B373A8), static_objects=(0x14037DB13, 0x141B33328, 0x141B37370),
    start_steps=(0x140375800, 0x140359D10, 0x14028A210), instances=(0x1424EB258, 0x14249A320, 0x14249A328),
    session=0x1424EA598, main_thread=0x1424EAEF8, template_folder=0x1424F0148, in_main=0x1424DDBB8,
    set_string=0x1400F8BF0, new_collection=0x140343A30, release=0x140343950, load=0x141573DD4, save=0x141574EF8)
COLLECTION_SIZE = 0x98
RULE_COUNT, STREAM_VERSION, WRITER_VERSION = 0x20, 0x70, 0x74
PROFILE = "Rules"


def _call(emu, function: int, *args: int) -> int:
    return emu.call(at(emu, function), *args, budget=BUDGET) & 0xFFFFFFFF


def start(version: str, addresses: Addresses):
    """`version`'s OUTLOOK.EXE, not started, with its MAPI logged on to a new profile with a Personal Folders file."""
    emu = messaging.emulator(version, "OUTLOOK.EXE")
    emu.log_apis = False  # nothing here reads the log, and thousands of files make millions of calls
    emu.put_u32(at(emu, addresses.in_main), 1)
    realmapi.initialize(emu)
    servicing = messaging.path(version, "OUTLOOKSERVICING.DLL")
    emu.libraries["OUTLOOKSERVICING.DLL"] = servicing
    emu.files[messaging.OUTLOOK2016_FOLDER + "\\OUTLOOKSERVICING.DLL"] = HostFile(servicing)
    if not load_library_now(emu, "OUTLOOKSERVICING.DLL", servicing):
        raise RuntimeError("OUTLOOKSERVICING.DLL didn't load")
    function, *tables = addresses.runtime_setup
    if _call(emu, function, *(at(emu, table) for table in tables)):
        raise RuntimeError("the C run-time library's set-up failed")
    function, *tables = addresses.static_objects
    _call(emu, function, *(at(emu, table) for table in tables))
    emu.libraries["OUTLLIBR.DLL"] = messaging.path(version, "OUTLLIBR.DLL")
    for address in addresses.instances:
        emu.put_ptr(at(emu, address), emu.base)
    emu.put_u32(at(emu, addresses.main_thread), HANDLERS["GetCurrentThreadId"][0](emu))
    for step in addresses.start_steps:
        if _call(emu, step, 0, 0, 0):
            raise RuntimeError(f"Outlook's start-up step at 0x{step:X} failed")
    realmapi.create_profile(emu, PROFILE, "C:\\RULES.PST")
    emu.put_ptr(at(emu, addresses.session), realmapi.logon(emu, PROFILE))
    emu.renew_engines(forks.WORK_CODE_BUFFER)  # the start-up's translated code won't run again
    return emu


def emulator():
    """Outlook 2019's OUTLOOK.EXE, made ready by start()."""
    return start("2019", OUTLOOK2019)


class Rules(outlook2016_rules.Rules):
    """A rules collection, as Outlook 2019 holds it."""

    addresses = OUTLOOK2019

    def __init__(self, emu):
        self.emu, self.address = emu, emu.alloc(COLLECTION_SIZE)
        emu.write(self.address, bytes(COLLECTION_SIZE))
        _call(emu, self.addresses.new_collection, self.address)

    def load(self, data: bytes, mode: int) -> Tuple[int, int]:
        """Load `data`: the HRESULT, and how many bytes were read."""
        _call(self.emu, self.addresses.set_string, at(self.emu, self.addresses.template_folder),
              self.emu.alloc_bytes(b"\0\0"), 0)
        stream = _stream(self.emu, data)
        result = _call(self.emu, self.addresses.load, self.address, stream.address, mode)
        read = stream.pos
        stream.Release(self.emu)
        return result, read

    def save(self, version: int, mode: int) -> Tuple[int, bytes]:
        """Save at `version`: the HRESULT, and the bytes written."""
        stream = _stream(self.emu)
        result = _call(self.emu, self.addresses.save, self.address, stream.address, version, mode)
        data = bytes(stream._get())
        stream.Release(self.emu)
        return result, data

    def free(self) -> None:
        _call(self.emu, self.addresses.release, self.address)

    count = property(lambda self: self._field(RULE_COUNT))
    stream_version = property(lambda self: self._field(STREAM_VERSION))
    writer_version = property(lambda self: self._field(WRITER_VERSION))
