"""Outlook 2000's own functions that load and save rules, called on their own, as outlook2002_rules.py does for
Outlook 2002.

Outlook isn't started: no code of OUTLOOK.EXE runs beyond being mapped, and nothing here asks for a licence. So the
machine has no registered user, where outlook2000.emulator reports a made-up one (outlook2000.REGISTERED_TO). The
function is in OUTLLIB.DLL (9.0.0.2711), and needs only its table of MAPI functions, which OUTLLIB's own routine fills
before it calls MAPIInitialize (START_MAPI).

Outlook has one rules collection, made the first time something asks for it. An import is loaded into a list that the
caller gives (load_import), and Outlook's own copy into the collection (OwnRules).

Outlook's own copy is the file `<profile name>.RWZ`, whose path the functions take from a MAPI session, so OwnRules
needs a profile and MAPI logged on to it (session). Two things that need a running Outlook are left out by answering for
them: reading the server's rules after a load, and showing a message.
"""
from __future__ import annotations

import dataclasses
import struct
from functools import partial
from typing import Optional, Tuple

from . import filesystem, outlook97, outlook2000, realmapi
from .outlook2002_rules import BUDGET, _stream

START_MAPI = 0x3A42A3D9  # (MAPIINIT *): fills the table of MAPI functions, then MAPIInitialize
SESSION = 0x3A8E2ED4  # Outlook's IMAPISession *, which looks up the names of document properties in the default store
COLLECTION = 0x3A56BA3D  # (): the rules collection, made if there isn't one
NEW_LIST, LIST_FUNCTIONS, LIST_SIZE = 0x3A8862FF, 0x3A497610, 0x24  # thiscall (how many rules to grow by)
LOAD = 0x3A498E27  # thiscall (IStream *, the newer version found *, list)
LIST_COUNT = 0x08  # a field of a list

RULES_FILE = "C:\\WINDOWS\\APPLICATION DATA\\MICROSOFT\\OUTLOOK\\OUTLOOK.RWZ"  # of the profile "Outlook"
NEW_COLLECTION, COLLECTION_SIZE, COLLECTION_COUNT = 0x3A4972F5, 0x134, 0x120  # thiscall ()
LOAD_OWN = 0x3A56B907  # thiscall (IMAPISession *): once for each collection
SAVE_OWN = 0x3A4F6CAA  # thiscall (IMAPISession *, 0, 0)
READ_SERVER = 0x3A49712C  # thiscall (IMAPISession *, 0): after a load
SHOW_ERROR = 0x3A86D1DC  # thiscall (text, 0): the message about rules that can't be read
ASK_DELETE = 0x3A86D1B9  # thiscall, 16 bytes of arguments: "Delete rules?", about a file of a newer version
YES, NO = 6, 7  # IDYES, IDNO
# Outlook's catching frame: made, entered (its setjmp) and left. What was raised is at +0x48 of the frame.
FRAME, FRAME_ENTER, FRAME_LEAVE = 0x3A440DAA, 0x3A440DC9, 0x3A440DCF
RAISED_HRESULT = 0x3A460C31  # (what was raised): its HRESULT


def emulator(profile: Optional[str] = None):
    """OUTLLIB.DLL with its MAPI ready, on a machine with Corporate or Workgroup mail support, and no profile unless
    `profile` names one."""
    release = dataclasses.replace(outlook2000.OUTLOOK2000, install=partial(outlook2000.install, registered_to=None))
    emu = outlook97.emulator(profile=profile, real_mapi=True, outlook=release)
    emu.log_apis = False
    emu.call(START_MAPI, 0, budget=BUDGET)
    return emu


def load_import(emu, data: bytes) -> Tuple[int, int]:
    """Load `data` as Import Rules does: the HRESULT, and how many rules the list then has. A file that fails can leave
    the rule it was reading in the list; Import Rules throws the list away then."""
    rules = emu.call(COLLECTION, budget=BUDGET)
    block = emu.alloc(LIST_SIZE + 4)
    emu.write(block, bytes(LIST_SIZE + 4))
    emu.call(NEW_LIST, 4, this=block, budget=BUDGET)
    emu.put_u32(block, LIST_FUNCTIONS)
    stream = _stream(emu, data)
    result = emu.call(LOAD, stream.address, block + LIST_SIZE, block, this=rules, budget=BUDGET) & 0xFFFFFFFF
    stream.Release(emu)
    return result, emu.u32(block + LIST_COUNT)


def _caught(emu, function: int, this: int, *args: int) -> int:
    """Call a thiscall function of Outlook's inside its own catching frame, as all its callers do: what the function
    returned, or the HRESULT it raised."""
    result = emu.alloc(4)
    at = emu.alloc(256)
    code = bytearray()

    def add(text: str) -> None:
        code.extend(bytes.fromhex(text))

    def call(target: int) -> None:
        code.extend(b"\xE8" + struct.pack("<i", target - (at + len(code) + 5)))
    add("55 8BEC 83EC60 53 56 57 8D4DA0")  # the frame object is at ebp-0x60
    call(FRAME)
    add("6A00 8D45A0 50")
    call(FRAME_ENTER)
    add("59 85C0 59 7400")  # jz: nothing raised yet
    enter = len(code)
    add("FF75E8")  # what was raised
    call(RAISED_HRESULT)
    add("EB00")
    raised = len(code)
    code[enter - 1] = len(code) - enter
    for value in reversed(args):
        code.extend(b"\x68" + struct.pack("<I", value & 0xFFFFFFFF))
    code.extend(b"\xB9" + struct.pack("<I", this))
    call(function)
    code[raised - 1] = len(code) - raised
    code.extend(b"\xA3" + struct.pack("<I", result))
    call(FRAME_LEAVE)
    add("5F 5E 5B C9 C3")
    emu.write(at, bytes(code))
    emu.call(at, budget=BUDGET)
    return emu.u32(result)


class OwnRules:
    """Outlook 2000's rules collection for the rules file of the profile "Outlook" (RULES_FILE in emu.files)."""

    def __init__(self, emu, session: int, delete: int = NO):
        """`delete` is the user's answer to "Delete rules?"."""
        self.emu, self.session = emu, session
        self.address = emu.alloc(COLLECTION_SIZE)
        emu.write(self.address, bytes(COLLECTION_SIZE))
        emu.call(NEW_COLLECTION, this=self.address, budget=BUDGET)
        emu.write(READ_SERVER, b"\x31\xC0\xC2\x08\x00")  # xor eax, eax; ret 8
        emu.write(SHOW_ERROR, b"\x31\xC0\xC2\x08\x00")
        emu.write(ASK_DELETE, b"\xB8" + struct.pack("<I", delete) + b"\xC2\x10\x00")  # mov eax, delete; ret 16

    def load(self) -> int:
        """What the function returned (1: done, whether or not there were rules to read), or the error it raised."""
        return _caught(self.emu, LOAD_OWN, self.address, self.session)

    def save(self) -> int:
        """What the function returned, or the error it raised."""
        return _caught(self.emu, SAVE_OWN, self.address, self.session, 0, 0)

    @property
    def count(self) -> int:
        return self.emu.u32(self.address + COLLECTION_COUNT)


def session():
    """The emulator with a profile named "Outlook", and MAPI logged on to it: (emulator, IMAPISession *)."""
    emu = emulator("Outlook")
    filesystem._dirs(emu).add(filesystem.parent(RULES_FILE))  # which stays when a caller takes the file away
    mapi = realmapi.logon(emu, "Outlook")
    emu.put_u32(SESSION, mapi)
    # The first text Outlook asks for loads OUTLLIBR.DLL, and is an error itself, because a running Outlook has loaded
    # it by then. A file that can't be read asks for one.
    emu.files[RULES_FILE] = bytearray()
    OwnRules(emu, mapi).load()
    emu.files.pop(RULES_FILE, None)
    return emu, mapi
