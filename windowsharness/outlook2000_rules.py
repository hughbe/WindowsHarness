"""Outlook 2000's own function that loads rules, called on its own, as outlook2002_rules.py does for Outlook 2002.

Outlook isn't started: no code of OUTLOOK.EXE runs beyond being mapped, and nothing here asks for a licence. So the
machine has no registered user, where outlook2000.emulator reports a made-up one (outlook2000.REGISTERED_TO). The
function is in OUTLLIB.DLL (9.0.0.2711), and needs only its table of MAPI functions, which OUTLLIB's own routine fills
before it calls MAPIInitialize (START_MAPI).

Outlook has one rules collection, made the first time something asks for it. An import is loaded into a list that the
caller gives, and Outlook's own copy into the collection. Only the import is here.
"""
from __future__ import annotations

import dataclasses
from functools import partial
from typing import Tuple

from . import outlook97, outlook2000
from .outlook2002_rules import BUDGET, _stream

START_MAPI = 0x3A42A3D9  # (MAPIINIT *): fills the table of MAPI functions, then MAPIInitialize
COLLECTION = 0x3A56BA3D  # (): the rules collection, made if there isn't one
NEW_LIST, LIST_FUNCTIONS, LIST_SIZE = 0x3A8862FF, 0x3A497610, 0x24  # thiscall (how many rules to grow by)
LOAD = 0x3A498E27  # thiscall (IStream *, the newer version found *, list)
LIST_COUNT = 0x08  # a field of a list


def emulator():
    """OUTLLIB.DLL with its MAPI ready, on a machine with Corporate or Workgroup mail support and no profile."""
    release = dataclasses.replace(outlook2000.OUTLOOK2000, install=partial(outlook2000.install, registered_to=None))
    emu = outlook97.emulator(profile=None, real_mapi=True, outlook=release)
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
