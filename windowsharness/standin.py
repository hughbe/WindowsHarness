"""COM objects written in Python, for the interfaces of Windows libraries that no Outlook image has (directx.py,
mlang.py). Each interface is named in INTERFACES with its methods; an object is a StandIn subclass that implements
them. A method that isn't modelled stops the run (EmuError "unsupported") with its interface and name, so a program
never gets an answer that the real library wouldn't give."""

from __future__ import annotations

import struct
from typing import Dict, List, Optional, Tuple

from .emu import EmuError
from .winapi import stub

S_OK, E_NOINTERFACE = 0, 0x80004002


def iid(text: str) -> bytes:
    a, b, c, d, e = text.strip("{}").split("-")
    return struct.pack("<IHH", int(a, 16), int(b, 16), int(c, 16)) + bytes.fromhex(d + e)


# Interface name -> (IID, the interface it inherits from, its own methods after the inherited ones, each with its
# argument count including `this`).
INTERFACES: Dict[str, Tuple[bytes, Optional[str], List[Tuple[str, int]]]] = {
    "IUnknown": (iid("{00000000-0000-0000-C000-000000000046}"), None, [
        ("QueryInterface", 3), ("AddRef", 1), ("Release", 1)]),
}


def _methods(name: str) -> List[Tuple[str, int]]:
    """Every method of an interface in vtable order, the inherited ones first."""
    iid, parent, own = INTERFACES[name]
    return (_methods(parent) if parent else []) + own


def ancestry(name: str) -> List[str]:
    names = []
    while name:
        names.append(name)
        name = INTERFACES[name][1]
    return names


def objects(emu) -> Dict[int, "StandIn"]:
    """The stand-in objects, by address. Kept outside emu.state, which snapshots deep-copy."""
    found = emu.__dict__.get("_stand_ins")
    if found is None:
        found = emu._stand_ins = {}
    return found


def vtable(emu, iface: str) -> int:
    """The address of an interface's vtable, made once per emulator: stubs that call the Python object's methods."""
    tables = emu.state.setdefault("stand_in_vtables", {})
    if iface not in tables:
        slots = [stub(emu, iface.lstrip("I")[:5].upper(), f"{iface}::{name}", _dispatch(iface, name), nargs)
                 for name, nargs in _methods(iface)]
        tables[iface] = emu.alloc_bytes(emu.arch.pack(*slots))
    return tables[iface]


def _dispatch(iface: str, name: str):
    def fn(emu, this, *args):
        obj = objects(emu).get(this)
        method = getattr(obj, name, None) if obj is not None else None
        if method is None:
            raise EmuError("unsupported", f"{iface}::{name} isn't modelled", 0)
        return method(emu, *args)
    return fn


class StandIn:
    """A stand-in object. Subclasses name their interface and implement methods by name, as Python methods taking
    (emu, *args) without `this`."""

    interface = "IUnknown"

    def __init__(self, emu):
        self.refs = 1
        self.address = emu.alloc(16)
        emu.put_ptr(self.address, vtable(emu, self.interface))
        objects(emu)[self.address] = self

    def QueryInterface(self, emu, p_iid, p_out):
        """This object for its interface and the ones it inherits, else E_NOINTERFACE with a null pointer."""
        wanted = emu.read(p_iid, 16)
        if any(INTERFACES[name][0] == wanted for name in ancestry(self.interface)):
            emu.put_ptr(p_out, self.address)
            self.refs += 1
            return S_OK
        emu.events.append(("QueryInterface", self.interface, wanted.hex()))
        emu.put_ptr(p_out, 0)
        return E_NOINTERFACE

    def AddRef(self, emu):
        self.refs += 1
        return self.refs

    def Release(self, emu):
        self.refs -= 1
        return max(self.refs, 0)
