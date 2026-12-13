"""Stand-ins for OUTLRPC.DLL, Outlook's table of running MAPI objects.

Outlook keeps one entry for each item it has open (an inspector, a folder view) so that opening the same item
again finds the window it already has. OUTLRPC.DLL keeps that table and shares it between processes. These
stand-ins keep it in Python, for this process only.

The arguments' meanings come from how OUTLLIB.DLL calls each function, not from OUTLRPC.DLL's code:
    MAPICreateMoniker(key, IMoniker **)
    MAPICreateMonikerFromProps(10 values describing the item, IMoniker **): one of them points at the item's
        entry ID as an SBinary (cb, lpb)
    MAPIRegisterMoniker(IUnknown *object, context, IMoniker *, DWORD *registration)
    MAPIRevokeMoniker(registration)
    MAPIIsRunningMoniker(IMoniker *): S_OK when registered, else S_FALSE [Inferred: Outlook binds to the
        moniker's object on S_OK]
    UpdateMessageMonikerEid(IMoniker *, new key)
A moniker's identity is the values it was made from, with any pointer to an SBinary read as its bytes, so
two monikers for the same item are equal even when their arguments were copied between calls [Inferred]."""

from __future__ import annotations

from typing import Dict, Tuple

from .mapi import E_NOINTERFACE, INTERFACES, S_OK, MapiObject, _IUNKNOWN, objects
from .winapi import HANDLERS

S_FALSE = 1
E_NOTIMPL = 0x80004001
MK_E_UNAVAILABLE = 0x800401E3
MK_E_NOOBJECT = 0x800401E5

INTERFACES.setdefault("IMoniker", _IUNKNOWN + [
    ("GetClassID", 2), ("IsDirty", 1), ("Load", 2), ("Save", 3), ("GetSizeMax", 2),
    ("BindToObject", 5), ("BindToStorage", 5), ("Reduce", 5), ("ComposeWith", 4), ("Enum", 3), ("IsEqual", 2),
    ("Hash", 2), ("IsRunning", 4), ("GetTimeOfLastChange", 4), ("Inverse", 2), ("CommonPrefixWith", 3),
    ("RelativePathTo", 3), ("GetDisplayName", 4), ("ParseDisplayName", 6), ("IsSystemMoniker", 2),
])


def _table(emu) -> Dict[int, Tuple[tuple, int, int]]:
    """registration -> (moniker key, object, context)."""
    return emu.state.setdefault("outlrpc_rot", {})


def _value(emu, v: int):
    """`v` itself, or the bytes of the SBinary it points at."""
    try:
        cb, lpb = emu.u32(v), emu.u32(v + 4)
        if 0 < cb <= 0x400 and lpb > 0x10000:
            return bytes(emu.read(lpb, cb))
    except Exception:
        pass
    return v


class MapiMoniker(MapiObject):
    interface = "IMoniker"

    def __init__(self, emu, key: tuple):
        super().__init__(emu)
        self.key = key

    def _entry(self):
        for registration, (key, obj, _) in _table(self.emu).items():
            if key == self.key:
                return registration, obj
        return None, 0

    def GetClassID(self, emu, p_clsid):
        return E_NOTIMPL

    def IsDirty(self, emu):
        return S_FALSE

    def BindToObject(self, emu, pbc, left, riid, p_out):
        _, obj = self._entry()
        if not obj:
            emu.put_u32(p_out, 0)
            return MK_E_UNAVAILABLE
        return emu.call(emu.u32(emu.u32(obj)), obj, riid, p_out)  # the object's QueryInterface

    def IsEqual(self, emu, other):
        mine = objects(emu).get(other)
        return S_OK if isinstance(mine, MapiMoniker) and mine.key == self.key else S_FALSE

    def Hash(self, emu, p_hash):
        emu.put_u32(p_hash, hash(self.key) & 0xFFFFFFFF)
        return S_OK

    def IsRunning(self, emu, pbc, left, newly):
        return S_OK if self._entry()[1] else S_FALSE

    def IsSystemMoniker(self, emu, p_kind):
        emu.put_u32(p_kind, 0)  # MKSYS_NONE
        return S_FALSE


def _api(name: str, nargs: int):
    def register(fn):
        HANDLERS[f"{name}@{4 * nargs}"] = (fn, nargs)
        HANDLERS[name] = (fn, nargs)
        return fn
    return register


@_api("MAPIInitializeROT", 0)
def MAPIInitializeROT(emu):
    emu.state["outlrpc_initialized"] = emu.state.get("outlrpc_initialized", 0) + 1
    return S_OK


@_api("MAPIUninitializeROT", 0)
def MAPIUninitializeROT(emu):
    emu.state["outlrpc_initialized"] = max(0, emu.state.get("outlrpc_initialized", 0) - 1)
    return S_OK


def _new_moniker(emu, key: tuple, p_out: int) -> int:
    if not p_out:
        return 0x80070057  # E_INVALIDARG
    emu.put_u32(p_out, MapiMoniker(emu, key).address)
    return S_OK


@_api("MAPICreateMoniker", 2)
def MAPICreateMoniker(emu, key, p_out):
    return _new_moniker(emu, ("key", _value(emu, key) if key else 0), p_out)


@_api("MAPICreateMonikerFromProps", 11)
def MAPICreateMonikerFromProps(emu, *args):
    *values, p_out = args
    return _new_moniker(emu, ("props",) + tuple(_value(emu, v) if v else 0 for v in values), p_out)


@_api("MAPIRegisterMoniker", 4)
def MAPIRegisterMoniker(emu, obj, context, p_moniker, p_registration):
    moniker = objects(emu).get(p_moniker)
    if not isinstance(moniker, MapiMoniker):
        return MK_E_NOOBJECT
    table = _table(emu)
    registration = max(table, default=0) + 1
    table[registration] = (moniker.key, obj, context)
    if obj:
        emu.call(emu.u32(emu.u32(obj) + 4), obj)  # AddRef, as the running object table holds it
    if p_registration:
        emu.put_u32(p_registration, registration)
    emu.events.append(("MAPIRegisterMoniker", registration))
    return S_OK


@_api("MAPIRevokeMoniker", 1)
def MAPIRevokeMoniker(emu, registration):
    entry = _table(emu).pop(registration, None)
    if entry is None:
        return 0x80070057  # E_INVALIDARG
    if entry[1]:
        emu.call(emu.u32(emu.u32(entry[1]) + 8), entry[1])  # Release
    return S_OK


@_api("MAPIIsRunningMoniker", 1)
def MAPIIsRunningMoniker(emu, p_moniker):
    moniker = objects(emu).get(p_moniker)
    return S_OK if isinstance(moniker, MapiMoniker) and moniker._entry()[1] else S_FALSE


@_api("UpdateMessageMonikerEid", 2)
def UpdateMessageMonikerEid(emu, p_moniker, key):
    """The item was saved and has a new entry ID: the moniker, and its registrations, now name that."""
    moniker = objects(emu).get(p_moniker)
    if not isinstance(moniker, MapiMoniker):
        return MK_E_NOOBJECT
    old, moniker.key = moniker.key, moniker.key + (("eid", _value(emu, key)),)
    table = _table(emu)
    for registration, (k, obj, context) in list(table.items()):
        if k == old:
            table[registration] = (moniker.key, obj, context)
    return S_OK
