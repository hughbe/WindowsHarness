"""Stand-ins for OUTLRPC.DLL, Outlook's table of running MAPI objects.

Outlook keeps one entry for each item it has open (an inspector, a folder view) so that opening the same item
again finds the window it already has. OUTLRPC.DLL keeps that table and shares it between processes. These
stand-ins keep it in Python, for this process only.

The arguments' meanings come from how OUTLLIB.DLL calls each function, not from OUTLRPC.DLL's code:
    MAPICreateMoniker(key, IMoniker **)
    MAPICreateMonikerFromProps(10 values describing the item, IMoniker **): the fifth and seventh point at
        SBinary values (cb, lpb), the seventh being the item's entry ID (UpdateMessageMonikerEid replaces it)
    MAPIRegisterMoniker(IUnknown *object, context, IMoniker *, DWORD *registration)
    MAPIRevokeMoniker(registration)
    MAPIIsRunningMoniker(IMoniker *): OUTLRPC.DLL's (0x6E43195F) returns the moniker's IsRunning(NULL, NULL,
        NULL), and its moniker's IsRunning (0x6E431971) returns its running object table's IsRunning for it: S_OK
        when registered, else S_FALSE (IRunningObjectTable::IsRunning)
    UpdateMessageMonikerEid(IMoniker *, new entry ID): OUTLRPC.DLL's (0x6E431A20) replaces the seventh value
Equality is OUTLRPC.DLL's IMoniker::IsEqual (0x6E431A83): only two monikers made by MAPICreateMonikerFromProps can be
equal (one from MAPICreateMoniker never is), and they are when their fifth values have the same bytes and their
seventh values (the entry IDs) have the same bytes or, for a registered moniker, when the object registered with it
says they name the same item: its method 4 gives an object whose method 10 is CompareEntryIDs(cb1, lpb1, cb2, lpb2,
0, &result) (0x6E431B01-0x6E431B47). MAPIRegisterMoniker keeps the object on the moniker (0x6E43126C). The running
object table finds a moniker's registration by that equality."""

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
    """registration -> (moniker, object, context)."""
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


def _fold(data: bytes) -> int:
    """OUTLRPC.DLL's hash of an SBinary (0x6E4339D3): its whole DWORDs XORed; then, with two or three bytes left,
    the next WORD shifted left 8 XORed in; then, with any byte left, the result ANDed with the byte that follows the
    last whole DWORD, or with three left the byte after that WORD. With exactly two left, the DLL ANDs with the byte
    after the data, outside the value: the stand-in has no such byte and uses 0."""
    whole = len(data) // 4 * 4
    out = 0
    for i in range(0, whole, 4):
        out ^= int.from_bytes(data[i:i + 4], "little")
    rest = data[whole:]
    if len(rest) >= 2:
        out ^= int.from_bytes(rest[:2], "little") << 8
        rest = rest[2:] or b"\0"
    if rest:
        out &= rest[0]
    return out


class MapiMoniker(MapiObject):
    interface = "IMoniker"

    def __init__(self, emu, key: tuple):
        super().__init__(emu)
        self.key = key
        self.registered = 0  # the object last registered with this moniker

    def _ids(self):
        """(fifth value, entry ID) as bytes, or None for a moniker that is never equal to another."""
        if self.key[0] != "props":
            return None
        fifth, eid = self.key[5], self.key[7]
        if not isinstance(fifth, bytes) or not isinstance(eid, bytes):
            return None
        return fifth, eid

    def same(self, other: "MapiMoniker") -> bool:
        mine, theirs = self._ids(), other._ids()
        if mine is None or theirs is None or mine[0] != theirs[0]:
            return False
        if mine[1] == theirs[1]:
            return True
        if not self.registered:
            return False
        emu = self.emu
        out = emu.alloc(4)
        emu.put_u32(out, 0)
        if emu.call(emu.u32(emu.u32(self.registered) + 0x10), self.registered, out) & 0x80000000:
            return False
        helper = emu.u32(out)
        if not helper:
            return False
        result = emu.alloc(4)
        emu.put_u32(result, 0)
        a, b = emu.alloc_bytes(mine[1]), emu.alloc_bytes(theirs[1])
        hr = emu.call(emu.u32(emu.u32(helper) + 0x28), helper, len(mine[1]), a, len(theirs[1]), b, 0, result)
        emu.call(emu.u32(emu.u32(helper) + 8), helper)  # Release
        return not hr & 0x80000000 and emu.u32(result) != 0

    def _entry(self):
        for registration, (moniker, obj, _) in _table(self.emu).items():
            if moniker is self or moniker.same(self):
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
        theirs = objects(emu).get(other)
        return S_OK if isinstance(theirs, MapiMoniker) and self.same(theirs) else S_FALSE

    def Hash(self, emu, p_hash):
        """OUTLRPC.DLL's (0x6E433628): E_FAIL for a moniker not made from props, else the fold of the fifth value
        XORed with the fold of the entry ID."""
        ids = self._ids()
        if ids is None:
            return 0x80004005  # E_FAIL
        emu.put_u32(p_hash, _fold(ids[0]) ^ _fold(ids[1]))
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
    table[registration] = (moniker, obj, context)
    moniker.registered = obj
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
    if moniker.key[0] == "props":
        moniker.key = moniker.key[:7] + (_value(emu, key) if key else 0,) + moniker.key[8:]
    return S_OK
