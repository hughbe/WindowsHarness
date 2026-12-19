"""The OUTLRPC.DLL stand-in's monikers (outlrpc.py), equal and hashed as OUTLRPC.DLL's own are."""

import struct

from windowsharness import outlrpc
from windowsharness.emu import Emulator
from windowsharness.mapi import objects


def _binary(emu, data: bytes) -> int:
    return emu.alloc_bytes(struct.pack("<II", len(data), emu.alloc_bytes(data)))


def _from_props(emu, fifth: bytes, eid: bytes, other: int = 0):
    values = [other, 0, 0, 0, _binary(emu, fifth), _binary(emu, b"folder"), _binary(emu, eid), 0, 0, 0]
    out = emu.alloc(4)
    assert outlrpc.MAPICreateMonikerFromProps(emu, *values, out) == 0
    return objects(emu)[emu.u32(out)]


def test_monikers_from_props_are_equal_by_their_fifth_value_and_entry_id():
    emu = Emulator()
    a = _from_props(emu, b"store", b"EID-1", other=1)
    b = _from_props(emu, b"store", b"EID-1", other=2)  # a value IsEqual doesn't look at
    c = _from_props(emu, b"store", b"EID-2")
    d = _from_props(emu, b"other", b"EID-1")
    assert a.IsEqual(emu, b.address) == outlrpc.S_OK
    assert a.IsEqual(emu, c.address) == outlrpc.S_FALSE and a.IsEqual(emu, d.address) == outlrpc.S_FALSE
    out = emu.alloc(4)
    assert outlrpc.MAPICreateMoniker(emu, 0, out) == 0
    keyed = objects(emu)[emu.u32(out)]
    assert keyed.IsEqual(emu, keyed.address) == outlrpc.S_FALSE  # never equal, even to itself
    assert keyed.Hash(emu, emu.alloc(4)) == 0x80004005


def test_registration_follows_equality_and_the_new_entry_id():
    emu = Emulator()
    a = _from_props(emu, b"store", b"EID-1")
    item = _from_props(emu, b"item", b"item")  # any COM object stands for the open item
    assert outlrpc.MAPIRegisterMoniker(emu, item.address, 0, a.address, emu.alloc(4)) == 0
    assert outlrpc.MAPIIsRunningMoniker(emu, _from_props(emu, b"store", b"EID-1").address) == outlrpc.S_OK
    new = _binary(emu, b"EID-9")
    assert outlrpc.UpdateMessageMonikerEid(emu, a.address, new) == 0
    assert outlrpc.MAPIIsRunningMoniker(emu, _from_props(emu, b"store", b"EID-1").address) == outlrpc.S_FALSE
    assert outlrpc.MAPIIsRunningMoniker(emu, _from_props(emu, b"store", b"EID-9").address) == outlrpc.S_OK


def test_the_hash_is_outlrpc_s_fold():
    """Whole DWORDs XORed, then a remaining WORD shifted left 8 XORed in, then an AND with the last byte."""
    assert outlrpc._fold(b"\x01\x00\x00\x00\x02\x00\x00\x00") == 3
    assert outlrpc._fold(b"\x01\x00\x00\x00\x07") == 1 & 7
    assert outlrpc._fold(b"\xff\x00\x00\x00\x01\x00\x0f") == (0xFF ^ 0x100) & 0x0F
    emu = Emulator()
    a, p = _from_props(emu, b"\x10\x00\x00\x00", b"\x01\x00\x00\x00"), emu.alloc(4)
    assert a.Hash(emu, p) == 0 and emu.u32(p) == 0x11
