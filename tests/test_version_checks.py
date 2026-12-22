"""VerSetConditionMask and VerifyVersionInfo, which a program uses to ask for a version of Windows or a later one."""
import struct

import pytest

from test_win64 import image
from windowsharness import winapi
from windowsharness.emu import Emulator


@pytest.fixture(params=[32, 64])
def emu(request):
    emu = Emulator(data=image(0x140000000, dll=False)) if request.param == 64 else Emulator()
    winapi.report_windows(emu, winapi.XP_SP3)
    return emu


def words(emu, mask: int) -> tuple:
    return (mask,) if emu.arch.bits == 64 else (mask & 0xFFFFFFFF, mask >> 32)


def call(emu, name: str, *args) -> int:
    handler, nargs = emu.handlers[name]
    return handler(emu, *args, *(0,) * (nargs - len(args)))


def verify(emu, major=0, minor=0, build=0, pack=0, product=0, wide=False, **conditions) -> int:
    kinds = {"minor": 1, "major": 2, "build": 4, "platform": 8, "pack_minor": 0x10, "pack": 0x20, "suite": 0x40, "product": 0x80}
    mask, types = 0, 0
    for name, condition in conditions.items():
        name = name.removeprefix("_")
        mask = call(emu, "VerSetConditionMask", *words(emu, mask), kinds[name], condition)
        types |= kinds[name]
    head = struct.pack("<IIIII", 284 if wide else 156, major, minor, build, 2) + bytes(256 if wide else 128)
    p = emu.alloc_bytes(head + struct.pack("<HHHBB", pack, 0, 0, product, 0))
    return call(emu, "VerifyVersionInfo" + ("W" if wide else "A"), p, types, *words(emu, mask))


def test_the_mask_has_three_bits_for_each_type(emu):
    mask = call(emu, "VerSetConditionMask", *words(emu, 0), 0x80, 1)
    assert mask == 1 << 21
    assert call(emu, "VerSetConditionMask", *words(emu, mask), 2, 3) == 1 << 21 | 3 << 3
    assert call(emu, "VerSetConditionMask", *words(emu, mask), 0, 3) == mask


@pytest.mark.parametrize("wide", [False, True])
def test_a_version_is_compared_part_by_part(emu, wide):
    at_least = dict(_major=3, _minor=3, _pack=3, wide=wide)
    assert verify(emu, 5, 1, pack=3, **at_least) == 1
    assert verify(emu, 5, 0, pack=4, **at_least) == 1  # the minor version is greater, so the service pack isn't compared
    emu.last_error = 0
    assert verify(emu, 5, 1, pack=4, **at_least) == 0 and emu.last_error == winapi.ERROR_OLD_WIN_VERSION
    assert verify(emu, 6, 0, **at_least) == 0


def test_the_workstation_is_not_a_server(emu):
    assert verify(emu, 5, 1, product=1, _product=1, _major=1, _minor=3) == 1
    assert verify(emu, 5, 1, product=3, _product=1) == 0


def test_no_types_is_an_error(emu):
    assert verify(emu, 5, 1) == 0 and emu.last_error == winapi.ERROR_BAD_ARGUMENTS
