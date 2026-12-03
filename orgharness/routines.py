"""Calls into individual routines of ORGCHART.EXE.

Addresses are virtual addresses in the 1995 build (docs/reverse-engineering/program.md).
"""

from __future__ import annotations

from .emu import Emulator

CHECKSUM = 0x4C0880  # cdecl void Checksum(BYTE *data, WORD len, WORD *sum, WORD *rotxor)
CHUNK = 0xFFFE  # the save code re-reads the file in chunks of this size


def checksum(emu: Emulator, data: bytes) -> "tuple[int, int]":
    """Run the program's own footer checksum over `data`."""
    p_sum = emu.alloc(2)
    p_rotxor = emu.alloc(2)
    buf = emu.alloc(CHUNK)
    for start in range(0, len(data), CHUNK):
        chunk = data[start : start + CHUNK]
        emu.write(buf, chunk)
        emu.call(CHECKSUM, buf, len(chunk), p_sum, p_rotxor)
    return emu.u16(p_sum), emu.u16(p_rotxor)
