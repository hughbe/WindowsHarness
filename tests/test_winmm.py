"""WINMM's RIFF files read from memory, and its wave calls on a machine with no wave driver (winmm.py)."""

import struct

import pytest

from windowsharness import winmm
from windowsharness.emu import Emulator

MMIO_READ, MMIO_FINDCHUNK, MMIO_FINDRIFF = 0, 0x10, 0x20
WAVE, FMT, DATA = (struct.unpack("<I", t)[0] for t in (b"WAVE", b"fmt ", b"data"))


@pytest.fixture
def emu():
    return Emulator()


def test_a_wave_in_memory_is_read_chunk_by_chunk(emu):
    """Microsoft's "Accessing RIFF Files" example: descend into the WAVE form, into fmt, ascend, and into data."""
    fmt, data = b"\1\0" * 8, b"sound"  # an odd size, padded
    body = b"WAVE" + b"fmt " + struct.pack("<I", 16) + fmt + b"data" + struct.pack("<I", 5) + data + b"\0"
    image = emu.alloc_bytes(b"RIFF" + struct.pack("<I", len(body)) + body)
    # MMIOINFO: dwFlags, fccIOProc "MEM ", pIOProc, wErrorRet, htask, cchBuffer, pchBuffer
    info = emu.alloc_bytes(struct.pack("<I4s5I", 0, b"MEM ", 0, 0, 0, 8 + len(body), image).ljust(72, b"\0"))
    handle = winmm.mmioOpenA(emu, 0, info, MMIO_READ)
    parent, chunk, buf = emu.alloc(20), emu.alloc(20), emu.alloc(16)
    emu.put_u32(parent + 8, WAVE)
    assert handle and winmm.mmioDescend(emu, handle, parent, 0, MMIO_FINDRIFF) == 0
    emu.put_u32(chunk, FMT)
    assert winmm.mmioDescend(emu, handle, chunk, parent, MMIO_FINDCHUNK) == 0 and emu.u32(chunk + 4) == 16
    assert winmm.mmioRead(emu, handle, buf, 16) == 16 and emu.read(buf, 16) == fmt
    assert winmm.mmioAscend(emu, handle, chunk, 0) == 0
    emu.put_u32(chunk, DATA)
    assert winmm.mmioDescend(emu, handle, chunk, parent, MMIO_FINDCHUNK) == 0 and emu.u32(chunk + 4) == 5
    assert winmm.mmioRead(emu, handle, buf, 5) == 5 and emu.read(buf, 5) == data
    emu.put_u32(chunk, FMT)
    assert winmm.mmioAscend(emu, handle, chunk, 0) == 0
    assert winmm.mmioDescend(emu, handle, chunk, parent, MMIO_FINDCHUNK) == winmm.MMIOERR_CHUNKNOTFOUND
    assert winmm.mmioClose(emu, handle, 0) == 0


def test_no_wave_device_opens(emu):
    from windowsharness.winapi import FAKE_MODULES

    assert FAKE_MODULES["WINMM.DLL"]["waveOutOpen"][0](emu, 0, 0, 0, 0, 0, 0) == 6  # MMSYSERR_NODRIVER
