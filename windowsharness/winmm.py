"""WINMM.DLL's functions for reading a RIFF file from memory (mmio*) and for wave devices, for a program that plays a
sound itself, as Microsoft Agent's server does for its characters. winapi.py has the rest of WINMM (PlaySound).

The mmio functions follow Wine's dlls/winmm/mmio.c. A file is opened for reading from memory only (an MMIOINFO whose
fccIOProc is FOURCC_MEM). The wave device has no driver, so nothing can be played through it: waveOutOpen gives
MMSYSERR_NODRIVER ("No device driver is present", Microsoft's waveOutOpen)."""

from __future__ import annotations

import struct

from .winapi import FAKE_MODULES

MMSYSERR_NODRIVER, MMSYSERR_INVALHANDLE = 6, 5
MMIOERR_CHUNKNOTFOUND = 265
MMIO_FINDCHUNK, MMIO_FINDRIFF, MMIO_FINDLIST = 0x10, 0x20, 0x40
FOURCC_MEM, FOURCC_RIFF, FOURCC_LIST = (struct.unpack("<I", name)[0] for name in (b"MEM ", b"RIFF", b"LIST"))
# MMIOINFO: fccIOProc is its second field, cchBuffer its sixth and pchBuffer its seventh
MMIOINFO_IOPROC, MMIOINFO_ERROR, MMIOINFO_SIZE, MMIOINFO_BUFFER = 4, 12, 20, 24


def _files(emu) -> dict:
    return emu.state.setdefault("mmio_files", {})


def mmioOpenA(emu, name, info, flags):
    if name or not info or emu.u32(info + MMIOINFO_IOPROC) != FOURCC_MEM or flags & 0x3:
        raise NotImplementedError("mmioOpen of anything but memory, for reading")
    emu.put_u32(info + MMIOINFO_ERROR, 0)
    handle = 0x4D00 + 4 * (emu.state.get("mmio_count", 0) + 1)
    emu.state["mmio_count"] = (handle - 0x4D00) // 4
    _files(emu)[handle] = {"at": emu.u32(info + MMIOINFO_BUFFER), "size": emu.u32(info + MMIOINFO_SIZE), "pos": 0}
    return handle


def mmioClose(emu, handle, flags):
    return 0 if _files(emu).pop(handle, None) else MMSYSERR_INVALHANDLE


def mmioRead(emu, handle, buffer, count):
    f = _files(emu).get(handle)
    if f is None:
        return 0xFFFFFFFF
    count = max(0, min(count, f["size"] - f["pos"]))
    if count:
        emu.write(buffer, emu.read(f["at"] + f["pos"], count))
    f["pos"] += count
    return count


def mmioDescend(emu, handle, chunk, parent, flags):
    """MMCKINFO: ckid, cksize, fccType, dwDataOffset, dwFlags."""
    f = _files(emu).get(handle)
    if f is None:
        return MMSYSERR_INVALHANDLE
    at = f["pos"]
    if parent:
        size, _, start = struct.unpack("<3I", emu.read(parent + 4, 12))
        if not start <= at < start + size:
            return MMIOERR_CHUNKNOTFOUND
    wanted, kind = 0, 0
    if flags & MMIO_FINDCHUNK:
        wanted = emu.u32(chunk)
    if flags & (MMIO_FINDLIST | MMIO_FINDRIFF):
        wanted, kind = FOURCC_LIST if flags & MMIO_FINDLIST else FOURCC_RIFF, emu.u32(chunk + 8)
    while True:
        head = emu.read(f["at"] + f["pos"], max(0, min(12, f["size"] - f["pos"]))) if f["pos"] < f["size"] else b""
        if len(head) < 8:
            f["pos"] = at
            return MMIOERR_CHUNKNOTFOUND
        ident, size, form = struct.unpack("<3I", head.ljust(12, b"\0"))
        data = f["pos"] + 8
        if (not wanted or wanted == ident) and (not kind or kind == form):
            break
        at = f["pos"] = data + (size + 1 & ~1)
    outer = ident in (FOURCC_RIFF, FOURCC_LIST)
    f["pos"] = data + 4 if outer else data
    emu.write(chunk, struct.pack("<5I", ident, size, form if outer else 0, data, 0))
    return 0


def mmioAscend(emu, handle, chunk, flags):
    f = _files(emu).get(handle)
    if f is None:
        return MMSYSERR_INVALHANDLE
    _, size, _, data = struct.unpack("<4I", emu.read(chunk, 16))
    f["pos"] = data + (size + 1 & ~1)
    return 0


def _no_driver(emu, *args):
    return MMSYSERR_NODRIVER


def _no_device(emu, *args):
    return MMSYSERR_INVALHANDLE


FAKE_MODULES["WINMM.DLL"].update({
    "mmioOpenA": (mmioOpenA, 3), "mmioClose": (mmioClose, 2), "mmioRead": (mmioRead, 3),
    "mmioDescend": (mmioDescend, 4), "mmioAscend": (mmioAscend, 3), "waveOutOpen": (_no_driver, 6),
    "waveOutClose": (_no_device, 1), "waveOutPrepareHeader": (_no_device, 3), "waveOutUnprepareHeader": (_no_device, 3),
    "waveOutWrite": (_no_device, 3), "waveOutReset": (_no_device, 1)})
