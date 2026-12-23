"""Windows calls that Office XP makes and the earlier versions of Outlook don't. Each follows Microsoft's
documentation of the function, or Wine's or ReactOS's source where the documentation doesn't say, as cited."""

from __future__ import annotations

import struct

from .winapi import HANDLERS, api, catches_faults, lstrlenW


@api("lstrcpyW", 2)
@catches_faults()
def lstrcpyW(emu, dst, src):
    emu.copy(src, dst, 2 * (lstrlenW(emu, src) + 1))
    return dst


@api("lstrcatW", 2)
@catches_faults()
def lstrcatW(emu, dst, src):
    emu.copy(src, dst + 2 * lstrlenW(emu, dst), 2 * (lstrlenW(emu, src) + 1))
    return dst


# ----- GDI ---------------------------------------------------------------------------------------------------------

GDI_ERROR = 0xFFFFFFFF


@api("GetFontData", 5)
def GetFontData(emu, hdc, table, offset, buffer, size):
    """Bytes of the selected font's file: of the table whose tag is `table` (its four characters, the first in the low
    byte), or with 0 of the whole file, from `offset` on. With no buffer, how many there are from there on. GDI_ERROR for
    a table the font doesn't have."""
    from . import fonts
    from .gdi32 import _font

    font = _font(emu, hdc)
    data = fonts.data(font.get("face", b"").decode("cp1252", "replace"), font.get("weight", 400) >= 600,
                      bool(font.get("italic")), struct.pack("<I", table) if table else b"")
    if data is None or offset > len(data):
        return GDI_ERROR
    if not buffer or not size:
        return len(data) - offset
    part = data[offset:offset + size]
    emu.write(buffer, part)
    return len(part)
