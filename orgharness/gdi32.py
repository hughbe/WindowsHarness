"""GDI with no screen: objects and device contexts that keep their state, and
a log of every drawing call.

Every drawing call goes into `emu.gdi_log` as (name, hdc, args), with
coordinates in the logical units the program passed. A later probe can
replay the log as SVG.

Fonts are measured with a fixed, made-up metric (each character is a fixed
fraction of the font height), so text layout is reproducible.
"""

from __future__ import annotations

import struct
from dataclasses import dataclass, field
from typing import Dict, List, Optional

from .winapi import HANDLERS, api, const, _signed

OBJ_PEN, OBJ_BRUSH, OBJ_DC, OBJ_PAL, OBJ_FONT, OBJ_BITMAP, OBJ_REGION, OBJ_METAFILE = 1, 2, 3, 5, 6, 7, 8, 9

MM_TEXT = 1
LOGPIXELS = 96
CHAR_WIDTH = 0.5  # average character width as a fraction of the font height


@dataclass
class GdiObject:
    kind: int
    data: dict = field(default_factory=dict)


@dataclass
class DC:
    objects: Dict[int, int] = field(default_factory=dict)  # kind -> selected handle
    map_mode: int = MM_TEXT
    window_org: List[int] = field(default_factory=lambda: [0, 0])
    window_ext: List[int] = field(default_factory=lambda: [1, 1])
    viewport_org: List[int] = field(default_factory=lambda: [0, 0])
    viewport_ext: List[int] = field(default_factory=lambda: [1, 1])
    text_colour: int = 0
    bk_colour: int = 0xFFFFFF
    bk_mode: int = 2
    text_align: int = 0
    char_extra: int = 0
    rop2: int = 13
    poly_fill: int = 1
    stretch_mode: int = 1
    position: List[int] = field(default_factory=lambda: [0, 0])
    saved: List["DC"] = field(default_factory=list)
    info_only: bool = False  # made by CreateICA
    metafile: bool = False


def _state(emu):
    st = emu.state.get("gdi")
    if st is None:
        st = emu.state["gdi"] = {"objects": {}, "dcs": {}, "next": 0x50000, "stock": {}}
    return st


def _new(emu, obj) -> int:
    st = _state(emu)
    st["next"] += 4
    st["objects"][st["next"]] = obj
    return st["next"]


def _new_dc(emu, **kw) -> int:
    st = _state(emu)
    st["next"] += 4
    dc = DC(**kw)
    for kind in (OBJ_PEN, OBJ_BRUSH, OBJ_FONT):
        dc.objects[kind] = _stock(emu, {OBJ_PEN: 7, OBJ_BRUSH: 0, OBJ_FONT: 13}[kind])
    st["dcs"][st["next"]] = dc
    return st["next"]


def dc(emu, hdc) -> Optional[DC]:
    return _state(emu)["dcs"].get(hdc)


def obj(emu, handle) -> Optional[GdiObject]:
    return _state(emu)["objects"].get(handle)


def _log(emu, name, hdc, *args):
    emu.gdi_log.append((name, hdc, args))
    return 1


STOCK = {
    0: (OBJ_BRUSH, {"style": 0, "colour": 0xFFFFFF}),  # WHITE_BRUSH
    1: (OBJ_BRUSH, {"style": 0, "colour": 0xC0C0C0}),
    2: (OBJ_BRUSH, {"style": 0, "colour": 0x808080}),
    3: (OBJ_BRUSH, {"style": 0, "colour": 0x404040}),
    4: (OBJ_BRUSH, {"style": 0, "colour": 0x000000}),  # BLACK_BRUSH
    5: (OBJ_BRUSH, {"style": 1, "colour": 0}),  # NULL_BRUSH
    6: (OBJ_PEN, {"style": 0, "width": 0, "colour": 0xFFFFFF}),  # WHITE_PEN
    7: (OBJ_PEN, {"style": 0, "width": 0, "colour": 0x000000}),  # BLACK_PEN
    8: (OBJ_PEN, {"style": 5, "width": 0, "colour": 0}),  # NULL_PEN
    10: (OBJ_FONT, {"height": -13, "face": b"Courier"}),
    11: (OBJ_FONT, {"height": -13, "face": b"Courier"}),
    12: (OBJ_FONT, {"height": -13, "face": b"Arial"}),
    13: (OBJ_FONT, {"height": -13, "face": b"System"}),  # SYSTEM_FONT
    14: (OBJ_FONT, {"height": -13, "face": b"System"}),
    15: (OBJ_PAL, {"entries": [(0, 0, 0, 0)] * 20}),
    16: (OBJ_FONT, {"height": -13, "face": b"System"}),
    17: (OBJ_FONT, {"height": -11, "face": b"MS Sans Serif"}),
}


def _stock(emu, index) -> int:
    st = _state(emu)
    if index not in st["stock"]:
        kind, data = STOCK.get(index, (OBJ_BRUSH, {"style": 0, "colour": 0}))
        st["stock"][index] = _new(emu, GdiObject(kind, dict(data)))
    return st["stock"][index]


@api("GetStockObject", 1)
def GetStockObject(emu, index):
    return _stock(emu, index)


# ----- device contexts -----------------------------------------------------


@api("GetDC", 1)
def GetDC(emu, hwnd):
    return _new_dc(emu)


const("ReleaseDC", 2, 1)


@api("CreateCompatibleDC", 1)
def CreateCompatibleDC(emu, hdc):
    return _new_dc(emu)


@api("CreateICA", 4)
def CreateICA(emu, driver, device, port, devmode):
    return _new_dc(emu, info_only=True)


@api("DeleteDC", 1)
def DeleteDC(emu, hdc):
    return 1 if _state(emu)["dcs"].pop(hdc, None) else 0


@api("SaveDC", 1)
def SaveDC(emu, hdc):
    d = dc(emu, hdc)
    if d is None:
        return 0
    import copy

    snapshot = copy.deepcopy(d)
    snapshot.saved = []
    d.saved.append(snapshot)
    return len(d.saved)


@api("RestoreDC", 2)
def RestoreDC(emu, hdc, level):
    d = dc(emu, hdc)
    if d is None or not d.saved:
        return 0
    level = _signed(level)
    index = len(d.saved) + level if level < 0 else level - 1
    if not 0 <= index < len(d.saved):
        return 0
    saved = d.saved[index]
    rest = d.saved[:index]
    _state(emu)["dcs"][hdc] = saved
    saved.saved = rest
    return 1


@api("SelectObject", 2)
def SelectObject(emu, hdc, handle):
    d, o = dc(emu, hdc), obj(emu, handle)
    if d is None or o is None:
        return 0
    if o.kind == OBJ_REGION:
        return 2  # SIMPLEREGION
    old = d.objects.get(o.kind, 0)
    d.objects[o.kind] = handle
    return old


@api("DeleteObject", 1)
def DeleteObject(emu, handle):
    st = _state(emu)
    if handle in st["stock"].values():
        return 1
    return 1 if st["objects"].pop(handle, None) else 0


@api("GetObjectA", 3)
def GetObjectA(emu, handle, size, p):
    o = obj(emu, handle)
    if o is None:
        return 0
    if o.kind == OBJ_PEN:
        data = struct.pack("<IiiI", o.data["style"], o.data["width"], 0, o.data["colour"])
    elif o.kind == OBJ_BRUSH:
        data = struct.pack("<III", o.data["style"], o.data["colour"], o.data.get("hatch", 0))
    elif o.kind == OBJ_FONT:
        data = o.data.get("logfont") or _logfont(o.data)
    elif o.kind == OBJ_BITMAP:
        w, h = o.data["width"], o.data["height"]
        data = struct.pack("<iiiiHHI", 0, w, h, ((w * 24 + 15) // 16) * 2, 1, 24, 0)
    elif o.kind == OBJ_PAL:
        data = struct.pack("<H", len(o.data["entries"]))
    else:
        return 0
    if p == 0:
        return len(data)
    data = data[:size]
    emu.write(p, data)
    return len(data)


def _logfont(data) -> bytes:
    face = data.get("face", b"")[:31]
    return struct.pack("<5i8B", data["height"], 0, 0, 0, data.get("weight", 400), 0, 0, 0, 0, 0, 0, 0, 0) + \
        face + bytes(32 - len(face))


# ----- coordinates ---------------------------------------------------------


def _set_pair(attr):
    def fn(emu, hdc, x, y, p_old):
        d = dc(emu, hdc)
        if d is None:
            return 0
        old = getattr(d, attr)
        if p_old:
            emu.write(p_old, struct.pack("<2i", *old))
        setattr(d, attr, [_signed(x), _signed(y)])
        return 1
    return fn


HANDLERS["SetWindowOrgEx"] = (_set_pair("window_org"), 4)
HANDLERS["SetWindowExtEx"] = (_set_pair("window_ext"), 4)
HANDLERS["SetViewportOrgEx"] = (_set_pair("viewport_org"), 4)
HANDLERS["SetViewportExtEx"] = (_set_pair("viewport_ext"), 4)


def _get_pair(attr):
    def fn(emu, hdc, p):
        d = dc(emu, hdc)
        emu.write(p, struct.pack("<2i", *(getattr(d, attr) if d else (0, 0))))
        return 1
    return fn


HANDLERS["GetViewportOrgEx"] = (_get_pair("viewport_org"), 2)
HANDLERS["GetWindowOrgEx"] = (_get_pair("window_org"), 2)


@api("SetMapMode", 2)
def SetMapMode(emu, hdc, mode):
    d = dc(emu, hdc)
    if d is None:
        return 0
    old, d.map_mode = d.map_mode, mode
    if mode == MM_TEXT:
        d.window_ext, d.viewport_ext = [1, 1], [1, 1]
    elif mode in (2, 3, 4, 5, 6):  # LOMETRIC HIMETRIC LOENGLISH HIENGLISH TWIPS
        per_inch = {2: 254, 3: 2540, 4: 100, 5: 1000, 6: 1440}[mode]
        d.window_ext, d.viewport_ext = [per_inch, per_inch], [LOGPIXELS, -LOGPIXELS]
    return old


@api("GetMapMode", 1)
def GetMapMode(emu, hdc):
    d = dc(emu, hdc)
    return d.map_mode if d else 0


def _lp_to_dp(d: DC, x, y):
    if d.map_mode == MM_TEXT:
        return x - d.window_org[0] + d.viewport_org[0], y - d.window_org[1] + d.viewport_org[1]
    return (
        (x - d.window_org[0]) * d.viewport_ext[0] // (d.window_ext[0] or 1) + d.viewport_org[0],
        (y - d.window_org[1]) * d.viewport_ext[1] // (d.window_ext[1] or 1) + d.viewport_org[1],
    )


def _dp_to_lp(d: DC, x, y):
    if d.map_mode == MM_TEXT:
        return x - d.viewport_org[0] + d.window_org[0], y - d.viewport_org[1] + d.window_org[1]
    return (
        (x - d.viewport_org[0]) * d.window_ext[0] // (d.viewport_ext[0] or 1) + d.window_org[0],
        (y - d.viewport_org[1]) * d.window_ext[1] // (d.viewport_ext[1] or 1) + d.window_org[1],
    )


def _convert(fn):
    def handler(emu, hdc, p, n):
        d = dc(emu, hdc)
        if d is None:
            return 0
        pts = struct.unpack(f"<{2 * n}i", emu.read(p, 8 * n))
        out = []
        for i in range(n):
            out += fn(d, pts[2 * i], pts[2 * i + 1])
        emu.write(p, struct.pack(f"<{2 * n}i", *out))
        return 1
    return handler


HANDLERS["LPtoDP"] = (_convert(_lp_to_dp), 3)
HANDLERS["DPtoLP"] = (_convert(_dp_to_lp), 3)


# ----- attributes ----------------------------------------------------------


def _attr(attr):
    def fn(emu, hdc, value):
        d = dc(emu, hdc)
        if d is None:
            return 0
        old = getattr(d, attr)
        setattr(d, attr, value)
        return old
    return fn


for _name, _field in (
    ("SetTextColor", "text_colour"),
    ("SetBkColor", "bk_colour"),
    ("SetBkMode", "bk_mode"),
    ("SetTextAlign", "text_align"),
    ("SetTextCharacterExtra", "char_extra"),
    ("SetROP2", "rop2"),
    ("SetPolyFillMode", "poly_fill"),
    ("SetStretchBltMode", "stretch_mode"),
):
    HANDLERS[_name] = (_attr(_field), 2)


@api("GetROP2", 1)
def GetROP2(emu, hdc):
    d = dc(emu, hdc)
    return d.rop2 if d else 0


@api("GetNearestColor", 2)
def GetNearestColor(emu, hdc, colour):
    return colour & 0xFFFFFF


DEVICE_CAPS = {
    0: 0x400, 2: 1, 4: 270, 6: 203, 8: 1024, 10: 768, 12: 24, 14: 1, 16: 1, 18: 5, 20: 5, 22: 5,
    24: 0xFFFFFFFF, 26: 0, 28: 0, 32: 0, 34: 0x7FFF, 36: 0x7FFF, 38: 0x7E99, 40: 36, 42: 36, 44: 51,
    88: LOGPIXELS, 90: LOGPIXELS, 104: 0, 106: 0, 108: 24,
}


@api("GetDeviceCaps", 2)
def GetDeviceCaps(emu, hdc, index):
    return DEVICE_CAPS.get(index, 0)


const("Escape", 5, 0)


# ----- pens, brushes, bitmaps ----------------------------------------------


@api("CreatePen", 3)
def CreatePen(emu, style, width, colour):
    return _new(emu, GdiObject(OBJ_PEN, {"style": style, "width": _signed(width), "colour": colour}))


@api("ExtCreatePen", 5)
def ExtCreatePen(emu, style, width, p_brush, n_style, p_style):
    colour = emu.u32(p_brush + 4) if p_brush else 0
    return _new(emu, GdiObject(OBJ_PEN, {"style": style, "width": _signed(width), "colour": colour}))


@api("CreateSolidBrush", 1)
def CreateSolidBrush(emu, colour):
    return _new(emu, GdiObject(OBJ_BRUSH, {"style": 0, "colour": colour}))


@api("CreatePatternBrush", 1)
def CreatePatternBrush(emu, bitmap):
    return _new(emu, GdiObject(OBJ_BRUSH, {"style": 3, "colour": 0, "bitmap": bitmap}))


@api("CreateCompatibleBitmap", 3)
def CreateCompatibleBitmap(emu, hdc, w, h):
    return _new(emu, GdiObject(OBJ_BITMAP, {"width": _signed(w), "height": _signed(h)}))


@api("GetDIBits", 7)
def GetDIBits(emu, hdc, bitmap, start, lines, bits, info, usage):
    return lines


@api("SetDIBits", 7)
def SetDIBits(emu, hdc, bitmap, start, lines, bits, info, usage):
    return lines


# ----- fonts ---------------------------------------------------------------


@api("CreateFontA", 14)
def CreateFontA(emu, h, w, esc, orient, weight, italic, underline, strike, charset, out, clip, quality, pitch, face):
    data = {"height": _signed(h), "weight": weight, "italic": italic, "underline": underline,
            "face": emu.cstr(face) if face else b""}
    return _new(emu, GdiObject(OBJ_FONT, data))


@api("CreateFontIndirectA", 1)
def CreateFontIndirectA(emu, p):
    raw = emu.read(p, 60)
    h, w, esc, orient, weight = struct.unpack_from("<5i", raw)
    italic, underline = raw[20], raw[21]
    face = raw[28:].split(b"\0")[0]
    data = {"height": h, "weight": weight, "italic": italic, "underline": underline, "face": face,
            "logfont": raw}
    return _new(emu, GdiObject(OBJ_FONT, data))


def _font(emu, hdc) -> dict:
    d = dc(emu, hdc)
    o = obj(emu, d.objects.get(OBJ_FONT)) if d else None
    return o.data if o else {"height": -13}


def _height(font) -> int:
    h = font.get("height", -13)
    return abs(h) if h else 13


@api("GetTextMetricsA", 2)
def GetTextMetricsA(emu, hdc, p):
    font = _font(emu, hdc)
    h = _height(font)
    if font.get("height", 0) < 0:
        internal = h // 5
        cell = h + internal
    else:
        cell, internal = h, h // 6
    ascent = cell * 4 // 5
    avg = max(1, int(cell * CHAR_WIDTH))
    data = struct.pack("<11i", cell, ascent, cell - ascent, internal, 0, avg, avg * 2,
                       font.get("weight", 400), 0, LOGPIXELS, LOGPIXELS)
    data += bytes([0x20, 0xFF, 0x1F, 0x20, 1 if font.get("italic") else 0, 1 if font.get("underline") else 0,
                   0, 0x26, 0]) + bytes(3)
    emu.write(p, data)
    return 1


def _char_width(emu, hdc) -> int:
    font = _font(emu, hdc)
    h = _height(font)
    cell = h + h // 5 if font.get("height", 0) < 0 else h
    return max(1, int(cell * CHAR_WIDTH))


@api("GetTextExtentPointA", 4)
def GetTextExtentPointA(emu, hdc, text, n, p):
    font = _font(emu, hdc)
    h = _height(font)
    cell = h + h // 5 if font.get("height", 0) < 0 else h
    d = dc(emu, hdc)
    extra = d.char_extra if d else 0
    emu.write(p, struct.pack("<2i", n * (_char_width(emu, hdc) + extra), cell))
    return 1


@api("GetCharWidthA", 4)
def GetCharWidthA(emu, hdc, first, last, p):
    w = _char_width(emu, hdc)
    count = last - first + 1
    emu.write(p, struct.pack(f"<{count}i", *([w] * count)))
    return 1


const("EnumFontFamiliesExA", 5, 1)
const("EnumFontsA", 4, 1)


# ----- palettes ------------------------------------------------------------


@api("CreatePalette", 1)
def CreatePalette(emu, p):
    count = struct.unpack("<HH", emu.read(p, 4))[1]
    entries = [tuple(emu.read(p + 4 + 4 * i, 4)) for i in range(count)]
    return _new(emu, GdiObject(OBJ_PAL, {"entries": entries}))


@api("GetPaletteEntries", 4)
def GetPaletteEntries(emu, pal, start, count, p):
    o = obj(emu, pal)
    entries = o.data["entries"][start : start + count] if o else []
    for i, e in enumerate(entries):
        emu.write(p + 4 * i, bytes(e))
    return len(entries)


@api("SelectPalette", 3)
def SelectPalette(emu, hdc, pal, background):
    d = dc(emu, hdc)
    if d is None:
        return 0
    old = d.objects.get(OBJ_PAL, _stock(emu, 15))
    d.objects[OBJ_PAL] = pal
    return old


const("RealizePalette", 1, 0)


# ----- regions and clipping ------------------------------------------------


@api("CreateRectRgn", 4)
def CreateRectRgn(emu, l, t, r, b):
    return _new(emu, GdiObject(OBJ_REGION, {"rect": [_signed(v) for v in (l, t, r, b)]}))


@api("CreateRoundRectRgn", 6)
def CreateRoundRectRgn(emu, l, t, r, b, w, h):
    return _new(emu, GdiObject(OBJ_REGION, {"rect": [_signed(v) for v in (l, t, r, b)]}))


@api("CreatePolygonRgn", 3)
def CreatePolygonRgn(emu, p, n, mode):
    pts = struct.unpack(f"<{2 * n}i", emu.read(p, 8 * n))
    xs, ys = pts[0::2], pts[1::2]
    return _new(emu, GdiObject(OBJ_REGION, {"rect": [min(xs), min(ys), max(xs), max(ys)], "points": pts}))


@api("OffsetRgn", 3)
def OffsetRgn(emu, rgn, dx, dy):
    o = obj(emu, rgn)
    if o:
        l, t, r, b = o.data["rect"]
        dx, dy = _signed(dx), _signed(dy)
        o.data["rect"] = [l + dx, t + dy, r + dx, b + dy]
    return 2


@api("PaintRgn", 2)
def PaintRgn(emu, hdc, rgn):
    o = obj(emu, rgn)
    return _log(emu, "PaintRgn", hdc, *(o.data["rect"] if o else ()))


@api("InvertRgn", 2)
def InvertRgn(emu, hdc, rgn):
    o = obj(emu, rgn)
    return _log(emu, "InvertRgn", hdc, *(o.data["rect"] if o else ()))


const("SelectClipRgn", 2, 2)
const("IntersectClipRect", 5, 2)
const("ExcludeClipRect", 5, 2)


# ----- metafiles -----------------------------------------------------------


@api("CreateMetaFileA", 1)
def CreateMetaFileA(emu, name):
    return _new_dc(emu, metafile=True)


@api("CloseMetaFile", 1)
def CloseMetaFile(emu, hdc):
    _state(emu)["dcs"].pop(hdc, None)
    return _new(emu, GdiObject(OBJ_METAFILE, {}))


@api("CopyMetaFileA", 2)
def CopyMetaFileA(emu, mf, name):
    return _new(emu, GdiObject(OBJ_METAFILE, {}))


const("DeleteMetaFile", 1, 1)
const("GetMetaFileBitsEx", 3, 0)


@api("SetMetaFileBitsEx", 2)
def SetMetaFileBitsEx(emu, size, data):
    return _new(emu, GdiObject(OBJ_METAFILE, {}))


@api("PlayMetaFile", 2)
def PlayMetaFile(emu, hdc, mf):
    return _log(emu, "PlayMetaFile", hdc, mf)


# ----- drawing -------------------------------------------------------------


def _points(emu, p, n):
    pts = struct.unpack(f"<{2 * n}i", emu.read(p, 8 * n))
    return tuple(zip(pts[0::2], pts[1::2]))


def _pen_brush(emu, hdc):
    d = dc(emu, hdc)
    if d is None:
        return None, None
    pen = obj(emu, d.objects.get(OBJ_PEN))
    brush = obj(emu, d.objects.get(OBJ_BRUSH))
    return (pen.data if pen else None), (brush.data if brush else None)


@api("MoveToEx", 4)
def MoveToEx(emu, hdc, x, y, p_old):
    d = dc(emu, hdc)
    if d is None:
        return 0
    if p_old:
        emu.write(p_old, struct.pack("<2i", *d.position))
    d.position = [_signed(x), _signed(y)]
    return 1


@api("LineTo", 3)
def LineTo(emu, hdc, x, y):
    d = dc(emu, hdc)
    if d is None:
        return 0
    start = tuple(d.position)
    d.position = [_signed(x), _signed(y)]
    pen, _ = _pen_brush(emu, hdc)
    return _log(emu, "Line", hdc, start, tuple(d.position), pen)


@api("Polyline", 3)
def Polyline(emu, hdc, p, n):
    pen, _ = _pen_brush(emu, hdc)
    return _log(emu, "Polyline", hdc, _points(emu, p, n), pen)


@api("Polygon", 3)
def Polygon(emu, hdc, p, n):
    pen, brush = _pen_brush(emu, hdc)
    return _log(emu, "Polygon", hdc, _points(emu, p, n), pen, brush)


@api("Rectangle", 5)
def Rectangle(emu, hdc, l, t, r, b):
    pen, brush = _pen_brush(emu, hdc)
    return _log(emu, "Rectangle", hdc, tuple(_signed(v) for v in (l, t, r, b)), pen, brush)


@api("RoundRect", 7)
def RoundRect(emu, hdc, l, t, r, b, w, h):
    pen, brush = _pen_brush(emu, hdc)
    return _log(emu, "RoundRect", hdc, tuple(_signed(v) for v in (l, t, r, b, w, h)), pen, brush)


@api("Arc", 9)
def Arc(emu, hdc, *coords):
    pen, _ = _pen_brush(emu, hdc)
    return _log(emu, "Arc", hdc, tuple(_signed(v) for v in coords), pen)


@api("TextOutA", 5)
def TextOutA(emu, hdc, x, y, text, n):
    d = dc(emu, hdc)
    return _log(emu, "Text", hdc, (_signed(x), _signed(y)), emu.read(text, n) if n else b"",
                dict(_font(emu, hdc), colour=d.text_colour if d else 0, align=d.text_align if d else 0))


@api("ExtTextOutA", 8)
def ExtTextOutA(emu, hdc, x, y, options, p_rect, text, n, p_dx):
    d = dc(emu, hdc)
    return _log(emu, "Text", hdc, (_signed(x), _signed(y)), emu.read(text, n) if n else b"",
                dict(_font(emu, hdc), colour=d.text_colour if d else 0, align=d.text_align if d else 0))


@api("PatBlt", 6)
def PatBlt(emu, hdc, x, y, w, h, rop):
    _, brush = _pen_brush(emu, hdc)
    return _log(emu, "PatBlt", hdc, tuple(_signed(v) for v in (x, y, w, h)), rop, brush)


@api("BitBlt", 9)
def BitBlt(emu, hdc, x, y, w, h, src, sx, sy, rop):
    return _log(emu, "BitBlt", hdc, tuple(_signed(v) for v in (x, y, w, h)), src, rop)


@api("StretchDIBits", 13)
def StretchDIBits(emu, hdc, x, y, w, h, sx, sy, sw, sh, bits, info, usage, rop):
    return _log(emu, "StretchDIBits", hdc, tuple(_signed(v) for v in (x, y, w, h)), rop)
