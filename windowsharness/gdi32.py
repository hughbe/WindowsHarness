"""GDI with no screen: objects and device contexts that keep their state, and
a log of every drawing call.

Every drawing call goes into `emu.gdi_log` as (name, hdc, args), with
coordinates in the logical units the program passed. A later probe can
replay the log as SVG.

Fonts are measured with the real metrics of the TrueType core fonts (see
windowsharness.fonts), so text layout matches Windows to within rounding.
"""

from __future__ import annotations

import struct
from dataclasses import dataclass, field
from functools import lru_cache
from typing import Dict, List, Optional, Tuple

from .winapi import FAKE_MODULE_FIRST_IN, FAKE_MODULES, HANDLERS, api, const, _signed, wide_versions

OBJ_PEN, OBJ_BRUSH, OBJ_DC, OBJ_PAL, OBJ_FONT, OBJ_BITMAP, OBJ_REGION, OBJ_METAFILE = 1, 2, 3, 5, 6, 7, 8, 9

MM_TEXT = 1
LOGPIXELS = 96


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
    clip: Optional[List[int]] = None  # the clip rectangle in device units, as GDI keeps it, or None
    clip_rects: Optional[list] = None  # the clip region's rectangles in device units, when one was selected
    brush_org: List[int] = field(default_factory=lambda: [0, 0])
    arc_direction: int = 1  # AD_COUNTERCLOCKWISE
    justification: List[int] = field(default_factory=lambda: [0, 0])
    icm_mode: int = 1  # ICM_OFF
    graphics_mode: int = 1  # GM_COMPATIBLE
    path: Optional[list] = None  # the figures of a path being built (BeginPath) or closed, else None
    in_path: bool = False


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
    for kind in (OBJ_PEN, OBJ_BRUSH, OBJ_FONT, OBJ_PAL):
        dc.objects[kind] = _stock(emu, {OBJ_PEN: 7, OBJ_BRUSH: 0, OBJ_FONT: 13, OBJ_PAL: 15}[kind])
    st["dcs"][st["next"]] = dc
    return st["next"]


def dc(emu, hdc) -> Optional[DC]:
    return _state(emu)["dcs"].get(hdc)


def obj(emu, handle) -> Optional[GdiObject]:
    return _state(emu)["objects"].get(handle)


def metafile_dcs(emu) -> set:
    """The handles of the metafile DCs open now: made by CreateMetaFile or CreateEnhMetaFile and not yet closed, in
    a 32-bit or a 16-bit program. A program may paint its windows while it records a metafile, so a hook on its
    drawing code tells the two apart by the DC it draws into (is_metafile), not by when it runs."""
    return {hdc for hdc, d in emu.state.get("gdi", {}).get("dcs", {}).items() if d.metafile}


def is_metafile(emu, hdc) -> bool:
    """Whether hdc is a metafile DC that is open now (metafile_dcs)."""
    d = emu.state.get("gdi", {}).get("dcs", {}).get(hdc)
    return d is not None and d.metafile


def _log(emu, name, hdc, *args):
    """Record a drawing call: (name, hdc, args in logical units, transform).

    transform is (map mode, window origin, window extent, viewport origin,
    viewport extent, clip), so device coordinates can be worked out with
    to_device; clip is the clip rectangle (left, top, right, bottom) in logical
    units that IntersectClipRect and SelectClipRgn left, or None.
    """
    d = dc(emu, hdc)
    transform = None
    if d:
        transform = (d.map_mode, tuple(d.window_org), tuple(d.window_ext), tuple(d.viewport_org),
                     tuple(d.viewport_ext))
        clip = None
        if d.clip:
            # GDI fixes a clip in device units when it is set; give it in this call's logical units.
            space = _clip_space(d)
            (l, t), (r, b) = from_device(space, *d.clip[:2]), from_device(space, *d.clip[2:])
            clip = (min(l, r), min(t, b), max(l, r), max(t, b))
        transform += (clip,)
    emu.gdi_log.append((name, hdc, args, transform))
    return 1


def _scale(n, num, den):
    """n * num / den rounded to the nearest integer, a half rounded up, as GDI rounds a mapped point: Wine maps it
    with floating point and rounds with GDI_ROUND, floor(value + 0.5). Worked in integers, so it is exact."""
    if den < 0:
        num, den = -num, -den
    return (2 * n * num + den) // (2 * den)


def to_device(transform, x, y):
    """A logical point in device units, rounded as LPtoDP rounds; transform is a logged call's, or a DC's mapping
    as (map mode, window origin, window extent, viewport origin, viewport extent)."""
    if transform is None:
        return x, y
    mode, wo, we, vo, ve = transform[:5]
    if mode == MM_TEXT:
        return x - wo[0] + vo[0], y - wo[1] + vo[1]
    return _scale(x - wo[0], ve[0], we[0] or 1) + vo[0], _scale(y - wo[1], ve[1], we[1] or 1) + vo[1]


def _clip_space(d) -> tuple:
    """The mapping a DC's clip is fixed in. A metafile has no device: its clip records are replayed in the
    playback's units, so only the window and viewport origins in force when the clip is set count."""
    if d.metafile:
        return (MM_TEXT, tuple(d.window_org), (1, 1), tuple(d.viewport_org), (1, 1))
    return (d.map_mode, tuple(d.window_org), tuple(d.window_ext), tuple(d.viewport_org), tuple(d.viewport_ext))


def from_device(transform, x, y):
    """A device point in logical units, rounded as DPtoLP rounds. When a logical unit is smaller than a device
    unit this is the nearest logical point, not the only one to_device takes to (x, y)."""
    if transform is None:
        return x, y
    mode, wo, we, vo, ve = transform[:5]
    if mode == MM_TEXT:
        return x - vo[0] + wo[0], y - vo[1] + wo[1]
    return _scale(x - vo[0], we[0] or 1, ve[0] or 1) + wo[0], _scale(y - vo[1], we[1] or 1, ve[1] or 1) + wo[1]


# The 20 static colours of Windows' system palette, red, green, blue, flags: the first 10 and the last 10 of a
# 256-colour palette, and DEFAULT_PALETTE's entries (Wine's PALETTE_Init).
SYSTEM_COLOURS = [(0, 0, 0, 0), (128, 0, 0, 0), (0, 128, 0, 0), (128, 128, 0, 0), (0, 0, 128, 0), (128, 0, 128, 0),
                  (0, 128, 128, 0), (192, 192, 192, 0), (192, 220, 192, 0), (166, 202, 240, 0),
                  (255, 251, 240, 0), (160, 160, 164, 0), (128, 128, 128, 0), (255, 0, 0, 0), (0, 255, 0, 0),
                  (255, 255, 0, 0), (0, 0, 255, 0), (255, 0, 255, 0), (0, 255, 255, 0), (255, 255, 255, 0)]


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
    15: (OBJ_PAL, {"entries": SYSTEM_COLOURS}),  # DEFAULT_PALETTE
    16: (OBJ_FONT, {"height": -13, "face": b"System"}),
    17: (OBJ_FONT, {"height": -11, "face": b"MS Sans Serif"}),
    # Not one GetStockObject gives: the 1-by-1 monochrome bitmap a memory DC starts with (Wine's DEFAULT_BITMAP)
    "default bitmap": (OBJ_BITMAP, {"width": 1, "height": 1, "depth": 1}),
}




def _stock(emu, index) -> int:
    st = _state(emu)
    if index not in st["stock"]:
        kind, data = STOCK.get(index, (OBJ_BRUSH, {"style": 0, "colour": 0}))
        st["stock"][index] = _new(emu, GdiObject(kind, {k: list(v) if isinstance(v, list) else v
                                                        for k, v in data.items()}))
    return st["stock"][index]


@api("GetStockObject", 1)
def GetStockObject(emu, index):
    return _stock(emu, index)


# ----- device contexts -----------------------------------------------------


CS_OWNDC, CS_CLASSDC = 0x20, 0x40


@api("GetDC", 1)
def GetDC(emu, hwnd):
    """A window whose class has CS_OWNDC keeps one DC, with its mapping mode,
    origins and selected objects, for its whole life, as on Windows; the chart
    window relies on this to convert mouse positions. Others get a fresh DC."""
    from . import user32

    win = user32.windows(emu).get(hwnd)
    if win is not None and win.cls.style & (CS_OWNDC | CS_CLASSDC):
        owner = win.cls if win.cls.style & CS_CLASSDC else win
        hdc = getattr(owner, "own_dc", 0)
        if hdc not in _state(emu)["dcs"]:
            hdc = owner.own_dc = _new_dc(emu)
        return hdc
    return _new_dc(emu)


const("ReleaseDC", 2, 1)


@api("CreateCompatibleDC", 1)
def CreateCompatibleDC(emu, hdc):
    """A memory DC. As Windows makes one, it starts with a 1-by-1 monochrome bitmap selected, so the first
    SelectObject of a bitmap returns that bitmap, not 0 (which callers take as failure)."""
    new = _new_dc(emu)
    dc(emu, new).objects[OBJ_BITMAP] = _stock(emu, "default bitmap")
    return new


@api("CreateICA", 4)
def CreateICA(emu, driver, device, port, devmode):
    return _new_dc(emu, info_only=True)


@api("CreateICW", 4)
def CreateICW(emu, driver, device, port, devmode):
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
        w, h, depth = o.data["width"], o.data["height"], _depth(o)
        data = struct.pack("<iiiiHHI", 0, w, h, ((w * depth + 15) // 16) * 2, 1, depth, 0)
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


GM_COMPATIBLE, GM_ADVANCED = 1, 2
IDENTITY = 1.0, 0.0, 0.0, 1.0, 0.0, 0.0  # an XFORM: eM11, eM12, eM21, eM22, eDx, eDy


@api("SetGraphicsMode", 2)
def SetGraphicsMode(emu, hdc, mode):
    """The old mode. GM_ADVANCED allows a world transform, of which there is only the identity here."""
    d = dc(emu, hdc)
    if d is None or mode not in (GM_COMPATIBLE, GM_ADVANCED):
        return 0
    old, d.graphics_mode = d.graphics_mode, mode
    return old


@api("GetWorldTransform", 2)
def GetWorldTransform(emu, hdc, p_xform):
    if dc(emu, hdc) is None or not p_xform:
        return 0
    emu.write(p_xform, struct.pack("<6f", *IDENTITY))
    return 1


@api("SetWorldTransform", 2)
def SetWorldTransform(emu, hdc, p_xform):
    d = dc(emu, hdc)
    if d is None or d.graphics_mode != GM_ADVANCED:
        return 0
    if struct.unpack("<6f", emu.read(p_xform, 24)) != IDENTITY:
        raise NotImplementedError("SetWorldTransform with a transform that isn't the identity")
    return 1


@api("ModifyWorldTransform", 3)
def ModifyWorldTransform(emu, hdc, p_xform, mode):
    """MWT_IDENTITY (1) resets the transform and ignores p_xform; the other two multiply it by p_xform."""
    d = dc(emu, hdc)
    if d is None or d.graphics_mode != GM_ADVANCED or mode not in (1, 2, 3):
        return 0
    return 1 if mode == 1 else SetWorldTransform(emu, hdc, p_xform)


@api("GetMapMode", 1)
def GetMapMode(emu, hdc):
    d = dc(emu, hdc)
    return d.map_mode if d else 0


def _mapping(d: DC) -> tuple:
    return d.map_mode, d.window_org, d.window_ext, d.viewport_org, d.viewport_ext


def _lp_to_dp(d: DC, x, y):
    """LPtoDP for one point: in MM_TEXT a shift, in the other modes scaled and rounded to the nearest device unit
    (to_device), so the distance between two points does not depend on where the window origin is."""
    return to_device(_mapping(d), x, y)


def _dp_to_lp(d: DC, x, y):
    """DPtoLP for one point, rounded to the nearest logical unit (from_device)."""
    return from_device(_mapping(d), x, y)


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
    """A bitmap of the device's depth. A memory DC's device is the bitmap selected into it, so a memory DC that
    still holds its first 1-by-1 bitmap makes a monochrome one, as on Windows."""
    d = dc(emu, hdc)
    selected = obj(emu, d.objects.get(OBJ_BITMAP, 0)) if d else None
    depth = _depth(selected) if selected is not None else SCREEN_DEPTH
    return _new(emu, GdiObject(OBJ_BITMAP, {"width": _signed(w), "height": _signed(h), "depth": depth}))


@api("CreateDiscardableBitmap", 3)
def CreateDiscardableBitmap(emu, hdc, w, h):
    """On Win32 the same as CreateCompatibleBitmap (Wine's CreateDiscardableBitmap calls it): discarding was Windows
    3.x's."""
    return CreateCompatibleBitmap(emu, hdc, w, h)


CBM_INIT, DIB_RGB_COLORS, DIB_PAL_COLORS = 4, 0, 1


@api("CreateDIBitmap", 6)
def CreateDIBitmap(emu, hdc, p_header, init, bits, info, usage):
    """A device-dependent bitmap the size BITMAPINFOHEADER gives (a negative height is top-down). With CBM_INIT
    it holds the pixels of the DIB that info and bits describe."""
    width, height = struct.unpack("<ii", emu.read(p_header + 4, 8))
    data = {"width": width, "height": abs(height), "depth": SCREEN_DEPTH}
    if init & CBM_INIT and bits and info:
        header = _info_bytes(emu, info)
        data["dib"] = header + emu.read(bits, _stride(header) * abs(_header(header)[2]))
    return _new(emu, GdiObject(OBJ_BITMAP, data))


@api("GetDIBits", 7)
def GetDIBits(emu, hdc, bitmap, start, lines, bits, info, usage):
    """The bitmap's pixels as a DIB of the format the BITMAPINFOHEADER at info asks for, scan line `start` (counted
    from the bottom) and the `lines` above it, as dib_rows encodes them.

    With biBitCount 0 it only describes the bitmap: its size, depth and image size. Otherwise it writes the colour
    table, biSizeImage and, when bits isn't NULL, the rows. With DIB_RGB_COLORS a 1-bit table is black and white,
    4-bit the 16 VGA colours, and 8-bit the palette selected into hdc, padded with black: a program selects and
    realises a bitmap's palette before it asks, as Windows' documentation says to. (Wine gives its own default
    table instead.) With DIB_PAL_COLORS the table is the indices 0, 1, 2 and so on."""
    o = obj(emu, bitmap)
    if o is None or o.kind != OBJ_BITMAP or not info:
        return 0
    size, width, height, _, bpp = struct.unpack("<IiiHH", emu.read(info, 16))
    if bpp == 0:
        depth = _depth(o)
        stride = ((o.data["width"] * depth + 31) // 32) * 4
        emu.write(info + 4, struct.pack("<iiHHIII", o.data["width"], o.data["height"], 1, depth, 0,
                                        stride * o.data["height"], 0))
        return o.data["height"]
    if bpp not in (1, 4, 8, 16, 24, 32):
        return 0
    table = _colour_table(emu, hdc, bpp) if bpp <= 8 else []
    if table:
        if usage == DIB_PAL_COLORS:
            emu.write(info + size, struct.pack(f"<{len(table)}H", *range(len(table))))
        else:
            emu.write(info + size, b"".join(bytes((b, g, r, 0)) for r, g, b, _ in table))
    stride = ((abs(width) * bpp + 31) // 32) * 4
    emu.write(info + 20, struct.pack("<I", stride * abs(height)))  # biSizeImage
    emu.write(info + 32, struct.pack("<I", 0))  # biClrUsed: the whole table
    if not bits:
        return 1
    total = abs(height)
    lines = max(0, min(lines, total - start))
    image = _image(emu, o)
    # scan s is row total - 1 - s from the top; a bottom-up DIB holds its lowest scan first
    tops = [total - 1 - s for s in range(start, start + lines)]
    if height < 0:
        tops.reverse()
    rows = [image[t] if 0 <= t < len(image) else [] for t in tops]
    emu.write(bits, encode_rows(rows, abs(width), bpp, table))
    return lines


@api("SetDIBits", 7)
def SetDIBits(emu, hdc, bitmap, start, lines, bits, info, usage):
    """Set scan lines of the bitmap (`start` counted from the bottom) from a DIB's rows."""
    o = obj(emu, bitmap)
    if o is None or o.kind != OBJ_BITMAP or not bits or not info:
        return 0
    header = _info_bytes(emu, info)
    height = _header(header)[2]
    total = abs(height)
    lines = max(0, min(lines, total - start))
    rows = dib_rows(header + emu.read(bits, _stride(header) * lines), lines)
    if height > 0:
        rows.reverse()  # now from the highest scan down
        tops = [total - 1 - s for s in range(start + lines - 1, start - 1, -1)]
    else:
        tops = [total - 1 - s for s in range(start, start + lines)]
    image = _image(emu, o)
    for top, row in zip(tops, rows):
        if 0 <= top < len(image):
            image[top] = row[:o.data["width"]] + image[top][len(row):]
    if "bits" in o.data and "info" in o.data:  # a DIB section: write its memory
        section = o.data["info"]
        _, width, sheight, bpp, _, _ = _header(section)
        table = [(r, g, b, 0) for r, g, b in _dib_table(section)]
        stored = image if sheight < 0 else image[::-1]
        emu.write(o.data["bits"], encode_rows(stored, abs(width), bpp, table))
        return lines
    o.data["image"] = image
    o.data.pop("pixels", None)
    return lines


# ----- bitmap pixels -------------------------------------------------------------------------------------------------
# Nothing is drawn into a bitmap, but a bitmap keeps the pixels it was made with or given (a DIB, SetBitmapBits,
# SetDIBits), and GetDIBits and GetBitmapBits give them back in the format asked for. Pixels are kept as rows of
# (red, green, blue) from the top (data["image"]), worked out when first needed.

SCREEN_DEPTH = DEVICE_CAPS[12]  # BITSPIXEL
VGA_COLOURS = [(0, 0, 0, 0), (128, 0, 0, 0), (0, 128, 0, 0), (128, 128, 0, 0), (0, 0, 128, 0), (128, 0, 128, 0),
               (0, 128, 128, 0), (128, 128, 128, 0), (192, 192, 192, 0), (255, 0, 0, 0), (0, 255, 0, 0),
               (255, 255, 0, 0), (0, 0, 255, 0), (255, 0, 255, 0), (0, 255, 255, 0), (255, 255, 255, 0)]


def _depth(o: GdiObject) -> int:
    """A bitmap's bits per pixel as GetObject gives them. A bitmap made from a DIB (a bitmap resource) is the
    screen's depth, or monochrome from a 1-bit DIB, as LoadBitmap makes it."""
    if "depth" in o.data:
        return o.data["depth"]
    if "dib" in o.data:
        return 1 if o.data.get("bpp") == 1 else SCREEN_DEPTH
    return o.data.get("bpp", SCREEN_DEPTH)


def _header(dib: bytes) -> tuple:
    """(header size, width, height, bits per pixel, compression, colours in the table) of a packed DIB."""
    size = struct.unpack_from("<I", dib, 0)[0]
    if size == 12:  # BITMAPCOREHEADER
        width, height, _, bpp = struct.unpack_from("<HHHH", dib, 4)
        return size, width, height, bpp, 0, 1 << bpp if bpp <= 8 else 0
    width, height, _, bpp, compression = struct.unpack_from("<iiHHI", dib, 4)
    used = struct.unpack_from("<I", dib, 32)[0] if len(dib) >= 36 else 0
    colours = used or (1 << bpp if bpp <= 8 else 0)
    if compression == 3:  # BI_BITFIELDS: three masks
        colours = 3
    return size, width, height, bpp, compression, colours


def _stride(dib: bytes) -> int:
    _, width, _, bpp, _, _ = _header(dib)
    return ((abs(width) * bpp + 31) // 32) * 4


def _info_bytes(emu, info) -> bytes:
    """A BITMAPINFO's header and colour table, read from memory."""
    size = struct.unpack("<I", emu.read(info, 4))[0]
    head = emu.read(info, size)
    colours = _header(head)[5]
    return head + emu.read(info + size, colours * (3 if size == 12 else 4))


def dib_rows(dib: bytes, count: Optional[int] = None) -> list:
    """The pixels of a packed DIB as rows of (red, green, blue), in the order they are stored (the bottom row first
    unless the height is negative). count limits the rows read. Compressed DIBs (RLE) give no rows."""
    size, width, height, bpp, compression, colours = _header(dib)
    if compression not in (0, 3) or bpp not in (1, 4, 8, 16, 24, 32):
        return []
    table = _dib_table(dib)
    entry = 3 if size == 12 else 4
    stride = ((abs(width) * bpp + 31) // 32) * 4
    at = size + entry * colours if compression == 0 else size + 12
    rows = []
    for y in range(abs(height) if count is None else count):
        line = dib[at + y * stride:at + (y + 1) * stride]
        if len(line) < stride:
            break
        rows.append(_decode(line, abs(width), bpp, table))
    return rows


def _dib_table(dib: bytes) -> list:
    """A packed DIB's colour table as (red, green, blue)."""
    size, _, _, _, compression, colours = _header(dib)
    entry = 3 if size == 12 else 4
    return [(dib[size + entry * i + 2], dib[size + entry * i + 1], dib[size + entry * i])
            for i in range(colours if compression == 0 else 0)]


def _decode(line: bytes, width: int, bpp: int, table: list) -> list:
    if bpp == 24:
        return [(line[3 * x + 2], line[3 * x + 1], line[3 * x]) for x in range(width)]
    if bpp == 32:
        return [(line[4 * x + 2], line[4 * x + 1], line[4 * x]) for x in range(width)]
    if bpp == 16:  # 5-5-5
        out = []
        for x in range(width):
            v = line[2 * x] | line[2 * x + 1] << 8
            out.append((((v >> 10) & 31) * 255 // 31, ((v >> 5) & 31) * 255 // 31, (v & 31) * 255 // 31))
        return out
    per = 8 // bpp
    out = []
    for x in range(width):
        index = (line[x // per] >> (8 - bpp * (x % per + 1))) & ((1 << bpp) - 1)
        out.append(table[index] if index < len(table) else (0, 0, 0))
    return out


def encode_rows(rows: list, width: int, bpp: int, table: list) -> bytes:
    """Rows of (red, green, blue) as DIB rows of bpp bits, each padded to 4 bytes. With 8 bits or fewer, a pixel
    is the nearest colour of table (red, green, blue, flags). A row with too few pixels is filled with black."""
    stride = ((width * bpp + 31) // 32) * 4
    nearest = {}

    def index(c):
        if c not in nearest:
            nearest[c] = min(range(len(table)), key=lambda k: sum((a - b) ** 2 for a, b in zip(table[k][:3], c)))
        return nearest[c]

    out = bytearray()
    for row in rows:
        row = list(row[:width]) + [(0, 0, 0)] * (width - len(row))
        line = bytearray(stride)
        if bpp == 24:
            for x, (r, g, b) in enumerate(row):
                line[3 * x:3 * x + 3] = bytes((b, g, r))
        elif bpp == 32:
            for x, (r, g, b) in enumerate(row):
                line[4 * x:4 * x + 3] = bytes((b, g, r))
        elif bpp == 16:
            for x, (r, g, b) in enumerate(row):
                struct.pack_into("<H", line, 2 * x, (r >> 3) << 10 | (g >> 3) << 5 | b >> 3)
        else:
            per = 8 // bpp
            for x, c in enumerate(row):
                line[x // per] |= index(c) << (8 - bpp * (x % per + 1))
        out += line
    return bytes(out)


def _ddb_table(depth: int) -> list:
    """The colours a device-dependent bitmap's pixel values stand for: black and white, the VGA colours, or the
    system palette's static colours (at 0 to 9 and 246 to 255)."""
    if depth == 1:
        return [(0, 0, 0), (255, 255, 255)]
    if depth == 4:
        return [c[:3] for c in VGA_COLOURS]
    if depth == 8:
        return [c[:3] for c in SYSTEM_COLOURS[:10]] + [(0, 0, 0)] * 236 + [c[:3] for c in SYSTEM_COLOURS[10:]]
    return []


def _image(emu, o: GdiObject) -> list:
    """A bitmap's pixels: rows of (red, green, blue) from the top. A bitmap with none given is black."""
    data = o.data
    width, height = data["width"], data["height"]
    if "image" in data:
        return data["image"]
    rows = []
    if "dib" in data:
        rows = dib_rows(data["dib"])
        if _header(data["dib"])[2] > 0:
            rows.reverse()
    elif "pixels" in data:
        depth = _depth(o)
        stride = ((width * depth + 15) // 16) * 2  # a DDB's rows are padded to 2 bytes, top first
        rows = [_decode(data["pixels"][y * stride:(y + 1) * stride].ljust(stride, b"\0"), width, depth,
                        _ddb_table(depth)) for y in range(height)]
    elif "bits" in data and "info" in data:  # a DIB section: its memory, read now
        header = data["info"]
        rows = dib_rows(header + emu.read(data["bits"], _stride(header) * height))
        if _header(header)[2] > 0:
            rows.reverse()
        rows = [r + [(0, 0, 0)] * (width - len(r)) for r in rows[:height]]
        return rows + [[(0, 0, 0)] * width for _ in range(height - len(rows))]
    rows = [r + [(0, 0, 0)] * (width - len(r)) for r in rows[:height]]
    rows += [[(0, 0, 0)] * width for _ in range(height - len(rows))]
    data["image"] = rows
    return rows


def _colour_table(emu, hdc, bpp: int) -> list:
    if bpp == 1:
        return [(0, 0, 0, 0), (255, 255, 255, 0)]
    if bpp == 4:
        return list(VGA_COLOURS)
    d = dc(emu, hdc)
    palette = obj(emu, d.objects.get(OBJ_PAL, 0)) if d else None
    entries = list(palette.data["entries"])[:256] if palette is not None else list(SYSTEM_COLOURS)
    return entries + [(0, 0, 0, 0)] * (256 - len(entries))


def device_bitmap(emu, dib: bytes, depth: int = SCREEN_DEPTH) -> int:
    """A device-dependent bitmap of `depth` bits holding a packed DIB's pixels, as a program that put CF_BITMAP
    on the clipboard would have made it."""
    _, width, height, _, _, _ = _header(dib)
    return _new(emu, GdiObject(OBJ_BITMAP, {"width": abs(width), "height": abs(height), "depth": depth,
                                            "dib": bytes(dib)}))


def new_palette(emu, entries) -> int:
    """A logical palette, as CreatePalette makes one: entries of (red, green, blue, flags)."""
    return _new(emu, GdiObject(OBJ_PAL, {"entries": [tuple(e) for e in entries]}))


def new_metafile(emu, bits: bytes) -> int:
    """A metafile holding a standard WMF's bytes, as SetMetaFileBitsEx makes one. GetMetaFileBitsEx and
    CopyMetaFileA give the bytes back unchanged."""
    return _new(emu, GdiObject(OBJ_METAFILE, {"bits": bytes(bits), "records": []}))


# ----- fonts ---------------------------------------------------------------


@api("CreateFontA", 14)
def CreateFontA(emu, h, w, esc, orient, weight, italic, underline, strike, charset, out, clip, quality, pitch, face):
    data = {"height": _signed(h), "weight": weight, "italic": italic, "underline": underline,
            "face": emu.cstr(face) if face else b""}
    return _new(emu, GdiObject(OBJ_FONT, data))


def new_font(emu, height: int, face: bytes, weight: int = 400) -> int:
    """A font object, as CreateFontA makes one."""
    return _new(emu, GdiObject(OBJ_FONT, {"height": height, "weight": weight, "italic": 0, "underline": 0, "face": face}))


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
    return o.data if o else {"height": -13, "face": b"System"}


def _face_metrics(font: dict):
    return _sized_face(font.get("face", b""), font.get("weight", 400) >= 600, bool(font.get("italic")),
                       font.get("height", 0))


@lru_cache(maxsize=1024)
def _sized_face(name: bytes, bold: bool, italic: bool, height: int):
    from . import fonts

    f = fonts.face(name.decode("cp1252", "replace"), bold, italic)
    return f, fonts.metrics(f, height)


@api("GetTextMetricsA", 2)
def GetTextMetricsA(emu, hdc, p):
    font = _font(emu, hdc)
    f, m = _face_metrics(font)
    pitch = (0 if f.fixed else 1) | 0x04 | (0x30 if f.fixed else 0x20)  # TMPF_VARIABLE_PITCH, TMPF_TRUETYPE, family
    data = struct.pack("<11i", m.height, m.ascent, m.descent, m.internal_leading, m.external_leading,
                       m.ave_width, m.max_width, font.get("weight", 400) or 400, 0, LOGPIXELS, LOGPIXELS)
    data += bytes([0x20, 0xFF, 0x1F, 0x20, 1 if font.get("italic") else 0, 1 if font.get("underline") else 0,
                   0, pitch, 2 if f.family == "Wingdings" else 0]) + bytes(3)
    emu.write(p, data)
    return 1


@api("GetOutlineTextMetricsA", 3)
def GetOutlineTextMetricsA(emu, hdc, size, p):
    """OUTLINETEXTMETRICA for the selected font: its TEXTMETRIC (GetTextMetricsA), then the face's outline values
    (fonts.outline) scaled to the em size, then the family, face, style and full names, which the structure points
    to by offsets from its start. With no buffer, the size needed; otherwise as much as fits, and non-zero."""
    from . import fonts

    font = _font(emu, hdc)
    f, m = _face_metrics(font)
    o = fonts.outline(font.get("face", b"").decode("cp1252", "replace"), font.get("weight", 400) >= 600,
                      bool(font.get("italic")))
    scale = m.em / f.units_per_em

    def sc(v):
        return round(v * scale)

    tm = emu.alloc(56)
    GetTextMetricsA(emu, hdc, tm)
    fixed_size = 212
    strings, offsets = b"", []
    for text in o["names"]:
        offsets.append(fixed_size + len(strings))
        strings += text.encode("cp1252", "replace") + b"\0"
    data = struct.pack("<I", fixed_size + len(strings)) + emu.read(tm, 56) + bytes(1) + bytes(10) + bytes(1)
    left, top, right, bottom = o["box"]
    data += struct.pack("<IIiiiIiiIII4iiiII8iIiii4I",
                        o["selection"], o["type"], o["slope_rise"], o["slope_run"], o["italic_angle"], f.units_per_em,
                        sc(o["ascent"]), sc(o["descent"]), sc(o["line_gap"]), sc(o["cap_height"]), sc(o["x_height"]),
                        sc(left), sc(top), sc(right), sc(bottom),
                        sc(o["mac_ascent"]), sc(o["mac_descent"]), sc(o["mac_line_gap"]), o["min_ppem"],
                        sc(o["subscript"][0]), sc(o["subscript"][1]), sc(o["subscript"][2]), sc(o["subscript"][3]),
                        sc(o["superscript"][0]), sc(o["superscript"][1]), sc(o["superscript"][2]),
                        sc(o["superscript"][3]),
                        sc(o["strikeout"][0]), sc(o["strikeout"][1]), sc(o["underscore"][0]), sc(o["underscore"][1]),
                        *offsets)
    assert len(data) == fixed_size
    data += strings
    if not p:
        return len(data)
    emu.write(p, data[:size])
    return 1


@api("GetTextExtentPointA", 4)
def GetTextExtentPointA(emu, hdc, text, n, p):
    from . import fonts

    f, m = _face_metrics(_font(emu, hdc))
    d = dc(emu, hdc)
    width = fonts.text_width(f, m, emu.read(text, n) if n else b"", d.char_extra if d else 0)
    emu.write(p, struct.pack("<2i", width, m.height))
    return 1


@api("GetTextExtentExPointA", 7)
def GetTextExtentExPointA(emu, hdc, text, n, max_extent, p_fit, p_dx, p_size):
    """The text's size, as GetTextExtentPointA, and how many characters fit in max_extent (p_fit) and the width
    of each leading run of characters (p_dx), when asked for."""
    from . import fonts

    f, m = _face_metrics(_font(emu, hdc))
    d = dc(emu, hdc)
    data = emu.read(text, n) if n else b""
    widths = [fonts.text_width(f, m, data[:i + 1], d.char_extra if d else 0) for i in range(len(data))]
    if p_fit:
        emu.put_u32(p_fit, sum(1 for w in widths if w <= max_extent))
    if p_dx:
        for i, w in enumerate(widths):
            emu.put_u32(p_dx + 4 * i, w)
    emu.write(p_size, struct.pack("<2i", widths[-1] if widths else 0, m.height))
    return 1


@api("GetCharWidthA", 4)
def GetCharWidthA(emu, hdc, first, last, p):
    from . import fonts

    f, m = _face_metrics(_font(emu, hdc))
    count = last - first + 1
    emu.write(p, struct.pack(f"<{count}i", *(fonts.char_width(f, m, c) for c in range(first, last + 1))))
    return 1


@api("GetCharWidthW", 4)
def GetCharWidthW(emu, hdc, first, last, p):
    """GetCharWidthA for Unicode characters: each is measured as its Windows-1252 byte, and one that has none as
    the font's default character."""
    from . import fonts

    f, m = _face_metrics(_font(emu, hdc))

    def byte(c):
        try:
            return chr(c).encode("cp1252")[0]
        except (UnicodeEncodeError, ValueError):
            return 0x1F
    count = last - first + 1
    emu.write(p, struct.pack(f"<{count}i", *(fonts.char_width(f, m, byte(c)) for c in range(first, last + 1))))
    return 1


HANDLERS["GetCharWidth32W"] = HANDLERS["GetCharWidthW"]


def _enum_structs(emu, name: str, charset: Optional[Tuple[int, str]] = None):
    """(ENUMLOGFONTEXA, NEWTEXTMETRICEXA) addresses for a family, as Windows passes them: in one of the character
    sets it covers, (lfCharSet, script name), or by default the first (Western, or Symbol for Wingdings)."""
    from . import fonts

    f = fonts.face(name)
    m = fonts.metrics(f, -16)
    code, script = charset or fonts.charsets(name)[0]
    face = name.encode("cp1252")[:31]
    logfont = struct.pack("<5i8B", -16, 0, 0, 0, 400, 0, 0, 0, code, 3, 2, 1,
                          (0x31 if f.fixed else 0x22)) + face + bytes(32 - len(face))
    full = face + bytes(64 - len(face))
    elf = emu.alloc_bytes(logfont + full + b"Regular".ljust(32, b"\0") + script.encode().ljust(32, b"\0"))
    tm = struct.pack("<11i", m.height, m.ascent, m.descent, m.internal_leading, 0, m.ave_width, m.max_width, 400,
                     0, LOGPIXELS, LOGPIXELS) + bytes([0x20, 0xFF, 0x1F, 0x20, 0, 0, 0, 0x26, code]) + bytes(3)
    ntm = emu.alloc_bytes(tm + struct.pack("<IIII", 0x40, 2048, 1, 1) + bytes(24))  # NTM_REGULAR, em 2048
    return elf, ntm


DEFAULT_CHARSET = 1


def _enumerate(emu, proc, lparam, wanted: Optional[str], charset: Optional[int] = None, wide: bool = False) -> int:
    """Call proc for each family, or the one named. Without charset (EnumFonts, EnumFontFamilies) a family comes
    once; with one (EnumFontFamiliesEx), once in each character set it covers for DEFAULT_CHARSET, and otherwise
    once in that character set if it covers it. With `wide`, the structures are the W functions'."""
    from . import fonts

    result = 1
    for name in fonts.families():
        if wanted and name.upper() != wanted.upper():
            continue
        if charset is None:
            sets = [None]
        else:
            sets = [c for c in fonts.charsets(name) if charset == DEFAULT_CHARSET or c[0] == charset]
        for c in sets:
            elf, ntm = (_enum_structs_w if wide else _enum_structs)(emu, name, c)
            result = emu.call(proc, elf, ntm, 4, lparam)  # TRUETYPE_FONTTYPE
            if result == 0:
                return result
    return result


def _enum_structs_w(emu, name: str, charset: Optional[Tuple[int, str]] = None):
    """ENUMLOGFONTEXW and NEWTEXTMETRICEXW for a family: _enum_structs' values with the names in UTF-16 and the
    TEXTMETRIC's four characters (first, last, default, break) as WCHARs."""
    elf_a, ntm_a = _enum_structs(emu, name, charset)
    a = emu.read(elf_a, 28 + 32 + 64 + 32)
    wide = lambda raw, n: raw.split(b"\0")[0].decode("cp1252").encode("utf-16-le")[:2 * (n - 1)].ljust(2 * n, b"\0")
    elf = emu.alloc_bytes(a[:28] + wide(a[28:60], 32) + wide(a[60:124], 64) + wide(a[124:156], 32))
    t = emu.read(ntm_a, 56 + 16 + 24)  # with NEWTEXTMETRICEX's FONTSIGNATURE
    first, last, default, brk = t[44:48]
    ntm = emu.alloc_bytes(t[:44] + struct.pack("<4H", first, 0xFFFF if last == 0xFF else last, default, brk) +
                          t[48:53] + bytes(3) + t[56:])
    return elf, ntm


@api("EnumFontFamiliesW", 4)
def EnumFontFamiliesW(emu, hdc, face, proc, lparam):
    """EnumFontFamiliesA with wide structures and face name."""
    from .winapi import lstrlenW

    wanted = emu.read(face, 2 * lstrlenW(emu, face)).decode("utf-16-le") if face else ""
    return _enumerate(emu, proc, lparam, wanted or None, wide=True)


@api("EnumFontFamiliesExA", 5)
def EnumFontFamiliesExA(emu, hdc, p_logfont, proc, lparam, flags):
    wanted = emu.cstr(p_logfont + 28).decode("cp1252") if p_logfont else ""
    charset = emu.read(p_logfont + 23, 1)[0] if p_logfont else DEFAULT_CHARSET
    return _enumerate(emu, proc, lparam, wanted or None, charset)


@api("EnumFontFamiliesExW", 5)
def EnumFontFamiliesExW(emu, hdc, p_logfont, proc, lparam, flags):
    """EnumFontFamiliesExA with wide structures: LOGFONTW has LOGFONTA's fields, then the face name in UTF-16."""
    from .winapi import lstrlenW

    face = p_logfont + 28
    wanted = emu.read(face, 2 * lstrlenW(emu, face)).decode("utf-16-le") if p_logfont else ""
    charset = emu.read(p_logfont + 23, 1)[0] if p_logfont else DEFAULT_CHARSET
    return _enumerate(emu, proc, lparam, wanted or None, charset, wide=True)


@api("EnumFontsA", 4)
def EnumFontsA(emu, hdc, face, proc, lparam):
    wanted = emu.cstr(face).decode("cp1252") if face else ""
    return _enumerate(emu, proc, lparam, wanted or None)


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
    old = d.objects.get(OBJ_PAL, _stock(emu, 15))  # DEFAULT_PALETTE, which every DC starts with
    d.objects[OBJ_PAL] = pal
    return old


const("RealizePalette", 1, 0)


# ----- regions and clipping ------------------------------------------------
# A region's pixels are kept as rectangles (windowsharness.regions); data["rect"] is their bounding box.


def _region(emu, rects) -> int:
    from . import regions

    rects = regions.normalise(rects)
    return _new(emu, GdiObject(OBJ_REGION, {"rects": rects, "rect": list(regions.box(rects))}))


def region_rects(emu, rgn) -> Optional[list]:
    o = obj(emu, rgn)
    if o is None or o.kind != OBJ_REGION:
        return None
    if "rects" not in o.data:
        l, t, r, b = o.data["rect"]
        o.data["rects"] = [(l, t, r, b)] if l < r and t < b else []
    return o.data["rects"]


def _set_region(emu, rgn, rects) -> int:
    from . import regions

    o = obj(emu, rgn)
    rects = regions.normalise(rects)
    o.data["rects"], o.data["rect"] = rects, list(regions.box(rects))
    return regions.complexity(rects)


@api("ExtCreateRegion", 3)
def ExtCreateRegion(emu, p_transform, size, p_data):
    """A region of the RGNDATA's rectangles (RGNDATAHEADER: dwSize, iType, nCount, nRgnSize, rcBound), each put
    through the XFORM if one is given (Microsoft's ExtCreateRegion)."""
    header, kind, count = struct.unpack("<3I", emu.read(p_data, 12))
    if header < 32 or kind != 1 or size < header + 16 * count:  # RDH_RECTANGLES
        emu.last_error = 87
        return 0
    numbers = struct.unpack(f"<{4 * count}i", emu.read(p_data + header, 16 * count))
    rects = [numbers[i:i + 4] for i in range(0, len(numbers), 4)]
    if p_transform:
        m11, m12, m21, m22, dx, dy = struct.unpack("<6f", emu.read(p_transform, 24))
        if m12 or m21:
            raise NotImplementedError("ExtCreateRegion with a rotation")
        rects = [(round(l * m11 + dx), round(t * m22 + dy), round(r * m11 + dx), round(b * m22 + dy))
                 for l, t, r, b in rects]
    return _region(emu, rects)


@api("CreateRectRgn", 4)
def CreateRectRgn(emu, l, t, r, b):
    l, t, r, b = (_signed(v) for v in (l, t, r, b))
    return _region(emu, [(min(l, r), min(t, b), max(l, r), max(t, b))])


@api("CreateRectRgnIndirect", 1)
def CreateRectRgnIndirect(emu, p):
    return CreateRectRgn(emu, *struct.unpack("<4I", emu.read(p, 16)))


@api("CreateRoundRectRgn", 6)
def CreateRoundRectRgn(emu, l, t, r, b, w, h):
    from . import regions

    return _region(emu, regions.round_rect(*(_signed(v) for v in (l, t, r, b, w, h))))


@api("CreateEllipticRgn", 4)
def CreateEllipticRgn(emu, l, t, r, b):
    from . import regions

    return _region(emu, regions.ellipse(*(_signed(v) for v in (l, t, r, b))))


@api("CreateEllipticRgnIndirect", 1)
def CreateEllipticRgnIndirect(emu, p):
    return CreateEllipticRgn(emu, *struct.unpack("<4I", emu.read(p, 16)))


@api("CreatePolygonRgn", 3)
def CreatePolygonRgn(emu, p, n, mode):
    from . import regions

    pts = list(_points(emu, p, n))
    handle = _region(emu, regions.polygon(pts, mode))
    obj(emu, handle).data["points"] = tuple(v for pt in pts for v in pt)
    return handle


@api("CreatePolyPolygonRgn", 4)
def CreatePolyPolygonRgn(emu, p, p_counts, n, mode):
    from . import regions

    rects, at = [], p
    for k in range(n):
        count = emu.u32(p_counts + 4 * k)
        piece = regions.polygon(list(_points(emu, at, count)), mode)
        rects = regions.combine(rects, piece, regions.RGN_XOR if mode == regions.ALTERNATE else regions.RGN_OR)
        at += 8 * count
    return _region(emu, rects)


@api("SetRectRgn", 5)
def SetRectRgn(emu, rgn, l, t, r, b):
    if region_rects(emu, rgn) is None:
        return 0
    l, t, r, b = (_signed(v) for v in (l, t, r, b))
    _set_region(emu, rgn, [(min(l, r), min(t, b), max(l, r), max(t, b))])
    return 1


@api("CombineRgn", 4)
def CombineRgn(emu, dst, a, b, mode):
    from . import regions

    ra, rb = region_rects(emu, a), region_rects(emu, b) if mode != regions.RGN_COPY else []
    if region_rects(emu, dst) is None or ra is None or rb is None:
        return 0  # ERROR
    return _set_region(emu, dst, regions.combine(ra, rb, mode))


@api("EqualRgn", 2)
def EqualRgn(emu, a, b):
    ra, rb = region_rects(emu, a), region_rects(emu, b)
    if ra is None or rb is None:
        return 0xFFFFFFFF
    return 1 if ra == rb else 0


@api("GetRgnBox", 2)
def GetRgnBox(emu, rgn, p):
    from . import regions

    rects = region_rects(emu, rgn)
    if rects is None:
        return 0
    emu.write(p, struct.pack("<4i", *regions.box(rects)))
    return regions.complexity(rects)


@api("PtInRegion", 3)
def PtInRegion(emu, rgn, x, y):
    from . import regions

    rects = region_rects(emu, rgn) or []
    return 1 if regions.contains(rects, _signed(x), _signed(y)) else 0


@api("RectInRegion", 2)
def RectInRegion(emu, rgn, p):
    from . import regions

    rects = region_rects(emu, rgn) or []
    l, t, r, b = struct.unpack("<4i", emu.read(p, 16))
    return 1 if regions.overlaps(rects, (min(l, r), min(t, b), max(l, r), max(t, b))) else 0


@api("OffsetRgn", 3)
def OffsetRgn(emu, rgn, dx, dy):
    from . import regions

    rects = region_rects(emu, rgn)
    if rects is None:
        return 0
    return _set_region(emu, rgn, regions.offset(rects, _signed(dx), _signed(dy)))


@api("GetRegionData", 3)
def GetRegionData(emu, rgn, size, p):
    """RGNDATA: a 32-byte header (dwSize, iType RDH_RECTANGLES, nCount, nRgnSize, rcBound) and the rectangles."""
    from . import regions

    rects = region_rects(emu, rgn)
    if rects is None:
        return 0
    data = struct.pack("<4I4i", 32, 1, len(rects), 16 * len(rects), *regions.box(rects))
    data += b"".join(struct.pack("<4i", *r) for r in rects)
    if p and size >= len(data):
        emu.write(p, data)
    return len(data)


@api("PaintRgn", 2)
def PaintRgn(emu, hdc, rgn):
    o = obj(emu, rgn)
    return _log(emu, "PaintRgn", hdc, *(o.data["rect"] if o else ()))


@api("FillRgn", 3)
def FillRgn(emu, hdc, rgn, brush):
    b = obj(emu, brush)
    return _log(emu, "FillRgn", hdc, tuple(region_rects(emu, rgn) or ()), b.data if b else None)


@api("FrameRgn", 5)
def FrameRgn(emu, hdc, rgn, brush, w, h):
    b = obj(emu, brush)
    return _log(emu, "FrameRgn", hdc, tuple(region_rects(emu, rgn) or ()), b.data if b else None, (w, h))


@api("InvertRgn", 2)
def InvertRgn(emu, hdc, rgn):
    o = obj(emu, rgn)
    return _log(emu, "InvertRgn", hdc, *(o.data["rect"] if o else ()))


@api("SelectClipRgn", 2)
def SelectClipRgn(emu, hdc, rgn):
    return ExtSelectClipRgn(emu, hdc, rgn, 5)


@api("ExtSelectClipRgn", 3)
def ExtSelectClipRgn(emu, hdc, rgn, mode):
    """The clip region is kept in device units; its bounding box is the DC's clip rectangle."""
    from . import regions

    d = dc(emu, hdc)
    if d is None:
        return 0
    rects = region_rects(emu, rgn) if rgn else None
    if rects is None and mode != regions.RGN_COPY:
        return 0
    current = getattr(d, "clip_rects", None)
    if mode == regions.RGN_COPY:
        new = list(rects) if rects is not None else None
    else:
        base = current if current is not None else [(-0x8000000, -0x8000000, 0x8000000, 0x8000000)]
        new = regions.combine(base, rects, mode)
    d.clip_rects = new
    d.clip = list(regions.box(new)) if new is not None else None
    return regions.complexity(new) if new is not None else regions.SIMPLEREGION


@api("GetClipRgn", 2)
def GetClipRgn(emu, hdc, rgn):
    d = dc(emu, hdc)
    if d is None or region_rects(emu, rgn) is None:
        return 0xFFFFFFFF
    rects = getattr(d, "clip_rects", None)
    if rects is None and d.clip is None:
        return 0
    _set_region(emu, rgn, rects if rects is not None else [tuple(d.clip)])
    return 1


@api("OffsetClipRgn", 3)
def OffsetClipRgn(emu, hdc, dx, dy):
    from . import regions

    d = dc(emu, hdc)
    if d is None:
        return 0
    if d.clip is None:
        return regions.SIMPLEREGION
    rects = getattr(d, "clip_rects", None) or [tuple(d.clip)]
    d.clip_rects = regions.offset(rects, _signed(dx), _signed(dy))
    d.clip = list(regions.box(d.clip_rects))
    return regions.complexity(d.clip_rects)


const("SetMetaRgn", 1, 2)


@api("IntersectClipRect", 5)
def IntersectClipRect(emu, hdc, l, t, r, b):
    """Narrow the clip rectangle, taking the rectangle in the DC's logical units now. Returns NULLREGION (1)
    when nothing is left, else SIMPLEREGION (2)."""
    d = dc(emu, hdc)
    if d is None:
        return 0
    space = _clip_space(d)
    (dl, dt), (dr, db) = to_device(space, _signed(l), _signed(t)), to_device(space, _signed(r), _signed(b))
    rect = [min(dl, dr), min(dt, db), max(dl, dr), max(dt, db)]
    if d.clip is not None:
        cl, ct, cr, cb = d.clip
        rect = [max(rect[0], cl), max(rect[1], ct), min(rect[2], cr), min(rect[3], cb)]
    d.clip = rect
    if getattr(d, "clip_rects", None) is not None:
        from . import regions

        d.clip_rects = regions.combine(d.clip_rects, [tuple(rect)], regions.RGN_AND)
    return 1 if rect[0] >= rect[2] or rect[1] >= rect[3] else 2


@api("ExcludeClipRect", 5)
def ExcludeClipRect(emu, hdc, l, t, r, b):
    """Take the rectangle (logical units) out of the clip region."""
    from . import regions

    d = dc(emu, hdc)
    if d is None:
        return 0
    space = _clip_space(d)
    (dl, dt), (dr, db) = to_device(space, _signed(l), _signed(t)), to_device(space, _signed(r), _signed(b))
    rect = (min(dl, dr), min(dt, db), max(dl, dr), max(dt, db))
    base = getattr(d, "clip_rects", None)
    if base is None:
        base = [tuple(d.clip)] if d.clip is not None else [(-0x8000000, -0x8000000, 0x8000000, 0x8000000)]
    d.clip_rects = regions.combine(base, [rect], regions.RGN_DIFF)
    d.clip = list(regions.box(d.clip_rects))
    return regions.complexity(d.clip_rects)


# ----- metafiles -----------------------------------------------------------


@api("CreateMetaFileA", 1)
def CreateMetaFileA(emu, name):
    handle = _new_dc(emu, metafile=True)
    dc(emu, handle).wmf_start = len(emu.gdi_log)
    return handle


@api("CloseMetaFile", 1)
def CloseMetaFile(emu, hdc):
    d = _state(emu)["dcs"].pop(hdc, None)
    start = getattr(d, "wmf_start", len(emu.gdi_log))
    records = [e for e in emu.gdi_log[start:] if e[1] == hdc]
    return _new(emu, GdiObject(OBJ_METAFILE, {"records": records}))


@api("CopyMetaFileA", 2)
def CopyMetaFileA(emu, mf, name):
    o = obj(emu, mf)
    return _new(emu, GdiObject(OBJ_METAFILE, dict(o.data) if o else {}))


const("DeleteMetaFile", 1, 1)

META_EOF, META_TEXTOUT = 0x0000, 0x0521
MEMORYMETAFILE, METAVERSION300 = 0x0001, 0x0300


def wmf_bytes(emu, records) -> bytes:
    """A standard WMF metafile (MS-WMF 2.3.2.2 META_HEADER, the records, 2.3.2.1 META_EOF) for the drawing
    calls a metafile DC recorded. Text becomes META_TEXTOUT (2.3.3.20); a call with no record written here is
    left out and logged as an event."""
    body = []
    for name, _, args, _ in records:
        if name == "Text":
            (x, y), text = args[0], args[1]
            padded = text + b"\0" * (len(text) & 1)
            body.append(struct.pack("<IHh", 6 + len(padded) // 2, META_TEXTOUT, len(text)) + padded +
                        struct.pack("<hh", y, x))
        else:
            emu.events.append(("metafile record not written", name))
    body.append(struct.pack("<IH", 3, META_EOF))
    words = 9 + sum(len(r) for r in body) // 2
    largest = max(len(r) // 2 for r in body)
    header = struct.pack("<HHHHHHIH", MEMORYMETAFILE, 9, METAVERSION300, words & 0xFFFF, words >> 16, 0, largest, 0)
    return header + b"".join(body)


@api("GetMetaFileBitsEx", 3)
def GetMetaFileBitsEx(emu, mf, size, buf):
    """The metafile's bytes: the size needed when buf is NULL, else the bytes copied (0 if size is short)."""
    o = obj(emu, mf)
    if o is None:
        return 0
    bits = o.data.get("bits") or wmf_bytes(emu, o.data.get("records", []))
    if not buf:
        return len(bits)
    if size < len(bits):
        return 0
    emu.write(buf, bits)
    return len(bits)


@api("SetMetaFileBitsEx", 2)
def SetMetaFileBitsEx(emu, size, data):
    return _new(emu, GdiObject(OBJ_METAFILE, {"bits": bytes(emu.read(data, size)), "records": []}))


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


# ----- MSIMG32.DLL, from Windows 98 and 2000 ----------------------------------------------------------------
# Programs load it by name. Its drawing is recorded like GDI32's; AlphaBlend's and TransparentBlt's pixels aren't mixed.


def GradientFill(emu, hdc, p_vertices, vertex_count, p_mesh, mesh_count, mode):
    """Each rectangle (or triangle, GRADIENT_FILL_TRIANGLE) as its corners: x, y and the 8-bit red, green and blue."""
    if dc(emu, hdc) is None or mode not in (0, 1, 2):
        return 0
    vertices = [struct.unpack("<2i4H", emu.read(p_vertices + 16 * i, 16)) for i in range(vertex_count)]
    corners = 3 if mode == 2 else 2
    for i in range(mesh_count):
        indexes = struct.unpack(f"<{corners}I", emu.read(p_mesh + 4 * corners * i, 4 * corners))
        if max(indexes) >= vertex_count:
            return 0
        _log(emu, "GradientFill", hdc, mode, tuple(
            (x, y, (r >> 8, g >> 8, b >> 8)) for x, y, r, g, b, _alpha in (vertices[k] for k in indexes)))
    return 1


def _blend(name):
    def fn(emu, hdc, x, y, w, h, src, sx, sy, sw, sh, how):
        return _log(emu, name, hdc, tuple(_signed(v) for v in (x, y, w, h)), src, how) if dc(emu, hdc) else 0
    return fn, 11


FAKE_MODULES["MSIMG32.DLL"] = {"GradientFill": (GradientFill, 6), "AlphaBlend": _blend("AlphaBlend"),
                               "TransparentBlt": _blend("TransparentBlt")}
FAKE_MODULE_FIRST_IN["MSIMG32.DLL"] = (4, 10)


@api("StretchDIBits", 13)
def StretchDIBits(emu, hdc, x, y, w, h, sx, sy, sw, sh, bits, info, usage, rop):
    return _log(emu, "StretchDIBits", hdc, tuple(_signed(v) for v in (x, y, w, h)), rop, _bmp(emu, info, bits))


def _bmp(emu, info, bits) -> bytes:
    """The bitmap being drawn, as a .BMP file (so it can be shown as it is)."""
    try:
        size, width, height, planes, bpp, compression, image = struct.unpack("<IiiHHII", emu.read(info, 24))
        colours = struct.unpack("<I", emu.read(info + 32, 4))[0] or (1 << bpp if bpp <= 8 else 0)
        header = emu.read(info, size + 4 * colours)
        image = image or ((abs(width) * bpp + 31) // 32) * 4 * abs(height)
        pixels = emu.read(bits, image)
    except Exception:
        return b""
    offset = 14 + len(header)
    return struct.pack("<2sIHHI", b"BM", offset + len(pixels), 0, 0, offset) + header + pixels


# ----- for MFC programs ---------------------------------------------------------

HANDLERS["GetTextExtentPoint32A"] = HANDLERS["GetTextExtentPointA"]


@api("GetBkMode", 1)
def GetBkMode(emu, hdc):
    d = dc(emu, hdc)
    return d.bk_mode if d else 0


@api("GetBkColor", 1)
def GetBkColor(emu, hdc):
    d = dc(emu, hdc)
    return d.bk_colour if d else 0xFFFFFF


@api("GetTextColor", 1)
def GetTextColor(emu, hdc):
    d = dc(emu, hdc)
    return d.text_colour if d else 0


@api("GetClipBox", 2)
def GetClipBox(emu, hdc, p):
    emu.write(p, struct.pack("<4i", 0, 0, 1024, 768))
    return 2  # SIMPLEREGION


const("UnrealizeObject", 1, 1)
const("PtVisible", 3, 1)
const("RectVisible", 2, 1)


@api("CreateBitmap", 5)
def CreateBitmap(emu, w, h, planes, bits, data):
    """A bitmap of planes × bits bits per pixel, holding the rows at data (each padded to 2 bytes) if given."""
    o = {"width": _signed(w), "height": _signed(h), "depth": (planes & 0xFFFF) * (bits & 0xFFFF)}
    if data:
        o["pixels"] = emu.read(data, ((o["width"] * o["depth"] + 15) // 16) * 2 * o["height"])
    return _new(emu, GdiObject(OBJ_BITMAP, o))


# ----- object queries ------------------------------------------------------------------------------------------------


@api("GetObjectType", 1)
def GetObjectType(emu, handle):
    o = obj(emu, handle)
    if o is not None:
        return o.kind
    d = dc(emu, handle)
    if d is not None:
        return 12 if d.metafile else 10 if d.objects.get(OBJ_BITMAP) is not None and getattr(d, "memory", False) else OBJ_DC
    return 0


@api("GetCurrentObject", 2)
def GetCurrentObject(emu, hdc, kind):
    d = dc(emu, hdc)
    return d.objects.get(kind, 0) if d else 0


@api("GetObjectW", 3)
def GetObjectW(emu, handle, size, p):
    """GetObjectA, with a font's face name in UTF-16 (LOGFONTW)."""
    o = obj(emu, handle)
    if o is None or o.kind != OBJ_FONT:
        return GetObjectA(emu, handle, size, p)
    raw = o.data.get("logfont") or _logfont(o.data)
    face = raw[28:].split(b"\0")[0].decode("cp1252", "replace")
    data = raw[:28] + (face.encode("utf-16-le") + b"\0\0").ljust(64, b"\0")[:64]
    if not p:
        return len(data)
    emu.write(p, data[:size])
    return min(size, len(data))


# ----- DC state ------------------------------------------------------------------------------------------------------


def _get_attr(name, default=0):
    def fn(emu, hdc):
        d = dc(emu, hdc)
        return getattr(d, name) if d else default
    return fn


HANDLERS["GetTextAlign"] = (_get_attr("text_align", 0xFFFFFFFF), 1)
HANDLERS["GetPolyFillMode"] = (_get_attr("poly_fill"), 1)
HANDLERS["GetStretchBltMode"] = (_get_attr("stretch_mode"), 1)
HANDLERS["GetTextCharacterExtra"] = (_get_attr("char_extra", 0x80000000), 1)
HANDLERS["GetArcDirection"] = (_get_attr("arc_direction"), 1)


@api("SetArcDirection", 2)
def SetArcDirection(emu, hdc, direction):
    d = dc(emu, hdc)
    if d is None or direction not in (1, 2):
        return 0
    old, d.arc_direction = d.arc_direction, direction
    return old


@api("SetICMMode", 2)
def SetICMMode(emu, hdc, mode):
    d = dc(emu, hdc)
    if d is None:
        return 0
    if mode in (1, 2):
        d.icm_mode = mode
    return d.icm_mode


@api("SetTextJustification", 3)
def SetTextJustification(emu, hdc, extra, breaks):
    d = dc(emu, hdc)
    if d is None:
        return 0
    d.justification = [_signed(extra), breaks]
    return 1


@api("GetBrushOrgEx", 2)
def GetBrushOrgEx(emu, hdc, p):
    d = dc(emu, hdc)
    if d is None:
        return 0
    emu.write(p, struct.pack("<2i", *d.brush_org))
    return 1


@api("SetBrushOrgEx", 4)
def SetBrushOrgEx(emu, hdc, x, y, p_old):
    d = dc(emu, hdc)
    if d is None:
        return 0
    if p_old:
        emu.write(p_old, struct.pack("<2i", *d.brush_org))
    d.brush_org = [_signed(x), _signed(y)]
    return 1


@api("GetCurrentPositionEx", 2)
def GetCurrentPositionEx(emu, hdc, p):
    d = dc(emu, hdc)
    if d is None:
        return 0
    emu.write(p, struct.pack("<2i", *d.position))
    return 1


HANDLERS["GetViewportExtEx"] = (_get_pair("viewport_ext"), 2)
HANDLERS["GetWindowExtEx"] = (_get_pair("window_ext"), 2)


@api("OffsetViewportOrgEx", 4)
def OffsetViewportOrgEx(emu, hdc, dx, dy, p_old):
    d = dc(emu, hdc)
    if d is None:
        return 0
    if p_old:
        emu.write(p_old, struct.pack("<2i", *d.viewport_org))
    d.viewport_org = [d.viewport_org[0] + _signed(dx), d.viewport_org[1] + _signed(dy)]
    return 1


@api("OffsetWindowOrgEx", 4)
def OffsetWindowOrgEx(emu, hdc, dx, dy, p_old):
    d = dc(emu, hdc)
    if d is None:
        return 0
    if p_old:
        emu.write(p_old, struct.pack("<2i", *d.window_org))
    d.window_org = [d.window_org[0] + _signed(dx), d.window_org[1] + _signed(dy)]
    return 1


def _cdiv(n, d):
    """C's integer division, which truncates toward zero, as Wine's NtGdiScaleViewportExtEx divides."""
    q = abs(n) // abs(d)
    return q if (n < 0) == (d < 0) else -q


def _scale_ext(attr):
    def fn(emu, hdc, xnum, xden, ynum, yden, p_old):
        d = dc(emu, hdc)
        if d is None or not _signed(xden) or not _signed(yden):
            return 0
        old = getattr(d, attr)
        if p_old:
            emu.write(p_old, struct.pack("<2i", *old))
        if d.map_mode in (7, 8):  # MM_ISOTROPIC, MM_ANISOTROPIC: other modes have fixed extents
            setattr(d, attr, [_cdiv(old[0] * _signed(xnum), _signed(xden)), _cdiv(old[1] * _signed(ynum), _signed(yden))])
        return 1
    return fn


HANDLERS["ScaleViewportExtEx"] = (_scale_ext("viewport_ext"), 6)
HANDLERS["ScaleWindowExtEx"] = (_scale_ext("window_ext"), 6)
const("GdiFlush", 0, 1)
const("GdiComment", 3, 1)


@api("GetColorAdjustment", 2)
def GetColorAdjustment(emu, hdc, p):
    emu.write(p, struct.pack("<6H4h", 24, 0, 0, 10000, 10000, 10000, 0, 0, 0, 0) + struct.pack("<h", 0) + bytes(2))
    return 1


const("SetColorAdjustment", 2, 1)
const("CreateColorSpaceA", 1, 0x0C5A0000)
const("SetColorSpace", 2, 0x0C5A0000)
const("GetColorSpace", 1, 0x0C5A0000)
const("DeleteColorSpace", 1, 1)


# ----- text, wide ----------------------------------------------------------------------------------------------------


def _wide_text(emu, p, n) -> bytes:
    return emu.read(p, 2 * n).decode("utf-16-le", "replace").encode("cp1252", "replace") if n else b""


@api("TextOutW", 5)
def TextOutW(emu, hdc, x, y, text, n):
    return TextOutA(emu, hdc, x, y, emu.alloc_bytes(_wide_text(emu, text, n) or b"\0"), n)


@api("ExtTextOutW", 8)
def ExtTextOutW(emu, hdc, x, y, options, p_rect, text, n, p_dx):
    return ExtTextOutA(emu, hdc, x, y, options, p_rect, emu.alloc_bytes(_wide_text(emu, text, n) or b"\0"), n, p_dx)


@api("GetTextExtentPointW", 4)
def GetTextExtentPointW(emu, hdc, text, n, p):
    return GetTextExtentPointA(emu, hdc, emu.alloc_bytes(_wide_text(emu, text, n) or b"\0"), n, p)


HANDLERS["GetTextExtentPoint32W"] = HANDLERS["GetTextExtentPointW"]


@api("GetTextExtentExPointW", 7)
def GetTextExtentExPointW(emu, hdc, text, n, max_extent, p_fit, p_dx, p_size):
    return GetTextExtentExPointA(emu, hdc, emu.alloc_bytes(_wide_text(emu, text, n) or b"\0"), n, max_extent, p_fit,
                                 p_dx, p_size)


@api("GetTextMetricsW", 2)
def GetTextMetricsW(emu, hdc, p):
    """TEXTMETRICW: the A structure with its four characters (first, last, default, break) widened."""
    tmp = emu.alloc(56)
    GetTextMetricsA(emu, hdc, tmp)
    a = emu.read(tmp, 56)
    first, last, default, brk = a[44], a[45], a[46], a[47]
    emu.write(p, a[:44] + struct.pack("<4H", first, 0xFFFD if last == 0xFF else last, default, brk) + a[48:53] + bytes(3))
    return 1


@api("CreateFontIndirectW", 1)
def CreateFontIndirectW(emu, p):
    raw = emu.read(p, 92)
    face = raw[28:92].decode("utf-16-le", "replace").split("\0")[0].encode("cp1252", "replace")
    a = raw[:28] + face[:31].ljust(32, b"\0")
    return CreateFontIndirectA(emu, emu.alloc_bytes(a))


@api("GetTextFaceW", 3)
def GetTextFaceW(emu, hdc, size, p):
    """GetTextFaceA in UTF-16: the count is in characters."""
    face = (_font(emu, hdc).get("face", b"System") or b"System").decode("cp1252")
    if not p:
        return len(face) + 1
    text = face[:max(size, 1) - 1]
    emu.write(p, text.encode("utf-16-le") + b"\0\0")
    return len(text)


@api("GetTextFaceA", 3)
def GetTextFaceA(emu, hdc, size, p):
    face = _font(emu, hdc).get("face", b"System") or b"System"
    if not p:
        return len(face) + 1
    text = face[:max(size, 1) - 1]
    emu.write(p, text + b"\0")
    return len(text)


ANSI_CHARSET, SYMBOL_CHARSET = 0, 2


@api("GetTextCharsetInfo", 3)
def GetTextCharsetInfo(emu, hdc, p_sig, flags):
    f, _ = _face_metrics(_font(emu, hdc))
    charset = SYMBOL_CHARSET if f.family == "Wingdings" else ANSI_CHARSET
    if p_sig:
        emu.write(p_sig, struct.pack("<6I", 0x80000003, 0, 0, 0, 1, 0))  # FONTSIGNATURE: Latin 1
    return charset


@api("GetTextCharset", 1)
def GetTextCharset(emu, hdc):
    return GetTextCharsetInfo(emu, hdc, 0, 0)  # Microsoft documents the two calls as the same


@api("TranslateCharsetInfo", 3)
def TranslateCharsetInfo(emu, src, p_info, flags):
    """CHARSETINFO for a charset (TCI_SRCCHARSET), code page (TCI_SRCCODEPAGE) or font signature (TCI_SRCFONTSIG):
    only Western (1252) and symbol are known."""
    table = [(ANSI_CHARSET, 1252, 1), (SYMBOL_CHARSET, 42, 0x80000000)]
    key = emu.u32(src) if flags == 3 else src  # TCI_SRCFONTSIG passes a pointer to the bits
    for charset, codepage, bit in table:
        if (flags == 1 and key == charset) or (flags == 2 and key == codepage) or (flags == 3 and key & bit):
            emu.write(p_info, struct.pack("<2I6I", charset, codepage, bit, 0, 0, 0, 1 if charset == 0 else 0x80000000, 0))
            return 1
    return 0


@api("GetCharABCWidthsA", 4)
def GetCharABCWidthsA(emu, hdc, first, last, p):
    """TrueType fonts only: here each character's advance is all B, with no overhang."""
    from . import fonts

    f, m = _face_metrics(_font(emu, hdc))
    out = b"".join(struct.pack("<iIi", 0, fonts.char_width(f, m, c), 0) for c in range(first, last + 1))
    emu.write(p, out)
    return 1


@api("GetKerningPairsA", 3)
def GetKerningPairsA(emu, hdc, n, p):
    return 0  # the faces are measured without kerning


@api("GetGlyphOutlineA", 7)
def GetGlyphOutlineA(emu, hdc, ch, fmt, p_metrics, size, p_buf, p_mat):
    from . import fonts

    f, m = _face_metrics(_font(emu, hdc))
    width = fonts.char_width(f, m, ch & 0xFF)
    if p_metrics:
        emu.write(p_metrics, struct.pack("<II2ihh", max(width, 1), m.height, 0, m.ascent, width, 0))
    return 0 if fmt == 0 else 0xFFFFFFFF  # GGO_METRICS works; outlines and bitmaps aren't drawn


HANDLERS["GetGlyphOutlineW"] = HANDLERS["GetGlyphOutlineA"]


@api("EnumFontFamiliesA", 4)
def EnumFontFamiliesA(emu, hdc, face, proc, lparam):
    wanted = emu.cstr(face).decode("cp1252") if face else ""
    return _enumerate(emu, proc, lparam, wanted or None)


# ----- drawing, more -------------------------------------------------------------------------------------------------


def _path_add(d, figure) -> bool:
    if d is not None and d.in_path:
        d.path.append(figure)
        return True
    return False


@api("Ellipse", 5)
def Ellipse(emu, hdc, l, t, r, b):
    pen, brush = _pen_brush(emu, hdc)
    rect = tuple(_signed(v) for v in (l, t, r, b))
    if _path_add(dc(emu, hdc), ("ellipse", rect)):
        return 1
    return _log(emu, "Ellipse", hdc, rect, pen, brush)


def _arc_like(name):
    def fn(emu, hdc, *coords):
        pen, brush = _pen_brush(emu, hdc)
        return _log(emu, name, hdc, tuple(_signed(v) for v in coords), pen, brush)
    return fn


HANDLERS["Pie"] = (_arc_like("Pie"), 9)
HANDLERS["Chord"] = (_arc_like("Chord"), 9)


@api("PolyPolygon", 4)
def PolyPolygon(emu, hdc, p, p_counts, n):
    pen, brush = _pen_brush(emu, hdc)
    figures, at = [], p
    for k in range(n):
        count = emu.u32(p_counts + 4 * k)
        figures.append(_points(emu, at, count))
        at += 8 * count
    return _log(emu, "PolyPolygon", hdc, tuple(figures), pen, brush)


@api("PolylineTo", 3)
def PolylineTo(emu, hdc, p, n):
    d = dc(emu, hdc)
    if d is None:
        return 0
    pts = (tuple(d.position),) + _points(emu, p, n)
    d.position = list(pts[-1])
    if _path_add(d, ("lines", pts)):
        return 1
    pen, _ = _pen_brush(emu, hdc)
    return _log(emu, "Polyline", hdc, pts, pen)


@api("PolyBezier", 3)
def PolyBezier(emu, hdc, p, n):
    pen, _ = _pen_brush(emu, hdc)
    pts = _points(emu, p, n)
    if _path_add(dc(emu, hdc), ("bezier", pts)):
        return 1
    return _log(emu, "PolyBezier", hdc, pts, pen)


@api("PolyBezierTo", 3)
def PolyBezierTo(emu, hdc, p, n):
    d = dc(emu, hdc)
    if d is None:
        return 0
    pts = (tuple(d.position),) + _points(emu, p, n)
    d.position = list(pts[-1])
    if _path_add(d, ("bezier", pts)):
        return 1
    pen, _ = _pen_brush(emu, hdc)
    return _log(emu, "PolyBezier", hdc, pts, pen)


def _pixels(emu, hdc) -> dict:
    return _state(emu).setdefault("pixels", {}).setdefault(hdc, {})


@api("SetPixel", 4)
def SetPixel(emu, hdc, x, y, colour):
    _pixels(emu, hdc)[(_signed(x), _signed(y))] = colour & 0xFFFFFF
    _log(emu, "SetPixel", hdc, (_signed(x), _signed(y)), colour)
    return colour & 0xFFFFFF


HANDLERS["SetPixelV"] = ((lambda emu, hdc, x, y, c: 1 if SetPixel(emu, hdc, x, y, c) is not None else 0), 4)


@api("GetPixel", 3)
def GetPixel(emu, hdc, x, y):
    """What SetPixel put there, or the background colour: nothing else is rasterised."""
    d = dc(emu, hdc)
    if d is None:
        return 0xFFFFFFFF  # CLR_INVALID
    return _pixels(emu, hdc).get((_signed(x), _signed(y)), d.bk_colour)


@api("StretchBlt", 11)
def StretchBlt(emu, hdc, x, y, w, h, src, sx, sy, sw, sh, rop):
    return _log(emu, "StretchBlt", hdc, tuple(_signed(v) for v in (x, y, w, h)), src,
                tuple(_signed(v) for v in (sx, sy, sw, sh)), rop)


@api("SetDIBitsToDevice", 12)
def SetDIBitsToDevice(emu, hdc, x, y, w, h, sx, sy, start, lines, bits, info, usage):
    _log(emu, "SetDIBitsToDevice", hdc, tuple(_signed(v) for v in (x, y, w, h)), _bmp(emu, info, bits))
    return lines


@api("LineDDA", 6)
def LineDDA(emu, x1, y1, x2, y2, proc, lparam):
    """Calls proc(x, y, lparam) for each point of the line, as Windows' DDA steps it (the end point excluded)."""
    x1, y1, x2, y2 = (_signed(v) for v in (x1, y1, x2, y2))
    dx, dy = x2 - x1, y2 - y1
    steps = max(abs(dx), abs(dy))
    for k in range(steps):
        emu.call(proc, x1 + (dx * k + (steps // 2 if dx >= 0 else -(steps // 2))) // steps if steps else x1,
                 y1 + (dy * k + (steps // 2 if dy >= 0 else -(steps // 2))) // steps if steps else y1, lparam)
    return 1


# ----- paths ---------------------------------------------------------------------------------------------------------


@api("BeginPath", 1)
def BeginPath(emu, hdc):
    d = dc(emu, hdc)
    if d is None:
        return 0
    d.path, d.in_path = [], True
    return 1


@api("EndPath", 1)
def EndPath(emu, hdc):
    d = dc(emu, hdc)
    if d is None or not d.in_path:
        return 0
    d.in_path = False
    return 1


@api("CloseFigure", 1)
def CloseFigure(emu, hdc):
    d = dc(emu, hdc)
    if d is None or not d.in_path:
        return 0
    d.path.append(("close",))
    return 1


@api("AbortPath", 1)
def AbortPath(emu, hdc):
    d = dc(emu, hdc)
    if d is None:
        return 0
    d.path, d.in_path = None, False
    return 1


def _use_path(name):
    def fn(emu, hdc):
        d = dc(emu, hdc)
        if d is None or d.path is None or d.in_path:
            return 0
        pen, brush = _pen_brush(emu, hdc)
        _log(emu, name, hdc, tuple(d.path), pen, brush)
        d.path = None
        return 1
    return fn


HANDLERS["FillPath"] = (_use_path("FillPath"), 1)
HANDLERS["StrokePath"] = (_use_path("StrokePath"), 1)
HANDLERS["StrokeAndFillPath"] = (_use_path("StrokeAndFillPath"), 1)


@api("SelectClipPath", 2)
def SelectClipPath(emu, hdc, mode):
    """The path's bounding figures become the clip region (polygons by their points, ellipses as ellipses)."""
    from . import regions

    d = dc(emu, hdc)
    if d is None or d.path is None or d.in_path:
        return 0
    rects = []
    for figure in d.path:
        if figure[0] == "ellipse":
            rects = regions.combine(rects, regions.ellipse(*figure[1]), regions.RGN_OR)
        elif figure[0] in ("lines", "bezier"):
            rects = regions.combine(rects, regions.polygon(list(figure[1]), d.poly_fill), regions.RGN_OR)
    d.path = None
    rgn = _region(emu, rects)
    return 1 if ExtSelectClipRgn(emu, hdc, rgn, mode) else 0


# ----- brushes and bitmaps, more --------------------------------------------------------------------------------------


@api("CreateBrushIndirect", 1)
def CreateBrushIndirect(emu, p):
    style, colour, hatch = struct.unpack("<3I", emu.read(p, 12))
    return _new(emu, GdiObject(OBJ_BRUSH, {"style": style, "colour": colour, "hatch": hatch}))


@api("CreateHatchBrush", 2)
def CreateHatchBrush(emu, hatch, colour):
    return _new(emu, GdiObject(OBJ_BRUSH, {"style": 2, "colour": colour, "hatch": hatch}))


@api("CreateDIBPatternBrushPt", 2)
def CreateDIBPatternBrushPt(emu, p_dib, usage):
    return _new(emu, GdiObject(OBJ_BRUSH, {"style": 6, "colour": 0, "dib": p_dib}))


@api("CreateDIBSection", 6)
def CreateDIBSection(emu, hdc, p_info, usage, p_bits, section, offset):
    """A bitmap whose pixels are memory the program can write: BITMAPINFOHEADER's size, rounded to whole rows."""
    size, width, height, planes, bpp = struct.unpack("<IiiHH", emu.read(p_info, 16))
    stride = ((abs(width) * bpp + 31) // 32) * 4
    bits = emu.alloc(stride * abs(height))
    if p_bits:
        emu.put_u32(p_bits, bits)
    return _new(emu, GdiObject(OBJ_BITMAP, {"width": width, "height": abs(height), "bpp": bpp, "bits": bits,
                                            "info": _info_bytes(emu, p_info)}))


def _section_colours(emu, hdc) -> Optional[tuple]:
    """(the DIB section selected into `hdc`, its header's size, its number of colours), or None when it isn't one
    with a colour table."""
    d = dc(emu, hdc)
    o = obj(emu, d.objects.get(OBJ_BITMAP)) if d else None
    if o is None or "bits" not in o.data or "info" not in o.data or o.data["bpp"] > 8:
        return None
    size, _, _, _, _, colours = _header(o.data["info"])
    return (o, size, colours) if size >= 40 else None


@api("GetDIBColorTable", 4)
def GetDIBColorTable(emu, hdc, start, count, p):
    """RGBQUADs of the selected DIB section's colour table, as many as it has from `start`; 0 for anything else."""
    found = _section_colours(emu, hdc)
    if found is None or start >= found[2]:
        return 0
    o, size, colours = found
    count = min(count, colours - start)
    emu.write(p, o.data["info"][size + 4 * start:size + 4 * (start + count)])
    return count


@api("SetDIBColorTable", 4)
def SetDIBColorTable(emu, hdc, start, count, p):
    found = _section_colours(emu, hdc)
    if found is None or start >= found[2]:
        return 0
    o, size, colours = found
    count = min(count, colours - start)
    info = o.data["info"]
    o.data["info"] = info[:size + 4 * start] + emu.read(p, 4 * count) + info[size + 4 * (start + count):]
    o.data.pop("image", None)
    return count


@api("GetBitmapBits", 3)
def GetBitmapBits(emu, bitmap, size, p):
    o = obj(emu, bitmap)
    if o is None or o.kind != OBJ_BITMAP:
        return 0
    depth = _depth(o)
    if "pixels" in o.data:
        data = o.data["pixels"]
    else:  # the bitmap's rows as the device keeps them: top first, each padded to 2 bytes
        width = o.data["width"]
        packed = encode_rows(_image(emu, o), width, depth, [c + (0,) for c in _ddb_table(depth)])
        dword, word = ((width * depth + 31) // 32) * 4, ((width * depth + 15) // 16) * 2
        data = b"".join(packed[y * dword:y * dword + word] for y in range(o.data["height"]))
    total = ((o.data["width"] * depth + 15) // 16) * 2 * o.data["height"]
    data = (data + bytes(total))[:min(size, total)]
    emu.write(p, data)
    return len(data)


@api("SetBitmapBits", 3)
def SetBitmapBits(emu, bitmap, size, p):
    o = obj(emu, bitmap)
    if o is None:
        return 0
    o.data["pixels"] = emu.read(p, size)
    o.data.pop("image", None)
    return size


@api("GetBitmapDimensionEx", 2)
def GetBitmapDimensionEx(emu, bitmap, p):
    o = obj(emu, bitmap)
    if o is None:
        return 0
    emu.write(p, struct.pack("<2i", *o.data.get("dimension", (0, 0))))
    return 1


@api("SetBitmapDimensionEx", 4)
def SetBitmapDimensionEx(emu, bitmap, w, h, p_old):
    o = obj(emu, bitmap)
    if o is None:
        return 0
    if p_old:
        emu.write(p_old, struct.pack("<2i", *o.data.get("dimension", (0, 0))))
    o.data["dimension"] = (_signed(w), _signed(h))
    return 1


# ----- palettes, more ------------------------------------------------------------------------------------------------


@api("CreateHalftonePalette", 1)
def CreateHalftonePalette(emu, hdc):
    """Windows' 256-colour halftone palette: the 20 system colours around a 6×6×6 colour cube."""
    entries = []
    for r in range(6):
        for g in range(6):
            for b in range(6):
                entries.append((r * 51, g * 51, b * 51, 0))
    entries = entries[:236]
    return _new(emu, GdiObject(OBJ_PAL, {"entries": SYSTEM_COLOURS[:10] + entries + SYSTEM_COLOURS[10:]}))


@api("SetPaletteEntries", 4)
def SetPaletteEntries(emu, pal, start, count, p):
    o = obj(emu, pal)
    if o is None:
        return 0
    entries = o.data["entries"]
    n = max(0, min(count, len(entries) - start))
    for k in range(n):
        entries[start + k] = tuple(emu.read(p + 4 * k, 4))
    return n


@api("GetNearestPaletteIndex", 2)
def GetNearestPaletteIndex(emu, pal, colour):
    o = obj(emu, pal)
    if o is None or not o.data["entries"]:
        return 0xFFFFFFFF
    r, g, b = colour & 0xFF, (colour >> 8) & 0xFF, (colour >> 16) & 0xFF
    return min(range(len(o.data["entries"])),
               key=lambda k: sum((x - y) ** 2 for x, y in zip(o.data["entries"][k][:3], (r, g, b))))


@api("GetSystemPaletteEntries", 4)
def GetSystemPaletteEntries(emu, hdc, start, count, p):
    return 0  # the screen has 24-bit colour, so there is no system palette


const("GetSystemPaletteUse", 1, 1)  # SYSPAL_STATIC
const("SetSystemPaletteUse", 2, 1)


# ----- enhanced metafiles --------------------------------------------------------------------------------------------
# An enhanced metafile DC records drawing like any other DC; the metafile object it closes into keeps the calls made
# on it, and playing it repeats them on the target DC.


@api("CreateEnhMetaFileA", 4)
def CreateEnhMetaFileA(emu, hdc_ref, p_name, p_rect, p_desc):
    handle = _new_dc(emu, metafile=True)
    dc(emu, handle).enh = {"name": emu.cstr(p_name).decode("cp1252") if p_name else None,
                           "rect": struct.unpack("<4i", emu.read(p_rect, 16)) if p_rect else None,
                           "start": len(emu.gdi_log),
                           "desc": emu.read(p_desc, 256).split(b"\0\0")[0] if p_desc else b""}
    return handle


@api("CloseEnhMetaFile", 1)
def CloseEnhMetaFile(emu, hdc):
    d = dc(emu, hdc)
    if d is None or not hasattr(d, "enh"):
        return 0
    records = [e for e in emu.gdi_log[d.enh["start"]:] if e[1] == hdc]
    _state(emu)["dcs"].pop(hdc, None)
    return _new(emu, GdiObject(12, {"records": records, "rect": d.enh["rect"], "desc": d.enh["desc"]}))


@api("CopyEnhMetaFileA", 2)
def CopyEnhMetaFileA(emu, emf, p_name):
    o = obj(emu, emf)
    return _new(emu, GdiObject(12, dict(o.data))) if o else 0


@api("DeleteEnhMetaFile", 1)
def DeleteEnhMetaFile(emu, emf):
    return 1 if _state(emu)["objects"].pop(emf, None) else 0


@api("PlayEnhMetaFile", 3)
def PlayEnhMetaFile(emu, hdc, emf, p_rect):
    o = obj(emu, emf)
    if o is None:
        return 0
    for name, _, args, transform in o.data.get("records", []):
        emu.gdi_log.append((name, hdc, args, transform))
    return 1


@api("GetEnhMetaFileHeader", 3)
def GetEnhMetaFileHeader(emu, emf, size, p):
    o = obj(emu, emf)
    if o is None:
        return 0
    l, t, r, b = o.data.get("rect") or (0, 0, 0, 0)
    header = struct.pack("<II4i4iIIIIHHIIII2i2i", 1, 108, 0, 0, max(0, (r - l) // 26), max(0, (b - t) // 26),
                         l, t, r, b, 0x464D4520, 0x10000, 0, len(o.data.get("records", [])), 0, 0, 0, 0, 0, 0,
                         1024, 768, 320, 240)
    if not p:
        return len(header)
    emu.write(p, header[:size])
    return min(size, len(header))


@api("GetEnhMetaFileDescriptionA", 3)
def GetEnhMetaFileDescriptionA(emu, emf, size, p):
    o = obj(emu, emf)
    if o is None:
        return 0xFFFFFFFF
    desc = o.data.get("desc", b"")
    if not p:
        return len(desc)
    emu.write(p, desc[:size])
    return min(size, len(desc))


@api("GetEnhMetaFileDescriptionW", 3)
def GetEnhMetaFileDescriptionW(emu, emf, size, p):
    o = obj(emu, emf)
    if o is None:
        return 0xFFFFFFFF
    desc = o.data.get("desc", b"").decode("utf-16-le", "replace")
    if not p:
        return len(desc)
    emu.write(p, desc[:size].encode("utf-16-le"))
    return min(size, len(desc))


@api("GetEnhMetaFilePaletteEntries", 3)
def GetEnhMetaFilePaletteEntries(emu, emf, n, p):
    return 0


@api("EnumEnhMetaFile", 5)
def EnumEnhMetaFile(emu, hdc, emf, proc, data, p_rect):
    return 1 if obj(emu, emf) else 0


const("PlayEnhMetaFileRecord", 4, 1)
const("PlayMetaFileRecord", 4, 1)


@api("EnumMetaFile", 4)
def EnumMetaFile(emu, hdc, mf, proc, lparam):
    return 1


@api("GetEnhMetaFileA", 1)
def GetEnhMetaFileA(emu, p_name):
    path = emu.cstr(p_name).decode("cp1252").upper()
    if path not in emu.files:
        return 0
    return _new(emu, GdiObject(12, {"records": [], "rect": None, "desc": b"", "file": bytes(emu.files[path])}))


@api("GetMetaFileA", 1)
def GetMetaFileA(emu, p_name):
    path = emu.cstr(p_name).decode("cp1252").upper()
    if path not in emu.files:
        return 0
    return _new(emu, GdiObject(OBJ_METAFILE, {"bits": bytes(emu.files[path])}))


@api("GetEnhMetaFileBits", 3)
def GetEnhMetaFileBits(emu, emf, size, p):
    o = obj(emu, emf)
    data = o.data.get("file", b"") if o else b""
    if p:
        emu.write(p, data[:size])
    return len(data)


@api("GetWinMetaFileBits", 5)
def GetWinMetaFileBits(emu, emf, size, p, mode, hdc_ref):
    return 0


@api("SetWinMetaFileBits", 4)
def SetWinMetaFileBits(emu, size, p, hdc_ref, p_pict):
    return _new(emu, GdiObject(12, {"records": [], "rect": None, "desc": b"", "file": emu.read(p, size)}))


# ----- printing --------------------------------------------------------------------------------------------------------
# No printer is attached: CreateDC for one gives a DC whose pages are recorded like any other drawing.


@api("CreateDCA", 4)
@api("CreateDCW", 4)
def CreateDC(emu, driver, device, port, devmode):
    return _new_dc(emu)


@api("StartDocA", 2)
def StartDocA(emu, hdc, p_info):
    name = emu.cstr(emu.u32(p_info + 4)).decode("cp1252") if p_info and emu.u32(p_info + 4) else ""
    _log(emu, "StartDoc", hdc, name)
    emu.state["print_jobs"] = emu.state.get("print_jobs", 0) + 1
    return emu.state["print_jobs"]


HANDLERS["StartPage"] = ((lambda emu, hdc: _log(emu, "StartPage", hdc)), 1)
HANDLERS["EndPage"] = ((lambda emu, hdc: _log(emu, "EndPage", hdc)), 1)
HANDLERS["EndDoc"] = ((lambda emu, hdc: _log(emu, "EndDoc", hdc)), 1)
HANDLERS["AbortDoc"] = ((lambda emu, hdc: _log(emu, "AbortDoc", hdc)), 1)
const("SetAbortProc", 2, 1)


@api("ExtEscape", 6)
def ExtEscape(emu, hdc, escape, n_in, p_in, n_out, p_out):
    return 0  # no escape is supported by the display driver


wide_versions({"CreateFont": (13,), "CreateMetaFile": (0,), "GetCharABCWidths": (), "GetKerningPairs": (),
               "GetMetaFile": (0,)})
