"""GDI for a 16-bit program (`win16`), headless.

It keeps the 32-bit harness's model (`gdi32`): DCs and objects with their state, text measured with the real
TrueType metrics (`fonts`), and every drawing call logged to `w.gdi_log` in the same form, so the same tools read
both. The calls themselves are Windows 3.1's: 16-bit handles and coordinates, `MoveTo` and `SetWindowOrg` returning
the old point packed in a DWORD, `LOGFONT` and `TEXTMETRIC` of words.
"""

from __future__ import annotations

import struct

from . import gdi32
from .gdi32 import DC, GdiObject, OBJ_BITMAP, OBJ_BRUSH, OBJ_FONT, OBJ_METAFILE, OBJ_PAL, OBJ_PEN, OBJ_REGION
from .win16 import GMEM_MOVEABLE, Win16, api16, const16

FIRST_HANDLE = 0x2006  # GDI's handles are offsets in its heap: never small, never a selector


def _state(w: Win16) -> dict:
    st = w.state.get("gdi")
    if st is None:
        st = w.state["gdi"] = {"objects": {}, "dcs": {}, "next": FIRST_HANDLE, "stock": {}, "free": []}
    return st


def _handle(w: Win16) -> int:
    st = _state(w)
    if st["free"]:
        return st["free"].pop(0)
    st["next"] += 0x0C
    if st["next"] > 0xFFF0:
        raise gdi32_error("out of GDI handles")
    return st["next"]


def gdi32_error(message: str):
    from .emu import EmuError

    return EmuError("gdi", message, 0)


def new_object(w: Win16, kind: int, data: dict) -> int:
    _state(w)
    handle = _handle(w)
    _state(w)["objects"][handle] = GdiObject(kind, data)
    return handle


def new_dc(w: Win16, **kw) -> int:
    _state(w)
    handle = _handle(w)
    d = DC(**kw)
    for kind, index in ((OBJ_PEN, 7), (OBJ_BRUSH, 0), (OBJ_FONT, 13)):
        d.objects[kind] = stock(w, index)
    _state(w)["dcs"][handle] = d
    return handle


def release_dc(w: Win16, hdc: int) -> int:
    st = _state(w)
    if st["dcs"].pop(hdc, None) is None:
        return 0
    st["free"].append(hdc)
    return 1


def stock(w: Win16, index: int) -> int:
    st = _state(w)
    if index not in st["stock"]:
        kind, data = gdi32.STOCK.get(index, (OBJ_BRUSH, {"style": 0, "colour": 0}))
        st["stock"][index] = new_object(w, kind, dict(data))
    return st["stock"][index]


def dc(w: Win16, hdc: int):
    return _state(w)["dcs"].get(hdc)


def obj(w: Win16, handle: int):
    return _state(w)["objects"].get(handle)


def log(w: Win16, name: str, hdc: int, *args) -> int:
    return gdi32._log(w, name, hdc, *args)


def make_font(w: Win16, height: int, face: bytes, weight: int = 400) -> int:
    return new_object(w, OBJ_FONT, {"height": height, "weight": weight, "italic": 0, "underline": 0, "face": face})


def make_bitmap(w: Win16, width: int, height: int, source=None) -> int:
    return new_object(w, OBJ_BITMAP, {"width": width, "height": height, "source": source})


def select_palette(w: Win16, hdc: int, palette: int) -> int:
    d = dc(w, hdc)
    if d is None:
        return 0
    old = d.objects.get(OBJ_PAL, stock(w, 15))
    d.objects[OBJ_PAL] = palette
    return old


api16("GDI", "GetStockObject", "s")(lambda w, i: stock(w, i))


# ----- device contexts ------------------------------------------------------------


@api16("USER", "GetDC", "w")
def GetDC(w, hwnd):
    """A window whose class has CS_OWNDC or CS_CLASSDC keeps its DC, as on Windows."""
    from . import user16

    win = user16.window(w, hwnd)
    if win is not None and win.cls.style & 0x60:
        owner = win.cls if win.cls.style & 0x40 else win
        hdc = getattr(owner, "own_dc", 0)
        if hdc not in _state(w)["dcs"]:
            hdc = new_dc(w)
            owner.own_dc = hdc  # type: ignore[attr-defined]
        return hdc
    hdc = new_dc(w)
    dc(w, hdc).hwnd = hwnd  # type: ignore[attr-defined]  (GetClipBox's surface)
    return hdc


api16("USER", "GetWindowDC", "w")(lambda w, hwnd: GetDC(w, hwnd))  # nonclient drawing is the client's, headless


@api16("USER", "ReleaseDC", "ww")
def ReleaseDC(w, hwnd, hdc):
    from . import user16

    win = user16.window(w, hwnd)
    if win is not None and hdc in (getattr(win, "own_dc", 0), getattr(win.cls, "own_dc", 0)):
        return 1
    return release_dc(w, hdc)


api16("GDI", "CreateCompatibleDC", "w")(lambda w, hdc: new_dc(w))
api16("GDI", "CreateDC", "pppp")(lambda w, *a: new_dc(w))
api16("GDI", "CreateIC", "pppp")(lambda w, *a: new_dc(w, info_only=True))
api16("GDI", "DeleteDC", "w")(release_dc)


@api16("GDI", "SaveDC", "w", ret="s")
def SaveDC(w, hdc):
    import copy

    d = dc(w, hdc)
    if d is None:
        return 0
    snapshot = copy.deepcopy(d)
    snapshot.saved = []
    d.saved.append(snapshot)
    return len(d.saved)


@api16("GDI", "RestoreDC", "ws")
def RestoreDC(w, hdc, level):
    d = dc(w, hdc)
    if d is None or not d.saved:
        return 0
    index = len(d.saved) + level if level < 0 else level - 1
    if not 0 <= index < len(d.saved):
        return 0
    saved = d.saved[index]
    saved.saved = d.saved[:index]
    _state(w)["dcs"][hdc] = saved
    return 1


@api16("GDI", "SelectObject", "ww")
def SelectObject(w, hdc, handle):
    d, o = dc(w, hdc), obj(w, handle)
    if d is None or o is None:
        return 0
    if o.kind == OBJ_REGION:
        d.clip = list(o.data["rect"])
        return 2
    old = d.objects.get(o.kind, 0)
    d.objects[o.kind] = handle
    return old


@api16("GDI", "DeleteObject", "w")
def DeleteObject(w, handle):
    st = _state(w)
    if handle in st["stock"].values():
        return 1
    if st["objects"].pop(handle, None) is None:
        return 0
    st["free"].append(handle)
    return 1


const16("GDI", "UnrealizeObject", "w", 1)


@api16("GDI", "GetObject", "wsp", ret="s")
def GetObject(w, handle, size, p):
    o = obj(w, handle)
    if o is None:
        return 0
    if o.kind == OBJ_PEN:
        data = struct.pack("<HhhI", o.data["style"], o.data["width"], 0, o.data["colour"])
    elif o.kind == OBJ_BRUSH:
        data = struct.pack("<HIh", o.data["style"], o.data["colour"], o.data.get("hatch", 0))
    elif o.kind == OBJ_FONT:
        data = o.data.get("logfont") or logfont(o.data)
    elif o.kind == OBJ_BITMAP:
        width, height = o.data["width"], o.data["height"]
        data = struct.pack("<hhhhBBI", 0, width, height, ((width + 15) // 16) * 2, 1, 1, 0)
    elif o.kind == OBJ_PAL:
        data = struct.pack("<H", len(o.data["entries"]))
    else:
        return 0
    if not p >> 16:
        return len(data)
    data = data[:size]
    w.write(w.lin(p), data)
    return len(data)


def logfont(data: dict) -> bytes:
    """A Windows 3.1 LOGFONT (50 bytes)."""
    face = data.get("face", b"")[:31]
    return struct.pack("<5h8B", data["height"], data.get("width", 0), 0, 0, data.get("weight", 400),
                       data.get("italic", 0), data.get("underline", 0), 0, 0, 0, 0, 0, 0) + face + bytes(32 - len(face))


# ----- mapping --------------------------------------------------------------------------


@api16("GDI", "SetMapMode", "ws", ret="s")
def SetMapMode(w, hdc, mode):
    d = dc(w, hdc)
    if d is None:
        return 0
    old, d.map_mode = d.map_mode, mode
    if mode == gdi32.MM_TEXT:
        d.window_ext, d.viewport_ext = [1, 1], [1, 1]
    elif mode in (2, 3, 4, 5, 6):
        per_inch = {2: 254, 3: 2540, 4: 100, 5: 1000, 6: 1440}[mode]
        d.window_ext, d.viewport_ext = [per_inch, per_inch], [gdi32.LOGPIXELS, -gdi32.LOGPIXELS]
    return old


api16("GDI", "GetMapMode", "w", ret="s")(lambda w, hdc: dc(w, hdc).map_mode if dc(w, hdc) else 0)


def _pack_point(x: int, y: int) -> int:
    return (x & 0xFFFF) | (y & 0xFFFF) << 16


def _set_pair(attr: str, isotropic_only: bool = False):
    def fn(w, hdc, x, y):
        d = dc(w, hdc)
        if d is None:
            return 0
        old = getattr(d, attr)
        if not (isotropic_only and d.map_mode not in (7, 8)):  # extents change only in MM_ISOTROPIC, MM_ANISOTROPIC
            setattr(d, attr, [x, y])
        return _pack_point(*old)
    return fn


api16("GDI", "SetWindowOrg", "wss", ret="l")(_set_pair("window_org"))
api16("GDI", "SetViewportOrg", "wss", ret="l")(_set_pair("viewport_org"))
api16("GDI", "SetWindowExt", "wss", ret="l")(_set_pair("window_ext", True))
api16("GDI", "SetViewportExt", "wss", ret="l")(_set_pair("viewport_ext", True))
api16("GDI", "GetWindowOrg", "w", ret="l")(
    lambda w, hdc: _pack_point(*(dc(w, hdc).window_org if dc(w, hdc) else (0, 0))))
api16("GDI", "GetViewportOrg", "w", ret="l")(
    lambda w, hdc: _pack_point(*(dc(w, hdc).viewport_org if dc(w, hdc) else (0, 0))))


@api16("GDI", "GetWindowOrgEx", "wp")
def GetWindowOrgEx(w, hdc, p):
    d = dc(w, hdc)
    w.write(w.lin(p), struct.pack("<hh", *(d.window_org if d else (0, 0))))
    return 1


def _convert(fn):
    def handler(w, hdc, p, n):
        d = dc(w, hdc)
        if d is None:
            return 0
        at = w.lin(p)
        pts = struct.unpack(f"<{2 * n}h", w.read(at, 4 * n))
        out = []
        for i in range(n):
            out += [max(-0x8000, min(0x7FFF, v)) for v in fn(d, pts[2 * i], pts[2 * i + 1])]
        w.write(at, struct.pack(f"<{2 * n}h", *out))
        return 1
    return handler


api16("GDI", "LPtoDP", "wps")(_convert(gdi32._lp_to_dp))
api16("GDI", "DPtoLP", "wps")(_convert(gdi32._dp_to_lp))


@api16("GDI", "SetBrushOrg", "wss", ret="l")
def SetBrushOrg(w, hdc, x, y):
    return 0


# ----- attributes -----------------------------------------------------------------------


def _attr(attr: str):
    def fn(w, hdc, value):
        d = dc(w, hdc)
        if d is None:
            return 0
        old = getattr(d, attr)
        setattr(d, attr, value)
        return old
    return fn


for _name, _field, _spec, _ret in (
    ("SetTextColor", "text_colour", "wl", "l"),
    ("SetBkColor", "bk_colour", "wl", "l"),
    ("SetBkMode", "bk_mode", "ws", "s"),
    ("SetTextAlign", "text_align", "ww", "w"),
    ("SetTextCharacterExtra", "char_extra", "ws", "s"),
    ("SetROP2", "rop2", "ws", "s"),
    ("SetPolyFillMode", "poly_fill", "ws", "s"),
    ("SetStretchBltMode", "stretch_mode", "ws", "s"),
):
    api16("GDI", _name, _spec, ret=_ret)(_attr(_field))

api16("GDI", "GetROP2", "w", ret="s")(lambda w, hdc: dc(w, hdc).rop2 if dc(w, hdc) else 0)
api16("GDI", "GetNearestColor", "wl", ret="l")(lambda w, hdc, c: c & 0xFFFFFF)


@api16("GDI", "GetDeviceCaps", "ws", ret="s")
def GetDeviceCaps(w, hdc, index):
    value = gdi32.DEVICE_CAPS.get(index, 0)
    if index == 0:
        return 0x30A  # DRIVERVERSION: Windows 3.1
    if index == 24:  # NUMCOLORS: a 256-colour display reports 20 static colours
        return 20
    return value & 0xFFFF


@api16("GDI", "Escape", "wsspp", ret="s")
def Escape(w, hdc, escape, size, data_in, data_out):
    w.events.append(("Escape", escape))
    return 0


# ----- pens, brushes, bitmaps, palettes -----------------------------------------------------


api16("GDI", "CreatePen", "ssl")(lambda w, style, width, colour: new_object(
    w, OBJ_PEN, {"style": style, "width": width, "colour": colour}))
api16("GDI", "CreateSolidBrush", "l")(lambda w, colour: new_object(w, OBJ_BRUSH, {"style": 0, "colour": colour}))
api16("GDI", "CreatePatternBrush", "w")(lambda w, bitmap: new_object(
    w, OBJ_BRUSH, {"style": 3, "colour": 0, "bitmap": bitmap}))
api16("GDI", "CreateCompatibleBitmap", "wss")(lambda w, hdc, width, height: make_bitmap(w, width, height))
api16("GDI", "GetDIBits", "wwwwppw", ret="s")(lambda w, hdc, bm, start, lines, bits, info, usage: lines)
api16("GDI", "SetDIBits", "wwwwppw", ret="s")(lambda w, hdc, bm, start, lines, bits, info, usage: lines)


@api16("GDI", "CreatePalette", "p")
def CreatePalette(w, p):
    at = w.lin(p)
    count = struct.unpack("<HH", w.read(at, 4))[1]
    entries = [tuple(w.read(at + 4 + 4 * i, 4)) for i in range(count)]
    return new_object(w, OBJ_PAL, {"entries": entries})


@api16("GDI", "GetPaletteEntries", "wwwp")
def GetPaletteEntries(w, palette, start, count, p):
    o = obj(w, palette)
    entries = o.data["entries"][start:start + count] if o else []
    if p >> 16:
        for i, e in enumerate(entries):
            w.write(w.lin(p) + 4 * i, bytes(e))
    return len(entries)


# ----- fonts ---------------------------------------------------------------------------------


@api16("GDI", "CreateFont", "ssssswwwwwwwwp")
def CreateFont(w, height, width, esc, orient, weight, italic, underline, strike, charset, out, clip, quality, pitch,
               face):
    return new_object(w, OBJ_FONT, {"height": height, "width": width, "weight": weight, "italic": italic & 0xFF,
                                    "underline": underline & 0xFF, "face": w.far_cstr(face) if face >> 16 else b""})


@api16("GDI", "CreateFontIndirect", "p")
def CreateFontIndirect(w, p):
    raw = w.read(w.lin(p), 50)
    height, width, _esc, _orient, weight = struct.unpack_from("<5h", raw)
    return new_object(w, OBJ_FONT, {"height": height, "width": width, "weight": weight, "italic": raw[10],
                                    "underline": raw[11], "face": raw[18:].split(b"\0")[0], "logfont": raw})


def _font(w: Win16, hdc: int) -> dict:
    d = dc(w, hdc)
    o = obj(w, d.objects.get(OBJ_FONT)) if d else None
    return o.data if o else {"height": -13, "face": b"System"}


def _metrics(w: Win16, hdc: int):
    return gdi32._face_metrics(_font(w, hdc))


def _scale(w: Win16, hdc: int):
    """Font heights are in logical units: the metrics are measured at the device size, then given back in logical
    units, as GDI does in a mapping mode."""
    return dc(w, hdc)


@api16("GDI", "GetTextMetrics", "wp")
def GetTextMetrics(w, hdc, p):
    font = _font(w, hdc)
    f, m = gdi32._face_metrics(font)
    pitch = (0 if f.fixed else 1) | 0x04 | (0x30 if f.fixed else 0x20)
    data = struct.pack("<8h", m.height, m.ascent, m.descent, m.internal_leading, m.external_leading, m.ave_width,
                       m.max_width, font.get("weight", 400) or 400)
    data += bytes([1 if font.get("italic") else 0, 1 if font.get("underline") else 0, 0, 0x20, 0xFF, 0x1F, 0x20,
                   pitch, 2 if f.family == "Wingdings" else 0])
    data += struct.pack("<3h", 0, gdi32.LOGPIXELS, gdi32.LOGPIXELS)
    w.write(w.lin(p), data)
    return 1


@api16("GDI", "GetTextExtent", "wps", ret="l")
def GetTextExtent(w, hdc, text, n):
    from . import fonts

    f, m = _metrics(w, hdc)
    d = dc(w, hdc)
    width = fonts.text_width(f, m, w.read(w.lin(text), n) if n > 0 else b"", d.char_extra if d else 0)
    return (width & 0xFFFF) | (m.height & 0xFFFF) << 16


@api16("GDI", "GetCharWidth", "wwwp")
def GetCharWidth(w, hdc, first, last, p):
    from . import fonts

    f, m = _metrics(w, hdc)
    count = last - first + 1
    w.write(w.lin(p), struct.pack(f"<{count}h", *(fonts.char_width(f, m, c) for c in range(first, last + 1))))
    return 1


@api16("GDI", "EnumFonts", "wppl", ret="s")
def EnumFonts(w, hdc, face, proc, lparam):
    """Calls proc(LOGFONT far *, TEXTMETRIC far *, nFontType, lParam) for each TrueType family, or for the one
    named."""
    from . import fonts

    wanted = w.far_cstr(face).decode("cp1252").upper() if face >> 16 else None
    result = 1
    for name in fonts.families():
        if wanted and name.upper() != wanted:
            continue
        f = fonts.face(name)
        m = fonts.metrics(f, -16)
        data = {"height": -16, "weight": 400, "face": name.encode("cp1252")}
        lf = bytearray(logfont(data))
        lf[13] = 2 if name == "Wingdings" else 0  # lfCharSet
        lf[17] = 0x31 if f.fixed else 0x22
        tm = struct.pack("<8h", m.height, m.ascent, m.descent, m.internal_leading, 0, m.ave_width, m.max_width, 400)
        tm += bytes([0, 0, 0, 0x20, 0xFF, 0x1F, 0x20, 0x26, lf[13]]) + struct.pack("<3h", 0, 96, 96)
        lf_far, tm_far = w.far_bytes(bytes(lf)), w.far_bytes(tm)
        try:
            result = w.call((proc >> 16, proc & 0xFFFF), "ppwl", (lf_far, tm_far, 4, lparam)) & 0xFFFF
        finally:
            w.global_free(lf_far >> 16)
            w.global_free(tm_far >> 16)
        if result == 0:
            break
    return result


# ----- regions and clipping ---------------------------------------------------------------------


api16("GDI", "CreateRectRgn", "ssss")(lambda w, l, t, r, b: new_object(w, OBJ_REGION, {"rect": [l, t, r, b]}))
api16("GDI", "CreateRoundRectRgn", "ssssss")(
    lambda w, l, t, r, b, ex, ey: new_object(w, OBJ_REGION, {"rect": [l, t, r, b], "round": (ex, ey)}))


@api16("GDI", "CreatePolygonRgn", "pss")
def CreatePolygonRgn(w, p, n, mode):
    pts = struct.unpack(f"<{2 * n}h", w.read(w.lin(p), 4 * n))
    xs, ys = pts[0::2], pts[1::2]
    return new_object(w, OBJ_REGION, {"rect": [min(xs), min(ys), max(xs), max(ys)], "points": pts})


@api16("GDI", "OffsetRgn", "wss", ret="s")
def OffsetRgn(w, rgn, dx, dy):
    o = obj(w, rgn)
    if o:
        l, t, r, b = o.data["rect"]
        o.data["rect"] = [l + dx, t + dy, r + dx, b + dy]
    return 2


@api16("GDI", "PaintRgn", "ww")
def PaintRgn(w, hdc, rgn):
    o = obj(w, rgn)
    return log(w, "PaintRgn", hdc, *(o.data["rect"] if o else ()))


@api16("GDI", "InvertRgn", "ww")
def InvertRgn(w, hdc, rgn):
    o = obj(w, rgn)
    return log(w, "InvertRgn", hdc, *(o.data["rect"] if o else ()))


@api16("GDI", "SelectClipRgn", "ww", ret="s")
def SelectClipRgn(w, hdc, rgn):
    d = dc(w, hdc)
    if d is None:
        return 0
    o = obj(w, rgn) if rgn else None
    d.clip = list(o.data["rect"]) if o else None
    return 2 if o else 1


@api16("GDI", "IntersectClipRect", "wssss", ret="s")
def IntersectClipRect(w, hdc, l, t, r, b):
    d = dc(w, hdc)
    if d is None:
        return 0
    space = gdi32._clip_space(d)
    (dl, dt), (dr, db) = gdi32.to_device(space, l, t), gdi32.to_device(space, r, b)
    rect = [min(dl, dr), min(dt, db), max(dl, dr), max(dt, db)]
    if d.clip is not None:
        cl, ct, cr, cb = d.clip
        rect = [max(rect[0], cl), max(rect[1], ct), min(rect[2], cr), min(rect[3], cb)]
    d.clip = rect
    return 1 if rect[0] >= rect[2] or rect[1] >= rect[3] else 2


const16("GDI", "ExcludeClipRect", "wssss", 2, ret="s")


# ----- metafiles ----------------------------------------------------------------------------------
# A metafile DC logs its drawing like any other; the metafile keeps the DC's log entries, and GetMetaFileBits gives
# them as a global block of Windows metafile records (`metafile_bits`).


@api16("GDI", "CreateMetaFile", "p")
def CreateMetaFile(w, name):
    hdc = new_dc(w, metafile=True)
    dc(w, hdc).__dict__["start"] = len(w.gdi_log)
    return hdc


@api16("GDI", "CloseMetaFile", "w")
def CloseMetaFile(w, hdc):
    d = dc(w, hdc)
    start = d.__dict__.get("start", len(w.gdi_log)) if d else len(w.gdi_log)
    records = [entry for entry in w.gdi_log[start:] if entry[1] == hdc]
    release_dc(w, hdc)
    return new_object(w, OBJ_METAFILE, {"records": records})


@api16("GDI", "CopyMetaFile", "wp")
def CopyMetaFile(w, mf, name):
    o = obj(w, mf)
    return new_object(w, OBJ_METAFILE, dict(o.data) if o else {"records": []})


const16("GDI", "DeleteMetaFile", "w", 1)


@api16("GDI", "GetMetaFileBits", "w")
def GetMetaFileBits(w, mf):
    """The metafile as a global block; the metafile handle is no longer valid, as on Windows."""
    o = obj(w, mf)
    if o is None:
        return 0
    data = metafile_bits(o.data.get("records", []))
    handle = w.global_alloc(len(data), GMEM_MOVEABLE, owner="metafile")
    w.write(w.base_of(handle | 1), data)
    w.state.setdefault("metafile_records", {})[handle] = o.data.get("records", [])
    DeleteObject(w, mf)
    return handle


@api16("GDI", "SetMetaFileBits", "w")
def SetMetaFileBits(w, handle):
    records = w.state.get("metafile_records", {}).get(handle, [])
    return new_object(w, OBJ_METAFILE, {"records": records, "bits": handle})


@api16("GDI", "PlayMetaFile", "ww")
def PlayMetaFile(w, hdc, mf):
    return log(w, "PlayMetaFile", hdc, mf)


def metafile_bits(records) -> bytes:
    """A minimal Windows metafile: the header, then EOF. ❓ the records themselves aren't encoded yet."""
    body = struct.pack("<IHH", 3, 0, 0)  # META_EOF
    header = struct.pack("<HHHIHIH", 1, 9, 0x300, (18 + len(body)) // 2, 0, 3, 0)
    return header + body


# ----- drawing --------------------------------------------------------------------------------------


def _points(w: Win16, p: int, n: int):
    pts = struct.unpack(f"<{2 * n}h", w.read(w.lin(p), 4 * n))
    return tuple(zip(pts[0::2], pts[1::2]))


def _pen_brush(w: Win16, hdc: int):
    d = dc(w, hdc)
    if d is None:
        return None, None
    pen, brush = obj(w, d.objects.get(OBJ_PEN)), obj(w, d.objects.get(OBJ_BRUSH))
    return (pen.data if pen else None), (brush.data if brush else None)


@api16("GDI", "MoveTo", "wss", ret="l")
def MoveTo(w, hdc, x, y):
    d = dc(w, hdc)
    if d is None:
        return 0
    old = d.position
    d.position = [x, y]
    return _pack_point(*old)


@api16("GDI", "LineTo", "wss")
def LineTo(w, hdc, x, y):
    d = dc(w, hdc)
    if d is None:
        return 0
    start = tuple(d.position)
    d.position = [x, y]
    pen, _ = _pen_brush(w, hdc)
    return log(w, "Line", hdc, start, (x, y), pen)


@api16("GDI", "Polyline", "wps")
def Polyline(w, hdc, p, n):
    pen, _ = _pen_brush(w, hdc)
    return log(w, "Polyline", hdc, _points(w, p, n), pen)


@api16("GDI", "Polygon", "wps")
def Polygon(w, hdc, p, n):
    pen, brush = _pen_brush(w, hdc)
    return log(w, "Polygon", hdc, _points(w, p, n), pen, brush)


@api16("GDI", "Rectangle", "wssss")
def Rectangle(w, hdc, l, t, r, b):
    pen, brush = _pen_brush(w, hdc)
    return log(w, "Rectangle", hdc, (l, t, r, b), pen, brush)


@api16("GDI", "RoundRect", "wssssss")
def RoundRect(w, hdc, l, t, r, b, ex, ey):
    pen, brush = _pen_brush(w, hdc)
    return log(w, "RoundRect", hdc, (l, t, r, b, ex, ey), pen, brush)


@api16("GDI", "Arc", "wssssssss")
def Arc(w, hdc, *coords):
    pen, _ = _pen_brush(w, hdc)
    return log(w, "Arc", hdc, tuple(coords), pen)


@api16("GDI", "TextOut", "wssps")
def TextOut(w, hdc, x, y, text, n):
    d = dc(w, hdc)
    return log(w, "Text", hdc, (x, y), w.read(w.lin(text), n) if n > 0 else b"",
               dict(_font(w, hdc), colour=d.text_colour if d else 0, align=d.text_align if d else 0))


@api16("GDI", "ExtTextOut", "wsswppwp")
def ExtTextOut(w, hdc, x, y, options, rect, text, n, dx):
    d = dc(w, hdc)
    return log(w, "Text", hdc, (x, y), w.read(w.lin(text), n) if n and text >> 16 else b"",
               dict(_font(w, hdc), colour=d.text_colour if d else 0, align=d.text_align if d else 0))


@api16("GDI", "PatBlt", "wssssl")
def PatBlt(w, hdc, x, y, cx, cy, rop):
    _, brush = _pen_brush(w, hdc)
    return log(w, "PatBlt", hdc, (x, y, cx, cy), rop, brush)


@api16("GDI", "BitBlt", "wsssswssl")
def BitBlt(w, hdc, x, y, cx, cy, src, sx, sy, rop):
    return log(w, "BitBlt", hdc, (x, y, cx, cy), src, rop)


@api16("GDI", "StretchBlt", "wsssswssssl")
def StretchBlt(w, hdc, x, y, cx, cy, src, sx, sy, scx, scy, rop):
    return log(w, "StretchBlt", hdc, (x, y, cx, cy), src, (sx, sy, scx, scy), rop)


@api16("GDI", "GetClipBox", "wp", ret="s")
def GetClipBox(w, hdc, p):
    """The clip rectangle in logical units, or the whole surface: the window's client area, or a memory DC's
    bitmap. Returns SIMPLEREGION (2)."""
    from . import user16

    d = dc(w, hdc)
    if d is None:
        return 0
    if d.clip is not None:
        l, t = gdi32._dp_to_lp(d, d.clip[0], d.clip[1])
        r, b = gdi32._dp_to_lp(d, d.clip[2], d.clip[3])
    else:
        bitmap = obj(w, d.objects.get(OBJ_BITMAP, 0))
        win = user16.window(w, getattr(d, "hwnd", 0))
        if bitmap is not None:
            width, height = bitmap.data["width"], bitmap.data["height"]
        elif win is not None:
            width, height = win.rect[2], win.rect[3]
        else:
            width, height = user16.SCREEN
        l, t = gdi32._dp_to_lp(d, 0, 0)
        r, b = gdi32._dp_to_lp(d, width, height)
    w.write(w.lin(p), struct.pack("<4h", min(l, r), min(t, b), max(l, r), max(t, b)))
    return 2


@api16("GDI", "CreateBitmap", "sswwp")
def CreateBitmap(w, width, height, planes, bits_per_pixel, bits):
    size = ((width * bits_per_pixel + 15) // 16 * 2) * height * planes
    data = w.read(w.lin(bits), size) if bits >> 16 and size > 0 else None
    return new_object(w, OBJ_BITMAP, {"width": width, "height": height, "planes": planes,
                                      "bits_per_pixel": bits_per_pixel, "source": ("bits", data)})


def dib_header(w: Win16, p: int):
    """(width, height, bits per pixel, header size) of a BITMAPINFOHEADER or an OS/2 BITMAPCOREHEADER."""
    size = struct.unpack("<I", w.read(w.lin(p), 4))[0]
    if size == 12:
        width, height, _planes, bpp = struct.unpack("<4H", w.read(w.lin(p) + 4, 8))
    else:
        width, height, _planes, bpp = struct.unpack("<iiHH", w.read(w.lin(p) + 4, 12))
    return width, height, bpp, size


@api16("GDI", "CreateDIBitmap", "wplppw")
def CreateDIBitmap(w, hdc, header, init, bits, info, usage):
    """A device-dependent bitmap the size the header gives; with CBM_INIT (4) it keeps the DIB it was made from (its
    BITMAPINFO and bits), as the picture's source."""
    width, height, bpp, size = dib_header(w, header)
    source = None
    if init & 4 and bits >> 16 and info >> 16:
        iw, ih, ibpp, isize = dib_header(w, info)
        colours = struct.unpack("<I", w.read(w.lin(info) + 32, 4))[0] if isize >= 36 else 0
        entries = colours or (1 << ibpp if ibpp <= 8 else 0)
        table = entries * (3 if isize == 12 else 4) if usage == 0 else entries * 2
        stride = (iw * ibpp + 31) // 32 * 4
        source = ("dib", w.read(w.lin(info), isize + table), w.read(w.lin(bits), stride * abs(ih)))
    return new_object(w, OBJ_BITMAP, {"width": width, "height": abs(height), "bits_per_pixel": bpp,
                                      "source": source})


@api16("GDI", "StretchDIBits", "wssssssssppwl", ret="s")
def StretchDIBits(w, hdc, x, y, cx, cy, sx, sy, scx, scy, bits, info, usage, rop):
    log(w, "StretchDIBits", hdc, (x, y, cx, cy), rop, b"")
    return scy


# ----- USER's drawing --------------------------------------------------------------------------------


def _rect(w: Win16, p: int):
    return tuple(struct.unpack("<4h", w.read(w.lin(p), 8)))


@api16("USER", "FillRect", "wpw", ret="s")
def FillRect(w, hdc, p, brush):
    o = obj(w, brush) if brush > 32 else None
    return log(w, "FillRect", hdc, _rect(w, p), o.data if o else {"style": 0, "sys_colour": brush - 1})


@api16("USER", "FrameRect", "wpw", ret="s")
def FrameRect(w, hdc, p, brush):
    o = obj(w, brush)
    return log(w, "FrameRect", hdc, _rect(w, p), o.data if o else None)


@api16("USER", "InvertRect", "wp", ret="")
def InvertRect(w, hdc, p):
    log(w, "InvertRect", hdc, _rect(w, p))


@api16("USER", "DrawFocusRect", "wp", ret="")
def DrawFocusRect(w, hdc, p):
    log(w, "DrawFocusRect", hdc, _rect(w, p))
