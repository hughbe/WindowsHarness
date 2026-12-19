"""COMCTL32: image lists, the drag image, toolbars made with CreateToolbarEx, and the calls exported by
ordinal only.

An image list keeps, for each image, which bitmap (or icon) it came from and where, and the image's pixels and
mask, copied when it is added as Windows copies them into the list's own bitmaps. Nothing is drawn on a screen
here: drawing an image is logged with the other GDI calls. ImageList_Write saves the list in COMCTL32's stream
format, the header and then the list's image bitmap and, with ILC_MASK, its mask bitmap, each a bitmap file with
its pixels, as Wine's ImageList_Write and _write_bitmap (dlls/comctl32/imagelist.c) write them; ImageList_Read
reads that format back, pixels included. An icon added here has no pixels (user32's icons are handles only), so
it is black and opaque in the bitmaps, as gdi32 gives a bitmap with no pixels."""

from __future__ import annotations

import struct
from typing import Dict, List, Optional

from .winapi import HANDLERS, _signed, api, const

CLR_NONE, CLR_DEFAULT = 0xFFFFFFFF, 0xFF000000
ILC_MASK = 0x1
IMAGE_BITMAP, IMAGE_ICON = 0, 1


def _lists(emu) -> Dict[int, dict]:
    return emu.state.setdefault("image_lists", {})


def _list(emu, handle) -> Optional[dict]:
    found = _lists(emu).get(handle)
    return found if isinstance(found, dict) else None


def create_list(emu, cx: int, cy: int, flags: int, initial: int = 4, grow: int = 4) -> int:
    lists = _lists(emu)
    n = emu.state.get("image_list_count", 0) + 1
    emu.state["image_list_count"] = n
    handle = 0x00C80000 + 4 * n
    lists[handle] = {"cx": cx, "cy": cy, "flags": flags, "images": [], "initial": initial, "grow": grow,
                     "bk": CLR_NONE, "overlays": [-1] * 15}
    return handle


@api("ImageList_Create", 5)
def ImageList_Create(emu, cx, cy, flags, initial, grow):
    if _signed(cx) <= 0 or _signed(cy) <= 0:
        return 0
    return create_list(emu, cx, cy, flags, initial, grow)


@api("ImageList_Destroy", 1)
def ImageList_Destroy(emu, handle):
    return 1 if _lists(emu).pop(handle, None) is not None else 0


def _bitmap_size(emu, bitmap):
    from . import gdi32

    o = gdi32.obj(emu, bitmap)
    if o is None or o.kind != gdi32.OBJ_BITMAP:
        return None
    return o.data.get("width", 0), o.data.get("height", 0)


def _tile(emu, bitmap: int, x: int, cx: int, cy: int) -> list:
    """The cx by cy pixels of a bitmap from column x, rows of (red, green, blue) from the top; black past its edge."""
    from . import gdi32

    o = gdi32.obj(emu, bitmap)
    rows = gdi32._image(emu, o) if o is not None and o.kind == gdi32.OBJ_BITMAP else []
    out = [list(row[x:x + cx]) for row in rows[:cy]]
    out = [row + [(0, 0, 0)] * (cx - len(row)) for row in out]
    return out + [[(0, 0, 0)] * cx for _ in range(cy - len(out))]


def _copy_pixels(emu, il: dict, image: dict) -> dict:
    """An image's pixels and mask, copied into the list. With a mask bitmap, its white pixels are the mask's set
    bits. ImageList_AddMasked's colour, on a list with ILC_MASK, sets the mask bit of each pixel of that colour and
    turns the pixel black ("Each pixel of this color in the specified bitmap is changed to black, and the
    corresponding bit in the mask is set to 1", Microsoft's ImageList_AddMasked documentation)."""
    cx, cy = il["cx"], il["cy"]
    rows = _tile(emu, image["bitmap"], image["x"], cx, cy)
    kind, value = image["mask"]
    if kind == "bitmap":
        mask = [[c == (255, 255, 255) for c in row] for row in _tile(emu, value, image["x"], cx, cy)] if value \
            else [[False] * cx for _ in range(cy)]
    elif il["flags"] & ILC_MASK:
        key = (value & 0xFF, (value >> 8) & 0xFF, (value >> 16) & 0xFF)
        mask = [[c == key for c in row] for row in rows]
        rows = [[(0, 0, 0) if m else c for c, m in zip(row, line)] for row, line in zip(rows, mask)]
    else:
        mask = [[False] * cx for _ in range(cy)]
    return {**image, "rows": rows, "mask_rows": mask}


def _add_bitmap(emu, handle, bitmap, mask_info) -> int:
    il = _list(emu, handle)
    size = _bitmap_size(emu, bitmap)
    if il is None or size is None:
        return -1
    count = max(1, size[0] // il["cx"]) if size[0] >= il["cx"] else 1
    first = len(il["images"])
    for k in range(count):
        il["images"].append(_copy_pixels(emu, il, {"bitmap": bitmap, "x": k * il["cx"], "mask": mask_info}))
    return first


@api("ImageList_Add", 3)
def ImageList_Add(emu, handle, bitmap, mask):
    return _add_bitmap(emu, handle, bitmap, ("bitmap", mask)) & 0xFFFFFFFF


@api("ImageList_AddMasked", 3)
def ImageList_AddMasked(emu, handle, bitmap, colour):
    return _add_bitmap(emu, handle, bitmap, ("colour", colour)) & 0xFFFFFFFF


@api("ImageList_ReplaceIcon", 3)
def ImageList_ReplaceIcon(emu, handle, index, icon):
    il = _list(emu, handle)
    if il is None:
        return 0xFFFFFFFF
    index = _signed(index)
    if index == -1:
        il["images"].append({"icon": icon})
        return len(il["images"]) - 1
    if not 0 <= index < len(il["images"]):
        return 0xFFFFFFFF
    il["images"][index] = {"icon": icon}
    return index


@api("ImageList_Replace", 4)
def ImageList_Replace(emu, handle, index, bitmap, mask):
    il = _list(emu, handle)
    if il is None or not 0 <= _signed(index) < len(il["images"]):
        return 0
    il["images"][index] = _copy_pixels(emu, il, {"bitmap": bitmap, "x": 0, "mask": ("bitmap", mask)})
    return 1


@api("ImageList_Remove", 2)
def ImageList_Remove(emu, handle, index):
    il = _list(emu, handle)
    if il is None:
        return 0
    if _signed(index) == -1:
        il["images"].clear()
        return 1
    if not 0 <= index < len(il["images"]):
        return 0
    del il["images"][index]
    return 1


@api("ImageList_GetImageCount", 1)
def ImageList_GetImageCount(emu, handle):
    il = _list(emu, handle)
    return len(il["images"]) if il else 0


@api("ImageList_SetImageCount", 2)
def ImageList_SetImageCount(emu, handle, count):
    il = _list(emu, handle)
    if il is None:
        return 0
    images = il["images"]
    del images[count:]
    images.extend({"blank": True} for _ in range(count - len(images)))
    return 1


@api("ImageList_GetIconSize", 3)
def ImageList_GetIconSize(emu, handle, p_cx, p_cy):
    il = _list(emu, handle)
    if il is None or not p_cx or not p_cy:
        return 0
    emu.put_u32(p_cx, il["cx"])
    emu.put_u32(p_cy, il["cy"])
    return 1


@api("ImageList_SetIconSize", 3)
def ImageList_SetIconSize(emu, handle, cx, cy):
    """A new size empties the list, as Windows does."""
    il = _list(emu, handle)
    if il is None:
        return 0
    il["cx"], il["cy"] = cx, cy
    il["images"].clear()
    return 1


@api("ImageList_GetImageInfo", 3)
def ImageList_GetImageInfo(emu, handle, index, p_info):
    il = _list(emu, handle)
    if il is None or not 0 <= _signed(index) < len(il["images"]):
        return 0
    image = il["images"][index]
    bitmap = image.get("bitmap", 0)
    x = image.get("x", 0)
    emu.write(p_info, struct.pack("<II2I4i", bitmap, 0, 0, 0, x, 0, x + il["cx"], il["cy"]))
    return 1


@api("ImageList_GetBkColor", 1)
def ImageList_GetBkColor(emu, handle):
    il = _list(emu, handle)
    return il["bk"] if il else CLR_NONE


@api("ImageList_SetBkColor", 2)
def ImageList_SetBkColor(emu, handle, colour):
    il = _list(emu, handle)
    if il is None:
        return CLR_NONE
    old, il["bk"] = il["bk"], colour
    return old


@api("ImageList_SetOverlayImage", 3)
def ImageList_SetOverlayImage(emu, handle, image, overlay):
    il = _list(emu, handle)
    if il is None or not 1 <= overlay <= 15:
        return 0
    il["overlays"][overlay - 1] = _signed(image)
    return 1


def _draw(emu, handle, index, hdc, x, y, cx, cy, bk, fg, style) -> int:
    from . import gdi32

    il = _list(emu, handle)
    if il is None or not 0 <= _signed(index) < len(il["images"]):
        return 0
    image = il["images"][index]
    w, h = (cx or il["cx"]), (cy or il["cy"])
    gdi32._log(emu, "ImageList_Draw", hdc, (_signed(x), _signed(y), w, h), handle, index,
               image.get("bitmap") or image.get("icon") or 0, image.get("x", 0), style)
    return 1


@api("ImageList_Draw", 6)
def ImageList_Draw(emu, handle, index, hdc, x, y, style):
    return _draw(emu, handle, index, hdc, x, y, 0, 0, CLR_DEFAULT, CLR_DEFAULT, style)


@api("ImageList_DrawEx", 10)
def ImageList_DrawEx(emu, handle, index, hdc, x, y, cx, cy, bk, fg, style):
    return _draw(emu, handle, index, hdc, x, y, cx, cy, bk, fg, style)


@api("ImageList_GetIcon", 3)
def ImageList_GetIcon(emu, handle, index, flags):
    """An icon of the image's size: CreateIconIndirect's handle, which the caller destroys."""
    il = _list(emu, handle)
    if il is None or not 0 <= _signed(index) < len(il["images"]):
        return 0
    icon = il["images"][index].get("icon")
    if icon:
        return HANDLERS["CopyIcon"][0](emu, icon)
    return HANDLERS["CreateCompatibleBitmap"][0](emu, 0, il["cx"], il["cy"])


@api("ImageList_LoadImageA", 7)
def ImageList_LoadImageA(emu, inst, name, cx, grow, mask, kind, flags):
    from . import user32

    if kind != IMAGE_BITMAP:
        handle = create_list(emu, cx or 16, cx or 16, ILC_MASK if mask != CLR_NONE else 0, 4, grow)
        ImageList_ReplaceIcon(emu, handle, 0xFFFFFFFF, user32.LoadImageA(emu, inst, name, kind, cx, cx, flags))
        return handle
    bitmap = user32.LoadImageA(emu, inst, name, kind, 0, 0, flags)
    size = _bitmap_size(emu, bitmap)
    if not bitmap or size is None:
        return 0
    cx = cx or size[1]
    handle = create_list(emu, cx, size[1], ILC_MASK if mask != CLR_NONE else 0, max(1, size[0] // cx), grow)
    if mask != CLR_NONE:
        ImageList_AddMasked(emu, handle, bitmap, mask)
    else:
        ImageList_Add(emu, handle, bitmap, 0)
    return handle


HANDLERS["ImageList_LoadBitmap"] = (lambda emu, inst, name, cx, grow, mask:
                                    ImageList_LoadImageA(emu, inst, name, cx, grow, mask, IMAGE_BITMAP, 0), 5)


@api("ImageList_Merge", 6)
def ImageList_Merge(emu, h1, i1, h2, i2, dx, dy):
    a, b = _list(emu, h1), _list(emu, h2)
    if a is None or b is None:
        return 0
    handle = create_list(emu, max(a["cx"], b["cx"] + _signed(dx)), max(a["cy"], b["cy"] + _signed(dy)),
                         a["flags"])
    _list(emu, handle)["images"].append({"merged": (h1, i1, h2, i2)})
    return handle


@api("ImageList_Duplicate", 1)
def ImageList_Duplicate(emu, handle):
    il = _list(emu, handle)
    if il is None:
        return 0
    new = create_list(emu, il["cx"], il["cy"], il["flags"], il["initial"], il["grow"])
    copy = _list(emu, new)
    copy["images"] = [dict(i) for i in il["images"]]
    copy["bk"], copy["overlays"] = il["bk"], list(il["overlays"])
    return new


# ----- the drag image ------------------------------------------------------------------------------------------------


def _drag(emu) -> dict:
    return emu.state.setdefault("image_drag", {"list": 0, "shown": False, "pos": (0, 0), "window": 0})


@api("ImageList_BeginDrag", 4)
def ImageList_BeginDrag(emu, handle, index, dx, dy):
    il = _list(emu, handle)
    if il is None:
        return 0
    drag = _drag(emu)
    drag["list"] = ImageList_Duplicate(emu, handle)
    drag["index"], drag["hotspot"] = index, (_signed(dx), _signed(dy))
    return 1


@api("ImageList_DragEnter", 3)
def ImageList_DragEnter(emu, hwnd, x, y):
    drag = _drag(emu)
    drag["window"], drag["pos"], drag["shown"] = hwnd, (_signed(x), _signed(y)), True
    return 1


@api("ImageList_DragMove", 2)
def ImageList_DragMove(emu, x, y):
    _drag(emu)["pos"] = (_signed(x), _signed(y))
    return 1


@api("ImageList_DragLeave", 1)
def ImageList_DragLeave(emu, hwnd):
    _drag(emu)["shown"] = False
    return 1


@api("ImageList_DragShowNolock", 1)
def ImageList_DragShowNolock(emu, show):
    _drag(emu)["shown"] = bool(show)
    return 1


@api("ImageList_EndDrag", 0)
def ImageList_EndDrag(emu):
    drag = _drag(emu)
    if drag.get("list"):
        ImageList_Destroy(emu, drag["list"])
    emu.state["image_drag"] = {"list": 0, "shown": False, "pos": (0, 0), "window": 0}
    return 0


@api("ImageList_GetDragImage", 2)
def ImageList_GetDragImage(emu, p_point, p_hotspot):
    drag = _drag(emu)
    if p_point:
        emu.write(p_point, struct.pack("<ii", *drag["pos"]))
    if p_hotspot:
        emu.write(p_hotspot, struct.pack("<ii", *drag.get("hotspot", (0, 0))))
    return drag.get("list", 0)


# ----- saving to streams --------------------------------------------------------------------------------------------

IL_MAGIC, IL_VERSION = 0x4C49, 0x0101  # "IL"


TILE_COUNT = 4  # images in a row of the list's bitmaps (Wine's imagelist.c)


def _list_depth(il: dict) -> int:
    """The bits per pixel of the list's image bitmap: its ILC_COLORxx, 4 for ILC_COLOR (Wine's ImageList_Create),
    the screen's for ILC_COLORDDB."""
    from . import gdi32

    ilc = il["flags"] & 0xFE
    return gdi32.SCREEN_DEPTH if ilc == 0xFE else ilc or 4


def _bmp(emu, rows: list, width: int, bpp: int) -> bytes:
    """A bitmap file of rows of (red, green, blue) from the top: BITMAPFILEHEADER, a bottom-up BITMAPINFOHEADER,
    the colour table for 8 bits or fewer (black and white for a mask, else gdi32's default for the depth), the
    pixels."""
    from . import gdi32

    height = len(rows)
    table = gdi32._colour_table(emu, 0, bpp) if bpp <= 8 else []
    stride = ((width * bpp + 31) // 32) * 4
    info = struct.pack("<IiiHHIIiiII", 40, width, height, 1, bpp, 0, stride * height, 0, 0, 0, 0)
    palette = b"".join(bytes((b, g, r, 0)) for r, g, b, *_ in table)
    pixels = gdi32.encode_rows(list(reversed(rows)), width, bpp, table)
    offset = 14 + len(info) + len(palette)
    return struct.pack("<2sIHHI", b"BM", offset + len(pixels), 0, 0, offset) + info + palette + pixels


def _image_rows(il: dict, slots: int) -> tuple:
    """The list's image and mask bitmaps as rows: TILE_COUNT images a row, image i at column i % 4 and row i // 4,
    for `slots` images (the list's capacity, as Wine sizes its bitmaps)."""
    cx, cy = il["cx"], il["cy"]
    height = max(1, (slots + TILE_COUNT - 1) // TILE_COUNT) * cy
    image = [[(0, 0, 0)] * (cx * TILE_COUNT) for _ in range(height)]
    mask = [[(0, 0, 0)] * (cx * TILE_COUNT) for _ in range(height)]
    for i, entry in enumerate(il["images"]):
        left, top = (i % TILE_COUNT) * cx, (i // TILE_COUNT) * cy
        for y, row in enumerate(entry.get("rows", [])[:cy]):
            image[top + y][left:left + cx] = row[:cx]
        for y, row in enumerate(entry.get("mask_rows", [])[:cy]):
            mask[top + y][left:left + cx] = [(255, 255, 255) if m else (0, 0, 0) for m in row[:cx]]
    return image, mask


def _stream(emu, p_stream, method, *args):
    from .mapi import call_method

    return call_method(emu, p_stream, "IStream", method, *args)


@api("ImageList_Write", 2)
def ImageList_Write(emu, handle, p_stream):
    il = _list(emu, handle)
    if il is None:
        return 0
    count = len(il["images"])
    grow = max(il["grow"], 4)
    head = struct.pack("<HHHHHHHI", IL_MAGIC, IL_VERSION, count, count + grow, grow, il["cx"], il["cy"],
                       il["bk"]) + struct.pack("<H", il["flags"]) + struct.pack("<4h", *il["overlays"][:4])
    width = il["cx"] * TILE_COUNT
    image, mask = _image_rows(il, count + grow)
    data = head + _bmp(emu, image, width, _list_depth(il))
    if il["flags"] & ILC_MASK:
        data += _bmp(emu, mask, width, 1)
    buf = emu.alloc_bytes(data)
    return 1 if not _stream(emu, p_stream, "Write", buf, len(data), 0) & 0x80000000 else 0


def _read_exact(emu, p_stream, n: int) -> Optional[bytes]:
    buf, got = emu.alloc(n), emu.alloc(4)
    if _stream(emu, p_stream, "Read", buf, n, got) & 0x80000000 or emu.u32(got) != n:
        return None
    return bytes(emu.read(buf, n))


def _read_bmp(emu, p_stream) -> Optional[list]:
    """A bitmap file from the stream, as rows of (red, green, blue) from the top; None if there is none."""
    from . import gdi32

    head = _read_exact(emu, p_stream, 14)
    if head is None or head[:2] != b"BM":
        return None
    size = struct.unpack_from("<I", head, 2)[0]
    rest = _read_exact(emu, p_stream, size - 14)
    if rest is None:
        return None
    rows = gdi32.dib_rows(rest)
    return list(reversed(rows)) if gdi32._header(rest)[2] > 0 else rows


@api("ImageList_Read", 1)
def ImageList_Read(emu, p_stream):
    head = _read_exact(emu, p_stream, 28)
    if head is None:
        return 0
    magic, version, count, maximum, grow, cx, cy, bk = struct.unpack_from("<HHHHHHHI", head, 0)
    flags = struct.unpack_from("<H", head, 18)[0]
    overlays = struct.unpack_from("<4h", head, 20)
    if magic != IL_MAGIC or version != IL_VERSION:
        return 0
    image = _read_bmp(emu, p_stream)
    mask = _read_bmp(emu, p_stream) if flags & ILC_MASK and image is not None else None
    if image is None or (flags & ILC_MASK and mask is None):
        return 0
    handle = create_list(emu, cx, cy, flags, maximum, grow)
    il = _list(emu, handle)
    il["bk"], il["overlays"][:4] = bk, list(overlays)
    il["images"] = []
    for i in range(count):
        left, top = (i % TILE_COUNT) * cx, (i // TILE_COUNT) * cy
        rows = [list(row[left:left + cx]) for row in image[top:top + cy]]
        masks = [[c == (255, 255, 255) for c in row[left:left + cx]] for row in (mask or [])[top:top + cy]]
        il["images"].append({"blank": True, "rows": rows, "mask_rows": masks or [[False] * cx for _ in rows]})
    return handle


# ----- toolbars and the ordinal-only exports ----------------------------------------------------------------------

TB_BUTTONSTRUCTSIZE, TB_ADDBITMAP, TB_ADDBUTTONSA = 0x41E, 0x413, 0x414
WM_NOTIFY = 0x4E


@api("CreateToolbarEx", 13)
def CreateToolbarEx(emu, parent, style, ident, n_bitmaps, inst, bitmap_id, p_buttons, n_buttons,
                    dx_button, dy_button, dx_bitmap, dy_bitmap, struct_size):
    """A ToolbarWindow32 child, given its bitmap and buttons as Windows' CreateToolbarEx gives them."""
    from . import user32

    name = emu.alloc_bytes(b"ToolbarWindow32\0")
    hwnd = user32.create_window(emu, 0, name, 0, style, 0, 0, 100, 30, parent, ident, inst, 0)
    if not hwnd:
        return 0
    bar = emu.state.setdefault("toolbars", {}).setdefault(hwnd, {"bitmaps": [], "buttons": []})
    bar["bitmaps"].append((inst, bitmap_id, n_bitmaps))
    size = struct_size or 20
    for i in range(n_buttons):
        bar["buttons"].append(bytes(emu.read(p_buttons + size * i, size)))
    return hwnd


@api("COMCTL32#17", 0)
def InitCommonControls(emu):
    return 0


HANDLERS["InitCommonControls"] = HANDLERS["COMCTL32#17"]


@api("InitCommonControlsEx", 1)
def InitCommonControlsEx(emu, p):
    return 1


@api("COMCTL32#341", 4)
def SendNotify(emu, hwnd_to, hwnd_from, code, p_header):
    """Send WM_NOTIFY: the header gets the sender, its control ID and the code; with no window to send to,
    the sender's parent gets it."""
    from . import user32

    wins = user32.windows(emu)
    sender = wins.get(hwnd_from)
    ident = sender.menu if sender is not None else 0
    if not hwnd_to and sender is not None:
        hwnd_to = sender.parent
    if not p_header:
        p_header = emu.alloc(12)
    emu.write(p_header, struct.pack("<III", hwnd_from, ident, code))
    return user32.send(emu, hwnd_to, WM_NOTIFY, ident, p_header)


@api("COMCTL32#5", 4)
def DrawStatusTextA(emu, hdc, p_rect, p_text, flags):
    from . import gdi32

    rect = struct.unpack("<4i", emu.read(p_rect, 16)) if p_rect else (0, 0, 0, 0)
    text = emu.cstr(p_text).decode("cp1252") if p_text else ""
    gdi32._log(emu, "DrawStatusText", hdc, rect, text, flags)
    return 0


HANDLERS["DrawStatusTextA"] = HANDLERS["COMCTL32#5"]


@api("COMCTL32#6", 4)
def CreateStatusWindowA(emu, style, p_text, parent, ident):
    """A status bar (msctls_statusbar32) child of `parent` with control ID `ident`, as Wine's CreateStatusWindowA
    makes it: CreateWindow with the class, the text and the style, CW_USEDEFAULT for its place and size."""
    from . import user32

    name = emu.alloc_bytes(b"msctls_statusbar32\0")
    default = user32.CW_USEDEFAULT
    return user32.create_window(emu, 0, name, p_text, style, default, default, default, default, parent, ident, 0, 0)


HANDLERS["CreateStatusWindowA"] = HANDLERS["COMCTL32#6"]


@api("COMCTL32#8", 5)
def CreateMappedBitmap(emu, inst, ident, flags, p_map, n_maps):
    """The bitmap resource with some of its colours replaced; the colours are kept in the bitmap's data."""
    from . import gdi32, user32

    bitmap = user32.load_bitmap_resource(emu, inst, ident)
    o = gdi32.obj(emu, bitmap)
    if o is not None and p_map and n_maps:
        o.data["colour_map"] = [struct.unpack("<II", emu.read(p_map + 8 * i, 8)) for i in range(n_maps)]
    return bitmap


HANDLERS["CreateMappedBitmap"] = HANDLERS["COMCTL32#8"]


@api("COMCTL32#16", 12)
def CreateUpDownControl(emu, style, x, y, cx, cy, parent, ident, inst, buddy, upper, lower, pos):
    from . import user32

    name = emu.alloc_bytes(b"msctls_updown32\0")
    hwnd = user32.create_window(emu, 0, name, 0, style, x, y, cx, cy, parent, ident, inst, 0)
    if hwnd:
        emu.state.setdefault("updowns", {})[hwnd] = {"buddy": buddy, "range": (_signed(lower), _signed(upper)),
                                                     "pos": _signed(pos)}
    return hwnd


HANDLERS["CreateUpDownControl"] = HANDLERS["COMCTL32#16"]
