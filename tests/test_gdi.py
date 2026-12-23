"""GDI's mapping of logical to device units, which rounds as Windows does, and how a hook tells a metafile DC from a
screen DC."""

import struct

import pytest

from windowsharness import gdi16, gdi32
from windowsharness.emu import Emulator
from windowsharness.winapi import HANDLERS

MM_TEXT, MM_LOENGLISH, MM_ISOTROPIC, MM_ANISOTROPIC = 1, 4, 7, 8


@pytest.fixture(scope="module")
def emu():
    return Emulator()


def call(emu, name, *args):
    """A handler called as the program calls it, with each argument a 32-bit word."""
    return HANDLERS[name][0](emu, *(a & 0xFFFFFFFF for a in args))


def mapped_dc(emu, mode, window_ext=None, viewport_ext=None, window_org=(0, 0), viewport_org=(0, 0)):
    hdc = call(emu, "CreateCompatibleDC", 0)
    call(emu, "SetMapMode", hdc, mode)
    if window_ext:
        call(emu, "SetWindowExtEx", hdc, *window_ext, 0)
    if viewport_ext:
        call(emu, "SetViewportExtEx", hdc, *viewport_ext, 0)
    call(emu, "SetWindowOrgEx", hdc, *window_org, 0)
    call(emu, "SetViewportOrgEx", hdc, *viewport_org, 0)
    return hdc


def convert(emu, name, hdc, points):
    """Points through LPtoDP or DPtoLP, as the program would call it."""
    flat = [v for p in points for v in p]
    p = emu.alloc_bytes(struct.pack(f"<{len(flat)}i", *flat))
    assert call(emu, name, hdc, p, len(points)) == 1
    out = struct.unpack(f"<{len(flat)}i", emu.read(p, 4 * len(flat)))
    return [tuple(out[i:i + 2]) for i in range(0, len(out), 2)]


def test_lp_to_dp_rounds_to_the_nearest_device_unit_a_half_up(emu):
    """Two logical units to a device unit: Wine's lp_to_dp maps with floating point and rounds with GDI_ROUND,
    floor(value + 0.5), so -1.5 goes to -1 and 0.5 to 1. Floor division gave -2 and 0."""
    hdc = mapped_dc(emu, MM_ANISOTROPIC, (2, 2), (1, 1))
    xs = range(-3, 4)
    assert [x for x, _ in convert(emu, "LPtoDP", hdc, [(x, x) for x in xs])] == [-1, -1, 0, 0, 1, 1, 2]


def test_lp_to_dp_rounds_from_the_window_origin(emu):
    """The point is measured from the window origin before it is scaled, so with half a device unit to a logical
    unit, one logical unit spans a device unit from an even offset and none from an odd one, on Windows too. Floor
    division had it the other way round."""
    even = mapped_dc(emu, MM_ANISOTROPIC, (2, 2), (1, 1), window_org=(0, 0))
    odd = mapped_dc(emu, MM_ANISOTROPIC, (2, 2), (1, 1), window_org=(-1, -1))
    assert convert(emu, "LPtoDP", even, [(0, 0), (1, 1)]) == [(0, 0), (1, 1)]
    assert convert(emu, "LPtoDP", odd, [(0, 0), (1, 1)]) == [(1, 1), (1, 1)]


def test_lp_to_dp_adds_the_viewport_origin_after_rounding(emu):
    hdc = mapped_dc(emu, MM_ANISOTROPIC, (2, 2), (1, 1), window_org=(10, 20), viewport_org=(100, 200))
    assert convert(emu, "LPtoDP", hdc, [(11, 19), (13, 23)]) == [(101, 200), (102, 202)]


def test_lp_to_dp_rounds_in_a_metric_mode_with_y_up(emu):
    """MM_LOENGLISH maps 100 logical units to 96 device units, y up: 0.96 rounds to 1 and -0.96 to -1 (floor
    division gave 0 for x = 1 and y = -1)."""
    hdc = mapped_dc(emu, MM_LOENGLISH)
    assert convert(emu, "LPtoDP", hdc, [(1, 1), (-1, -1), (51, 51)]) == [(1, -1), (-1, 1), (49, -49)]


def test_lp_to_dp_rounds_in_isotropic_mode(emu):
    hdc = mapped_dc(emu, MM_ISOTROPIC, (3, 3), (2, 2))
    assert convert(emu, "LPtoDP", hdc, [(1, 1), (-1, -1), (2, 2)]) == [(1, 1), (-1, -1), (1, 1)]


def test_lp_to_dp_is_exact_for_large_coordinates(emu):
    """Worked in integers: a double would lose the half at this size."""
    hdc = mapped_dc(emu, MM_ANISOTROPIC, (2, 2), (1, 1))
    assert convert(emu, "LPtoDP", hdc, [(2 ** 30 + 1, -(2 ** 30) - 1)]) == [(2 ** 29 + 1, -(2 ** 29))]


def test_dp_to_lp_rounds_to_the_nearest_logical_unit_a_half_up(emu):
    hdc = mapped_dc(emu, MM_ANISOTROPIC, (1, 1), (2, 2), window_org=(5, 5))
    assert [x for x, _ in convert(emu, "DPtoLP", hdc, [(x, x) for x in (-3, -1, 1, 3)])] == [4, 5, 6, 7]


def test_mm_text_only_shifts(emu):
    hdc = mapped_dc(emu, MM_TEXT, window_org=(3, 4), viewport_org=(10, 20))
    assert convert(emu, "LPtoDP", hdc, [(5, 5)]) == [(12, 21)]
    assert convert(emu, "DPtoLP", hdc, [(12, 21)]) == [(5, 5)]


def test_a_clip_rectangle_is_rounded_into_device_units(emu):
    """IntersectClipRect fixes the clip in device units as LPtoDP maps its corners."""
    hdc = mapped_dc(emu, MM_ANISOTROPIC, (2, 2), (1, 1))
    assert call(emu, "IntersectClipRect", hdc, 1, 1, 3, 3) == 2
    assert gdi32.dc(emu, hdc).clip == [1, 1, 2, 2]


def test_scaling_an_extent_truncates_toward_zero(emu):
    """ScaleViewportExtEx divides as C does: -97 / 3 is -32, where floor division gave -33."""
    hdc = mapped_dc(emu, MM_ANISOTROPIC, (1, 1), (-97, 97))
    assert call(emu, "ScaleViewportExtEx", hdc, 1, 3, 1, 3, 0) == 1
    assert gdi32.dc(emu, hdc).viewport_ext == [-32, 32]


def test_a_hook_tells_a_metafile_dc_from_a_screen_dc(emu):
    """A program may paint a window while it records a metafile. A hook on a drawing call asks whether its DC is a
    metafile DC open now; a closed metafile's DC no longer is one."""
    screen = call(emu, "CreateCompatibleDC", 0)
    wmf = call(emu, "CreateMetaFileA", 0)
    emf = call(emu, "CreateEnhMetaFileA", 0, 0, 0, 0)
    assert gdi32.metafile_dcs(emu) >= {wmf, emf}
    assert screen not in gdi32.metafile_dcs(emu)

    heard = []
    move_to = HANDLERS["MoveToEx"][0]

    def hook(emu, hdc, *args):
        heard.append((hdc, gdi32.is_metafile(emu, hdc)))
        return move_to(emu, hdc, *args)


    for hdc in (screen, wmf, emf):
        hook(emu, hdc, 0, 0, 0)
    assert heard == [(screen, False), (wmf, True), (emf, True)]

    call(emu, "CloseMetaFile", wmf)
    call(emu, "CloseEnhMetaFile", emf)
    assert not gdi32.is_metafile(emu, wmf) and not gdi32.is_metafile(emu, emf)
    assert not {wmf, emf} & gdi32.metafile_dcs(emu)


def test_a_16_bit_metafile_dc_is_a_metafile_dc():
    """gdi16 keeps its DCs where gdi32 does, so the same calls answer for a 16-bit program."""

    class Win16:
        state = {}

    w = Win16()
    screen, wmf = gdi16.new_dc(w), gdi16.new_dc(w, metafile=True)
    assert gdi32.metafile_dcs(w) == {wmf}
    assert gdi32.is_metafile(w, wmf) and not gdi32.is_metafile(w, screen)
    gdi16.release_dc(w, wmf)
    assert gdi32.metafile_dcs(w) == set()


# ----- bitmap pixels -------------------------------------------------------------------------------------------------


def packed_dib(width, height, bpp, table=(), rows=None):
    """A packed DIB, bottom row first; rows are given top first as lists of pixel values (indices or (r, g, b))."""
    stride = ((width * bpp + 31) // 32) * 4
    header = struct.pack("<IiiHHIIiiII", 40, width, height, 1, bpp, 0, stride * height, 0, 0, len(table), 0)
    colours = b"".join(bytes((b, g, r, 0)) for r, g, b in table)
    body = b""
    for row in reversed(rows):
        line = bytearray(stride)
        for x, v in enumerate(row):
            if bpp == 24:
                line[3 * x:3 * x + 3] = bytes((v[2], v[1], v[0]))
            else:
                per = 8 // bpp
                line[x // per] |= v << (8 - bpp * (x % per + 1))
        body += bytes(line)
    return header + colours + body, stride


def get_dib_bits(emu, hdc, bitmap, start, lines, width, height, bpp, usage=0):
    """GetDIBits into a fresh BITMAPINFO and buffer: (return value, header fields, colour table bytes, bits)."""
    info = emu.alloc_bytes(struct.pack("<IiiHHIIiiII", 40, width, height, 1, bpp, 0, 0, 0, 0, 0, 0) + bytes(1024))
    stride = ((width * bpp + 31) // 32) * 4
    bits = emu.alloc_bytes(bytes(stride * lines)) if lines else 0
    ret = call(emu, "GetDIBits", hdc, bitmap, start, lines, bits, info, usage)
    header = struct.unpack("<IiiHHIIiiII", emu.read(info, 40))
    return ret, header, emu.read(info + 40, 1024), emu.read(bits, stride * lines) if lines else b""


RED, GREEN, BLUE, WHITE = (255, 0, 0), (0, 255, 0), (0, 0, 255), (255, 255, 255)


def test_get_dib_bits_describes_a_bitmap_when_asked_for_0_bits(emu):
    hdc = call(emu, "CreateCompatibleDC", 0)
    dib, _ = packed_dib(5, 3, 24, rows=[[RED] * 5] * 3)
    bitmap = gdi32.device_bitmap(emu, dib)
    ret, header, _, _ = get_dib_bits(emu, hdc, bitmap, 0, 0, 0, 0, 0)
    assert ret == 3
    assert header[1:5] == (5, 3, 1, 24) and header[6] == 16 * 3  # rows of 15 bytes padded to 16


def test_get_dib_bits_gives_a_24_bit_bitmap_its_rows_bottom_first(emu):
    hdc = call(emu, "CreateCompatibleDC", 0)
    rows = [[RED, GREEN, BLUE], [WHITE, RED, GREEN], [BLUE, WHITE, RED]]
    dib, stride = packed_dib(3, 3, 24, rows=rows)
    bitmap = gdi32.device_bitmap(emu, dib)
    ret, header, _, bits = get_dib_bits(emu, hdc, bitmap, 0, 3, 3, 3, 24)
    assert (ret, header[6]) == (3, stride * 3)
    assert bits == dib[40:]
    # scan 2 alone is the top row; asking past the top gives only the rows there are
    assert get_dib_bits(emu, hdc, bitmap, 2, 1, 3, 3, 24)[3] == dib[40 + 2 * stride:]
    assert get_dib_bits(emu, hdc, bitmap, 1, 5, 3, 3, 24)[0] == 2


def test_get_dib_bits_of_an_8_bit_bitmap_takes_the_selected_palette(emu):
    """Org Chart's paste (0x460080) selects and realises CF_PALETTE before it asks for 8 bits: the colour table is
    that palette, padded with black, and each pixel the index of its colour in it."""
    table = [(10, 20, 30), (200, 100, 50), (0, 0, 0), (255, 255, 255)]
    rows = [[0, 1, 2, 3], [3, 2, 1, 0]]
    dib, stride = packed_dib(4, 2, 8, table, rows)
    bitmap = gdi32.device_bitmap(emu, dib, depth=8)
    palette = gdi32.new_palette(emu, [c + (0,) for c in table])
    hdc = call(emu, "CreateCompatibleDC", 0)
    call(emu, "SelectPalette", hdc, palette, 0)
    ret, header, colours, bits = get_dib_bits(emu, hdc, bitmap, 0, 2, 4, 2, 8)
    assert ret == 2 and header[4] == 8
    assert colours[:16] == b"".join(bytes((b, g, r, 0)) for r, g, b in table)
    assert colours[16:1024] == bytes(1008)
    assert bits == dib[40 + 16:]


def test_get_dib_bits_with_pal_colors_gives_indices(emu):
    hdc = call(emu, "CreateCompatibleDC", 0)
    dib, _ = packed_dib(2, 1, 24, rows=[[RED, WHITE]])
    _, _, colours, bits = get_dib_bits(emu, hdc, gdi32.device_bitmap(emu, dib), 0, 1, 2, 1, 4, usage=1)
    assert struct.unpack("<16H", colours[:32]) == tuple(range(16))
    assert bits[:1] == bytes((9 << 4 | 15,))  # red and white of the VGA colours


def test_a_monochrome_bitmap_from_create_bitmap_gives_its_bits(emu):
    """CreateBitmap's rows are padded to 2 bytes and top first; GetDIBits pads them to 4 and puts the bottom first,
    with a black and white table."""
    bitmap = call(emu, "CreateBitmap", 16, 2, 1, 1, emu.alloc_bytes(bytes((0xF0, 0x0F, 0xAA, 0x55))))
    hdc = call(emu, "CreateCompatibleDC", 0)
    ret, header, colours, bits = get_dib_bits(emu, hdc, bitmap, 0, 2, 16, 2, 1)
    assert ret == 2
    assert colours[:8] == bytes((0, 0, 0, 0, 255, 255, 255, 0))
    assert bits == bytes((0xAA, 0x55, 0, 0, 0xF0, 0x0F, 0, 0))
    out = emu.alloc_bytes(bytes(4))
    assert call(emu, "GetBitmapBits", bitmap, 4, out) == 4 and emu.read(out, 4) == bytes((0xF0, 0x0F, 0xAA, 0x55))


def test_get_object_gives_a_bitmaps_own_depth(emu):
    """CreateCompatibleBitmap on a memory DC that still holds its first bitmap makes a monochrome bitmap, as on
    Windows; on the screen's DC, one of the screen's 24 bits."""
    memory = call(emu, "CreateCompatibleDC", 0)
    screen = call(emu, "CreateCompatibleDC", 0)
    gdi32.dc(emu, screen).objects.pop(gdi32.OBJ_BITMAP)
    p = emu.alloc_bytes(bytes(24))
    for hdc, depth, width_bytes in ((memory, 1, 2), (screen, 24, 30)):
        call(emu, "GetObjectA", call(emu, "CreateCompatibleBitmap", hdc, 10, 4), 24, p)
        assert struct.unpack("<iiiiHH", emu.read(p, 20)) == (0, 10, 4, width_bytes, 1, depth)


def test_set_dib_bits_then_get_dib_bits_gives_the_rows_back(emu):
    hdc = call(emu, "CreateCompatibleDC", 0)
    gdi32.dc(emu, hdc).objects.pop(gdi32.OBJ_BITMAP)
    bitmap = call(emu, "CreateCompatibleBitmap", hdc, 3, 2)
    dib, stride = packed_dib(3, 2, 24, rows=[[RED, GREEN, BLUE], [WHITE, WHITE, RED]])
    info, bits = emu.alloc_bytes(dib[:40]), emu.alloc_bytes(dib[40:])
    assert call(emu, "SetDIBits", hdc, bitmap, 0, 2, bits, info, 0) == 2
    assert get_dib_bits(emu, hdc, bitmap, 0, 2, 3, 2, 24)[3] == dib[40:]


def test_the_default_palette_has_the_20_static_colours(emu):
    p = emu.alloc_bytes(bytes(80))
    assert call(emu, "GetPaletteEntries", call(emu, "GetStockObject", 15), 0, 20, p) == 20
    entries = [tuple(emu.read(p + 4 * i, 4)) for i in range(20)]
    assert entries[:2] == [(0, 0, 0, 0), (128, 0, 0, 0)] and entries[9] == (166, 202, 240, 0)
    assert entries[19] == (255, 255, 255, 0)


def test_the_clipboard_holds_a_bitmap_and_a_palette_as_handles(emu):
    dib, _ = packed_dib(1, 1, 24, rows=[[RED]])
    bitmap, palette = gdi32.device_bitmap(emu, dib), gdi32.new_palette(emu, [(1, 2, 3, 0)])
    call(emu, "EmptyClipboard")
    assert call(emu, "SetClipboardData", 2, bitmap) == bitmap
    call(emu, "SetClipboardData", 9, palette)
    assert call(emu, "IsClipboardFormatAvailable", 2) and not call(emu, "IsClipboardFormatAvailable", 8)
    assert call(emu, "GetClipboardData", 2) == bitmap and call(emu, "GetClipboardData", 9) == palette
    call(emu, "EmptyClipboard")


# ----- font enumeration -----------------------------------------------------------------------------------------


def enumerated(emu, monkeypatch, name, *args):
    """(face, lfCharSet, script, tmCharSet) for each font a font enumeration passes its callback."""
    seen = []

    def callback(proc, elf, ntm, kind, lparam):
        face = emu.cstr(elf + 28).decode()
        script = emu.cstr(elf + 28 + 32 + 64 + 32).decode()
        seen.append((face, emu.read(elf + 23, 1)[0], script, emu.read(ntm + 52, 1)[0]))
        return 1

    monkeypatch.setattr(emu, "call", callback)
    call(emu, name, *args)
    return seen


def logfont(face=b"", charset=gdi32.DEFAULT_CHARSET):
    return struct.pack("<5i8B", 0, 0, 0, 0, 0, 0, 0, 0, charset, 0, 0, 0, 0) + face.ljust(32, b"\0")


def test_enum_font_families_ex_lists_a_font_once_per_character_set(emu, monkeypatch):
    # Arial's OS/2 table sets the code-page bits for Western to Vietnamese; Windows lists one entry for each
    seen = enumerated(emu, monkeypatch, "EnumFontFamiliesExA", 0, emu.alloc_bytes(logfont(b"Arial")), 0x1000, 0, 0)
    assert [(c, s) for _, c, s, _ in seen] == [
        (0, "Western"), (238, "Central European"), (204, "Cyrillic"), (161, "Greek"), (162, "Turkish"),
        (177, "Hebrew"), (178, "Arabic"), (186, "Baltic"), (163, "Vietnamese")]
    assert all(face == "Arial" and tm == lf for face, lf, _, tm in seen)


def test_enum_font_families_ex_with_a_character_set_lists_the_fonts_that_cover_it(emu, monkeypatch):
    greek = enumerated(emu, monkeypatch, "EnumFontFamiliesExA", 0, emu.alloc_bytes(logfont(charset=161)), 0x1000, 0, 0)
    faces = [face for face, *_ in greek]
    assert "Arial" in faces and "Wingdings" not in faces and len(faces) == len(set(faces))
    assert {c for _, c, _, _ in greek} == {161}
    symbol = enumerated(emu, monkeypatch, "EnumFontFamiliesExA", 0, emu.alloc_bytes(logfont(charset=2)), 0x1000, 0, 0)
    assert [(face, c, s) for face, c, s, _ in symbol] == [("Wingdings", 2, "Symbol")]


def test_enum_fonts_lists_each_face_once(emu, monkeypatch):
    seen = enumerated(emu, monkeypatch, "EnumFontsA", 0, 0, 0x1000, 0)
    faces = [face for face, *_ in seen]
    assert len(faces) == len(set(faces)) and "Arial" in faces
    assert {(face, c) for face, c, _, _ in seen if face in ("Arial", "Wingdings")} == {("Arial", 0), ("Wingdings", 2)}


def test_a_dib_sections_colour_table_is_read_and_set_through_its_dc(emu):
    """GetDIBColorTable and SetDIBColorTable give and take the RGBQUADs of the DIB section selected into the DC, and
    return how many, which stops at the table's end; a DC with no DIB section gives 0."""
    colours = [struct.pack("<4B", i, 2 * i, 3 * i, 0) for i in range(16)]
    info = emu.alloc_bytes(struct.pack("<IiiHHIIiiII", 40, 8, 2, 1, 4, 0, 0, 0, 0, 0, 0) + b"".join(colours))
    hdc = call(emu, "CreateCompatibleDC", 0)
    out = emu.alloc(64)
    assert call(emu, "GetDIBColorTable", hdc, 0, 16, out) == 0
    call(emu, "SelectObject", hdc, call(emu, "CreateDIBSection", hdc, info, 0, 0, 0, 0))
    assert call(emu, "GetDIBColorTable", hdc, 14, 16, out) == 2
    assert emu.read(out, 8) == colours[14] + colours[15]
    white = emu.alloc_bytes(b"\xff\xff\xff\0")
    assert call(emu, "SetDIBColorTable", hdc, 3, 1, white) == 1
    assert call(emu, "GetDIBColorTable", hdc, 2, 3, out) == 3
    assert emu.read(out, 12) == colours[2] + b"\xff\xff\xff\0" + colours[4]


def test_fonts_are_enumerated_with_wide_names(emu):
    """EnumFontFamiliesExW gives an ENUMLOGFONTEXW: a 92-byte LOGFONTW with the face name at 28, then the full name."""
    seen = []
    proc = emu.add_stub("TEST", "FontProc", lambda e, font, metric, kind, param: seen.append(
        (e.read(font + 28, 64).decode("utf-16-le").split("\0")[0], param)) or 1, 4)
    logfont = emu.alloc_bytes(bytes(92))
    emu.write(logfont + 23, b"\1")  # DEFAULT_CHARSET
    hdc = call(emu, "CreateCompatibleDC", 0)
    assert call(emu, "EnumFontFamiliesExW", hdc, logfont, proc, 7, 0) == 1
    narrow = []
    proc_a = emu.add_stub("TEST", "FontProcA", lambda e, font, metric, kind, param: narrow.append(
        e.cstr(font + 28).decode("cp1252")) or 1, 4)
    emu.write(logfont, bytes(60))
    emu.write(logfont + 23, b"\1")
    call(emu, "EnumFontFamiliesExA", hdc, logfont, proc_a, 0, 0)
    assert seen and {name for name, _ in seen} == set(narrow) and {p for _, p in seen} == {7}


def test_a_dc_s_character_set_is_its_font_s(emu):
    """GetTextCharset is GetTextCharsetInfo(hdc, NULL, 0), as Microsoft documents it."""
    hdc = call(emu, "CreateCompatibleDC", 0)
    assert call(emu, "GetTextCharset", hdc) == call(emu, "GetTextCharsetInfo", hdc, 0, 0)


def test_the_world_transform_needs_the_advanced_mode_and_is_the_identity(emu):
    hdc = call(emu, "CreateCompatibleDC", 0)
    identity, moved = (emu.alloc_bytes(struct.pack("<6f", 1, 0, 0, 1, dx, 0)) for dx in (0, 5))
    assert call(emu, "SetWorldTransform", hdc, identity) == 0 == call(emu, "ModifyWorldTransform", hdc, 0, 1)
    assert call(emu, "SetGraphicsMode", hdc, 2) == 1 and call(emu, "SetGraphicsMode", hdc, 2) == 2
    assert call(emu, "SetWorldTransform", hdc, identity) == 1 == call(emu, "ModifyWorldTransform", hdc, 0, 1)
    out = emu.alloc(24)
    assert call(emu, "GetWorldTransform", hdc, out) == 1 and emu.read(out, 24) == emu.read(identity, 24)
    with pytest.raises(NotImplementedError):
        call(emu, "SetWorldTransform", hdc, moved)


def test_gradient_fill_records_each_rectangle_with_its_colours(emu):
    hdc = call(emu, "CreateCompatibleDC", 0)
    vertices = emu.alloc_bytes(struct.pack("<2i4H", 0, 0, 0xFF00, 0, 0, 0) + struct.pack("<2i4H", 9, 5, 0, 0, 0x8000, 0))
    emu.gdi_log.clear()
    assert gdi32.GradientFill(emu, hdc, vertices, 2, emu.alloc_bytes(struct.pack("<2I", 0, 1)), 1, 0) == 1
    [(name, _, args, _)] = emu.gdi_log
    assert (name, args) == ("GradientFill", (0, ((0, 0, (255, 0, 0)), (9, 5, (0, 0, 128)))))
    assert gdi32.GradientFill(emu, hdc, vertices, 2, emu.alloc_bytes(struct.pack("<2I", 0, 2)), 1, 0) == 0


@pytest.mark.parametrize("version, found", [((4, 0, 1381, "", 0), False), ((5, 1, 2600, "", 0), True)])
def test_msimg32_came_after_windows_nt_4(version, found):
    emu = Emulator()
    emu.windows_version = version
    assert bool(HANDLERS["LoadLibraryA"][0](emu, emu.alloc_bytes(b"msimg32.dll\0"))) == found
