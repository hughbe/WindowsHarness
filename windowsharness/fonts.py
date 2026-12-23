"""Real font metrics for the emulated GDI.

Text is measured with the metrics of the actual TrueType fonts (the
Microsoft core fonts that ship with macOS), read with fontTools, the way
Windows computes them:

- a negative LOGFONT height is the em size (character height), a positive
  one the cell height (usWinAscent + usWinDescent);
- tmAscent and tmDescent come from usWinAscent and usWinDescent, tmHeight is
  their sum, tmInternalLeading is tmHeight less the em size, and
  tmAveCharWidth comes from xAvgCharWidth;
- each character's width is its advance width scaled to the em size and rounded.

A face that isn't installed is replaced the way Windows would: proportional
faces by Arial, fixed-pitch ones (Courier, Fixedsys, Terminal) by Courier New.
Measurements are in the logical units the program asks in; real GDI rounds
in device pixels, which can differ by a unit.
"""

from __future__ import annotations

import os
from dataclasses import dataclass, field
from functools import lru_cache
from typing import Dict, List, Optional, Tuple

FONT_DIRS = ["/System/Library/Fonts/Supplemental", "/Library/Fonts", "/System/Library/Fonts"]

# Families offered to the program, as Windows 95 with the core fonts would list them.
FAMILIES = {
    "Arial": ("Arial", False),
    "Arial Black": ("Arial Black", False),
    "Arial Narrow": ("Arial Narrow", False),
    "Comic Sans MS": ("Comic Sans MS", False),
    "Courier New": ("Courier New", True),
    "Georgia": ("Georgia", False),
    "Impact": ("Impact", False),
    "Tahoma": ("Tahoma", False),
    "Times New Roman": ("Times New Roman", False),
    "Trebuchet MS": ("Trebuchet MS", False),
    "Verdana": ("Verdana", False),
    "Wingdings": ("Wingdings", False),
}
FIXED = {"COURIER", "COURIER NEW", "FIXEDSYS", "TERMINAL", "LUCIDA CONSOLE"}
STYLE_SUFFIX = {(False, False): "", (True, False): " Bold", (False, True): " Italic", (True, True): " Bold Italic"}


@dataclass
class Face:
    family: str
    fixed: bool
    units_per_em: int
    ascent: int  # usWinAscent
    descent: int  # usWinDescent
    avg_width: int  # xAvgCharWidth
    max_width: int
    weight: int
    widths: Dict[int, int]  # cp1252 byte -> advance width in font units
    default_width: int


def _path(family: str, bold: bool, italic: bool) -> Optional[str]:
    for suffix in (STYLE_SUFFIX[(bold, italic)], STYLE_SUFFIX[(bold, False)], ""):
        for d in FONT_DIRS:
            p = os.path.join(d, f"{family}{suffix}.ttf")
            if os.path.exists(p):
                return p
    return None


def _family(name: str) -> str:
    """The family offered (FAMILIES) that Windows would pick for a LOGFONT face name."""
    key = (name or "").strip().upper()
    family = next((f for f in FAMILIES if f.upper() == key), None)
    return family or ("Courier New" if key in FIXED else "Arial")


@lru_cache(maxsize=16)
def data(name: str, bold: bool, italic: bool, tag: bytes = b"") -> Optional[bytes]:
    """The bytes of the font file face() reads for this face, or of its table `tag`; None if it has no such table."""
    family = _family(name)
    with open(_path(family, bold, italic) or _path("Arial", bold, italic), "rb") as f:
        whole = f.read()
    if not tag:
        return whole
    for i in range(int.from_bytes(whole[4:6], "big")):  # the table directory: tag, checksum, offset, length
        entry = whole[12 + 16 * i:28 + 16 * i]
        if entry[:4] == tag:
            start, size = int.from_bytes(entry[8:12], "big"), int.from_bytes(entry[12:16], "big")
            return whole[start:start + size]
    return None


@lru_cache(maxsize=None)
def face(name: str, bold: bool = False, italic: bool = False) -> Face:
    """The face Windows would pick for a LOGFONT face name, weight and italic flag."""
    family = _family(name)
    path = _path(family, bold, italic) or _path("Arial", bold, italic)
    from fontTools.ttLib import TTFont

    font = TTFont(path, lazy=True)
    os2, head, hhea = font["OS/2"], font["head"], font["hhea"]
    cmap = font.getBestCmap() or {}
    hmtx = font["hmtx"]
    symbol = family == "Wingdings"
    widths = {}
    for byte in range(32, 256):
        try:
            code = ord(bytes([byte]).decode("cp1252"))
        except UnicodeDecodeError:
            continue
        glyph = cmap.get(0xF000 + byte if symbol else code) or cmap.get(code)
        if glyph:
            widths[byte] = hmtx[glyph][0]
    default = widths.get(ord(" "), os2.xAvgCharWidth)
    return Face(family, FAMILIES[family][1], head.unitsPerEm, os2.usWinAscent, os2.usWinDescent,
                os2.xAvgCharWidth, hhea.advanceWidthMax, 700 if bold else 400, widths, default)


@lru_cache(maxsize=None)
def outline(name: str, bold: bool = False, italic: bool = False) -> dict:
    """What GDI's GetOutlineTextMetrics reports for the face `face()` picks, in font units, from its tables: OS/2's
    selection, embedding, typographic, cap, x-height, subscript, superscript and strikeout values; post's italic
    angle and underline; head's units, box and smallest size; hhea's caret slope and Macintosh metrics; and the name
    table's family (1), style (2), unique (3) and full (4) names."""
    f = face(name, bold, italic)
    from fontTools.ttLib import TTFont

    font = TTFont(_path(f.family, bold, italic) or _path("Arial", bold, italic), lazy=True)
    os2, post, head, hhea, names = font["OS/2"], font["post"], font["head"], font["hhea"], font["name"]

    def text(ident):
        record = names.getName(ident, 3, 1, 0x409) or names.getName(ident, 1, 0, 0)
        return record.toUnicode() if record else ""

    return {"selection": os2.fsSelection, "type": os2.fsType, "slope_rise": hhea.caretSlopeRise,
            "slope_run": hhea.caretSlopeRun, "italic_angle": round(post.italicAngle * 10),
            "ascent": os2.sTypoAscender, "descent": os2.sTypoDescender, "line_gap": os2.sTypoLineGap,
            "cap_height": getattr(os2, "sCapHeight", 0), "x_height": getattr(os2, "sxHeight", 0),
            "box": (head.xMin, head.yMax, head.xMax, head.yMin), "mac_ascent": hhea.ascent,
            "mac_descent": hhea.descent, "mac_line_gap": hhea.lineGap, "min_ppem": head.lowestRecPPEM,
            "subscript": (os2.ySubscriptXSize, os2.ySubscriptYSize, os2.ySubscriptXOffset, os2.ySubscriptYOffset),
            "superscript": (os2.ySuperscriptXSize, os2.ySuperscriptYSize, os2.ySuperscriptXOffset,
                            os2.ySuperscriptYOffset),
            "strikeout": (os2.yStrikeoutSize, os2.yStrikeoutPosition),
            "underscore": (post.underlineThickness, post.underlinePosition),
            "names": (text(1), text(4), text(2), text(3))}


@dataclass
class Metrics:
    height: int
    ascent: int
    descent: int
    internal_leading: int
    external_leading: int
    ave_width: int
    max_width: int
    em: float  # the em size in logical units
    advances: Optional[List[int]] = field(default=None, repr=False, compare=False)  # each byte's width (text_width)


MAX_HEIGHT = 16384  # GDI's largest font height


def metrics(f: Face, lf_height: int) -> Metrics:
    cell_units = f.ascent + f.descent
    lf_height = max(-MAX_HEIGHT, min(MAX_HEIGHT, lf_height))
    if lf_height < 0:
        em = -lf_height
    elif lf_height > 0:
        em = lf_height * f.units_per_em / cell_units
    else:
        em = 12 * 96 / 72  # the default: 12 point at 96 dpi
    scale = em / f.units_per_em
    ascent = round(f.ascent * scale)
    descent = round(f.descent * scale)
    height = ascent + descent
    return Metrics(height, ascent, descent, max(0, height - round(em)), 0,
                   max(1, round(f.avg_width * scale)), max(1, round(f.max_width * scale)), em)


def char_width(f: Face, m: Metrics, byte: int) -> int:
    return round(f.widths.get(byte, f.default_width) * m.em / f.units_per_em)


def text_width(f: Face, m: Metrics, text: bytes, extra: int = 0) -> int:
    if m.advances is None:
        m.advances = [char_width(f, m, b) for b in range(256)]
    return sum(map(m.advances.__getitem__, text)) + extra * len(text)


def families() -> List[str]:
    return [name for name in FAMILIES if _path(name, False, False)]


# The character sets Windows maps the code-page bits of a font's OS/2 table (ulCodePageRange1) to, and the script
# name EnumFontFamiliesEx reports for each: bit -> (lfCharSet, elfScript). Bits 29 and 30 (Macintosh, OEM) have none.
CODE_PAGE_CHARSETS = {
    0: (0, "Western"), 1: (238, "Central European"), 2: (204, "Cyrillic"), 3: (161, "Greek"), 4: (162, "Turkish"),
    5: (177, "Hebrew"), 6: (178, "Arabic"), 7: (186, "Baltic"), 8: (163, "Vietnamese"), 16: (222, "Thai"),
    17: (128, "Japanese"), 18: (134, "CHINESE_GB2312"), 19: (129, "Hangul"), 20: (136, "CHINESE_BIG5"),
    21: (130, "Johab"), 31: (2, "Symbol"),
}


@lru_cache(maxsize=None)
def charsets(family: str) -> List[Tuple[int, str]]:
    """The character sets a family covers, as Windows lists them to EnumFontFamiliesEx with DEFAULT_CHARSET: one
    for each code-page bit of its OS/2 table, lowest bit first (Wine's order). A font with none set is Western."""
    from fontTools.ttLib import TTFont

    path = _path(family, False, False)
    bits = getattr(TTFont(path, lazy=True)["OS/2"], "ulCodePageRange1", 0) if path else 0
    found = [CODE_PAGE_CHARSETS[b] for b in sorted(CODE_PAGE_CHARSETS) if bits >> b & 1]
    return found or [(0, "Western")]
