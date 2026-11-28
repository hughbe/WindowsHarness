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
from dataclasses import dataclass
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


@lru_cache(maxsize=None)
def face(name: str, bold: bool = False, italic: bool = False) -> Face:
    """The face Windows would pick for a LOGFONT face name, weight and italic flag."""
    key = (name or "").strip().upper()
    family = next((f for f in FAMILIES if f.upper() == key), None)
    if family is None:
        family = "Courier New" if key in FIXED else "Arial"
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
    return sum(char_width(f, m, b) + extra for b in text)


def families() -> List[str]:
    return [name for name in FAMILIES if _path(name, False, False)]
