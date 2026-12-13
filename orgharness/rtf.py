"""Rich Text Format as a plain-text control needs it: writing text in one font as RTF, and reading the text back out
of RTF. Formatting other than the one font is not kept."""

from __future__ import annotations

import re
from typing import Optional

# Destinations whose text is not document text.
_SKIPPED = {b"fonttbl", b"colortbl", b"stylesheet", b"info", b"pict", b"object", b"header", b"footer", b"headerl",
            b"headerr", b"footerl", b"footerr", b"footnote", b"field", b"fldinst", b"xe", b"tc", b"listtable",
            b"listoverridetable", b"revtbl", b"rsidtbl", b"generator", b"themedata", b"colorschememapping",
            b"latentstyles", b"datastore", b"filetbl", b"pntext", b"pntxta", b"pntxtb", b"bkmkstart", b"bkmkend"}
_WORD_TEXT = {b"par": b"\r", b"line": b"\r", b"sect": b"\r", b"page": b"\r", b"tab": b"\t", b"emdash": b"\x97",
              b"endash": b"\x96", b"bullet": b"\x95", b"lquote": b"\x91", b"rquote": b"\x92", b"ldblquote": b"\x93",
              b"rdblquote": b"\x94", b"emspace": b" ", b"enspace": b" ", b"cell": b"\t", b"row": b"\r"}
_TOKEN = re.compile(rb"\\([a-zA-Z]{1,32})(-?\d{1,10})? ?|\\'([0-9a-fA-F]{2})|\\(.)|([{}])|([\r\n]+)|([^\\{}\r\n]+)",
                    re.S)


def to_text(rtf: bytes) -> bytes:
    """The document text of RTF, up to the end of its outermost group, paragraphs ending in CR, in the document's
    ANSI code page. \\uN gives its fallback characters (\\ucN of them, 1 by default) when it is not in the code
    page."""
    out = bytearray()
    stack = []  # (skipping, uc) of the enclosing groups
    skipping, uc, pending_skip = False, 1, 0
    star = False
    for m in _TOKEN.finditer(rtf):
        word, param, hexbyte, symbol, brace, newline, text = m.groups()
        if brace == b"{":
            stack.append((skipping, uc))
            star = False
            continue
        if brace == b"}":
            skipping, uc = stack.pop() if stack else (False, 1)
            if not stack:  # the document's group has closed: what follows (Rich Edit 2.0 ends with CR LF NUL) isn't in it
                break
            continue
        if newline:
            continue
        if pending_skip and (text or hexbyte):
            if text:
                n = min(pending_skip, len(text))
                pending_skip -= n
                text = text[n:]
                if not text:
                    continue
            else:
                pending_skip -= 1
                continue
        if word:
            if word in _SKIPPED or star:
                skipping = True
                star = False
                continue
            if skipping:
                continue
            if word == b"uc" and param is not None:
                uc = int(param)
            elif word == b"u" and param is not None:
                code = int(param) & 0xFFFF
                try:
                    out += chr(code).encode("cp1252")
                except UnicodeEncodeError:
                    out += b"?"
                pending_skip = uc
            elif word in _WORD_TEXT:
                out += _WORD_TEXT[word]
            continue
        if symbol:
            if symbol == b"*":
                star = True
                continue
            if skipping:
                continue
            out += {b"~": b"\xa0", b"_": b"-", b"-": b"", b"\n": b"\r", b"\r": b"\r"}.get(symbol, symbol)
            continue
        if skipping:
            continue
        if hexbyte:
            out += bytes([int(hexbyte, 16)])
        elif text:
            out += text
    return bytes(out)


def _escape(text: bytes) -> bytes:
    out = bytearray()
    for b in text:
        ch = bytes([b])
        if ch in b"\\{}":
            out += b"\\" + ch
        elif ch == b"\t":
            out += b"\\tab "
        elif ch == b"\r":
            out += b"\\par\r\n"
        elif b >= 0x80:
            out += b"\\'%02x" % b
        elif b >= 0x20:
            out += ch
    return bytes(out)


def from_text(text: bytes, face: str = "MS Sans Serif", half_points: int = 20, bold: bool = False,
              italic: bool = False, underline: bool = False, family: str = "fswiss", codepage: int = 1252,
              final_paragraph: bool = True) -> bytes:
    """Text (paragraphs ending in CR) in one font, written as Rich Edit 2.0 writes it: the header, the font and
    colour tables, then the paragraphs. [Inferred: the layout follows Wine's riched20 writer.]"""
    effects = (b"\\b" if bold else b"") + (b"\\i" if italic else b"") + (b"\\ul" if underline else b"")
    body = _escape(text)
    if final_paragraph and not text.endswith(b"\r"):
        body += b"\\par\r\n"
    return (b"{\\rtf1\\ansi\\ansicpg%d\\deff0\\deftab720{\\fonttbl{\\f0\\%s %s;}}\r\n"
            b"{\\colortbl\\red0\\green0\\blue0;}\r\n"
            b"\\pard\\plain\\f0\\fs%d%s " % (codepage, family.encode(), face.encode("cp1252"), half_points, effects)
            + body + b"}")


def face_of(charformat: bytes) -> Optional[tuple]:
    """(face, half-points, bold, italic, underline) from a CHARFORMAT's bytes, for the parts its mask gives."""
    if len(charformat) < 60:
        return None
    import struct

    _, mask, effects, height = struct.unpack_from("<IIIi", charformat)
    face = charformat[26:58].split(b"\0", 1)[0].decode("cp1252") if mask & 0x20000000 else None
    size = height // 10 if mask & 0x80000000 and height > 0 else None  # twips to half-points
    return face, size, bool(effects & mask & 1), bool(effects & mask & 2), bool(effects & mask & 4)
