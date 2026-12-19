"""Rich Text Format as a plain-text control needs it: text written as RTF by the real Rich Edit 2.0 (from_text), and
the text read back out of RTF (to_text). Formatting is not kept."""

from __future__ import annotations

import functools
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


# Rich Edit 2.0's messages and styles (richedit.h, winuser.h)
WM_SETTEXT, EM_EXLIMITTEXT, EM_SETCHARFORMAT, EM_STREAMOUT = 0x000C, 0x0435, 0x0444, 0x044A
SCF_ALL, SF_RTF = 0x0004, 0x0002
ES_MULTILINE, WS_POPUP = 0x0004, 0x80000000
CFM_BOLD, CFM_ITALIC, CFM_UNDERLINE, CFM_FACE, CFM_SIZE = 0x1, 0x2, 0x4, 0x20000000, 0x80000000

_writers: dict = {}  # an emulator running RICHED20.DLL, by ANSI code page


def charformat(face: str, half_points: int, bold: bool = False, italic: bool = False, underline: bool = False,
               pitch_and_family: int = 0, charset: int = 0) -> bytes:
    """A CHARFORMATA (richedit.h) giving the face, the size (yHeight in twips, ten to a half-point) and bold,
    italic and underline."""
    import struct

    effects = (CFM_BOLD if bold else 0) | (CFM_ITALIC if italic else 0) | (CFM_UNDERLINE if underline else 0)
    return struct.pack("<IIIiiIBB32s2x", 60, CFM_FACE | CFM_SIZE | CFM_BOLD | CFM_ITALIC | CFM_UNDERLINE, effects,
                       half_points * 10, 0, 0, charset, pitch_and_family, face.encode("cp1252"))


def _writer(code_page: int):
    """An emulator with the CD's RICHED20.DLL loaded and its DllMain run, so its window classes are registered: the
    real Rich Edit 2.0, kept for every later from_text in that code page."""
    emu = _writers.get(code_page)
    if emu is None:
        from . import binary, codepages, winapi
        from .emu import Emulator

        emu = Emulator()
        if code_page != 1252:
            codepages.set_ansi_code_page(emu, code_page)
        emu.libraries = {"RICHED20.DLL": binary.path("RICHED20.DLL")}
        if not winapi.load_library_now(emu, "RICHED20.DLL", emu.libraries["RICHED20.DLL"]):
            raise RuntimeError("RICHED20.DLL's DllMain failed")
        emu.rtf_written = []

        def write(emu, cookie, buf, count, p_done):  # the EDITSTREAM callback: it takes all it is given
            emu.rtf_written.append(emu.read(buf, count))
            emu.put_u32(p_done, count)
            return 0

        emu.rtf_callback = emu.add_stub("RTF", "from_text", write, 4)
        _writers[code_page] = emu
    return emu


@functools.lru_cache(maxsize=256)
def from_text(text: bytes, font: Optional[bytes] = None, code_page: int = 1252) -> bytes:
    """Text (paragraphs ending in CR, or CR LF) as RTF, as Rich Edit 2.0 writes it: the CD's RICHED20.DLL is run on
    it, as in a program that keeps its text in a Rich Edit control. A multi-line RichEdit20A control is made
    (ES_MULTILINE), its text limit raised past the text's length (EM_EXLIMITTEXT), the font set on all its text when
    `font` gives a CHARFORMAT (EM_SETCHARFORMAT, SCF_ALL; see charformat), the text set (WM_SETTEXT), and the
    control's RTF streamed out (EM_STREAMOUT, SF_RTF). With no font, the control keeps the font it starts with.
    Every byte comes from RICHED20.DLL, the NUL it writes after the closing brace included. `code_page` is the
    machine's ANSI code page, which the text is in."""
    import struct

    from . import user32

    emu = _writer(code_page)
    hwnd = user32.create_window(emu, 0, emu.alloc_bytes(b"RichEdit20A\0"), emu.alloc_bytes(b"\0"),
                                WS_POPUP | ES_MULTILINE, 0, 0, 400, 300, 0, 0, 0, 0)
    if not hwnd:
        raise RuntimeError("RICHED20.DLL's RichEdit20A window wasn't made")
    emu.rtf_written = []
    try:
        user32.send(emu, hwnd, EM_EXLIMITTEXT, 0, max(len(text) + 1, 32767))
        if font is not None:
            user32.send(emu, hwnd, EM_SETCHARFORMAT, SCF_ALL, emu.alloc_bytes(font))
        user32.send(emu, hwnd, WM_SETTEXT, 0, emu.alloc_bytes(text + b"\0"))
        user32.send(emu, hwnd, EM_STREAMOUT, SF_RTF, emu.alloc_bytes(struct.pack("<III", 0, 0, emu.rtf_callback)))
    finally:
        user32.destroy_window(emu, hwnd)
    return b"".join(emu.rtf_written)
