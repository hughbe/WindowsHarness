"""COMCTL32's status bar (msctls_statusbar32): the parts it is divided into and the text of each, as Wine's
dlls/comctl32/status.c keeps them, following Microsoft's "Status Bars" reference for each message.

A new status bar has one part, reaching to its right edge (its right edge -1), whose text is the window's name.
SB_SETPARTS divides it (each part's right edge, -1 for the last reaching the edge), keeping the texts of the parts
that are still there; SB_GETPARTS gives the number of parts and their right edges. SB_SETTEXT sets a part's text and
drawing style (the high byte of wParam: SBT_NOBORDERS, SBT_POPOUT, SBT_RTLREADING, SBT_OWNERDRAW, whose text is the
program's own value, kept as it is); part 255 (SB_SIMPLEID) is the single part shown in simple mode (SB_SIMPLE).
SB_GETTEXT and SB_GETTEXTLENGTH give its length in the low word and its style in the high word. WM_SETTEXT,
WM_GETTEXT and WM_GETTEXTLENGTH are part 0's text.

Nothing is drawn, and the ANSI messages are modelled (the W forms are not)."""

from __future__ import annotations

import struct

CLASS = "MSCTLS_STATUSBAR32"

SB_SETTEXTA, SB_GETTEXTA, SB_GETTEXTLENGTHA, SB_SETPARTS = 0x401, 0x402, 0x403, 0x404
SB_GETPARTS, SB_GETBORDERS, SB_SIMPLE, SB_ISSIMPLE, SB_SETICON, SB_GETICON = 0x406, 0x407, 0x409, 0x40E, 0x40F, 0x414
SB_SIMPLEID = 0xFF
SBT_OWNERDRAW = 0x1000
SBN_SIMPLEMODECHANGE = -880
# Wine's HORZ_BORDER, VERT_BORDER and HORZ_GAP: the widths SB_GETBORDERS gives
HORZ_BORDER, VERT_BORDER, HORZ_GAP = 0, 2, 2

WM_CREATE, WM_SETTEXT, WM_GETTEXT, WM_GETTEXTLENGTH, WM_NOTIFY = 0x0001, 0x000C, 0x000D, 0x000E, 0x004E


class Part:
    def __init__(self, right: int = -1, text: bytes = b"", style: int = 0, value: int = 0):
        self.right, self.text, self.style, self.value = right, text, style, value


def bar(win) -> dict:
    """The status bar's parts: {"parts": [Part], "simple_part": Part, "simple": bool, "icons": {part: icon}}."""
    found = win.__dict__.get("statusbar")
    if found is None:
        found = win.__dict__["statusbar"] = {"parts": [Part(text=win.text)], "simple_part": Part(), "simple": False,
                                             "icons": {}}
    return found


def _part(state: dict, index: int):
    if index == SB_SIMPLEID:
        return state["simple_part"]
    return state["parts"][index] if index < len(state["parts"]) else None


def _length_and_style(part: Part) -> int:
    length = 0 if part.style & SBT_OWNERDRAW else len(part.text)
    return (part.style << 16 | length) & 0xFFFFFFFF


def statusbar_proc(emu, win, msg, wparam, lparam):
    from . import user32

    state = bar(win)
    if msg == WM_CREATE:
        return 0
    if msg == SB_SETTEXTA:
        part = _part(state, wparam & 0xFF)
        if part is None:
            return 0
        part.style = wparam & 0xFF00
        if part.style & SBT_OWNERDRAW:
            part.value, part.text = lparam, b""
        else:
            part.text = emu.cstr(lparam) if lparam else b""
        return 1
    if msg in (SB_GETTEXTA, SB_GETTEXTLENGTHA):
        part = _part(state, wparam & 0xFF)
        if part is None:
            return 0
        if msg == SB_GETTEXTA and part.style & SBT_OWNERDRAW:
            return part.value
        if msg == SB_GETTEXTA and lparam and part.text:
            emu.write(lparam, part.text + b"\0")
        return _length_and_style(part)
    if msg == SB_SETPARTS:
        count = wparam
        if not count or count > 256 or not lparam:
            return 0
        edges = struct.unpack(f"<{count}i", emu.read(lparam, 4 * count))
        parts = state["parts"][:count] + [Part() for _ in range(count - len(state["parts"]))]
        for part, right in zip(parts, edges):
            part.right = right
        state["parts"], state["simple"] = parts, False
        return 1
    if msg == SB_GETPARTS:
        if lparam:
            for i, part in enumerate(state["parts"][:wparam]):
                emu.write(lparam + 4 * i, struct.pack("<i", part.right))
        return len(state["parts"])
    if msg == SB_GETBORDERS:
        if not lparam:
            return 0
        emu.write(lparam, struct.pack("<3i", HORZ_BORDER, VERT_BORDER, HORZ_GAP))
        return 1
    if msg == SB_SIMPLE:
        state["simple"] = bool(wparam)
        header = emu.alloc_bytes(struct.pack("<IIi", win.hwnd, user32.GetDlgCtrlID(emu, win.hwnd),
                                             SBN_SIMPLEMODECHANGE))
        user32.send(emu, win.parent, WM_NOTIFY, user32.GetDlgCtrlID(emu, win.hwnd), header)
        return 1
    if msg == SB_ISSIMPLE:
        return int(state["simple"])
    if msg == SB_SETICON:
        state["icons"][wparam] = lparam
        return 1
    if msg == SB_GETICON:
        return state["icons"].get(wparam, 0)
    if msg == WM_SETTEXT:
        state["parts"][0].text = emu.cstr(lparam) if lparam else b""
        win.text = state["parts"][0].text
        return 1
    if msg == WM_GETTEXTLENGTH:
        return len(state["parts"][0].text)
    if msg == WM_GETTEXT:
        text = state["parts"][0].text
        if not text or not wparam:
            return 0
        text = text[:wparam - 1]
        emu.write(lparam, text + b"\0")
        return len(text)
    return user32.default_proc(emu, win.hwnd, msg, wparam, lparam)
