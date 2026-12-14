"""COMCTL32's tooltip control (tooltips_class32), as comctl32 4.7x behaves on Windows NT 4.0.

A program registers tools (TTM_ADDTOOL): a window (TTF_IDISHWND, uId its handle) or a rectangle in a window's client
area (uId the program's own number). Windows sends mouse messages to the window under the mouse, not to the tooltip,
so they reach it relayed: by the program (TTM_RELAYEVENT, with an MSG) or by the tooltip itself, which subclasses the
tool's window when the tool has TTF_SUBCLASS. From the relayed messages the tooltip works out which tool the mouse
is on and keeps three delays [Microsoft, "About Tooltip Controls" and TTM_SETDELAYTIME]:
- the initial delay: the mouse comes onto a tool and stays that long, and the tip appears;
- the reshow delay: the mouse moves from one tool to another, and the next tip appears after that long;
- the autopop delay: a tip that long on screen is hidden.
By default they are the double-click time, ten times it and a fifth of it (500, 5000 and 100 ms).

When the initial (or reshow) timer runs out, the tooltip looks where the mouse is now (GetCursorPos, then
TTM_WINDOWFROMPOINT sent to itself, so a subclass can choose the window) and shows the tip only if it is still on
the same tool and, without TTS_ALWAYSTIP, that tool's window is in the active window. To show it, it gets the text
(asking the tool's window with TTN_GETDISPINFO, also called TTN_NEEDTEXT, when the text is LPSTR_TEXTCALLBACK),
shows nothing for an empty text, tells the tool's window TTN_SHOW, and puts the tip below the mouse (or centred below
the tool, TTF_CENTERTIP), topmost and not activated. A relayed button press or release, the mouse leaving the tool,
the mouse moving onto the tip itself, TTM_POP, TTM_ACTIVATE(FALSE) or the autopop delay hide it, with TTN_POP first.

The notifications go to the tool's window (TOOLINFO.hwnd), with NMHDR.idFrom the tool's uId: Microsoft's TOOLINFO
page says TTN_GETDISPINFO goes there, and the overview's "owner window" for TTN_SHOW and TTN_POP is that window in
Wine's tooltips.c, which this follows for the details the documentation leaves open: the timer sequence (a
leave-check timer while a tip shows), the tip 20 pixels below the cursor or 2 below a centred tool, and the text
size plus 4 pixels and the margins.

The ANSI messages are modelled (the W forms are not)."""

from __future__ import annotations

import struct
from dataclasses import dataclass
from typing import List, Optional, Tuple

CLASS = "TOOLTIPS_CLASS32"

TTM_ACTIVATE, TTM_SETDELAYTIME, TTM_ADDTOOLA, TTM_DELTOOLA = 0x401, 0x403, 0x404, 0x405
TTM_NEWTOOLRECTA, TTM_RELAYEVENT, TTM_GETTOOLINFOA, TTM_SETTOOLINFOA = 0x406, 0x407, 0x408, 0x409
TTM_HITTESTA, TTM_GETTEXTA, TTM_UPDATETIPTEXTA, TTM_GETTOOLCOUNT = 0x40A, 0x40B, 0x40C, 0x40D
TTM_ENUMTOOLSA, TTM_GETCURRENTTOOLA, TTM_WINDOWFROMPOINT = 0x40E, 0x40F, 0x410
TTM_SETTIPBKCOLOR, TTM_SETTIPTEXTCOLOR, TTM_GETDELAYTIME = 0x413, 0x414, 0x415
TTM_GETTIPBKCOLOR, TTM_GETTIPTEXTCOLOR, TTM_SETMAXTIPWIDTH, TTM_GETMAXTIPWIDTH = 0x416, 0x417, 0x418, 0x419
TTM_SETMARGIN, TTM_GETMARGIN, TTM_POP, TTM_UPDATE = 0x41A, 0x41B, 0x41C, 0x41D

TTS_ALWAYSTIP, TTS_NOPREFIX = 0x01, 0x02
TTF_IDISHWND, TTF_CENTERTIP, TTF_RTLREADING, TTF_SUBCLASS = 0x0001, 0x0002, 0x0004, 0x0010
TTF_TRACK, TTF_ABSOLUTE, TTF_TRANSPARENT, TTF_DI_SETITEM = 0x0020, 0x0080, 0x0100, 0x8000
TTDT_AUTOMATIC, TTDT_RESHOW, TTDT_AUTOPOP, TTDT_INITIAL = 0, 1, 2, 3
TTN_GETDISPINFOA = TTN_NEEDTEXTA = -520
TTN_SHOW, TTN_POP = -521, -522
LPSTR_TEXTCALLBACK = 0xFFFFFFFF

TOOLINFO_V1, TOOLINFO_V2 = 0x28, 0x2C  # cbSize without lParam (before 4.70), and with it
NMTTDISPINFO_SIZE = 0x6C  # NMHDR, lpszText, szText[80], hinst, uFlags, lParam
INFOTIPSIZE = 1024  # the longest text the control keeps [Wine]
TIMER_SHOW, TIMER_POP, TIMER_LEAVE = 1, 2, 3  # the control's own timers [Wine's ID_TIMERSHOW, ID_TIMERPOP, ...]

WM_NOTIFY, WM_TIMER, WM_PAINT, WM_SETFONT, WM_GETFONT = 0x004E, 0x0113, 0x000F, 0x0030, 0x0031
WM_NCHITTEST, WM_WININICHANGE, WM_DESTROY, WM_CREATE = 0x0084, 0x001A, 0x0002, 0x0001
WM_MOUSEMOVE, WM_NCMOUSEMOVE = 0x0200, 0x00A0
BUTTONS = (0x0201, 0x0202, 0x0204, 0x0205, 0x0207, 0x0208)  # L, R and M button down and up
RELAYED = (WM_MOUSEMOVE, WM_NCMOUSEMOVE) + BUTTONS  # what TTM_RELAYEVENT handles; the rest it ignores
MOUSE_MESSAGES = range(0x0200, 0x020A)
WS_POPUP, WS_CHILD, WS_EX_TOOLWINDOW = 0x80000000, 0x40000000, 0x80
HWND_TOP, HWND_TOPMOST = 0, 0xFFFFFFFF
SWP_NOSIZE, SWP_NOMOVE, SWP_NOZORDER, SWP_NOACTIVATE = 0x1, 0x2, 0x4, 0x10
SWP_SHOWWINDOW, SWP_HIDEWINDOW = 0x40, 0x80
HTTRANSPARENT = 0xFFFFFFFF
COLOR_INFOTEXT, COLOR_INFOBK = 23, 24
DT_SINGLELINE, DT_WORDBREAK, DT_NOPREFIX, DT_CALCRECT = 0x20, 0x10, 0x800, 0x400


@dataclass
class Tool:
    flags: int
    hwnd: int
    uid: int
    rect: Tuple[int, int, int, int]
    hinst: int
    text: object  # None: no text; LPSTR_TEXTCALLBACK; an int: a string resource in hinst; bytes: the text
    lparam: int = 0


def _tip(emu, win) -> dict:
    tip = win.__dict__.get("tooltip")
    if tip is None:
        tip = win.__dict__["tooltip"] = {
            "tools": [], "active": True, "tool": -1, "current": -1, "delays": {}, "max_width": -1, "font": 0,
            "colours": {}, "margin": (0, 0, 0, 0), "text": b"", "scratch": emu.alloc(NMTTDISPINFO_SIZE + 16)}
    return tip


def shown(emu) -> List[Tuple[int, bytes]]:
    """For a driver: every tip shown so far, (tooltip window, text), in order."""
    return emu.state.setdefault("tooltips_shown", [])


def showing(emu, hwnd: int) -> Optional[bytes]:
    """For a driver: the text of the tip the tooltip `hwnd` shows now, or None."""
    from . import user32

    win = user32.windows(emu).get(hwnd)
    if win is None or not win.visible or _tip(emu, win)["current"] < 0:
        return None
    return _tip(emu, win)["text"]


# ----- the delays ----------------------------------------------------------------------------------------------------

def _default_delays(emu) -> dict:
    from .winapi import HANDLERS

    initial = HANDLERS["GetDoubleClickTime"][0](emu)
    return {TTDT_INITIAL: initial, TTDT_AUTOPOP: initial * 10, TTDT_RESHOW: initial // 5}


def delay(emu, win, which: int) -> int:
    """A delay in ms: the one TTM_SETDELAYTIME set, else the default from the double-click time."""
    set_ = _tip(emu, win)["delays"].get(which)
    return set_ if set_ is not None else _default_delays(emu)[which]


def _set_delay(emu, win, which: int, lparam: int) -> None:
    """TTM_SETDELAYTIME: the time is lParam's low word, in ms; -1 (any negative time) puts the default back.
    TTDT_AUTOMATIC sets the initial time and the others in proportion: autopop ten times it, reshow a fifth."""
    delays = _tip(emu, win)["delays"]
    value = struct.unpack("<h", struct.pack("<H", lparam & 0xFFFF))[0]
    if which == TTDT_AUTOMATIC:
        delays.clear()
        if value >= 0:
            delays.update({TTDT_INITIAL: value, TTDT_AUTOPOP: value * 10, TTDT_RESHOW: value // 5})
    elif which in (TTDT_INITIAL, TTDT_AUTOPOP, TTDT_RESHOW):
        if value < 0:
            delays.pop(which, None)
        else:
            delays[which] = value


def _timer(emu, win, ident: int, ms: Optional[int]) -> None:
    """Start (ms) or stop (None) one of the control's timers, on the machine's clock (user32's SetTimer)."""
    from .winapi import HANDLERS

    if ms is None:
        HANDLERS["KillTimer"][0](emu, win.hwnd, ident)
    else:
        HANDLERS["SetTimer"][0](emu, win.hwnd, ident, ms, 0)


# ----- tools -------------------------------------------------------------------------------------------------------

def _read_toolinfo(emu, p: int) -> Optional[Tool]:
    """A TOOLINFOA: cbSize, uFlags, hwnd, uId, rect, hinst, lpszText, then lParam (4.70) when cbSize holds it."""
    size = emu.u32(p)
    if size < TOOLINFO_V1:
        return None
    flags, hwnd, uid, left, top, right, bottom, hinst, text = struct.unpack("<3I4i2I", emu.read(p + 4, 36))
    lparam = emu.u32(p + 0x28) if size >= TOOLINFO_V2 else 0
    return Tool(flags, hwnd, uid, (left, top, right, bottom), hinst, _text_value(emu, text), lparam)


def _text_value(emu, text: int):
    """What TOOLINFO.lpszText names: no text, the callback, a string resource (high word 0) or a string, copied."""
    if text == 0:
        return None
    if text == LPSTR_TEXTCALLBACK:
        return LPSTR_TEXTCALLBACK
    if text < 0x10000:
        return text
    return emu.cstr(text)[:INFOTIPSIZE - 1]


def _write_toolinfo(emu, p: int, tool: Tool) -> None:
    """Fill a TOOLINFOA as far as its cbSize goes. lpszText, when the caller gave a buffer, gets the tool's string
    copied into it, or the callback or resource number itself [Wine's TOOLTIPS_CopyInfoT]."""
    size = emu.u32(p)
    emu.write(p + 4, struct.pack("<3I4i", tool.flags, tool.hwnd, tool.uid, *tool.rect))
    emu.write(p + 0x20, struct.pack("<I", tool.hinst))
    buffer = emu.u32(p + 0x24)
    if buffer:
        if isinstance(tool.text, bytes):
            emu.write(buffer, tool.text + b"\0")
        else:
            emu.write(p + 0x24, struct.pack("<I", tool.text or 0))
    if size >= TOOLINFO_V2:
        emu.write(p + 0x28, struct.pack("<I", tool.lparam))


def _find(tip: dict, hwnd: int, uid: int) -> int:
    """The tool a TOOLINFO names: by uId alone for a window tool, by hwnd and uId for a rectangle [Wine]."""
    for i, tool in enumerate(tip["tools"]):
        if tool.flags & TTF_IDISHWND:
            if tool.uid == uid:
                return i
        elif tool.hwnd == hwnd and tool.uid == uid:
            return i
    return -1


def tool_at(emu, win, hwnd: int, x: int, y: int) -> int:
    """The tool at (x, y) in `hwnd`'s client area: a rectangle tool of that window holding the point, else the
    window tool that is that window [Wine's TOOLTIPS_GetToolFromPoint]."""
    tools = _tip(emu, win)["tools"]
    for i, tool in enumerate(tools):
        if not tool.flags & TTF_IDISHWND and tool.hwnd == hwnd:
            left, top, right, bottom = tool.rect
            if left <= x < right and top <= y < bottom:
                return i
    for i, tool in enumerate(tools):
        if tool.flags & TTF_IDISHWND and tool.uid == hwnd:
            return i
    return -1


def _tool_window(tool: Tool) -> int:
    """The window whose mouse messages show the tool: the tool's window, or the window holding its rectangle."""
    return tool.uid if tool.flags & TTF_IDISHWND else tool.hwnd


def _subclass(emu, win, tool: Tool, on: bool) -> None:
    """TTF_SUBCLASS: the tooltip sees the tool window's mouse messages before the window does, and relays them
    to itself [TOOLINFO: "the tooltip control should subclass the tool's window to intercept messages"]."""
    from . import user32

    target, key = _tool_window(tool), ("tooltip", win.hwnd)
    if on:
        def relay(emu, hwnd, msg, wparam, lparam):
            if msg in RELAYED and win.hwnd in user32.windows(emu):
                relay_event(emu, win, hwnd, msg, wparam, lparam)
        user32.add_observer(emu, target, key, relay)
    elif not any(t.flags & TTF_SUBCLASS and _tool_window(t) == target for t in _tip(emu, win)["tools"]):
        user32.remove_observer(emu, target, key)


def _add(emu, win, p: int) -> int:
    tool = _read_toolinfo(emu, p)
    if tool is None:
        return 0
    _tip(emu, win)["tools"].append(tool)
    if tool.flags & TTF_SUBCLASS:
        _subclass(emu, win, tool, True)
    return 1


def _delete(emu, win, p: int) -> int:
    tip = _tip(emu, win)
    if emu.u32(p) < TOOLINFO_V1:
        return 0
    hwnd, uid = emu.u32(p + 8), emu.u32(p + 12)
    index = _find(tip, hwnd, uid)
    if index < 0:
        return 0
    if index == tip["current"]:
        hide(emu, win)
    tool = tip["tools"].pop(index)
    if tool.flags & TTF_SUBCLASS:
        _subclass(emu, win, tool, False)
    for key in ("tool", "current"):
        if tip[key] == index:
            tip[key] = -1
        elif tip[key] > index:
            tip[key] -= 1
    return 0


# ----- the text ----------------------------------------------------------------------------------------------------

def _notify(emu, win, tool: Tool, code: int, body: bytes = b"") -> int:
    """WM_NOTIFY to the tool's window: NMHDR (the tooltip, the tool's uId, the code) and the rest."""
    from . import user32

    if tool.hwnd not in user32.windows(emu):
        return 0
    p = _tip(emu, win)["scratch"]
    emu.write(p, struct.pack("<IIi", win.hwnd, tool.uid, code) + body)
    return user32.send(emu, tool.hwnd, WM_NOTIFY, tool.uid, p)


def _load_string(emu, hinst: int, ident: int) -> bytes:
    from .winapi import HANDLERS

    buf = emu.alloc(INFOTIPSIZE)
    n = HANDLERS["LoadStringA"][0](emu, hinst, ident, buf, INFOTIPSIZE)
    return emu.read(buf, n) if n else b""


def text_of(emu, win, index: int) -> bytes:
    """A tool's text as the tip shows it. A callback tool's window is asked with TTN_GETDISPINFO (NMTTDISPINFOA:
    lpszText pointing at szText, the tool's flags and lParam) and answers with a string, a string resource (hinst
    and its number), or szText; TTF_DI_SETITEM keeps the answer [NMTTDISPINFO]. Ampersands are taken out and the
    text ends at a tab, unless the control has TTS_NOPREFIX ["About Tooltip Controls"]."""
    tip = _tip(emu, win)
    tool = tip["tools"][index]
    text = tool.text
    if text == LPSTR_TEXTCALLBACK:
        p = tip["scratch"]
        body = struct.pack("<I", p + 0x10) + bytes(80) + struct.pack("<3I", 0, tool.flags, tool.lparam)
        _notify(emu, win, tool, TTN_GETDISPINFOA, body)
        if index >= len(tip["tools"]) or tip["tools"][index] is not tool:
            return b""  # the tool went while its window answered
        answer, hinst, flags = emu.u32(p + 0xC), emu.u32(p + 0x60), emu.u32(p + 0x64)
        if answer == LPSTR_TEXTCALLBACK:
            text = None  # a callback can't answer with the callback
        elif answer < 0x10000:
            text = _load_string(emu, hinst, answer) if answer else None
        else:
            text = emu.cstr(answer)[:INFOTIPSIZE - 1]
        if flags & TTF_DI_SETITEM:
            tool.text, tool.hinst = (answer, hinst) if 0 < answer < 0x10000 else (text, 0)
    elif isinstance(text, int):
        text = _load_string(emu, tool.hinst, text)
    text = text or b""
    if not win.style & TTS_NOPREFIX:
        text = text.split(b"\t")[0]
        text = text.replace(b"&&", b"\0").replace(b"&", b"").replace(b"\0", b"&")
    return text


# ----- showing and hiding ------------------------------------------------------------------------------------------

def _font(emu, win) -> int:
    """The font the tip is drawn in: WM_SETFONT's, else the status-bar font of the system's non-client metrics,
    8-point MS Sans Serif on Windows NT 4.0 [Wine takes lfStatusFont]."""
    from . import gdi32

    tip = _tip(emu, win)
    if not tip["font"]:
        tip["font"] = tip["own_font"] = gdi32.new_font(emu, -round(8 * 96 / 72), b"MS Sans Serif")
    return tip["font"]


def _text_size(emu, win, text: bytes) -> Tuple[int, int]:
    """The tip's size: the text's (DrawText with DT_CALCRECT, broken into lines at the maximum width when one is
    set), plus 4 pixels and the margins each way [Wine's TOOLTIPS_CalcTipSize]."""
    from . import fonts, gdi32

    tip = _tip(emu, win)
    font = gdi32.obj(emu, _font(emu, win))
    f, m = gdi32._face_metrics(font.data)
    lines = [text]
    if tip["max_width"] >= 0:
        lines, line = [], b""
        for word in text.split(b" "):
            trial = line + b" " + word if line else word
            if line and fonts.text_width(f, m, trial) > tip["max_width"]:
                lines.append(line)
                line = word
            else:
                line = trial
        lines.append(line)
    width = max(fonts.text_width(f, m, line) for line in lines)
    left, top, right, bottom = tip["margin"]
    return width + 4 + left + right, m.height * len(lines) + 4 + top + bottom


def _screen_rect(emu, tool: Tool) -> Tuple[int, int, int, int]:
    from . import user32

    if tool.flags & TTF_IDISHWND:
        x, y = user32._window_origin(emu, tool.uid)
        w, h = user32.windows(emu)[tool.uid].rect[2:4] if tool.uid in user32.windows(emu) else (0, 0)
        return x, y, x + w, y + h
    ox, oy = user32._screen_origin(emu, tool.hwnd)
    left, top, right, bottom = tool.rect
    return ox + left, oy + top, ox + right, oy + bottom


def show(emu, win) -> None:
    """Show the tip of the tool the mouse is on: the text first (TTN_GETDISPINFO for a callback), nothing for an
    empty text, then TTN_SHOW (an answer of TRUE means the tool's window placed the tip itself [TTN_SHOW]), and the
    tip shown topmost without activation, below the cursor or centred below the tool (TTF_CENTERTIP); the autopop
    timer and the leave check start [Wine's TOOLTIPS_Show]."""
    from . import user32
    from .winapi import HANDLERS

    tip = _tip(emu, win)
    index = tip["tool"]
    if index < 0:
        return
    text = text_of(emu, win, index)
    if not text or tip["tool"] != index:
        return
    tool = tip["tools"][index]
    tip["current"], tip["text"] = index, text
    placed = _notify(emu, win, tool, TTN_SHOW)
    if win.hwnd not in user32.windows(emu) or tip["current"] != index:
        return
    cx, cy = _text_size(emu, win, text)
    if placed:
        x, y = win.rect[0], win.rect[1]
    elif tool.flags & TTF_CENTERTIP:
        left, top, right, bottom = _screen_rect(emu, tool)
        x, y = (left + right - cx) // 2, bottom + 2
    else:
        x, y = emu.state.get("cursor", (0, 0))
        y += 20
    sw, sh = HANDLERS["GetSystemMetrics"][0](emu, 0), HANDLERS["GetSystemMetrics"][0](emu, 1)
    x, y = max(0, min(x, sw - cx)), max(0, min(y, sh - cy))
    user32.set_window_pos(emu, win.hwnd, HWND_TOPMOST, x, y, cx, cy, SWP_SHOWWINDOW | SWP_NOACTIVATE)
    shown(emu).append((win.hwnd, text))
    user32.invalidate(emu, win.hwnd)
    _timer(emu, win, TIMER_POP, delay(emu, win, TTDT_AUTOPOP))
    _timer(emu, win, TIMER_LEAVE, delay(emu, win, TTDT_RESHOW))


def hide(emu, win) -> None:
    """Hide the tip that shows, telling its tool's window TTN_POP first [Wine's TOOLTIPS_Hide]."""
    from . import user32

    tip = _tip(emu, win)
    index = tip["current"]
    if index < 0:
        return
    _timer(emu, win, TIMER_POP, None)
    _notify(emu, win, tip["tools"][index], TTN_POP)
    tip["current"] = -1
    if win.hwnd in user32.windows(emu):
        user32.set_window_pos(emu, win.hwnd, HWND_TOP, 0, 0, 0, 0,
                              SWP_NOZORDER | SWP_HIDEWINDOW | SWP_NOACTIVATE | SWP_NOSIZE | SWP_NOMOVE)


def check_tool(emu, win, showing_: bool) -> int:
    """The tool the mouse is on now: the window TTM_WINDOWFROMPOINT (sent to the control itself, so a subclass can
    answer) gives for the cursor, and the tool at the cursor in it. Without TTS_ALWAYSTIP, a tool whose window isn't
    the active window or in it doesn't count when a tip is to be shown ["TTS_ALWAYSTIP"; Wine's TOOLTIPS_CheckTool]."""
    from . import user32
    from .winapi import HANDLERS

    p = _tip(emu, win)["scratch"]
    x, y = emu.state.get("cursor", (0, 0))
    emu.write(p, struct.pack("<2i", x, y))
    hwnd = user32.send(emu, win.hwnd, TTM_WINDOWFROMPOINT, 0, p)
    if not hwnd or hwnd not in user32.windows(emu):
        return -1
    ox, oy = user32._screen_origin(emu, hwnd)
    index = tool_at(emu, win, hwnd, x - ox, y - oy)
    if index >= 0 and showing_ and not win.style & TTS_ALWAYSTIP:
        target = _tool_window(_tip(emu, win)["tools"][index])
        active = HANDLERS["GetActiveWindow"][0](emu)
        if not active or (target != active and not HANDLERS["IsChild"][0](emu, active, target)):
            return -1
    return index


def relay_event(emu, win, hwnd: int, msg: int, wparam: int, lparam: int) -> None:
    """A relayed mouse message (TTM_RELAYEVENT, or seen through TTF_SUBCLASS). A button pressed or let go hides the
    tip. A move onto a tool starts the initial timer; onto another tool, hides the tip and starts the reshow timer;
    within the tool that shows, starts the autopop delay again [Wine's TOOLTIPS_RelayEvent]. The control only
    does this while it is active."""
    from . import user32

    if msg not in RELAYED:
        return
    tip = _tip(emu, win)
    x, y = struct.unpack("<2h", struct.pack("<I", lparam & 0xFFFFFFFF))
    if msg == WM_NCMOUSEMOVE:  # its point is on the screen
        ox, oy = user32._screen_origin(emu, hwnd)
        x, y = x - ox, y - oy
    if msg in BUTTONS:
        tip["tool"] = tool_at(emu, win, hwnd, x, y)
        hide(emu, win)
        return
    old = tip["tool"]
    tip["tool"] = tool_at(emu, win, hwnd, x, y)
    if tip["active"] and tip["tool"] != old:
        if old == -1:
            _timer(emu, win, TIMER_SHOW, delay(emu, win, TTDT_INITIAL))
        else:
            hide(emu, win)
            _timer(emu, win, TIMER_LEAVE, None)
            if tip["tool"] != -1:
                _timer(emu, win, TIMER_SHOW, delay(emu, win, TTDT_RESHOW))
    elif tip["current"] != -1:
        _timer(emu, win, TIMER_POP, delay(emu, win, TTDT_AUTOPOP))


def _on_timer(emu, win, ident: int) -> None:
    tip = _tip(emu, win)
    if ident == TIMER_SHOW:
        _timer(emu, win, TIMER_SHOW, None)
        old = tip["tool"]
        tip["tool"] = check_tool(emu, win, True)
        if tip["tool"] == old:
            show(emu, win)
    elif ident == TIMER_POP:
        hide(emu, win)
    elif ident == TIMER_LEAVE:
        old = tip["tool"]
        tip["tool"] = check_tool(emu, win, False)
        if tip["tool"] != old:
            hide(emu, win)
            _timer(emu, win, TIMER_LEAVE, None)
            if tip["tool"] != -1 and tip["active"]:
                _timer(emu, win, TIMER_SHOW, delay(emu, win, TTDT_RESHOW))
    else:
        _timer(emu, win, ident, None)


def _paint(emu, win) -> None:
    """WM_PAINT: the tip's background and its text, in the tip colours and font."""
    from .winapi import HANDLERS

    tip = _tip(emu, win)
    ps = emu.alloc(64)
    hdc = HANDLERS["BeginPaint"][0](emu, win.hwnd, ps)
    w, h = win.client_size
    rect = emu.alloc(16)
    emu.write(rect, struct.pack("<4i", 0, 0, w, h))
    brush = HANDLERS["CreateSolidBrush"][0](emu, _colour(emu, win, "bk"))
    HANDLERS["FillRect"][0](emu, hdc, rect, brush)
    HANDLERS["DeleteObject"][0](emu, brush)
    left, top, right, bottom = tip["margin"]
    emu.write(rect, struct.pack("<4i", 2 + left, 2 + top, w - 2 - right, h - 2 - bottom))
    old = HANDLERS["SelectObject"][0](emu, hdc, _font(emu, win))
    HANDLERS["SetBkMode"][0](emu, hdc, 1)  # TRANSPARENT
    HANDLERS["SetTextColor"][0](emu, hdc, _colour(emu, win, "text"))
    text = emu.alloc_bytes(tip["text"] + b"\0")
    flags = DT_NOPREFIX | (DT_WORDBREAK if tip["max_width"] >= 0 else DT_SINGLELINE)
    HANDLERS["DrawTextA"][0](emu, hdc, text, len(tip["text"]), rect, flags)
    HANDLERS["SelectObject"][0](emu, hdc, old)
    HANDLERS["EndPaint"][0](emu, win.hwnd, ps)


def _colour(emu, win, which: str) -> int:
    """The tip's colours: TTM_SETTIPBKCOLOR's and TTM_SETTIPTEXTCOLOR's, else the system's ToolTip colours."""
    from .winapi import HANDLERS

    colours = _tip(emu, win)["colours"]
    if which not in colours:
        return HANDLERS["GetSysColor"][0](emu, COLOR_INFOBK if which == "bk" else COLOR_INFOTEXT)
    return colours[which]


# ----- the window procedure ----------------------------------------------------------------------------------------

def tooltip_proc(emu, win, msg, wparam, lparam):
    from . import user32

    tip = _tip(emu, win)
    if msg == 0x0081:  # WM_NCCREATE: the control is a pop-up tool window ["About Tooltip Controls": WM_CREATE]
        win.style = (win.style & ~WS_CHILD) | WS_POPUP
        win.exstyle |= WS_EX_TOOLWINDOW
        return 1
    if msg == WM_CREATE:
        return 0
    if msg == TTM_ACTIVATE:
        tip["active"] = bool(wparam)
        if not tip["active"]:
            hide(emu, win)
        return 0
    if msg == TTM_SETDELAYTIME:
        _set_delay(emu, win, wparam, lparam)
        return 0
    if msg == TTM_GETDELAYTIME:
        return delay(emu, win, wparam if wparam in (TTDT_RESHOW, TTDT_AUTOPOP) else TTDT_INITIAL)
    if msg == TTM_ADDTOOLA:
        return _add(emu, win, lparam) if lparam else 0
    if msg == TTM_DELTOOLA:
        return _delete(emu, win, lparam) if lparam else 0
    if msg in (TTM_NEWTOOLRECTA, TTM_GETTOOLINFOA, TTM_SETTOOLINFOA, TTM_GETTEXTA, TTM_UPDATETIPTEXTA):
        if not lparam or emu.u32(lparam) < TOOLINFO_V1:
            return 0
        index = _find(tip, emu.u32(lparam + 8), emu.u32(lparam + 12))
        if index < 0:
            return 0
        tool = tip["tools"][index]
        if msg == TTM_NEWTOOLRECTA:
            tool.rect = struct.unpack("<4i", emu.read(lparam + 0x10, 16))
            return 0
        if msg == TTM_GETTOOLINFOA:
            _write_toolinfo(emu, lparam, tool)
            return 1
        if msg == TTM_GETTEXTA:
            buffer = emu.u32(lparam + 0x24)
            if buffer:
                emu.write(buffer, text_of(emu, win, index) + b"\0")
            return 0
        given = _read_toolinfo(emu, lparam)
        if msg == TTM_UPDATETIPTEXTA:
            tool.hinst, tool.text = given.hinst, given.text
            if tip["current"] == index:
                tip["text"] = text_of(emu, win, index)
                user32.invalidate(emu, win.hwnd)
            return 0
        # TTM_SETTOOLINFOA: the tool's fields, as given (its lParam too when cbSize holds it)
        if emu.u32(lparam) < TOOLINFO_V2:
            given.lparam = tool.lparam
        tip["tools"][index] = given
        if tool.flags & TTF_SUBCLASS:
            _subclass(emu, win, tool, False)
        if given.flags & TTF_SUBCLASS:
            _subclass(emu, win, given, True)
        return 0
    if msg == TTM_RELAYEVENT:
        if lparam:
            hwnd, message, w, l = struct.unpack("<4I", emu.read(lparam, 16))
            relay_event(emu, win, hwnd, message, w, l)
        return 0
    if msg == TTM_HITTESTA:
        if not lparam:
            return 0
        hwnd, x, y = struct.unpack("<I2i", emu.read(lparam, 12))
        index = tool_at(emu, win, hwnd, x, y)
        if index < 0:
            return 0
        if emu.u32(lparam + 12) >= TOOLINFO_V1:
            _write_toolinfo(emu, lparam + 12, tip["tools"][index])
        return 1
    if msg == TTM_GETTOOLCOUNT:
        return len(tip["tools"])
    if msg == TTM_ENUMTOOLSA:
        if not lparam or not 0 <= wparam < len(tip["tools"]) or emu.u32(lparam) < TOOLINFO_V1:
            return 0
        _write_toolinfo(emu, lparam, tip["tools"][wparam])
        return 1
    if msg == TTM_GETCURRENTTOOLA:
        if tip["current"] < 0:
            return 0
        if lparam and emu.u32(lparam) >= TOOLINFO_V1:
            _write_toolinfo(emu, lparam, tip["tools"][tip["current"]])
        return 1
    if msg == TTM_WINDOWFROMPOINT:
        x, y = struct.unpack("<2i", emu.read(lparam, 8))
        return user32.window_at(emu, x, y)
    if msg in (TTM_SETTIPBKCOLOR, TTM_SETTIPTEXTCOLOR):
        tip["colours"]["bk" if msg == TTM_SETTIPBKCOLOR else "text"] = wparam
        return 0
    if msg in (TTM_GETTIPBKCOLOR, TTM_GETTIPTEXTCOLOR):
        return _colour(emu, win, "bk" if msg == TTM_GETTIPBKCOLOR else "text")
    if msg == TTM_SETMAXTIPWIDTH:
        old, tip["max_width"] = tip["max_width"], struct.unpack("<i", struct.pack("<I", lparam & 0xFFFFFFFF))[0]
        return old & 0xFFFFFFFF
    if msg == TTM_GETMAXTIPWIDTH:
        return tip["max_width"] & 0xFFFFFFFF
    if msg == TTM_SETMARGIN:
        if lparam:
            tip["margin"] = struct.unpack("<4i", emu.read(lparam, 16))
        return 0
    if msg == TTM_GETMARGIN:
        if lparam:
            emu.write(lparam, struct.pack("<4i", *tip["margin"]))
        return 0
    if msg == TTM_POP:
        hide(emu, win)
        return 0
    if msg == TTM_UPDATE:
        if tip["current"] >= 0:
            user32.invalidate(emu, win.hwnd)
        return 0
    if msg == WM_TIMER:
        _on_timer(emu, win, wparam)
        return 0
    if msg == WM_SETFONT:
        tip["font"] = wparam
        return 0
    if msg == WM_GETFONT:
        return _font(emu, win)
    if msg == WM_PAINT:
        _paint(emu, win)
        return 0
    if msg == WM_NCHITTEST and tip["current"] >= 0 and tip["tools"][tip["current"]].flags & TTF_TRANSPARENT:
        return HTTRANSPARENT
    if msg in MOUSE_MESSAGES:
        return _mouse_on_tip(emu, win, msg, wparam, lparam)
    if msg == WM_WININICHANGE:
        if tip.get("own_font") and tip["font"] == tip["own_font"]:
            tip["font"] = 0
        return 0
    if msg == WM_DESTROY:
        for ident in (TIMER_SHOW, TIMER_POP, TIMER_LEAVE):
            _timer(emu, win, ident, None)
        for tool in tip["tools"]:
            if tool.flags & TTF_SUBCLASS:
                user32.remove_observer(emu, _tool_window(tool), ("tooltip", win.hwnd))
        return 0
    return user32.default_proc(emu, win.hwnd, msg, wparam, lparam)


def _mouse_on_tip(emu, win, msg, wparam, lparam) -> int:
    """The mouse on the tip itself: with TTF_TRANSPARENT, the message goes on to the tool's window, in its client
    coordinates [TOOLINFO: "forward mouse event messages to the parent window"]; otherwise a move hides the tip
    ["About Tooltip Controls": WM_MOUSEMOVE "Hides the tooltip window"]."""
    from . import user32

    tip = _tip(emu, win)
    if tip["current"] < 0:
        return 0
    tool = tip["tools"][tip["current"]]
    if tool.flags & TTF_TRANSPARENT:
        x, y = struct.unpack("<2h", struct.pack("<I", lparam & 0xFFFFFFFF))
        sx, sy = user32._screen_origin(emu, win.hwnd)
        tx, ty = user32._screen_origin(emu, tool.hwnd)
        x, y = x + sx - tx, y + sy - ty
        return user32.send(emu, tool.hwnd, msg, wparam, ((y & 0xFFFF) << 16) | (x & 0xFFFF))
    if msg == WM_MOUSEMOVE:
        hide(emu, win)
    return 0
