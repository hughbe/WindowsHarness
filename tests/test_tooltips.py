"""COMCTL32's tooltip control as tooltips.py models it: the tools, the delays on the machine's clock, relayed and
subclassed mouse messages, and the notifications the tool's window gets, in Windows' order."""

import struct

import pytest

from windowsharness import clock, tooltips as tt, user32
from windowsharness.emu import Emulator

WS_CHILD, WS_VISIBLE, WS_POPUP = 0x40000000, 0x10000000, 0x80000000
NAMES = {tt.TTN_GETDISPINFOA: "NEEDTEXT", tt.TTN_SHOW: "SHOW", tt.TTN_POP: "POP"}
WM_MOUSEMOVE, WM_LBUTTONDOWN = 0x0200, 0x0201


@pytest.fixture
def emu():
    emu = Emulator()
    emu.heard = []
    emu.texts = {}  # tool uId → the text the parent gives for a callback tool (bytes, or (hinst, id))
    emu.set_item = False

    def parent(emu, win, msg, wparam, lparam):
        if msg == 0x004E:  # WM_NOTIFY
            frm, ident, code = struct.unpack("<IIi", emu.read(lparam, 12))
            emu.heard.append((NAMES.get(code, code), ident, user32.windows(emu)[frm].visible))
            if code == tt.TTN_GETDISPINFOA:
                answer = emu.texts.get(ident, b"")
                emu.write(lparam + 0x10, answer + b"\0")
                if emu.set_item:
                    emu.write(lparam + 0x64, struct.pack("<I", emu.u32(lparam + 0x64) | tt.TTF_DI_SETITEM))
            return 0
        if 0x0200 <= msg <= 0x0209:
            emu.heard.append(("mouse", msg, lparam))
        return user32.default_proc(emu, win.hwnd, msg, wparam, lparam)

    user32._state(emu)["classes"]["PARENT"] = user32.WindowClass("PARENT", 0, 0, python_proc=parent)
    emu.parent = user32.create_window(emu, 0, emu.alloc_bytes(b"PARENT\0"), 0, WS_POPUP | WS_VISIBLE, 100, 100,
                                      300, 200, 0, 0, 0, 0)
    user32.activate(emu, emu.parent)
    emu.button = user32.create_window(emu, 0, emu.alloc_bytes(b"BUTTON\0"), emu.alloc_bytes(b"One\0"),
                                      WS_CHILD | WS_VISIBLE, 10, 10, 80, 20, emu.parent, 101, 0, 0)
    emu.other = user32.create_window(emu, 0, emu.alloc_bytes(b"BUTTON\0"), emu.alloc_bytes(b"Two\0"),
                                     WS_CHILD | WS_VISIBLE, 10, 50, 80, 20, emu.parent, 102, 0, 0)
    emu.tip = make_tip(emu, tt.TTS_ALWAYSTIP)
    return emu


def make_tip(emu, style):
    return user32.create_window(emu, 0, emu.alloc_bytes(b"tooltips_class32\0"), 0, WS_POPUP | style,
                                0, 0, 0, 0, emu.parent, 0, 0, 0)


def send(emu, msg, wparam=0, lparam=0, tip=None):
    return user32.send(emu, tip or emu.tip, msg, wparam, lparam)


def toolinfo(emu, flags, uid, text=tt.LPSTR_TEXTCALLBACK, rect=(0, 0, 0, 0), hwnd=None, size=tt.TOOLINFO_V2,
             lparam=0, hinst=0):
    if isinstance(text, bytes):
        text = emu.alloc_bytes(text + b"\0")
    p = emu.alloc(0x30)
    emu.write(p, struct.pack("<4I4i3I", size, flags, hwnd or emu.parent, uid, *rect, hinst, text, lparam))
    return p


def add(emu, flags, uid, tip=None, **kw):
    assert send(emu, tt.TTM_ADDTOOLA, 0, toolinfo(emu, flags, uid, **kw), tip) == 1


def screen(emu, hwnd, x, y):
    ox, oy = user32._screen_origin(emu, hwnd)
    return ox + x, oy + y


def relay(emu, hwnd, x, y, msg=WM_MOUSEMOVE, tip=None):
    """The program relays a mouse message at (x, y) in hwnd's client area, the cursor being there."""
    emu.state["cursor"] = screen(emu, hwnd, x, y)
    p = emu.alloc(28)
    emu.write(p, struct.pack("<5I2i", hwnd, msg, 0, (y << 16) | x, 0, *emu.state["cursor"]))
    send(emu, tt.TTM_RELAYEVENT, 0, p, tip)


def wait(emu, ms):
    """Time passes on the machine's clock, the program taking each WM_TIMER as it falls due."""
    end = clock.now(emu) + ms * 1000
    p = emu.alloc(28)
    while True:
        due = clock.next_due(emu)
        if due is None or due > end:
            break
        clock.advance_to(emu, due)
        user32.post_due_timers(emu)
        while user32._take_message(emu, p):
            user32.DispatchMessageA(emu, p)
    clock.advance_to(emu, end)


def visible(emu, tip=None):
    return user32.windows(emu)[tip or emu.tip].visible


def heard(emu):
    out, emu.heard[:] = list(emu.heard), []
    return out


# ----- the messages ---------------------------------------------------------------------------------------------------

def test_it_is_a_topmost_tool_window_pop_up_and_hidden(emu):
    win = user32.windows(emu)[emu.tip]
    assert win.style & WS_POPUP and not win.style & WS_CHILD and win.exstyle & 0x80 and not win.visible


def test_default_delays_come_from_the_double_click_time(emu):
    assert [send(emu, tt.TTM_GETDELAYTIME, w) for w in (tt.TTDT_INITIAL, tt.TTDT_AUTOPOP, tt.TTDT_RESHOW)] == \
        [500, 5000, 100]


def test_set_delay_time(emu):
    send(emu, tt.TTM_SETDELAYTIME, tt.TTDT_AUTOMATIC, 300)
    assert [send(emu, tt.TTM_GETDELAYTIME, w) for w in (3, 2, 1)] == [300, 3000, 60]
    send(emu, tt.TTM_SETDELAYTIME, tt.TTDT_AUTOPOP, 1234)
    assert send(emu, tt.TTM_GETDELAYTIME, tt.TTDT_AUTOPOP) == 1234
    send(emu, tt.TTM_SETDELAYTIME, tt.TTDT_AUTOPOP, 0xFFFFFFFF)  # -1: the default again
    assert send(emu, tt.TTM_GETDELAYTIME, tt.TTDT_AUTOPOP) == 5000
    send(emu, tt.TTM_SETDELAYTIME, tt.TTDT_AUTOMATIC, 0xFFFFFFFF)
    assert [send(emu, tt.TTM_GETDELAYTIME, w) for w in (3, 2, 1)] == [500, 5000, 100]


def test_tools_are_added_found_counted_and_deleted(emu):
    add(emu, tt.TTF_IDISHWND, emu.button, lparam=7)
    add(emu, 0, 5, text=b"Area", rect=(100, 0, 150, 30))
    assert send(emu, tt.TTM_GETTOOLCOUNT) == 2
    ti = toolinfo(emu, 0, 5, text=0)
    emu.write(ti + 4, bytes(4))
    assert send(emu, tt.TTM_GETTOOLINFOA, 0, ti) == 1
    assert struct.unpack("<3I4i", emu.read(ti + 4, 28)) == (0, emu.parent, 5, 100, 0, 150, 30)
    buf = emu.alloc(32)
    emu.write(ti + 0x24, struct.pack("<I", buf))
    send(emu, tt.TTM_GETTOOLINFOA, 0, ti)
    assert emu.cstr(buf) == b"Area"  # the text, into the buffer the caller gave
    send(emu, tt.TTM_NEWTOOLRECTA, 0, toolinfo(emu, 0, 5, rect=(1, 2, 3, 4)))
    send(emu, tt.TTM_GETTOOLINFOA, 0, ti)
    assert struct.unpack("<4i", emu.read(ti + 0x10, 16)) == (1, 2, 3, 4)
    enum = toolinfo(emu, 0, 0, text=0)
    assert send(emu, tt.TTM_ENUMTOOLSA, 0, enum) == 1
    assert emu.u32(enum + 12) == emu.button and emu.u32(enum + 0x28) == 7
    assert emu.u32(enum + 0x24) == 0  # no buffer given: lpszText left alone
    assert send(emu, tt.TTM_ENUMTOOLSA, 2, enum) == 0
    send(emu, tt.TTM_DELTOOLA, 0, toolinfo(emu, tt.TTF_IDISHWND, emu.button))
    assert send(emu, tt.TTM_GETTOOLCOUNT) == 1
    assert send(emu, tt.TTM_GETTOOLINFOA, 0, toolinfo(emu, tt.TTF_IDISHWND, emu.button, text=0)) == 0


def test_a_toolinfo_too_small_is_refused(emu):
    assert send(emu, tt.TTM_ADDTOOLA, 0, toolinfo(emu, 0, 1, size=0x20)) == 0


def test_hit_test_and_window_from_point(emu):
    add(emu, 0, 5, text=b"Area", rect=(100, 0, 150, 30))
    add(emu, tt.TTF_IDISHWND, emu.button)
    hit = emu.alloc(12 + 0x30)
    emu.write(hit, struct.pack("<I2iI", emu.parent, 120, 10, tt.TOOLINFO_V1))
    assert send(emu, tt.TTM_HITTESTA, 0, hit) == 1 and emu.u32(hit + 12 + 12) == 5
    emu.write(hit, struct.pack("<I2i", emu.parent, 160, 10))
    assert send(emu, tt.TTM_HITTESTA, 0, hit) == 0
    emu.write(hit, struct.pack("<I2i", emu.button, 3, 3))
    assert send(emu, tt.TTM_HITTESTA, 0, hit) == 1 and emu.u32(hit + 12 + 12) == emu.button
    pt = emu.alloc(8)
    emu.write(pt, struct.pack("<2i", *screen(emu, emu.button, 5, 5)))
    assert send(emu, tt.TTM_WINDOWFROMPOINT, 0, pt) == emu.button


def test_text_strips_ampersands_and_ends_at_a_tab(emu):
    add(emu, 0, 1, text=b"&Save && close\tCtrl+S")
    ti = toolinfo(emu, 0, 1, text=emu.alloc(64))
    send(emu, tt.TTM_GETTEXTA, 0, ti)
    assert emu.cstr(emu.u32(ti + 0x24)) == b"Save & close"
    noprefix = make_tip(emu, tt.TTS_ALWAYSTIP | tt.TTS_NOPREFIX)
    add(emu, 0, 1, tip=noprefix, text=b"&Save\tX")
    send(emu, tt.TTM_GETTEXTA, 0, ti, noprefix)
    assert emu.cstr(emu.u32(ti + 0x24)) == b"&Save\tX"


def test_max_tip_width_returns_the_previous_one(emu):
    assert send(emu, tt.TTM_SETMAXTIPWIDTH, 0, 100) == 0xFFFFFFFF  # -1: any width, at first
    assert send(emu, tt.TTM_GETMAXTIPWIDTH) == 100
    assert send(emu, tt.TTM_SETMAXTIPWIDTH, 0, 0xFFFFFFFF) == 100


def test_colours_default_to_the_system_tooltip_colours(emu):
    from windowsharness.winapi import HANDLERS

    assert send(emu, tt.TTM_GETTIPBKCOLOR) == HANDLERS["GetSysColor"][0](emu, 24)
    send(emu, tt.TTM_SETTIPBKCOLOR, 0x123456)
    assert send(emu, tt.TTM_GETTIPBKCOLOR) == 0x123456


# ----- the mouse and the delays ------------------------------------------------------------------------------------

def test_the_tip_shows_after_the_initial_delay_and_pops_after_the_autopop_delay(emu):
    emu.texts[emu.button] = b"First button"
    add(emu, tt.TTF_IDISHWND, emu.button)
    relay(emu, emu.button, 20, 5)
    wait(emu, 499)
    assert heard(emu) == [] and not visible(emu)
    wait(emu, 1)
    # the text is asked for, then TTN_SHOW, both before the tip is on the screen
    assert heard(emu) == [("NEEDTEXT", emu.button, False), ("SHOW", emu.button, False)]
    assert visible(emu) and tt.showing(emu, emu.tip) == b"First button"
    win = user32.windows(emu)[emu.tip]
    cx, cy = emu.state["cursor"]
    assert win.rect[:2] == [cx, cy + 20] and win.exstyle & user32.WS_EX_TOPMOST
    assert user32._state(emu)["active"] == emu.parent  # shown without activation
    wait(emu, 4999)
    assert visible(emu) and heard(emu) == []
    wait(emu, 1)
    assert heard(emu) == [("POP", emu.button, True)] and not visible(emu)


def test_moving_within_the_tool_restarts_the_autopop_delay(emu):
    emu.texts[emu.button] = b"Tip"
    add(emu, tt.TTF_IDISHWND, emu.button)
    relay(emu, emu.button, 20, 5)
    wait(emu, 3000)
    relay(emu, emu.button, 21, 5)
    wait(emu, 4000)
    assert visible(emu)


def test_center_tip_puts_it_below_the_tool(emu):
    emu.texts[emu.button] = b"Tip"
    add(emu, tt.TTF_IDISHWND | tt.TTF_CENTERTIP, emu.button)
    relay(emu, emu.button, 5, 5)
    wait(emu, 500)
    tip, tool = user32.windows(emu)[emu.tip], user32.windows(emu)[emu.button]
    left, top = user32._window_origin(emu, emu.button)
    assert tip.rect[1] == top + tool.rect[3] + 2
    assert tip.rect[0] == (2 * left + tool.rect[2] - tip.rect[2]) // 2


def test_an_empty_text_shows_nothing(emu):
    add(emu, tt.TTF_IDISHWND, emu.button)
    relay(emu, emu.button, 20, 5)
    wait(emu, 600)
    assert heard(emu) == [("NEEDTEXT", emu.button, False)] and not visible(emu)


def test_a_button_hides_the_tip(emu):
    emu.texts[emu.button] = b"Tip"
    add(emu, tt.TTF_IDISHWND, emu.button)
    relay(emu, emu.button, 20, 5)
    wait(emu, 500)
    heard(emu)
    relay(emu, emu.button, 20, 5, WM_LBUTTONDOWN)
    assert heard(emu) == [("POP", emu.button, True)] and not visible(emu)


def test_moving_to_another_tool_reshows_after_the_reshow_delay(emu):
    emu.texts.update({emu.button: b"One", emu.other: b"Two"})
    add(emu, tt.TTF_IDISHWND, emu.button)
    add(emu, tt.TTF_IDISHWND, emu.other)
    relay(emu, emu.button, 20, 5)
    wait(emu, 500)
    heard(emu)
    relay(emu, emu.other, 20, 5)
    assert heard(emu) == [("POP", emu.button, True)] and not visible(emu)
    wait(emu, 99)
    assert not visible(emu)
    wait(emu, 1)
    assert heard(emu) == [("NEEDTEXT", emu.other, False), ("SHOW", emu.other, False)]
    assert tt.showing(emu, emu.tip) == b"Two"


def test_the_mouse_leaving_every_tool_hides_the_tip(emu):
    emu.texts[emu.button] = b"Tip"
    add(emu, tt.TTF_IDISHWND, emu.button)
    relay(emu, emu.button, 20, 5)
    wait(emu, 500)
    heard(emu)
    emu.state["cursor"] = (5, 5)  # off the program's windows: nothing is relayed, the leave check sees it
    wait(emu, 100)
    assert heard(emu) == [("POP", emu.button, True)] and not visible(emu)


def test_the_tip_does_not_show_if_the_mouse_left_before_the_delay(emu):
    emu.texts[emu.button] = b"Tip"
    add(emu, tt.TTF_IDISHWND, emu.button)
    relay(emu, emu.button, 20, 5)
    emu.state["cursor"] = (5, 5)
    wait(emu, 600)
    assert heard(emu) == [] and not visible(emu)


def test_an_inactive_control_shows_nothing_and_deactivating_hides(emu):
    emu.texts[emu.button] = b"Tip"
    add(emu, tt.TTF_IDISHWND, emu.button)
    send(emu, tt.TTM_ACTIVATE, 0)
    relay(emu, emu.button, 20, 5)
    wait(emu, 600)
    assert not visible(emu)
    send(emu, tt.TTM_ACTIVATE, 1)
    relay(emu, emu.other, 20, 5)
    relay(emu, emu.button, 20, 5)
    wait(emu, 600)
    assert visible(emu)
    heard(emu)
    send(emu, tt.TTM_ACTIVATE, 0)
    assert heard(emu) == [("POP", emu.button, True)] and not visible(emu)


def test_pop_hides_the_tip(emu):
    emu.texts[emu.button] = b"Tip"
    add(emu, tt.TTF_IDISHWND, emu.button)
    relay(emu, emu.button, 20, 5)
    wait(emu, 500)
    heard(emu)
    send(emu, tt.TTM_POP)
    assert heard(emu) == [("POP", emu.button, True)] and not visible(emu)
    assert send(emu, tt.TTM_GETCURRENTTOOLA) == 0


def test_without_always_tip_only_an_active_window_s_tools_show(emu):
    tip = make_tip(emu, 0)
    emu.texts[emu.button] = b"Tip"
    add(emu, tt.TTF_IDISHWND, emu.button, tip=tip)
    user32.activate(emu, 0)
    relay(emu, emu.button, 20, 5, tip=tip)
    wait(emu, 600)
    assert not visible(emu, tip)
    user32.activate(emu, emu.parent)
    relay(emu, emu.other, 20, 5, tip=tip)
    relay(emu, emu.button, 20, 5, tip=tip)
    wait(emu, 600)
    assert visible(emu, tip)


def test_a_rectangle_tool_and_its_literal_text(emu):
    add(emu, 0, 9, text=b"Area", rect=(100, 0, 150, 30))
    relay(emu, emu.parent, 120, 10)
    wait(emu, 500)
    assert heard(emu) == [("SHOW", 9, False)] and tt.showing(emu, emu.tip) == b"Area"


def test_subclass_relays_the_tool_window_s_own_mouse_messages(emu):
    emu.texts[emu.button] = b"Tip"
    add(emu, tt.TTF_IDISHWND | tt.TTF_SUBCLASS, emu.button)
    emu.state["cursor"] = screen(emu, emu.button, 20, 5)
    user32.send(emu, emu.button, WM_MOUSEMOVE, 0, (5 << 16) | 20)
    wait(emu, 500)
    assert visible(emu)
    send(emu, tt.TTM_DELTOOLA, 0, toolinfo(emu, tt.TTF_IDISHWND, emu.button))
    assert not visible(emu)
    assert not user32.windows(emu)[emu.button].__dict__.get("observers")


def test_di_setitem_keeps_the_text(emu):
    emu.texts[emu.button] = b"Kept"
    emu.set_item = True
    add(emu, tt.TTF_IDISHWND, emu.button)
    relay(emu, emu.button, 20, 5)
    wait(emu, 500)
    send(emu, tt.TTM_POP)
    heard(emu)
    relay(emu, emu.other, 20, 5)
    relay(emu, emu.button, 20, 5)
    wait(emu, 500)
    assert heard(emu) == [("SHOW", emu.button, False)] and tt.showing(emu, emu.tip) == b"Kept"


def test_the_mouse_on_the_tip_hides_it_unless_transparent(emu):
    emu.texts[emu.button] = b"Tip"
    add(emu, tt.TTF_IDISHWND, emu.button)
    relay(emu, emu.button, 20, 5)
    wait(emu, 500)
    x, y = user32.windows(emu)[emu.tip].rect[:2]
    assert user32.window_at(emu, x + 1, y + 1) == emu.tip  # topmost, over the parent
    heard(emu)
    send(emu, WM_MOUSEMOVE, 0, (1 << 16) | 1)
    assert heard(emu) == [("POP", emu.button, True)]


def test_transparent_forwards_the_mouse_to_the_tool_s_window(emu):
    emu.texts[emu.button] = b"Tip"
    add(emu, tt.TTF_IDISHWND | tt.TTF_TRANSPARENT, emu.button)
    relay(emu, emu.button, 20, 5)
    wait(emu, 500)
    heard(emu)
    tx, ty = user32._screen_origin(emu, emu.tip)
    px, py = user32._screen_origin(emu, emu.parent)
    send(emu, WM_MOUSEMOVE, 0, (2 << 16) | 3)
    assert heard(emu) == [("mouse", WM_MOUSEMOVE, ((ty + 2 - py) << 16) | (tx + 3 - px))] and visible(emu)


def test_max_width_breaks_the_tip_into_lines(emu):
    emu.texts[emu.button] = b"several words of tip text"
    add(emu, tt.TTF_IDISHWND, emu.button)
    relay(emu, emu.button, 20, 5)
    wait(emu, 500)
    one_line = list(user32.windows(emu)[emu.tip].rect[2:])
    send(emu, tt.TTM_POP)
    send(emu, tt.TTM_SETMAXTIPWIDTH, 0, 40)
    relay(emu, emu.other, 20, 5)
    relay(emu, emu.button, 20, 5)
    wait(emu, 500)
    width, height = user32.windows(emu)[emu.tip].rect[2:]
    assert width < one_line[0] and height > one_line[1]


def test_destroying_the_control_stops_its_timers_and_subclassing(emu):
    add(emu, tt.TTF_IDISHWND | tt.TTF_SUBCLASS, emu.button)
    relay(emu, emu.button, 20, 5)
    user32.destroy_window(emu, emu.tip)
    assert not any(key[0] == emu.tip for key in user32._state(emu)["timers"])
    assert not user32.windows(emu)[emu.button].__dict__.get("observers")
