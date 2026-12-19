"""COMCTL32's status bar (statusbar.py): its parts and their texts, as Wine's status.c keeps them and Microsoft's
"Status Bars" reference gives each message's result."""

import struct

import pytest

from windowsharness import statusbar as sb, user32
from windowsharness.emu import Emulator

WS_POPUP, WS_CHILD = 0x80000000, 0x40000000


@pytest.fixture
def emu():
    emu = Emulator()
    emu.heard = []

    def parent(emu, win, msg, wparam, lparam):
        if msg == sb.WM_NOTIFY:
            emu.heard.append(struct.unpack("<IIi", emu.read(lparam, 12)))
            return 0
        return user32.default_proc(emu, win.hwnd, msg, wparam, lparam)

    user32._state(emu)["classes"]["PARENT"] = user32.WindowClass("PARENT", 0, 0, python_proc=parent)
    emu.parent = user32.create_window(emu, 0, emu.alloc_bytes(b"PARENT\0"), 0, WS_POPUP, 0, 0, 300, 200, 0, 0, 0, 0)
    emu.bar = user32.create_window(emu, 0, emu.alloc_bytes(b"msctls_statusbar32\0"), emu.alloc_bytes(b"Ready\0"),
                                   WS_CHILD, 0, 180, 300, 20, emu.parent, 7, 0, 0)
    return emu


def send(emu, msg, wparam=0, lparam=0):
    return user32.send(emu, emu.bar, msg, wparam, lparam)


def test_a_new_status_bar_has_one_part_to_its_edge_holding_its_name(emu):
    edges = emu.alloc(16)
    assert send(emu, sb.SB_GETPARTS, 4, edges) == 1
    assert struct.unpack("<i", emu.read(edges, 4))[0] == -1
    assert send(emu, sb.SB_GETTEXTLENGTHA, 0) == 5
    buf = emu.alloc(32)
    assert send(emu, sb.SB_GETTEXTA, 0, buf) == 5 and emu.cstr(buf) == b"Ready"


def test_set_parts_keeps_the_texts_of_the_parts_still_there(emu):
    send(emu, sb.SB_SETTEXTA, 0, emu.alloc_bytes(b"First\0"))
    assert send(emu, sb.SB_SETPARTS, 3, emu.alloc_bytes(struct.pack("<3i", 100, 200, -1))) == 1
    edges = emu.alloc(16)
    assert send(emu, sb.SB_GETPARTS, 2, edges) == 3
    assert struct.unpack("<2i", emu.read(edges, 8)) == (100, 200)
    assert send(emu, sb.SB_GETTEXTLENGTHA, 0) == 5 and send(emu, sb.SB_GETTEXTLENGTHA, 2) == 0


def test_set_text_keeps_the_style_in_the_high_word(emu):
    send(emu, sb.SB_SETPARTS, 2, emu.alloc_bytes(struct.pack("<2i", 100, -1)))
    assert send(emu, sb.SB_SETTEXTA, 1 | 0x0200, emu.alloc_bytes(b"Online\0")) == 1  # SBT_POPOUT
    assert send(emu, sb.SB_GETTEXTLENGTHA, 1) == 0x0200 << 16 | 6
    assert send(emu, sb.SB_SETTEXTA, 5, emu.alloc_bytes(b"x\0")) == 0  # no part 5


def test_owner_drawn_text_is_the_programs_own_value(emu):
    send(emu, sb.SB_SETTEXTA, sb.SBT_OWNERDRAW, 0x1234)
    assert send(emu, sb.SB_GETTEXTA, 0, 0) == 0x1234
    assert send(emu, sb.SB_GETTEXTLENGTHA, 0) == sb.SBT_OWNERDRAW << 16


def test_window_text_is_part_zero(emu):
    user32.send(emu, emu.bar, sb.WM_SETTEXT, 0, emu.alloc_bytes(b"Done\0"))
    buf = emu.alloc(32)
    assert send(emu, sb.SB_GETTEXTA, 0, buf) == 4 and emu.cstr(buf) == b"Done"


def test_simple_mode_tells_the_parent(emu):
    assert send(emu, sb.SB_ISSIMPLE) == 0
    send(emu, sb.SB_SIMPLE, 1)
    assert send(emu, sb.SB_ISSIMPLE) == 1
    assert emu.heard == [(emu.bar, 7, sb.SBN_SIMPLEMODECHANGE)]
    send(emu, sb.SB_SETTEXTA, sb.SB_SIMPLEID, emu.alloc_bytes(b"Menu help\0"))
    assert send(emu, sb.SB_GETTEXTLENGTHA, sb.SB_SIMPLEID) == 9
