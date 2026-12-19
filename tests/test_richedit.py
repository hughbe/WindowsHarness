"""Rich Edit 2.0 as richedit.py stands in for it: typing and editing keys, the selection messages, the event mask
that decides what the parent hears, and Tab in a dialog."""

import struct

import pytest

from windowsharness import mapi, richedit as re_, user32
from windowsharness.emu import Emulator

WS_CHILD, WS_VISIBLE, WS_POPUP = 0x40000000, 0x10000000, 0x80000000


@pytest.fixture
def emu():
    emu = Emulator()
    re_._register(emu)
    emu.heard = []

    def parent(emu, win, msg, wparam, lparam):
        if msg == 0x0111:  # WM_COMMAND
            emu.heard.append(("command", wparam >> 16))
        elif msg == 0x004E:  # WM_NOTIFY
            code, a, b = struct.unpack("<iii", emu.read(lparam + 8, 12))
            emu.heard.append(("notify", code, a, b))
        elif msg == 0x0028:  # WM_NEXTDLGCTL
            emu.heard.append(("next", wparam))
        return user32.default_proc(emu, win.hwnd, msg, wparam, lparam)

    user32._state(emu)["classes"]["PARENT"] = user32.WindowClass("PARENT", 0, 0, python_proc=parent)
    emu.parent = user32.create_window(emu, 0, emu.alloc_bytes(b"PARENT\0"), 0, WS_POPUP | WS_VISIBLE, 0, 0, 300, 200,
                                      0, 0, 0, 0)
    emu.box = user32.create_window(emu, 0, emu.alloc_bytes(b"RichEdit20A\0"), emu.alloc_bytes(b"\0"),
                                   WS_CHILD | WS_VISIBLE, 0, 0, 200, 20, emu.parent, 7, 0, 0)
    return emu


def send(emu, msg, wparam=0, lparam=0):
    return user32.send(emu, emu.box, msg, wparam, lparam)


def text(emu):
    return user32.windows(emu)[emu.box].text


def typed(emu, s):
    for ch in s:
        send(emu, 0x0102, ch)


def sel(emu):
    p = emu.alloc(8)
    send(emu, re_.EM_EXGETSEL, 0, p)
    return struct.unpack("<ii", emu.read(p, 8))


def test_typing_and_the_editing_keys(emu):
    typed(emu, b"Budgt")
    send(emu, 0x0100, 0x25)  # Left
    typed(emu, b"e")
    assert text(emu) == b"Budget" and sel(emu) == (5, 5)
    send(emu, 0x0100, 0x24)  # Home
    send(emu, 0x0100, 0x2E)  # Delete
    typed(emu, b"b\x08B")  # b, Backspace, B
    assert text(emu) == b"Budget"
    emu.state["keys_down"] = {0x10}  # Shift held: End selects to the end
    send(emu, 0x0100, 0x23)
    emu.state["keys_down"] = set()
    assert sel(emu) == (1, 6)
    typed(emu, b"x")
    assert text(emu) == b"Bx"


def test_the_parent_hears_of_changes_only_when_its_event_mask_asks(emu):
    send(emu, 0x0007)  # WM_SETFOCUS: always told
    typed(emu, b"a")
    assert emu.heard == [("command", re_.EN_SETFOCUS)]
    assert send(emu, re_.EM_SETEVENTMASK, 0, re_.ENM_CHANGE | re_.ENM_SELCHANGE) == 0
    typed(emu, b"b")
    assert emu.heard[1:] == [("notify", re_.EN_SELCHANGE, 2, 2), ("command", re_.EN_CHANGE)]
    assert send(emu, re_.EM_GETMODIFY) == 1


def test_selection_and_text_messages(emu):
    user32.send(emu, emu.box, 0x000C, 0, emu.alloc_bytes(b"Hello world\0"))  # WM_SETTEXT: the caret to the start
    assert sel(emu) == (0, 0)
    send(emu, re_.EM_EXSETSEL, 0, emu.alloc_bytes(struct.pack("<ii", 6, -1)))
    buf = emu.alloc(32)
    assert send(emu, re_.EM_GETSELTEXT, 0, buf) == 5 and emu.cstr(buf) == b"world"
    send(emu, re_.EM_REPLACESEL, 0, emu.alloc_bytes(b"there\0"))
    assert text(emu) == b"Hello there"
    range_ = emu.alloc_bytes(struct.pack("<iiI", 0, 5, buf))
    assert send(emu, re_.EM_GETTEXTRANGE, 0, range_) == 5 and emu.cstr(buf) == b"Hello"
    send(emu, re_.EM_SETSEL, 0, 0xFFFFFFFF)  # (0, -1): everything
    assert sel(emu) == (0, 11)


def test_the_limit_stops_typing_and_says_so(emu):
    send(emu, re_.EM_EXLIMITTEXT, 0, 3)
    typed(emu, b"abcd")
    assert text(emu) == b"abc" and ("command", re_.EN_MAXTEXT) in emu.heard


def test_in_a_dialog_tab_moves_to_the_next_control(emu):
    code = send(emu, 0x0087, 0, emu.alloc(28))  # WM_GETDLGCODE with a message: dialog mode
    assert code == re_.DLGC_WANTCHARS | re_.DLGC_WANTTAB | re_.DLGC_WANTARROWS | re_.DLGC_HASSETSEL
    send(emu, 0x0100, 0x09)
    assert emu.heard == [("next", 0)]


class Counted(re_.MapiObject):
    """An OLE object that keeps its reference count."""

    interface = "IOleObject"


class Callback(re_.MapiObject):
    """An IRichEditOleCallback that keeps the objects it is told are deleted."""

    interface = "IRichEditOleCallback"

    def __init__(self, emu):
        super().__init__(emu)
        self.deleted = []

    def DeleteObject(self, emu, p_object):
        self.deleted.append(p_object)
        return 0


def reobject(emu, cp, obj, user=0):
    return emu.alloc_bytes(struct.pack("<Ii16sIIIiiIII", re_.REOBJECT_SIZE, cp, b"\x11" * 16, obj.address if obj else 0,
                                       0, 0, 0, 0, 1, 0, user))


def ole_of(emu):
    out = emu.alloc(4)
    assert send(emu, re_.EM_GETOLEINTERFACE, 0, out) == 1
    return mapi.objects(emu)[emu.u32(out)]


def test_an_object_takes_a_character_and_goes_when_its_text_does(emu):
    """InsertObject puts the object at the selection as one character; GetObject finds it by index, at the
    selection or by position, AddRef'ing what it gives; deleting its character tells the callback, then lets it
    go."""
    callback = Callback(emu)
    send(emu, re_.EM_SETOLECALLBACK, 0, callback.address)
    typed(emu, b"ab")
    ole = ole_of(emu)
    first, second = Counted(emu), Counted(emu)
    assert ole.InsertObject(emu, reobject(emu, 1, first, user=5)) == 0  # between a and b
    assert ole.InsertObject(emu, reobject(emu, -1, second)) == 0  # at the selection, after the first
    assert text(emu) == b"a  b" and ole.GetObjectCount(emu) == 2 and first.refs == 2
    out = reobject(emu, 0, None)
    assert ole.GetObject(emu, 0, out, re_.REO_GETOBJ_POLEOBJ) == 0
    cp, poleobj = struct.unpack_from("<i", emu.read(out + 4, 4))[0], emu.u32(out + 24)
    assert (cp, poleobj, emu.u32(out + 52), first.refs) == (1, first.address, 5, 3)
    emu.write(out + 4, struct.pack("<i", 2))
    assert ole.GetObject(emu, 0xFFFFFFFE, out, 0) == 0 and emu.u32(out + 24) == 0  # by position, no pointer asked
    typed(emu, b"c")  # typing moves the objects after the caret
    assert sorted(re_._objects(user32.windows(emu)[emu.box])) == [1, 2]
    send(emu, re_.EM_SETSEL, 1, 2)
    send(emu, 0x0100, 0x2E)  # Delete removes the first object
    assert callback.deleted == [first.address] and first.refs == 2 and ole.GetObjectCount(emu) == 1
    user32.DestroyWindow(emu, emu.box)
    assert second.refs == 1 and callback.refs == 1


def test_streaming_out_rtf_and_back_in(emu):
    """SF_RTF writes the text as RTF in the control's font; RTF streamed back in gives the text again."""
    typed(emu, b"Hi {there}")
    font = struct.pack("<IIIiiIBB32s", 60, 0xA0000000, 0, 240, 0, 0, 0, 0, b"Arial")  # CFM_FACE | CFM_SIZE, 12 pt
    send(emu, re_.EM_SETCHARFORMAT, 0, emu.alloc_bytes(font))
    written, source = [], []

    def stream_out(emu, cookie, buf, count, p_done):
        written.append(emu.read(buf, count))
        emu.put_u32(p_done, count)
        return 0

    def stream_in(emu, cookie, buf, count, p_done):
        piece, source[:] = source[:count], source[count:]
        emu.write(buf, bytes(piece))
        emu.put_u32(p_done, len(piece))
        return 0

    edit_out = emu.alloc_bytes(struct.pack("<III", 0, 0, emu.add_stub("TEST", "out", stream_out, 4)))
    send(emu, re_.EM_STREAMOUT, re_.SF_RTF, edit_out)
    rtf_text = b"".join(written)
    # RICHED20's own RTF (rtf.from_text): 12 points is RTF's default size (\\fs24), which it doesn't write
    assert rtf_text.startswith(b"{\\rtf1") and b"{\\f0\\fnil\\fcharset0 Arial;}" in rtf_text
    assert b"\\pard\\f0 Hi \\{there\\}\\par" in rtf_text
    source[:] = b"{\\rtf1{\\fonttbl{\\f0 Arial;}}\\pard One\\par Two\\par}"
    edit_in = emu.alloc_bytes(struct.pack("<III", 0, 0, emu.add_stub("TEST", "in", stream_in, 4)))
    send(emu, re_.EM_STREAMIN, re_.SF_RTF, edit_in)
    assert text(emu) == b"One\rTwo"
