"""COMCTL32's tree view as treeview.py models it: items, selection, expanding, the keyboard and the notifications
the parent gets, in Windows' order."""

import struct

import pytest

from windowsharness import treeview as tv, user32
from windowsharness.emu import Emulator

WS_CHILD, WS_VISIBLE, WS_POPUP = 0x40000000, 0x10000000, 0x80000000
STYLE = WS_CHILD | WS_VISIBLE | tv.TVS_HASBUTTONS | tv.TVS_HASLINES | tv.TVS_LINESATROOT
NAMES = {tv.TVN_SELCHANGINGA: "SELCHANGING", tv.TVN_SELCHANGEDA: "SELCHANGED", tv.TVN_GETDISPINFOA: "GETDISPINFO",
         tv.TVN_ITEMEXPANDINGA: "EXPANDING", tv.TVN_ITEMEXPANDEDA: "EXPANDED", tv.TVN_DELETEITEMA: "DELETEITEM",
         tv.TVN_KEYDOWN: "KEYDOWN", tv.NM_SETFOCUS: "SETFOCUS", tv.NM_KILLFOCUS: "KILLFOCUS", tv.NM_CLICK: "CLICK",
         tv.NM_DBLCLK: "DBLCLK", tv.NM_RETURN: "RETURN"}


@pytest.fixture
def emu():
    emu = Emulator()
    emu.heard = []
    emu.answers = {}  # notification name → what the parent answers
    emu.texts = {}  # lParam → the text the parent gives for a callback item

    def parent(emu, win, msg, wparam, lparam):
        if msg == 0x004E:  # WM_NOTIFY
            code = struct.unpack("<i", emu.read(lparam + 8, 4))[0]
            name = NAMES.get(code, code)
            detail = None
            if code in (tv.TVN_SELCHANGINGA, tv.TVN_SELCHANGEDA, tv.TVN_ITEMEXPANDINGA, tv.TVN_ITEMEXPANDEDA,
                        tv.TVN_DELETEITEMA):
                action = emu.u32(lparam + 12)
                old, new = emu.u32(lparam + 16 + 4), emu.u32(lparam + 56 + 4)
                detail = (action, emu.u32(lparam + 16 + 36), emu.u32(lparam + 56 + 36)) if code != \
                    tv.TVN_ITEMEXPANDINGA and code != tv.TVN_ITEMEXPANDEDA else (action, new)
                if code == tv.TVN_DELETEITEMA:
                    detail = emu.u32(lparam + 16 + 36)  # the item's lParam
            elif code == tv.TVN_GETDISPINFOA:
                mask, param, buf = emu.u32(lparam + 12), emu.u32(lparam + 48), emu.u32(lparam + 28)
                if mask & tv.TVIF_TEXT:
                    emu.write(buf, emu.texts.get(param, b"") + b"\0")
                if mask & tv.TVIF_CHILDREN:
                    emu.write(lparam + 44, struct.pack("<i", 1))
                detail = (mask, param)
            elif code == tv.TVN_KEYDOWN:
                detail = struct.unpack("<H", emu.read(lparam + 12, 2))[0]
            emu.heard.append((name, detail))
            return emu.answers.get(name, 0)
        return user32.default_proc(emu, win.hwnd, msg, wparam, lparam)

    user32._state(emu)["classes"]["PARENT"] = user32.WindowClass("PARENT", 0, 0, python_proc=parent)
    emu.parent = user32.create_window(emu, 0, emu.alloc_bytes(b"PARENT\0"), 0, WS_POPUP | WS_VISIBLE, 0, 0, 300, 300,
                                      0, 0, 0, 0)
    emu.tree = user32.create_window(emu, 0, emu.alloc_bytes(b"SysTreeView32\0"), 0, STYLE, 0, 0, 200, 160,
                                    emu.parent, 77, 0, 0)
    return emu


def send(emu, msg, wparam=0, lparam=0):
    return user32.send(emu, emu.tree, msg, wparam, lparam)


def add(emu, text, parent=tv.TVI_ROOT, after=tv.TVI_LAST, param=0, children=None):
    mask = tv.TVIF_TEXT | tv.TVIF_PARAM | (tv.TVIF_CHILDREN if children is not None else 0)
    p_text = tv.TEXTCALLBACK if text is None else emu.alloc_bytes(text + b"\0")
    data = struct.pack("<II", parent, after) + struct.pack("<10I", mask, 0, 0, 0, p_text, 0, 0, 0,
                                                            (children or 0) & 0xFFFFFFFF, param)
    return send(emu, tv.TVM_INSERTITEMA, 0, emu.alloc_bytes(data))


def text(emu, handle):
    buf = emu.alloc(64)
    item = emu.alloc_bytes(struct.pack("<10I", tv.TVIF_TEXT, handle, 0, 0, buf, 64, 0, 0, 0, 0))
    assert send(emu, tv.TVM_GETITEMA, 0, item)
    return emu.cstr(buf)


def state(emu, handle):
    item = emu.alloc_bytes(struct.pack("<10I", tv.TVIF_STATE, handle, 0, 0xFFFFFFFF, 0, 0, 0, 0, 0, 0))
    send(emu, tv.TVM_GETITEMA, 0, item)
    return emu.u32(item + 8)


def folders(emu):
    """Personal Folders, with Inbox (and a Projects folder under it) and Deleted Items."""
    top = add(emu, b"Personal Folders", param=1)
    inbox = add(emu, b"Inbox", top, param=2)
    projects = add(emu, b"Projects", inbox, param=3)
    deleted = add(emu, b"Deleted Items", top, param=4)
    return top, inbox, projects, deleted


def caret(emu):
    return send(emu, tv.TVM_GETNEXTITEM, tv.TVGN_CARET, 0)


def test_items_are_inserted_in_place_and_walked(emu):
    top, inbox, projects, deleted = folders(emu)
    first = add(emu, b"Calendar", top, tv.TVI_FIRST)
    sorted_ = add(emu, b"Drafts", top, tv.TVI_SORT)
    after = add(emu, b"Journal", top, inbox)
    children = []
    child = send(emu, tv.TVM_GETNEXTITEM, tv.TVGN_CHILD, top)
    while child:
        children.append(text(emu, child))
        child = send(emu, tv.TVM_GETNEXTITEM, tv.TVGN_NEXT, child)
    assert children == [b"Calendar", b"Drafts", b"Inbox", b"Journal", b"Deleted Items"]
    assert send(emu, tv.TVM_GETNEXTITEM, tv.TVGN_ROOT, 0) == top
    assert send(emu, tv.TVM_GETNEXTITEM, tv.TVGN_PARENT, projects) == inbox
    assert send(emu, tv.TVM_GETNEXTITEM, tv.TVGN_PREVIOUS, after) == inbox
    assert send(emu, tv.TVM_GETCOUNT) == 7 and len({first, sorted_, after, top, inbox, projects, deleted}) == 7
    assert emu.heard == []  # inserting tells the parent nothing


def test_selecting_tells_the_parent_before_and_after_and_shows_the_item(emu):
    top, inbox, projects, deleted = folders(emu)
    assert send(emu, tv.TVM_SELECTITEM, tv.TVGN_CARET, projects) == 1
    # Showing Projects expands its parents from the nearest up, as the user would (the parent hears of each)
    assert emu.heard == [("SELCHANGING", (tv.TVC_UNKNOWN, 0, 3)), ("SELCHANGED", (tv.TVC_UNKNOWN, 0, 3)),
                         ("EXPANDING", (tv.TVE_EXPAND, inbox)), ("EXPANDED", (tv.TVE_EXPAND, inbox)),
                         ("EXPANDING", (tv.TVE_EXPAND, top)), ("EXPANDED", (tv.TVE_EXPAND, top))]
    assert caret(emu) == projects and state(emu, projects) & tv.TVIS_SELECTED
    emu.heard.clear()
    emu.answers["SELCHANGING"] = 1  # the parent refuses
    assert send(emu, tv.TVM_SELECTITEM, tv.TVGN_CARET, deleted) == 0
    assert caret(emu) == projects and emu.heard == [("SELCHANGING", (tv.TVC_UNKNOWN, 3, 4))]


def test_expanding_from_the_program_tells_the_parent_only_the_first_time(emu):
    top, inbox, projects, deleted = folders(emu)
    assert send(emu, tv.TVM_EXPAND, tv.TVE_EXPAND, top) == 1
    assert [n for n, _ in emu.heard] == ["EXPANDING", "EXPANDED"]
    assert state(emu, top) & (tv.TVIS_EXPANDED | tv.TVIS_EXPANDEDONCE) == tv.TVIS_EXPANDED | tv.TVIS_EXPANDEDONCE
    emu.heard.clear()
    assert send(emu, tv.TVM_EXPAND, tv.TVE_COLLAPSE, top) == 1 and send(emu, tv.TVM_EXPAND, tv.TVE_EXPAND, top) == 1
    assert emu.heard == []
    assert send(emu, tv.TVM_EXPAND, tv.TVE_EXPAND, deleted) == 0  # nothing under it


def test_the_keyboard_moves_the_selection_and_opens_folders(emu):
    top, inbox, projects, deleted = folders(emu)
    user32.set_focus(emu, emu.tree)
    assert caret(emu) == top  # the focus selects the first item
    keys = {"down": 0x28, "up": 0x26, "right": 0x27, "left": 0x25, "home": 0x24, "end": 0x23, "back": 0x08}

    def press(name):
        send(emu, 0x0100, keys[name], 0)

    press("down")
    assert caret(emu) == top  # Personal Folders is closed, so nothing is below it
    press("right")
    assert caret(emu) == top and state(emu, top) & tv.TVIS_EXPANDED
    press("right")
    assert caret(emu) == inbox
    press("down")
    assert caret(emu) == deleted
    press("up"), press("right"), press("right")
    assert caret(emu) == projects
    press("back")
    assert caret(emu) == inbox
    press("left")
    assert not state(emu, inbox) & tv.TVIS_EXPANDED and caret(emu) == inbox
    press("left")
    assert caret(emu) == top
    press("end")
    assert caret(emu) == deleted
    assert ("KEYDOWN", 0x28) in emu.heard and ("SETFOCUS", None) in emu.heard


def test_typing_finds_an_item_by_its_text(emu):
    top, inbox, projects, deleted = folders(emu)
    send(emu, tv.TVM_EXPAND, tv.TVE_EXPAND, top)
    send(emu, tv.TVM_SELECTITEM, tv.TVGN_CARET, top)
    send(emu, 0x0102, ord("d"), 0)
    assert caret(emu) == deleted
    send(emu, 0x0102, ord("i"), 0)  # straight after: "di" matches nothing shown, so the selection stays
    assert caret(emu) == deleted
    buf = emu.alloc(16)
    assert send(emu, tv.TVM_GETISEARCHSTRINGA, 0, buf) == 2 and emu.cstr(buf) == b"di"


def test_deleting_tells_the_parent_of_each_item_and_moves_the_selection(emu):
    top, inbox, projects, deleted = folders(emu)
    send(emu, tv.TVM_SELECTITEM, tv.TVGN_CARET, projects)
    emu.heard.clear()
    assert send(emu, tv.TVM_DELETEITEM, 0, inbox) == 1
    assert emu.heard[:2] == [("DELETEITEM", 2), ("DELETEITEM", 3)]  # the item, then what is under it
    assert caret(emu) == deleted and send(emu, tv.TVM_GETCOUNT) == 2
    emu.heard.clear()
    user32.destroy_window(emu, emu.tree)
    assert emu.heard == [("DELETEITEM", 1), ("DELETEITEM", 4)]


def test_the_program_gives_the_text_of_callback_items(emu):
    item = add(emu, None, param=9, children=tv.CALLBACK)
    emu.texts[9] = b"Public Folders"
    assert text(emu, item) == b"Public Folders"
    assert emu.heard == [("GETDISPINFO", (tv.TVIF_TEXT, 9))]
    emu.heard.clear()
    assert send(emu, tv.TVM_EXPAND, tv.TVE_EXPAND, item) == 1  # the program says it has children
    assert [n for n, _ in emu.heard] == ["GETDISPINFO", "EXPANDING", "EXPANDED"]


def test_item_rectangles_and_hit_testing_follow_the_shown_rows(emu):
    top, inbox, projects, deleted = folders(emu)
    rect = emu.alloc(16)
    emu.put_u32(rect, inbox)
    assert send(emu, tv.TVM_GETITEMRECT, 0, rect) == 0  # Inbox isn't shown while its folder is closed
    send(emu, tv.TVM_EXPAND, tv.TVE_EXPAND, top)
    emu.put_u32(rect, inbox)
    assert send(emu, tv.TVM_GETITEMRECT, 1, rect) == 1
    left, row_top, right, bottom = struct.unpack("<4i", emu.read(rect, 16))
    height = send(emu, tv.TVM_GETITEMHEIGHT)
    assert row_top == height and bottom == 2 * height and left == 2 * send(emu, tv.TVM_GETINDENT) and right > left
    hit = emu.alloc_bytes(struct.pack("<iiII", left + 2, row_top + 2, 0, 0))
    assert send(emu, tv.TVM_HITTEST, 0, hit) == inbox and emu.u32(hit + 8) == tv.TVHT_ONITEMLABEL


def test_a_click_selects_and_a_double_click_opens(emu):
    top, inbox, projects, deleted = folders(emu)
    send(emu, tv.TVM_EXPAND, tv.TVE_EXPAND, top)
    height = send(emu, tv.TVM_GETITEMHEIGHT)
    indent = send(emu, tv.TVM_GETINDENT)
    point = ((height + 2) << 16) | (2 * indent + 4)
    send(emu, 0x0201, 1, point)  # WM_LBUTTONDOWN on Inbox
    assert caret(emu) == inbox and user32.GetFocus(emu) == emu.tree
    send(emu, 0x0203, 1, point)  # WM_LBUTTONDBLCLK
    assert state(emu, inbox) & tv.TVIS_EXPANDED
    assert ("SELCHANGED", (tv.TVC_BYMOUSE, 1, 2)) in emu.heard and ("DBLCLK", None) in emu.heard
