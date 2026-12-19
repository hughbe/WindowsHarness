"""Windows' activation, focus and dialog keyboard, as user32 models them: the messages each change sends, in
Windows' order."""

import struct

import pytest

from windowsharness import user32
from windowsharness.emu import Emulator

WM_ACTIVATE, WM_SETFOCUS, WM_KILLFOCUS, WM_SHOWWINDOW = 0x6, 0x7, 0x8, 0x18
WM_ACTIVATEAPP, WM_NCACTIVATE, WM_COMMAND = 0x1C, 0x86, 0x111
WS_CHILD, WS_VISIBLE, WS_TABSTOP, WS_POPUP = 0x40000000, 0x10000000, 0x10000, 0x80000000
TRACKED = {WM_ACTIVATE, WM_SETFOCUS, WM_KILLFOCUS, WM_SHOWWINDOW, WM_ACTIVATEAPP, WM_NCACTIVATE, WM_COMMAND}


@pytest.fixture
def emu():
    emu = Emulator()
    emu.seen = []

    def record(emu, win, msg, wparam, lparam):
        if msg in TRACKED:
            emu.seen.append((win.hwnd, msg, wparam, lparam))
        return user32.default_proc(emu, win.hwnd, msg, wparam, lparam)

    user32._state(emu)["classes"]["REC"] = user32.WindowClass("REC", 0, 0, python_proc=record)
    return emu


def make(emu, style=0, parent=0, ident=0, cls=b"REC", text=b""):
    return user32.create_window(emu, 0, emu.alloc_bytes(cls + b"\0"), emu.alloc_bytes(text + b"\0"), style,
                                0, 0, 100, 20, parent, ident, 0, 0)


def test_a_visible_top_level_window_is_shown_after_create_and_activated(emu):
    hwnd = make(emu, WS_VISIBLE)
    assert emu.seen == [
        (hwnd, WM_SHOWWINDOW, 1, 0),
        (hwnd, WM_ACTIVATEAPP, 1, 0),
        (hwnd, WM_NCACTIVATE, 1, 0),
        (hwnd, WM_ACTIVATE, 1, 0),
        (hwnd, WM_SETFOCUS, 0, 0),  # DefWindowProc gives the window activated the focus
    ]
    assert user32.GetActiveWindow(emu) == hwnd == user32.GetFocus(emu)


def test_activation_moves_with_messages_to_both_windows(emu):
    one = make(emu, WS_VISIBLE)
    two = make(emu, WS_VISIBLE | WS_POPUP)
    emu.seen.clear()
    assert user32.SetActiveWindow(emu, one) == two
    assert emu.seen == [
        (two, WM_NCACTIVATE, 0, one),
        (two, WM_ACTIVATE, 0, one),
        (one, WM_NCACTIVATE, 1, 0),
        (one, WM_ACTIVATE, 1, two),
        (two, WM_KILLFOCUS, one, 0),
        (one, WM_SETFOCUS, two, 0),
    ]


def test_show_na_does_not_activate(emu):
    one = make(emu, WS_VISIBLE)
    two = make(emu)
    user32.ShowWindow(emu, two, 8)  # SW_SHOWNA
    assert user32.GetActiveWindow(emu) == one
    assert user32.IsWindowVisible(emu, two)


def test_set_focus_on_a_child_activates_its_window(emu):
    one = make(emu, WS_VISIBLE)
    two = make(emu, WS_VISIBLE)
    child = make(emu, WS_CHILD | WS_VISIBLE, parent=one)
    assert user32.GetActiveWindow(emu) == two
    user32.SetFocus(emu, child)
    assert user32.GetActiveWindow(emu) == one
    assert user32.GetFocus(emu) == child


def test_hiding_the_active_window_activates_its_owner(emu):
    owner = make(emu, WS_VISIBLE)
    popup = make(emu, WS_VISIBLE | WS_POPUP, parent=owner)
    assert user32.GetActiveWindow(emu) == popup
    user32.ShowWindow(emu, popup, 0)
    assert user32.GetActiveWindow(emu) == owner


def test_destroying_the_focus_window_leaves_no_stale_focus(emu):
    top = make(emu, WS_VISIBLE)
    child = make(emu, WS_CHILD | WS_VISIBLE, parent=top)
    user32.SetFocus(emu, child)
    user32.DestroyWindow(emu, child)
    assert user32.GetFocus(emu) == top


def test_style_and_visibility_agree(emu):
    hwnd = make(emu)
    user32.ShowWindow(emu, hwnd, 5)
    assert user32.GetWindowLongA(emu, hwnd, user32.GWL_STYLE & 0xFFFFFFFF) & WS_VISIBLE
    user32.EnableWindow(emu, hwnd, 0)
    assert user32.GetWindowLongA(emu, hwnd, user32.GWL_STYLE & 0xFFFFFFFF) & 0x08000000  # WS_DISABLED
    assert not user32.IsWindowEnabled(emu, hwnd)


def test_an_activation_that_activates_another_window_does_not_loop(emu):
    """A window that hides itself when it is deactivated: Windows records the new active window before telling the
    old one, so the hide does not activate anything again."""
    first = make(emu, WS_VISIBLE)
    second = make(emu, WS_VISIBLE | WS_POPUP)

    def hide_on_deactivate(emu, win, msg, wparam, lparam):
        if msg == WM_ACTIVATE and wparam & 0xFFFF == 0:
            user32.ShowWindow(emu, win.hwnd, 0)
        return user32.default_proc(emu, win.hwnd, msg, wparam, lparam)

    user32.windows(emu)[second].cls = user32.WindowClass("HIDER", 0, 0, python_proc=hide_on_deactivate)
    user32.SetActiveWindow(emu, first)
    assert user32.GetActiveWindow(emu) == first
    assert not user32.IsWindowVisible(emu, second)


# ----- the dialog keyboard ------------------------------------------------------------------------------------------


@pytest.fixture
def dialog(emu):
    """A dialog window with an edit box, an OK button and a Cancel button, each a tab stop."""
    dlg = make(emu, WS_VISIBLE | WS_POPUP)
    commands = []

    def dlg_proc(emu, win, msg, wparam, lparam):
        if msg == WM_COMMAND:
            commands.append(wparam)
            return 0
        return user32.dialog_default(emu, win.hwnd, msg, wparam, lparam)

    user32.windows(emu)[dlg].cls = user32.WindowClass("DLG", 0, 0, python_proc=dlg_proc)
    label = make(emu, WS_CHILD | WS_VISIBLE, dlg, 100, b"STATIC", b"&Name:")
    edit = make(emu, WS_CHILD | WS_VISIBLE | WS_TABSTOP, dlg, 101, b"EDIT")
    ok = make(emu, WS_CHILD | WS_VISIBLE | WS_TABSTOP | 1, dlg, 1, b"BUTTON", b"OK")  # BS_DEFPUSHBUTTON
    cancel = make(emu, WS_CHILD | WS_VISIBLE | WS_TABSTOP, dlg, 2, b"BUTTON", b"Cancel")
    box = make(emu, WS_CHILD | WS_VISIBLE | WS_TABSTOP | 3, dlg, 3, b"BUTTON", b"&Match case")  # BS_AUTOCHECKBOX
    user32.SetFocus(emu, edit)
    return {"dlg": dlg, "label": label, "edit": edit, "ok": ok, "cancel": cancel, "box": box, "commands": commands}


def key(emu, d, vk, msg=0x100):
    p = emu.alloc(28)
    emu.write(p, struct.pack("<4I", user32.GetFocus(emu), msg, vk, 0))
    return user32.IsDialogMessageA(emu, d["dlg"], p)


def test_tab_moves_between_tab_stops(emu, dialog):
    key(emu, dialog, 0x09)
    assert user32.GetFocus(emu) == dialog["ok"]
    emu.state.setdefault("keys_down", set()).add(0x10)  # Shift
    key(emu, dialog, 0x09)
    assert user32.GetFocus(emu) == dialog["edit"]


def test_enter_presses_the_default_button_and_escape_cancel(emu, dialog):
    key(emu, dialog, 0x0D)
    key(emu, dialog, 0x1B)
    assert dialog["commands"] == [1, 2]


def test_enter_on_a_focused_push_button_presses_it(emu, dialog):
    user32.SetFocus(emu, dialog["cancel"])
    key(emu, dialog, 0x0D)
    assert dialog["commands"] == [2]


def test_typing_goes_into_the_edit_box(emu, dialog):
    for ch in b"Bob":
        key(emu, dialog, ch, 0x102)  # WM_CHAR
    assert user32.windows(emu)[dialog["edit"]].text == b"Bob"
    assert dialog["commands"] == [0x03000065] * 3  # EN_CHANGE from 101


def test_home_and_shift_end_select_the_edit_box_s_text_and_typing_replaces_it(emu, dialog):
    for ch in b"Bob Jones":
        key(emu, dialog, ch, 0x102)  # WM_CHAR
    edit = dialog["edit"]
    key(emu, dialog, 0x24)  # Home: the caret to the start, nothing selected
    assert user32.send(emu, edit, 0x00B0) == 0  # EM_GETSEL
    emu.state.setdefault("keys_down", set()).add(0x10)  # Shift
    key(emu, dialog, 0x23)  # Shift+End: selected from the start to the end
    emu.state["keys_down"].discard(0x10)
    assert user32.send(emu, edit, 0x00B0) == (9 << 16)
    for ch in b"Kim":
        key(emu, dialog, ch, 0x102)
    assert user32.windows(emu)[edit].text == b"Kim"


def test_left_shift_right_and_delete_in_the_edit_box(emu, dialog):
    for ch in b"abcd":
        key(emu, dialog, ch, 0x102)
    edit = dialog["edit"]
    key(emu, dialog, 0x25)  # Left: before d
    key(emu, dialog, 0x25)  # before c
    key(emu, dialog, 0x2E)  # Delete: c goes
    assert user32.windows(emu)[edit].text == b"abd"
    emu.state.setdefault("keys_down", set()).add(0x10)
    key(emu, dialog, 0x27)  # Shift+Right: d selected
    emu.state["keys_down"].discard(0x10)
    key(emu, dialog, 0x2E)  # Delete: the selection goes
    assert user32.windows(emu)[edit].text == b"ab"
    assert dialog["commands"][-1] == 0x03000065  # EN_CHANGE


def test_a_mnemonic_clicks_a_check_box_and_a_label_focuses_what_follows(emu, dialog):
    user32.SetFocus(emu, dialog["ok"])
    key(emu, dialog, ord("m"), 0x106)  # WM_SYSCHAR: Alt+M
    assert user32.windows(emu)[dialog["box"]].control["check"] == 1
    assert dialog["commands"] == [3]
    key(emu, dialog, ord("n"), 0x106)  # Alt+N: the label, so the edit box after it
    assert user32.GetFocus(emu) == dialog["edit"]


# ----- the frame and the client area --------------------------------------------------------------------------------


def test_an_overlapped_window_with_a_menu_has_a_smaller_client_area(emu):
    menu = user32.CreateMenu(emu)
    hwnd = user32.create_window(emu, 0, emu.alloc_bytes(b"REC\0"), 0, 0x00CF0000, 10, 20, 400, 300, 0, menu, 0, 0)
    p = emu.alloc(16)
    user32.GetClientRect(emu, hwnd, p)
    # a thick frame of 4 on each side, a caption of 19 and a menu bar of 19
    assert struct.unpack("<4i", emu.read(p, 16)) == (0, 0, 400 - 8, 300 - 8 - 19 - 19)
    emu.write(p, struct.pack("<2i", 0, 0))
    user32.ClientToScreen(emu, hwnd, p)
    assert struct.unpack("<2i", emu.read(p, 8)) == (10 + 4, 20 + 4 + 19 + 19)


def _module_with_menu(emu, ident: int) -> int:
    """A loaded module whose one resource is menu `ident` (a File popup with Close, command 1); returns its handle."""
    from types import SimpleNamespace

    from windowsharness.emu import Module

    text = lambda t: t.encode("utf-16-le") + b"\0\0"  # noqa: E731
    data = struct.pack("<HH", 0, 0) + struct.pack("<H", 0x10 | 0x80) + text("&File") + struct.pack("<HH", 0x80, 1) \
        + text("&Close")
    base = emu.alloc(0x1000)
    emu.write(base + 0x100, data)
    entry = lambda **kw: SimpleNamespace(name=None, **kw)  # noqa: E731
    lang = entry(id=0x409, data=SimpleNamespace(struct=SimpleNamespace(OffsetToData=0x100, Size=len(data))))
    menus = entry(id=4, directory=SimpleNamespace(entries=[entry(id=ident, directory=SimpleNamespace(entries=[lang]))]))
    pe = SimpleNamespace(DIRECTORY_ENTRY_RESOURCE=SimpleNamespace(entries=[menus]))
    emu.modules[base] = Module(("MENUS",), base, pe, b"", {}, {}, "MENUS.DLL")
    return base


def test_a_dialog_whose_template_names_a_menu_has_that_menu_above_its_client_area(emu):
    # As Wine's DIALOG_CreateIndirect: the template's menu is loaded from the dialog's module (LoadMenuW), given to the
    # window (CreateWindowEx's hMenu), and the window is made taller by the menu bar (AdjustWindowRectEx with bMenu).
    inst = _module_with_menu(emu, 1500)
    popup = 0x80000000 | 0x00C00000 | 0x00080000  # WS_POPUP | WS_CAPTION | WS_SYSMENU, no DS_SETFONT
    named = struct.pack("<IIHhhhh", popup, 0, 0, 0, 0, 100, 50) + struct.pack("<HH", 0xFFFF, 1500) \
        + "REC".encode("utf-16-le") + b"\0\0" + b"\0\0"
    plain = struct.pack("<IIHhhhh", popup, 0, 0, 0, 0, 100, 50) + b"\0\0" + "REC".encode("utf-16-le") + b"\0\0" \
        + b"\0\0"
    with_menu = user32.CreateDialogIndirectParamA(emu, inst, emu.alloc_bytes(named), 0, 0, 0)
    without = user32.CreateDialogIndirectParamA(emu, inst, emu.alloc_bytes(plain), 0, 0, 0)
    menu = user32.GetMenu(emu, with_menu)
    assert user32.GetMenu(emu, without) == 0 and menu != 0
    assert user32.GetMenuItemCount(emu, menu) == 1 and user32.GetMenuItemID(emu, user32.GetSubMenu(emu, menu, 0), 0) == 1
    p = emu.alloc(16)
    sizes = []
    for hwnd in (with_menu, without):
        user32.GetClientRect(emu, hwnd, p)
        client = struct.unpack("<4i", emu.read(p, 16))
        user32.GetWindowRect(emu, hwnd, p)
        window = struct.unpack("<4i", emu.read(p, 16))
        sizes.append((client[2:], window[2] - window[0], window[3] - window[1]))
    # the same client area from the template; the window with the menu is a menu bar (19) taller
    assert sizes[0][0] == sizes[1][0] and sizes[0][1] == sizes[1][1] and sizes[0][2] == sizes[1][2] + 19


def test_a_vertical_up_down_control_takes_its_default_width(emu):
    # As Wine's UpDownWindowProc at WM_CREATE: a vertical up-down is made DEFAULT_WIDTH (16) wide, keeping its height,
    # whatever width it was created with; one with UDS_HORZ keeps its width. Outlook's date box makes one as wide as
    # itself (CreateUpDownControl) and divides by what is left of its width after the up-down.
    from windowsharness import comctl32

    top = user32.create_window(emu, 0, emu.alloc_bytes(b"REC\0"), 0, 0x00C00000, 0, 0, 300, 200, 0, 0, 0, 0)
    vertical = comctl32.CreateUpDownControl(emu, WS_CHILD | 0x10000000 | 0x20, 0, 0, 117, 20, top, 0, 0, top, 2, 0, 1)
    horizontal = comctl32.CreateUpDownControl(emu, WS_CHILD | 0x40, 0, 30, 117, 20, top, 0, 0, 0, 2, 0, 1)
    p = emu.alloc(16)
    sizes = []
    for hwnd in (vertical, horizontal):
        user32.GetWindowRect(emu, hwnd, p)
        left, top_, right, bottom = struct.unpack("<4i", emu.read(p, 16))
        sizes.append((right - left, bottom - top_))
    assert sizes == [(16, 20), (117, 20)]


def test_adjust_window_rect_is_the_inverse(emu):
    p = emu.alloc(16)
    emu.write(p, struct.pack("<4i", 0, 0, 200, 100))
    user32.AdjustWindowRectEx(emu, p, 0x00C80000 | 0x80000000, 0, 0x1)  # a popup dialog frame with WS_EX_DLGMODALFRAME
    assert struct.unpack("<4i", emu.read(p, 16)) == (-3, -3 - 19, 203, 103)


def test_a_child_with_a_client_edge_is_placed_in_its_parent_client_area(emu):
    top = user32.create_window(emu, 0, emu.alloc_bytes(b"REC\0"), 0, 0x00C00000, 0, 0, 300, 200, 0, 0, 0, 0)
    child = user32.create_window(emu, 0x200, emu.alloc_bytes(b"REC\0"), 0, WS_CHILD, 5, 6, 50, 40, top, 1, 0, 0)
    p = emu.alloc(16)
    user32.GetWindowRect(emu, child, p)
    assert struct.unpack("<4i", emu.read(p, 16)) == (3 + 5, 3 + 19 + 6, 3 + 5 + 50, 3 + 19 + 6 + 40)
    user32.GetClientRect(emu, child, p)
    assert struct.unpack("<4i", emu.read(p, 16)) == (0, 0, 46, 36)


def test_move_window_sends_the_position_messages_and_only_the_size_that_changed(emu):
    hwnd = make(emu, WS_VISIBLE)
    seen = []
    cls = user32.windows(emu)[hwnd].cls

    def record(emu, win, msg, wparam, lparam):
        if msg in (0x46, 0x47, 0x3, 0x5):  # WM_WINDOWPOSCHANGING, WM_WINDOWPOSCHANGED, WM_MOVE, WM_SIZE
            seen.append(msg)
        return user32.default_proc(emu, win.hwnd, msg, wparam, lparam)

    cls.python_proc = record
    user32.MoveWindow(emu, hwnd, 10, 10, 100, 20, 1)  # moved, the same size
    assert seen == [0x46, 0x47, 0x3]
    seen.clear()
    user32.MoveWindow(emu, hwnd, 10, 10, 120, 20, 1)  # resized, in the same place
    assert seen == [0x46, 0x47, 0x5]


# ----- list boxes: the keyboard and owner drawing -------------------------------------------------------------------


def list_box(emu, style, items=3):
    """A list box in a REC parent that records what the list asks it; returns (parent, list box, asked)."""
    parent = make(emu, WS_VISIBLE)
    asked = []

    def owner(emu, win, msg, wparam, lparam):
        if msg in (0x2E, 0x2F):  # WM_VKEYTOITEM, WM_CHARTOITEM
            asked.append((msg, wparam & 0xFFFF, wparam >> 16))
            return emu.answer
        if msg == 0x2B:  # WM_DRAWITEM
            asked.append((msg,) + struct.unpack("<5I", emu.read(lparam, 20)) + struct.unpack("<4i", emu.read(lparam + 28, 16)))
            return 1
        if msg == 0x2C:  # WM_MEASUREITEM
            emu.write(lparam + 16, struct.pack("<I", 20))
            return 1
        return user32.default_proc(emu, win.hwnd, msg, wparam, lparam)

    user32.windows(emu)[parent].cls = user32.WindowClass("OWNER", 0, 0, python_proc=owner)
    box = user32.create_window(emu, 0, emu.alloc_bytes(b"LISTBOX\0"), 0, WS_CHILD | WS_VISIBLE | style, 0, 0, 100, 50,
                               parent, 7, 0, 0)
    for i in range(items):
        user32.send(emu, box, 0x0180, 0, emu.alloc_bytes(b"item %d\0" % i) if not style & 0x30 else 0x100 + i)
    emu.answer = 0xFFFFFFFF
    return parent, box, asked


def test_a_list_box_that_wants_the_keyboard_asks_its_owner_first(emu):
    _, box, asked = list_box(emu, 0x400 | 0x1)  # LBS_WANTKEYBOARDINPUT, LBS_NOTIFY
    user32.send(emu, box, 0x0100, 0x28)  # Down: the owner answers -1, so the list box moves
    assert asked == [(0x2E, 0x28, 0)] and user32.send(emu, box, 0x0188) == 0
    emu.answer = 0xFFFFFFFE  # -2: the owner handled it
    user32.send(emu, box, 0x0100, 0x28)
    assert user32.send(emu, box, 0x0188) == 0
    emu.answer = 2  # an index: the selection goes there
    user32.send(emu, box, 0x0100, 0x20)
    assert user32.send(emu, box, 0x0188) == 2
    asked.clear()
    user32.send(emu, box, 0x0102, ord("i"))  # WM_CHAR in a box with strings: no WM_CHARTOITEM
    assert asked == []


def test_a_list_box_hears_a_double_click_and_tells_its_parent(emu):
    """Windows registers the LISTBOX class with CS_DBLCLKS, so the second press of a double click comes as
    WM_LBUTTONDBLCLK, which a list box with LBS_NOTIFY tells its parent as LBN_DBLCLK."""
    parent, box, _ = list_box(emu, 0x1)  # LBS_NOTIFY
    told = []
    proc = user32.windows(emu)[parent].cls.python_proc

    def owner(emu, win, msg, wparam, lparam):
        if msg == 0x0111:  # WM_COMMAND
            told.append((wparam >> 16, wparam & 0xFFFF, lparam))
        return proc(emu, win, msg, wparam, lparam)

    user32.windows(emu)[parent].cls.python_proc = owner
    assert user32.windows(emu)[box].cls.style & 0x0008  # CS_DBLCLKS
    user32.click(emu, box, 4, 4, double=True)
    assert [m[1] for m in user32._state(emu)["queue"] if m[0] == box] == [0x0200, 0x0201, 0x0202, 0x0203, 0x0202]
    user32._state(emu)["queue"].clear()
    user32.send(emu, box, 0x0203, 0x1, (4 << 16) | 4)  # WM_LBUTTONDBLCLK
    assert told == [(2, 7, box)]  # LBN_DBLCLK from the list box, ID 7


def test_the_owner_hears_wm_deleteitem_while_the_item_is_still_in_the_list(emu):
    """WM_DELETEITEM comes before the item is taken out, as Wine's LISTBOX_RemoveItem sends it: the owner can
    still ask the list for the item's data, by its index. Destroying the list deletes its items, last first."""
    parent, box, _ = list_box(emu, 0x10, items=3)  # LBS_OWNERDRAWFIXED, data 0x100, 0x101, 0x102
    heard = []
    proc = user32.windows(emu)[parent].cls.python_proc

    def owner(emu, win, msg, wparam, lparam):
        if msg == 0x2D:  # WM_DELETEITEM
            index, data = struct.unpack("<5I", emu.read(lparam, 20))[2::2]
            heard.append((index, data, user32.send(emu, box, 0x0199, index)))  # LB_GETITEMDATA
            return 1
        return proc(emu, win, msg, wparam, lparam)

    user32.windows(emu)[parent].cls.python_proc = owner
    user32.send(emu, box, 0x0182, 0)  # LB_DELETESTRING
    assert heard == [(0, 0x100, 0x100)] and user32.send(emu, box, 0x018B) == 2
    heard.clear()
    user32.destroy_window(emu, box)
    assert heard == [(1, 0x102, 0x102), (0, 0x101, 0x101)]


def test_an_owner_drawn_list_box_is_measured_and_drawn_by_its_owner(emu):
    _, box, asked = list_box(emu, 0x10, items=4)  # LBS_OWNERDRAWFIXED, without LBS_HASSTRINGS
    user32.send(emu, box, 0x0186, 1)  # LB_SETCURSEL
    assert user32.send(emu, box, 0x01A1, 0) == 20  # LB_GETITEMHEIGHT: what WM_MEASUREITEM answered
    asked.clear()
    user32.send(emu, box, 0x000F)  # WM_PAINT: the items that fit, 20 pixels each in a 50-pixel box
    assert [a[3] for a in asked] == [0, 1, 2]
    assert asked[1][:6] == (0x2B, 2, 7, 1, 1, 1)  # ODT_LISTBOX, ID 7, item 1, ODA_DRAWENTIRE, ODS_SELECTED
    assert asked[1][6:] == (0, 20, 100, 40)


def test_set_window_pos_restacks_a_child_and_with_it_the_tab_order(emu, dialog):
    assert user32.GetNextDlgTabItem(emu, dialog["dlg"], 0, 0) == dialog["edit"]
    user32.set_window_pos(emu, dialog["box"], dialog["label"], 0, 0, 0, 0, 0x3)  # just below the label
    assert user32.GetNextDlgTabItem(emu, dialog["dlg"], 0, 0) == dialog["box"]
    user32.set_window_pos(emu, dialog["box"], 1, 0, 0, 0, 0, 0x3)  # HWND_BOTTOM
    assert user32.windows(emu)[dialog["dlg"]].children[-1] == dialog["box"]
    user32.set_window_pos(emu, dialog["box"], 0, 0, 0, 0, 0, 0x7)  # SWP_NOZORDER: stays
    assert user32.windows(emu)[dialog["dlg"]].children[-1] == dialog["box"]


@pytest.mark.parametrize("style, focused", [(WS_POPUP, "cancel"), (WS_CHILD | 0x400, None)])  # DS_CONTROL, hidden
def test_the_first_focus_is_looked_for_after_wm_initdialog(emu, dialog, style, focused):
    """WM_INITDIALOG may change the tab order; returning TRUE then gives the focus to the first tab stop as it is
    now (not for a hidden DS_CONTROL dialog)."""
    d = dialog

    def dlg_proc(emu, win, msg, wparam, lparam):
        if msg == 0x0110:
            user32.set_window_pos(emu, d["cancel"], 0, 0, 0, 0, 0, 0x3)  # HWND_TOP
            return 1
        return user32.dialog_default(emu, win.hwnd, msg, wparam, lparam)

    user32.windows(emu)[d["dlg"]].cls = user32.WindowClass("DLG2", 0, 0, python_proc=dlg_proc)
    user32.SetFocus(emu, 0)
    user32.init_dialog(emu, d["dlg"], style, 0)
    assert user32.GetFocus(emu) == (d[focused] if focused else 0)


def test_the_program_sees_shift_as_it_takes_each_key(emu, dialog):
    """Shift+B typed and let go before the program looks: GetAsyncKeyState knows at once, GetKeyState only as the
    program takes the messages, so TranslateMessage still makes "B"."""
    user32.press(emu, 0x10, ord("B"))
    assert not user32.GetAsyncKeyState(emu, 0x10) and not user32.GetKeyState(emu, 0x10)
    msg = emu.alloc(28)
    taken = []
    while user32.PeekMessageA(emu, msg, 0, 0, 0, 1):
        taken.append((emu.u32(msg + 4), emu.u32(msg + 8), bool(user32.GetKeyState(emu, 0x10) & 0x8000)))
        user32.TranslateMessage(emu, msg)
        user32.DispatchMessageA(emu, msg)
    assert taken[:2] == [(0x100, 0x10, True), (0x100, ord("B"), True)]
    assert user32.windows(emu)[dialog["edit"]].text == b"B"


FVIRTKEY, FSHIFT, FCONTROL, FALT = 0x01, 0x04, 0x08, 0x10


def accelerators(emu, *entries):
    raw = b"".join(struct.pack("<BxHH", flags, key, cmd) for flags, key, cmd in entries)
    return user32.CreateAcceleratorTableA(emu, emu.alloc_bytes(raw), len(entries))


def translate(emu, hwnd, table, msg, wparam, lparam=0):
    return user32.TranslateAcceleratorA(emu, hwnd, table, emu.alloc_bytes(struct.pack("<4I", hwnd, msg, wparam,
                                                                                      lparam) + bytes(12)))


def test_an_accelerator_needs_exactly_its_shift_keys(emu):
    """Ctrl+N (a virtual-key entry with FCONTROL) becomes WM_COMMAND with 1 in the high word; N alone, or with Ctrl
    and Shift, does not."""
    hwnd = make(emu, WS_VISIBLE)
    table = accelerators(emu, (FVIRTKEY | FCONTROL, ord("N"), 0x123))
    emu.seen.clear()
    assert translate(emu, hwnd, table, 0x0100, ord("N")) == 0
    emu.state["keys_down"] = {0x11}
    assert translate(emu, hwnd, table, 0x0100, ord("N")) == 1
    emu.state["keys_down"] = {0x11, 0x10}
    assert translate(emu, hwnd, table, 0x0100, ord("N")) == 0
    assert [(m, w) for _, m, w, _ in emu.seen] == [(WM_COMMAND, 0x10123)]


def test_a_character_accelerator_matches_the_character_and_a_bad_table_nothing(emu):
    hwnd = make(emu, WS_VISIBLE)
    table = accelerators(emu, (0, ord("?"), 7))
    emu.seen.clear()
    assert translate(emu, hwnd, table, 0x0102, ord("?")) == 1  # WM_CHAR
    assert translate(emu, hwnd, table, 0x0100, ord("?")) == 0  # the key, not the character
    assert translate(emu, hwnd, 0xBAD, 0x0102, ord("?")) == 0 and emu.last_error == 1401
    assert [(m, w) for _, m, w, _ in emu.seen] == [(WM_COMMAND, 0x10007)]
    assert user32.DestroyAcceleratorTable(emu, table) and translate(emu, hwnd, table, 0x0102, ord("?")) == 0


def test_get_update_rgn_copies_the_update_region_and_gives_its_type(emu):
    from windowsharness import gdi32

    hwnd = make(emu, WS_VISIBLE)
    user32.windows(emu)[hwnd].update = None
    rgn = gdi32.CreateRectRgn(emu, 0, 0, 0, 0)
    assert user32.GetUpdateRgn(emu, hwnd, rgn, 0) == 1  # NULLREGION: nothing to paint
    user32.invalidate(emu, hwnd, [10, 2, 30, 8], False)
    assert user32.GetUpdateRgn(emu, hwnd, rgn, 0) == 2  # SIMPLEREGION
    assert gdi32.region_rects(emu, rgn) == [(10, 2, 30, 8)]
    assert user32.GetUpdateRgn(emu, 0xDEAD, rgn, 0) == 0  # ERROR: no such window


def test_ending_a_modal_dialog_enables_the_top_level_window_its_owner_is_in(emu):
    """A modal dialog given a child window (a property sheet's page) disables the page's top-level window, as
    Windows makes that the dialog's owner; EndDialog enables it again."""
    top = make(emu, WS_POPUP | WS_VISIBLE)
    page = make(emu, WS_CHILD | WS_VISIBLE, parent=top)
    dialog = make(emu, WS_POPUP | WS_VISIBLE, parent=page)
    user32.EnableWindow(emu, top, 0)
    user32.windows(emu)[dialog].modal = {"ended": False, "result": 0, "owner": top}
    user32.EndDialog(emu, dialog, 1)
    assert user32.windows(emu)[top].enabled


def test_a_class_of_pythons_superclassed_through_getclassinfo_runs_its_procedure(emu):
    """GetClassInfo gives a Python class (the list view) a window procedure address of its own. A class registered
    with that procedure (superclassing, as GetClassInfo's remarks describe) makes windows the list view runs."""
    info = emu.alloc(40)
    assert user32.HANDLERS["GetClassInfoA"][0](emu, 0, emu.alloc_bytes(b"SysListView32\0"), info) == 1
    proc = struct.unpack_from("<I", emu.read(info, 40), 4)[0]
    assert proc
    emu.write(info + 4, struct.pack("<I", proc))
    emu.write(info + 36, struct.pack("<I", emu.alloc_bytes(b"MyList\0")))
    assert user32.HANDLERS["RegisterClassA"][0](emu, info)
    top = make(emu, WS_POPUP | WS_VISIBLE)
    box = make(emu, WS_CHILD | WS_VISIBLE, parent=top, cls=b"MyList")
    item = emu.alloc(40)  # LVITEMA: mask LVIF_TEXT, item 0
    emu.write(item, struct.pack("<5I", 1, 0, 0, 0, 0) + struct.pack("<I", emu.alloc_bytes(b"one\0")))
    assert user32.send(emu, box, 0x1007, 0, item) == 0  # LVM_INSERTITEMA
    assert user32.send(emu, box, 0x1004) == 1  # LVM_GETITEMCOUNT


def test_getclassinfow_gives_back_the_callers_wide_class_name(emu):
    """WNDCLASSW's lpszClassName is the name the caller gave (Wine's GetClassInfoExW), which a program can pass on
    to CreateWindowExW."""
    name = emu.alloc_bytes("SysListView32\0".encode("utf-16-le"))
    info = emu.alloc(40)
    assert user32.HANDLERS["GetClassInfoW"][0](emu, 0, name, info) == 1
    assert struct.unpack_from("<I", emu.read(info, 40), 36)[0] == name


def test_lb_settopindex_scrolls_as_far_as_the_list_scrolls(emu):
    """LB_SETTOPINDEX puts the item at the top, or scrolls as far as the list goes: its last full page of items.
    An index past the end is LB_ERR."""
    top = make(emu, WS_POPUP | WS_VISIBLE)
    box = user32.create_window(emu, 0, emu.alloc_bytes(b"LISTBOX\0"), 0, WS_CHILD | WS_VISIBLE, 0, 0, 100, 40, top,
                               7, 0, 0)
    for k in range(8):
        user32.send(emu, box, 0x0180, 0, emu.alloc_bytes(b"item %d\0" % k))  # LB_ADDSTRING
    rows = user32.windows(emu)[box].client_size[1] // user32.send(emu, box, 0x01A1, 0)  # LB_GETITEMHEIGHT
    user32.send(emu, box, 0x0197, 2)  # LB_SETTOPINDEX
    assert user32.send(emu, box, 0x018E) == 2  # LB_GETTOPINDEX
    user32.send(emu, box, 0x0197, 7)
    assert user32.send(emu, box, 0x018E) == 8 - rows
    assert user32.send(emu, box, 0x0197, 8) == 0xFFFFFFFF


def test_lb_getitemrect_gives_the_items_row_from_the_top_item(emu):
    """LB_GETITEMRECT (Wine's LISTBOX_GetItemRect): the item's row across the client area, from the top item, and
    whether it is in view. An index past the end is LB_ERR, except 0 in an empty list."""
    top = make(emu, WS_POPUP | WS_VISIBLE)
    box = user32.create_window(emu, 0, emu.alloc_bytes(b"LISTBOX\0"), 0, WS_CHILD | WS_VISIBLE, 0, 0, 100, 40, top,
                               7, 0, 0)
    rect = emu.alloc(16)
    assert user32.send(emu, box, 0x0198, 0, rect) == 1  # LB_GETITEMRECT: index 0 of an empty list is its first row
    for k in range(8):
        user32.send(emu, box, 0x0180, 0, emu.alloc_bytes(b"item %d\0" % k))  # LB_ADDSTRING
    width, height = user32.windows(emu)[box].client_size
    line = user32.send(emu, box, 0x01A1, 0)  # LB_GETITEMHEIGHT
    assert user32.send(emu, box, 0x0198, 1, rect) == 1
    assert struct.unpack("<4i", emu.read(rect, 16)) == (0, line, width, 2 * line)
    user32.send(emu, box, 0x0197, 2)  # LB_SETTOPINDEX
    assert user32.send(emu, box, 0x0198, 1, rect) == 0  # scrolled off the top
    assert struct.unpack("<4i", emu.read(rect, 16)) == (0, -line, width, 0)
    assert user32.send(emu, box, 0x0198, 8, rect) == 0xFFFFFFFF


def _drop_list(emu):
    top = make(emu, WS_POPUP | WS_VISIBLE)
    combo = user32.create_window(emu, 0, emu.alloc_bytes(b"COMBOBOX\0"), 0, WS_CHILD | WS_VISIBLE | 0x3, 0, 0, 100,
                                 80, top, 9, 0, 0)  # CBS_DROPDOWNLIST
    for text in (b"a\0", b"b\0", b"c\0"):
        user32.send(emu, combo, 0x0143, 0, emu.alloc_bytes(text))  # CB_ADDSTRING
    emu.seen.clear()
    return combo


def _notifications(emu):
    return [w >> 16 for _, msg, w, _ in emu.seen if msg == WM_COMMAND]


def _run_input(emu):
    p = emu.alloc(28)
    while user32._take_message(emu, p):
        user32.TranslateMessage(emu, p)
        user32.DispatchMessageA(emu, p)


def test_picking_from_a_combo_box_tells_its_parent_as_windows_does(emu):
    """A click opens the list (CBN_DROPDOWN), Home and Down move the selection (CBN_SELCHANGE each time it
    changes), Enter picks the item and closes the list (CBN_SELENDOK, CBN_CLOSEUP)."""
    combo = _drop_list(emu)
    user32.pick_from_combo(emu, combo, 2)
    _run_input(emu)
    assert _notifications(emu) == [7, 1, 1, 1, 9, 8]
    assert user32.send(emu, combo, 0x0147) == 2  # CB_GETCURSEL
    assert user32.send(emu, combo, 0x0157) == 0  # CB_GETDROPPEDSTATE: closed


def test_escape_closes_a_combo_box_s_list_with_selendcancel(emu):
    combo = _drop_list(emu)
    user32.send(emu, combo, 0x014F, 1)  # CB_SHOWDROPDOWN
    assert user32.send(emu, combo, 0x0157) == 1
    user32.SetFocus(emu, combo)
    emu.seen.clear()
    user32.press(emu, 0x1B)
    _run_input(emu)
    assert _notifications(emu) == [10, 8]  # CBN_SELENDCANCEL, CBN_CLOSEUP


def test_keys_pressed_after_a_click_go_to_what_the_click_focused(emu):
    """Windows gives keyboard input to the window with the focus when the program takes it, so a key pressed right
    after a click goes to the control the click focused."""
    top = make(emu, WS_POPUP | WS_VISIBLE)
    edit = user32.create_window(emu, 0, emu.alloc_bytes(b"EDIT\0"), 0, WS_CHILD | WS_VISIBLE, 0, 0, 100, 20, top, 5,
                                0, 0)
    other = make(emu, WS_CHILD | WS_VISIBLE, parent=top, ident=6)
    user32.SetFocus(emu, other)
    user32.press(emu, ord("K"))  # queued while `other` has the focus
    user32.SetFocus(emu, edit)
    _run_input(emu)
    assert user32.windows(emu)[edit].text == b"k"


def test_text_set_in_a_single_line_edit_control_is_told_to_its_parent(emu, dialog):
    """Microsoft's EN_CHANGE: it "is not sent when the ES_MULTILINE style is used and the text is sent through
    WM_SETTEXT", so a single-line edit control does send it for WM_SETTEXT (SetWindowText, SetDlgItemText), the same
    text or not. A multiline one doesn't."""
    user32.SetDlgItemTextA(emu, dialog["dlg"], 101, emu.alloc_bytes(b"Kim\0"))
    user32.SetWindowTextA(emu, dialog["edit"], emu.alloc_bytes(b"Kim\0"))
    user32.send(emu, dialog["edit"], 0x000C, 0, 0)  # WM_SETTEXT with no text: empty
    assert dialog["commands"] == [0x03000065] * 3  # EN_CHANGE from 101
    assert user32.windows(emu)[dialog["edit"]].text == b""
    multiline = make(emu, WS_CHILD | WS_VISIBLE | 0x4, dialog["dlg"], 102, b"EDIT")  # ES_MULTILINE
    user32.SetWindowTextA(emu, multiline, emu.alloc_bytes(b"Kim\0"))
    assert dialog["commands"] == [0x03000065] * 3 and user32.windows(emu)[multiline].text == b"Kim"


def test_a_number_set_and_read_in_a_dialog_item_goes_through_its_text_messages(emu, dialog):
    """Microsoft's SetDlgItemInt "sends a WM_SETTEXT message to the specified control", so the edit control tells
    its parent EN_CHANGE as for SetDlgItemText. GetDlgItemInt reads the text with WM_GETTEXT, skips leading spaces,
    takes a minus sign only when signed, and stops at the first character that isn't a digit; no digits, or more than
    INT_MAX (signed) or UINT_MAX (unsigned), fails and gives 0."""
    dlg = dialog["dlg"]
    ok = emu.alloc(4)
    assert user32.SetDlgItemInt(emu, dlg, 101, 0xFFFFFFF9, 1) == 1
    assert user32.windows(emu)[dialog["edit"]].text == b"-7" and dialog["commands"] == [0x03000065]
    assert user32.SetDlgItemInt(emu, dlg, 101, 0xFFFFFFF9, 0) == 1
    assert user32.windows(emu)[dialog["edit"]].text == b"4294967289"
    assert user32.SetDlgItemInt(emu, dlg, 999, 5, 0) == 0  # no such control

    def read(text, signed):
        user32.SetDlgItemTextA(emu, dlg, 101, emu.alloc_bytes(text + b"\0"))
        emu.put_u32(ok, 0xAA)
        value = user32.GetDlgItemInt(emu, dlg, 101, ok, signed)
        return value, emu.u32(ok)

    assert read(b"  42", 0) == (42, 1)
    assert read(b"12abc", 0) == (12, 1)
    assert read(b"-7", 1) == (0xFFFFFFF9, 1)
    assert read(b"-7", 0) == (0, 0)
    assert read(b"", 0) == (0, 0)
    assert read(b"abc", 1) == (0, 0)
    assert read(b"2147483648", 1) == (0, 0)
    assert read(b"2147483648", 0) == (0x80000000, 1)
    assert read(b"4294967296", 0) == (0, 0)


def test_an_editable_combo_box_types_into_its_edit_field(emu):
    """A CBS_DROPDOWN combo box makes an edit field (ID 1001) and passes the focus to it. What is typed there is the
    combo box's text, told to the parent as CBN_EDITCHANGE; a selection from the list fills the edit field."""
    top = make(emu, WS_POPUP | WS_VISIBLE)
    combo = user32.create_window(emu, 0, emu.alloc_bytes(b"COMBOBOX\0"), 0, WS_CHILD | WS_VISIBLE | 0x2, 0, 0, 100,
                                 80, top, 9, 0, 0)  # CBS_DROPDOWN
    user32.send(emu, combo, 0x0143, 0, emu.alloc_bytes(b"Call\0"))  # CB_ADDSTRING
    edit = user32.GetDlgItem(emu, combo, 1001)
    assert edit and user32.windows(emu)[edit].cls.name == "EDIT"
    user32.SetFocus(emu, combo)
    assert user32.GetFocus(emu) == edit
    emu.seen.clear()
    user32.type_text(emu, "Ring")
    _run_input(emu)
    assert user32.windows(emu)[combo].text == b"Ring"
    assert _notifications(emu) == [5] * 4  # CBN_EDITCHANGE
    user32.press(emu, 0x28)  # Down, in the edit field: the combo box selects its first item
    _run_input(emu)
    assert user32.windows(emu)[edit].text == b"Call"


def test_cb_selectstring_shows_the_item_found_in_the_edit_field(emu):
    """Wine's COMBO_SelectString: the item CB_SELECTSTRING selects is shown in an editable combo box's edit field,
    as for CB_SETCURSEL."""
    top = make(emu, WS_POPUP | WS_VISIBLE)
    combo = user32.create_window(emu, 0, emu.alloc_bytes(b"COMBOBOX\0"), 0, WS_CHILD | WS_VISIBLE | 0x2, 0, 0, 100,
                                 80, top, 9, 0, 0)  # CBS_DROPDOWN
    for text in (b"Any\0", b"Call\0"):
        user32.send(emu, combo, 0x0143, 0, emu.alloc_bytes(text))  # CB_ADDSTRING
    assert user32.send(emu, combo, 0x014D, 0xFFFFFFFF, emu.alloc_bytes(b"ca\0")) == 1  # CB_SELECTSTRING
    assert user32.windows(emu)[user32.GetDlgItem(emu, combo, 1001)].text == b"Call"
    assert user32.windows(emu)[combo].text == b"Call"


def test_a_click_gives_an_edit_control_or_a_button_the_focus(emu):
    """Windows' controls: a click in an edit control gives it the focus and puts the insertion point at the
    character clicked; a click on a push button gives it the focus (Microsoft's Edit Control and Button Types
    pages)."""
    top = make(emu, WS_POPUP | WS_VISIBLE)
    edit = user32.create_window(emu, 0, emu.alloc_bytes(b"EDIT\0"), emu.alloc_bytes(b"abc\0"), WS_CHILD | WS_VISIBLE,
                                0, 0, 100, 20, top, 5, 0, 0)
    button = user32.create_window(emu, 0, emu.alloc_bytes(b"BUTTON\0"), emu.alloc_bytes(b"OK\0"),
                                  WS_CHILD | WS_VISIBLE, 0, 30, 60, 20, top, 1, 0, 0)
    user32.click(emu, edit, 0, 5)
    _run_input(emu)
    assert user32.GetFocus(emu) == edit
    assert user32.send(emu, edit, 0x00B0) == 0  # EM_GETSEL: an empty selection at the start
    user32.click(emu, edit, 99, 5)
    _run_input(emu)
    assert user32.send(emu, edit, 0x00B0) == (3 << 16) | 3  # past the last character: the end
    user32.click(emu, button, 5, 5)
    _run_input(emu)
    assert user32.GetFocus(emu) == button


def _run_dialog_input(emu, dlg):
    p = emu.alloc(28)
    while user32._take_message(emu, p):
        user32.IsDialogMessageA(emu, dlg, p)


def test_enter_in_a_multiline_edit_is_the_default_button_unless_it_wants_return_or_ctrl_is_held(emu):
    """Microsoft's "About Edit Controls": in a dialog box, Enter in a multiline edit control without ES_WANTRETURN
    has the effect of the default push button, and Ctrl+Enter starts a line; with ES_WANTRETURN, Enter starts a
    line. Outside a dialog box Enter starts a line. A line break is "\\r\\n"."""
    for style, enter_is_ok in ((0x4, True), (0x4 | 0x1000, False)):  # ES_MULTILINE, ES_WANTRETURN
        top = make(emu, WS_POPUP | WS_VISIBLE)
        edit = user32.create_window(emu, 0, emu.alloc_bytes(b"EDIT\0"), 0, WS_CHILD | WS_VISIBLE | style, 0, 0, 100,
                                    40, top, 5, 0, 0)
        user32.SetFocus(emu, edit)
        emu.seen.clear()
        user32.type_text(emu, "a")
        user32.press(emu, 0x0D)
        _run_dialog_input(emu, top)
        assert [w & 0xFFFF for h, msg, w, _ in emu.seen if h == top and msg == WM_COMMAND and w >> 16 == 0] == (
            [1] if enter_is_ok else [])  # IDOK, as DM_GETDEFID gives none
        user32.press(emu, 0x11, 0x0D)  # Ctrl+Enter
        user32.type_text(emu, "b")
        _run_dialog_input(emu, top)
        assert user32.windows(emu)[edit].text == (b"a\r\nb" if enter_is_ok else b"a\r\n\r\nb")


def test_tab_from_inside_a_control_moves_on_from_that_control(emu):
    """The dialog manager starts from the dialog's control that holds the focus: Tab from an editable combo box's
    edit field goes to the control after the combo box, not back to the first."""
    top = make(emu, WS_POPUP | WS_VISIBLE)
    first = user32.create_window(emu, 0, emu.alloc_bytes(b"BUTTON\0"), emu.alloc_bytes(b"A\0"),
                                 WS_CHILD | WS_VISIBLE | 0x10000, 0, 0, 60, 20, top, 3, 0, 0)
    combo = user32.create_window(emu, 0, emu.alloc_bytes(b"COMBOBOX\0"), 0, WS_CHILD | WS_VISIBLE | 0x10000 | 0x2,
                                 0, 30, 100, 80, top, 9, 0, 0)  # CBS_DROPDOWN, WS_TABSTOP
    last = user32.create_window(emu, 0, emu.alloc_bytes(b"BUTTON\0"), emu.alloc_bytes(b"B\0"),
                                WS_CHILD | WS_VISIBLE | 0x10000, 0, 120, 60, 20, top, 4, 0, 0)
    inside = user32.GetDlgItem(emu, combo, 1001)
    assert user32.GetNextDlgTabItem(emu, top, first, 0) == combo
    assert user32.GetNextDlgTabItem(emu, top, inside, 0) == last
    assert user32.GetNextDlgTabItem(emu, top, inside, 1) == first


def test_enter_starts_a_line_in_a_multiline_edit_outside_a_dialog(emu):
    top = make(emu, WS_POPUP | WS_VISIBLE)
    edit = user32.create_window(emu, 0, emu.alloc_bytes(b"EDIT\0"), 0, WS_CHILD | WS_VISIBLE | 0x4, 0, 0, 100, 40,
                                top, 5, 0, 0)
    user32.SetFocus(emu, edit)
    user32.type_text(emu, "a")
    user32.press(emu, 0x0D)
    user32.type_text(emu, "b")
    _run_input(emu)
    assert user32.windows(emu)[edit].text == b"a\r\nb"


def test_get_window_owner_and_last_active_popup(emu):
    main = make(emu, WS_POPUP | WS_VISIBLE)
    dialog = make(emu, WS_POPUP | WS_VISIBLE, parent=main)
    nested = make(emu, WS_POPUP | WS_VISIBLE, parent=dialog)
    child = make(emu, WS_CHILD | WS_VISIBLE, parent=nested)
    assert user32.GetWindow(emu, dialog, 4) == main and user32.GetWindow(emu, main, 4) == 0  # GW_OWNER
    assert user32.GetWindow(emu, child, 4) == 0  # a child window has a parent, not an owner
    user32.activate(emu, nested)
    # the root owner keeps the pop-up last active among those it owns, directly or not
    assert user32.GetLastActivePopup(emu, main) == nested
    assert user32.GetLastActivePopup(emu, dialog) == dialog  # owned by another window: itself
    assert user32.GetLastActivePopup(emu, child) == child
    user32.activate(emu, main)
    assert user32.GetLastActivePopup(emu, main) == main


def test_a_topmost_window_takes_the_mouse_over_the_active_one(emu):
    under = make(emu, WS_POPUP | WS_VISIBLE)
    over = make(emu, WS_POPUP)
    user32.activate(emu, under)
    user32.set_window_pos(emu, over, 0xFFFFFFFF, 10, 5, 30, 10, 0x40 | 0x10)  # HWND_TOPMOST, SHOW, NOACTIVATE
    assert user32.windows(emu)[over].exstyle & user32.WS_EX_TOPMOST and user32._state(emu)["active"] == under
    assert user32.window_at(emu, 15, 8) == over and user32.window_at(emu, 50, 8) == under
    user32.set_window_pos(emu, over, 0xFFFFFFFE, 0, 0, 0, 0, 0x1 | 0x2 | 0x10)  # HWND_NOTOPMOST
    assert user32.window_at(emu, 15, 8) == under


def test_move_mouse_queues_a_mouse_move_for_the_window_under_it(emu):
    top = make(emu, WS_POPUP | WS_VISIBLE)
    user32.move_mouse(emu, 12, 7)
    assert emu.state["cursor"] == (12, 7)
    assert user32._state(emu)["queue"][-1] == (top, 0x0200, 0, (7 << 16) | 12)
    user32._state(emu)["queue"].clear()
    user32.move_mouse(emu, 500, 500)  # over no window of the program's
    assert user32._state(emu)["queue"] == []


def test_an_observer_sees_messages_before_the_window(emu):
    hwnd = make(emu, WS_POPUP)
    seen = []
    user32.add_observer(emu, hwnd, "watch", lambda emu, h, m, w, l: seen.append((h, m, w, l, len(emu.seen))))
    emu.seen.clear()
    user32.send(emu, hwnd, WM_COMMAND, 1, 2)
    assert seen == [(hwnd, WM_COMMAND, 1, 2, 0)] and emu.seen == [(hwnd, WM_COMMAND, 1, 2)]
    user32.remove_observer(emu, hwnd, "watch")
    user32.send(emu, hwnd, WM_COMMAND, 1, 2)
    assert len(seen) == 1


def test_hiding_a_window_does_not_activate_a_topmost_window_above_it(emu):
    """Windows activates the next window below the one that goes, in Z order, and topmost windows (WS_EX_TOPMOST)
    are above all others: when the active window isn't topmost, a topmost one (an Office Assistant's, say) is
    passed over for the window below."""
    below = make(emu, WS_VISIBLE)
    active = make(emu, WS_VISIBLE)
    topmost = make(emu, WS_VISIBLE | WS_POPUP)
    user32.windows(emu)[topmost].exstyle |= 0x8  # WS_EX_TOPMOST
    user32.activate(emu, active)
    user32.show_window(emu, active, 0)  # SW_HIDE
    assert user32.GetActiveWindow(emu) == below


def test_set_focus_refuses_a_disabled_window_and_its_children(emu):
    """SetFocus on a disabled window, or on a child of one, fails: "Extended error ERROR_INVALID_PARAMETER (0x57)
    means that window is in disabled state". The focus stays where it was."""
    other = make(emu, WS_VISIBLE)
    top = make(emu, WS_VISIBLE)
    child = make(emu, WS_CHILD | WS_VISIBLE, top, 1)
    user32.set_focus(emu, other)
    user32.EnableWindow(emu, top, 0)
    assert user32.set_focus(emu, top) == 0 and emu.last_error == 87
    assert user32.set_focus(emu, child) == 0 and emu.last_error == 87
    assert user32.GetFocus(emu) == other and user32.GetActiveWindow(emu) == other


def test_set_focus_on_the_window_with_the_focus_activates_nothing(emu):
    """SetFocus on the window that already has the focus returns it and does nothing else, even when another window
    has been activated since (Wine's NtUserSetFocus returns before it activates the top-level window)."""
    first = make(emu, WS_VISIBLE)
    field = make(emu, WS_CHILD | WS_VISIBLE, first, 1)
    user32.set_focus(emu, field)
    second = make(emu, WS_VISIBLE | WS_POPUP)
    user32._state(emu)["focus"] = field  # the focus left behind in a window that is no longer active
    assert user32.GetActiveWindow(emu) == second
    assert user32.set_focus(emu, field) == field and user32.GetActiveWindow(emu) == second


def test_set_active_window_gives_a_disabled_window_the_focus(emu):
    """SetActiveWindow activates a disabled window, and when the focus isn't in it, the window itself gets the focus
    (Wine's set_active_window moves it there with set_focus_window, which doesn't check that the window is
    enabled), though SetFocus on that window fails."""
    other = make(emu, WS_VISIBLE)
    top = make(emu, WS_VISIBLE)
    user32.set_focus(emu, other)
    user32.EnableWindow(emu, top, 0)
    assert user32.set_focus(emu, top) == 0
    user32.HANDLERS["SetActiveWindow"][0](emu, top)
    assert user32.GetActiveWindow(emu) == top and user32.GetFocus(emu) == top


def test_destroying_a_window_that_is_not_active_with_the_focus_inside_activates_nothing(emu):
    """A window that has lost activation but still holds the focus in a child is destroyed: its children are not
    hidden one by one, so the focus doesn't pass to the window and activate it again. No window has the focus
    afterwards, and the active window stays active."""
    main = make(emu, WS_VISIBLE)
    dialog = make(emu, WS_VISIBLE | WS_POPUP)
    button = make(emu, WS_CHILD | WS_VISIBLE, dialog, 1)
    user32.set_focus(emu, button)
    user32.activate(emu, main)
    user32._state(emu)["focus"] = button
    user32.destroy_window(emu, dialog)
    assert user32.GetActiveWindow(emu) == main and user32.GetFocus(emu) == 0


def test_a_thread_timer_with_an_id_it_has_is_replaced_and_one_without_gets_a_new_id(emu):
    """SetTimer with no window: "If the hWnd parameter is NULL, and the nIDEvent does not match an existing timer
    then it is ignored and a new timer ID is generated"; one that matches is replaced, its interval reset."""
    from windowsharness import clock

    first = user32.SetTimer(emu, 0, 0, 100, 0)
    assert user32.SetTimer(emu, 0, first, 300, 0) == first
    assert user32._state(emu)["timers"][(0, first)] == 300
    assert user32._timer_due(emu)[(0, first)][0] == clock.now(emu) + 300_000
    assert user32.SetTimer(emu, 0, 0, 100, 0) not in (0, first)
    assert user32.SetTimer(emu, 0, 0x1234, 100, 0) not in (0, 0x1234, first)


def test_while_a_driver_skips_repeats_the_clock_goes_past_a_timer_that_fired_to_the_next_new_one(emu):
    """clock.skip_repeats: a timer that has fired since the moment given doesn't count as due, so the clock goes
    to the next timer that hasn't; there the one passed over gets one WM_TIMER, however many of its intervals went
    by, as Windows posts it. A timer set while a WM_TIMER is handled carries on the one that fired, as an
    animation that sets a new timer for each frame keeps one timer firing."""
    from windowsharness import clock

    seen = []

    def frames(emu, win, msg, wparam, lparam):
        if msg == user32.WM_TIMER and wparam == 1:
            seen.append(clock.now(emu))
            user32.KillTimer(emu, hwnd, 1)
            user32.SetTimer(emu, hwnd, 1, 10, 0)  # the next frame
            return 0
        return user32.default_proc(emu, win.hwnd, msg, wparam, lparam)

    user32._state(emu)["classes"]["FRAMES"] = user32.WindowClass("FRAMES", 0, 0, python_proc=frames)
    hwnd = make(emu, WS_VISIBLE, cls=b"FRAMES")
    start = clock.now(emu)
    user32.SetTimer(emu, hwnd, 1, 10, 0)
    user32.SetTimer(emu, hwnd, 2, 1000, 0)
    msg = emu.alloc(28)

    def tick():
        clock.advance_to(emu, clock.next_due(emu))
        user32.post_due_timers(emu)
        while user32.PeekMessageA(emu, msg, 0, 0, 0, 1):
            user32.DispatchMessageA(emu, msg)

    tick()
    assert seen == [start + 10_000]
    clock.skip_repeats(emu, start + 1)
    assert clock.next_due(emu) == start + 1_000_000  # the frames' timer has fired: the other one is next
    tick()
    assert seen == [start + 10_000, start + 1_000_000]  # one WM_TIMER for the 99 frames passed over
    clock.skip_repeats(emu, None)
    assert clock.next_due(emu) == start + 1_010_000


# ----- dialog base units and the older hook calls ---------------------------------------------------------------------


@pytest.mark.parametrize("font, units", [
    ((8, "MS Shell Dlg"), (6, 13)),  # MS Sans Serif's 13-pixel strike, as on Windows 95 and NT 4
    ((8, "Helv"), (6, 13)),
    ((10, "MS Sans Serif"), (8, 16)),  # its 16-pixel strike
    ((8, "System"), (8, 16)),  # the system font, which has one strike
    ((8, "Tahoma"), (6, 13)),  # a TrueType face, measured
    ((12, "Tahoma"), (9, 19)),  # OUTLLIB.DLL's dialog 1111
    (None, (8, 16)),  # no DS_SETFONT: the system font's
])
def test_a_dialog_s_base_units_come_from_its_font(font, units):
    """The 52 letters' average width, rounded, and the font's height (GetDialogBaseUnits' remarks, KB125681)."""
    class Template:
        pass

    tmpl = Template()
    tmpl.font = font
    assert user32.dialog_base_units(tmpl) == units


def test_set_windows_hook_gives_a_handle_that_passes_the_call_on(emu):
    """SetWindowsHookA is SetWindowsHookExA for the calling thread (Wine), so it returns the hook's handle, which
    CallNextHookEx takes; UnhookWindowsHook removes the hook by kind and procedure. DefHookProc is winuser.h's macro
    for CallNextHookEx, not a USER32 export."""
    from windowsharness.winapi import HANDLERS

    first = user32.SetWindowsHookExA(emu, 3, 0x1000, 0, 0)  # WH_GETMESSAGE
    handle = user32.SetWindowsHookA(emu, 3, 0x2000)
    hooks = user32._hooks(emu)
    assert handle not in (0, 0x2000) and hooks[0]["handle"] == handle and hooks[1]["handle"] == first
    called = []
    emu.call = lambda proc, *args: called.append(proc) or 0
    user32.CallNextHookEx(emu, handle, 0, 0, 0)
    assert called == [0x1000]  # the next hook in the chain
    assert user32.UnhookWindowsHook(emu, 3, 0x2000) == 1 and [h["handle"] for h in user32._hooks(emu)] == [first]
    assert user32.UnhookWindowsHook(emu, 3, 0x2000) == 0 and emu.last_error == 1404  # ERROR_INVALID_HOOK_HANDLE
    assert "DefHookProc" not in HANDLERS


def _message_box(emu, text: bytes, flags: int = 4):  # MB_YESNO
    from windowsharness.winapi import HANDLERS

    return HANDLERS["MessageBoxA"][0](emu, 0, emu.alloc_bytes(text + b"\0"), 0, flags)


def test_a_message_box_handles_messages_posted_before_it_before_the_user_answers(emu):
    """MessageBox is a modal dialog, whose loop takes what is waiting before the user can answer. A message posted
    before the box is shown reaches its window while the box is up, before MessageBox returns the answer; a key
    waiting in the queue is input, which GetMessage takes after posted messages, so it is still queued."""
    handled = []

    def proc(emu, win, msg, wparam, lparam):
        if msg == 0x043F:
            handled.append((msg, list(emu.messages)))
        return user32.default_proc(emu, win.hwnd, msg, wparam, lparam)

    user32._state(emu)["classes"]["POSTED"] = user32.WindowClass("POSTED", 0, 0, python_proc=proc)
    hwnd = make(emu, WS_VISIBLE, cls=b"POSTED")
    emu.run_modal_dialogs = True
    emu.message_answers = {"Save changes?": 7}
    user32._state(emu)["queue"].append((hwnd, 0x0101, 0x1B, 0xC0010001))  # WM_KEYUP, Esc
    user32.PostMessageA(emu, hwnd, 0x043F, 1, 2)
    assert _message_box(emu, b"Save changes?") == 7  # IDNO
    assert handled == [(0x043F, [])]
    assert user32._state(emu)["queue"] == [(hwnd, 0x0101, 0x1B, 0xC0010001)]


def test_a_message_box_ends_at_once_when_wm_quit_is_waiting(emu):
    """A WM_QUIT waiting in the queue ends the box's modal loop before the user answers: MessageBox returns 0, and
    WM_QUIT stays for the program's own loop (Wine's DIALOG_DoDialogBox)."""
    emu.run_modal_dialogs = True
    emu.message_answers = {"Quit?": 6}
    user32.PostQuitMessage(emu, 3)
    assert _message_box(emu, b"Quit?") == 0
    assert emu.messages == ["Quit?"]
    assert [e[1:3] for e in user32._state(emu)["queue"]] == [(0x0012, 3)]


def test_a_message_box_gives_the_activation_back_only_to_a_window_that_is_enabled(emu):
    """The box takes the activation while it is up. When it closes, a window the program disabled around it can't
    take the activation back (Wine's activate_other_window): it goes to the next visible, enabled top-level window,
    else to none, and the window that had the focus loses it. An enabled window keeps it."""
    frame = make(emu, WS_VISIBLE)
    child = make(emu, WS_VISIBLE | 0x40000000, parent=frame)  # WS_CHILD
    user32.set_focus(emu, child)
    assert _message_box(emu, b"Kept?") == 6 and user32._state(emu)["active"] == frame
    assert user32._state(emu)["focus"] == child
    user32.EnableWindow(emu, frame, 0)
    _message_box(emu, b"The operation failed.", 0)
    user32.EnableWindow(emu, frame, 1)
    assert user32._state(emu)["active"] == 0 and user32._state(emu)["focus"] == 0
    other = make(emu, WS_VISIBLE)
    user32.activate(emu, frame)
    user32.EnableWindow(emu, frame, 0)
    _message_box(emu, b"The operation failed.", 0)
    assert user32._state(emu)["active"] == other
