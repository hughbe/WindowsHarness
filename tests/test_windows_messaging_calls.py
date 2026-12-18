"""Windows calls the Exchange client (EXCHNG32.EXE and WMSUI32.DLL) makes, as Wine implements them."""

from windowsharness import user32
from windowsharness.emu import Emulator
from windowsharness import comctl32

WS_CHILD, WS_VISIBLE = 0x40000000, 0x10000000


def test_create_status_window_makes_a_status_bar_child_with_the_text_and_id():
    emu = Emulator()
    parent = user32.create_window(emu, 0, emu.alloc_bytes(b"STATIC\0"), 0, WS_VISIBLE, 0, 0, 200, 100, 0, 0, 0, 0)
    hwnd = comctl32.CreateStatusWindowA(emu, WS_CHILD | WS_VISIBLE, emu.alloc_bytes(b"Ready\0"), parent, 0x3E8)
    win = user32.windows(emu)[hwnd]
    assert win.cls.name.upper() == "MSCTLS_STATUSBAR32"
    assert (win.parent, win.menu, win.text) == (parent, 0x3E8, b"Ready")
    assert comctl32.HANDLERS["CreateStatusWindowA"] == comctl32.HANDLERS["COMCTL32#6"]


def test_create_discardable_bitmap_is_a_compatible_bitmap():
    """GDI32's CreateDiscardableBitmap, which Wine makes with CreateCompatibleBitmap: the screen's depth."""
    from windowsharness import gdi32

    emu = Emulator()
    hdc = gdi32.HANDLERS["GetDC"][0](emu, 0)
    bitmap = gdi32.CreateDiscardableBitmap(emu, hdc, 16, 15)
    made = gdi32.obj(emu, bitmap)
    want = gdi32.obj(emu, gdi32.CreateCompatibleBitmap(emu, hdc, 16, 15))
    assert (made.kind, made.data) == (want.kind, want.data)


def test_choosing_from_the_menu_bar_runs_the_menu_loop_in_the_window_s_thread():
    """user32.choose_from_menu posts WM_NCLBUTTONDOWN on HTMENU; DefWindowProc makes it WM_SYSCOMMAND SC_MOUSEMENU,
    whose menu loop sends WM_ENTERMENULOOP, WM_INITMENU, WM_MENUSELECT and WM_INITMENUPOPUP for the popup,
    WM_MENUSELECT for the item, the closing WM_MENUSELECT and WM_EXITMENULOOP, then posts WM_COMMAND. A greyed
    item, as the window leaves it in WM_INITMENUPOPUP, gives no command."""
    emu = Emulator()
    seen = []

    def record(emu, win, msg, wparam, lparam):
        if msg in (0x111, 0x112, 0x116, 0x117, 0x11F, 0x211, 0x212):
            seen.append((msg, wparam))
        if msg == 0x117:  # WM_INITMENUPOPUP: the program greys item 41
            user32.EnableMenuItem(emu, wparam, 41, user32.MF_GRAYED)
        return user32.default_proc(emu, win.hwnd, msg, wparam, lparam)

    user32._state(emu)["classes"]["REC"] = user32.WindowClass("REC", 0, 0, python_proc=record)
    bar, popup = user32.CreateMenu(emu), user32.CreatePopupMenu(emu)
    user32.AppendMenuA(emu, popup, 0, 40, emu.alloc_bytes(b"&Go\0"))
    user32.AppendMenuA(emu, popup, 0, 41, emu.alloc_bytes(b"&Stop\0"))
    user32.AppendMenuA(emu, bar, user32.MF_POPUP, popup, emu.alloc_bytes(b"&Tools\0"))
    hwnd = user32.create_window(emu, 0, emu.alloc_bytes(b"REC\0"), 0, WS_VISIBLE, 0, 0, 200, 100, 0, bar, 0, 0)
    queue = user32._state(emu)["queue"]

    def dispatch_posted():  # as the thread's GetMessage and DispatchMessage take what was posted
        entry = queue.pop(0)
        assert entry[:3] == (hwnd, 0xA1, 5)  # WM_NCLBUTTONDOWN, HTMENU
        user32.send(emu, *entry[:4])

    queue.clear()
    user32.choose_from_menu(emu, hwnd, 40)
    dispatch_posted()
    assert seen == [(0x112, 0xF095), (0x211, 0), (0x116, bar), (0x11F, (0x10 << 16) | 0), (0x117, popup), (0x11F, 40),
                    (0x11F, 0xFFFF << 16), (0x212, 0)]
    assert user32._state(emu)["menu_bar_chosen"] and queue == [(hwnd, 0x111, 40, 0)]
    seen.clear()
    queue.clear()
    user32.choose_from_menu(emu, hwnd, 41)
    dispatch_posted()
    assert not user32._state(emu)["menu_bar_chosen"] and (0x11F, 41) not in seen and queue == []
