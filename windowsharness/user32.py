"""A small window system for running ORGCHART.EXE headless.

Windows exist only as Python objects. Messages sent to a window run its
window procedure straight away, as a nested emulated call, the way
SendMessage does on Windows. Posted messages wait in a queue. When the
program asks for a message and the queue is empty, it has nothing left to
do, so the run stops with an "idle" EmuError: that is the normal end of
start-up.

The system classes the program uses (MDICLIENT and the dialog controls) are
handled in Python.
"""

from __future__ import annotations

import operator
import re
import struct
from dataclasses import dataclass, field
from typing import Callable, Dict, List, Optional, Tuple

from .emu import EmuError
from .win64 import api64
from .winapi import (FAKE_MODULE_FIRST_IN, FAKE_MODULES, HANDLERS, api, catches_faults, const, _signed,
                     wide_versions)

WM_CREATE = 0x0001
WM_DESTROY = 0x0002
WM_MOVE = 0x0003
WM_SIZE = 0x0005
WM_NCCREATE = 0x0081
WM_NCDESTROY = 0x0082
WM_COMMAND = 0x0111
WM_MDICREATE = 0x0220
WM_MDIDESTROY = 0x0221
WM_MDIACTIVATE = 0x0222
WM_MDIGETACTIVE = 0x0229
WM_QUIT = 0x0012

CW_USEDEFAULT = 0x80000000
GWL_WNDPROC = -4
GWL_HINSTANCE = -6
GWL_HWNDPARENT = -8
GWL_ID = -12
GWL_STYLE = -16
GWL_EXSTYLE = -20
GWL_USERDATA = -21

WS_CHILD = 0x40000000
WS_EX_TOPMOST = 0x00000008
WS_VISIBLE = 0x10000000
WS_DISABLED = 0x08000000
WS_MINIMIZE = 0x20000000
WS_TABSTOP = 0x00010000

SCREEN = (1024, 768)


@dataclass
class WindowClass:
    name: str
    wndproc: int  # an emulated address, or 0 for a Python class
    extra: int
    style: int = 0
    python_proc: Optional[Callable] = None
    menu_name: int = 0  # WNDCLASS lpszMenuName: a resource id, or the address of its name
    instance: int = 0  # WNDCLASS hInstance: the module whose resources hold the class menu
    paints: bool = False  # a Python class whose procedure handles WM_PAINT itself (as the tree view does)


@dataclass
class Window:
    hwnd: int
    cls: WindowClass
    wndproc: int
    parent: int
    style: int
    exstyle: int
    rect: List[int]  # x, y, width, height, relative to the parent
    text: bytes
    menu: int
    extra: bytearray
    user_data: int = 0
    children: List[int] = field(default_factory=list)
    mdi_active: int = 0  # for an MDI client: the active child
    update: Optional[List[int]] = None  # the part of the client area to paint (left, top, right, bottom), or None
    erase: bool = False  # whether that part's background must be erased first
    nc: List[int] = field(default_factory=lambda: [0, 0, 0, 0])  # the frame, caption and menu bar: l, t, r, b
    thread: int = 0  # the thread that made it, whose queue gets its messages (0: the first thread)
    process: int = 1  # the id of the process that made it, whose address space its procedure is in

    @property
    def client_size(self) -> Tuple[int, int]:
        return max(self.rect[2] - self.nc[0] - self.nc[2], 0), max(self.rect[3] - self.nc[1] - self.nc[3], 0)

    # Whether a window is visible or enabled is in its style, as Windows keeps it (WS_VISIBLE, WS_DISABLED)
    @property
    def visible(self) -> bool:
        return bool(self.style & WS_VISIBLE)

    @visible.setter
    def visible(self, value: bool) -> None:
        self.style = self.style | WS_VISIBLE if value else self.style & ~WS_VISIBLE

    @property
    def enabled(self) -> bool:
        return not self.style & WS_DISABLED

    @enabled.setter
    def enabled(self, value: bool) -> None:
        self.style = self.style & ~WS_DISABLED if value else self.style | WS_DISABLED


def _state(emu):
    st = emu.state.get("user")
    if st is None:
        st = emu.state["user"] = {
            "classes": {},
            "windows": {},
            "next_hwnd": 0x10010,
            "queue": [],
            "focus": 0,
            "active": 0,
            "capture": 0,
            "next_handle": 0x30000,
            "timers": {},
        }
        for name in ("MDICLIENT",):
            st["classes"][name] = WindowClass(name, 0, 0, python_proc=_mdi_client_proc)
        for name in ("BUTTON", "EDIT", "STATIC", "LISTBOX", "COMBOBOX"):
            st["classes"][name] = WindowClass(name, 0, 64, python_proc=_standard_control_proc)
        # a list box hears a double click as WM_LBUTTONDBLCLK (CS_DBLCLKS), which it tells its parent as LBN_DBLCLK
        st["classes"]["LISTBOX"].style |= 0x0008
        for name in ("SCROLLBAR", "#32770", "TOOLBARWINDOW32",
                     "MSCTLS_PROGRESS32", "MSCTLS_TRACKBAR32", "MSCTLS_HOTKEY32",
                     "SYSHEADER32", "SYSTABCONTROL32", "SYSANIMATE32", "RICHEDIT"):
            st["classes"][name] = WindowClass(name, 0, 64, python_proc=_control_proc)
        st["classes"]["MSCTLS_UPDOWN32"] = WindowClass("MSCTLS_UPDOWN32", 0, 64, python_proc=_updown_proc)
        from . import listview, statusbar, tooltips, treeview

        st["classes"][statusbar.CLASS] = WindowClass(statusbar.CLASS, 0, 64, python_proc=statusbar.statusbar_proc)

        st["classes"][tooltips.CLASS] = WindowClass(tooltips.CLASS, 0, 64, python_proc=tooltips.tooltip_proc,
                                                    paints=True)
        st["classes"][treeview.CLASS] = WindowClass(treeview.CLASS, 0, 64, python_proc=treeview.tree_proc,
                                                    paints=True)
        st["classes"][listview.CLASS] = WindowClass(listview.CLASS, 0, 64, python_proc=listview.list_proc,
                                                    paints=True)
    return st


def windows(emu) -> Dict[int, Window]:
    return _state(emu)["windows"]


def _wtext(emu, p: int, limit: int = 0x8000) -> str:
    """A NUL-terminated UTF-16 string."""
    out = bytearray()
    while len(out) < 2 * limit:
        chunk = emu.read(p + len(out), 64)
        for k in range(0, 64, 2):
            if chunk[k:k + 2] == b"\0\0":
                return (out + chunk[:k]).decode("utf-16-le", "replace")
        out += chunk
    return out.decode("utf-16-le", "replace")


def _handle(emu) -> int:
    st = _state(emu)
    st["next_handle"] += 4
    return st["next_handle"]


def _class_name(emu, ptr: int) -> str:
    if ptr < 0x10000:
        for name, cls in _state(emu)["classes"].items():
            if getattr(cls, "atom", None) == ptr:
                return name
        return f"#{ptr}"
    return emu.cstr(ptr).decode("cp1252").upper()


# ----- message delivery ----------------------------------------------------


def send(emu, hwnd: int, msg: int, wparam: int = 0, lparam: int = 0) -> int:
    """SendMessage: to a window of the calling thread, its procedure runs now; to another thread's, in this process or
    another, the message waits for that thread to retrieve messages (send_to_thread)."""
    win = windows(emu).get(hwnd)
    if win is None:
        return 0
    if win.process != emu.__dict__.get("process_id", 1):
        from . import processes

        return processes.send(emu, win, msg, wparam, lparam)
    if _window_thread(emu, hwnd) != _thread_now(emu):
        return send_to_thread(emu, emu, win, msg, wparam, lparam)
    return _deliver(emu, hwnd, msg, wparam, lparam)


def _deliver(emu, hwnd: int, msg: int, wparam: int, lparam: int) -> int:
    """A message through the window's procedure, on the running thread."""
    win = windows(emu).get(hwnd)
    if win is None:
        return 0
    observers = win.__dict__.get("observers")
    if observers:
        for observe in list(observers.values()):
            observe(emu, hwnd, msg, wparam, lparam)
        if hwnd not in windows(emu):
            return 0
    if win.cls.python_proc is not None and win.wndproc in (0, emu.__dict__.get("_python_wndproc")):
        return win.cls.python_proc(emu, win, msg, wparam, lparam)
    return emu.call(win.wndproc, hwnd, msg, wparam & 0xFFFFFFFF, lparam & 0xFFFFFFFF)


def add_observer(emu, hwnd: int, key, observe: Callable) -> None:
    """A Python subclass that sees each message sent or dispatched to a window before its procedure does, and passes
    it on unchanged, as a control's subclass procedure does when it only watches (a tooltip's TTF_SUBCLASS relaying
    the tool window's mouse messages). `key` names it, for remove_observer."""
    win = windows(emu).get(hwnd)
    if win is not None:
        win.__dict__.setdefault("observers", {})[key] = observe


def remove_observer(emu, hwnd: int, key) -> None:
    win = windows(emu).get(hwnd)
    if win is not None:
        win.__dict__.get("observers", {}).pop(key, None)


SC_KEYMENU, SC_CLOSE = 0xF100, 0xF060


def root_window(emu, hwnd: int) -> int:
    """The top-level window a window is in (GetAncestor's GA_ROOT)."""
    ws = windows(emu)
    while hwnd in ws and ws[hwnd].style & WS_CHILD and ws[hwnd].parent in ws:
        hwnd = ws[hwnd].parent
    return hwnd


WM_SETTEXT, WM_GETTEXT, WM_GETTEXTLENGTH = 0x000C, 0x000D, 0x000E


def default_proc(emu, hwnd, msg, wparam, lparam) -> int:
    """What DefWindowProc does with a message the window procedure passes on."""
    if msg == WM_NCCREATE:  # the window's text is the one CreateWindowEx was given
        return 1
    if msg in (WM_SETTEXT, WM_GETTEXT, WM_GETTEXTLENGTH) and hwnd in windows(emu):
        win = windows(emu)[hwnd]
        if msg == WM_SETTEXT:
            win.text = emu.cstr(lparam) if lparam else b""
            return 1
        if msg == WM_GETTEXTLENGTH:
            return len(win.text)
        if not wparam:
            return 0
        text = win.text[: wparam - 1]
        emu.write(lparam, text + b"\0")
        return len(text)
    if msg in (0x002E, 0x002F):  # WM_VKEYTOITEM, WM_CHARTOITEM: the list box's own handling
        return 0xFFFFFFFF
    if msg == 0x0105 and wparam in (0x12, 0x79) and emu.state.get("menu_key_alone"):  # WM_SYSKEYUP: Alt or F10
        return send(emu, root_window(emu, hwnd), 0x0112, SC_KEYMENU, 0)
    if msg == 0x0106 and wparam != 0x20:  # WM_SYSCHAR: Alt+letter opens the menu that letter names
        return send(emu, root_window(emu, hwnd), 0x0112, SC_KEYMENU, wparam)
    if msg == WM_NCLBUTTONDOWN and wparam == HTMENU:  # a click on the menu bar (Wine's NC_HandleNCLButtonDown)
        return send(emu, hwnd, 0x0112, SC_MOUSEMENU + HTMENU, lparam)
    if msg == 0x0112 and wparam & 0xFFF0 == SC_MOUSEMENU and "menu_bar_choice" in _state(emu):
        _state(emu)["menu_bar_chosen"] = _track_menu_bar(emu, hwnd, _state(emu).pop("menu_bar_choice"))
        return 0
    if msg == 0x0112 and wparam & 0xFFF0 == SC_CLOSE:  # WM_SYSCOMMAND
        return send(emu, hwnd, 0x0010, 0, 0)  # WM_CLOSE
    if msg == 0x0010:  # WM_CLOSE
        destroy_window(emu, hwnd)
        return 0
    if msg == WM_PAINT:  # BeginPaint and EndPaint: the window is validated
        validate(emu, hwnd)
        return 0
    if msg == WM_ERASEBKGND:
        return 1
    if msg == WM_NCACTIVATE:
        return 1
    if msg == WM_IME_CHAR:
        # Microsoft's WM_IME_CHAR: a double-byte character passed to DefWindowProc becomes two WM_CHAR messages,
        # one byte each, the lead byte first (Wine's DefWindowProcA posts HIBYTE, then LOBYTE). A Unicode window
        # gets the character as one WM_CHAR.
        win = windows(emu).get(hwnd)
        if win is not None and (getattr(win, "unicode", False) or getattr(win.cls, "unicode", False)):
            PostMessageA(emu, hwnd, WM_CHAR, wparam, lparam)
        else:
            if wparam >> 8 & 0xFF:
                PostMessageA(emu, hwnd, WM_CHAR, wparam >> 8 & 0xFF, lparam)
            PostMessageA(emu, hwnd, WM_CHAR, wparam & 0xFF, lparam)
        return 0
    if msg == 0x0047 and hwnd in windows(emu):  # WM_WINDOWPOSCHANGED: WM_MOVE and WM_SIZE, for what changed
        win = windows(emu)[hwnd]
        flags = emu.u32(lparam + 24)
        if not flags & 0x1000:  # SWP_NOCLIENTMOVE
            cx, cy = win.rect[0] + win.nc[0], win.rect[1] + win.nc[1]
            send(emu, hwnd, WM_MOVE, 0, (cy & 0xFFFF) << 16 | (cx & 0xFFFF))
        if not flags & 0x800 and hwnd in windows(emu):  # SWP_NOCLIENTSIZE
            kind = 2 if win.style & 0x01000000 else 1 if win.style & WS_MINIMIZE else 0  # SIZE_MAXIMIZED, MINIMIZED
            send(emu, hwnd, WM_SIZE, kind, _size_lparam(win))
        return 0
    if msg == WM_NCCALCSIZE:  # the rectangle (the first, with NCCALCSIZE_PARAMS) becomes the client area
        win = windows(emu).get(hwnd)
        if win is not None:
            l, t, r, b = struct.unpack("<4i", emu.read(lparam, 16))
            nl, nt, nr, nb = frame_insets(win.style, win.exstyle, bool(win.menu) and not win.style & WS_CHILD)
            right, bottom = max(r - nr, l + nl), max(b - nb, t + nt)
            emu.write(lparam, struct.pack("<4i", l + nl, t + nt, right, bottom))
        return 0
    if msg == WM_ACTIVATE and wparam & 0xFFFF != WA_INACTIVE and not wparam >> 16:  # active, not minimized
        SetFocus(emu, hwnd)
        return 0
    if msg == WM_MOUSEACTIVATE:
        parent = windows(emu)[hwnd].parent if hwnd in windows(emu) else 0
        if windows(emu).get(hwnd) and windows(emu)[hwnd].style & WS_CHILD and parent:
            got = send(emu, parent, WM_MOUSEACTIVATE, wparam, lparam)
            if got:
                return got
        return MA_ACTIVATE
    return 0


# ----- activation and the focus ----------------------------------------------------------------------------------
# One window is active: a top-level window, whose title bar shows it. The focus, which gets the keyboard's input, is
# in the active window or one of its children. They change as Windows changes them, with the messages it sends.

WM_ACTIVATE, WM_SETFOCUS, WM_KILLFOCUS, WM_ENABLE = 0x0006, 0x0007, 0x0008, 0x000A
WM_SHOWWINDOW, WM_ACTIVATEAPP, WM_NCACTIVATE, WM_MOUSEACTIVATE = 0x0018, 0x001C, 0x0086, 0x0021
WA_INACTIVE, WA_ACTIVE = 0, 1
MA_ACTIVATE = 1
HCBT_ACTIVATE, HCBT_SETFOCUS = 5, 9
SW_HIDE, SW_SHOWNORMAL, SW_SHOWMINIMIZED, SW_SHOWMAXIMIZED, SW_SHOWNOACTIVATE = 0, 1, 2, 3, 4
SW_SHOW, SW_MINIMIZE, SW_SHOWMINNOACTIVE, SW_SHOWNA, SW_RESTORE, SW_SHOWDEFAULT, SW_FORCEMINIMIZE = 5, 6, 7, 8, 9, 10, 11


def _cbt(emu, code: int, wparam: int, lparam: int) -> bool:
    """Ask the WH_CBT hooks; True when one forbids it."""
    if not any(h["kind"] == WH_CBT for h in _hooks(emu)):
        return False
    return bool(call_hooks(emu, WH_CBT, code, wparam, lparam))


def _top_level(emu) -> List[int]:
    return [h for h, w in windows(emu).items() if not w.style & WS_CHILD]


def activate(emu, hwnd: int, focus: bool = False) -> int:
    """Make hwnd's top-level window the active one (0: none). The window losing it gets WM_NCACTIVATE and
    WM_ACTIVATE(WA_INACTIVE); when the program had no active window, its top-level windows get WM_ACTIVATEAPP; the
    window gaining it gets WM_NCACTIVATE and WM_ACTIVATE(WA_ACTIVE), whose default handling gives it the focus.
    With `focus` (SetActiveWindow's, SetForegroundWindow's), if the window is still active afterwards and the focus
    is not in it, the window itself gets the focus, even when it is disabled (Wine's set_active_window, which
    moves it with set_focus_window, not SetFocus). Returns the window that was active."""
    st = _state(emu)
    ws = windows(emu)
    if hwnd:
        hwnd = root_window(emu, hwnd)
        if hwnd not in ws:
            return 0
    old = st["active"]
    if hwnd == old:
        return old
    if hwnd:
        cbt = emu.alloc(16)
        emu.put("IP", cbt, 0, old)  # CBTACTIVATESTRUCT: fMouse, hWndActive
        if _cbt(emu, HCBT_ACTIVATE, hwnd, cbt):
            return 0
    st["active"] = hwnd  # recorded first, as Windows does, so the windows told see the new state
    if hwnd:
        st.setdefault("last_active_popup", {})[_root_owner(emu, hwnd)] = hwnd  # for GetLastActivePopup
    if old in ws:
        send(emu, old, WM_NCACTIVATE, 0, hwnd)
        send(emu, old, WM_ACTIVATE, WA_INACTIVE | (0x10000 if ws.get(old) and ws[old].style & WS_MINIMIZE else 0), hwnd)
        if st["active"] != hwnd:  # a window told activated another
            return old
    if hwnd and not old:
        for top in _top_level(emu):
            send(emu, top, WM_ACTIVATEAPP, 1, 0)
    elif not hwnd and old:
        for top in _top_level(emu):
            send(emu, top, WM_ACTIVATEAPP, 0, 0)
        if st["focus"]:
            set_focus(emu, 0)
    if hwnd and st["active"] == hwnd:
        send(emu, hwnd, WM_NCACTIVATE, 1, 0)
        minimized = 0x10000 if ws[hwnd].style & WS_MINIMIZE else 0
        send(emu, hwnd, WM_ACTIVATE, WA_ACTIVE | minimized, old)
    if (focus and hwnd and st["active"] == hwnd and hwnd in ws
            and (not st["focus"] or root_window(emu, st["focus"]) != hwnd)):
        _set_focus_window(emu, hwnd)
    return old


def _next_to_activate(emu, hwnd: int) -> int:
    """The window Windows activates when the active one goes: its owner if it can be, else the next visible,
    enabled top-level window below it in Z order, else none. Topmost windows (WS_EX_TOPMOST) are above every window
    that is not ("HWND_TOPMOST: Places the window above all non-topmost windows", SetWindowPos), so when the window
    that goes is not topmost, none of them is next."""
    ws = windows(emu)
    owner = ws[hwnd].parent if hwnd in ws and not ws[hwnd].style & WS_CHILD else 0
    if owner in ws and ws[owner].visible and ws[owner].enabled:
        return root_window(emu, owner)
    topmost = hwnd in ws and ws[hwnd].exstyle & WS_EX_TOPMOST
    for top in reversed(_top_level(emu)):
        if top != hwnd and ws[top].visible and ws[top].enabled and (topmost or not ws[top].exstyle & WS_EX_TOPMOST):
            return top
    return 0


def modal_box_closed(emu) -> None:
    """A message box, which took the activation while it was up, has closed. Windows gives the activation back to
    the window that had it only if that window can take it: a program that disabled its window itself around the
    box (EnableWindow(FALSE) before MessageBox, EnableWindow(TRUE) after) has it disabled when the box closes, so
    the activation goes to the next visible, enabled top-level window, else to none (Wine's activate_other_window,
    which skips a window that can_activate_window refuses). The harness's box has no window of its own, so the window that was active is
    still recorded as active; it loses the activation here."""
    st = _state(emu)
    ws = windows(emu)
    active = st["active"]
    if active not in ws or ws[active].enabled:
        return
    for top in reversed(_top_level(emu)):
        if top != active and ws[top].visible and ws[top].enabled and not ws[top].style & WS_CHILD:
            activate(emu, top)
            return
    activate(emu, 0)


def _is_within(emu, hwnd: int, ancestor: int) -> bool:
    ws = windows(emu)
    while hwnd in ws:
        if hwnd == ancestor:
            return True
        if not ws[hwnd].style & WS_CHILD:
            return False
        hwnd = ws[hwnd].parent
    return False


class KeyboardInput(tuple):
    """A queued message that came from the keyboard (key_event). Windows gives keyboard input to the window that
    has the focus when the program takes it from its queue, not when the key was pressed, so a key pressed after a
    click goes to what the click focused: such messages follow the focus while they wait (set_focus)."""


def _retarget_keyboard_input(emu) -> None:
    st = _state(emu)
    target = st["focus"] or st.get("active") or 0
    queue = st["queue"]
    for i, entry in enumerate(queue):
        if isinstance(entry, KeyboardInput) and entry[0] != target:
            queue[i] = KeyboardInput((target,) + tuple(entry[1:]))


def _disabled_within(emu, hwnd: int) -> bool:
    """Whether the window, or a window it is a child of, up to its top-level window, is disabled: "If a window is
    disabled, its child windows are implicitly disabled" (EnableWindow)."""
    ws = windows(emu)
    while hwnd in ws:
        if not ws[hwnd].enabled:
            return True
        if not ws[hwnd].style & WS_CHILD:
            return False
        hwnd = ws[hwnd].parent
    return False


def _set_focus_window(emu, hwnd: int) -> None:
    """Move the focus to hwnd with no checks: the window losing it gets WM_KILLFOCUS, then the one gaining it
    WM_SETFOCUS (Wine's set_focus_window)."""
    st = _state(emu)
    ws = windows(emu)
    was = st["focus"]
    if was == hwnd:
        return
    if was in ws:
        send(emu, was, WM_KILLFOCUS, hwnd, 0)
    st["focus"] = hwnd
    _retarget_keyboard_input(emu)
    if hwnd in ws:
        send(emu, hwnd, WM_SETFOCUS, was, 0)


def set_focus(emu, hwnd: int) -> int:
    """Give hwnd the keyboard focus, activating its top-level window first. The window losing it gets
    WM_KILLFOCUS, then the one gaining it WM_SETFOCUS. Returns the window that had it."""
    st = _state(emu)
    ws = windows(emu)
    old = st["focus"]
    if hwnd:
        if hwnd not in ws:
            emu.last_error = 1400  # ERROR_INVALID_WINDOW_HANDLE
            return 0
        if hwnd == old:  # nothing to do, and nothing activated (as Wine's NtUserSetFocus)
            return old
        if _disabled_within(emu, hwnd):
            # "Extended error ERROR_INVALID_PARAMETER (0x57) means that window is in disabled state" (SetFocus); Wine
            # also refuses a window in a disabled parent
            emu.last_error = 87
            return 0
        if _cbt(emu, HCBT_SETFOCUS, hwnd, old):
            return 0
        root = root_window(emu, hwnd)
        if st["active"] != root:
            activate(emu, root)
            if st["active"] != root:
                return 0
    if st["focus"] == hwnd:
        return old
    _set_focus_window(emu, hwnd)
    return old


def show_window(emu, hwnd: int, cmd: int, notify: bool = True) -> int:
    """ShowWindow: the window gets WM_SHOWWINDOW when it is shown or hidden. Showing a top-level window activates
    it, except with SW_SHOWNA, SW_SHOWNOACTIVATE and SW_SHOWMINNOACTIVE; hiding the active window activates the next
    one, and hiding the window that has the focus gives it to its parent. Returns whether it was visible."""
    win = windows(emu).get(hwnd)
    if win is None:
        return 0
    st = _state(emu)
    was = win.visible
    show = cmd not in (SW_HIDE,)
    if cmd in (SW_MINIMIZE, SW_SHOWMINIMIZED, SW_SHOWMINNOACTIVE, SW_FORCEMINIMIZE):
        win.style |= WS_MINIMIZE
    elif cmd in (SW_SHOWNORMAL, SW_RESTORE, SW_SHOWDEFAULT, SW_SHOWMAXIMIZED):
        win.style &= ~WS_MINIMIZE
    if show != was:
        if notify:  # ShowWindow tells the window; SetWindowPos does not
            send(emu, hwnd, WM_SHOWWINDOW, int(show), 0)
        if hwnd not in windows(emu):
            return int(was)
        set_window_pos(emu, hwnd, 0, 0, 0, 0, 0, SWP_NOSIZE | SWP_NOMOVE | SWP_NOZORDER | SWP_NOACTIVATE
                       | (SWP_SHOWWINDOW if show else SWP_HIDEWINDOW))
        if hwnd not in windows(emu):
            return int(was)
    top = not win.style & WS_CHILD
    if not show:
        _after_hide(emu, hwnd)
    elif top and cmd not in (SW_SHOWNA, SW_SHOWNOACTIVATE, SW_SHOWMINNOACTIVE, SW_MINIMIZE, SW_FORCEMINIMIZE):
        activate(emu, hwnd)
    elif top and cmd == SW_MINIMIZE and st["active"] == hwnd:
        activate(emu, _next_to_activate(emu, hwnd))
    return int(was)


def _after_hide(emu, hwnd: int) -> None:
    """A window was hidden: if it was active the next window is activated, and then, if the focus is still in it,
    the focus moves to its parent, or for a top-level window to no window (as Wine's show_window for SW_HIDE does)."""
    st = _state(emu)
    win = windows(emu).get(hwnd)
    if win is None:
        return
    if st["active"] == hwnd:
        activate(emu, _next_to_activate(emu, hwnd))
    if st["focus"] and _is_within(emu, st["focus"], hwnd):
        set_focus(emu, win.parent if win.style & WS_CHILD else 0)


def _invalidate_under(emu, win) -> None:
    """What a window that is hidden covered must be painted again: its parent's client area."""
    if win.style & WS_CHILD and win.parent in windows(emu):
        invalidate(emu, win.parent, None, True, True)


def _mdi_client_proc(emu, win: Window, msg, wparam, lparam):
    if msg == WM_NCCREATE:
        return 1
    if msg == WM_MDICREATE:
        # MDICREATESTRUCTA: szClass, szTitle, hOwner, x, y, cx, cy, style, lParam
        cls, title, owner, x, y, cx, cy, style, param = emu.unpack("3P5IP", lparam)
        child = create_window(emu, 0x40, cls, title, style | WS_CHILD | WS_VISIBLE, x, y, cx, cy,
                              win.hwnd, 0, owner, lparam)
        if child:
            win.mdi_active = child
        return child
    if msg == WM_MDIGETACTIVE:
        if lparam:
            emu.put_u32(lparam, 0)
        return win.mdi_active
    if msg == WM_MDIACTIVATE:
        win.mdi_active = wparam
        return 0
    if msg == WM_MDIDESTROY:
        destroy_window(emu, wparam)
        return 0
    return default_proc(emu, win.hwnd, msg, wparam, lparam)


def _standard_control_proc(emu, win: Window, msg, wparam, lparam):
    """Windows' buttons, edit boxes, statics, list boxes and combo boxes, as dialogs.py models them."""
    return dialogs.control_proc(emu, win, msg, wparam, lparam)


def _control_proc(emu, win: Window, msg, wparam, lparam):
    """A control of the emulator's own: it draws nothing, and leaves the rest to DefWindowProc."""
    return default_proc(emu, win.hwnd, msg, wparam, lparam)


UDS_HORZ, UDS_DEFAULT_WIDTH = 0x0040, 16


def _updown_proc(emu, win: Window, msg, wparam, lparam):
    """An up-down control (msctls_updown32). At WM_CREATE it drops WS_BORDER and a vertical one (no UDS_HORZ) takes
    its default width, 16 pixels, keeping the height it was given, as Wine's UpDownWindowProc does
    (dlls/comctl32/updown.c, DEFAULT_WIDTH): a program that makes one as wide as its buddy and then measures it, as
    Outlook's date box (MLVIEW_DATE) does, gets the narrow control. The rest is DefWindowProc's."""
    if msg == WM_CREATE:
        cy = emu.unpack(CREATESTRUCT, lparam)[4]
        win.style &= ~WS_BORDER
        if not win.style & UDS_HORZ:
            set_window_pos(emu, win.hwnd, 0, 0, 0, UDS_DEFAULT_WIDTH, cy, SWP_NOZORDER | SWP_NOMOVE)
        return 0
    return default_proc(emu, win.hwnd, msg, wparam, lparam)


# ----- windows -------------------------------------------------------------


def create_window(emu, exstyle, cls_ptr, name, style, x, y, w, h, parent, menu, inst, param) -> int:
    st = _state(emu)
    cls_name = _class_name(emu, cls_ptr)
    cls = st["classes"].get(cls_name)
    if cls is None:
        emu.events.append(("CreateWindowEx", f"unknown class {cls_name}"))
        return 0
    if x == CW_USEDEFAULT:
        x, y = 0, 0
    if w == CW_USEDEFAULT:
        w, h = 800, 600
    if not style & WS_CHILD and menu == 0 and cls.menu_name:
        menu = LoadMenuA(emu, cls.instance, cls.menu_name)  # the class menu, as Windows does
    hwnd = st["next_hwnd"]
    st["next_hwnd"] += 4
    win = Window(
        hwnd=hwnd,
        cls=cls,
        wndproc=cls.wndproc,
        parent=parent,
        style=style,
        exstyle=exstyle,
        rect=[_signed(x), _signed(y), _signed(w), _signed(h)],
        text=emu.cstr(name) if name else b"",
        menu=menu,
        extra=bytearray(cls.extra),
    )
    win.thread = _thread_now(emu)
    win.process = emu.__dict__.get("process_id", 1)
    win.style &= ~WS_VISIBLE  # Windows shows a WS_VISIBLE window once WM_CREATE is done
    st["windows"][hwnd] = win
    if parent in st["windows"]:
        st["windows"][parent].children.append(hwnd)

    # CREATESTRUCTA, which WM_NCCREATE and WM_CREATE point to
    cs = _new_create_struct(emu, param, inst, menu, parent, x, y, w, h, style, name, cls_ptr, exstyle)
    call_cbt_hooks(emu, hwnd, cs)
    if not send(emu, hwnd, WM_NCCREATE, 0, cs):
        destroy_window(emu, hwnd)
        return 0
    calc_client(emu, hwnd)
    if _signed(send(emu, hwnd, WM_CREATE, 0, cs)) == -1:
        destroy_window(emu, hwnd)
        return 0
    if hwnd in st["windows"]:
        send(emu, hwnd, WM_SIZE, 0, _size_lparam(win))
        cx, cy = win.rect[0] + win.nc[0], win.rect[1] + win.nc[1]  # WM_MOVE gives the client area's position
        send(emu, hwnd, WM_MOVE, 0, (cy & 0xFFFF) << 16 | (cx & 0xFFFF))
    if hwnd in st["windows"] and style & WS_VISIBLE:
        show_window(emu, hwnd, SW_SHOW)
    return hwnd


def destroy_window(emu, hwnd, hide: bool = True) -> int:
    """DestroyWindow: the window is hidden, then it and its child windows get WM_DESTROY and WM_NCDESTROY. The
    child windows are not hidden one by one, so the focus doesn't move through them (as Wine's DestroyWindow, which
    hides only the window it was given); if the focus was in one, no window has it afterwards."""
    ws = windows(emu)
    win = ws.get(hwnd)
    if win is None:
        return 0
    if hide and win.visible:
        show_window(emu, hwnd, SW_HIDE)
    st = _state(emu)
    if st["active"] == hwnd:  # a hidden window that was still active
        activate(emu, _next_to_activate(emu, hwnd))
    send(emu, hwnd, WM_DESTROY)
    for child in list(win.children):
        destroy_window(emu, child, hide=False)
    send(emu, hwnd, WM_NCDESTROY)
    ws.pop(hwnd, None)
    if win.parent in ws and hwnd in ws[win.parent].children:
        ws[win.parent].children.remove(hwnd)
    for key in ("focus", "active", "capture"):
        if st.get(key) == hwnd:
            st[key] = 0
    return 1


@api("GetLastInputInfo", 1)
def GetLastInputInfo(emu, p_info):
    """LASTINPUTINFO's dwTime: the tick count when the clock started (clock.START_US). No one types or moves the
    mouse on this machine. Windows 2000 and later."""
    from . import clock

    emu.write(p_info + 4, struct.pack("<I", (clock.START_US // 1000) & 0xFFFFFFFF))
    return 1


@api("RegisterClassA", 1)
def RegisterClassA(emu, p):
    # WNDCLASSA: style, lpfnWndProc, cbClsExtra, cbWndExtra, hInstance, hIcon, hCursor, hbrBackground, menu, class
    style, proc, cls_extra, wnd_extra, inst, icon, cursor, brush, menu, name = emu.unpack("IPii6P", p)
    return _register(emu, name, proc, wnd_extra, style, menu, inst)


@api("RegisterClassExA", 1)
def RegisterClassExA(emu, p):
    size, style, proc, cls_extra, wnd_extra, inst, icon, cursor, brush, menu, name, small = emu.unpack(
        "IIPii7P", p)
    return _register(emu, name, proc, wnd_extra, style, menu, inst)


def _register(emu, name_ptr, proc, extra, style, menu=0, instance=0) -> int:
    st = _state(emu)
    name = _class_name(emu, name_ptr)
    cls = WindowClass(name, proc, extra, style, menu_name=menu, instance=instance)
    cls.atom = 0xC100 + len(st["classes"])  # type: ignore[attr-defined]
    st["classes"][name] = cls
    return cls.atom  # type: ignore[attr-defined]


const("UnregisterClassA", 2, 1)


@api("CreateWindowExA", 12)
def CreateWindowExA(emu, exstyle, cls, name, style, x, y, w, h, parent, menu, inst, param):
    return create_window(emu, exstyle, cls, name, style, x, y, w, h, parent, menu, inst, param)


@api("DestroyWindow", 1)
def DestroyWindow(emu, hwnd):
    return destroy_window(emu, hwnd)


@api("DefWindowProcA", 4)
def DefWindowProcA(emu, hwnd, msg, wparam, lparam):
    return default_proc(emu, hwnd, msg, wparam, lparam)


@api("DefMDIChildProcA", 4)
def DefMDIChildProcA(emu, hwnd, msg, wparam, lparam):
    return default_proc(emu, hwnd, msg, wparam, lparam)


@api("DefFrameProcA", 5)
def DefFrameProcA(emu, hwnd, client, msg, wparam, lparam):
    return default_proc(emu, hwnd, msg, wparam, lparam)


# ----- messages sent between threads ------------------------------------------------------------------------------
# "Messages sent between threads are processed only when the receiving thread executes message retrieval code. The
# sending thread is blocked until the receiving thread processes the message. However, the sending thread will
# process incoming nonqueued messages while waiting for its message to be processed" (Microsoft's SendMessage). Wine's
# server/queue.c keeps such a message on the receiver's queue (msg_list[SEND_MESSAGE], which sets QS_SENDMESSAGE);
# win32u's peek_message, under every PeekMessage and GetMessage, runs them before it looks at posted messages; the
# sender waits in wait_message_reply, running the messages sent to it meanwhile (process_sent_messages).
# MsgWaitForMultipleObjects and WaitMessage wake for one (QS_SENDMESSAGE) but don't run it (Wine's wait_message).
# Here each is a record on the machine's list for the receiving thread (_sent), which every process shares; every
# message retrieval goes through _take_message, which runs them first (deliver_sent).


def _sent(emu) -> dict:
    """Messages sent to a thread by another, not yet run: (process ID, thread ID) of the receiving thread to
    records, oldest first. (Each process's emulator has a thread of the first thread's ID that runs no code of the
    program's: the process ID keeps theirs apart.)"""
    return _state(emu).setdefault("sent", {})


def _sent_key(emu, tid: Optional[int] = None) -> Tuple[int, int]:
    return emu.__dict__.get("process_id", 1), _thread_now(emu) if tid is None else tid


def sent_pending(emu, tid: Optional[int] = None) -> bool:
    """Whether another thread has sent the running thread (or this process's thread `tid`) a message it hasn't run
    yet."""
    return bool(_sent(emu).get(_sent_key(emu, tid)))


def deliver_sent(emu) -> None:
    """The running thread runs the messages other threads sent it, in the order they came, each through its
    window's procedure; a sender waiting for one takes the procedure's result, unless ReplyMessage gave one first."""
    tid = _thread_now(emu)
    key = _sent_key(emu)
    pending = _sent(emu).get(key)
    while pending:
        record = pending.pop(0)
        counts = emu.state.setdefault("sent_from_other_thread", {})
        replying = _state(emu).setdefault("replying", {}).setdefault(tid, [])
        if not record.get("notify"):
            counts[tid] = counts.get(tid, 0) + 1
            replying.append(record)
        result = 0  # what the sender gets when the procedure ends the thread
        try:
            if record.get("call") is not None:
                result = record["call"]()
            else:
                result = _deliver(emu, record["hwnd"], record["msg"], record["wparam"], record["lparam"])
        finally:
            if not record.get("notify"):
                counts[tid] -= 1
                replying.remove(record)
            if record.get("replied") is None:
                record["result"] = result
            record["done"] = True
    if key in _sent(emu) and not _sent(emu)[key]:
        del _sent(emu)[key]


def send_to_thread(emu, receiver, win, msg: int, wparam: int, lparam: int) -> int:
    """SendMessage to `win`, a window of another thread (of process `receiver`, `emu`'s own or another): the
    message goes on that thread's list and this thread waits until the thread has run it, running the messages sent
    to this one meanwhile. 0 when the receiving thread or its process has ended. The wait parks the thread where it
    is, even at its own top level (threads.wait's `park`), since the call can't simply run again from its start: a
    call such as DestroyWindow sends more than one message."""
    from . import threads

    record = dict(hwnd=win.hwnd, msg=msg, wparam=wparam, lparam=lparam, sender=threads.current_id(emu), result=0,
                  done=False)
    _await_thread(emu, receiver, _window_thread(receiver, win.hwnd), record,
                  f"a reply to message 0x{msg:X} sent to window 0x{win.hwnd:X}")
    return record["result"]


def call_in_thread(emu, receiver, tid: int, call, what: str):
    """Runs call() as the thread `tid` of process `receiver` when it next retrieves messages, and returns
    (True, its result), or (False, None) when that thread or its process has ended. COM calls into a single-threaded
    apartment reach it so: "COM ... dispatches calls to objects in an STA through a hidden window" (Microsoft,
    "Single-Threaded Apartments")."""
    from . import threads

    record = dict(call=call, sender=threads.current_id(emu), result=None, done=False, hwnd=0, msg=0, wparam=0, lparam=0)
    answered = _await_thread(emu, receiver, tid, record, what)
    return answered, record["result"]


def _await_thread(emu, receiver, tid: int, record: dict, what: str) -> bool:
    """Puts `record` on another thread's list of sent messages and waits for its answer (send_to_thread). False when
    the thread or its process has ended without one."""
    from . import processes, threads

    me = threads.current(emu)
    _sent(emu).setdefault(_sent_key(receiver, tid), []).append(record)

    def gone() -> bool:
        t = threads._state(receiver)["threads"].get(tid)
        return t is None or t.state == "done" or processes.process_id(receiver) not in processes.processes(emu)

    def answered() -> bool:
        return record["done"] or bool(record.get("replied"))

    def driver_waits() -> bool:
        """The receiver is the first thread, in its wait for input while a driver acts (wait_for_user), with no call
        of the program's running above it: the sent message wakes that wait, and the thread runs it there, as its
        message retrieval would, even though the driver's step hasn't returned."""
        waits = receiver.__dict__.get("input_waits")
        return (processes.process_id(receiver) == processes.FIRST_PROCESS_ID and tid == threads.MAIN_THREAD_ID
                and bool(waits) and threads.current_id(receiver) == threads.MAIN_THREAD_ID
                and receiver.depth == waits[-1])

    while not answered() and not gone():
        deliver_sent(emu)
        if driver_waits():
            deliver_sent(receiver)
        if answered() or gone():
            break
        threads.wait(emu, lambda: answered() or sent_pending(emu, me.id) or gone(), 0xFFFFFFFF, what, park=True)
    if not answered():
        waiting = _sent(emu).get(_sent_key(receiver, tid), [])
        if record in waiting:
            waiting.remove(record)
        return False
    return True


@api("SendMessageA", 4)
def SendMessageA(emu, hwnd, msg, wparam, lparam):
    return send(emu, hwnd, msg, wparam, lparam)


@api("SendMessageTimeoutA", 7)
def SendMessageTimeoutA(emu, hwnd, msg, wparam, lparam, flags, timeout, p_result):
    """SendMessage, with the result written to *p_result. TRUE, as a window here always answers in time; FALSE for a
    window that isn't there."""
    if hwnd != 0xFFFF and hwnd not in windows(emu):
        emu.last_error = 1400  # ERROR_INVALID_WINDOW_HANDLE
        return 0
    result = send(emu, hwnd, msg, wparam, lparam)
    if p_result:
        emu.put_u32(p_result, result or 0)
    return 1


@api("SendNotifyMessageA", 4)
def SendNotifyMessageA(emu, hwnd, msg, wparam, lparam):
    """To a window of the calling thread, as SendMessage; to another thread's window, a sent message that nobody
    waits for: "If the window was created by a different thread, SendNotifyMessage passes the message to the window
    procedure and returns immediately" (its documentation), and the receiving thread runs it, before posted
    messages, when it next retrieves messages (Wine's MSG_NOTIFY on the SEND_MESSAGE list). HWND_BROADCAST (0xFFFF)
    goes to every top-level window."""
    targets = ([h for h, w in windows(emu).items() if not w.style & WS_CHILD] if hwnd == 0xFFFF else [hwnd])
    for target in targets:
        win = windows(emu).get(target)
        if win is None:
            continue
        if win.process == emu.__dict__.get("process_id", 1) and _window_thread(emu, target) == _thread_now(emu):
            send(emu, target, msg, wparam, lparam)
        else:
            _sent(emu).setdefault((win.process, _window_thread(emu, target)), []).append(
                dict(hwnd=target, msg=msg, wparam=wparam, lparam=lparam, sender=_thread_now(emu), result=0,
                     done=True, notify=True))
    return 1


@api("SendDlgItemMessageA", 5)
def SendDlgItemMessageA(emu, hwnd, item, msg, wparam, lparam):
    return send(emu, GetDlgItem(emu, hwnd, item), msg, wparam, lparam)


@api("PostMessageA", 4)
def PostMessageA(emu, hwnd, msg, wparam, lparam):
    """Into the queue of the thread that made the window; with no window, the calling thread's
    (PostThreadMessage)."""
    if hwnd:
        _state(emu)["queue"].append((hwnd, msg, wparam, lparam))
    else:
        _state(emu)["queue"].append((0, msg, wparam, lparam, _thread_now(emu)))
    return 1


@api("PostThreadMessageA", 4)
def PostThreadMessageA(emu, thread_id, msg, wparam, lparam):
    _state(emu)["queue"].append((0, msg, wparam, lparam, thread_id))
    return 1


@api("PostQuitMessage", 1)
def PostQuitMessage(emu, code):
    _state(emu)["queue"].append((0, WM_QUIT, code, 0, _thread_now(emu)))


def _thread_now(emu) -> int:
    return threads.current_id(emu)


def _window_thread(emu, hwnd: int) -> int:
    win = _state(emu)["windows"].get(hwnd)
    return (win.thread if win is not None and win.thread else threads.MAIN_THREAD_ID)


def _queue_thread(emu, entry) -> int:
    """The thread whose queue a queued message is in: the one named for a thread message, else the window's."""
    return entry[4] if len(entry) > 4 else _window_thread(emu, entry[0])


def _mine(emu, entry) -> bool:
    return _queue_thread(emu, entry) == _thread_now(emu)


def _wanted(emu, target: int, msg: int, hwnd: int, low: int, high: int) -> bool:
    """Whether GetMessage's or PeekMessage's filter lets a message through: hwnd 0 takes any, -1 only messages for
    no window, any other that window and its children; a range of 0 to 0 takes any message. WM_QUIT always comes."""
    if msg == WM_QUIT:
        return True
    if (low or high) and not low <= msg <= high:
        return False
    if hwnd == 0:
        return True
    if hwnd == 0xFFFFFFFF:
        return target == 0
    return target == hwnd or _is_within(emu, target, hwnd)


# The structures window messages point to, by their fields (Arch.layout). MSG: window, message, wParam, lParam, time and
# the cursor's place. CREATESTRUCT: parameter, instance, menu, parent, height, width, y, x, style, name, class and extended
# style. WINDOWPOS: window, the one it goes behind, x, y, width, height and flags. PAINTSTRUCT, up to the fields the program
# reads: the DC, whether to erase, and the rectangle.
MSG, CREATESTRUCT, WINDOWPOS, PAINTSTRUCT = "PI2PI2i", "4P4iI2PI", "2P4iI", "PI4i"
PAINTSTRUCT_SIZES = {4: 64, 8: 72}


def _put_message(emu, p, hwnd, msg, wparam=0, lparam=0, at=(0, 0)) -> None:
    emu.put(MSG, p, hwnd, msg, wparam & emu.arch.mask, lparam & emu.arch.mask, 0, *at)


def _new_create_struct(emu, param, inst, menu, parent, x, y, w, h, style, name, cls, exstyle) -> int:
    cs = emu.alloc(emu.arch.layout(CREATESTRUCT).size)
    emu.put(CREATESTRUCT, cs, param, inst, menu, parent, _signed(h & 0xFFFFFFFF), _signed(w & 0xFFFFFFFF),
            _signed(y & 0xFFFFFFFF), _signed(x & 0xFFFFFFFF), style, name, cls, exstyle)
    return cs


def _take_message(emu, p, remove=True, hwnd=0, low=0, high=0, looks_at=None) -> bool:
    """The next message the filter lets through, in Windows' order: posted messages and input as they came, then
    WM_PAINT for a window with something to paint (which stays until it is painted), then WM_TIMER. What is in the
    queue of the kinds `looks_at` (QS_ bits, all by default) is no longer new to the thread (_look_at_queue)."""
    looks_at = _QS_ALL if looks_at is None else looks_at
    deliver_sent(emu)
    _look_at_queue(emu, looks_at)
    queue = _state(emu)["queue"]
    for timers in (False, True):
        if timers:
            if not (low or high) or low <= WM_PAINT <= high:
                target = _needs_paint(emu, lambda h: _wanted(emu, h, WM_PAINT, hwnd, low, high))
                if target:
                    _put_message(emu, p, target, WM_PAINT)
                    return True
            post_due_timers(emu)
            _look_at_queue(emu, looks_at & QS_TIMER)  # timers that were due before the thread looked
        me = _thread_now(emu)
        for i, entry in enumerate(queue):
            if (entry[1] == WM_TIMER) != timers or _queue_thread(emu, entry) != me:
                continue
            target, msg, wparam, lparam = entry[:4]
            if _wanted(emu, target, msg, hwnd, low, high):
                if remove:
                    queue.pop(i)
                    if msg in (WM_KEYDOWN, WM_SYSKEYDOWN):  # the thread's key state follows the messages it takes
                        emu.state.setdefault("keys_down", set()).add(wparam & 0xFF)
                    elif msg in (WM_KEYUP, WM_SYSKEYUP):
                        emu.state.setdefault("keys_down", set()).discard(wparam & 0xFF)
                    elif msg in (0x0201, 0x0203):  # WM_LBUTTONDOWN, WM_LBUTTONDBLCLK: VK_LBUTTON
                        emu.state.setdefault("keys_down", set()).add(0x01)
                    elif msg == 0x0202:
                        emu.state.setdefault("keys_down", set()).discard(0x01)
                    if msg in (0x0201, 0x0204, 0x0207) and not _mouse_activate(emu, target, msg):
                        return _take_message(emu, p, remove, hwnd, low, high)  # MA_*ANDEAT: the press is dropped
                pt = emu.state.get("cursor", (0, 0)) if 0x0200 <= msg <= 0x020A else (0, 0)
                _put_message(emu, p, target, msg, wparam, lparam, pt)
                return True
    return False


def _mouse_activate(emu, target: int, msg: int) -> bool:
    """A mouse button pressed in a window whose top-level window isn't the active one: Windows sends it
    WM_MOUSEACTIVATE (wParam the top-level window, lParam the hit-test code, HTCLIENT, and the mouse message), and
    activates the top-level window when the answer is MA_ACTIVATE or MA_ACTIVATEANDEAT. Returns False when the
    answer, MA_ACTIVATEANDEAT or MA_NOACTIVATEANDEAT, discards the mouse message (the WM_MOUSEACTIVATE docs)."""
    ws = windows(emu)
    if target not in ws:
        return True
    top = root_window(emu, target)
    if top == _state(emu)["active"] or top not in ws or not ws[top].visible or not ws[top].enabled:
        return True
    answer = send(emu, target, WM_MOUSEACTIVATE, top, (msg << 16) | 1)  # HTCLIENT
    if answer in (MA_ACTIVATE, 2):  # MA_ACTIVATEANDEAT
        activate(emu, top)
    return answer not in (2, 4)  # MA_ACTIVATEANDEAT, MA_NOACTIVATEANDEAT


def _input_ready(emu, hwnd=0, low=0, high=0) -> bool:
    from . import threads

    return threads.until(emu, lambda: has_message(emu, hwnd, low, high) or sent_pending(emu))


def has_message(emu, hwnd=0, low=0, high=0) -> bool:
    """Whether GetMessage, with this filter, would return now: a message in the queue, a window to paint or a timer
    due."""
    me = _thread_now(emu)
    if any(_queue_thread(emu, e) == me and _wanted(emu, e[0], e[1], hwnd, low, high) for e in _state(emu)["queue"]):
        return True
    if (not (low or high) or low <= WM_PAINT <= high) and _needs_paint(
            emu, lambda h: _wanted(emu, h, WM_PAINT, hwnd, low, high)):
        return True
    if (low or high) and not low <= WM_TIMER <= high:
        return False
    return _own_timer_due(emu, hwnd, low, high)


def wait_for_user(emu, resumable: bool = False) -> None:
    """Nothing more will happen until the user acts. A driver's emu.on_idle(emu) may act (queue input) and
    return True, and the program carries on; otherwise the run stops, idle. `resumable`: the caller is a stub the
    program called that can simply run again (GetMessageA, say), not a loop of the harness's own (a modal dialog's),
    so if this is the main thread's outermost call, Emulator.resume() can carry on from the stop."""
    emu.resumable_stop = resumable and emu.at_outermost()  # for a driver, and Emulator.resume()
    # What any driver does first, whatever its steps: answer a program's own message box (emu.answer_first, a list
    # of callables that each act and return True when they find one), as MessageBoxA answers Windows' own
    emu.__dict__.setdefault("input_waits", []).append(emu.depth)  # for send_to_thread
    try:
        for answer in getattr(emu, "answer_first", ()):
            if answer(emu):
                emu.resumable_stop = False
                return
        handler = getattr(emu, "on_idle", None)
        if handler is not None and handler(emu):
            emu.resumable_stop = False
            return
    finally:
        emu.input_waits.pop()
    raise EmuError("idle", "the program is waiting for input", emu.u32(emu.uc.reg_read(_ESP)))


@api("GetMessageA", 4)
def GetMessageA(emu, p, hwnd, low, high):
    if has_message(emu, hwnd, low, high):
        from . import threads

        threads.yield_turn(emu)
    while not _take_message(emu, p, True, hwnd, low, high):
        if not _input_ready(emu, hwnd, low, high):
            wait_for_user(emu, resumable=True)
    return 0 if emu.unpack(MSG, p)[1] == WM_QUIT else 1


@api("PeekMessageA", 5)
def PeekMessageA(emu, p, hwnd, low, high, flags):
    """An empty queue gives the other ready threads a turn before PeekMessage returns. On Windows a thread that polls
    an empty queue runs until its time slice ends, and the scheduler then runs the next ready thread ("Context
    Switches" in Microsoft's documentation); the harness switches threads only at calls, so it switches here. The
    others run from inside the call, each until it waits, and PeekMessage then looks again: the order in which ready
    threads run is not defined by Windows. A thread other than the first gives them a turn before taking a message
    too (threads.yield_turn)."""
    if flags & 1 and has_message(emu, hwnd, low, high):
        from . import threads

        threads.yield_turn(emu)
    looks_at = _peek_looks_at(flags)
    if _take_message(emu, p, bool(flags & 1), hwnd, low, high, looks_at):
        return 1
    from . import threads

    me = threads.current(emu)
    if any(threads._runnable(t, me) for t in threads.all_threads(emu)):
        threads.run_others(emu, lambda: has_message(emu, hwnd, low, high) or sent_pending(emu))
        return 1 if _take_message(emu, p, bool(flags & 1), hwnd, low, high, looks_at) else 0
    return 0


def _peek_looks_at(flags: int) -> int:
    """The kinds of input PeekMessage's PM_QS_ flags (its high word; none means all) make no longer new, as Wine's
    get_message does: posted messages with timers and hot keys, all input together, and paint."""
    kinds = (flags >> 16) or _QS_ALL
    bits = 0
    if kinds & QS_POSTMESSAGE:
        bits |= QS_POSTMESSAGE | QS_TIMER | QS_HOTKEY
    if kinds & QS_INPUT:
        bits |= QS_INPUT
    if kinds & QS_PAINT:
        bits |= QS_PAINT
    return bits


@api("DispatchMessageA", 1)
def DispatchMessageA(emu, p):
    """A WM_TIMER with a TIMERPROC goes to the procedure, with the tick count, not to the window. While a WM_TIMER
    is handled, a timer set (SetTimer) carries on the one that fired, for clock.skip_repeats: a program that kills
    its timer at each tick and sets a new one for the next (an animation's frames) keeps one timer firing."""
    hwnd, msg, wparam, lparam = emu.unpack(MSG, p)[:4]
    if msg != WM_TIMER:
        return send(emu, hwnd, msg, wparam, lparam)
    from . import clock

    st = _state(emu)
    outer, st["timer_tick"] = st.get("timer_tick"), clock.now(emu)
    try:
        if lparam:
            return emu.call(lparam, hwnd, msg, wparam, clock.ticks(emu))
        return send(emu, hwnd, msg, wparam, lparam)
    finally:
        st["timer_tick"] = outer


const("TranslateMDISysAccel", 2, 0)
@api("IsDialogMessageA", 2)
def IsDialogMessageA(emu, dlg, p):
    """The dialog manager's keyboard: a message for the dialog or one of its controls is handled here, and
    translated and dispatched when no key of the dialog's own applies. Tab and Shift+Tab move between tab stops,
    the arrow keys within a group, Escape is Cancel, Enter the focused or default push button, and a character
    (or Alt and a character) presses the control whose label underlines it."""
    hwnd, msg, wparam, lparam = emu.unpack(MSG, p)[:4]
    ws = windows(emu)
    if dlg not in ws or (hwnd != dlg and not _is_within(emu, hwnd, dlg)):
        return 0
    down = emu.state.get("keys_down", set())
    if msg == WM_KEYDOWN:
        code = send(emu, hwnd, WM_GETDLGCODE, wparam, p)
        if not code & DLGC_WANTMESSAGE:
            if wparam == 0x09 and not code & DLGC_WANTTAB:  # VK_TAB
                send(emu, dlg, WM_NEXTDLGCTL, 1 if VK_SHIFT in down else 0, 0)
                return 1
            if wparam in (0x25, 0x26, 0x27, 0x28) and not code & DLGC_WANTARROWS:
                nxt = GetNextDlgGroupItem(emu, dlg, hwnd, 1 if wparam in (0x25, 0x26) else 0)
                if nxt and send(emu, nxt, WM_GETDLGCODE, wparam, p) == DLGC_BUTTON | DLGC_RADIOBUTTON:
                    set_focus(emu, nxt)
                    if ws[nxt].style & 0xF == 9 and send(emu, nxt, 0x00F0, 0, 0) != 1:  # BS_AUTORADIOBUTTON, BM_GETCHECK
                        send(emu, nxt, 0x00F5, 1, 0)  # BM_CLICK
                else:
                    send(emu, dlg, WM_NEXTDLGCTL, nxt, 1)
                return 1
            if wparam in (0x1B, 0x03):  # VK_ESCAPE, VK_CANCEL
                send(emu, dlg, WM_COMMAND, 2, GetDlgItem(emu, dlg, 2))
                return 1
            if wparam in (0x0D, 0x2B):  # VK_RETURN, VK_EXECUTE
                focus = _state(emu)["focus"]
                fcode = send(emu, focus, WM_GETDLGCODE, 0, 0) if focus and _is_within(emu, focus, dlg) else 0
                if fcode & (DLGC_DEFPUSHBUTTON | DLGC_UNDEFPUSHBUTTON):  # a focused push button is the default
                    send(emu, dlg, WM_COMMAND, ws[focus].menu & 0xFFFF, focus)
                else:
                    got = send(emu, dlg, DM_GETDEFID, 0, 0)
                    ident = got & 0xFFFF if got >> 16 == DC_HASDEFID else 1
                    button = GetDlgItem(emu, dlg, ident)
                    if not button or ws[button].enabled:
                        send(emu, dlg, WM_COMMAND, ident, button)
                return 1
    elif msg in (WM_CHAR, WM_SYSCHAR):
        if msg == WM_CHAR:
            code = send(emu, hwnd, WM_GETDLGCODE, wparam, p)
            wants = code & (DLGC_WANTCHARS | DLGC_WANTMESSAGE) or (wparam == 0x09 and code & DLGC_WANTTAB)
        else:
            wants = False
        if not wants and wparam != 0x20 and _dialog_mnemonic(emu, dlg, hwnd, wparam):
            return 1
    TranslateMessage(emu, p)
    DispatchMessageA(emu, p)
    return 1


def _mnemonic(text: bytes) -> Optional[int]:
    """The character a label underlines: the one after a single &."""
    i = 0
    while i < len(text) - 1:
        if text[i] == 0x26:
            if text[i + 1] != 0x26:
                return text[i + 1]
            i += 1
        i += 1
    return None


def _dialog_mnemonic(emu, dlg: int, start: int, ch: int) -> bool:
    """Press the control whose label underlines ch, looking from the control after `start` round to it: a button is
    clicked; a static or group box gives the focus to the next tab stop after it."""
    ws = windows(emu)
    kids = dialog_controls(emu, dlg)
    if not kids:
        return False
    start = dialog_control_of(emu, dlg, start) or start
    first = kids.index(start) + 1 if start in kids else 0
    want = bytes([ch & 0xFF]).lower()
    for k in range(len(kids)):
        ctl = kids[(first + k) % len(kids)]
        win = ws.get(ctl)
        if win is None or not win.visible:
            continue
        code = send(emu, ctl, WM_GETDLGCODE, 0, 0)
        if not code & (DLGC_BUTTON | DLGC_STATIC):
            continue
        under = _mnemonic(win.text)
        if under is None or bytes([under]).lower() != want:
            continue
        if code & DLGC_STATIC or win.style & 0xF == 7:  # a label or group box: the control after it
            after = kids[kids.index(ctl) + 1:]
            nxt = next((h for h in after if ws[h].style & WS_TABSTOP and ws[h].visible and ws[h].enabled), 0)
            if nxt:
                send(emu, dlg, WM_NEXTDLGCTL, nxt, 1)
        elif win.enabled:
            if code & DLGC_RADIOBUTTON or win.style & 0xF in (2, 3, 5, 6):  # check boxes and radio buttons
                set_focus(emu, ctl)
            send(emu, ctl, 0x00F5, 0, 0)  # BM_CLICK
        return True
    return False
const("SetMessageQueue", 1, 1)
const("GetMessagePos", 0, 0)
@api("GetMessageTime", 0)
def GetMessageTime(emu):
    from . import clock

    return clock.ticks(emu)


@api("GetWindowLongA", 2)
def GetWindowLongA(emu, hwnd, index):
    win = windows(emu).get(hwnd)
    if win is None:
        return 0
    index = _signed(index)
    if index >= 0:
        if index + 4 > len(win.extra):
            return 0
        return struct.unpack_from("<I", win.extra, index)[0]
    return {
        GWL_WNDPROC: win.wndproc or (python_wndproc(emu) if win.cls.python_proc is not None else 0),
        GWL_HINSTANCE: emu.base,
        GWL_HWNDPARENT: win.parent,
        GWL_ID: win.menu if win.style & WS_CHILD else 0,
        GWL_STYLE: win.style,
        GWL_EXSTYLE: win.exstyle,
        GWL_USERDATA: win.user_data,
    }.get(index, 0)


@api("SetWindowLongA", 3)
def SetWindowLongA(emu, hwnd, index, value):
    win = windows(emu).get(hwnd)
    if win is None:
        return 0
    old = GetWindowLongA(emu, hwnd, index)
    index = _signed(index)
    if index >= 0:
        if index + 4 <= len(win.extra):
            struct.pack_into("<I", win.extra, index, value)
    elif index == GWL_WNDPROC:
        win.wndproc = value
    elif index == GWL_STYLE:
        win.style = value
    elif index == GWL_EXSTYLE:
        win.exstyle = value
    elif index == GWL_USERDATA:
        win.user_data = value
    elif index == GWL_ID:
        win.menu = value
    return old


@api("GetParent", 1)
def GetParent(emu, hwnd):
    win = windows(emu).get(hwnd)
    return win.parent if win else 0


@api("GetWindow", 2)
def GetWindow(emu, hwnd, cmd):
    ws = windows(emu)
    win = ws.get(hwnd)
    if win is None:
        return 0
    if cmd == 5:  # GW_CHILD
        return win.children[0] if win.children else 0
    if cmd == 4:  # GW_OWNER: "the specified window's owner window, if any" (a top-level window's)
        return _owner(emu, hwnd)
    siblings = ws[win.parent].children if win.parent in ws else []
    if hwnd in siblings:
        i = siblings.index(hwnd)
        if cmd == 2:  # GW_HWNDNEXT
            return siblings[i + 1] if i + 1 < len(siblings) else 0
        if cmd == 3:  # GW_HWNDPREV
            return siblings[i - 1] if i > 0 else 0
        if cmd == 0:
            return siblings[0]
        if cmd == 1:
            return siblings[-1]
    return 0


@api("GetClassNameA", 3)
def GetClassNameA(emu, hwnd, buf, size):
    win = windows(emu).get(hwnd)
    text = (win.cls.name.encode() if win else b"")[: size - 1]
    emu.write(buf, text + b"\0")
    return len(text)


@api("GetWindowTextA", 3)
def GetWindowTextA(emu, hwnd, buf, size):
    """A window of this process is sent WM_GETTEXT; another process's window gives the text Windows keeps for it,
    with no message."""
    win = windows(emu).get(hwnd)
    if win is None or size <= 0:
        return 0
    if win.process == emu.__dict__.get("process_id", 1):
        emu.write(buf, b"\0")
        return send(emu, hwnd, WM_GETTEXT, size, buf)
    text = win.text[: size - 1]
    emu.write(buf, text + b"\0")
    return len(text)


def window_text(emu, hwnd: int) -> bytes:
    """A window's text as another program reads it: WM_GETTEXTLENGTH, then WM_GETTEXT, sent to the window (its
    process's, if another's). A control that keeps its own text, as Rich Edit does, gives that."""
    if hwnd not in windows(emu):
        return b""
    size = send(emu, hwnd, WM_GETTEXTLENGTH) + 1
    buf = emu.alloc(size)
    emu.write(buf, b"\0")
    got = send(emu, hwnd, WM_GETTEXT, size, buf)
    return emu.read(buf, min(got, size - 1))


@api("SetWindowTextA", 2)
def SetWindowTextA(emu, hwnd, text):
    """WM_SETTEXT to the window: its procedure, or DefWindowProc, keeps the text."""
    if hwnd not in windows(emu):
        return 0
    return 1 if send(emu, hwnd, WM_SETTEXT, 0, text) else 0


def _rect(emu, p, left, top, right, bottom):
    emu.write(p, struct.pack("<4i", left, top, right, bottom))


@api("GetClientRect", 2)
def GetClientRect(emu, hwnd, p):
    win = windows(emu).get(hwnd)
    w, h = win.client_size if win else SCREEN
    _rect(emu, p, 0, 0, w, h)
    return 1


def _window_origin(emu, hwnd) -> Tuple[int, int]:
    """Where a window's top-left corner is on the screen: a child's position is in its parent's client area."""
    ws = windows(emu)
    win = ws.get(hwnd)
    if win is None:
        return 0, 0
    px, py = _screen_origin(emu, win.parent) if win.style & WS_CHILD and win.parent in ws else (0, 0)
    return px + win.rect[0], py + win.rect[1]


def _screen_origin(emu, hwnd) -> Tuple[int, int]:
    """Where a window's client area starts on the screen."""
    ws = windows(emu)
    if hwnd not in ws:
        return 0, 0
    x, y = _window_origin(emu, hwnd)
    return x + ws[hwnd].nc[0], y + ws[hwnd].nc[1]


@api("GetWindowRect", 2)
def GetWindowRect(emu, hwnd, p):
    win = windows(emu).get(hwnd)
    if win is None:
        _rect(emu, p, 0, 0, *SCREEN)
        return 1
    x, y = _window_origin(emu, hwnd)
    _rect(emu, p, x, y, x + win.rect[2], y + win.rect[3])
    return 1


@api("ClientToScreen", 2)
def ClientToScreen(emu, hwnd, p):
    x, y = _screen_origin(emu, hwnd)
    px, py = struct.unpack("<2i", emu.read(p, 8))
    emu.write(p, struct.pack("<2i", px + x, py + y))
    return 1


@api("ScreenToClient", 2)
def ScreenToClient(emu, hwnd, p):
    x, y = _screen_origin(emu, hwnd)
    px, py = struct.unpack("<2i", emu.read(p, 8))
    emu.write(p, struct.pack("<2i", px - x, py - y))
    return 1


@api("MoveWindow", 6)
def MoveWindow(emu, hwnd, x, y, w, h, repaint):
    return set_window_pos(emu, hwnd, 0, x, y, w, h, SWP_NOZORDER | SWP_NOACTIVATE | (0 if repaint else SWP_NOREDRAW))


@api("SetWindowPos", 7)
def SetWindowPos(emu, hwnd, after, x, y, w, h, flags):
    return set_window_pos(emu, hwnd, after, x, y, w, h, flags)


WM_WINDOWPOSCHANGING, WM_WINDOWPOSCHANGED = 0x0046, 0x0047
SWP_NOSIZE, SWP_NOMOVE, SWP_NOZORDER, SWP_NOREDRAW, SWP_NOACTIVATE, SWP_FRAMECHANGED = 0x1, 0x2, 0x4, 0x8, 0x10, 0x20
SWP_SHOWWINDOW, SWP_HIDEWINDOW, SWP_NOSENDCHANGING = 0x40, 0x80, 0x400
SWP_NOCLIENTSIZE, SWP_NOCLIENTMOVE = 0x800, 0x1000  # set by Windows itself when the client area did not change


HWND_TOP, HWND_BOTTOM, HWND_TOPMOST, HWND_NOTOPMOST = 0, 1, 0xFFFFFFFF, 0xFFFFFFFE


def _restack(emu, win, after: int) -> None:
    """Move a child window in its siblings' Z order, which is also the dialog's tab order: to the top (HWND_TOP;
    HWND_TOPMOST and HWND_NOTOPMOST act as HWND_TOP for a child), the bottom (HWND_BOTTOM), or just below the
    sibling `after`. A top-level window's place is its activation's business."""
    ws = windows(emu)
    if not win.style & WS_CHILD or win.parent not in ws:
        return
    siblings = ws[win.parent].children
    if win.hwnd not in siblings or after == win.hwnd:
        return
    if after not in (HWND_TOP, HWND_BOTTOM, HWND_TOPMOST, HWND_NOTOPMOST) and after not in siblings:
        return
    siblings.remove(win.hwnd)
    if after == HWND_BOTTOM:
        siblings.append(win.hwnd)
    elif after in (HWND_TOP, HWND_TOPMOST, HWND_NOTOPMOST):
        siblings.insert(0, win.hwnd)
    else:
        siblings.insert(siblings.index(after) + 1, win.hwnd)


def set_window_pos(emu, hwnd, after, x, y, w, h, flags) -> int:
    """SetWindowPos as Windows runs it: flags that change nothing are added (SWP_NOMOVE, SWP_NOSIZE, and showing a
    visible window or hiding a hidden one is dropped); the window gets WM_WINDOWPOSCHANGING, which may change the
    WINDOWPOS; a new size or frame asks for the client area (WM_NCCALCSIZE); then WM_WINDOWPOSCHANGED, marked
    SWP_NOCLIENTSIZE or SWP_NOCLIENTMOVE when the client area kept its size or place, which DefWindowProc turns
    into WM_SIZE and WM_MOVE. A top-level window is activated unless SWP_NOACTIVATE."""
    ws = windows(emu)
    win = ws.get(hwnd)
    if win is None:
        emu.last_error = 1400
        return 0
    x, y, w, h = _signed(x), _signed(y), _signed(w), _signed(h)
    if flags & SWP_NOMOVE:
        x, y = win.rect[0], win.rect[1]
    if flags & SWP_NOSIZE:
        w, h = win.rect[2], win.rect[3]
    if (x, y) == tuple(win.rect[0:2]):
        flags |= SWP_NOMOVE
    if (w, h) == tuple(win.rect[2:4]):
        flags |= SWP_NOSIZE
    if win.visible:
        flags &= ~SWP_SHOWWINDOW
    else:
        flags &= ~SWP_HIDEWINDOW
    pos = emu.alloc(emu.arch.layout(WINDOWPOS).size)
    if not flags & SWP_NOSENDCHANGING:
        emu.put(WINDOWPOS, pos, hwnd, after, x, y, w, h, flags)
        send(emu, hwnd, WM_WINDOWPOSCHANGING, 0, pos)
        if hwnd not in ws:
            return 0
        _, _, x, y, w, h, flags = emu.unpack(WINDOWPOS, pos)
    old_client = (win.rect[0] + win.nc[0], win.rect[1] + win.nc[1], *win.client_size)
    win.rect = [x, y, w, h]
    if not flags & SWP_NOZORDER:
        _restack(emu, win, after)
        if not win.style & WS_CHILD and after in (HWND_TOPMOST, HWND_NOTOPMOST):
            # "HWND_TOPMOST: Places the window above all non-topmost windows. The window maintains its topmost
            # position even when it is deactivated" (SetWindowPos); its extended style says so (WS_EX_TOPMOST)
            win.exstyle = win.exstyle | WS_EX_TOPMOST if after == HWND_TOPMOST else win.exstyle & ~WS_EX_TOPMOST
    if not flags & SWP_NOSIZE or not flags & SWP_NOMOVE or flags & SWP_FRAMECHANGED:
        calc_client(emu, hwnd, moved=True)
        if hwnd not in ws:
            return 0
    new_client = (win.rect[0] + win.nc[0], win.rect[1] + win.nc[1], *win.client_size)
    if new_client[2:] == old_client[2:]:
        flags |= SWP_NOCLIENTSIZE
    if new_client[:2] == old_client[:2]:
        flags |= SWP_NOCLIENTMOVE
    if flags & SWP_SHOWWINDOW:
        win.visible = True
        invalidate(emu, hwnd, None, True, True)
    elif flags & SWP_HIDEWINDOW:
        win.visible = False
        _invalidate_under(emu, win)
    elif not flags & SWP_NOCLIENTSIZE and not flags & SWP_NOREDRAW and win.visible:
        invalidate(emu, hwnd, None, True, True)
    emu.put(WINDOWPOS, pos, hwnd, after, x, y, w, h, flags)
    send(emu, hwnd, WM_WINDOWPOSCHANGED, 0, pos)
    if hwnd not in ws:
        return 1
    # A window hidden this way keeps the activation and the focus (ShowWindow moves them); EndDialog and MFC's
    # dialogs hide with SetWindowPos and then activate the owner themselves if the dialog is still active.
    if not flags & SWP_NOACTIVATE and not win.style & WS_CHILD and win.visible:
        activate(emu, hwnd)
    return 1


@api("GetWindowPlacement", 2)
def GetWindowPlacement(emu, hwnd, p):
    win = windows(emu).get(hwnd)
    x, y, w, h = win.rect if win else (0, 0, *SCREEN)
    emu.write(p, struct.pack("<3I4i4i", 44, 0, 1, -1, -1, -1, -1, x, y, x + w, y + h))
    return 1


@api("ShowWindow", 2)
def ShowWindow(emu, hwnd, cmd):
    win = windows(emu).get(hwnd)
    if win is None:
        return 0
    return show_window(emu, hwnd, cmd)


@api("IsWindowVisible", 1)
def IsWindowVisible(emu, hwnd):
    win = windows(emu).get(hwnd)
    return 1 if win and win.visible else 0


@api("EnableWindow", 2)
def EnableWindow(emu, hwnd, enable):
    win = windows(emu).get(hwnd)
    if win is None:
        return 0
    was = win.enabled
    if was == bool(enable):
        return 0 if was else 1
    st = _state(emu)
    if not enable:
        win.enabled = False
        if st["focus"] and _is_within(emu, st["focus"], hwnd):
            set_focus(emu, 0)
        if st.get("capture") and _is_within(emu, st["capture"], hwnd):
            st["capture"] = 0
    else:
        win.enabled = True
    send(emu, hwnd, WM_ENABLE, int(bool(enable)), 0)
    return 0 if was else 1


@api("IsWindowEnabled", 1)
def IsWindowEnabled(emu, hwnd):
    win = windows(emu).get(hwnd)
    return 1 if win and win.enabled else 0


const("IsIconic", 1, 0)
@api("BringWindowToTop", 1)
def BringWindowToTop(emu, hwnd):
    if hwnd not in windows(emu):
        return 0
    if not windows(emu)[hwnd].style & WS_CHILD:
        activate(emu, hwnd)
    else:
        _restack(emu, windows(emu)[hwnd], HWND_TOP)
    return 1


@api("SetForegroundWindow", 1)
def SetForegroundWindow(emu, hwnd):
    if hwnd not in windows(emu):
        return 0
    activate(emu, hwnd, focus=True)
    return 1
const("ScrollWindow", 5, 1)
const("DrawMenuBar", 1, 1)
const("MessageBeep", 1, 1)
const("WinHelpA", 4, 1)


# ----- what needs painting --------------------------------------------------
# Each window keeps the part of its client area that needs painting (a rectangle: what Windows keeps is a region,
# and its bounding box is what BeginPaint reports in rcPaint). A window that has one gets WM_PAINT when its thread
# finds no other message waiting, until it is validated: by BeginPaint, ValidateRect, or DefWindowProc's WM_PAINT.

WM_PAINT, WM_ERASEBKGND = 0x000F, 0x0014


def invalidate(emu, hwnd: int, rect=None, erase: bool = True, children: bool = False) -> None:
    win = windows(emu).get(hwnd)
    if win is None:
        return
    w, h = win.client_size
    l, t, r, b = rect if rect is not None else (0, 0, w, h)
    l, t, r, b = max(l, 0), max(t, 0), min(r, w), min(b, h)
    if r > l and b > t:
        if win.update is None:
            win.update = [l, t, r, b]
        else:
            u = win.update
            win.update = [min(u[0], l), min(u[1], t), max(u[2], r), max(u[3], b)]
        win.erase = win.erase or erase
    if children:
        for child in win.children:
            invalidate(emu, child, None, erase, True)


def validate(emu, hwnd: int, rect=None) -> None:
    win = windows(emu).get(hwnd)
    if win is None or win.update is None:
        return
    u = win.update
    if rect is None or (rect[0] <= u[0] and rect[1] <= u[1] and rect[2] >= u[2] and rect[3] >= u[3]):
        win.update, win.erase = None, False


def _shown(emu, win) -> bool:
    ws = windows(emu)
    while win is not None:
        style = win.style
        if not style & WS_VISIBLE:
            return False
        win = ws.get(win.parent) if style & WS_CHILD else None
    return True


def _draws_nothing(emu, win) -> bool:
    """A window of one of the emulator's own classes that paints nothing: not owner-drawn, its class doesn't
    paint itself, and it isn't a dialog with the program's own dialog procedure (which gets WM_PAINT through
    DefDlgProc). Its update region is simply dropped."""
    if win.cls.python_proc is None or win.wndproc not in (0, emu.__dict__.get("_python_wndproc")):
        return False
    proc = getattr(win, "dlgproc", 0)
    programs_dialog = isinstance(proc, int) and proc != 0
    return not dialogs.owner_drawn(win) and not win.cls.paints and not programs_dialog


def _needs_paint(emu, wanted=None) -> int:
    """A window of the calling thread's that has something to paint (and that `wanted` accepts), or 0. Windows of the
    emulator's own classes draw nothing, so theirs is simply dropped, except owner-drawn controls, whose owner
    draws them."""
    me = _thread_now(emu)
    for hwnd, win in list(windows(emu).items()):
        if win.update is None or (wanted is not None and not wanted(hwnd)):
            continue
        if _window_thread(emu, hwnd) != me:
            continue  # another thread's window: that thread paints it
        if _draws_nothing(emu, win):
            win.update, win.erase = None, False
            continue
        if _shown(emu, win):
            return hwnd
    return 0


def _read_rect(emu, p):
    return list(struct.unpack("<4i", emu.read(p, 16))) if p else None


@api("InvalidateRect", 3)
def InvalidateRect(emu, hwnd, p_rect, erase):
    if hwnd == 0:  # every window
        for h, win in windows(emu).items():
            if not win.style & WS_CHILD:
                invalidate(emu, h, None, bool(erase), True)
        return 1
    if hwnd not in windows(emu):
        return 0
    invalidate(emu, hwnd, _read_rect(emu, p_rect), bool(erase))
    return 1


@api("InvalidateRgn", 3)
def InvalidateRgn(emu, hwnd, hrgn, erase):
    """The region's bounding box, or the whole client area for no region."""
    box = None
    if hrgn:
        p = emu.alloc(16)
        if HANDLERS.get("GetRgnBox") and HANDLERS["GetRgnBox"][0](emu, hrgn, p):
            box = _read_rect(emu, p)
    invalidate(emu, hwnd, box, bool(erase))
    return 1


@api("ValidateRect", 2)
def ValidateRect(emu, hwnd, p_rect):
    validate(emu, hwnd, _read_rect(emu, p_rect))
    return 1


@api("ValidateRgn", 2)
def ValidateRgn(emu, hwnd, hrgn):
    validate(emu, hwnd, None)
    return 1


@api("GetUpdateRect", 3)
def GetUpdateRect(emu, hwnd, p, erase):
    win = windows(emu).get(hwnd)
    u = win.update if win else None
    if p:
        emu.write(p, struct.pack("<4i", *(u or (0, 0, 0, 0))))
    if u and erase and win.erase:
        win.erase = False
        send(emu, hwnd, WM_ERASEBKGND, HANDLERS["GetDC"][0](emu, hwnd), 0)
    return 1 if u else 0


@api("GetUpdateRgn", 3)
def GetUpdateRgn(emu, hwnd, hrgn, erase):
    """The window's update region copied into `hrgn`, in client coordinates, and the region's type (NULLREGION,
    SIMPLEREGION, COMPLEXREGION), or ERROR (0) for no window or no region. With `erase`, a background still to be
    erased is erased first (WM_ERASEBKGND), as GetUpdateRect does. The harness keeps a window's update region as
    its bounding rectangle."""
    from . import gdi32

    win = windows(emu).get(hwnd)
    if win is None or gdi32.region_rects(emu, hrgn) is None:
        return 0
    u = win.update
    kind = gdi32._set_region(emu, hrgn, [tuple(u)] if u and u[0] < u[2] and u[1] < u[3] else [])
    if u and erase and win.erase:
        win.erase = False
        send(emu, hwnd, WM_ERASEBKGND, HANDLERS["GetDC"][0](emu, hwnd), 0)
    return kind


@api("UpdateWindow", 1)
def UpdateWindow(emu, hwnd):
    win = windows(emu).get(hwnd)
    if win is None:
        return 0
    if win.update is not None and _shown(emu, win):
        if _draws_nothing(emu, win):
            win.update = None
        else:
            send(emu, hwnd, WM_PAINT, 0, 0)
    return 1


RDW_INVALIDATE, RDW_ERASE, RDW_VALIDATE, RDW_ALLCHILDREN, RDW_UPDATENOW = 0x1, 0x4, 0x8, 0x80, 0x100


@api("RedrawWindow", 4)
def RedrawWindow(emu, hwnd, p_rect, hrgn, flags):
    if hwnd == 0:
        hwnd = next((h for h, w in windows(emu).items() if not w.style & WS_CHILD), 0)
    rect = _read_rect(emu, p_rect)
    if flags & RDW_INVALIDATE:
        invalidate(emu, hwnd, rect, bool(flags & RDW_ERASE), bool(flags & RDW_ALLCHILDREN))
    if flags & RDW_VALIDATE:
        validate(emu, hwnd, rect)
    if flags & RDW_UPDATENOW:
        UpdateWindow(emu, hwnd)
        if flags & RDW_ALLCHILDREN:
            for child in list(windows(emu)[hwnd].children if hwnd in windows(emu) else []):
                UpdateWindow(emu, child)
    return 1


def _swap(emu, key, value):
    st = _state(emu)
    old = st[key]
    st[key] = value
    return old


@api("SetFocus", 1)
def SetFocus(emu, hwnd):
    return set_focus(emu, hwnd)


@api("GetFocus", 0)
def GetFocus(emu):
    return _state(emu)["focus"]


@api("SetActiveWindow", 1)
def SetActiveWindow(emu, hwnd):
    return activate(emu, hwnd, focus=True)


@api("GetActiveWindow", 0)
def GetActiveWindow(emu):
    return _state(emu)["active"]


@api("AttachThreadInput", 3)
def AttachThreadInput(emu, thread, other, attach):
    """Attached, two threads share the active, focus and capture windows (Microsoft's AttachThreadInput): the first
    takes the second's. A pair that isn't attached can't be detached (Wine's server, attach_thread_input). The harness
    keeps one input state for a process, so this matters for threads of two processes."""
    from . import processes, threads

    def process_of(tid):
        return next((p for p in processes.processes(emu).values() if tid in threads._state(p)["threads"]), None)

    first, second = process_of(thread), process_of(other)
    if first is None or second is None or thread == other:
        emu.last_error = 87  # ERROR_INVALID_PARAMETER
        return 0
    pairs = processes.machine(emu).setdefault("attached_input", set())
    if not attach:
        if (thread, other) not in pairs:
            emu.last_error = 5  # ERROR_ACCESS_DENIED
            return 0
        pairs.remove((thread, other))
        return 1
    pairs.add((thread, other))
    if first is not second:
        mine, theirs = _state(first), _state(second)
        for key in ("active", "focus", "capture"):
            mine[key] = theirs[key]
    return 1


@api("SetCapture", 1)
def SetCapture(emu, hwnd):
    return _swap(emu, "capture", hwnd)


@api("ReleaseCapture", 0)
def ReleaseCapture(emu):
    _state(emu)["capture"] = 0
    return 1


# Timers: _state["timers"] holds each timer's interval in ms, keyed by (window, ID); "timer_due" when it is next due
# (the machine's clock, µs), the TIMERPROC and the thread that set it. A due timer puts one WM_TIMER in the queue
# when the program looks for a message and finds none waiting, as Windows makes WM_TIMER only then. It is the
# queue of the window's thread, or for a timer with no window of the thread that set it.

WM_TIMER = 0x0113
USER_TIMER_MINIMUM = 10


def _timer_due(emu) -> dict:
    return _state(emu).setdefault("timer_due", {})


@api("SetTimer", 4)
def SetTimer(emu, hwnd, ident, ms, proc):
    from . import clock

    st = _state(emu)
    if hwnd == 0:
        # A thread timer: "If the hWnd parameter is NULL, and the nIDEvent does not match an existing timer then it
        # is ignored and a new timer ID is generated"; one of this thread's that matches is replaced, as a window's
        # timer is
        mine = _timer_due(emu).get((0, ident))
        if mine is None or len(mine) < 3 or mine[2] != _thread_now(emu):
            ident = st["next_timer"] = st.get("next_timer", 0x7FF0) + 1
    elif hwnd not in windows(emu):
        emu.last_error = 1400
        return 0
    ms = max(ms, USER_TIMER_MINIMUM)
    st["timers"][(hwnd, ident)] = ms
    # When it is next due, its TIMERPROC, the thread that set it, and when it last fired (None: not yet). "When
    # SetTimer replaces a timer, the timer is reset": it is due a whole interval from now, but it is the same timer,
    # which fired when it last did. One set while a WM_TIMER is handled carries on the timer that fired
    # (DispatchMessageA).
    replaced = _timer_due(emu).get((hwnd, ident))
    fired = replaced[3] if replaced is not None and len(replaced) > 3 else None
    if fired is None:
        fired = st.get("timer_tick")
    _timer_due(emu)[(hwnd, ident)] = [clock.now(emu) + 1000 * ms, proc, _thread_now(emu), fired]
    return ident or 1


@api("KillTimer", 2)
def KillTimer(emu, hwnd, ident):
    st = _state(emu)
    _timer_due(emu).pop((hwnd, ident), None)
    st["queue"][:] = [m for m in st["queue"] if not (m[1] == WM_TIMER and m[0] == hwnd and m[2] == ident)]
    return 1 if st["timers"].pop((hwnd, ident), None) is not None else 0


def _next_timer(emu):
    """When a timer is next due. While a driver skips repeats (clock.skip_repeats), a timer that has fired since
    then isn't counted."""
    from . import clock

    since = clock.repeats_since(emu)
    due = [entry[0] for entry in _timer_due(emu).values()
           if since is None or len(entry) < 4 or entry[3] is None or entry[3] < since]
    return min(due) if due else None


def _timer_thread(emu, key, entry) -> int:
    """The thread whose queue gets a timer's WM_TIMER."""
    return entry[2] if key[0] == 0 and len(entry) > 2 else _window_thread(emu, key[0])


def _own_timer_due(emu, hwnd=0, low=0, high=0) -> bool:
    """Whether a timer of the running thread's is due, and GetMessage's filter lets its WM_TIMER through."""
    from . import clock

    now, me = clock.now(emu), _thread_now(emu)
    return any(entry[0] <= now and _timer_thread(emu, key, entry) == me and _wanted(emu, key[0], WM_TIMER, hwnd, low, high)
               for key, entry in _timer_due(emu).items())


def post_due_timers(emu) -> None:
    """Put a WM_TIMER in the queue for each timer that is due and has none waiting there."""
    from . import clock

    st = _state(emu)
    now = clock.now(emu)
    for (hwnd, ident), entry in sorted(_timer_due(emu).items(), key=lambda kv: kv[1][0]):
        if entry[0] > now:
            continue
        if not any(m[1] == WM_TIMER and m[0] == hwnd and m[2] == ident for m in st["queue"]):
            message = (hwnd, WM_TIMER, ident, entry[1])
            st["queue"].append(message + (entry[2],) if hwnd == 0 and len(entry) > 2 else message)
        entry[0] = now + 1000 * st["timers"].get((hwnd, ident), USER_TIMER_MINIMUM)
        if len(entry) > 3:
            entry[3] = now


def pump(emu, seconds: float) -> int:
    """For a driver: run the first thread's message loop for `seconds` of machine time, as a program's GetMessage
    and DispatchMessage loop would, while the other threads run and time passes to each timer or wait that is due.
    Work that a DLL does from its own windows' messages, such as MAPI's idle routines, gets done. Returns the number
    of messages dispatched."""
    from . import clock, threads

    msg = emu.alloc(emu.arch.layout(MSG).size)
    end = clock.now(emu) + int(seconds * 1_000_000)
    dispatched = 0
    while clock.now(emu) < end:
        threads.run_others(emu)
        while _take_message(emu, msg):
            DispatchMessageA(emu, msg)
            dispatched += 1
        clock.allow_until(emu, end)
        if not clock.jump(emu, end):
            break
        post_due_timers(emu)
    emu.free(msg)
    return dispatched


def _register_timer_clock():
    from . import clock

    if _next_timer not in clock.DUE_SOURCES:
        clock.DUE_SOURCES.append(_next_timer)


_register_timer_clock()


# ----- painting ------------------------------------------------------------


@api("BeginPaint", 2)
def BeginPaint(emu, hwnd, p):
    """PAINTSTRUCT: the DC, whether the background still needs erasing, and the part to paint, which is now
    validated. The background is erased first (WM_ERASEBKGND) when it was asked for."""
    hdc = HANDLERS["GetDC"][0](emu, hwnd)
    win = windows(emu).get(hwnd)
    w, h = win.client_size if win else SCREEN
    area = list(win.update) if win and win.update else [0, 0, w, h]
    erase = bool(win and win.erase)
    if win:
        win.update, win.erase = None, False
    if erase:
        erase = not send(emu, hwnd, WM_ERASEBKGND, hdc, 0)
    emu.write(p, bytes(PAINTSTRUCT_SIZES[emu.pointer_size]))
    emu.put(PAINTSTRUCT, p, hdc, int(erase), *area)
    return hdc


@api("EndPaint", 2)
def EndPaint(emu, hwnd, p):
    return 1


# ----- input ---------------------------------------------------------------

@api("GetKeyState", 1)
def GetKeyState(emu, key):
    return 0xFF80 if key in emu.state.get("keys_down", ()) else 0
const("GetDoubleClickTime", 0, 500)
const("GetCaretBlinkTime", 0, 530)


@api("SetCursor", 1)
def SetCursor(emu, cursor):
    """The cursor shown now; returns the one shown before."""
    st = _state(emu)
    previous, st["current_cursor"] = st.get("current_cursor", 0), cursor
    return previous


@api("GetCursor", 0)
def GetCursor(emu):
    return _state(emu).get("current_cursor", 0)


@api("GetCursorPos", 1)
def GetCursorPos(emu, p):
    x, y = emu.state.get("cursor", (0, 0))  # set by OrgPlusChartReader's orgharness.ui mouse actions, in screen coordinates
    emu.write(p, struct.pack("<2i", x, y))
    return 1


# ----- resources -----------------------------------------------------------


def _shared_resource(emu, kind: str, inst: int, name) -> int:
    """LoadCursor and LoadIcon hand out one shared handle per resource, as Windows does: loading the same cursor
    twice gives the same handle. A name is a resource id, the address of a string, or the string itself."""
    if isinstance(name, int) and name >= 0x10000:
        name = emu.cstr(name)
    key = (kind, inst, name.upper() if isinstance(name, bytes) else name)
    table = _state(emu).setdefault("shared_resources", {})
    if key not in table:
        table[key] = _handle(emu)
    return table[key]


@api("LoadCursorA", 2)
def LoadCursorA(emu, inst, name):
    return _shared_resource(emu, "cursor", inst, name)


@api("LoadCursorW", 2)
def LoadCursorW(emu, inst, name):
    return _shared_resource(emu, "cursor", inst, name if name < 0x10000 else _wtext(emu, name).encode("cp1252", "replace"))


@api("LoadIconA", 2)
def LoadIconA(emu, inst, name):
    return _shared_resource(emu, "icon", inst, name)


def bitmap_from_dib(emu, dib: bytes) -> int:
    """A bitmap made from a packed DIB (BITMAPINFOHEADER, colours, pixels), as a bitmap resource is: it keeps
    the DIB, so its size, depth and pixels are the resource's."""
    from . import gdi32

    size, width, height, planes, bpp = struct.unpack_from("<IiiHH", dib, 0)
    if size == 12:  # BITMAPCOREHEADER
        width, height, planes, bpp = struct.unpack_from("<HHHH", dib, 4)
    return gdi32._new(emu, gdi32.GdiObject(gdi32.OBJ_BITMAP, {"width": width, "height": abs(height),
                                                              "bpp": bpp, "dib": bytes(dib)}))


def load_bitmap_resource(emu, inst, name) -> int:
    found = winapi_find_resource(emu, 2, winapi_resource_id(emu, name), inst)  # RT_BITMAP
    if found is None:
        emu.last_error = 1814  # ERROR_RESOURCE_NAME_NOT_FOUND
        return 0
    return bitmap_from_dib(emu, emu.read(found[0], found[1]))


def winapi_find_resource(emu, kind, name, module):
    from .winapi import find_resource

    return find_resource(emu, kind, name, module)


def winapi_resource_id(emu, value):
    from .winapi import _resource_id

    return _resource_id(emu, value)


OBM_FIRST = 32734  # the system bitmaps (OBM_*) are loaded with no instance; they have no resource here


@api("LoadBitmapA", 2)
def LoadBitmapA(emu, inst, name):
    if inst == 0:
        return HANDLERS["CreateCompatibleBitmap"][0](emu, 0, 16, 16)
    return load_bitmap_resource(emu, inst, name)


@api("LoadBitmapW", 2)
def LoadBitmapW(emu, inst, name):
    """LoadBitmapA with the name, when it isn't a number, in UTF-16."""
    if inst == 0:
        return HANDLERS["CreateCompatibleBitmap"][0](emu, 0, 16, 16)
    if name >= 0x10000:
        name = emu.alloc_bytes(_wtext(emu, name).encode("cp1252", "replace") + b"\0")
    return load_bitmap_resource(emu, inst, name)


LR_LOADFROMFILE = 0x10


@api("LoadImageA", 6)
def LoadImageA(emu, inst, name, kind, cx, cy, flags):
    if kind == 0:  # IMAGE_BITMAP
        if flags & LR_LOADFROMFILE:
            from . import filesystem

            data = emu.files.get(filesystem.full_path(emu, emu.cstr(name).decode("cp1252")))
            if not data or data[:2] != b"BM":
                return 0
            return bitmap_from_dib(emu, bytes(data[14:]))
        if inst == 0:
            return HANDLERS["CreateCompatibleBitmap"][0](emu, 0, cx or 16, cy or 16)
        return load_bitmap_resource(emu, inst, name)
    return _handle(emu)


FVIRTKEY, FNOINVERT, FSHIFT, FCONTROL, FALT = 0x01, 0x02, 0x04, 0x08, 0x10


def _accelerators(emu) -> Dict[int, bytes]:
    """Accelerator tables by handle, as ACCEL arrays: fVirt (a byte, then a pad byte), key and cmd (words)."""
    return _state(emu).setdefault("accelerators", {})


@api("LoadAcceleratorsA", 2)
def LoadAcceleratorsA(emu, inst, name):
    """The RT_ACCELERATOR resource `name` of the module `inst`: entries of fFlags, wAscii, wId and a pad word, the
    last with 0x80 in its flags. 0, ERROR_RESOURCE_NAME_NOT_FOUND, when the module has none."""
    from .winapi import _resource_id, find_resource

    found = find_resource(emu, 9, _resource_id(emu, name), inst)
    if found is None:
        emu.last_error = 1814
        return 0
    data = emu.read(*found)
    table = b""
    for pos in range(0, len(data) - 7, 8):
        flags, key, cmd = struct.unpack_from("<3H", data, pos)
        table += struct.pack("<BxHH", flags & 0x7F, key, cmd)
        if flags & 0x80:
            break
    h = _handle(emu)
    _accelerators(emu)[h] = table
    return h


@api("LoadAcceleratorsW", 2)
def LoadAcceleratorsW(emu, inst, name):
    return LoadAcceleratorsA(emu, inst, name if name < 0x10000 else _ansi(emu, name))


@api("CreateAcceleratorTableA", 2)
def CreateAcceleratorTableA(emu, p, count):
    if count <= 0:
        emu.last_error = 87
        return 0
    h = _handle(emu)
    _accelerators(emu)[h] = emu.read(p, 6 * count)
    return h


HANDLERS["CreateAcceleratorTableW"] = (CreateAcceleratorTableA, 2)


@api("TranslateAcceleratorA", 3)
def TranslateAcceleratorA(emu, hwnd, table, p):
    """A key message that matches an entry of the table becomes WM_COMMAND (1 in the high word) to the window, or
    WM_SYSCOMMAND for a system-menu command, as Windows does: a virtual-key entry needs the key down with exactly
    its Shift, Ctrl and Alt; a character entry the character (with Alt, a WM_SYSCHAR). The window's menu is told
    first (WM_INITMENU, and WM_INITMENUPOPUP for the popup holding the item), and a greyed or disabled item, a
    disabled window or a mouse capture sends nothing. TRUE when an entry matched."""
    _, msg, wparam, lparam = emu.unpack(MSG, p)[:4]
    if msg not in (WM_KEYDOWN, WM_SYSKEYDOWN, WM_CHAR, WM_SYSCHAR) or hwnd not in windows(emu):
        return 0
    entries = _accelerators(emu).get(table)
    if entries is None:
        emu.last_error = 1401  # ERROR_INVALID_ACCEL_HANDLE
        return 0
    for pos in range(0, len(entries) - 5, 6):
        fvirt, key, cmd = struct.unpack_from("<BxHH", entries, pos)
        if (wparam & 0xFFFF) != key:
            continue
        if msg in (WM_CHAR, WM_SYSCHAR):
            if fvirt & FVIRTKEY or (fvirt & FALT) != (FALT if lparam & 0x20000000 else 0):
                continue
        else:
            if not fvirt & FVIRTKEY:
                if not (fvirt & FALT and lparam & 0x20000000 and not lparam & 0x01000000):
                    continue
            else:
                mask = ((FSHIFT if GetKeyState(emu, VK_SHIFT) & 0x8000 else 0)
                        | (FCONTROL if GetKeyState(emu, VK_CONTROL) & 0x8000 else 0)
                        | (FALT if GetKeyState(emu, VK_MENU) & 0x8000 else 0))
                if mask != fvirt & (FSHIFT | FCONTROL | FALT):
                    continue
        _accelerator_command(emu, hwnd, cmd)
        return 1
    return 0


HANDLERS["TranslateAcceleratorW"] = (TranslateAcceleratorA, 3)


def _menu_path(emu, menu: int, cmd: int):
    """[(popup, its position in its parent menu)...] from the menu bar down to the popup that holds the command,
    [] when the menu itself holds it, None when nothing does."""
    for i, it in enumerate(menus(emu).get(menu, [])):
        if it["sub"]:
            below = _menu_path(emu, it["sub"], cmd)
            if below is not None:
                return [(it["sub"], i)] + below
        elif it["id"] == cmd:
            return []
    return None


WM_NCLBUTTONDOWN, HTMENU, SC_MOUSEMENU = 0x00A1, 5, 0xF090


def choose_from_menu(emu, hwnd: int, cmd: int) -> None:
    """For a driver: the user clicks a top-level window's menu bar and then the item with command `cmd`. The click
    goes through the window thread's queue as WM_NCLBUTTONDOWN on HTMENU; DefWindowProc turns it into WM_SYSCOMMAND
    SC_MOUSEMENU (Wine's NC_HandleNCLButtonDown), whose menu loop runs in that thread (_track_menu_bar), so a window
    procedure that waits there waits in its own thread. Whether the item was chosen is kept in the process's
    user32 state as "menu_bar_chosen"."""
    st = _state(emu)
    st["menu_bar_choice"] = cmd
    st.pop("menu_bar_chosen", None)
    PostMessageA(emu, hwnd, WM_NCLBUTTONDOWN, HTMENU, 0)


def _track_menu_bar(emu, hwnd: int, cmd: int) -> bool:
    """The menu loop for a choice from the menu bar. As Wine's menu loop (MENU_TrackMenu) does, the window is sent
    WM_ENTERMENULOOP and WM_INITMENU, then for each popup opened on the way WM_MENUSELECT and WM_INITMENUPOPUP,
    WM_MENUSELECT for the item, and on leaving WM_MENUSELECT with 0xFFFF (closed) and WM_EXITMENULOOP; the item's
    WM_COMMAND is posted (MENU_ExecFocusedItem). A disabled window, an item the menu doesn't hold, or a greyed or
    disabled one (as the program left it after WM_INITMENUPOPUP) gives no command, and the result is False."""
    WM_INITMENU, WM_INITMENUPOPUP, WM_MENUSELECT, WM_ENTERMENULOOP, WM_EXITMENULOOP = 0x116, 0x117, 0x11F, 0x211, 0x212
    win = windows(emu).get(hwnd)
    if win is None or not win.enabled or not win.menu:
        return False
    menu = win.menu
    path = _menu_path(emu, menu, cmd)
    if path is None:
        return False
    send(emu, hwnd, WM_ENTERMENULOOP, 0, 0)
    send(emu, hwnd, WM_INITMENU, menu, 0)
    parent = menu
    for popup, position in path:
        send(emu, hwnd, WM_MENUSELECT, (MF_POPUP << 16) | position, parent)
        send(emu, hwnd, WM_INITMENUPOPUP, popup, position)
        parent = popup
    state = GetMenuState(emu, parent, cmd, 0) if hwnd in windows(emu) else 0xFFFFFFFF
    chosen = state != 0xFFFFFFFF and not state & (MF_GRAYED | MF_DISABLED)
    if chosen:
        send(emu, hwnd, WM_MENUSELECT, cmd & 0xFFFF, parent)
    if hwnd in windows(emu):
        send(emu, hwnd, WM_MENUSELECT, 0xFFFF << 16, 0)
        send(emu, hwnd, WM_EXITMENULOOP, 0, 0)
    if chosen and hwnd in windows(emu):
        PostMessageA(emu, hwnd, WM_COMMAND, cmd & 0xFFFF, 0)
    return chosen


def _accelerator_command(emu, hwnd: int, cmd: int) -> None:
    win = windows(emu)[hwnd]
    blocked = bool(_state(emu).get("capture")) or not win.enabled
    system = emu.state.get("system_menus", {}).get(hwnd)
    for menu, is_system in ((system, True), (0 if win.style & WS_CHILD else win.menu, False)):
        if not menu or not _find(emu, menu, cmd, 0):
            continue
        if blocked:
            return
        send(emu, hwnd, 0x0116, menu, 0)  # WM_INITMENU
        holder = _popup_holding(emu, menu, cmd)
        if holder is not None:
            send(emu, hwnd, 0x0117, holder[0], (int(is_system) << 16) | holder[1])  # WM_INITMENUPOPUP
        if hwnd not in windows(emu):
            return
        state = GetMenuState(emu, menu, cmd, 0)
        if state != 0xFFFFFFFF and state & (MF_GRAYED | MF_DISABLED):
            return
        if is_system:
            send(emu, hwnd, 0x0112, cmd, 0x00010000)  # WM_SYSCOMMAND
        else:
            send(emu, hwnd, WM_COMMAND, 0x10000 | cmd, 0)
        return
    send(emu, hwnd, WM_COMMAND, 0x10000 | cmd, 0)


def _popup_holding(emu, menu: int, cmd: int):
    """(the popup, its position in its parent) of the submenu that holds the command, or None when it is in the
    menu itself."""
    for i, it in enumerate(menus(emu).get(menu, [])):
        if it["sub"]:
            if any(not c["sub"] and c["id"] == cmd for c in menus(emu).get(it["sub"], [])):
                return it["sub"], i
            deeper = _popup_holding(emu, it["sub"], cmd)
            if deeper is not None:
                return deeper
    return None


# ----- menus ---------------------------------------------------------------
# Menus are loaded from the program's menu resources and kept as Python lists
# of items: {"id", "text", "state", "sub"}. The program enables, greys and
# checks items as Windows would let it, so a driver can tell which commands
# a user could choose (see OrgPlusChartReader's orgharness.ui).

MF_GRAYED, MF_DISABLED, MF_CHECKED, MF_POPUP, MF_END = 0x1, 0x2, 0x8, 0x10, 0x80
MF_BYPOSITION, MF_SEPARATOR = 0x400, 0x800


def menus(emu) -> Dict[int, list]:
    return emu.state.setdefault("menus", {})


def _new_menu(emu, items) -> int:
    h = _handle(emu)
    menus(emu)[h] = items
    return h


def _parse_menu(emu, data: bytes, pos: int):
    items = []
    while pos < len(data):
        (flags,) = struct.unpack_from("<H", data, pos)
        pos += 2
        ident = 0
        if not flags & MF_POPUP:
            (ident,) = struct.unpack_from("<H", data, pos)
            pos += 2
        end = pos
        while data[end:end + 2] != b"\0\0":
            end += 2
        text = data[pos:end].decode("utf-16-le").encode("cp1252", "replace")
        pos = end + 2
        item = {"id": ident, "text": text, "state": flags & (MF_GRAYED | MF_DISABLED | MF_CHECKED), "sub": 0}
        if flags & MF_POPUP:
            sub, pos = _parse_menu(emu, data, pos)
            item["sub"] = _new_menu(emu, sub)
        if not text and not ident and not flags & MF_POPUP:
            item["state"] |= MF_SEPARATOR
        items.append(item)
        if flags & MF_END:
            break
    return items, pos


def _parse_menuex(emu, data: bytes, pos: int):
    """Items of an extended menu template (MENUEX_TEMPLATE_ITEM), each starting on a DWORD boundary."""
    items = []
    while pos + 14 <= len(data):
        kind, state, ident, flags = struct.unpack_from("<3IH", data, pos)
        pos += 14
        end = pos
        while data[end:end + 2] != b"\0\0":
            end += 2
        text = data[pos:end].decode("utf-16-le").encode("cp1252", "replace")
        pos = (end + 2 + 3) & ~3
        item = {"id": ident, "text": text, "state": state & (MF_GRAYED | MF_DISABLED | MF_CHECKED) | kind & MF_SEPARATOR,
                "sub": 0}
        if flags & 0x01:  # a popup: its help id, then its items
            sub, pos = _parse_menuex(emu, data, pos + 4)
            item["sub"] = _new_menu(emu, sub)
        items.append(item)
        if flags & MF_END:
            break
    return items, pos


def menu_from_template(emu, data: bytes) -> int:
    """A menu made from a menu template, standard (MENUITEMTEMPLATEHEADER) or extended (version 1)."""
    version, offset = struct.unpack_from("<HH", data, 0)
    items, _ = _parse_menuex(emu, data, 4 + offset) if version == 1 else _parse_menu(emu, data, 4 + offset)
    return _new_menu(emu, items)


# A window's system menu: the standard commands, made the first time it is asked for.
SYSTEM_COMMANDS = ((0xF120, b"&Restore"), (0xF010, b"&Move"), (0xF000, b"&Size"), (0xF020, b"Mi&nimize"),
                   (0xF030, b"Ma&ximize"), (0, b""), (0xF060, b"&Close"))


@api("GetSystemMenu", 2)
def GetSystemMenu(emu, hwnd, revert):
    system = emu.state.setdefault("system_menus", {})
    if revert or hwnd not in system:
        items = [{"id": i, "text": text, "state": 0 if i else MF_SEPARATOR, "sub": 0} for i, text in SYSTEM_COMMANDS]
        system[hwnd] = _new_menu(emu, items)
    return 0 if revert else system[hwnd]


@api("LoadMenuA", 2)
def LoadMenuA(emu, inst, name):
    """The menu resource `name` of the module `inst` (the program when 0). 0, ERROR_RESOURCE_NAME_NOT_FOUND, when
    the module has none."""
    from .winapi import _resource_id, find_resource

    found = find_resource(emu, 4, _resource_id(emu, name), inst)  # RT_MENU
    if found is None:
        emu.last_error = 1814
        return 0
    return menu_from_template(emu, emu.read(*found))


@api("LoadMenuW", 2)
def LoadMenuW(emu, inst, name):
    return LoadMenuA(emu, inst, name if name < 0x10000 else _ansi(emu, name))


@api("LoadMenuIndirectA", 1)
def LoadMenuIndirectA(emu, p):
    for size in (0x4000, 0x1000, 0x100):  # as much of the template as is mapped
        try:
            return menu_from_template(emu, emu.read(p, size))
        except Exception:
            continue
    return 0


HANDLERS["LoadMenuIndirectW"] = (LoadMenuIndirectA, 1)


def _find(emu, menu, item, flags):
    """(list, index) of an item, by position or by command id (searching submenus)."""
    items = menus(emu).get(menu)
    if items is None:
        return None
    if flags & MF_BYPOSITION:
        return (items, item) if 0 <= item < len(items) else None
    for i, it in enumerate(items):
        if not it["sub"] and it["id"] == item:
            return items, i
    for it in items:
        if it["sub"]:
            found = _find(emu, it["sub"], item, 0)
            if found:
                return found
    return None


def find_command(emu, menu, ident):
    """The item for a command id, and the path of popup indexes leading to it."""
    for i, it in enumerate(menus(emu).get(menu, [])):
        if it["sub"]:
            found = find_command(emu, it["sub"], ident)
            if found:
                return found[0], [(menu, i)] + found[1]
        elif it["id"] == ident:
            return it, [(menu, i)]
    return None


@api("GetSubMenu", 2)
def GetSubMenu(emu, menu, pos):
    items = menus(emu).get(menu, [])
    return items[pos]["sub"] if 0 <= _signed(pos) < len(items) else 0


@api("GetMenu", 1)
def GetMenu(emu, hwnd):
    win = windows(emu).get(hwnd)
    return win.menu if win and not win.style & WS_CHILD else 0


@api("GetMenuItemCount", 1)
def GetMenuItemCount(emu, menu):
    items = menus(emu).get(menu)
    return len(items) if items is not None else 0xFFFFFFFF


@api("GetMenuItemID", 2)
def GetMenuItemID(emu, menu, pos):
    items = menus(emu).get(menu, [])
    if not 0 <= _signed(pos) < len(items) or items[pos]["sub"]:
        return 0xFFFFFFFF
    return items[pos]["id"]


@api("GetMenuState", 3)
def GetMenuState(emu, menu, item, flags):
    found = _find(emu, menu, item, flags)
    if not found:
        return 0xFFFFFFFF
    it = found[0][found[1]]
    state = it["state"]
    if it["sub"]:
        state |= MF_POPUP | (len(menus(emu).get(it["sub"], [])) << 8)
    return state


@api("GetMenuStringA", 5)
def GetMenuStringA(emu, menu, item, buf, size, flags):
    found = _find(emu, menu, item, flags)
    text = found[0][found[1]]["text"] if found else b""
    if size:
        text = text[: size - 1]
        emu.write(buf, text + b"\0")
    return len(text)


@api("EnableMenuItem", 3)
def EnableMenuItem(emu, menu, item, flags):
    found = _find(emu, menu, item, flags)
    if not found:
        return 0xFFFFFFFF
    it = found[0][found[1]]
    old = it["state"] & (MF_GRAYED | MF_DISABLED)
    it["state"] = (it["state"] & ~(MF_GRAYED | MF_DISABLED)) | (flags & (MF_GRAYED | MF_DISABLED))
    return old


@api("CheckMenuItem", 3)
def CheckMenuItem(emu, menu, item, flags):
    found = _find(emu, menu, item, flags)
    if not found:
        return 0xFFFFFFFF
    it = found[0][found[1]]
    old = it["state"] & MF_CHECKED
    it["state"] = (it["state"] & ~MF_CHECKED) | (flags & MF_CHECKED)
    return old


def _new_item(emu, flags, ident, item):
    text = b""
    if not flags & (MF_SEPARATOR | 0x4 | 0x100):  # not a separator, bitmap or owner-drawn item
        text = emu.cstr(item) if item else b""
    sub = ident if flags & MF_POPUP else 0
    return {"id": 0 if sub else ident & 0xFFFF, "text": text,
            "state": flags & (MF_GRAYED | MF_DISABLED | MF_CHECKED | MF_SEPARATOR), "sub": sub}


@api("AppendMenuA", 4)
def AppendMenuA(emu, menu, flags, ident, item):
    items = menus(emu).get(menu)
    if items is None:
        return 0
    items.append(_new_item(emu, flags, ident, item))
    return 1


@api("ModifyMenuA", 5)
def ModifyMenuA(emu, menu, item, flags, ident, new):
    found = _find(emu, menu, item, flags)
    if not found:
        return 0
    item = _new_item(emu, flags & ~MF_BYPOSITION, ident, new)
    if not item["text"]:
        item["text"] = found[0][found[1]]["text"]  # a bitmap item: keep the resource's text as its name
    found[0][found[1]] = item
    return 1


def _remove(emu, menu, item, flags):
    found = _find(emu, menu, item, flags)
    if not found:
        return 0
    del found[0][found[1]]
    return 1


HANDLERS["DeleteMenu"] = (_remove, 3)
HANDLERS["RemoveMenu"] = (_remove, 3)
const("DestroyMenu", 1, 1)
const("GetMenuCheckMarkDimensions", 0, 0x000D000D)
@api("CreatePopupMenu", 0)
def CreatePopupMenu(emu):
    return _new_menu(emu, [])


@api("CreateMenu", 0)
def CreateMenu(emu):
    return _new_menu(emu, [])


TPM_RETURNCMD = 0x100
VK_RETURN, VK_HOME, VK_UP, VK_DOWN = 0x0D, 0x24, 0x26, 0x28


@api("TrackPopupMenu", 7)
def TrackPopupMenu(emu, menu, flags, x, y, reserved, hwnd, p_rect):
    """The user picks from a popup menu: emu.state["popup_menu_choice"], a callable given the menu's items
    ({"id", "text", "state", "sub"} each, with "sub" a menu handle) that returns the command ID chosen, or None
    to close the menu. With no choice the menu is closed. The menu is recorded in events. The command goes to
    `hwnd` as WM_COMMAND before TrackPopupMenu returns, or is returned with TPM_RETURNCMD."""
    items = menus(emu).get(menu, [])
    emu.events.append(("TrackPopupMenu", [(i["id"], i["text"]) for i in items], flags))
    choose = emu.state.get("popup_menu_choice")
    ident = choose(items) if choose else None
    if not ident:
        return 0
    if flags & TPM_RETURNCMD:
        return ident
    send(emu, hwnd, 0x0111, ident, 0)
    return 1


# ----- dialogs -------------------------------------------------------------
# Modal dialogs are answered with Cancel and recorded. Modeless ones get an
# empty window; their controls are made on demand by GetDlgItem.


@api("DialogBoxParamA", 5)
def DialogBoxParamA(emu, inst, template, parent, proc, param):
    name = emu.cstr(template).decode("cp1252") if template >= 0x10000 else f"#{template}"
    emu.events.append(("DialogBox", name))
    script = emu.state.get("dialog_scripts", {}).get(name.upper())
    if script is None and not getattr(emu, "run_modal_dialogs", False):
        return 2  # IDCANCEL, without running it
    from . import dialogs

    tmpl = dialogs.template(emu, name if template >= 0x10000 else template, inst)
    if tmpl is None:
        return 0xFFFFFFFF
    if script is None:
        return modal_dialog(emu, inst, tmpl, parent, proc, param)
    return dialogs.run_modal(emu, name, tmpl, parent, proc, param, script)


@api("DialogBoxIndirectParamA", 5)
def DialogBoxIndirectParamA(emu, inst, template, parent, proc, param):
    from . import dialogs

    tmpl = dialogs.template_at(emu, template)
    emu.events.append(("DialogBox", tmpl.title))
    if not getattr(emu, "run_modal_dialogs", False):
        return 2
    return modal_dialog(emu, inst, tmpl, parent, proc, param)


HANDLERS["DialogBoxIndirectParamW"] = HANDLERS["DialogBoxIndirectParamA"]
WM_ENTERIDLE, MSGF_DIALOGBOX = 0x0121, 0


def modal_dialog(emu, inst, tmpl, parent, proc, param) -> int:
    """A modal dialog as Windows runs one: the owner (the top-level window of `parent`) is disabled, the dialog is
    built, and the dialog manager's own message loop runs it, through IsDialogMessage, until EndDialog. The dialog
    is shown when the queue first empties, if it is not shown already; while it waits the owner gets WM_ENTERIDLE.
    When nothing more will happen the run is idle, waiting for the user, as GetMessage is."""
    owner = root_window(emu, parent) if parent in windows(emu) else 0
    owner_was_enabled = bool(owner) and windows(emu)[owner].enabled
    if owner_was_enabled:
        EnableWindow(emu, owner, 0)
    hwnd = _create_dialog(emu, inst, tmpl, parent, proc, param)
    win = windows(emu).get(hwnd)
    if win is None:
        return 0xFFFFFFFF
    win.modal = {"ended": False, "result": 0, "owner": owner if owner_was_enabled else 0}
    p = emu.alloc(emu.arch.layout(MSG).size)
    try:
        while hwnd in windows(emu) and not win.modal["ended"]:
            if not _take_message(emu, p):
                if not win.visible:
                    show_window(emu, hwnd, SW_SHOWNORMAL)
                    continue
                if owner in windows(emu) and not win.style & 0x100:  # unless DS_NOIDLEMSG
                    send(emu, owner, WM_ENTERIDLE, MSGF_DIALOGBOX, hwnd)
                if not _input_ready(emu):
                    wait_for_user(emu)
                continue
            _, msg, code = emu.unpack(MSG, p)[:3]
            if msg == WM_QUIT:
                PostQuitMessage(emu, code)
                break
            if not IsDialogMessageA(emu, hwnd, p):
                TranslateMessage(emu, p)
                DispatchMessageA(emu, p)
    finally:
        if win.modal["owner"] in windows(emu) and not windows(emu)[win.modal["owner"]].enabled:
            EnableWindow(emu, win.modal["owner"], 1)
    result = win.modal["result"]
    if hwnd in windows(emu):
        destroy_window(emu, hwnd)
    return result


def deliver_waiting(emu) -> bool:
    """What a modal loop's first message retrievals do before it waits for the user: the messages other threads
    have sent, and the messages already posted to the running thread's queue, are delivered in turn until none is
    left. GetMessage takes sent messages first, then posted messages, then input (GetMessage's remarks), so input
    stays in the queue. A WM_QUIT stops it and stays in the queue: Wine's DIALOG_DoDialogBox posts it again and ends
    the dialog. Returns False when it stopped at a WM_QUIT."""
    p = emu.alloc(emu.arch.layout(MSG).size)
    while True:
        deliver_sent(emu)
        queue = _state(emu)["queue"]
        index = next((i for i, e in enumerate(queue) if _mine(emu, e) and _entry_bit(e[1]) == QS_POSTMESSAGE), None)
        if index is None:
            return True
        if queue[index][1] == WM_QUIT:
            return False
        target, msg, wparam, lparam = queue.pop(index)[:4]
        _put_message(emu, p, target, msg, wparam, lparam)
        DispatchMessageA(emu, p)


@api("CreateDialogParamA", 5)
def CreateDialogParamA(emu, inst, template, parent, proc, param):
    """A modeless dialog from a module's resources, built as CreateDialogIndirectParamA builds one."""
    from . import dialogs

    name = emu.cstr(template).decode("cp1252") if template >= 0x10000 else f"#{template}"
    emu.events.append(("CreateDialog", name))
    tmpl = dialogs.template(emu, name if template >= 0x10000 else template, inst)
    if tmpl is None:
        return 0
    return _create_dialog(emu, inst, tmpl, parent, proc, param)


@api("EndDialog", 2)
def EndDialog(emu, hwnd, result):
    from . import dialogs

    dialogs.end_dialog(emu, hwnd, result)
    emu.state.setdefault("ended_dialogs", set()).add(hwnd)
    win = windows(emu).get(hwnd)
    if win is not None:
        win.dlg_ended = True  # Wine's DF_END: DM_GETDEFID answers 0 from now on
    modal = getattr(win, "modal", None) if win else None
    if modal is not None:
        # As Windows ends one: the owner is enabled, whoever disabled it; the focus moves to the dialog itself; the
        # dialog is hidden (SetWindowPos, not ShowWindow) and the owner activated. The loop then destroys it.
        modal["ended"], modal["result"] = True, result
        # A dialog's owner is the top-level window of the parent it was given (Windows makes a child given as a
        # popup's owner give way to its top-level window), which is the window its loop disabled
        owner = root_window(emu, win.parent) if not win.style & WS_CHILD else 0
        if owner in windows(emu):
            EnableWindow(emu, owner, 1)
            modal["owner"] = 0
        if _is_within(emu, _state(emu)["focus"], hwnd):
            set_focus(emu, hwnd)
        set_window_pos(emu, hwnd, 0, 0, 0, 0, 0, SWP_NOMOVE | SWP_NOSIZE | SWP_NOZORDER | SWP_NOACTIVATE
                       | SWP_HIDEWINDOW)
        if _state(emu)["active"] == hwnd:
            activate(emu, owner if owner in windows(emu) else _next_to_activate(emu, hwnd))
    return 1


@api("GetDlgItem", 2)
def GetDlgItem(emu, hwnd, item):
    """The child of hwnd whose control ID is item, or 0 (ERROR_CONTROL_ID_NOT_FOUND)."""
    ws = windows(emu)
    parent = ws.get(hwnd)
    if parent is None:
        emu.last_error = 1400  # ERROR_INVALID_WINDOW_HANDLE
        return 0
    for child in parent.children:
        if ws[child].menu == (item & 0xFFFF if item & 0xFFFF0000 == 0 else item):
            return child
    emu.last_error = 1421
    return 0


@api("GetDlgCtrlID", 1)
def GetDlgCtrlID(emu, hwnd):
    win = windows(emu).get(hwnd)
    return win.menu if win else 0


@api("SetDlgItemTextA", 3)
def SetDlgItemTextA(emu, hwnd, item, text):
    return SetWindowTextA(emu, GetDlgItem(emu, hwnd, item), text)


@api("GetDlgItemTextA", 4)
def GetDlgItemTextA(emu, hwnd, item, buf, size):
    return GetWindowTextA(emu, GetDlgItem(emu, hwnd, item), buf, size)


@api("SetDlgItemTextW", 3)
def SetDlgItemTextW(emu, hwnd, item, text):
    return SetWindowTextW(emu, GetDlgItem(emu, hwnd, item), text)


@api("GetDlgItemTextW", 4)
def GetDlgItemTextW(emu, hwnd, item, buf, size):
    return GetWindowTextW(emu, GetDlgItem(emu, hwnd, item), buf, size)


@api("SetDlgItemInt", 4)
def SetDlgItemInt(emu, hwnd, item, value, signed):
    """The number as decimal text (with a minus sign if signed and negative), set by sending the control
    WM_SETTEXT, as SetDlgItemInt's documentation says."""
    text = str(_signed(value) if signed else value).encode()
    return SetWindowTextA(emu, GetDlgItem(emu, hwnd, item), emu.alloc_bytes(text + b"\0"))


@api("GetDlgItemInt", 4)
def GetDlgItemInt(emu, hwnd, item, p_ok, signed):
    """The control's text, read by sending it WM_GETTEXT, translated as GetDlgItemInt's documentation says:
    leading spaces skipped, a minus sign only if signed, then decimal digits up to the first character that isn't
    one. No digits, or a value above INT_MAX (signed) or UINT_MAX (unsigned), fails and gives 0."""
    ctl = GetDlgItem(emu, hwnd, item)
    buf = emu.alloc_bytes(b"\0" * 256)
    text = emu.read(buf, GetWindowTextA(emu, ctl, buf, 256)) if ctl else b""
    text = text.lstrip(b" ")
    negative = signed and text[:1] == b"-"
    digits = re.match(rb"\d*", text[1:] if negative else text).group()
    value = int(digits) if digits else None
    if value is not None and value > (0x80000000 if negative else 0x7FFFFFFF if signed else 0xFFFFFFFF):
        value = None
    if p_ok:
        emu.put_u32(p_ok, 0 if value is None else 1)
    return 0 if value is None else (-value if negative else value) & 0xFFFFFFFF


def _button_state(emu, hwnd, item):
    win = windows(emu).get(GetDlgItem(emu, hwnd, item))
    return win.__dict__.setdefault("control", {"check": 0, "items": [], "cursel": -1}) if win else {"check": 0}


@api("CheckDlgButton", 3)
def CheckDlgButton(emu, hwnd, item, check):
    _button_state(emu, hwnd, item)["check"] = check
    return 1


@api("CheckRadioButton", 4)
def CheckRadioButton(emu, hwnd, first, last, chosen):
    for item in range(first, last + 1):
        _button_state(emu, hwnd, item)["check"] = 1 if item == chosen else 0
    return 1


@api("IsDlgButtonChecked", 2)
def IsDlgButtonChecked(emu, hwnd, item):
    return _button_state(emu, hwnd, item)["check"]


# ----- scroll bars ---------------------------------------------------------

# Each window keeps the state of its scroll bars (SB_HORZ 0, SB_VERT 1, or SB_CTL 2 for a scroll bar control):
# [min, max, page, pos], 0 to 100 with no page at first, as Windows starts a standard scroll bar. The position stays
# within min to max - (page - 1). A window's own scroll bar shows while it has something to scroll: setting a range
# with nothing to scroll hides it (unless SIF_DISABLENOSCROLL), and one that has shows it. Windows keeps that in the
# window's WS_HSCROLL and WS_VSCROLL styles and recalculates the frame, so the client area grows or shrinks.
SIF_RANGE, SIF_PAGE, SIF_POS, SIF_DISABLENOSCROLL, SIF_TRACKPOS = 0x1, 0x2, 0x4, 0x8, 0x10
SB_HORZ, SB_VERT, SB_CTL, SB_BOTH = 0, 1, 2, 3


def _show_scroll_bars(emu, hwnd: int, bar: int, show: bool) -> None:
    win = windows(emu).get(hwnd)
    if win is None or bar == SB_CTL:
        return
    bits = {SB_HORZ: WS_HSCROLL, SB_VERT: WS_VSCROLL, SB_BOTH: WS_HSCROLL | WS_VSCROLL}.get(bar, 0)
    style = win.style | bits if show else win.style & ~bits
    if style != win.style:
        win.style = style
        set_window_pos(emu, hwnd, 0, 0, 0, 0, 0,
                       SWP_NOSIZE | SWP_NOMOVE | SWP_NOZORDER | SWP_NOACTIVATE | SWP_FRAMECHANGED)


def _scrolls(sb: list) -> bool:
    lo, hi, page, _ = sb
    return hi - lo >= page if page else hi > lo


@api("ShowScrollBar", 3)
def ShowScrollBar(emu, hwnd, bar, show):
    _show_scroll_bars(emu, hwnd, bar, bool(show))
    return 1


def _scroll_bar(emu, hwnd: int, bar: int) -> list:
    win = windows(emu).get(hwnd)
    bars = win.__dict__.setdefault("scroll_bars", {}) if win else {}
    return bars.setdefault(bar, [0, 100, 0, 0])


def _clamp_scroll(sb: list) -> None:
    lo, hi, page, _ = sb
    sb[2] = max(0, min(page, hi - lo + 1))
    sb[3] = max(lo, min(sb[3], hi - max(sb[2] - 1, 0)))


@api("SetScrollPos", 4)
def SetScrollPos(emu, hwnd, bar, pos, redraw):
    """Moves the thumb and returns where it was."""
    sb = _scroll_bar(emu, hwnd, bar)
    old, sb[3] = sb[3], _signed(pos)
    _clamp_scroll(sb)
    return old & 0xFFFFFFFF


@api("GetScrollPos", 2)
def GetScrollPos(emu, hwnd, bar):
    return _scroll_bar(emu, hwnd, bar)[3] & 0xFFFFFFFF


@api("SetScrollRange", 5)
def SetScrollRange(emu, hwnd, bar, lo, hi, redraw):
    sb = _scroll_bar(emu, hwnd, bar)
    sb[0], sb[1] = _signed(lo), _signed(hi)
    _clamp_scroll(sb)
    _show_scroll_bars(emu, hwnd, bar, _scrolls(sb))
    return 1


@api("GetScrollRange", 4)
def GetScrollRange(emu, hwnd, bar, p_min, p_max):
    sb = _scroll_bar(emu, hwnd, bar)
    emu.put_u32(p_min, sb[0] & 0xFFFFFFFF)
    emu.put_u32(p_max, sb[1] & 0xFFFFFFFF)
    return 1


@api("SetScrollInfo", 4)
def SetScrollInfo(emu, hwnd, bar, p, redraw):
    """SCROLLINFO: cbSize, fMask, nMin, nMax, nPage, nPos, nTrackPos. Returns the new position."""
    mask, lo, hi, page, pos = struct.unpack("<IiiIi", bytes(emu.read(p + 4, 20)))
    sb = _scroll_bar(emu, hwnd, bar)
    if mask & SIF_RANGE:
        sb[0], sb[1] = lo, hi
    if mask & SIF_PAGE:
        sb[2] = page
    if mask & SIF_POS:
        sb[3] = pos
    _clamp_scroll(sb)
    if mask & (SIF_RANGE | SIF_PAGE) and not mask & SIF_DISABLENOSCROLL:
        _show_scroll_bars(emu, hwnd, bar, _scrolls(sb))
    return sb[3] & 0xFFFFFFFF


@api("GetScrollInfo", 3)
def GetScrollInfo(emu, hwnd, bar, p):
    mask = emu.u32(p + 4)
    lo, hi, page, pos = _scroll_bar(emu, hwnd, bar)
    if mask & SIF_RANGE:
        emu.write(p + 8, struct.pack("<ii", lo, hi))
    if mask & SIF_PAGE:
        emu.put_u32(p + 16, page)
    if mask & SIF_POS:
        emu.write(p + 20, struct.pack("<i", pos))
    if mask & SIF_TRACKPOS:
        emu.write(p + 24, struct.pack("<i", pos))
    return 1


# ----- clipboard -----------------------------------------------------------

# The clipboard: emu.state["clipboard"] maps a format to its data (bytes). A driver
# puts data there (ui.UI.set_clipboard), and the program reads it with GetClipboardData
# as a fresh global block; what the program puts there is kept too. The formats that are
# GDI objects (CF_BITMAP, CF_PALETTE, CF_ENHMETAFILE) hold the object's handle (an int)
# instead, made with gdi32.device_bitmap or gdi32.new_palette. Nothing is converted from
# one format to another: a program finds only the formats put there. A format a data object
# offers (OleSetClipboard) is held as Delayed until a program asks for it, as Windows'
# delayed rendering does.
CF_BITMAP, CF_DIB, CF_PALETTE, CF_ENHMETAFILE = 2, 8, 9, 14
HANDLE_FORMATS = (CF_BITMAP, CF_PALETTE, CF_ENHMETAFILE)


class Delayed:
    """A format the clipboard's data object offers, in the storage medium it named (a TYMED_ value), to be rendered
    by the object's GetData when a program asks for it."""

    def __init__(self, tymed: int) -> None:
        self.tymed = tymed


WM_CLIPBOARDUPDATE = 0x031D


def _clipboard(emu) -> dict:
    return emu.state.setdefault("clipboard", {})


def clipboard_data(emu, fmt: int):
    """A format's data on the clipboard: its bytes, a GDI object's handle, or None. A delayed format is rendered by
    the data object that offered it, once, and the clipboard keeps the result."""
    data = _clipboard(emu).get(fmt)
    if isinstance(data, Delayed):
        from . import ole32

        data = ole32.render_clipboard_format(emu, fmt, data.tymed)
        if data is None:
            _clipboard(emu).pop(fmt, None)
        else:
            _clipboard(emu)[fmt] = data
    return data


@api("OpenClipboard", 1)
def OpenClipboard(emu, hwnd):
    """The clipboard is open, for `hwnd` (which may be NULL), until CloseClipboard."""
    emu.state["clipboard_open"] = hwnd
    return 1


@api("CloseClipboard", 0)
def CloseClipboard(emu):
    """If the clipboard's contents changed while it was open, each window on the listener list gets a
    WM_CLIPBOARDUPDATE in its queue."""
    emu.state.pop("clipboard_open", None)
    if emu.state.pop("clipboard_changed", None):
        for hwnd in emu.state.get("clipboard_listeners", ()):
            if hwnd in _state(emu)["windows"]:
                HANDLERS["PostMessageA"][0](emu, hwnd, WM_CLIPBOARDUPDATE, 0, 0)
    return 1


@api("AddClipboardFormatListener", 1)
def AddClipboardFormatListener(emu, hwnd):
    """Puts the window on the clipboard's listener list (Windows Vista). It can be there only once."""
    listeners = emu.state.setdefault("clipboard_listeners", [])
    if hwnd not in _state(emu)["windows"]:
        emu.last_error = 1400  # ERROR_INVALID_WINDOW_HANDLE
        return 0
    if hwnd in listeners:
        emu.last_error = 87  # ERROR_INVALID_PARAMETER
        return 0
    listeners.append(hwnd)
    return 1


@api("RemoveClipboardFormatListener", 1)
def RemoveClipboardFormatListener(emu, hwnd):
    listeners = emu.state.setdefault("clipboard_listeners", [])
    if hwnd not in listeners:
        emu.last_error = 87  # ERROR_INVALID_PARAMETER
        return 0
    listeners.remove(hwnd)
    return 1


@api("GetOpenClipboardWindow", 0)
def GetOpenClipboardWindow(emu):
    """The window that has the clipboard open, or NULL when it isn't open or was opened with no window (Microsoft's
    GetOpenClipboardWindow). The CD's OLE32 (Windows 95's) asks before it opens the clipboard itself."""
    return emu.state.get("clipboard_open", 0)


@api("EmptyClipboard", 0)
def EmptyClipboard(emu):
    """Empties the clipboard; a data object put there with OleSetClipboard no longer owns it."""
    _clipboard(emu).clear()
    emu.state["clipboard_changed"] = True
    if obj := emu.state.pop("ole_clipboard", None):
        from .mapi import call_method

        call_method(emu, obj, "IUnknown", "Release")
    return 1


@api("IsClipboardFormatAvailable", 1)
def IsClipboardFormatAvailable(emu, fmt):
    return 1 if fmt in _clipboard(emu) else 0


@api("CountClipboardFormats", 0)
def CountClipboardFormats(emu):
    """How many formats the clipboard holds. Outlook 97's Inbox Repair Tool (SCANPST.EXE) asks."""
    return len(_clipboard(emu))


@api("GetClipboardData", 1)
def GetClipboardData(emu, fmt):
    data = clipboard_data(emu, fmt)
    if data is None:
        return 0
    emu.events.append(("GetClipboardData", fmt))
    if isinstance(data, int):  # a GDI object's handle, owned by the clipboard
        return data
    handle = HANDLERS["GlobalAlloc"][0](emu, 0x42, len(data))  # GMEM_MOVEABLE | GMEM_ZEROINIT
    emu.write(HANDLERS["GlobalLock"][0](emu, handle), data)
    HANDLERS["GlobalUnlock"][0](emu, handle)
    return handle


@api("SetClipboardData", 2)
def SetClipboardData(emu, fmt, handle):
    emu.events.append(("SetClipboardData", (fmt, handle)))
    emu.state["clipboard_changed"] = True
    if fmt in HANDLE_FORMATS:
        if handle:
            _clipboard(emu)[fmt] = handle
        return handle or 1
    size = HANDLERS["GlobalSize"][0](emu, handle) if handle else 0
    if size:
        ptr = HANDLERS["GlobalLock"][0](emu, handle)
        _clipboard(emu)[fmt] = emu.read(ptr, size)
    return handle or 1
const("GetClipboardOwner", 0, 0)


@api("RegisterClipboardFormatA", 1)
def RegisterClipboardFormatA(emu, name):
    return HANDLERS["GlobalAddAtomA"][0](emu, name)


# ----- system --------------------------------------------------------------

SYSTEM_METRICS = {  # Windows 95's, at 1024 by 768 with small fonts and a 28-pixel taskbar
    0: SCREEN[0], 1: SCREEN[1], 2: 16, 3: 16, 4: 19, 5: 1, 6: 1, 7: 3, 8: 3, 9: 16, 10: 16,
    11: 32, 12: 32, 13: 32, 14: 32, 15: 19, 16: SCREEN[0], 17: SCREEN[1] - 28 - 19, 19: 1, 20: 16, 21: 16,
    28: 112, 29: 27, 30: 18, 31: 18, 32: 4, 33: 4, 34: 112, 35: 27, 36: 4, 37: 4,
    38: 75, 39: 75, 43: 2, 45: 2, 46: 2, 47: 160, 48: 24, 49: 16, 50: 16, 51: 15, 52: 12, 53: 14,
    54: 18, 55: 18, 56: 8, 57: 160, 58: 24, 59: SCREEN[0] + 12, 60: SCREEN[1] + 12, 61: SCREEN[0] + 8,
    62: SCREEN[1] - 28 + 8, 63: 3, 68: 2, 69: 2, 71: 13, 72: 13,
}
SM_CXBORDER, SM_CYCAPTION, SM_CYMENU, SM_CXFRAME, SM_CXDLGFRAME = 5, 4, 15, 32, 7
SM_CXVSCROLL, SM_CYHSCROLL, SM_CXEDGE, SM_CYSMCAPTION = 2, 3, 45, 51
WS_BORDER, WS_DLGFRAME, WS_CAPTION, WS_VSCROLL, WS_HSCROLL, WS_THICKFRAME = (
    0x00800000, 0x00400000, 0x00C00000, 0x00200000, 0x00100000, 0x00040000)
WS_EX_DLGMODALFRAME, WS_EX_TOOLWINDOW, WS_EX_CLIENTEDGE, WS_EX_STATICEDGE, WS_EX_LEFTSCROLLBAR = (
    0x1, 0x80, 0x200, 0x20000, 0x4000)


def frame_insets(style: int, exstyle: int, menu: bool, scroll_bars: bool = True) -> List[int]:
    """How far the client area is inside the window (left, top, right, bottom), by Windows 95's rules: the outer
    frame (2) with a thick or dialog frame, the resize border with a thick frame, the line with a border, the
    caption, the menu bar, a client edge, and the scroll bars."""
    m = SYSTEM_METRICS
    if style & WS_MINIMIZE:
        return [0, 0, 0, 0]
    if exstyle & (WS_EX_STATICEDGE | WS_EX_DLGMODALFRAME) == WS_EX_STATICEDGE:
        edge = 1
    else:
        edge = 2 if exstyle & WS_EX_DLGMODALFRAME or style & (WS_THICKFRAME | WS_DLGFRAME) else 0
    if style & WS_THICKFRAME:
        edge += m[SM_CXFRAME] - m[SM_CXDLGFRAME]
    if style & (WS_BORDER | WS_DLGFRAME) or exstyle & WS_EX_DLGMODALFRAME:
        edge += 1
    left = top = right = bottom = edge
    if style & WS_CAPTION == WS_CAPTION:
        top += m[SM_CYSMCAPTION] if exstyle & WS_EX_TOOLWINDOW else m[SM_CYCAPTION]
    if menu:
        top += m[SM_CYMENU]
    if exstyle & WS_EX_CLIENTEDGE:
        left, top, right, bottom = left + 2, top + 2, right + 2, bottom + 2
    if scroll_bars and style & WS_VSCROLL:
        if exstyle & WS_EX_LEFTSCROLLBAR:
            left += m[SM_CXVSCROLL]
        else:
            right += m[SM_CXVSCROLL]
    if scroll_bars and style & WS_HSCROLL:
        bottom += m[SM_CYHSCROLL]
    return [left, top, right, bottom]


WM_NCCALCSIZE = 0x0083


def calc_client(emu, hwnd: int, moved: bool = False) -> None:
    """Ask the window where its client area is (WM_NCCALCSIZE), as Windows does when it is created (wParam
    FALSE: a RECT) and when it is moved, sized or its frame changes (wParam TRUE: NCCALCSIZE_PARAMS)."""
    win = windows(emu).get(hwnd)
    if win is None:
        return
    x, y, w, h = win.rect
    window = (x, y, x + w, y + h)
    if moved:
        old = (x + win.nc[0], y + win.nc[1], x + w - win.nc[2], y + h - win.nc[3])
        params = emu.alloc(emu.arch.layout("12iP").size)
        pos = emu.alloc(emu.arch.layout(WINDOWPOS).size)
        emu.put(WINDOWPOS, pos, hwnd, 0, x, y, w, h, 0)
        emu.put("12iP", params, *window, *window, *old, pos)
        send(emu, hwnd, WM_NCCALCSIZE, 1, params)
        got = struct.unpack("<4i", emu.read(params, 16))
    else:
        p = emu.alloc(16)
        emu.write(p, struct.pack("<4i", *window))
        send(emu, hwnd, WM_NCCALCSIZE, 0, p)
        got = struct.unpack("<4i", emu.read(p, 16))
    if hwnd in windows(emu):
        win.nc = [got[0] - window[0], got[1] - window[1], window[2] - got[2], window[3] - got[3]]


def _size_lparam(win) -> int:
    cw, ch = win.client_size
    return (ch & 0xFFFF) << 16 | (cw & 0xFFFF)


@api("SetProcessDPIAware", 0)
def SetProcessDPIAware(emu):
    """The program draws for the screen's own resolution, so Windows doesn't scale its windows."""
    emu.state["dpi_aware"] = True
    return 1


@api("IsProcessDPIAware", 0)
def IsProcessDPIAware(emu):
    """Whether the program has called SetProcessDPIAware. A manifest that asks for the same isn't read."""
    return int(emu.state.get("dpi_aware", False))


@api("GetSystemMetrics", 1)
def GetSystemMetrics(emu, index):
    return SYSTEM_METRICS.get(index, 0)


SYSTEM_COLOURS = {5: 0xFFFFFF, 8: 0x000000, 15: 0xC0C0C0, 16: 0x808080, 18: 0x000000, 20: 0xFFFFFF}


@api("GetSysColor", 1)
def GetSysColor(emu, index):
    return SYSTEM_COLOURS.get(index, 0xC0C0C0)


@api("GetSysColorBrush", 1)
def GetSysColorBrush(emu, index):
    """A solid brush of the system colour, which Windows owns: the same handle each time, never to be deleted."""
    from . import gdi32

    brushes = emu.state.setdefault("system_colour_brushes", {})
    if index not in brushes:
        brushes[index] = gdi32.CreateSolidBrush(emu, GetSysColor(emu, index))
    return brushes[index]


# ----- rectangles ----------------------------------------------------------


def _get_rect(emu, p):
    return list(struct.unpack("<4i", emu.read(p, 16)))


@api("SetRect", 5)
def SetRect(emu, p, l, t, r, b):
    _rect(emu, p, _signed(l), _signed(t), _signed(r), _signed(b))
    return 1


@api("CopyRect", 2)
def CopyRect(emu, dst, src):
    emu.copy(src, dst, 16)
    return 1


@api("InflateRect", 3)
def InflateRect(emu, p, dx, dy):
    l, t, r, b = _get_rect(emu, p)
    dx, dy = _signed(dx), _signed(dy)
    _rect(emu, p, l - dx, t - dy, r + dx, b + dy)
    return 1


@api("OffsetRect", 3)
def OffsetRect(emu, p, dx, dy):
    l, t, r, b = _get_rect(emu, p)
    dx, dy = _signed(dx), _signed(dy)
    _rect(emu, p, l + dx, t + dy, r + dx, b + dy)
    return 1


@api("IntersectRect", 3)
def IntersectRect(emu, dst, a, b):
    ra, rb = _get_rect(emu, a), _get_rect(emu, b)
    l, t, r, bt = max(ra[0], rb[0]), max(ra[1], rb[1]), min(ra[2], rb[2]), min(ra[3], rb[3])
    if l >= r or t >= bt:
        _rect(emu, dst, 0, 0, 0, 0)
        return 0
    _rect(emu, dst, l, t, r, bt)
    return 1


@api("UnionRect", 3)
def UnionRect(emu, dst, a, b):
    ra, rb = _get_rect(emu, a), _get_rect(emu, b)
    empty = lambda q: q[0] >= q[2] or q[1] >= q[3]
    if empty(ra):
        ra = rb
    elif not empty(rb):
        ra = [min(ra[0], rb[0]), min(ra[1], rb[1]), max(ra[2], rb[2]), max(ra[3], rb[3])]
    _rect(emu, dst, *ra)
    return 0 if empty(ra) else 1


@api("EqualRect", 2)
def EqualRect(emu, a, b):
    return 1 if emu.read(a, 16) == emu.read(b, 16) else 0


@api("PtInRect", 3)
def PtInRect(emu, p, x, y):
    l, t, r, b = _get_rect(emu, p)
    x, y = _signed(x), _signed(y)
    return 1 if l <= x < r and t <= y < b else 0


def _draw(name):
    def fn(emu, hdc, p, *rest):
        from .gdi32 import _log, obj

        brush = obj(emu, rest[0]) if rest else None  # FillRect and FrameRect take a brush
        return _log(emu, name, hdc, tuple(_get_rect(emu, p)), brush.data if brush else None)
    return fn


HANDLERS["FillRect"] = (_draw("FillRect"), 3)
HANDLERS["FrameRect"] = (_draw("FrameRect"), 3)
HANDLERS["InvertRect"] = (_draw("InvertRect"), 2)
HANDLERS["DrawFocusRect"] = (_draw("DrawFocusRect"), 2)


# ----- characters ----------------------------------------------------------


@api("CharNextExA", 3)
def CharNextExA(emu, code_page, p, flags):
    """The next character: at the terminating zero the same place; past a lead byte and its trail byte in a
    double-byte code page (CP_ACP the machine's), unless the trail byte is the terminating zero (Wine's
    kernelbase)."""
    from .winapi import IsDBCSLeadByteEx

    first, second = emu.read(p, 2)
    if not first:
        return p
    return p + 2 if IsDBCSLeadByteEx(emu, code_page, first) and second else p + 1


@api("CharNextA", 1)
def CharNextA(emu, p):
    return CharNextExA(emu, 0, p, 0)


def _nonspacing(emu, p) -> bool:
    import unicodedata

    return unicodedata.combining(emu.read(p, 2).decode("utf-16-le", "replace")) != 0


@api("CharNextW", 1)
def CharNextW(emu, p):
    """The next character, past any nonspacing marks that combine with this one, as Windows NT steps."""
    if emu.read(p, 2) == b"\0\0":
        return p
    p += 2
    while _nonspacing(emu, p):
        p += 2
    return p


@api("CharPrevW", 2)
def CharPrevW(emu, start, p):
    if p <= start:
        return start
    p -= 2
    while p > start and _nonspacing(emu, p):
        p -= 2
    return p


@api("CharToOemA", 2)
def CharToOemA(emu, src, dst):
    """The ANSI text as OEM text, a character 437 lacks as its best fit (codepages)."""
    from . import codepages

    emu.write(dst, codepages.convert(emu.cstr(src), 1252, 437) + b"\0")
    return 1


@api("OemToCharA", 2)
def OemToCharA(emu, src, dst):
    """The OEM text as ANSI text, a character 1252 lacks as its best fit (codepages): a box-drawing line becomes '-'
    or '¦', not '?'."""
    from . import codepages

    emu.write(dst, codepages.convert(emu.cstr(src), 437, 1252) + b"\0")
    return 1


@api("IsCharUpperA", 1)
def IsCharUpperA(emu, ch):
    c = bytes([ch & 0xFF]).decode("cp1252", "replace")
    return 1 if c.isupper() else 0


def _format(emu, fmt: bytes, argp: int, crt: bool = False) -> bytes:
    """wsprintfA: %[-][0][width][.prec][l|h|w]{d,i,u,x,X,s,c,%}; %ls and %ws are wide strings. With crt, also the C
    runtime's e, f and g, whose exponent has three digits, as Microsoft's C runtime writes it."""
    out = bytearray()
    i = 0
    while i < len(fmt):
        ch = fmt[i:i + 1]
        if ch != b"%":
            out += ch
            i += 1
            continue
        j = i + 1
        flags = b""
        while j < len(fmt) and fmt[j:j + 1] in (b"-", b"0", b"#"):
            flags += fmt[j:j + 1]
            j += 1
        width = b""
        while j < len(fmt) and fmt[j:j + 1].isdigit():
            width += fmt[j:j + 1]
            j += 1
        prec = b""
        if fmt[j:j + 1] == b".":
            j += 1
            while j < len(fmt) and fmt[j:j + 1].isdigit():
                prec += fmt[j:j + 1]
                j += 1
        wide = False
        while fmt[j:j + 1] in (b"l", b"h", b"w"):
            wide = fmt[j:j + 1] in (b"l", b"w") or (wide and fmt[j:j + 1] != b"h")
            j += 1
        conv = fmt[j:j + 1]
        i = j + 1
        if conv == b"%":
            out += b"%"
            continue
        if crt and conv in (b"e", b"E", b"f", b"g", b"G"):
            number = struct.unpack("<d", emu.read(argp, 8))[0]
            argp += 8
            text = (b"%" + flags + width + (b"." + prec if prec else b"") + conv) % number
            out += re.sub(rb"([eE][+-])(\d+)", lambda m: m.group(1) + m.group(2).rjust(3, b"0"), text)
            continue
        value = emu.ptr(argp)
        argp += emu.pointer_size
        if conv != b"s":
            value &= 0xFFFFFFFF
        if conv in (b"d", b"i"):
            text = str(_signed(value)).encode()
        elif conv == b"u":
            text = str(value).encode()
        elif conv == b"x":
            text = b"%x" % value
        elif conv == b"X":
            text = b"%X" % value
        elif conv == b"c":
            text = bytes([value & 0xFF])
        elif conv == b"s" and wide:  # %ls and %ws: a wide string, in the ANSI code page (Wine's wsprintf.c)
            text = _wtext(emu, value).encode("cp1252", "replace") if value else b"(null)"
        elif conv == b"s":
            text = emu.cstr(value) if value else b"(null)"
            if prec:
                text = text[: int(prec)]
        else:
            text = b""
        if conv in (b"d", b"i", b"u", b"x", b"X") and prec and len(text.lstrip(b"-")) < int(prec):
            # a number's precision is the fewest digits it has, made up with zeros (Wine's wsprintf.c)
            sign = text[:1] if text[:1] == b"-" else b""
            text = sign + text[len(sign):].rjust(int(prec), b"0")
        w = int(width or 0)
        if len(text) < w:
            pad = (b"0" if b"0" in flags and b"-" not in flags and conv not in (b"s", b"c") else b" ")
            text = text + b" " * (w - len(text)) if b"-" in flags else pad * (w - len(text)) + text
        out += text
    return bytes(out)


def wsprintfA(emu, argp):
    buf, fmt = emu.pointers(argp, 2)
    text = _format(emu, emu.cstr(fmt), argp + 2 * emu.pointer_size)
    emu.write(buf, text + b"\0")
    return len(text)


HANDLERS["wsprintfA"] = (wsprintfA, None)

from unicorn.x86_const import UC_X86_REG_ESP as _ESP  # noqa: E402


# ----- for MFC programs ---------------------------------------------------------
# Calls MFC 4 makes as it starts and runs (Outlook 97's RULESWIZ.DLL is the
# first program to need them).


@api("RegisterWindowMessageA", 1)
def RegisterWindowMessageA(emu, name):
    names = emu.state.setdefault("window_messages", {})
    text = emu.cstr(name)
    if text not in names:
        names[text] = 0xC000 + len(names)
    return names[text]


@api("RegisterWindowMessageW", 1)
def RegisterWindowMessageW(emu, name):
    """RegisterWindowMessageA's message for the same name, as Windows keeps one table for both."""
    text = _wtext(emu, name).encode("cp1252", "replace")
    names = emu.state.setdefault("window_messages", {})
    if text not in names:
        names[text] = 0xC000 + len(names)
    return names[text]


@api("GetClassInfoA", 3)
def GetClassInfoA(emu, inst, name, p):
    cls = _state(emu)["classes"].get(_class_name(emu, name))
    if cls is None:
        return 0
    emu.put("IPii6P", p, *(cls.style, class_wndproc(emu, cls), 0, cls.extra, inst, 0, 0, 0, cls.menu_name,
                             name))
    return 1


def _hooks(emu) -> list:
    """The installed hooks, most recent first: dicts of handle, kind, proc and thread."""
    return emu.state.setdefault("hook_chain", [])


@api("SetWindowsHookExA", 4)
def SetWindowsHookExA(emu, kind, proc, inst, thread):
    """A hook goes at the head of its kind's chain, as Windows puts it. Each gets its own handle, which
    CallNextHookEx and UnhookWindowsHookEx are given."""
    n = emu.state.get("hook_count", 0) + 1
    emu.state["hook_count"] = n
    handle = 0x00C00000 + 4 * n
    _hooks(emu).insert(0, {"handle": handle, "kind": kind, "proc": proc, "thread": thread})
    emu.events.append(("SetWindowsHookExA", kind, proc))
    return handle


HANDLERS["SetWindowsHookExW"] = (SetWindowsHookExA, 4)


@api("SetWindowsHookA", 2)
def SetWindowsHookA(emu, kind, proc):
    """The older call: a hook for the calling thread, whose handle it returns (winuser.h declares it returning an
    HHOOK; Wine's SetWindowsHookA is SetWindowsHookExA(id, proc, 0, GetCurrentThreadId())). UnhookWindowsHook
    removes it by kind and procedure."""
    from . import threads

    return SetWindowsHookExA(emu, kind, proc, 0, threads.current_id(emu))


@api("UnhookWindowsHookEx", 1)
def UnhookWindowsHookEx(emu, handle):
    chain = _hooks(emu)
    for i, hook in enumerate(chain):
        if hook["handle"] == handle:
            del chain[i]
            return 1
    emu.last_error = 1404  # ERROR_INVALID_HOOK_HANDLE
    return 0


@api("UnhookWindowsHook", 2)
def UnhookWindowsHook(emu, kind, proc):
    """Removes the hook of that kind with that procedure; with none, fails with ERROR_INVALID_HOOK_HANDLE (Wine's
    NtUserUnhookWindowsHook)."""
    chain = _hooks(emu)
    for i, hook in enumerate(chain):
        if hook["kind"] == kind and hook["proc"] == proc:
            del chain[i]
            return 1
    emu.last_error = 1404  # ERROR_INVALID_HOOK_HANDLE
    return 0


def call_hooks(emu, kind: int, code: int, wparam: int, lparam: int, after: Optional[int] = None) -> int:
    """Call the first hook of `kind` (after the one whose handle is `after`); that hook passes the call on with
    CallNextHookEx if it wants to. 0 when there is none."""
    chain = [h for h in _hooks(emu) if h["kind"] == kind]
    if after is not None:
        handles = [h["handle"] for h in chain]
        chain = chain[handles.index(after) + 1:] if after in handles else []
    if not chain:
        return 0
    return emu.call(chain[0]["proc"], code, wparam, lparam)


# DefHookProc is not a USER32 export: winuser.h defines it as CallNextHookEx(*phhk, nCode, wParam, lParam) (Wine's
# include/winuser.h; user32.spec has no DefHookProc), so a program that uses it calls CallNextHookEx.
@api("CallNextHookEx", 4)
def CallNextHookEx(emu, handle, code, wparam, lparam):
    for hook in _hooks(emu):
        if hook["handle"] == handle:
            return call_hooks(emu, hook["kind"], code, wparam, lparam, after=handle)
    return 0


@api("GetForegroundWindow", 0)
def GetForegroundWindow(emu):
    """The program's active window: the emulated machine runs no other program."""
    return _state(emu)["active"]
DESKTOP_WINDOW = 0x10000  # no window of the program's own; size and rectangle queries give the screen


@api("GetDesktopWindow", 0)
def GetDesktopWindow(emu):
    return DESKTOP_WINDOW


@api("InSendMessage", 0)
def InSendMessage(emu):
    """Whether the thread is processing a message another thread sent it (Microsoft's InSendMessage), in this process
    or another (deliver_sent, which counts them); a message the thread sent itself, one posted, or one sent with
    SendNotifyMessage is not (Wine's InSendMessage: ISMEX_SEND without ISMEX_NOTIFY)."""
    from . import threads

    thread = _thread_now(emu)
    sent = emu.state.get("sent_from_other_thread", {})
    return 1 if sent.get(thread, 0) or (thread == threads.MAIN_THREAD_ID and sent.get(0, 0)) else 0


@api("ReplyMessage", 1)
def ReplyMessage(emu, result):
    """Answers the message another thread sent, which the thread is processing, before its procedure returns: the
    sender's SendMessage gives `result`, and what the procedure returns later is dropped. TRUE when the thread is
    processing such a message, FALSE otherwise, as Microsoft documents ("If the message was not sent through
    SendMessage or if the message was sent by the same thread, ReplyMessage has no effect"). A second reply to the
    same message does nothing (Wine's reply_message)."""
    replying = _state(emu).get("replying", {}).get(_thread_now(emu))
    if replying and replying[-1].get("replied") is None:
        record = replying[-1]
        record["result"], record["replied"] = result, True
    return InSendMessage(emu)


@api("GetShellWindow", 0)
def GetShellWindow(emu):
    """The shell's desktop window (Explorer's), or NULL "if no shell window is present" (Microsoft's GetShellWindow):
    the emulated machine runs no shell, so NULL. Windows 95's OLE32 (the Outlook 97 CD's) asks for it in
    OleInitialize, and posts the shell a message only when there is one."""
    return 0


@api("GetLastActivePopup", 1)
def GetLastActivePopup(emu, hwnd):
    """"Determines which pop-up window owned by the specified window was most recently active": the window last
    activated among those the owner owns, directly or through other owned windows, as Windows keeps it for the
    owner at the top of the chain. The window itself when it was the last active one, owns no pop-up window that
    was, is not a top-level window, or is owned by another window."""
    ws = windows(emu)
    if hwnd not in ws or ws[hwnd].style & WS_CHILD or _owner(emu, hwnd):
        return hwnd
    last = _state(emu).get("last_active_popup", {}).get(hwnd, hwnd)
    return last if last in ws else hwnd


def _owner(emu, hwnd: int) -> int:
    """A top-level window's owner (the parent CreateWindowEx was given for a pop-up window), else 0."""
    ws = windows(emu)
    win = ws.get(hwnd)
    if win is None or win.style & WS_CHILD or win.parent not in ws:
        return 0
    return win.parent


def _root_owner(emu, hwnd: int) -> int:
    seen = set()
    while _owner(emu, hwnd) and hwnd not in seen:
        seen.add(hwnd)
        hwnd = _owner(emu, hwnd)
    return hwnd


@api("IsWindow", 1)
def IsWindow(emu, hwnd):
    return 1 if hwnd in _state(emu)["windows"] else 0


# ----- subclassing, CBT hooks and modeless dialogs (MFC) --------------------------
# MFC attaches its C++ objects to windows as they are created, through a WH_CBT hook, and subclasses them:
# it replaces a window's procedure with its own (SetWindowLongA(GWL_WNDPROC)) and passes what it doesn't
# handle to the old one with CallWindowProcA. A window of a Python class reports a stub as its procedure,
# and calling that stub runs the Python procedure, so such windows can be subclassed like real ones.

WH_CBT = 5
HCBT_CREATEWND = 3


def python_wndproc(emu) -> int:
    """The address GetWindowLongA(GWL_WNDPROC) gives for a window whose procedure is Python's."""
    stub = emu.__dict__.get("_python_wndproc")
    if stub is None:
        def run(emu, hwnd, msg, wparam, lparam):
            win = windows(emu).get(hwnd)
            if win is None or win.cls.python_proc is None:
                return 0
            return win.cls.python_proc(emu, win, msg, wparam, lparam)

        stub = emu._python_wndproc = emu.add_stub("USER32", "PythonWndProc", run, 4)
    return stub


def class_wndproc(emu, cls) -> int:
    """The window procedure GetClassInfo gives for a class: the program's own, or for a class whose procedure is
    Python's, a stub of its own that runs that procedure for whichever window it is given. A program that
    superclasses the class (registers a class of its own with this procedure, as Windows' GetClassInfo remarks
    describe, and calls it with CallWindowProc) has its windows run the class's procedure."""
    if cls.wndproc or cls.python_proc is None:
        return cls.wndproc
    stubs = emu.__dict__.setdefault("_class_wndprocs", {})
    stub = stubs.get(cls.name)
    if stub is None:
        name = cls.name

        def run(emu, hwnd, msg, wparam, lparam):
            win = windows(emu).get(hwnd)
            own = _state(emu)["classes"].get(name)
            if win is None or own is None or own.python_proc is None:
                return 0
            return own.python_proc(emu, win, msg, wparam, lparam)

        stub = stubs[cls.name] = emu.add_stub("USER32", f"ClassWndProc_{cls.name}", run, 4)
    return stub


@api("CallWindowProcA", 5)
def CallWindowProcA(emu, proc, hwnd, msg, wparam, lparam):
    if proc in (0, python_wndproc(emu)):
        win = windows(emu).get(hwnd)
        if win is None or win.cls.python_proc is None:
            return DefWindowProcA(emu, hwnd, msg, wparam, lparam)
        return win.cls.python_proc(emu, win, msg, wparam, lparam)
    return emu.call(proc, hwnd, msg, wparam, lparam)


def call_cbt_hooks(emu, hwnd, create_struct) -> None:
    """Tell the WH_CBT hooks that a window is being created, as Windows does before WM_NCCREATE."""
    if not any(h["kind"] == WH_CBT for h in _hooks(emu)):
        return
    cbt = emu.alloc(16)
    emu.put("2P", cbt, create_struct, 0)  # CBT_CREATEWND: the CREATESTRUCT and the window it goes behind
    call_hooks(emu, WH_CBT, HCBT_CREATEWND, hwnd, cbt)  # the most recent hook, which passes it on


@api("CreateDialogIndirectParamA", 5)
def CreateDialogIndirectParamA(emu, inst, template, parent, proc, param):
    from . import dialogs

    tmpl = dialogs.template_at(emu, template)
    hwnd = _create_dialog(emu, inst, tmpl, parent, proc, param)
    emu.events.append(("CreateDialogIndirectParamA", hwnd, tmpl.title))
    return hwnd


def _muldiv(a: int, b: int, c: int) -> int:
    """MulDiv: a * b / c, rounded half away from zero."""
    n = a * b
    return (abs(n) + c // 2) // c * (1 if n >= 0 else -1)


# The faces Windows 95 and NT 4 give a dialog font name that is a substitute ("Using MS Shell Dlg and MS Shell Dlg
# 2": MS Shell Dlg maps to MS Sans Serif on both; Wine's wine.inf FontSubstitutes: Helv to MS Sans Serif).
DIALOG_FONT_SUBSTITUTES = {"MS SHELL DLG": "MS SANS SERIF", "HELV": "MS SANS SERIF"}
# Bitmap faces, by their strikes at 96 dots per inch: (cell height, internal leading, the width of the 52 letters
# a-z A-Z). The heights and internal leadings are Windows' (Wine's gdi32 tests, test_bitmap_font_metrics); the widths
# add up the glyph widths of Wine's copies of the fonts (fonts/ms_sans_serif.sfd, fonts/system.sfd), which hold
# these strikes. Windows' MS Sans Serif also has 24-, 29- and 37-pixel strikes, which Wine's copy doesn't, so a dialog
# in MS Sans Serif above 12 points takes the 20-pixel strike here; every dialog template in the programs the harness
# runs is 8 points, but for OUTLLIB.DLL's dialog 1111 in 12-point Tahoma.
BITMAP_STRIKES = {"MS SANS SERIF": ((13, 2, 323), (16, 3, 405), (20, 4, 483)), "SYSTEM": ((16, 3, 429),)}


def _bitmap_strike(strikes, em: int):
    """The strike Windows' font mapper picks for a character height of `em` pixels: the largest whose character
    height (cell height less internal leading) isn't more than `em`, or, when all are more, the smallest (Wine's
    find_best_matching_face)."""
    best, best_diff = None, 0
    for strike in strikes:
        diff = em - (strike[0] - strike[1])
        if best is None or (best_diff > 0 and 0 <= diff < best_diff) or (best_diff < 0 and diff > best_diff):
            best, best_diff = strike, diff
    return best


def dialog_base_units(tmpl) -> Tuple[int, int]:
    """A dialog's base units. Without DS_SETFONT, the system font's 8 and 16 (GetDialogBaseUnits). With it, the
    average character width and the height of the template's font, which Windows makes -MulDiv(points, LOGPIXELSY,
    72) high: the width is the 52 letters a-z A-Z's extent over 52, rounded ((cx / 26 + 1) / 2), and the height is
    the font's tmHeight (GetDialogBaseUnits' remarks; Microsoft KB125681; Wine's DIALOG_CreateIndirect and
    GdiGetCharDimensions). A bitmap face's are its strike's (BITMAP_STRIKES); a TrueType face's are measured with
    the harness's fonts (fonts.py)."""
    from . import fonts

    if not tmpl.font:
        return 8, 16
    points, face = tmpl.font
    em = _muldiv(points or 8, 96, 72)
    name = (face or "").strip().upper()
    name = DIALOG_FONT_SUBSTITUTES.get(name, name)
    if name in BITMAP_STRIKES:
        height, _, letters = _bitmap_strike(BITMAP_STRIKES[name], em)
        return (letters // 26 + 1) // 2, height
    f = fonts.face(face or "")
    m = fonts.metrics(f, -em)
    return (fonts.text_width(f, m, b"abcdefghijklmnopqrstuvwxyzABCDEFGHIJKLMNOPQRSTUVWXYZ") // 26 + 1) // 2, m.height


def dialog_units(rect, units) -> List[int]:
    """A rectangle in dialog units (x, y, width, height) in pixels: x across in quarters of the base width, y down
    in eighths of the base height."""
    bx, by = units
    x, y, w, h = rect
    return [_muldiv(x, bx, 4), _muldiv(y, by, 8), _muldiv(w, bx, 4), _muldiv(h, by, 8)]


DS_ABSALIGN, DS_MODALFRAME, DS_CENTER = 0x01, 0x80, 0x800


def dialog_window_rect(emu, tmpl, parent: int, exstyle: int, menu: bool = False) -> List[int]:
    """Where a dialog goes and how big its window is: the template gives the client area, to which the frame and
    caption (and the menu bar, when the dialog has a menu) are added. DS_CENTER centres it in the screen's work
    area; otherwise its position is from the owner's client area (from the screen with DS_ABSALIGN, or the parent's
    client area for a child). A top-level dialog is kept on the screen."""
    x, y, cw, ch = dialog_units(tmpl.rect, dialog_base_units(tmpl))
    l, t, r, b = frame_insets(tmpl.style, exstyle, menu)
    w, h = cw + l + r, ch + t + b
    child = tmpl.style & WS_CHILD
    work = (SCREEN[0], SCREEN[1] - 28)  # the taskbar takes the bottom 28 pixels
    if tmpl.style & DS_CENTER and not child:
        x, y = (work[0] - w) // 2, (work[1] - h) // 2
    elif not child and not tmpl.style & DS_ABSALIGN and parent in windows(emu):
        ox, oy = _screen_origin(emu, parent)
        x, y = x + ox, y + oy
    if not child:
        x = max(min(x, work[0] - w), 0)
        y = max(min(y, work[1] - h), 0)
    return [x, y, w, h]


def _create_dialog(emu, inst, tmpl, parent, proc, param) -> int:
    """A modeless dialog: the dialog window, a window for each control, then WM_INITDIALOG through the dialog's
    window procedure (which the program may have subclassed). A template that names a registered class makes a
    window of that class, whose window procedure gets the dialog's messages (and may pass them to DefDlgProcA).
    A template that names a menu gives the dialog's window that menu, loaded from the template's module, with its
    menu bar above the client area, as Wine's DIALOG_CreateIndirect does (LoadMenuW, AdjustWindowRectEx with the
    menu, and the menu passed to CreateWindowEx)."""
    from . import dialogs

    st = _state(emu)
    menu = 0
    if getattr(tmpl, "menu", None) and not tmpl.style & WS_CHILD:
        name = tmpl.menu if isinstance(tmpl.menu, int) else emu.alloc_bytes(tmpl.menu.encode("cp1252") + b"\0")
        menu = LoadMenuA(emu, inst, name)
    hwnd = st["next_hwnd"]
    st["next_hwnd"] += 4
    own = st["classes"].get(tmpl.cls) if tmpl.cls else None
    exstyle = getattr(tmpl, "exstyle", 0) | (WS_EX_DLGMODALFRAME if tmpl.style & DS_MODALFRAME else 0)
    rect = dialog_window_rect(emu, tmpl, parent, exstyle, bool(menu))
    units = dialog_base_units(tmpl)
    if own is not None:
        win = Window(hwnd, own, own.wndproc, parent, tmpl.style, exstyle, rect,
                     tmpl.title.encode("cp1252", "replace"), menu, bytearray(max(own.extra, 64)))
    else:
        dialog_cls = WindowClass("#DIALOG", 0, 64, python_proc=dialogs._dialog_proc)
        win = Window(hwnd, dialog_cls, 0, parent, tmpl.style, exstyle, rect,
                     tmpl.title.encode("cp1252", "replace"), menu, bytearray(64))
    win.nc = frame_insets(tmpl.style, exstyle, bool(menu))
    win.thread = _thread_now(emu)
    win.process = emu.__dict__.get("process_id", 1)
    win.visible = False  # shown once WM_INITDIALOG is done
    if tmpl.font:
        from . import gdi32

        points, face = tmpl.font
        win.font = gdi32.new_font(emu, -round(points * 96 / 72), face.encode("cp1252", "replace"))
    st["windows"][hwnd] = win
    if parent in st["windows"]:
        st["windows"][parent].children.append(hwnd)
    cs = _new_create_struct(emu, param, inst, menu, parent, 0, 0, 0, 0, tmpl.style, 0, 0, 0)
    call_cbt_hooks(emu, hwnd, cs)
    # CreateWindowEx's WM_NCCREATE and WM_CREATE, through the window procedure the CBT hook may have subclassed
    # (MFC's, whose dialogs can handle WM_CREATE). The dialog procedure is set once the window exists.
    if not send(emu, hwnd, WM_NCCREATE, 0, cs) or _signed(send(emu, hwnd, WM_CREATE, 0, cs)) == -1:
        destroy_window(emu, hwnd)
        return 0
    if hwnd not in st["windows"]:
        return 0
    win.dlgproc = proc
    for c in tmpl.controls:  # each control is made as CreateWindowEx makes a window, by its own class
        cls = c.cls if c.cls.upper() in st["classes"] else "STATIC"
        name_ptr = emu.alloc_bytes(cls.encode() + b"\0")
        text_ptr = emu.alloc_bytes(c.text.encode("cp1252", "replace") + b"\0")
        create_window(emu, getattr(c, "exstyle", 0), name_ptr, text_ptr, c.style | WS_CHILD,
                      *dialog_units(c.rect, units), hwnd, c.id, inst, 0)
        if getattr(win, "font", 0) and win.children:
            send(emu, win.children[-1], 0x0030, win.font, 0)  # WM_SETFONT
    return init_dialog(emu, hwnd, tmpl.style, param)


DS_CONTROL = 0x0400


def init_dialog(emu, hwnd: int, style: int, param: int) -> int:
    """The end of building a dialog: WM_INITDIALOG, given the first tab stop; when the procedure returns TRUE, the
    first tab stop gets the focus, looked for again since WM_INITDIALOG may have changed the tab order (a DS_CONTROL
    dialog only when its template is visible). A template with WS_VISIBLE is then shown."""
    first = GetNextDlgTabItem(emu, hwnd, 0, 0)
    if hwnd in windows(emu):
        windows(emu)[hwnd].dlg_focus = first
    if (send(emu, hwnd, 0x0110, first, param) and hwnd in windows(emu)  # WM_INITDIALOG
            and (not style & DS_CONTROL or style & WS_VISIBLE)):
        first = GetNextDlgTabItem(emu, hwnd, 0, 0)
        if first:
            _dialog_set_focus(emu, hwnd, first)
    if hwnd in windows(emu) and style & WS_VISIBLE and not windows(emu)[hwnd].visible:
        show_window(emu, hwnd, SW_SHOWNORMAL)
        UpdateWindow(emu, hwnd)
    return hwnd


@api("DefDlgProcA", 4)
def DefDlgProcA(emu, hwnd, msg, wparam, lparam):
    return dialog_message(emu, hwnd, msg, wparam, lparam)


# ----- the dialog manager ------------------------------------------------------------------------------------------

WM_CLOSE, WM_GETFONT, WM_NEXTDLGCTL, WM_GETDLGCODE = 0x0010, 0x0031, 0x0028, 0x0087
DM_GETDEFID, DM_SETDEFID, DC_HASDEFID = 0x0400, 0x0401, 0x534B
DLGC_WANTARROWS, DLGC_WANTTAB, DLGC_WANTALLKEYS, DLGC_WANTMESSAGE = 0x1, 0x2, 0x4, 0x4
DLGC_HASSETSEL, DLGC_DEFPUSHBUTTON, DLGC_UNDEFPUSHBUTTON = 0x8, 0x10, 0x20
DLGC_RADIOBUTTON, DLGC_WANTCHARS, DLGC_STATIC, DLGC_BUTTON = 0x40, 0x80, 0x100, 0x2000
EM_SETSEL = 0x00B1
# Messages whose answer is what the dialog procedure returns; for the rest it is DWL_MSGRESULT
_DIRECT_RESULT = {0x0039, 0x002E, 0x002F, 0x0037, 0x0110, 0x0019} | set(range(0x0132, 0x0139))


def dialog_message(emu, hwnd, msg, wparam, lparam) -> int:
    """DefDlgProc: the dialog procedure first, with DWL_MSGRESULT cleared; what it leaves (it returns FALSE) gets
    the dialog manager's handling. When it handles a message, the answer is DWL_MSGRESULT, except for the messages
    whose answer is the procedure's own return value."""
    win = windows(emu).get(hwnd)
    if win is None:
        return 0
    proc = getattr(win, "dlgproc", 0)
    result = 0
    if proc:
        if len(win.extra) >= emu.pointer_size:
            struct.pack_into("<" + emu.arch.code, win.extra, 0, 0)  # DWL_MSGRESULT
        # a system dialog's own procedure (COMDLG32's, here in Python) or the program's
        result = proc(emu, hwnd, msg, wparam, lparam) if callable(proc) else emu.call(proc, hwnd, msg, wparam, lparam)
        win = windows(emu).get(hwnd)
        if win is None:
            return result
    if not result:
        if msg in (0x0110, 0x002E, 0x002F, 0x0039):  # WM_INITDIALOG, WM_VKEYTOITEM, WM_CHARTOITEM, WM_COMPAREITEM
            return 0  # the dialog procedure's FALSE is the answer
        return dialog_default(emu, hwnd, msg, wparam, lparam)
    if msg in _DIRECT_RESULT:
        return result
    return struct.unpack_from("<" + emu.arch.code, win.extra, 0)[0] if len(win.extra) >= emu.pointer_size else result


def _dialog_focus_target(emu, hwnd: int) -> int:
    """The control a dialog gives the focus back to: the one that had it, else its first tab stop."""
    ws = windows(emu)
    saved = getattr(ws[hwnd], "dlg_focus", 0)
    if saved in ws and _is_within(emu, saved, hwnd) and ws[saved].visible and ws[saved].enabled:
        return saved
    return GetNextDlgTabItem(emu, hwnd, 0, 0)


def _dialog_set_focus(emu, hwnd: int, ctl: int) -> None:
    """Focus a dialog's control; an edit control's text is selected, as the dialog manager selects it."""
    if not ctl:
        return
    if send(emu, ctl, WM_GETDLGCODE, 0, 0) & DLGC_HASSETSEL:
        send(emu, ctl, EM_SETSEL, 0, 0xFFFFFFFF)
    set_focus(emu, ctl)
    if hwnd in windows(emu):
        windows(emu)[hwnd].dlg_focus = ctl


def default_button(emu, hwnd: int) -> int:
    """The dialog's default push button's ID: the one DM_SETDEFID named, else IDOK."""
    win = windows(emu).get(hwnd)
    return getattr(win, "def_id", 0) or 1


def dialog_default(emu, hwnd, msg, wparam, lparam) -> int:
    """What the dialog manager does with a message the dialog procedure leaves."""
    win = windows(emu).get(hwnd)
    if win is None:
        return 0
    if msg == WM_ACTIVATE:
        if wparam & 0xFFFF == WA_INACTIVE:
            focus = _state(emu)["focus"]
            if focus and _is_within(emu, focus, hwnd) and focus != hwnd:
                win.dlg_focus = focus
        else:
            _dialog_set_focus(emu, hwnd, _dialog_focus_target(emu, hwnd))
        return 0
    if msg == WM_SETFOCUS:
        _dialog_set_focus(emu, hwnd, _dialog_focus_target(emu, hwnd))
        return 0
    if msg == WM_SHOWWINDOW and not wparam:
        focus = _state(emu)["focus"]
        if focus and _is_within(emu, focus, hwnd) and focus != hwnd:
            win.dlg_focus = focus
        return default_proc(emu, hwnd, msg, wparam, lparam)
    if msg == WM_CLOSE:  # the Cancel button, if there is one it may press
        cancel = GetDlgItem(emu, hwnd, 2)
        if not cancel or windows(emu)[cancel].enabled:
            PostMessageA(emu, hwnd, WM_COMMAND, 2, cancel)  # IDCANCEL, BN_CLICKED
        return 0
    if msg == WM_NEXTDLGCTL:
        if lparam & 0xFFFF:
            target = wparam
        else:
            target = GetNextDlgTabItem(emu, hwnd, _state(emu)["focus"], 1 if wparam else 0)
        _dialog_set_focus(emu, hwnd, target)
        return 0
    if msg == DM_GETDEFID:
        # The default ID: the one DM_SETDEFID set, else a BS_DEFPUSHBUTTON's, else IDOK, which a dialog starts with
        # (Wine's conformance tests, run on Windows: an empty dialog's DM_GETDEFID gives IDOK). Once EndDialog has
        # been called, zero (Microsoft's DM_GETDEFID: "Otherwise, the return value is zero").
        if getattr(win, "dlg_ended", False):
            return 0
        found = getattr(win, "def_id", 0)
        if not found:
            for child in win.children:
                c = windows(emu).get(child)
                if c and send(emu, child, WM_GETDLGCODE, 0, 0) & DLGC_DEFPUSHBUTTON:
                    found = c.menu
                    break
        return (DC_HASDEFID << 16) | (found or 1) & 0xFFFF  # IDOK
    if msg == DM_SETDEFID:
        win.def_id = wparam
        return 1
    if msg == WM_GETFONT:
        return getattr(win, "font", 0)
    if msg in (WM_PAINT, WM_ERASEBKGND):
        return default_proc(emu, hwnd, msg, wparam, lparam)
    return default_proc(emu, hwnd, msg, wparam, lparam)


@api("EnumWindows", 2)
def EnumWindows(emu, proc, lparam):
    """Call proc(hwnd, lparam) for each top-level window, until it returns FALSE."""
    for hwnd in [h for h, w in windows(emu).items() if not w.style & WS_CHILD]:
        if hwnd in windows(emu) and not emu.call(proc, hwnd, lparam):
            break
    return 1


@api("GetTopWindow", 1)
def GetTopWindow(emu, hwnd):
    """The first child of hwnd (or of the desktop: the first top-level window)."""
    ws = windows(emu)
    if hwnd == 0:
        return next((h for h, w in ws.items() if not w.style & WS_CHILD), 0)
    win = ws.get(hwnd)
    return win.children[0] if win and win.children else 0


@api("NotifyWinEvent", 4)
def NotifyWinEvent(emu, event, hwnd, object_id, child_id):
    """Tells the programs that asked with SetWinEventHook, such as a screen reader. This machine has none."""


@api("SetLayeredWindowAttributes", 4)
def SetLayeredWindowAttributes(emu, hwnd, color_key, alpha, flags):
    """How see-through a window is. Nothing here mixes a window with what is behind it, so it is only kept."""
    if hwnd not in windows(emu):
        emu.last_error = 1400  # ERROR_INVALID_WINDOW_HANDLE
        return 0
    emu.state.setdefault("layered_windows", {})[hwnd] = color_key, alpha & 0xFF, flags
    return 1


SPI_GETWORKAREA, SPI_GETSCREENSAVERRUNNING = 0x30, 0x72


@api("SystemParametersInfoA", 4)
def SystemParametersInfoA(emu, action, param, p, flags):
    if action == SPI_GETWORKAREA:
        _rect(emu, p, 0, 0, *SCREEN)
        return 1
    if p and action == SPI_GETSCREENSAVERRUNNING:  # a BOOL: this machine never runs one
        emu.put_u32(p, 0)
        return 1
    if p and action == 0x29:  # SPI_GETNONCLIENTMETRICS: zeros, after the size the caller set
        size = emu.u32(p)
        emu.write(p + 4, bytes(max(size - 4, 0)))
        return 1
    emu.events.append(("SystemParametersInfoA", action))
    return 0


# The one display: the whole screen, the work area SPI_GETWORKAREA gives. Windows 98 and 2000 and later.
PRIMARY_MONITOR = 0x00010001
MONITORINFOF_PRIMARY = 1


@api("EnumDisplayMonitors", 4)
def EnumDisplayMonitors(emu, hdc, clip, proc, data):
    """Calls proc(monitor, hdc, rect, data) for the one display, with its rectangle, until it returns FALSE."""
    rect = emu.alloc(16)
    _rect(emu, rect, 0, 0, *SCREEN)
    emu.call(proc, PRIMARY_MONITOR, hdc, rect, data)
    return 1


@api("MonitorFromWindow", 2)
def MonitorFromWindow(emu, hwnd, flags):
    return PRIMARY_MONITOR


@api("MonitorFromPoint", 3)
def MonitorFromPoint(emu, x, y, flags):
    """The display, for a point on it or with MONITOR_DEFAULTTOPRIMARY (1) or MONITOR_DEFAULTTONEAREST (2);
    otherwise 0."""
    x, y = struct.unpack("<ii", struct.pack("<II", x, y))
    on = 0 <= x < SCREEN[0] and 0 <= y < SCREEN[1]
    return PRIMARY_MONITOR if on or flags in (1, 2) else 0


@api("MonitorFromRect", 2)
def MonitorFromRect(emu, p, flags):
    left, top, right, bottom = struct.unpack("<4i", emu.read(p, 16))
    overlaps = left < SCREEN[0] and top < SCREEN[1] and right > 0 and bottom > 0
    return PRIMARY_MONITOR if overlaps or flags in (1, 2) else 0


def _get_monitor_info(wide: bool):
    def handler(emu, monitor, p):
        """MONITORINFO (cbSize 40) or MONITORINFOEX (72 with an A device name, 104 with a W one): the display's
        rectangle and work area, MONITORINFOF_PRIMARY, and the device name \\\\.\\DISPLAY1."""
        if monitor != PRIMARY_MONITOR:
            return 0
        size = emu.u32(p)
        emu.write(p + 4, struct.pack("<4i4iI", 0, 0, *SCREEN, 0, 0, *SCREEN, MONITORINFOF_PRIMARY))
        if size >= 72:
            name = "\\\\.\\DISPLAY1"
            emu.write(p + 40, (name.encode("utf-16-le") + b"\0\0") if wide else (name.encode("ascii") + b"\0"))
        return 1
    return handler


HANDLERS["GetMonitorInfoA"] = (_get_monitor_info(False), 2)
HANDLERS["GetMonitorInfoW"] = (_get_monitor_info(True), 2)


# ----- UXTHEME, Windows XP's visual styles ------------------------------------------------------------------
# Windows XP and later, with the Windows Classic theme selected: no theme is active, so OpenThemeData gives no
# theme and a program draws its controls the classic way. The functions that take a theme handle fail with
# E_HANDLE, since there are none; the system ones that take NULL for the theme give the system's own values.

E_HANDLE = 0x80070006
E_FAIL = 0x80004005
STAP_ALLOW_NONCLIENT, STAP_ALLOW_CONTROLS = 1, 2


def _no_theme(arguments: int):
    return (lambda emu, *args: E_HANDLE, arguments)


def _set_theme_app_properties(emu, flags):
    emu.state["theme_app_properties"] = flags
    return 0


UXTHEME_FUNCTIONS = {
    "IsThemeActive": (lambda emu: 0, 0),
    "IsAppThemed": (lambda emu: 0, 0),
    "OpenThemeData": (lambda emu, hwnd, classes: 0, 2),
    "CloseThemeData": (lambda emu, theme: 0, 1),
    "GetWindowTheme": (lambda emu, hwnd: 0, 1),
    "SetWindowTheme": (lambda emu, hwnd, app, ids: 0, 3),
    "EnableThemeDialogTexture": (lambda emu, hwnd, flags: 0, 2),
    "EnableTheming": (lambda emu, enable: 0, 1),
    "GetThemeAppProperties": (lambda emu: emu.state.get("theme_app_properties",
                                                        STAP_ALLOW_NONCLIENT | STAP_ALLOW_CONTROLS), 0),
    "SetThemeAppProperties": (_set_theme_app_properties, 1),
    "GetCurrentThemeName": (lambda emu, name, n, color, m, size, k: E_FAIL, 6),
    "GetThemeDocumentationProperty": (lambda emu, theme, name, value, n: E_FAIL, 4),
    # With a NULL theme these give the system's colours, brushes and sizes.
    "GetThemeSysColor": (lambda emu, theme, index: HANDLERS["GetSysColor"][0](emu, index), 2),
    "GetThemeSysColorBrush": (lambda emu, theme, index: HANDLERS["GetSysColorBrush"][0](emu, index), 2),
    "GetThemeSysSize": (lambda emu, theme, index: HANDLERS["GetSystemMetrics"][0](emu, index), 2),
    "GetThemeSysBool": (lambda emu, theme, index: 0, 2),
    "GetThemeSysFont": _no_theme(3), "GetThemeSysInt": _no_theme(3), "GetThemeSysString": _no_theme(4),
    "DrawThemeBackground": _no_theme(6), "DrawThemeEdge": _no_theme(8), "DrawThemeText": _no_theme(9),
    "DrawThemeIcon": _no_theme(7), "DrawThemeParentBackground": _no_theme(3),
    "GetThemeBackgroundContentRect": _no_theme(6), "GetThemeBackgroundExtent": _no_theme(6),
    "GetThemePartSize": _no_theme(7), "GetThemeTextExtent": _no_theme(9), "GetThemeTextMetrics": _no_theme(5),
    "GetThemeBackgroundRegion": _no_theme(6), "HitTestThemeBackground": _no_theme(10),
    "IsThemePartDefined": (lambda emu, theme, part, state: 0, 3),
    "IsThemeBackgroundPartiallyTransparent": (lambda emu, theme, part, state: 0, 3),
    "GetThemeColor": _no_theme(5), "GetThemeMetric": _no_theme(6), "GetThemeString": _no_theme(6),
    "GetThemeBool": _no_theme(5), "GetThemeInt": _no_theme(5), "GetThemeEnumValue": _no_theme(5),
    "GetThemePosition": _no_theme(5), "GetThemeFont": _no_theme(6), "GetThemeRect": _no_theme(5),
    "GetThemeMargins": _no_theme(7), "GetThemeIntList": _no_theme(5), "GetThemePropertyOrigin": _no_theme(5),
    "GetThemeFilename": _no_theme(6),
}
FAKE_MODULES["UXTHEME.DLL"] = UXTHEME_FUNCTIONS
FAKE_MODULE_FIRST_IN["UXTHEME.DLL"] = (5, 1)


def _dwm_is_composition_enabled(emu, p_enabled):
    """FALSE: the Desktop Window Manager doesn't compose the desktop, as on Windows 7 with the Windows Classic theme
    that UxTheme gives."""
    emu.put_u32(p_enabled, 0)
    return 0  # S_OK


# The Desktop Window Manager's library (DWMAPI.DLL), Windows Vista and later. Its other functions aren't modelled, so
# a program that looks one up stops with its name.
FAKE_MODULES["DWMAPI.DLL"] = {"DwmIsCompositionEnabled": (_dwm_is_composition_enabled, 1)}
FAKE_MODULE_FIRST_IN["DWMAPI.DLL"] = (6, 0)


@api("wvsprintfA", 3)
def wvsprintfA(emu, buf, fmt, args):
    text = _format(emu, emu.cstr(fmt), args)
    emu.write(buf, text + b"\0")
    return len(text)


@api("MapWindowPoints", 4)
def MapWindowPoints(emu, src, dst, p, count):
    sx, sy = _screen_origin(emu, src) if src else (0, 0)
    dx, dy = _screen_origin(emu, dst) if dst else (0, 0)
    for i in range(count):
        px, py = struct.unpack("<2i", emu.read(p + 8 * i, 8))
        emu.write(p + 8 * i, struct.pack("<2i", px + sx - dx, py + sy - dy))
    return ((sx - dx) & 0xFFFF) | (((sy - dy) & 0xFFFF) << 16)


@api("SetRectEmpty", 1)
def SetRectEmpty(emu, p):
    emu.write(p, bytes(16))
    return 1


def _props(emu, hwnd) -> dict:
    return emu.state.setdefault("window_props", {}).setdefault(hwnd, {})


@api("SetPropA", 3)
def SetPropA(emu, hwnd, name, value):
    _props(emu, hwnd)[name if name < 0x10000 else emu.cstr(name)] = value
    return 1


@api("GetPropA", 2)
def GetPropA(emu, hwnd, name):
    return _props(emu, hwnd).get(name if name < 0x10000 else emu.cstr(name), 0)


@api("RemovePropA", 2)
def RemovePropA(emu, hwnd, name):
    return _props(emu, hwnd).pop(name if name < 0x10000 else emu.cstr(name), 0)


@api("GetWindowTextLengthA", 1)
def GetWindowTextLengthA(emu, hwnd):
    return send(emu, hwnd, 0x000E)  # WM_GETTEXTLENGTH


def _case_char(ch: str, upper: bool) -> str:
    """Windows maps a character to one character: one with no single partner (ß, whose capital is SS) stays."""
    mapped = ch.upper() if upper else ch.lower()
    return mapped if len(mapped) == 1 else ch


def _case_bytes(data: bytes, upper: bool) -> bytes:
    """Code page 1252 text in the other case, byte for byte. The bytes the code page leaves undefined stay. So does ƒ:
    its capital, U+0191, best-fits back to 0x83 (Microsoft's bestfit1252.txt). 🟡 So does µ, whose capital U+039C has
    no best fit; that holds if Windows' casing table leaves µ alone. ORGCHART.EXE calls neither CharUpperA nor
    CharLowerA."""
    out = bytearray(data)
    for i, b in enumerate(data):
        try:
            out[i:i + 1] = _case_char(bytes([b]).decode("cp1252"), upper).encode("cp1252")
        except UnicodeError:
            pass
    return bytes(out)


def _case(emu, p, upper: bool):
    if p < 0x10000:  # a single character in the low word
        return (p & ~0xFF) | _case_bytes(bytes([p & 0xFF]), upper)[0]
    emu.write(p, _case_bytes(emu.cstr(p), upper))
    return p


# These catch an access violation and return NULL with ERROR_INVALID_PARAMETER (Wine's CharLowerA, kernelbase/string.c).
@api("CharUpperA", 1)
@catches_faults(87)
def CharUpperA(emu, p):
    return _case(emu, p, True)


@api("CharLowerA", 1)
@catches_faults(87)
def CharLowerA(emu, p):
    return _case(emu, p, False)


@api("IsCharAlphaA", 1)
def IsCharAlphaA(emu, ch):
    return 1 if bytes([ch & 0xFF]).decode("cp1252", "replace").isalpha() else 0


const("ShowOwnedPopups", 2, 1)
const("ShowCursor", 1, 0)
const("SetCursorPos", 2, 1)
@api("GetAsyncKeyState", 1)
def GetAsyncKeyState(emu, key):
    """Whether the key is down now, as the keyboard has it (not as the program's messages have it so far)."""
    return 0x8000 if key & 0xFF in emu.state.get("async_keys", emu.state.get("keys_down", ())) else 0
const("SetMenuItemBitmaps", 5, 1)


@api("AdjustWindowRectEx", 4)
def AdjustWindowRectEx(emu, p, style, menu, exstyle):
    """The window rectangle around a client rectangle: the frame, caption, menu bar and client edge (not the
    scroll bars), as Windows works it out."""
    l, t, r, b = struct.unpack("<4i", emu.read(p, 16))
    nl, nt, nr, nb = frame_insets(style, exstyle, bool(menu), scroll_bars=False)
    emu.write(p, struct.pack("<4i", l - nl, t - nt, r + nr, b + nb))
    return 1


@api("AdjustWindowRect", 3)
def AdjustWindowRect(emu, p, style, menu):
    return AdjustWindowRectEx(emu, p, style, menu, 0)


@api("MapDialogRect", 2)
def MapDialogRect(emu, hwnd, p):
    """Dialog units to pixels, for an 8-point MS Sans Serif dialog font (base units 6 by 13)."""
    left, top, right, bottom = struct.unpack("<4i", emu.read(p, 16))
    emu.write(p, struct.pack("<4i", left * 6 // 4, top * 13 // 8, right * 6 // 4, bottom * 13 // 8))
    return 1


def _defer(emu):
    return emu.state.setdefault("defer_next", 0x00D00000)


@api("BeginDeferWindowPos", 1)
def BeginDeferWindowPos(emu, count):
    return _defer(emu)


@api("DeferWindowPos", 8)
def DeferWindowPos(emu, info, hwnd, after, x, y, w, h, flags):
    HANDLERS["SetWindowPos"][0](emu, hwnd, after, x, y, w, h, flags)
    return info


const("EndDeferWindowPos", 1, 1)


# ----- DrawText ------------------------------------------------------------------------------------------------
DT_CENTER, DT_RIGHT, DT_VCENTER, DT_BOTTOM = 0x1, 0x2, 0x4, 0x8
DT_WORDBREAK, DT_SINGLELINE, DT_EXPANDTABS, DT_TABSTOP = 0x10, 0x20, 0x40, 0x80
DT_NOCLIP, DT_EXTERNALLEADING, DT_CALCRECT, DT_NOPREFIX = 0x100, 0x200, 0x400, 0x800
DT_PATH_ELLIPSIS, DT_END_ELLIPSIS, DT_MODIFYSTRING, DT_WORD_ELLIPSIS = 0x4000, 0x8000, 0x10000, 0x40000
DT_HIDEPREFIX, DT_PREFIXONLY = 0x100000, 0x200000


def _strip_prefix(text: str):
    """Remove '&' prefixes ('&&' is one '&'). Returns the text and the index of the underlined character."""
    out, underline, i = [], -1, 0
    while i < len(text):
        if text[i] == "&" and i + 1 < len(text):
            if text[i + 1] != "&" and underline < 0:
                underline = len(out)
            out.append(text[i + 1])
            i += 2
            continue
        if text[i] != "&":
            out.append(text[i])
        i += 1
    return "".join(out), underline


def draw_text(emu, hdc: int, text: str, p_rect: int, flags: int, tab_length: int = 0, left_margin: int = 0,
              right_margin: int = 0):
    """DrawText's layout: the lines, broken at line ends and (DT_WORDBREAK) between words to fit the rectangle,
    each placed by DT_CENTER/DT_RIGHT and DT_VCENTER/DT_BOTTOM, measured with the DC's font. Draws them with
    TextOut, or with DT_CALCRECT only sizes the rectangle. Returns (height, text drawn)."""
    from . import fonts, gdi32

    left, top, right, bottom = struct.unpack("<4i", emu.read(p_rect, 16))
    left += left_margin
    right -= right_margin
    f, m = gdi32._face_metrics(gdi32._font(emu, hdc))
    d = gdi32.dc(emu, hdc)
    extra = d.char_extra if d else 0
    line_height = m.height + (m.external_leading if flags & DT_EXTERNALLEADING else 0)
    tab = (tab_length or 8) * m.ave_width if flags & DT_TABSTOP == 0 else ((flags >> 8) & 0xFF) * m.ave_width

    def width(t: str) -> int:
        return fonts.text_width(f, m, t.encode("cp1252", "replace"), extra)

    def expand(t: str) -> str:
        if flags & DT_EXPANDTABS and "\t" in t:
            out = ""
            for ch in t:
                if ch == "\t":
                    w = width(out)
                    target = (w // tab + 1) * tab if tab else w
                    while width(out) < target:
                        out += " "
                else:
                    out += ch
            return out
        return t

    underline = -1
    shown = text
    if not flags & DT_NOPREFIX:
        shown, underline = _strip_prefix(text)
    paragraphs = [shown.replace("\r\n", " ").replace("\r", " ").replace("\n", " ")] if flags & DT_SINGLELINE \
        else shown.replace("\r\n", "\n").replace("\r", "\n").split("\n")
    lines = []
    limit = right - left
    for para in paragraphs:
        para = expand(para)
        if not flags & DT_WORDBREAK or flags & DT_SINGLELINE:
            lines.append(para)
            continue
        current = ""
        for word in para.split(" "):
            candidate = word if not current else current + " " + word
            if current and width(candidate) > limit:
                lines.append(current)
                current = word
            else:
                current = candidate
        lines.append(current)
    if flags & (DT_END_ELLIPSIS | DT_WORD_ELLIPSIS | DT_PATH_ELLIPSIS):
        fitted = []
        for line in lines:
            if width(line) > limit:
                if flags & DT_PATH_ELLIPSIS and "\\" in line:
                    head, tail = line[:line.index("\\") + 1], line[line.rindex("\\"):]
                    while head and width(head + "..." + tail) > limit:
                        head = head[:-1]
                    line = head + "..." + tail
                else:
                    while line and width(line + "...") > limit:
                        line = line[:-1]
                    line += "..."
            fitted.append(line)
        if flags & DT_MODIFYSTRING and len(fitted) == 1:
            emu.state["drawtext_modified"] = fitted[0]
        lines = fitted
    widest = max((width(line) for line in lines), default=0)
    height = line_height * len(lines)
    if flags & DT_CALCRECT:
        new_right = left + widest + right_margin
        new_bottom = top + height
        emu.write(p_rect + 8, struct.pack("<2i", new_right, new_bottom))
        return height, lines
    y = top
    if flags & DT_SINGLELINE:
        if flags & DT_VCENTER:
            y = top + (bottom - top - line_height) // 2
        elif flags & DT_BOTTOM:
            y = bottom - line_height
    if flags & DT_PREFIXONLY:
        return height, lines
    for line in lines:
        w = width(line)
        x = left + (limit - w) // 2 if flags & DT_CENTER else right - w if flags & DT_RIGHT else left
        if line:
            gdi32._log(emu, "Text", hdc, (x, y), line.encode("cp1252", "replace"),
                       dict(gdi32._font(emu, hdc), colour=d.text_colour if d else 0, align=0))
        y += line_height
    if flags & DT_SINGLELINE and flags & (DT_VCENTER | DT_BOTTOM):
        return y - top, lines
    return height, lines


@api("DrawTextA", 5)
def DrawTextA(emu, hdc, p_text, n, p_rect, flags):
    return DrawTextExA(emu, hdc, p_text, n, p_rect, flags, 0)


@api("DrawTextExA", 6)
def DrawTextExA(emu, hdc, p_text, n, p_rect, flags, p_params):
    n = _signed(n)
    raw = emu.cstr(p_text) if n < 0 else emu.read(p_text, n) if n else b""
    tab, lm, rm = struct.unpack("<3i", emu.read(p_params + 4, 12)) if p_params else (0, 0, 0)
    height, _ = draw_text(emu, hdc, raw.decode("cp1252", "replace"), p_rect, flags, tab, lm, rm)
    if p_params:
        emu.put_u32(p_params + 16, len(raw))
    if flags & DT_MODIFYSTRING and "drawtext_modified" in emu.state:
        emu.write(p_text, emu.state.pop("drawtext_modified").encode("cp1252", "replace") + b"\0")
    return height & 0xFFFFFFFF


@api("DrawTextW", 5)
def DrawTextW(emu, hdc, p_text, n, p_rect, flags):
    return DrawTextExW(emu, hdc, p_text, n, p_rect, flags, 0)


@api("DrawTextExW", 6)
def DrawTextExW(emu, hdc, p_text, n, p_rect, flags, p_params):
    n = _signed(n)
    text = _wtext(emu, p_text) if n < 0 else emu.read(p_text, 2 * n).decode("utf-16-le", "replace") if n else ""
    tab, lm, rm = struct.unpack("<3i", emu.read(p_params + 4, 12)) if p_params else (0, 0, 0)
    height, _ = draw_text(emu, hdc, text, p_rect, flags, tab, lm, rm)
    if p_params:
        emu.put_u32(p_params + 16, len(text))
    if flags & DT_MODIFYSTRING and "drawtext_modified" in emu.state:
        emu.write(p_text, emu.state.pop("drawtext_modified").encode("utf-16-le") + b"\0\0")
    return height & 0xFFFFFFFF


# ----- finding and enumerating windows -------------------------------------------------------------------------


def _ansi(emu, p_wide: int) -> int:
    """A wide string's ANSI copy, for passing a W call on to its A twin. Ids (< 0x10000) pass through."""
    if p_wide < 0x10000:
        return p_wide
    return emu.alloc_bytes(ansi_bytes(emu, _wtext(emu, p_wide)) + b"\0")


def ansi_bytes(emu, text: str) -> bytes:
    """Text in the machine's ANSI code page, as WideCharToMultiByte(CP_ACP) gives it."""
    from . import codepages

    cp = codepages.ansi(emu)
    return text.encode("cp1252", "replace") if cp == 1252 else codepages.encode(text, cp)[0]


def ansi_text(emu, data: bytes) -> str:
    """ANSI bytes in the machine's code page as text, as MultiByteToWideChar(CP_ACP) gives it."""
    from . import codepages

    cp = codepages.ansi(emu)
    return data.decode("cp1252", "replace") if cp == 1252 else codepages.decode(data, cp)


def _matches(emu, win: Window, cls: Optional[str], title: Optional[bytes]) -> bool:
    return (cls is None or win.cls.name == cls) and (title is None or win.text == title)


def _find_window(emu, parent: int, after: int, cls_ptr: int, title_ptr: int) -> int:
    ws = windows(emu)
    cls = _class_name(emu, cls_ptr) if cls_ptr else None
    title = emu.cstr(title_ptr) if title_ptr else None
    if parent in (0, GetDesktopWindow(emu)):
        candidates = [h for h, w in ws.items() if not w.style & WS_CHILD]
    else:
        candidates = list(ws[parent].children) if parent in ws else []
    if after in candidates:
        candidates = candidates[candidates.index(after) + 1:]
    return next((h for h in candidates if _matches(emu, ws[h], cls, title)), 0)


@api("FindWindowA", 2)
def FindWindowA(emu, cls, title):
    return _find_window(emu, 0, 0, cls, title)


@api("FindWindowW", 2)
def FindWindowW(emu, cls, title):
    return _find_window(emu, 0, 0, _ansi(emu, cls) if cls else 0, _ansi(emu, title) if title else 0)


@api("FindWindowExA", 4)
def FindWindowExA(emu, parent, after, cls, title):
    return _find_window(emu, parent, after, cls, title)


@api("IsChild", 2)
def IsChild(emu, parent, hwnd):
    ws = windows(emu)
    win = ws.get(hwnd)
    while win is not None and win.style & WS_CHILD:
        if win.parent == parent:
            return 1
        win = ws.get(win.parent)
    return 0


@api("EnumChildWindows", 3)
def EnumChildWindows(emu, parent, proc, lparam):
    """Every descendant of parent, depth first, until proc returns FALSE."""
    ws = windows(emu)

    def walk(hwnd) -> bool:
        for child in list(ws[hwnd].children if hwnd in ws else []):
            if child in ws and not emu.call(proc, child, lparam):
                return False
            if not walk(child):
                return False
        return True

    if parent in (0, GetDesktopWindow(emu)):
        return EnumWindows(emu, proc, lparam)
    walk(parent)
    return 1


@api("EnumThreadWindows", 3)
def EnumThreadWindows(emu, thread, proc, lparam):
    return EnumWindows(emu, proc, lparam)  # one thread: its top-level windows are all of them




@api("GetWindowThreadProcessId", 2)
def GetWindowThreadProcessId(emu, hwnd, p_pid):
    """The thread that made the window, and its process."""
    win = windows(emu).get(hwnd)
    if win is None:
        emu.last_error = 1400  # ERROR_INVALID_WINDOW_HANDLE
        return 0
    if p_pid:
        emu.put_u32(p_pid, win.process)
    return _window_thread(emu, hwnd)


@api("ChildWindowFromPoint", 3)
def ChildWindowFromPoint(emu, parent, x, y):
    ws = windows(emu)
    win = ws.get(parent)
    if win is None:
        return 0
    x, y = _signed(x), _signed(y)
    cw, ch = win.client_size
    if not (0 <= x < cw and 0 <= y < ch):
        return 0
    for child in win.children:
        c = ws[child]
        if c.rect[0] <= x < c.rect[0] + c.rect[2] and c.rect[1] <= y < c.rect[1] + c.rect[3]:
            return child
    return parent


@api("WindowFromDC", 1)
def WindowFromDC(emu, hdc):
    from . import gdi32

    d = gdi32.dc(emu, hdc)
    return getattr(d, "hwnd", 0) if d else 0


@api("IsZoomed", 1)
def IsZoomed(emu, hwnd):
    win = windows(emu).get(hwnd)
    return 1 if win and win.style & 0x01000000 else 0  # WS_MAXIMIZE


@api("OpenIcon", 1)
def OpenIcon(emu, hwnd):
    win = windows(emu).get(hwnd)
    if win:
        win.style &= ~0x20000000  # WS_MINIMIZE
    return 1 if win else 0


@api("SetParent", 2)
def SetParent(emu, hwnd, parent):
    ws = windows(emu)
    win = ws.get(hwnd)
    if win is None:
        return 0
    old = win.parent
    if old in ws and hwnd in ws[old].children:
        ws[old].children.remove(hwnd)
    win.parent = parent
    if parent in ws:
        ws[parent].children.append(hwnd)
    return old or GetDesktopWindow(emu)


@api("SetWindowPlacement", 2)
def SetWindowPlacement(emu, hwnd, p):
    # WINDOWPLACEMENT: length, flags, showCmd, ptMin, ptMax, rcNormal
    show = emu.u32(p + 8)
    l, t, r, b = struct.unpack("<4i", emu.read(p + 28, 16))
    MoveWindow(emu, hwnd, l, t, r - l, b - t, 0)
    ShowWindow(emu, hwnd, show)
    return 1


def _regions(emu) -> dict:
    return _state(emu).setdefault("window_regions", {})


@api("SetWindowRgn", 3)
def SetWindowRgn(emu, hwnd, rgn, redraw):
    _regions(emu)[hwnd] = rgn
    return 1


@api("GetWindowRgn", 2)
def GetWindowRgn(emu, hwnd, rgn):
    return 0 if hwnd not in _regions(emu) else 3  # ERROR (no region) / COMPLEXREGION


# ----- window classes and the W calls ---------------------------------------------------------------------------
GCL_MENUNAME, GCL_HBRBACKGROUND, GCL_HCURSOR, GCL_HICON, GCL_HMODULE = -8, -10, -12, -14, -16
GCL_CBWNDEXTRA, GCL_CBCLSEXTRA, GCL_WNDPROC, GCL_STYLE, GCW_ATOM = -18, -20, -24, -26, -32


def _class_field(cls: WindowClass, index: int) -> int:
    return {GCL_MENUNAME: cls.menu_name, GCL_HBRBACKGROUND: getattr(cls, "brush", 0),
            GCL_HCURSOR: getattr(cls, "cursor", 0), GCL_HICON: getattr(cls, "icon", 0),
            GCL_HMODULE: getattr(cls, "instance", 0), GCL_CBWNDEXTRA: cls.extra,
            GCL_CBCLSEXTRA: len(getattr(cls, "class_extra", b"")), GCL_WNDPROC: cls.wndproc, GCL_STYLE: cls.style,
            GCW_ATOM: getattr(cls, "atom", 0)}.get(index, 0)


@api("GetClassLongA", 2)
def GetClassLongA(emu, hwnd, index):
    win = windows(emu).get(hwnd)
    if win is None:
        return 0
    index = _signed(index)
    if index >= 0:
        extra = _class_extra(win)
        return struct.unpack_from("<I", extra, index)[0] if index + 4 <= len(extra) else 0
    return _class_field(win.cls, index)


@api("SetClassLongA", 3)
def SetClassLongA(emu, hwnd, index, value):
    win = windows(emu).get(hwnd)
    if win is None:
        return 0
    index = _signed(index)
    old = GetClassLongA(emu, hwnd, index & 0xFFFFFFFF)
    cls = win.cls
    if index >= 0:
        extra = _class_extra(win)
        if index + 4 <= len(extra):
            struct.pack_into("<I", extra, index, value)
    elif index == GCL_WNDPROC:
        cls.wndproc = value
    elif index == GCL_STYLE:
        cls.style = value
    elif index == GCL_MENUNAME:
        cls.menu_name = value
    else:
        name = {GCL_HBRBACKGROUND: "brush", GCL_HCURSOR: "cursor", GCL_HICON: "icon", GCL_HMODULE: "instance"}.get(index)
        if name:
            setattr(cls, name, value)
    return old


def _long_ptr(get, set_, extra_bytes):
    """GetWindowLongPtr and SetWindowLongPtr, or the class's, which only 64-bit USER32 has as functions of their own:
    the extra bytes are read and written 8 at a time, and the fields are those of the 32-bit functions."""

    def get_ptr(emu, hwnd, index):
        hwnd, index = hwnd & 0xFFFFFFFF, _signed(index & 0xFFFFFFFF)
        win = windows(emu).get(hwnd)
        if win is None or index < 0:
            return get(emu, hwnd, index & 0xFFFFFFFF)
        extra = extra_bytes(win)
        return struct.unpack_from("<Q", extra, index)[0] if index + 8 <= len(extra) else 0

    def set_ptr(emu, hwnd, index, value):
        hwnd, index = hwnd & 0xFFFFFFFF, _signed(index & 0xFFFFFFFF)
        win = windows(emu).get(hwnd)
        if win is None or index < 0:
            return set_(emu, hwnd, index & 0xFFFFFFFF, value)
        extra = extra_bytes(win)
        if index + 8 > len(extra):
            return 0
        old = struct.unpack_from("<Q", extra, index)[0]
        struct.pack_into("<Q", extra, index, value)
        return old

    return get_ptr, set_ptr


def _class_extra(win) -> bytearray:
    return win.cls.__dict__.setdefault("class_extra", bytearray(64))


for _kind, _functions in (("Window", _long_ptr(GetWindowLongA, SetWindowLongA, lambda win: win.extra)),
                          ("Class", _long_ptr(GetClassLongA, SetClassLongA, _class_extra))):
    for _letter in "AW":
        api64(f"Get{_kind}LongPtr{_letter}", 2)(_functions[0])
        api64(f"Set{_kind}LongPtr{_letter}", 3)(_functions[1])


@api("RegisterClassW", 1)
def RegisterClassW(emu, p):
    style, proc, cls_extra, wnd_extra, inst, icon, cursor, brush, menu, name = emu.unpack("IPii6P", p)
    atom = _register(emu, name if name < 0x10000 else _ansi(emu, name), proc, wnd_extra, style,
                     menu if menu < 0x10000 else _ansi(emu, menu), inst)
    cls = _state(emu)["classes"][_class_name(emu, atom)]
    cls.unicode = True  # type: ignore[attr-defined]
    return atom


@api("RegisterClassExW", 1)
def RegisterClassExW(emu, p):
    """WNDCLASSEXW: RegisterClassW's fields after cbSize, then the small icon."""
    size, style, proc, cls_extra, wnd_extra, inst, icon, cursor, brush, menu, name, small = emu.unpack(
        "IIPii7P", p)
    atom = _register(emu, name if name < 0x10000 else _ansi(emu, name), proc, wnd_extra, style,
                     menu if menu < 0x10000 else _ansi(emu, menu), inst)
    cls = _state(emu)["classes"][_class_name(emu, atom)]
    cls.unicode = True  # type: ignore[attr-defined]
    return atom


@api("UnregisterClassW", 2)
def UnregisterClassW(emu, name, inst):
    return 1


@api("GetClassInfoW", 3)
def GetClassInfoW(emu, inst, name, p):
    """GetClassInfoA's answer, with lpszClassName the caller's own (wide) name, as Wine's GetClassInfoExW sets
    it."""
    if not GetClassInfoA(emu, inst, _ansi(emu, name), p):
        return 0
    emu.put_ptr(p + emu.arch.layout("IPii6P").size - emu.pointer_size, name)
    return 1


def _get_class_info_ex(wide: bool):
    def handler(emu, inst, name, p):
        """WNDCLASSEX: GetClassInfo's fields after cbSize, then no small icon. Returns the class's atom."""
        key = (_ansi(emu, name) if name >= 0x10000 else name) if wide else name
        cls = _state(emu)["classes"].get(_class_name(emu, key))
        if cls is None:
            emu.last_error = 1411  # ERROR_CLASS_DOES_NOT_EXIST
            return 0
        emu.write(p + 4, struct.pack("<11I", cls.style, class_wndproc(emu, cls), 0, cls.extra, inst, 0, 0, 0,
                                     cls.menu_name, name, 0))
        return getattr(cls, "atom", 0) or 0xC000
    return handler


HANDLERS["GetClassInfoExA"] = (_get_class_info_ex(False), 3)
HANDLERS["GetClassInfoExW"] = (_get_class_info_ex(True), 3)


@api("GetClassNameW", 3)
def GetClassNameW(emu, hwnd, buf, size):
    win = windows(emu).get(hwnd)
    text = (win.cls.name if win else "")[: max(size, 1) - 1]
    if size:
        emu.write(buf, text.encode("utf-16-le") + b"\0\0")
    return len(text)


@api("CreateWindowExW", 12)
def CreateWindowExW(emu, exstyle, cls, name, style, x, y, w, h, parent, menu, inst, param):
    hwnd = create_window(emu, exstyle, _ansi(emu, cls), _ansi(emu, name) if name else 0, style, x, y, w, h,
                         parent, menu, inst, param)
    if hwnd:
        windows(emu)[hwnd].unicode = True  # type: ignore[attr-defined]
    return hwnd


@api("IsWindowUnicode", 1)
def IsWindowUnicode(emu, hwnd):
    win = windows(emu).get(hwnd)
    return 1 if win is not None and (getattr(win, "unicode", False) or getattr(win.cls, "unicode", False)) else 0


@api("GetWindowTextW", 3)
def GetWindowTextW(emu, hwnd, buf, size):
    if size <= 0:
        return 0
    ansi = emu.alloc(size * 2 + 1)
    GetWindowTextA(emu, hwnd, ansi, size * 2 + 1)
    text = ansi_text(emu, emu.cstr(ansi))[: size - 1]
    emu.write(buf, text.encode("utf-16-le") + b"\0\0")
    return len(text)


@api("SetWindowTextW", 2)
def SetWindowTextW(emu, hwnd, text):
    return SetWindowTextA(emu, hwnd, _ansi(emu, text) if text else 0)


for _w, _a in (("DefWindowProcW", "DefWindowProcA"), ("SendMessageW", "SendMessageA"),
               ("PostMessageW", "PostMessageA"), ("PeekMessageW", "PeekMessageA"), ("GetMessageW", "GetMessageA"),
               ("DispatchMessageW", "DispatchMessageA"), ("GetWindowLongW", "GetWindowLongA"),
               ("SetWindowLongW", "SetWindowLongA"), ("CallWindowProcW", "CallWindowProcA"),
               ("SendNotifyMessageW", "SendNotifyMessageA"), ("SendMessageTimeoutW", "SendMessageTimeoutA")):
    HANDLERS[_w] = HANDLERS[_a]


@api("MessageBoxW", 4)
def MessageBoxW(emu, hwnd, text, caption, flags):
    return HANDLERS["MessageBoxA"][0](emu, hwnd, _ansi(emu, text) if text else 0, _ansi(emu, caption) if caption else 0, flags)


@api("DialogBoxParamW", 5)
def DialogBoxParamW(emu, inst, template, parent, proc, param):
    return DialogBoxParamA(emu, inst, _ansi(emu, template), parent, proc, param)


@api("WinHelpW", 4)
def WinHelpW(emu, hwnd, path, command, data):
    emu.events.append(("WinHelp", _wtext(emu, path) if path else "", command, data))
    return 1


@api("wsprintfW", None)
def wsprintfW(emu, argp):
    """wsprintfA's formats over wide strings: %s takes a wide string, %hs a narrow one."""
    buf, fmt = emu.pointers(argp, 2)
    text = _format_wide(emu, _wtext(emu, fmt), argp + 2 * emu.pointer_size)
    emu.write(buf, text.encode("utf-16-le") + b"\0\0")
    return len(text)


@api("wvsprintfW", 3)
def wvsprintfW(emu, buf, fmt, args):
    text = _format_wide(emu, _wtext(emu, fmt), args)
    emu.write(buf, text.encode("utf-16-le") + b"\0\0")
    return len(text)


def _format_wide(emu, fmt: str, argp: int) -> str:
    out, i = [], 0
    while i < len(fmt):
        if fmt[i] != "%":
            out.append(fmt[i])
            i += 1
            continue
        m = re.match(r"%([-#0]*)(\d*)(?:\.(\d+))?([lhw]?)([dsicuxX%])", fmt[i:])
        if not m:
            out.append(fmt[i])
            i += 1
            continue
        flags, width, prec, size, conv = m.groups()
        i += m.end()
        if conv == "%":
            out.append("%")
            continue
        value = emu.ptr(argp)
        argp += emu.pointer_size
        if conv != "s":
            value &= 0xFFFFFFFF
        if conv == "s":
            text = (emu.cstr(value).decode("cp1252", "replace") if size == "h" else _wtext(emu, value)) if value else "(null)"
            text = text[:int(prec)] if prec else text
        elif conv == "c":
            text = chr(value & 0xFFFF)
        elif conv in "di":
            text = str(_signed(value))
        elif conv == "u":
            text = str(value)
        else:
            text = format(value, "x" if conv == "x" else "X")
            if prec:
                text = text.rjust(int(prec), "0")
        if width:
            text = text.ljust(int(width)) if "-" in flags else text.rjust(int(width), "0" if "0" in flags else " ")
        out.append(text)
    return "".join(out)


# ----- characters ------------------------------------------------------------------------------------------------


def _cp(ch: int) -> str:
    return bytes([ch & 0xFF]).decode("cp1252", "replace")


@api("CharPrevExA", 4)
def CharPrevExA(emu, code_page, start, p, flags):
    """The character before `p`, found by stepping with CharNextExA from `start`, since a trail byte can have a lead
    byte's value (as Windows NT's user32 and ReactOS do); `start` itself when `p` is at or before it, or the text
    ends first."""
    if p <= start:
        return start
    if not codepages_lead(emu, code_page):
        return p - 1
    at = start
    while at < p and emu.read(at, 1) != b"\0":
        nxt = CharNextExA(emu, code_page, at, 0)
        if nxt >= p:
            break
        at = nxt
    return at


def codepages_lead(emu, code_page: int) -> bool:
    """Whether the code page (CP_ACP the machine's) has lead bytes."""
    from . import codepages
    from .winapi import code_page as named

    return named(emu, code_page) in codepages.LEAD_BYTES


@api("CharPrevA", 2)
def CharPrevA(emu, start, p):
    return CharPrevExA(emu, 0, start, p, 0)


def _case_buffer(upper: bool, wide: bool):
    def fn(emu, p, n):
        if wide:
            text = emu.read(p, 2 * n).decode("utf-16-le", "surrogatepass")
            emu.write(p, "".join(_case_char(ch, upper) for ch in text).encode("utf-16-le", "surrogatepass"))
        else:
            emu.write(p, _case_bytes(bytes(emu.read(p, n)), upper))
        return n
    return fn


HANDLERS["CharUpperBuffA"] = (_case_buffer(True, False), 2)
HANDLERS["CharLowerBuffA"] = (_case_buffer(False, False), 2)
HANDLERS["CharUpperBuffW"] = (_case_buffer(True, True), 2)
HANDLERS["CharLowerBuffW"] = (_case_buffer(False, True), 2)


def _case_string(upper: bool):
    @catches_faults(87)
    def fn(emu, p):
        if p < 0x10000:  # a single character
            return ord(_case_char(chr(p), upper))
        text = _wtext(emu, p)
        emu.write(p, "".join(_case_char(ch, upper) for ch in text).encode("utf-16-le", "surrogatepass"))
        return p
    return fn


HANDLERS["CharUpperW"] = (_case_string(True), 1)
HANDLERS["CharLowerW"] = (_case_string(False), 1)


@api("IsCharAlphaW", 1)
def IsCharAlphaW(emu, ch):
    return 1 if chr(ch & 0xFFFF).isalpha() else 0


@api("IsCharAlphaNumericA", 1)
def IsCharAlphaNumericA(emu, ch):
    return 1 if _cp(ch).isalnum() else 0


@api("IsCharAlphaNumericW", 1)
def IsCharAlphaNumericW(emu, ch):
    return 1 if chr(ch & 0xFFFF).isalnum() else 0


# ----- keyboard ----------------------------------------------------------------------------------------------------
KEYBOARD_LAYOUT = 0x04090409  # US English


@api("GetKeyboardState", 1)
def GetKeyboardState(emu, p):
    state = bytearray(256)
    for key in emu.state.get("keys_down", ()):
        state[key & 0xFF] = 0x80
    emu.write(p, bytes(state))
    return 1


@api("SetKeyboardState", 1)
def SetKeyboardState(emu, p):
    data = emu.read(p, 256)
    emu.state["keys_down"] = {k for k in range(256) if data[k] & 0x80}
    return 1


const("GetKeyboardLayout", 1, KEYBOARD_LAYOUT)
const("ActivateKeyboardLayout", 2, KEYBOARD_LAYOUT)


@api("GetKeyboardLayoutList", 2)
def GetKeyboardLayoutList(emu, n, p):
    if n and p:
        emu.put_ptr(p, KEYBOARD_LAYOUT)
    return 1


# The US keyboard: virtual key <-> scan code, and character -> virtual key and shift state.
_SCAN = {0x08: 0x0E, 0x09: 0x0F, 0x0D: 0x1C, 0x10: 0x2A, 0x11: 0x1D, 0x12: 0x38, 0x1B: 0x01, 0x20: 0x39,
         0x21: 0x49, 0x22: 0x51, 0x23: 0x4F, 0x24: 0x47, 0x25: 0x4B, 0x26: 0x48, 0x27: 0x4D, 0x28: 0x50,
         0x2D: 0x52, 0x2E: 0x53}
_SCAN.update({0x30 + d: s for d, s in zip(range(10), (0x0B, 0x02, 0x03, 0x04, 0x05, 0x06, 0x07, 0x08, 0x09, 0x0A))})
_SCAN.update({ord(c): s for c, s in zip("QWERTYUIOP", range(0x10, 0x1A))})
_SCAN.update({ord(c): s for c, s in zip("ASDFGHJKL", range(0x1E, 0x27))})
_SCAN.update({ord(c): s for c, s in zip("ZXCVBNM", range(0x2C, 0x33))})
_SCAN.update({0x70 + k: s for k, s in enumerate((0x3B, 0x3C, 0x3D, 0x3E, 0x3F, 0x40, 0x41, 0x42, 0x43, 0x44, 0x57, 0x58))})
_SHIFTED = dict(zip(")!@#$%^&*(", "0123456789"))
_OEM = {";": 0xBA, "=": 0xBB, ",": 0xBC, "-": 0xBD, ".": 0xBE, "/": 0xBF, "`": 0xC0, "[": 0xDB, "\\": 0xDC,
        "]": 0xDD, "'": 0xDE}
_OEM_SHIFTED = {":": ";", "+": "=", "<": ",", "_": "-", ">": ".", "?": "/", "~": "`", "{": "[", "|": "\\",
                "}": "]", '"': "'"}


@api("MapVirtualKeyA", 2)
def MapVirtualKeyA(emu, code, kind):
    if kind == 0:  # virtual key -> scan code
        return _SCAN.get(code, 0)
    if kind == 1:  # scan code -> virtual key
        return next((vk for vk, sc in _SCAN.items() if sc == code), 0)
    if kind == 2:  # virtual key -> character
        if 0x41 <= code <= 0x5A or 0x30 <= code <= 0x39 or code == 0x20:
            return code
        return next((ord(c) for c, vk in _OEM.items() if vk == code), 0)
    return 0


@api("VkKeyScanA", 1)
def VkKeyScanA(emu, ch):
    c = chr(ch & 0xFF)
    if "a" <= c <= "z":
        return ord(c.upper())
    if "A" <= c <= "Z":
        return 0x100 | ord(c)
    if c.isdigit() or c == " ":
        return ord(c)
    if c in _SHIFTED:
        return 0x100 | ord(_SHIFTED[c])
    if c in _OEM:
        return _OEM[c]
    if c in _OEM_SHIFTED:
        return 0x100 | _OEM[_OEM_SHIFTED[c]]
    return {"\r": 0x0D, "\t": 0x09, "\b": 0x08, "\x1b": 0x1B}.get(c, 0xFFFF)


@api("VkKeyScanExA", 2)
def VkKeyScanExA(emu, ch, layout):
    """VkKeyScan for a given keyboard layout: the machine has the one."""
    return VkKeyScanA(emu, ch)


@api("RegisterHotKey", 4)
def RegisterHotKey(emu, hwnd, ident, modifiers, vk):
    """A hot key the thread is to be told of. "This function fails if the keystrokes specified for the hot key have
    already been registered by another hot key" (Microsoft's RegisterHotKey)."""
    keys = _state(emu).setdefault("hot_keys", {})
    if (modifiers, vk) in keys.values():
        emu.last_error = 1409  # ERROR_HOTKEY_ALREADY_REGISTERED
        return 0
    keys[(hwnd, ident)] = (modifiers, vk)
    return 1


@api("UnregisterHotKey", 2)
def UnregisterHotKey(emu, hwnd, ident):
    if _state(emu).setdefault("hot_keys", {}).pop((hwnd, ident), None) is None:
        emu.last_error = 1419  # ERROR_HOTKEY_NOT_REGISTERED
        return 0
    return 1


@api("ToAscii", 5)
def ToAscii(emu, vk, scan, p_state, p_char, flags):
    shift = bool(emu.read(p_state + 0x10, 1)[0] & 0x80) if p_state else False
    caps = bool(emu.read(p_state + 0x14, 1)[0] & 1) if p_state else False
    if 0x41 <= vk <= 0x5A:
        ch = chr(vk) if shift != caps else chr(vk).lower()
    elif 0x30 <= vk <= 0x39:
        ch = ")!@#$%^&*("[vk - 0x30] if shift else chr(vk)
    elif vk in (0x20, 0x0D, 0x09, 0x08, 0x1B):
        ch = chr(vk)
    else:
        base = next((c for c, v in _OEM.items() if v == vk), None)
        if base is None:
            return 0
        ch = next((s for s, b in _OEM_SHIFTED.items() if b == base), base) if shift else base
    emu.write(p_char, struct.pack("<H", ord(ch)))
    return 1


VK_SHIFT, VK_CONTROL, VK_MENU, VK_F10, VK_NUMPAD0 = 0x10, 0x11, 0x12, 0x79, 0x60
WM_KEYDOWN, WM_KEYUP, WM_CHAR, WM_SYSKEYDOWN, WM_SYSKEYUP, WM_SYSCHAR = 0x100, 0x101, 0x102, 0x104, 0x105, 0x106
WM_IME_CHAR = 0x0286


def key_event(emu, vk: int, up: bool, scan: int = 0) -> None:
    """A key going down or up, as the keyboard driver reports it: the asynchronous key state changes and the focus
    window gets WM_KEYDOWN/WM_KEYUP, or WM_SYSKEYDOWN/WM_SYSKEYUP while Alt is held (and for Alt and F10
    themselves). lParam holds the repeat count, scan code, Alt (bit 29), the previous state (bit 30) and the
    transition (bit 31). The thread's key state (GetKeyState) changes when the program takes the message."""
    down = emu.state.setdefault("async_keys", set(emu.state.get("keys_down", ())))
    vk &= 0xFF
    was_down = vk in down
    if not up:  # Alt or F10 pressed and let go with no other key between opens the menu bar
        emu.state["menu_key_alone"] = vk in (VK_MENU, VK_F10) and (not was_down or emu.state.get("menu_key_alone"))
    alt = VK_MENU in down or (vk == VK_MENU and not up)
    if up:
        down.discard(vk)
    else:
        down.add(vk)
    system = (alt and VK_CONTROL not in down) or vk == VK_F10
    lparam = 1 | ((scan or _SCAN.get(vk, 0)) << 16)
    if alt and not up or (up and vk == VK_MENU) or (up and VK_MENU in down):
        lparam |= 1 << 29
    if up:
        lparam |= 0xC0000000
    elif was_down:
        lparam |= 0x40000000
    msg = (WM_SYSKEYUP if up else WM_SYSKEYDOWN) if system else (WM_KEYUP if up else WM_KEYDOWN)
    st = _state(emu)
    target = st["focus"] or st.get("active") or 0
    st["queue"].append(KeyboardInput((target, msg, vk, lparam)))


@api("keybd_event", 4)
def keybd_event(emu, vk, scan, flags, extra):
    """A key press or release made by the program (key_event)."""
    key_event(emu, vk, bool(flags & 2), scan)  # KEYEVENTF_KEYUP
    return 0


def _char_of(emu, vk: int) -> int:
    """The character a key gives with the keyboard's state now, or 0 (ToAscii)."""
    down = emu.state.get("keys_down", set())
    shift = VK_SHIFT in down
    if VK_CONTROL in down and VK_MENU not in down and 0x41 <= vk <= 0x5A:
        return vk - 0x40  # Ctrl+letter: a control character
    if 0x41 <= vk <= 0x5A:
        return vk if shift else vk + 0x20
    if 0x30 <= vk <= 0x39:
        return ord(")!@#$%^&*("[vk - 0x30]) if shift else vk
    if vk == 0x0D and VK_CONTROL in down and VK_MENU not in down:
        return 0x0A  # Ctrl+Enter: a line feed
    if vk in (0x20, 0x0D, 0x09, 0x08, 0x1B):
        return vk
    base = next((c for c, v in _OEM.items() if v == vk), None)
    if base is None:
        return 0
    return ord(next((s for s, b in _OEM_SHIFTED.items() if b == base), base) if shift else base)


@api("TranslateMessage", 1)
def TranslateMessage(emu, p):
    """WM_KEYDOWN gives WM_CHAR, WM_SYSKEYDOWN gives WM_SYSCHAR, for a key that makes a character; it is the next
    message the program gets."""
    hwnd, msg, wparam, lparam = emu.unpack(MSG, p)[:4]
    # Alt held while digits are typed on the numeric keypad enters a character by its code, given when Alt is let
    # go: with a leading 0 the code is in the Windows (ANSI) code page, otherwise in the OEM code page (437).
    st = _state(emu)
    if msg == WM_SYSKEYDOWN and wparam == VK_MENU:
        st["alt_code"] = ""
    elif msg == WM_SYSKEYDOWN and VK_NUMPAD0 <= wparam <= VK_NUMPAD0 + 9 and st.get("alt_code") is not None:
        st["alt_code"] += str(wparam - VK_NUMPAD0)
        return 1
    elif msg in (WM_KEYUP, WM_SYSKEYUP) and wparam == VK_MENU:
        digits = st.pop("alt_code", None)
        if digits:
            code = int(digits) & 0xFF
            if not digits.startswith("0"):
                code = bytes([code]).decode("cp437").encode("cp1252", "replace")[0]
            st["queue"].insert(0, (hwnd, WM_CHAR, code, lparam))
            return 1
    if msg not in (WM_KEYDOWN, WM_SYSKEYDOWN):
        return 0
    ch = _char_of(emu, wparam)
    if not ch:
        return 0
    _state(emu)["queue"].insert(0, (hwnd, WM_CHAR if msg == WM_KEYDOWN else WM_SYSCHAR, ch, lparam))
    return 1


def press(emu, *keys: int) -> None:
    """For a driver: press keys together and let them go in the opposite order, as a user does Alt+T."""
    for vk in keys:
        key_event(emu, vk, False)
    for vk in reversed(keys):
        key_event(emu, vk, True)


def pick_from_combo(emu, combo: int, index: int, now: bool = False) -> None:
    """For a driver: an item picked from a drop-down combo box as a user does with the mouse and keyboard: a click
    on its arrow button opens its list, Home and Down move to the item, and Enter picks it and closes the list. In
    an editable combo box (CBS_DROPDOWN) the keys go to its edit field, where Home moves the insertion point, so
    the item is reached with Down or Up from the one selected (Down from none selects the first). The combo box
    tells its parent as Windows' does (dialogs._drop_down). The input goes through the thread's queue; with `now`,
    for a driver working a dialog from inside its own code, the same messages are sent to the combo box at once."""
    win = windows(emu)[combo]
    w, h = win.client_size
    if win.style & 0x3 == 0x2:  # CBS_DROPDOWN
        current = send(emu, combo, 0x0147, 0, 0)  # CB_GETCURSEL
        current = -1 if current == 0xFFFFFFFF else current
        moves = [VK_DOWN] * (index - current) if index >= current else [VK_UP] * (current - index)
    else:
        moves = [VK_HOME] + [VK_DOWN] * index
    if not now:
        click(emu, combo, w - 4, h // 2)  # on the arrow button
        for key in moves:
            press(emu, key)
        press(emu, VK_RETURN)
        return
    where = ((h // 2) << 16) | (w - 4)
    send(emu, combo, 0x0201, 0x1, where)  # WM_LBUTTONDOWN, MK_LBUTTON
    send(emu, combo, 0x0202, 0, where)
    for key in moves + [VK_RETURN]:
        send(emu, combo, WM_KEYDOWN, key, 1)
        send(emu, combo, WM_KEYUP, key, 0xC0000001)


def move_mouse(emu, x: int, y: int) -> None:
    """For a driver: the mouse moved to (x, y) on the screen with no button down, as the mouse driver reports it:
    the cursor moves, and the window that has the mouse there (the captor, else the window under it) gets
    WM_MOUSEMOVE through its thread's queue. Over no window of the program's, the program hears nothing."""
    emu.state["cursor"] = (x, y)
    message = _mouse_message(emu, x, y, 0x0200, 0)  # WM_MOUSEMOVE
    if message is not None:
        _state(emu)["queue"].append(message)


def click(emu, hwnd: int, x: int, y: int, double: bool = False) -> None:
    """For a driver: the mouse moved to (x, y) in a window's client area and its left button clicked there (twice,
    with `double`), as the mouse driver reports it: the cursor moves, and the window gets WM_MOUSEMOVE,
    WM_LBUTTONDOWN and WM_LBUTTONUP through its thread's queue (WM_LBUTTONDBLCLK for the second press of a double
    click, if its class has CS_DBLCLKS). The thread's key state for the button changes when it takes them.
    Hit-testing passes over a disabled child window (WindowFromPoint never returns one), so the click goes to the
    nearest enabled window it is in; a disabled top-level window, such as a modal dialog's owner, takes none."""
    ox, oy = _screen_origin(emu, hwnd)
    emu.state["cursor"] = (ox + x, oy + y)
    ws = windows(emu)
    while hwnd in ws and not ws[hwnd].enabled:
        if not ws[hwnd].style & WS_CHILD or not ws[hwnd].parent:
            return
        hwnd = ws[hwnd].parent
    px, py = _screen_origin(emu, hwnd)
    x, y = ox + x - px, oy + y - py
    where = ((y & 0xFFFF) << 16) | (x & 0xFFFF)
    queue = _state(emu)["queue"]
    queue.append((hwnd, 0x0200, 0, where))  # WM_MOUSEMOVE
    presses = [0x0201] + ([0x0203 if windows(emu)[hwnd].cls.style & 0x8 else 0x0201] if double else [])
    for down in presses:
        queue.append((hwnd, down, 0x1, where))  # MK_LBUTTON
        queue.append((hwnd, 0x0202, 0, where))


def right_click(emu, hwnd: int, x: int, y: int) -> None:
    """For a driver: the mouse moved to (x, y) in a window's client area and its right button clicked there, as the
    mouse driver reports it: the cursor moves, and the window gets WM_MOUSEMOVE, WM_RBUTTONDOWN (MK_RBUTTON) and
    WM_RBUTTONUP through its thread's queue, as click() sends the left button's. A popup menu the window shows is
    answered by emu.state["popup_menu_choice"]."""
    ox, oy = _screen_origin(emu, hwnd)
    emu.state["cursor"] = (ox + x, oy + y)
    where = ((y & 0xFFFF) << 16) | (x & 0xFFFF)
    _state(emu)["queue"].extend([(hwnd, 0x0200, 0, where), (hwnd, 0x0204, 0x2, where), (hwnd, 0x0205, 0, where)])


def type_text(emu, text: str) -> None:
    """For a driver: type text as a user does, with Shift held for the characters that need it (VkKeyScan). A
    character no key types is typed as its Windows-1252 code with Alt held, on the numeric keypad (Alt+0232 for
    "è"), as a user with a US keyboard does. On a machine whose ANSI code page is double-byte (932), a character
    no key types is entered with the input method editor: when its conversion is chosen, the focus window gets
    WM_IME_CHAR with the character's bytes, the lead byte in the high byte (Microsoft's WM_IME_CHAR)."""
    from . import codepages

    cp = codepages.ansi(emu)
    if cp in codepages.LEAD_BYTES:
        for ch in text:
            raw = codepages.encode(ch, cp)[0]
            if len(raw) == 1 and VkKeyScanA(emu, raw[0]) != 0xFFFF:
                _type_keys(emu, raw)
                continue
            st = _state(emu)
            PostMessageA(emu, st["focus"] or st.get("active") or 0, WM_IME_CHAR,
                         raw[0] << 8 | raw[1] if len(raw) == 2 else raw[0], 1)
        return
    _type_keys(emu, text.encode("cp1252"))


def _type_keys(emu, data: bytes) -> None:
    for ch in data:
        code = VkKeyScanA(emu, ch)
        if code == 0xFFFF:
            key_event(emu, VK_MENU, False)
            for digit in f"0{ch:03d}":
                press(emu, VK_NUMPAD0 + int(digit))
            key_event(emu, VK_MENU, True)
            continue
        press(emu, *((0x10, code & 0xFF) if code & 0x100 else (code & 0xFF,)))


# ----- the caret --------------------------------------------------------------------------------------------------


def _caret(emu) -> dict:
    return _state(emu).setdefault("caret", {"hwnd": 0, "pos": (0, 0), "shown": 0})


@api("CreateCaret", 4)
def CreateCaret(emu, hwnd, bitmap, w, h):
    _caret(emu).update(hwnd=hwnd, size=(w, h), shown=0)
    return 1


@api("DestroyCaret", 0)
def DestroyCaret(emu):
    _caret(emu).update(hwnd=0, shown=0)
    return 1


@api("ShowCaret", 1)
def ShowCaret(emu, hwnd):
    c = _caret(emu)
    if not c["hwnd"] or (hwnd and hwnd != c["hwnd"]):
        return 0
    c["shown"] += 1
    return 1


@api("HideCaret", 1)
def HideCaret(emu, hwnd):
    c = _caret(emu)
    if not c["hwnd"] or (hwnd and hwnd != c["hwnd"]):
        return 0
    c["shown"] -= 1
    return 1


@api("SetCaretPos", 2)
def SetCaretPos(emu, x, y):
    _caret(emu)["pos"] = (_signed(x), _signed(y))
    return 1


@api("GetCaretPos", 1)
def GetCaretPos(emu, p):
    emu.write(p, struct.pack("<2i", *_caret(emu)["pos"]))
    return 1


# ----- waiting and the queue ----------------------------------------------------------------------------------------
QS_KEY, QS_MOUSEMOVE, QS_MOUSEBUTTON, QS_POSTMESSAGE, QS_TIMER, QS_PAINT, QS_SENDMESSAGE = 1, 2, 4, 8, 0x10, 0x20, 0x40


QS_HOTKEY, QS_INPUT, _QS_ALL = 0x80, QS_KEY | QS_MOUSEMOVE | QS_MOUSEBUTTON, 0xFF


def _entry_bit(msg: int) -> int:
    """The QS_ bit of a queued message."""
    if 0x100 <= msg <= 0x109:
        return QS_KEY
    if msg == 0x200:
        return QS_MOUSEMOVE
    if 0x201 <= msg <= 0x20D:
        return QS_MOUSEBUTTON
    if msg == WM_TIMER:
        return QS_TIMER
    if msg == WM_PAINT:
        return QS_PAINT
    return QS_POSTMESSAGE


def _paint_pending(emu) -> set:
    """The running thread's windows that have something to paint."""
    me = _thread_now(emu)
    return {h for h, w in list(windows(emu).items())
            if w.update is not None and (w.thread or threads.MAIN_THREAD_ID) == me and _shown(emu, w)
            and not _draws_nothing(emu, w)}


def _timers_pending(emu) -> set:
    """The running thread's timers that are due, each with the time it fell due."""
    due = _timer_due(emu)
    if not due:
        return set()
    now, me = clock.now(emu), _thread_now(emu)
    return {(key, entry[0]) for key, entry in due.items()
            if entry[0] <= now and _timer_thread(emu, key, entry) == me}


def _seen(emu) -> dict:
    """What the running thread found in its queue when it last looked at it."""
    return _state(emu).setdefault("seen", {}).setdefault(
        _thread_now(emu), {"entries": [], "paint": set(), "timers": set()})


def _look_at_queue(emu, bits: int) -> None:
    """The running thread looks at its queue (PeekMessage, GetMessage, GetQueueStatus): what is in it of the kinds
    `bits` is no longer new, so MsgWaitForMultipleObjects and WaitMessage don't wake for it (Windows' "changed"
    queue bits, which Wine's get_message and get_queue_status clear)."""
    # The entries kept include other threads' messages, which _queue_bits leaves out: telling whose each one is takes
    # most of the time when much is queued (a long text typed), and this runs for every message taken.
    seen, queue = _seen(emu), _state(emu)["queue"]
    if bits & _QS_ALL == _QS_ALL:
        seen["entries"] = queue[:]
    elif len(seen["entries"]) != len(queue) or not all(map(operator.is_, seen["entries"], queue)):
        old = set(map(id, seen["entries"]))
        seen["entries"] = [e for e in queue if id(e) in old or _entry_bit(e[1]) & bits]
    paint, timers = _paint_pending(emu), _timers_pending(emu)
    seen["paint"] = paint if bits & QS_PAINT else seen["paint"] & paint
    seen["timers"] = timers if bits & QS_TIMER else seen["timers"] & timers


def _queue_bits(emu, changed: bool = False) -> int:
    """The kinds of input in the running thread's queue (QS_ bits). With `changed`, only those that came after the
    thread last looked at its queue (_look_at_queue). A message another thread sent, not yet run, is always new
    (QS_SENDMESSAGE): the next message retrieval runs it."""
    seen = _seen(emu) if changed else None
    old = set(map(id, seen["entries"])) if changed else ()
    bits, me = QS_SENDMESSAGE if sent_pending(emu) else 0, _thread_now(emu)
    for entry in _state(emu)["queue"]:
        if id(entry) not in old and _queue_thread(emu, entry) == me:
            bits |= _entry_bit(entry[1])
    if changed:
        if _paint_pending(emu) - seen["paint"]:
            bits |= QS_PAINT
        if _timers_pending(emu) - seen["timers"]:
            bits |= QS_TIMER
        return bits
    if _needs_paint(emu):
        bits |= QS_PAINT
    if _own_timer_due(emu):
        bits |= QS_TIMER
    return bits


@api("GetQueueStatus", 1)
def GetQueueStatus(emu, flags):
    """The high word: the kinds of input in the queue; the low word: those that came since the thread last looked at
    its queue, which this call then counts as seen."""
    now, new = _queue_bits(emu) & flags, _queue_bits(emu, changed=True) & flags
    _look_at_queue(emu, flags)
    return (now << 16) | new


@api("WaitMessage", 0)
def WaitMessage(emu):
    """Until input comes that the thread hasn't seen when it last looked at its queue (Wine's WaitMessage is
    MsgWaitForMultipleObjectsEx(0, NULL, INFINITE, QS_ALLINPUT, 0))."""
    from . import threads

    while not threads.until(emu, lambda: bool(_queue_bits(emu, changed=True))):
        wait_for_user(emu, resumable=True)
    return 1


MWMO_WAITALL, MWMO_ALERTABLE, MWMO_INPUTAVAILABLE = 0x1, 0x2, 0x4


@api("MsgWaitForMultipleObjectsEx", 5)
def MsgWaitForMultipleObjectsEx(emu, count, p_handles, ms, mask, flags):
    """MsgWaitForMultipleObjects, where MWMO_INPUTAVAILABLE also takes input that was in the queue when the thread last
    looked, and with MWMO_ALERTABLE a queued asynchronous procedure call ends the wait after it runs."""
    return _msg_wait(emu, count, p_handles, flags & MWMO_WAITALL, ms, mask, not flags & MWMO_INPUTAVAILABLE,
                     bool(flags & MWMO_ALERTABLE))


@api("MsgWaitForMultipleObjects", 5)
def MsgWaitForMultipleObjects(emu, count, p_handles, wait_all, ms, mask):
    return _msg_wait(emu, count, p_handles, wait_all, ms, mask)


def _msg_wait(emu, count, p_handles, wait_all, ms, mask, changed=True, alertable=False):
    """Signalled objects first (as WaitForMultipleObjects), then input; with neither, the program is idle. Only
    input that came after the thread last looked at its queue (PeekMessage, GetMessage, GetQueueStatus) ends the
    wait, as the function's documentation says: what was already there when it looked doesn't."""
    from . import system, threads

    handles = emu.pointers(p_handles, count)

    def which():
        if wait_all and handles and all(system.signalled(emu, h) for h in handles):
            return 0
        if not wait_all:
            for k, h in enumerate(handles):
                if system.signalled(emu, h):
                    return k
        if _queue_bits(emu, changed=changed) & mask:
            return count
        return None

    me = threads.current(emu)

    def ended() -> bool:
        return which() is not None or bool(alertable and me.apcs)

    if ms == 0:
        if not ended():
            return 0x102  # WAIT_TIMEOUT
    elif ms != 0xFFFFFFFF:
        if not threads.wait(emu, ended, ms, "objects or input"):
            return 0x102
    else:
        while not threads.until(emu, ended):
            wait_for_user(emu, resumable=True)
    found = which()
    if found is None:
        threads.run_apcs(emu)
        return threads.WAIT_IO_COMPLETION
    if found < count:
        for h in (handles if wait_all else [handles[found]]):
            system._take(emu, h)
    return found


const("WaitForInputIdle", 2, 0)


@api("CallMsgFilterA", 2)
def CallMsgFilterA(emu, p_msg, code):
    return 0  # no WH_MSGFILTER hook took it


# ----- drawing --------------------------------------------------------------------------------------------------------


def _record(name):
    def fn(emu, hdc, *args):
        from . import gdi32

        return gdi32._log(emu, name, hdc, *args)
    return fn


@api("DrawEdge", 4)
def DrawEdge(emu, hdc, p_rect, edge, flags):
    from . import gdi32

    rect = struct.unpack("<4i", emu.read(p_rect, 16))
    gdi32._log(emu, "DrawEdge", hdc, rect, edge, flags)
    if flags & 0x2000:  # BF_ADJUST: the rectangle shrinks by the edge's width
        w = (1 if edge & 0x3 else 0) + (1 if edge & 0xC else 0)
        l, t, r, b = rect
        l, t, r, b = l + (w if flags & 1 else 0), t + (w if flags & 2 else 0), r - (w if flags & 4 else 0), b - (w if flags & 8 else 0)
        emu.write(p_rect, struct.pack("<4i", l, t, r, b))
    return 1


@api("DrawFrameControl", 4)
def DrawFrameControl(emu, hdc, p_rect, kind, state):
    from . import gdi32

    return gdi32._log(emu, "DrawFrameControl", hdc, struct.unpack("<4i", emu.read(p_rect, 16)), kind, state)


@api("DrawIcon", 4)
def DrawIcon(emu, hdc, x, y, icon):
    """DrawIconEx at the icon's default size with DI_NORMAL, as the Win32 documentation describes it."""
    return DrawIconEx(emu, hdc, x, y, icon, 0, 0, 0, 0, 3)


@api("DrawIconEx", 9)
def DrawIconEx(emu, hdc, x, y, icon, w, h, step, brush, flags):
    from . import gdi32

    return gdi32._log(emu, "DrawIcon", hdc, (_signed(x), _signed(y)), icon, (w, h))


@api("DrawStateA", 10)
def DrawStateA(emu, hdc, brush, proc, data, wparam, x, y, w, h, flags):
    from . import gdi32

    kind = flags & 0xF
    if kind in (1, 2) and data:  # DST_TEXT, DST_PREFIXTEXT
        n = wparam or len(emu.cstr(data))
        text = emu.read(data, n)
        if kind == 2:
            text = _strip_prefix(text.decode("cp1252", "replace"))[0].encode("cp1252", "replace")
        d = gdi32.dc(emu, hdc)
        return gdi32._log(emu, "Text", hdc, (_signed(x), _signed(y)), text,
                          dict(gdi32._font(emu, hdc), colour=d.text_colour if d else 0, align=0))
    if kind == 0 and proc:  # DST_COMPLEX: the program's own drawing callback
        return emu.call(proc, hdc, data, wparam, w, h)
    return gdi32._log(emu, "DrawState", hdc, (_signed(x), _signed(y)), kind, data)


@api("DrawAnimatedRects", 4)
def DrawAnimatedRects(emu, hwnd, ani, p_from, p_to):
    return 1


def _tabbed(emu, hdc, text: bytes, n_tabs, p_tabs, origin):
    from . import fonts, gdi32

    f, m = gdi32._face_metrics(gdi32._font(emu, hdc))
    tabs = [_signed(emu.u32(p_tabs + 4 * k)) for k in range(n_tabs)] if n_tabs and p_tabs else []
    step = tabs[0] if len(tabs) == 1 else 8 * m.ave_width
    x = 0
    pieces = []
    for k, piece in enumerate(text.split(b"\t")):
        if k:
            stops = [t - origin for t in tabs if t - origin > x] if len(tabs) > 1 else []
            x = stops[0] if stops else ((x // step) + 1) * step if step else x
        pieces.append((x, piece))
        x += fonts.text_width(f, m, piece, 0)
    return pieces, x, m.height


@api("GetTabbedTextExtentA", 5)
def GetTabbedTextExtentA(emu, hdc, p_text, n, n_tabs, p_tabs):
    _, width, height = _tabbed(emu, hdc, emu.read(p_text, n) if n else b"", n_tabs, p_tabs, 0)
    return ((height & 0xFFFF) << 16) | (width & 0xFFFF)


@api("TabbedTextOutA", 9)  # the origin is the ninth argument
def TabbedTextOutA(emu, hdc, x, y, p_text, n, n_tabs, p_tabs, origin):
    from . import gdi32

    pieces, width, height = _tabbed(emu, hdc, emu.read(p_text, n) if n else b"", n_tabs, p_tabs, _signed(origin))
    d = gdi32.dc(emu, hdc)
    for px, piece in pieces:
        if piece:
            gdi32._log(emu, "Text", hdc, (_signed(x) + px, _signed(y)), piece,
                       dict(gdi32._font(emu, hdc), colour=d.text_colour if d else 0, align=0))
    return ((height & 0xFFFF) << 16) | (width & 0xFFFF)


@api("GrayStringA", 9)
def GrayStringA(emu, hdc, brush, proc, data, n, x, y, w, h):
    if proc:
        return emu.call(proc, hdc, data, n)
    text = emu.read(data, n) if n else emu.cstr(data)
    return HANDLERS["TextOutA"][0](emu, hdc, x, y, emu.alloc_bytes(text), len(text))


@api("GrayStringW", 9)
def GrayStringW(emu, hdc, brush, proc, data, n, x, y, w, h):
    if proc:
        return emu.call(proc, hdc, data, n)
    text = (emu.read(data, 2 * n).decode("utf-16-le", "replace") if n else _wtext(emu, data)).encode("cp1252", "replace")
    return HANDLERS["TextOutA"][0](emu, hdc, x, y, emu.alloc_bytes(text), len(text))


@api("GetWindowDC", 1)
def GetWindowDC(emu, hwnd):
    return HANDLERS["GetDC"][0](emu, hwnd)


@api("GetDCEx", 3)
def GetDCEx(emu, hwnd, rgn, flags):
    return HANDLERS["GetDC"][0](emu, hwnd)


const("LockWindowUpdate", 1, 1)
const("EnableScrollBar", 3, 1)


@api("ScrollDC", 7)
def ScrollDC(emu, hdc, dx, dy, p_scroll, p_clip, rgn_update, p_update):
    if p_update:
        emu.write(p_update, bytes(16))
    return 1


@api("ScrollWindowEx", 8)
def ScrollWindowEx(emu, hwnd, dx, dy, p_scroll, p_clip, rgn_update, p_update, flags):
    for child in windows(emu).get(hwnd, Window(0, WindowClass("", 0, 0), 0, 0, 0, 0, [0, 0, 0, 0], b"", 0, bytearray())).children:
        if flags & 1:  # SW_SCROLLCHILDREN
            c = windows(emu)[child]
            c.rect[0] += _signed(dx)
            c.rect[1] += _signed(dy)
    if p_update:
        emu.write(p_update, bytes(16))
    return 1  # SIMPLEREGION


# ----- rectangles ------------------------------------------------------------------------------------------------


@api("IsRectEmpty", 1)
def IsRectEmpty(emu, p):
    l, t, r, b = struct.unpack("<4i", emu.read(p, 16))
    return 1 if r <= l or b <= t else 0


@api("SubtractRect", 3)
def SubtractRect(emu, dst, a, b):
    """a minus b, when b covers a whole side of a; otherwise a."""
    al, at, ar, ab = struct.unpack("<4i", emu.read(a, 16))
    bl, bt, br, bb = struct.unpack("<4i", emu.read(b, 16))
    l, t, r, btm = al, at, ar, ab
    if bl <= al and br >= ar:
        if bt <= at < bb:
            t = min(bb, ab)
        elif bt < ab <= bb:
            btm = max(bt, at)
    elif bt <= at and bb >= ab:
        if bl <= al < br:
            l = min(br, ar)
        elif bl < ar <= br:
            r = max(bl, al)
    if r <= l or btm <= t:
        emu.write(dst, bytes(16))
        return 0
    emu.write(dst, struct.pack("<4i", l, t, r, btm))
    return 1


# ----- menus, more ---------------------------------------------------------------------------------------------------
MIIM_STATE, MIIM_ID, MIIM_SUBMENU, MIIM_CHECKMARKS, MIIM_TYPE, MIIM_DATA = 0x1, 0x2, 0x4, 0x8, 0x10, 0x20
MF_BYPOSITION = 0x400


@api("IsMenu", 1)
def IsMenu(emu, menu):
    return 1 if menu in menus(emu) else 0


@api("InsertMenuA", 5)
def InsertMenuA(emu, menu, position, flags, ident, item):
    items = menus(emu).get(menu)
    if items is None:
        return 0
    new = _new_item(emu, flags, ident, item)
    if flags & MF_BYPOSITION:
        at = position if position < len(items) else len(items)
        items.insert(at, new)
        return 1
    found = _find(emu, menu, position, 0)
    if found:
        found[0].insert(found[1], new)
    else:
        items.append(new)
    return 1


@api("InsertMenuW", 5)
def InsertMenuW(emu, menu, position, flags, ident, item):
    string = not flags & 0x900  # neither MF_BITMAP nor MF_OWNERDRAW
    return InsertMenuA(emu, menu, position, flags, ident, _ansi(emu, item) if string and item else item)


@api("AppendMenuW", 4)
def AppendMenuW(emu, menu, flags, ident, item):
    string = not flags & 0x900
    return AppendMenuA(emu, menu, flags, ident, _ansi(emu, item) if string and item else item)


def _menu_item_info(emu, p) -> dict:
    size, mask, ftype, fstate, ident, sub, checked, unchecked, data, type_data, cch = struct.unpack("<11I", emu.read(p, 44))
    return dict(mask=mask, type=ftype, state=fstate, id=ident, sub=sub, data=data, type_data=type_data, cch=cch)


@api("InsertMenuItemA", 4)
def InsertMenuItemA(emu, menu, item, by_position, p):
    info = _menu_item_info(emu, p)
    flags = (info["type"] if info["mask"] & MIIM_TYPE else 0) | (info["state"] if info["mask"] & MIIM_STATE else 0)
    if info["mask"] & MIIM_SUBMENU and info["sub"]:
        flags |= 0x10  # MF_POPUP
    ident = info["sub"] if flags & 0x10 else info["id"]
    ok = InsertMenuA(emu, menu, item, flags | (MF_BYPOSITION if by_position else 0), ident, info["type_data"])
    if ok and info["mask"] & MIIM_DATA:
        it = _item(emu, menu, item, by_position)
        if it is not None:
            it["data"] = info["data"]
    return ok


def _item(emu, menu, item, by_position):
    found = _find(emu, menu, item, MF_BYPOSITION if by_position else 0)
    return found[0][found[1]] if found else None


@api("GetMenuItemInfoA", 4)
def GetMenuItemInfoA(emu, menu, item, by_position, p):
    it = _item(emu, menu, item, by_position)
    if it is None:
        return 0
    info = _menu_item_info(emu, p)
    mask = info["mask"]
    if mask & MIIM_STATE:
        emu.put_u32(p + 12, it.get("state", 0) & 0x108B)
    if mask & MIIM_ID:
        emu.put_u32(p + 16, it.get("id", 0) or 0)
    if mask & MIIM_SUBMENU:
        emu.put_u32(p + 20, it.get("sub", 0) if isinstance(it.get("sub"), int) else 0)
    if mask & MIIM_DATA:
        emu.put_u32(p + 32, it.get("data", 0))
    if mask & MIIM_TYPE:
        text = it.get("text") or b""
        if isinstance(text, str):
            text = text.encode("cp1252", "replace")
        emu.put_u32(p + 8, it.get("type", 0))
        if info["type_data"] and info["cch"]:
            emu.write(info["type_data"], text[:info["cch"] - 1] + b"\0")
        emu.put_u32(p + 40, len(text))
    return 1


@api("SetMenuItemInfoA", 4)
def SetMenuItemInfoA(emu, menu, item, by_position, p):
    it = _item(emu, menu, item, by_position)
    if it is None:
        return 0
    info = _menu_item_info(emu, p)
    mask = info["mask"]
    if mask & MIIM_STATE:
        it["state"] = (it.get("state", 0) & ~0x108B) | info["state"]
    if mask & MIIM_ID:
        it["id"] = info["id"]
    if mask & MIIM_SUBMENU:
        it["sub"] = info["sub"]
    if mask & MIIM_DATA:
        it["data"] = info["data"]
    if mask & MIIM_TYPE:
        it["type"] = info["type"]
        if not info["type"] & 0x904 and info["type_data"]:  # a string item
            it["text"] = emu.cstr(info["type_data"])
    return 1


@api("GetMenuDefaultItem", 3)
def GetMenuDefaultItem(emu, menu, by_position, flags):
    items = menus(emu).get(menu, [])
    for k, it in enumerate(items):
        if it.get("state", 0) & 0x1000:  # MFS_DEFAULT
            return k if by_position else it.get("id", 0)
    return 0xFFFFFFFF


@api("SetMenuDefaultItem", 3)
def SetMenuDefaultItem(emu, menu, item, by_position):
    items = menus(emu).get(menu)
    if items is None:
        return 0
    for it in items:
        it["state"] = it.get("state", 0) & ~0x1000
    if _signed(item) == -1:
        return 1
    it = _item(emu, menu, item, by_position)
    if it is None:
        return 0
    it["state"] = it.get("state", 0) | 0x1000
    return 1


@api("SetMenu", 2)
def SetMenu(emu, hwnd, menu):
    win = windows(emu).get(hwnd)
    if win is None:
        return 0
    win.menu = menu
    set_window_pos(emu, hwnd, 0, 0, 0, 0, 0, SWP_NOSIZE | SWP_NOMOVE | SWP_NOZORDER | SWP_NOACTIVATE
                   | SWP_FRAMECHANGED)  # the menu bar takes room from the client area
    return 1


@api("HiliteMenuItem", 4)
def HiliteMenuItem(emu, hwnd, menu, item, flags):
    it = _item(emu, menu, item, bool(flags & MF_BYPOSITION))
    if it is None:
        return 0
    it["state"] = (it.get("state", 0) & ~0x80) | (flags & 0x80)  # MF_HILITE
    return 1


@api("GetMenuItemRect", 4)
def GetMenuItemRect(emu, hwnd, menu, item, p):
    emu.write(p, struct.pack("<4i", 0, 0, 0, 0))
    return 0  # the menu isn't on screen


# ----- icons, cursors and accelerators ------------------------------------------------------------------------------


@api("CreateIconIndirect", 1)
def CreateIconIndirect(emu, p):
    return _handle(emu)


@api("CreateIcon", 7)
def CreateIcon(emu, inst, w, h, planes, bits, and_bits, xor_bits):
    return _handle(emu)


@api("CreateIconFromResource", 4)
def CreateIconFromResource(emu, bits, size, icon, version):
    return _handle(emu)


@api("CreateIconFromResourceEx", 7)
def CreateIconFromResourceEx(emu, bits, size, icon, version, cx, cy, flags):
    return _handle(emu)


@api("GetIconInfo", 2)
def GetIconInfo(emu, icon, p):
    from . import gdi32

    bitmap = HANDLERS["CreateCompatibleBitmap"][0](emu, 0, 32, 32)
    emu.write(p, struct.pack("<I2I2I", 1, 16, 16, bitmap, bitmap))  # fIcon, hotspot, mask, colour
    return 1


@api("LoadCursorFromFileA", 1)
def LoadCursorFromFileA(emu, path):
    return _handle(emu) if emu.cstr(path).decode("cp1252").upper() in emu.files else 0


@api("ClipCursor", 1)
def ClipCursor(emu, p):
    _state(emu)["cursor_clip"] = struct.unpack("<4i", emu.read(p, 16)) if p else None
    return 1


@api("CopyAcceleratorTableA", 3)
def CopyAcceleratorTableA(emu, table, p, count):
    entries = _state(emu).setdefault("accelerators", {}).get(table, b"")
    n = len(entries) // 6
    if not p:
        return n
    emu.write(p, entries[:6 * min(count, n)])
    return min(count, n)


@api("DestroyAcceleratorTable", 1)
def DestroyAcceleratorTable(emu, table):
    return 1 if _accelerators(emu).pop(table, None) is not None else 0


# ----- dialogs --------------------------------------------------------------------------------------------------------


def dialog_controls(emu, dlg: int) -> List[int]:
    """A dialog's controls in order, as the dialog manager walks them: a visible child that is itself a dialog of
    controls (WS_EX_CONTROLPARENT, or DS_CONTROL) is entered, and its controls stand in its place."""
    ws = windows(emu)
    out: List[int] = []
    for h in (ws[dlg].children if dlg in ws else []):
        w = ws.get(h)
        if w is None or not w.style & WS_CHILD:
            continue
        if (w.exstyle & 0x10000 or w.style & 0x400 and getattr(w, "dlgproc", None) is not None) and w.visible:
            out.extend(dialog_controls(emu, h))
        else:
            out.append(h)
    return out


def dialog_control_of(emu, dlg: int, hwnd: int) -> int:
    """The dialog's control that is `hwnd` or holds it, as the dialog manager starts from: the focus may be inside a
    control, such as an editable combo box's edit field. 0 when it is in none."""
    ws, controls = windows(emu), dialog_controls(emu, dlg)
    while hwnd in ws and hwnd not in controls:
        hwnd = ws[hwnd].parent
    return hwnd if hwnd in controls else 0


@api("GetNextDlgTabItem", 3)
def GetNextDlgTabItem(emu, dlg, ctl, previous):
    ws = windows(emu)
    controls = dialog_controls(emu, dlg)
    ctl = dialog_control_of(emu, dlg, ctl) or ctl
    kids = [h for h in controls if ws[h].style & 0x10000 and ws[h].visible and ws[h].enabled]
    if not kids:
        return 0
    if ctl not in kids:
        if ctl not in controls:
            return kids[-1] if previous else kids[0]
        k = controls.index(ctl)  # a control that isn't a tab stop: the next one after it that is
        after = [h for h in controls[k + 1:] + controls[:k] if h in kids]
        return after[-1] if previous else after[0]
    k = kids.index(ctl)
    return kids[(k - 1) % len(kids)] if previous else kids[(k + 1) % len(kids)]


@api("GetNextDlgGroupItem", 3)
def GetNextDlgGroupItem(emu, dlg, ctl, previous):
    ws = windows(emu)
    kids = ws[dlg].children if dlg in ws else []
    ctl = dialog_control_of(emu, dlg, ctl) or ctl
    if ctl not in kids:
        return kids[0] if kids else 0
    k = kids.index(ctl)
    start = k
    while ws[kids[start]].style & 0x20000 == 0 and start > 0:  # back to the group's first control (WS_GROUP)
        start -= 1
    end = k + 1
    while end < len(kids) and not ws[kids[end]].style & 0x20000:
        end += 1
    group = kids[start:end]
    i = group.index(ctl)
    return group[(i - 1) % len(group)] if previous else group[(i + 1) % len(group)]


@api("EnumClipboardFormats", 1)
def EnumClipboardFormats(emu, fmt):
    """The format after `fmt` (0 for the first), in the order they were put on the clipboard; 0 after the last."""
    formats = list(_clipboard(emu))
    if not fmt:
        return formats[0] if formats else 0
    return formats[formats.index(fmt) + 1] if fmt in formats and formats.index(fmt) + 1 < len(formats) else 0


# ----- DDE: no other program is listening -------------------------------------------------------------------------
DMLERR_NO_ERROR, DMLERR_NO_CONV_ESTABLISHED = 0, 0x400A


@api("DdeInitializeA", 4)
def DdeInitializeA(emu, p_inst, callback, flags, reserved):
    emu.put_u32(p_inst, 0x0D0E0001)
    return DMLERR_NO_ERROR


@api("DdeCreateStringHandleA", 3)
def DdeCreateStringHandleA(emu, inst, p, codepage):
    return _handle(emu)


@api("DdeConnect", 4)
def DdeConnect(emu, inst, service, topic, context):
    emu.state["dde_error"] = DMLERR_NO_CONV_ESTABLISHED
    return 0


@api("DdeGetLastError", 1)
def DdeGetLastError(emu, inst):
    return emu.state.pop("dde_error", DMLERR_NO_ERROR)


const("DdeFreeStringHandle", 2, 1)
const("DdeDisconnect", 1, 1)
const("DdeFreeDataHandle", 1, 1)
const("DdeClientTransaction", 8, 0)
const("DdeAccessData", 2, 0)
const("DdeUnaccessData", 1, 1)
const("DdeUninitialize", 1, 1)


HANDLERS["IsDialogMessageW"] = HANDLERS["IsDialogMessageA"]
HANDLERS["IsDialogMessage"] = HANDLERS["IsDialogMessageA"]


# ----- the mouse: hit-testing, capture and drags ---------------------------------------------------------------------


@api("GetCapture", 0)
def GetCapture(emu):
    """The window that has captured the mouse (SetCapture), or 0."""
    capture = _state(emu).get("capture", 0)
    return capture if capture in windows(emu) else 0


def window_at(emu, x: int, y: int) -> int:
    """The window a mouse at (x, y) on the screen is over, as Windows' hit-test finds it (WindowFromPoint): the
    topmost visible top-level window there, the active one first, then the last made; then, within it, the topmost
    visible child there, and so on down, looking among a window's children only when the point is in its client area.
    A static control without SS_NOTIFY is transparent (its WM_NCHITTEST gives
    HTTRANSPARENT), so the point goes on to the sibling below it. A disabled child stops the search at its parent,
    and a disabled top-level window, such as a modal dialog's owner, gets nothing: 0."""
    ws = windows(emu)

    def contains(hwnd: int) -> bool:
        wx, wy = _window_origin(emu, hwnd)
        return wx <= x < wx + ws[hwnd].rect[2] and wy <= y < wy + ws[hwnd].rect[3]

    active = _state(emu).get("active", 0)
    tops = ([active] if active in ws else []) + [h for h in reversed(_top_level(emu)) if h != active]
    tops = [h for h in tops if ws[h].exstyle & WS_EX_TOPMOST] + [h for h in tops if not ws[h].exstyle & WS_EX_TOPMOST]
    hwnd = next((h for h in tops if ws[h].visible and contains(h)), 0)
    if not hwnd or not ws[hwnd].enabled:
        return 0
    while True:
        cx, cy = _screen_origin(emu, hwnd)
        cw, ch = ws[hwnd].client_size
        if not (cx <= x < cx + cw and cy <= y < cy + ch):
            return hwnd
        child = next((c for c in ws[hwnd].children if c in ws and ws[c].visible and contains(c)
                      and not (ws[c].cls.name.upper() == "STATIC" and not ws[c].style & 0x100)), 0)  # SS_NOTIFY
        if not child or not ws[child].enabled:
            return hwnd
        hwnd = child


@api("WindowFromPoint", 2)
def WindowFromPoint(emu, x, y):
    return window_at(emu, _signed(x), _signed(y))


def _mouse_message(emu, x: int, y: int, msg: int, wparam: int):
    """A mouse message as Windows makes it when the program takes it from its queue: for the window that has
    captured the mouse, else the window under it, in that window's client coordinates (negative, for a captor,
    when the mouse is left or above it). None when no window takes it."""
    target = GetCapture(emu) or window_at(emu, x, y)
    if not target:
        return None
    ox, oy = _screen_origin(emu, target)
    return target, msg, wparam, (((y - oy) & 0xFFFF) << 16) | ((x - ox) & 0xFFFF)


def mouse_input(emu, events) -> None:
    """For a driver: the mouse doing `events`, each (x, y, message, wParam) on the screen, as the mouse driver reports
    them while the program handles them one by one, as a modal dialog's script does. The cursor and the
    asynchronous button state (GetAsyncKeyState) follow the hand; each message is put in the queue while the one
    before it is being handled, so a loop in the program that peeks at the queue while the button is down (scrolling
    a list while the mouse is outside it, say) sees the hand move on. When the program has not taken it by then, the
    message goes to the window that has the mouse now: the captor, which the message before may have just set, else
    the window under the cursor. The thread's button state (GetKeyState) changes as each message is handled."""
    st = _state(emu)
    queue = st["queue"]
    queued: List[Optional[tuple]] = [None] * len(events)

    def hand(i: int) -> None:
        x, y, msg, wparam = events[i]
        emu.state["cursor"] = (x, y)
        down = emu.state.setdefault("async_keys", set(emu.state.get("keys_down", ())))
        if msg in (0x0201, 0x0203):  # WM_LBUTTONDOWN, WM_LBUTTONDBLCLK: VK_LBUTTON
            down.add(0x01)
        elif msg == 0x0202:
            down.discard(0x01)
        queued[i] = _mouse_message(emu, x, y, msg, wparam)
        if queued[i] is not None:
            queue.append(queued[i])

    if events:
        hand(0)
    for i, (x, y, msg, wparam) in enumerate(events):
        if i + 1 < len(events):
            hand(i + 1)
        index = next((k for k, e in enumerate(queue) if e is queued[i]), -1) if queued[i] is not None else -1
        if index < 0:
            continue  # nothing was under the mouse, or the program took the message itself
        queue.pop(index)
        message = _mouse_message(emu, x, y, msg, wparam)
        if message is None:
            continue
        keys = emu.state.setdefault("keys_down", set())
        if msg in (0x0201, 0x0203):
            keys.add(0x01)
        elif msg == 0x0202:
            keys.discard(0x01)
        send(emu, *message)


def drag(emu, hwnd: int, start, end, to: int = 0, steps: int = 4) -> None:
    """For a driver: a drag with the left button, from `start` in a window's client area to `end` in the client area
    of `to` (the same window when 0): the mouse moves to the start, the button goes down, the mouse moves to the end
    in `steps` and the button comes up (mouse_input). Where each message goes is Windows' business: a window that
    captures the mouse when the button goes down gets the moves and the release wherever they are."""
    sx, sy = _screen_origin(emu, hwnd)
    ex, ey = _screen_origin(emu, to or hwnd)
    (x1, y1), (x2, y2) = (sx + start[0], sy + start[1]), (ex + end[0], ey + end[1])
    events = [(x1, y1, 0x0200, 0), (x1, y1, 0x0201, 0x0001)]  # WM_MOUSEMOVE, WM_LBUTTONDOWN with MK_LBUTTON
    for i in range(1, steps + 1):
        events.append((x1 + (x2 - x1) * i // steps, y1 + (y2 - y1) * i // steps, 0x0200, 0x0001))
    events.append((x2, y2, 0x0202, 0))  # WM_LBUTTONUP
    mouse_input(emu, events)


# Raw input (Windows XP and later): a program registers for the devices whose input it wants as WM_INPUT messages. No
# device sends any here, so registering succeeds and nothing arrives.
const("RegisterRawInputDevices", 3, 1)


GA_PARENT, GA_ROOT, GA_ROOTOWNER = 1, 2, 3


@api("GetAncestor", 2)
def GetAncestor(emu, hwnd, flags):
    """GA_PARENT: a child window's parent, or the desktop window for a top-level one (unlike GetParent, never the
    owner). GA_ROOT: the top-level window the chain of parents leads to. GA_ROOTOWNER: that window's owner, and its
    owner, as far as they go. 0 for a window that doesn't exist or for the desktop window itself."""
    ws = windows(emu)
    win = ws.get(hwnd)
    if win is None:
        return 0
    if flags == GA_PARENT:
        return win.parent if win.style & WS_CHILD and win.parent in ws else DESKTOP_WINDOW
    root, seen = hwnd, set()
    while ws[root].style & WS_CHILD and ws[root].parent in ws and root not in seen:
        seen.add(root)
        root = ws[root].parent
    if flags == GA_ROOT:
        return root
    if flags == GA_ROOTOWNER:
        return _root_owner(emu, root)
    return 0


# The W forms give the same class fields: the harness keeps one window procedure per class, whichever form registered
# it.
HANDLERS["GetClassLongW"] = HANDLERS["GetClassLongA"]
HANDLERS["SetClassLongW"] = HANDLERS["SetClassLongA"]


@api("SystemParametersInfoW", 4)
def SystemParametersInfoW(emu, action, param, p, flags):
    """SystemParametersInfoA for the same actions: neither answer holds text."""
    if action not in (SPI_GETWORKAREA, 0x29):
        emu.events.append(("SystemParametersInfoW", action))
        return 0
    return SystemParametersInfoA(emu, action, param, p, flags)


@api("RegisterPowerSettingNotification", 3)
def RegisterPowerSettingNotification(emu, recipient, p_setting, flags):
    """A handle for UnregisterPowerSettingNotification. Windows sends the recipient WM_POWERBROADCAST when the setting
    changes, and the harness's machine never changes one, so none is sent. Windows Vista and later."""
    registrations = emu.state.setdefault("power_notifications", {})
    handle = 0x5000 + 4 * (len(registrations) + 1)
    registrations[handle] = (recipient, bytes(emu.read(p_setting, 16)), flags)
    return handle


@api("UnregisterPowerSettingNotification", 1)
def UnregisterPowerSettingNotification(emu, handle):
    return int(emu.state.setdefault("power_notifications", {}).pop(handle, None) is not None)


wide_versions({
    "CopyAcceleratorTable": (), "CreateDialogIndirectParam": (), "CreateDialogParam": (1,), "DefDlgProc": (),
    "FindWindowEx": (2, 3), "GetProp": (1,), "GetWindowTextLength": (), "LoadCursorFromFile": (0,), "LoadIcon": (1,),
    "LoadImage": (1,), "MapVirtualKey": (), "PostThreadMessage": (), "RegisterClipboardFormat": (0,), "RemoveProp": (1,),
    "SendDlgItemMessage": (), "SetProp": (1,)})


# ----- pen and touch ----------------------------------------------------------------------------------------------
# Windows 8's pointer devices. The machine has a mouse and no digitizer, so there are none to list or to give notice of.


@api("RegisterPointerDeviceNotifications", 2)
def RegisterPointerDeviceNotifications(emu, window, notify_range):
    emu.events.append(("RegisterPointerDeviceNotifications", window, notify_range))
    return 1


@api("GetPointerDevices", 2)
def GetPointerDevices(emu, p_count, p_devices):
    emu.put_u32(p_count, 0)
    return 1


@api("SetCoalescableTimer", 5)
def SetCoalescableTimer(emu, window, timer, ms, proc, tolerance):
    """SetTimer, with leave to be late by `tolerance`, which this machine never is (Windows 8)."""
    return HANDLERS["SetTimer"][0](emu, window, timer, ms, proc)


@api("SetUserObjectInformationW", 4)
def SetUserObjectInformationW(emu, handle, index, p_info, size):
    """TRUE for UOI_TIMERPROC_EXCEPTION_SUPPRESSION with FALSE, by which a process asks that an exception in a timer's
    callback reach it: that is how callbacks run here in any case."""
    UOI_TIMERPROC_EXCEPTION_SUPPRESSION = 7
    if index == UOI_TIMERPROC_EXCEPTION_SUPPRESSION and size == 4 and not emu.u32(p_info):
        return 1
    raise EmuError("user32", f"SetUserObjectInformationW({handle:#x}, {index}, {size} bytes) isn't modelled", 0)


# Used by the functions that run for every message. These modules import this one, so they can only be imported once
# everything above is there, and an import inside such a function takes longer than the rest of it.
from . import clock, dialogs, threads  # noqa: E402
