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

import struct
from dataclasses import dataclass, field
from typing import Callable, Dict, List, Optional, Tuple

from .emu import EmuError
from .winapi import HANDLERS, api, const, _signed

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
WS_VISIBLE = 0x10000000

SCREEN = (1024, 768)


@dataclass
class WindowClass:
    name: str
    wndproc: int  # an emulated address, or 0 for a Python class
    extra: int
    style: int = 0
    python_proc: Optional[Callable] = None
    menu_name: int = 0  # WNDCLASS lpszMenuName: a resource id, or the address of its name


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
    visible: bool = False
    enabled: bool = True
    children: List[int] = field(default_factory=list)
    mdi_active: int = 0  # for an MDI client: the active child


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
        for name in ("BUTTON", "EDIT", "STATIC", "LISTBOX", "COMBOBOX", "SCROLLBAR", "#32770",
                     "TOOLTIPS_CLASS32", "MSCTLS_STATUSBAR32", "TOOLBARWINDOW32"):
            st["classes"][name] = WindowClass(name, 0, 64, python_proc=_control_proc)
    return st


def windows(emu) -> Dict[int, Window]:
    return _state(emu)["windows"]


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
    win = windows(emu).get(hwnd)
    if win is None:
        return 0
    if win.cls.python_proc is not None and win.wndproc in (0, emu.__dict__.get("_python_wndproc")):
        return win.cls.python_proc(emu, win, msg, wparam, lparam)
    return emu.call(win.wndproc, hwnd, msg, wparam & 0xFFFFFFFF, lparam & 0xFFFFFFFF)


def default_proc(emu, hwnd, msg, wparam, lparam) -> int:
    if msg == WM_NCCREATE:
        return 1
    return 0


def _mdi_client_proc(emu, win: Window, msg, wparam, lparam):
    if msg == WM_NCCREATE:
        return 1
    if msg == WM_MDICREATE:
        # MDICREATESTRUCTA: szClass, szTitle, hOwner, x, y, cx, cy, style, lParam
        cls, title, owner, x, y, cx, cy, style, param = struct.unpack("<9I", emu.read(lparam, 36))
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
    return 0


def _control_proc(emu, win: Window, msg, wparam, lparam):
    return 1 if msg == WM_NCCREATE else 0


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
        menu = LoadMenuA(emu, 0, cls.menu_name)  # the class menu, as Windows does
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
        visible=bool(style & WS_VISIBLE),
    )
    st["windows"][hwnd] = win
    if parent in st["windows"]:
        st["windows"][parent].children.append(hwnd)

    # CREATESTRUCTA, which WM_NCCREATE and WM_CREATE point to
    cs = emu.alloc(48)
    emu.write(cs, struct.pack("<12I", param, inst, menu, parent, h & 0xFFFFFFFF, w & 0xFFFFFFFF,
                              y & 0xFFFFFFFF, x & 0xFFFFFFFF, style, name, cls_ptr, exstyle))
    call_cbt_hooks(emu, hwnd, cs)
    if not send(emu, hwnd, WM_NCCREATE, 0, cs):
        destroy_window(emu, hwnd)
        return 0
    if _signed(send(emu, hwnd, WM_CREATE, 0, cs)) == -1:
        destroy_window(emu, hwnd)
        return 0
    if hwnd in st["windows"]:
        send(emu, hwnd, WM_SIZE, 0, (win.rect[3] & 0xFFFF) << 16 | (win.rect[2] & 0xFFFF))
        send(emu, hwnd, WM_MOVE, 0, (win.rect[1] & 0xFFFF) << 16 | (win.rect[0] & 0xFFFF))
    return hwnd


def destroy_window(emu, hwnd) -> int:
    ws = windows(emu)
    win = ws.get(hwnd)
    if win is None:
        return 0
    for child in list(win.children):
        destroy_window(emu, child)
    send(emu, hwnd, WM_DESTROY)
    send(emu, hwnd, WM_NCDESTROY)
    ws.pop(hwnd, None)
    if win.parent in ws and hwnd in ws[win.parent].children:
        ws[win.parent].children.remove(hwnd)
    return 1


@api("RegisterClassA", 1)
def RegisterClassA(emu, p):
    # WNDCLASSA: style, lpfnWndProc, cbClsExtra, cbWndExtra, hInstance, hIcon, hCursor, hbrBackground, menu, class
    style, proc, cls_extra, wnd_extra, inst, icon, cursor, brush, menu, name = struct.unpack("<10I", emu.read(p, 40))
    return _register(emu, name, proc, wnd_extra, style, menu)


@api("RegisterClassExA", 1)
def RegisterClassExA(emu, p):
    size, style, proc, cls_extra, wnd_extra, inst, icon, cursor, brush, menu, name, small = struct.unpack(
        "<12I", emu.read(p, 48))
    return _register(emu, name, proc, wnd_extra, style, menu)


def _register(emu, name_ptr, proc, extra, style, menu=0) -> int:
    st = _state(emu)
    name = _class_name(emu, name_ptr)
    cls = WindowClass(name, proc, extra, style, menu_name=menu)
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


@api("SendMessageA", 4)
def SendMessageA(emu, hwnd, msg, wparam, lparam):
    return send(emu, hwnd, msg, wparam, lparam)


@api("SendDlgItemMessageA", 5)
def SendDlgItemMessageA(emu, hwnd, item, msg, wparam, lparam):
    return send(emu, GetDlgItem(emu, hwnd, item), msg, wparam, lparam)


@api("PostMessageA", 4)
def PostMessageA(emu, hwnd, msg, wparam, lparam):
    _state(emu)["queue"].append((hwnd, msg, wparam, lparam))
    return 1


@api("PostQuitMessage", 1)
def PostQuitMessage(emu, code):
    _state(emu)["queue"].append((0, WM_QUIT, code, 0))


def _take_message(emu, p, remove=True) -> bool:
    queue = _state(emu)["queue"]
    if not queue:
        return False
    hwnd, msg, wparam, lparam = queue[0]
    if remove:
        queue.pop(0)
    emu.write(p, struct.pack("<7I", hwnd, msg, wparam & 0xFFFFFFFF, lparam & 0xFFFFFFFF, 0, 0, 0))
    return True


@api("GetMessageA", 4)
def GetMessageA(emu, p, hwnd, low, high):
    if not _take_message(emu, p):
        raise EmuError("idle", "the program is waiting for input", emu.u32(emu.uc.reg_read(_ESP)))
    return 0 if emu.u32(p + 4) == WM_QUIT else 1


@api("PeekMessageA", 5)
def PeekMessageA(emu, p, hwnd, low, high, flags):
    return 1 if _take_message(emu, p, remove=bool(flags & 1)) else 0


@api("DispatchMessageA", 1)
def DispatchMessageA(emu, p):
    hwnd, msg, wparam, lparam = struct.unpack("<4I", emu.read(p, 16))
    return send(emu, hwnd, msg, wparam, lparam)


const("TranslateMessage", 1, 0)
const("TranslateAcceleratorA", 3, 0)
const("TranslateMDISysAccel", 2, 0)
const("IsDialogMessageA", 2, 0)
const("SetMessageQueue", 1, 1)
const("GetMessagePos", 0, 0)
const("GetMessageTime", 0, 0)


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
    if cmd == 4:  # GW_OWNER
        return 0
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
    win = windows(emu).get(hwnd)
    text = (win.text if win else b"")[: max(size, 1) - 1]
    if size:
        emu.write(buf, text + b"\0")
    return len(text)


@api("SetWindowTextA", 2)
def SetWindowTextA(emu, hwnd, text):
    win = windows(emu).get(hwnd)
    if win:
        win.text = emu.cstr(text) if text else b""
    return 1


def _rect(emu, p, left, top, right, bottom):
    emu.write(p, struct.pack("<4i", left, top, right, bottom))


@api("GetClientRect", 2)
def GetClientRect(emu, hwnd, p):
    win = windows(emu).get(hwnd)
    w, h = (win.rect[2], win.rect[3]) if win else SCREEN
    _rect(emu, p, 0, 0, w, h)
    return 1


def _screen_origin(emu, hwnd) -> Tuple[int, int]:
    x = y = 0
    ws = windows(emu)
    while hwnd in ws:
        win = ws[hwnd]
        x += win.rect[0]
        y += win.rect[1]
        hwnd = win.parent if win.style & WS_CHILD else 0
    return x, y


@api("GetWindowRect", 2)
def GetWindowRect(emu, hwnd, p):
    win = windows(emu).get(hwnd)
    if win is None:
        _rect(emu, p, 0, 0, *SCREEN)
        return 1
    x, y = _screen_origin(emu, hwnd)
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
    win = windows(emu).get(hwnd)
    if win is None:
        return 0
    win.rect = [_signed(x), _signed(y), _signed(w), _signed(h)]
    send(emu, hwnd, WM_SIZE, 0, (win.rect[3] & 0xFFFF) << 16 | (win.rect[2] & 0xFFFF))
    return 1


@api("SetWindowPos", 7)
def SetWindowPos(emu, hwnd, after, x, y, w, h, flags):
    win = windows(emu).get(hwnd)
    if win is None:
        return 0
    if not flags & 0x2:  # SWP_NOMOVE
        win.rect[0:2] = [_signed(x), _signed(y)]
    if not flags & 0x1:  # SWP_NOSIZE
        win.rect[2:4] = [_signed(w), _signed(h)]
        send(emu, hwnd, WM_SIZE, 0, (win.rect[3] & 0xFFFF) << 16 | (win.rect[2] & 0xFFFF))
    if flags & 0x40:
        win.visible = True
    if flags & 0x80:
        win.visible = False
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
    was = win.visible
    win.visible = cmd != 0
    return 1 if was else 0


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
    win.enabled = bool(enable)
    return 0 if was else 1


@api("IsWindowEnabled", 1)
def IsWindowEnabled(emu, hwnd):
    win = windows(emu).get(hwnd)
    return 1 if win and win.enabled else 0


const("IsIconic", 1, 0)
const("UpdateWindow", 1, 1)
const("BringWindowToTop", 1, 1)
const("SetForegroundWindow", 1, 1)
const("InvalidateRect", 3, 1)
const("ValidateRect", 2, 1)
const("ScrollWindow", 5, 1)
const("DrawMenuBar", 1, 1)
const("MessageBeep", 1, 1)
const("WinHelpA", 4, 1)


@api("GetUpdateRect", 3)
def GetUpdateRect(emu, hwnd, p, erase):
    if p:
        _rect(emu, p, 0, 0, 0, 0)
    return 0


def _swap(emu, key, value):
    st = _state(emu)
    old = st[key]
    st[key] = value
    return old


@api("SetFocus", 1)
def SetFocus(emu, hwnd):
    return _swap(emu, "focus", hwnd)


@api("GetFocus", 0)
def GetFocus(emu):
    return _state(emu)["focus"]


@api("SetActiveWindow", 1)
def SetActiveWindow(emu, hwnd):
    return _swap(emu, "active", hwnd)


@api("GetActiveWindow", 0)
def GetActiveWindow(emu):
    return _state(emu)["active"]


@api("SetCapture", 1)
def SetCapture(emu, hwnd):
    return _swap(emu, "capture", hwnd)


@api("ReleaseCapture", 0)
def ReleaseCapture(emu):
    _state(emu)["capture"] = 0
    return 1


@api("SetTimer", 4)
def SetTimer(emu, hwnd, ident, ms, proc):
    _state(emu)["timers"][(hwnd, ident)] = ms
    return ident or 1


@api("KillTimer", 2)
def KillTimer(emu, hwnd, ident):
    return 1 if _state(emu)["timers"].pop((hwnd, ident), None) is not None else 0


# ----- painting ------------------------------------------------------------


@api("BeginPaint", 2)
def BeginPaint(emu, hwnd, p):
    hdc = HANDLERS["GetDC"][0](emu, hwnd)
    win = windows(emu).get(hwnd)
    w, h = (win.rect[2], win.rect[3]) if win else SCREEN
    emu.write(p, struct.pack("<2I4i", hdc, 0, 0, 0, w, h) + bytes(64 - 24))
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
const("SetCursor", 1, 0)
const("SetWindowsHookA", 2, 0x7000)
const("UnhookWindowsHook", 2, 1)
const("CallNextHookEx", 4, 0)


@api("GetCursorPos", 1)
def GetCursorPos(emu, p):
    x, y = emu.state.get("cursor", (0, 0))  # set by orgharness.ui's mouse actions, in screen coordinates
    emu.write(p, struct.pack("<2i", x, y))
    return 1


# ----- resources -----------------------------------------------------------


@api("LoadCursorA", 2)
def LoadCursorA(emu, inst, name):
    return _handle(emu)


@api("LoadIconA", 2)
def LoadIconA(emu, inst, name):
    return _handle(emu)


@api("LoadBitmapA", 2)
def LoadBitmapA(emu, inst, name):
    return HANDLERS["CreateCompatibleBitmap"][0](emu, 0, 16, 16)


@api("LoadImageA", 6)
def LoadImageA(emu, inst, name, kind, cx, cy, flags):
    if kind == 0:  # IMAGE_BITMAP
        return HANDLERS["CreateCompatibleBitmap"][0](emu, 0, cx or 16, cy or 16)
    return _handle(emu)


@api("LoadAcceleratorsA", 2)
def LoadAcceleratorsA(emu, inst, name):
    return _handle(emu)


# ----- menus ---------------------------------------------------------------
# Menus are loaded from the program's menu resources and kept as Python lists
# of items: {"id", "text", "state", "sub"}. The program enables, greys and
# checks items as Windows would let it, so a driver can tell which commands
# a user could choose (see orgharness.ui).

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


def _menu_resource(emu, name) -> Optional[bytes]:
    key = name if isinstance(name, int) else name.upper()
    for kind in emu.pe.DIRECTORY_ENTRY_RESOURCE.entries:
        if kind.id != 4:  # RT_MENU
            continue
        for entry in kind.directory.entries:
            ident = entry.id if entry.id is not None else str(entry.name).upper()
            if ident == key:
                lang = entry.directory.entries[0]
                rva, size = lang.data.struct.OffsetToData, lang.data.struct.Size
                return bytes(emu.image[rva:rva + size])
    return None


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


@api("DeleteMenu", 3)
def DeleteMenu(emu, menu, item, flags):
    items = menus(emu).get(menu)
    if items is None:
        return 0
    found = item if flags & MF_BYPOSITION else next((k for k, it in enumerate(items) if it["id"] == item), None)
    if found is None or not 0 <= found < len(items):
        return 0
    del items[found]
    return 1


@api("LoadMenuA", 2)
def LoadMenuA(emu, inst, name):
    data = _menu_resource(emu, name if name < 0x10000 else emu.cstr(name).decode("cp1252"))
    if data is None:
        return _new_menu(emu, [])
    items, _ = _parse_menu(emu, data, 4)
    return _new_menu(emu, items)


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
    if script is None:
        return 2  # IDCANCEL, without running it
    from . import dialogs

    tmpl = dialogs.template(emu, name if template >= 0x10000 else template)
    if tmpl is None:
        return 2
    return dialogs.run_modal(emu, name, tmpl, parent, proc, param, script)


@api("CreateDialogParamA", 5)
def CreateDialogParamA(emu, inst, template, parent, proc, param):
    name = emu.cstr(template).decode("cp1252") if template >= 0x10000 else f"#{template}"
    emu.events.append(("CreateDialog", name))
    st = _state(emu)
    hwnd = st["next_hwnd"]
    st["next_hwnd"] += 4
    st["windows"][hwnd] = Window(hwnd, st["classes"]["#32770"], 0, parent, 0, 0, [0, 0, 200, 100], b"", 0,
                                 bytearray(64))
    return hwnd


@api("EndDialog", 2)
def EndDialog(emu, hwnd, result):
    from . import dialogs

    dialogs.end_dialog(emu, hwnd, result)
    emu.state.setdefault("ended_dialogs", set()).add(hwnd)
    return 1


@api("GetDlgItem", 2)
def GetDlgItem(emu, hwnd, item):
    ws = windows(emu)
    parent = ws.get(hwnd)
    if parent is None:
        return 0
    for child in parent.children:
        if ws[child].menu == item:
            return child
    st = _state(emu)
    child = st["next_hwnd"]
    st["next_hwnd"] += 4
    ws[child] = Window(child, st["classes"]["STATIC"], 0, hwnd, WS_CHILD, 0, [0, 0, 10, 10], b"", item,
                       bytearray(64))
    parent.children.append(child)
    return child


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


@api("SetDlgItemInt", 4)
def SetDlgItemInt(emu, hwnd, item, value, signed):
    win = windows(emu).get(GetDlgItem(emu, hwnd, item))
    if win:
        win.text = str(_signed(value) if signed else value).encode()
    return 1


@api("GetDlgItemInt", 4)
def GetDlgItemInt(emu, hwnd, item, p_ok, signed):
    win = windows(emu).get(GetDlgItem(emu, hwnd, item))
    try:
        value, ok = int(win.text or b"0"), 1
    except (ValueError, AttributeError):
        value, ok = 0, 0
    if p_ok:
        emu.put_u32(p_ok, ok)
    return value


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

const("SetScrollPos", 4, 0)
const("GetScrollPos", 2, 0)
const("SetScrollRange", 5, 1)
const("SetScrollInfo", 4, 0)


@api("GetScrollRange", 4)
def GetScrollRange(emu, hwnd, bar, p_min, p_max):
    emu.put_u32(p_min, 0)
    emu.put_u32(p_max, 100)
    return 1


@api("GetScrollInfo", 3)
def GetScrollInfo(emu, hwnd, bar, p):
    emu.write(p + 8, struct.pack("<iiIii", 0, 100, 10, 0, 0))
    return 1


# ----- clipboard -----------------------------------------------------------

# The clipboard: emu.state["clipboard"] maps a format to its data (bytes). A driver
# puts data there (ui.UI.set_clipboard), and the program reads it with GetClipboardData
# as a fresh global block; what the program puts there is kept too.
CF_BITMAP, CF_DIB = 2, 8


def _clipboard(emu) -> dict:
    return emu.state.setdefault("clipboard", {})


const("OpenClipboard", 1, 1)
const("CloseClipboard", 0, 1)


@api("EmptyClipboard", 0)
def EmptyClipboard(emu):
    _clipboard(emu).clear()
    return 1


@api("IsClipboardFormatAvailable", 1)
def IsClipboardFormatAvailable(emu, fmt):
    return 1 if fmt in _clipboard(emu) else 0


@api("GetClipboardData", 1)
def GetClipboardData(emu, fmt):
    data = _clipboard(emu).get(fmt)
    if data is None:
        return 0
    emu.events.append(("GetClipboardData", fmt))
    handle = HANDLERS["GlobalAlloc"][0](emu, 0x42, len(data))  # GMEM_MOVEABLE | GMEM_ZEROINIT
    emu.write(HANDLERS["GlobalLock"][0](emu, handle), data)
    HANDLERS["GlobalUnlock"][0](emu, handle)
    return handle


@api("SetClipboardData", 2)
def SetClipboardData(emu, fmt, handle):
    emu.events.append(("SetClipboardData", (fmt, handle)))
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

SYSTEM_METRICS = {
    0: SCREEN[0], 1: SCREEN[1], 2: 16, 3: 16, 4: 19, 5: 1, 6: 1, 7: 3, 8: 3, 9: 16, 10: 16,
    11: 32, 12: 32, 13: 32, 14: 32, 15: 19, 16: SCREEN[0], 17: SCREEN[1] - 19, 20: 16, 21: 16,
    28: 100, 29: 27, 30: 18, 31: 18, 32: 4, 33: 4, 34: 112, 35: 27, 36: 4, 37: 4,
}


@api("GetSystemMetrics", 1)
def GetSystemMetrics(emu, index):
    return SYSTEM_METRICS.get(index, 0)


SYSTEM_COLOURS = {5: 0xFFFFFF, 8: 0x000000, 15: 0xC0C0C0, 16: 0x808080, 18: 0x000000, 20: 0xFFFFFF}


@api("GetSysColor", 1)
def GetSysColor(emu, index):
    return SYSTEM_COLOURS.get(index, 0xC0C0C0)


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


@api("CharNextA", 1)
def CharNextA(emu, p):
    return p + 1 if emu.read(p, 1) != b"\0" else p


@api("CharToOemA", 2)
def CharToOemA(emu, src, dst):
    text = emu.cstr(src).decode("cp1252", "replace").encode("cp437", "replace")
    emu.write(dst, text + b"\0")
    return 1


@api("OemToCharA", 2)
def OemToCharA(emu, src, dst):
    text = emu.cstr(src).decode("cp437", "replace").encode("cp1252", "replace")
    emu.write(dst, text + b"\0")
    return 1


@api("IsCharUpperA", 1)
def IsCharUpperA(emu, ch):
    c = bytes([ch & 0xFF]).decode("cp1252", "replace")
    return 1 if c.isupper() else 0


def _format(emu, fmt: bytes, argp: int) -> bytes:
    """wsprintfA: %[-][0][width][.prec][l|h]{d,i,u,x,X,s,c,%}."""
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
        while fmt[j:j + 1] in (b"l", b"h"):
            j += 1
        conv = fmt[j:j + 1]
        i = j + 1
        if conv == b"%":
            out += b"%"
            continue
        value = emu.u32(argp)
        argp += 4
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
        elif conv == b"s":
            text = emu.cstr(value) if value else b"(null)"
            if prec:
                text = text[: int(prec)]
        else:
            text = b""
        w = int(width or 0)
        if len(text) < w:
            pad = (b"0" if b"0" in flags and b"-" not in flags and conv not in (b"s", b"c") else b" ")
            text = text + b" " * (w - len(text)) if b"-" in flags else pad * (w - len(text)) + text
        out += text
    return bytes(out)


def wsprintfA(emu, argp):
    buf, fmt = emu.u32(argp), emu.u32(argp + 4)
    text = _format(emu, emu.cstr(fmt), argp + 8)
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


@api("GetClassInfoA", 3)
def GetClassInfoA(emu, inst, name, p):
    cls = _state(emu)["classes"].get(_class_name(emu, name))
    if cls is None:
        return 0
    emu.write(p, struct.pack("<10I", cls.style, cls.wndproc, 0, cls.extra, inst, 0, 0, 0, cls.menu_name, name))
    return 1


@api("SetWindowsHookExA", 4)
def SetWindowsHookExA(emu, kind, proc, inst, thread):
    hooks = emu.state.setdefault("hooks", [])
    hooks.append((kind, proc))
    emu.events.append(("SetWindowsHookExA", kind, proc))
    return 0x00C00000 + len(hooks)  # the hooks are kept but never called


const("UnhookWindowsHookEx", 1, 1)


const("GetForegroundWindow", 0, 0)  # no window has the focus: the program runs headless
DESKTOP_WINDOW = 0x10000  # no window of the program's own; size and rectangle queries give the screen


@api("GetDesktopWindow", 0)
def GetDesktopWindow(emu):
    return DESKTOP_WINDOW


@api("GetLastActivePopup", 1)
def GetLastActivePopup(emu, hwnd):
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
    hooks = [proc for kind, proc in emu.state.get("hooks", []) if kind == WH_CBT]
    if not hooks:
        return
    cbt = emu.alloc(8)
    emu.write(cbt, struct.pack("<II", create_struct, 0))
    for proc in reversed(hooks):  # the most recent hook first
        emu.call(proc, HCBT_CREATEWND, hwnd, cbt)


@api("CreateDialogIndirectParamA", 5)
def CreateDialogIndirectParamA(emu, inst, template, parent, proc, param):
    """A modeless dialog from a template in memory: the dialog window, a window for each control, then
    WM_INITDIALOG through the dialog's window procedure (which the program may have subclassed)."""
    from . import dialogs

    tmpl = dialogs.parse(emu.read(template, 0x4000))
    st = _state(emu)
    hwnd = st["next_hwnd"]
    st["next_hwnd"] += 4
    dialog_cls = WindowClass("#DIALOG", 0, 64, python_proc=dialogs._dialog_proc)
    win = Window(hwnd, dialog_cls, 0, parent, tmpl.style, 0, list(tmpl.rect), tmpl.title.encode("cp1252", "replace"),
                 0, bytearray(64))
    win.dlgproc = proc
    if tmpl.font:
        from . import gdi32

        points, face = tmpl.font
        win.font = gdi32.new_font(emu, -round(points * 96 / 72), face.encode("cp1252", "replace"))
    st["windows"][hwnd] = win
    if parent in st["windows"]:
        st["windows"][parent].children.append(hwnd)
    cs = emu.alloc(48)
    emu.write(cs, struct.pack("<12I", param, inst, 0, parent, 0, 0, 0, 0, tmpl.style, 0, 0, 0))
    call_cbt_hooks(emu, hwnd, cs)
    for c in tmpl.controls:
        cls = c.cls if c.cls in st["classes"] else "STATIC"
        if st["classes"][cls].python_proc is not None:
            child = st["next_hwnd"]
            st["next_hwnd"] += 4
            st["windows"][child] = Window(child, WindowClass(c.cls, 0, 64, python_proc=dialogs.control_proc), 0, hwnd,
                                          c.style | WS_CHILD, 0, list(c.rect), c.text.encode("cp1252", "replace"),
                                          c.id, bytearray(64))
            win.children.append(child)
        else:
            name_ptr = emu.alloc_bytes(c.cls.encode() + b"\0")
            text_ptr = emu.alloc_bytes(c.text.encode("cp1252", "replace") + b"\0")
            create_window(emu, 0, name_ptr, text_ptr, c.style | WS_CHILD, *c.rect, hwnd, c.id, inst, 0)
    emu.events.append(("CreateDialogIndirectParamA", hwnd, tmpl.title))
    send(emu, hwnd, 0x0110, 0, param)  # WM_INITDIALOG
    return hwnd


@api("GetTopWindow", 1)
def GetTopWindow(emu, hwnd):
    """The first child of hwnd (or of the desktop: the first top-level window)."""
    ws = windows(emu)
    if hwnd == 0:
        return next((h for h, w in ws.items() if not w.style & WS_CHILD), 0)
    win = ws.get(hwnd)
    return win.children[0] if win and win.children else 0


SPI_GETWORKAREA = 0x30


@api("SystemParametersInfoA", 4)
def SystemParametersInfoA(emu, action, param, p, flags):
    if action == SPI_GETWORKAREA:
        _rect(emu, p, 0, 0, *SCREEN)
        return 1
    if p and action == 0x29:  # SPI_GETNONCLIENTMETRICS: zeros, after the size the caller set
        size = emu.u32(p)
        emu.write(p + 4, bytes(max(size - 4, 0)))
        return 1
    emu.events.append(("SystemParametersInfoA", action))
    return 0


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


def _case(emu, p, upper: bool):
    if p < 0x10000:  # a single character in the low word
        ch = bytes([p & 0xFF]).decode("cp1252", "replace")
        out = (ch.upper() if upper else ch.lower()).encode("cp1252", "replace")[:1] or b"?"
        return (p & ~0xFF) | out[0]
    text = emu.cstr(p).decode("cp1252")
    emu.write(p, (text.upper() if upper else text.lower()).encode("cp1252", "replace"))
    return p


@api("CharUpperA", 1)
def CharUpperA(emu, p):
    return _case(emu, p, True)


@api("CharLowerA", 1)
def CharLowerA(emu, p):
    return _case(emu, p, False)


@api("IsCharAlphaA", 1)
def IsCharAlphaA(emu, ch):
    return 1 if bytes([ch & 0xFF]).decode("cp1252", "replace").isalpha() else 0


const("ShowOwnedPopups", 2, 1)
const("GetCapture", 0, 0)
const("ShowCursor", 1, 0)
const("SetCursorPos", 2, 1)
const("WindowFromPoint", 2, 0)
const("GetAsyncKeyState", 1, 0)
const("RedrawWindow", 4, 1)
const("SetMenuItemBitmaps", 5, 1)
const("PostThreadMessageA", 4, 1)
const("DrawIcon", 4, 1)


@api("AdjustWindowRectEx", 4)
def AdjustWindowRectEx(emu, p, style, menu, exstyle):
    return 1  # no frame: the client and window rectangles are the same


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
