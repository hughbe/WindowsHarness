"""USER for a 16-bit program (`win16`): windows, messages, dialogs, menus, rectangles and the rest, headless.

Modelled on the 32-bit window system (`user32`, `dialogs`) but with Windows 3.1's structures and messages: 16-bit
handles, `MSG`, `CREATESTRUCT` and `RECT` of words, WM_COMMAND with the control and notification in lParam, the
list and combo box messages at WM_USER + n, and WM_MDIACTIVATE's Windows 3.1 arguments.

Windows exist only as Python objects. A message sent to a window runs its window procedure at once, as a nested
call; posted messages wait in a queue that the program's own message loop takes them from (`Win16.resume`). The
system classes (MDICLIENT, the dialog class and the standard controls) are Python.

Modal dialogs run for real and are answered by scripts, as in the 32-bit harness: `w.state["dialog_scripts"]` maps a
template name (or "*") to fn(Dialog), which reads and sets controls and presses buttons. A dialog with no script is
cancelled after WM_INITDIALOG.
"""

from __future__ import annotations

import struct
from dataclasses import dataclass, field
from typing import Callable, Dict, List, Optional, Tuple

from .emu import EmuError
from .kernel16 import add_atom, atom_name, copy_out, delete_atom
from .win16 import Win16, _signed16, api16, const16

WM_CREATE, WM_DESTROY, WM_MOVE, WM_SIZE, WM_ACTIVATE, WM_SETFOCUS, WM_KILLFOCUS = 1, 2, 3, 5, 6, 7, 8
WM_ENABLE, WM_SETREDRAW, WM_SETTEXT, WM_GETTEXT = 0xA, 0xB, 0xC, 0xD
WM_GETTEXTLENGTH, WM_PAINT, WM_CLOSE = 0xE, 0xF, 0x10
WM_QUIT, WM_ERASEBKGND, WM_SHOWWINDOW, WM_SETFONT, WM_GETFONT = 0x12, 0x14, 0x18, 0x30, 0x31
WM_NCCREATE, WM_NCDESTROY, WM_NCCALCSIZE = 0x81, 0x82, 0x83
WM_INITDIALOG, WM_COMMAND, WM_SYSCOMMAND, WM_TIMER = 0x110, 0x111, 0x112, 0x113
WM_INITMENU, WM_INITMENUPOPUP = 0x116, 0x117
WM_MENUSELECT = 0x11F
WM_MDICREATE, WM_MDIDESTROY, WM_MDIACTIVATE, WM_MDIRESTORE = 0x220, 0x221, 0x222, 0x223
WM_MDINEXT, WM_MDIMAXIMIZE = 0x224, 0x225
WM_MDITILE, WM_MDICASCADE, WM_MDIICONARRANGE, WM_MDIGETACTIVE, WM_MDISETMENU = 0x226, 0x227, 0x228, 0x229, 0x230
WM_USER = 0x400

WS_OVERLAPPED, WS_POPUP, WS_CHILD, WS_VISIBLE, WS_DISABLED = 0, 0x80000000, 0x40000000, 0x10000000, 0x08000000
WS_MAXIMIZE, WS_MINIMIZE = 0x01000000, 0x20000000
CW_USEDEFAULT = -0x8000
SCREEN = (1024, 768)
IDOK, IDCANCEL = 1, 2

# USER registers the dialog class by an integer atom, not a name: CreateDialog names it MAKEINTATOM(0x8002), and
# GetClassName spells that atom "#32770" (an integer atom's name is # and its decimal value).
WC_DIALOG = 0x8002
DIALOG_CLASS = f"#{WC_DIALOG}"
GWL_WNDPROC, GWW_HINSTANCE, GWW_HWNDPARENT, GWW_ID, GWL_STYLE, GWL_EXSTYLE = -4, -6, -8, -12, -16, -20


@dataclass
class WindowClass:
    name: str
    wndproc: int  # far pointer, or 0 for a Python class
    extra: int
    style: int = 0
    instance: int = 0
    menu_name: int = 0
    background: int = 0
    atom: int = 0
    python_proc: Optional[Callable] = None


@dataclass
class Window:
    hwnd: int
    cls: WindowClass
    wndproc: int
    parent: int
    style: int
    exstyle: int
    rect: List[int]  # x, y, width, height, relative to the parent's client area
    text: bytes
    ident: int  # a child's id, or a top-level window's menu
    instance: int
    extra: bytearray
    visible: bool = False
    enabled: bool = True
    children: List[int] = field(default_factory=list)
    props: Dict[str, object] = field(default_factory=dict)  # Python-side state: control data, MDI, dialog


def _state(w: Win16) -> dict:
    st = w.state.get("user")
    if st is None:
        st = w.state["user"] = {"classes": {}, "windows": {}, "next_hwnd": 0x1A00, "queue": [], "focus": 0,
                                "active": 0, "capture": 0, "menus": {}, "next_menu": 0x0A06, "timers": {},
                                "hooks": [], "clipboard": {}, "clip_formats": {}}
        st["classes"]["MDICLIENT"] = WindowClass("MDICLIENT", 0, 0, python_proc=_mdi_client_proc)
        for name in ("BUTTON", "EDIT", "STATIC", "LISTBOX", "COMBOBOX", "SCROLLBAR"):
            st["classes"][name] = WindowClass(name, 0, 0, python_proc=control_proc)
        st["classes"][DIALOG_CLASS] = WindowClass(DIALOG_CLASS, 0, 30, atom=WC_DIALOG, python_proc=_dialog_proc)
    return st


def windows(w: Win16) -> Dict[int, Window]:
    return _state(w)["windows"]


def window(w: Win16, hwnd: int) -> Optional[Window]:
    return _state(w)["windows"].get(hwnd)


def _new_hwnd(w: Win16) -> int:
    st = _state(w)
    hwnd = st["next_hwnd"]
    st["next_hwnd"] += 0x5C  # like USER's heap offsets: never small, never a selector
    return hwnd


def _class_name(w: Win16, ptr: int) -> str:
    if ptr >> 16 == 0:
        for name, cls in _state(w)["classes"].items():
            if cls.atom == ptr & 0xFFFF:
                return name
        return f"#{ptr & 0xFFFF}"
    return w.far_cstr(ptr).decode("cp1252").upper()


# ----- message delivery ----------------------------------------------------------------


def send(w: Win16, hwnd: int, msg: int, wparam: int = 0, lparam: int = 0) -> int:
    win = window(w, hwnd)
    if win is None:
        return 0
    if win.wndproc == 0 and win.cls.python_proc is not None:
        return win.cls.python_proc(w, win, msg, wparam & 0xFFFF, lparam & 0xFFFFFFFF)
    return call_wndproc(w, win.wndproc, hwnd, msg, wparam, lparam)


def call_wndproc(w: Win16, proc: int, hwnd: int, msg: int, wparam: int, lparam: int) -> int:
    if proc >> 16 == w.thunk_selector:  # a system class's procedure, subclassed and called on by the program
        name = w.thunks.get(proc & 0xFFFF, "")
        fn = _SYSTEM_PROCS.get(name)
        win = window(w, hwnd)
        return fn(w, win, msg, wparam & 0xFFFF, lparam & 0xFFFFFFFF) if fn and win else 0
    return w.call((proc >> 16, proc & 0xFFFF), "wwwl", (hwnd, msg, wparam, lparam))


@api16("USER", "CallWindowProc", "pwwwl", ret="l")
def CallWindowProc(w, proc, hwnd, msg, wparam, lparam):
    return call_wndproc(w, proc, hwnd, msg, wparam, lparam)


def post(w: Win16, hwnd: int, msg: int, wparam: int = 0, lparam: int = 0) -> None:
    _state(w)["queue"].append((hwnd, msg, wparam & 0xFFFF, lparam & 0xFFFFFFFF))


def has_message(w: Win16) -> bool:
    return bool(_state(w)["queue"])


def _write_msg(w: Win16, p: int, message: Tuple[int, int, int, int]) -> None:
    hwnd, msg, wparam, lparam = message
    w.write(w.lin(p), struct.pack("<HHHIIhh", hwnd, msg, wparam, lparam, 0, 0, 0))


def take_message(w: Win16, name: str, p: int, *args) -> Optional[int]:
    """What the parked GetMessage returns now: 1 with a message written to p, 0 for WM_QUIT, None if none."""
    queue = _state(w)["queue"]
    if not queue:
        return None
    message = queue.pop(0)
    _write_msg(w, p, message)
    return 0 if message[1] == WM_QUIT else 1


@api16("USER", "GetMessage", "pwww")
def GetMessage(w, p, hwnd, low, high):
    queue = _state(w)["queue"]
    if queue:
        message = queue.pop(0)
        _write_msg(w, p, message)
        return 0 if message[1] == WM_QUIT else 1
    w.park(p, "USER.GetMessage", (hwnd, low, high))
    return 0


@api16("USER", "PeekMessage", "pwwww")
def PeekMessage(w, p, hwnd, low, high, flags):
    queue = _state(w)["queue"]
    if not queue:
        return 0
    _write_msg(w, p, queue[0])
    if flags & 1:  # PM_REMOVE
        queue.pop(0)
    return 1


@api16("USER", "PostMessage", "wwwl")
def PostMessage(w, hwnd, msg, wparam, lparam):
    post(w, hwnd, msg, wparam, lparam)
    return 1


@api16("USER", "PostQuitMessage", "s", ret="")
def PostQuitMessage(w, code):
    post(w, 0, WM_QUIT, code)


@api16("USER", "SendMessage", "wwwl", ret="l")
def SendMessage(w, hwnd, msg, wparam, lparam):
    return send(w, hwnd, msg, wparam, lparam)


@api16("USER", "DispatchMessage", "p", ret="l")
def DispatchMessage(w, p):
    hwnd, msg, wparam, lparam = struct.unpack("<HHHI", w.read(w.lin(p), 10))
    if msg == WM_TIMER and lparam:
        return call_wndproc(w, lparam, hwnd, msg, wparam, w.u32(w.lin(p) + 10))
    return send(w, hwnd, msg, wparam, lparam)


const16("USER", "TranslateMessage", "p", 0)
const16("USER", "TranslateAccelerator", "wwp", 0)
const16("USER", "TranslateMDISysAccel", "wp", 0)
const16("USER", "IsDialogMessage", "wp", 0)
const16("USER", "GetMessagePos", "", 0, ret="l")
const16("USER", "GetMessageTime", "", 0, ret="l")
const16("USER", "SetMessageQueue", "w", 1)
const16("USER", "InitApp", "w", 1)


@api16("USER", "DefWindowProc", "wwwl", ret="l")
def DefWindowProc(w, hwnd, msg, wparam, lparam):
    return default_proc(w, hwnd, msg, wparam, lparam)


def default_proc(w: Win16, hwnd: int, msg: int, wparam: int, lparam: int) -> int:
    win = window(w, hwnd)
    if msg == WM_NCCREATE:
        return 1
    if win is None:
        return 0
    if msg == WM_SETTEXT:
        win.text = w.far_cstr(lparam) if lparam >> 16 else b""
        return 1
    if msg == WM_GETTEXT:
        return copy_out(w, lparam, wparam, win.text) if wparam else 0
    if msg == WM_GETTEXTLENGTH:
        return len(win.text)
    if msg == WM_CLOSE:
        destroy_window(w, hwnd)
        return 0
    if msg == WM_ERASEBKGND:
        return 1
    return 0


@api16("USER", "DefFrameProc", "wwwwl", ret="l")
def DefFrameProc(w, hwnd, client, msg, wparam, lparam):
    if msg == WM_SIZE and window(w, client):  # the client fills the frame
        win = window(w, client)
        win.rect = [0, 0, lparam & 0xFFFF, lparam >> 16]
        send(w, client, WM_SIZE, 0, lparam)
        return 0
    if msg == WM_COMMAND and lparam == 0 and window(w, client):
        active = window(w, client).props.get("active", 0)
        if wparam >= window(w, client).props.get("first_child", 0xFFFF) and active:
            return 0
    return default_proc(w, hwnd, msg, wparam, lparam)


@api16("USER", "DefMDIChildProc", "wwwl", ret="l")
def DefMDIChildProc(w, hwnd, msg, wparam, lparam):
    win = window(w, hwnd)
    if msg == WM_CLOSE and win and window(w, win.parent):  # an MDI child is closed by its client
        send(w, win.parent, WM_MDIDESTROY, hwnd, 0)
        return 0
    return default_proc(w, hwnd, msg, wparam, lparam)


# ----- hooks ------------------------------------------------------------------------------------
# One chain per kind, the newest hook first. A hook made by SetWindowsHook is known by its procedure, one made by
# SetWindowsHookEx by the handle it returned. Only the CBT hook's window creation (HCBT_CREATEWND) is called, as
# create_window and dialogs make windows: it is how CTL3D subclasses dialogs. OPW's own hooks are WH_MSGFILTER (-1),
# for F1 in its dialogs, which nothing headless presses.

WH_CBT, HCBT_CREATEWND = 5, 3


def _hooks(w: Win16) -> list:
    return _state(w)["hooks"]  # [kind, proc, handle], newest first


def call_hook(w: Win16, kind: int, code: int, wparam: int, lparam: int, after=None) -> int:
    """Call the hook of `kind` after the one with handle `after` (the first when None); 0 when none is left."""
    chain = [h for h in _hooks(w) if h[0] == kind]
    if after is not None:
        index = next((i for i, h in enumerate(chain) if after in (h[2], h[1])), len(chain))
        chain = chain[index + 1:]
    if not chain:
        return 0
    proc = chain[0][1]
    return w.call((proc >> 16, proc & 0xFFFF), "swl", (code, wparam, lparam))


def cbt_create(w: Win16, hwnd: int, cs: int) -> bool:
    """HCBT_CREATEWND, with a CBT_CREATEWND (the CREATESTRUCT, hwndInsertAfter): False if a hook refused it."""
    if not any(h[0] == WH_CBT for h in _hooks(w)):
        return True
    info = w.far_bytes(struct.pack("<IH", cs, 0), owner="CBT_CREATEWND")
    try:
        return not call_hook(w, WH_CBT, HCBT_CREATEWND, hwnd, info) & 0xFFFFFFFF
    finally:
        w.global_free(info >> 16)


@api16("USER", "DefHookProc", "swlp", ret="l")
def DefHookProc(w, code, wparam, lparam, next_hook):
    """Pass on to the next hook: `next_hook` points to where SetWindowsHook's return (the previous hook) was kept."""
    proc = w.u32(w.lin(next_hook)) if next_hook >> 16 else 0
    return w.call((proc >> 16, proc & 0xFFFF), "swl", (code, wparam, lparam)) if proc else 0


@api16("USER", "SetWindowsHook", "sp", ret="l")
def SetWindowsHook(w, kind, proc):
    """Returns the previous hook of the kind, which the new one passes on to through DefHookProc."""
    previous = next((h[1] for h in _hooks(w) if h[0] == kind), 0)
    _hooks(w).insert(0, [kind, proc, proc])
    return previous


@api16("USER", "UnhookWindowsHook", "sp")
def UnhookWindowsHook(w, kind, proc):
    hooks = _hooks(w)
    for h in hooks:
        if h[0] == kind and h[1] == proc:
            hooks.remove(h)
            return 1
    return 0


@api16("USER", "SetWindowsHookEx", "spww", ret="l")
def SetWindowsHookEx(w, kind, proc, inst, task):
    st = _state(w)
    handle = st["next_hook"] = st.get("next_hook", 0x00C80000) + 0x10000
    _hooks(w).insert(0, [kind, proc, handle])
    return handle


@api16("USER", "UnhookWindowsHookEx", "l")
def UnhookWindowsHookEx(w, handle):
    hooks = _hooks(w)
    for h in hooks:
        if h[2] == handle:
            hooks.remove(h)
            return 1
    return 0


@api16("USER", "CallNextHookEx", "lswl", ret="l")
def CallNextHookEx(w, handle, code, wparam, lparam):
    hook = next((h for h in _hooks(w) if h[2] == handle), None)
    return call_hook(w, hook[0], code, wparam, lparam, after=handle) if hook else 0


# ----- classes and windows ----------------------------------------------------------


@api16("USER", "GetClassInfo", "wpp")
def GetClassInfo(w, inst, name, p):
    """WNDCLASS for a class: a system class's procedure is its thunk, which CallWindowProc and a subclassed
    control's calls reach (CTL3D subclasses the system controls through them)."""
    cls = _state(w)["classes"].get(_class_name(w, name))
    if cls is None:
        return 0
    proc = cls.wndproc or w.thunk(f"USER.{cls.name}Proc")
    w.write(w.lin(p), struct.pack("<HIhhHHHHII", cls.style, proc, 0, cls.extra, cls.instance, 0, 0, cls.background,
                                  cls.menu_name, name))
    return 1



@api16("USER", "RegisterClass", "p")
def RegisterClass(w, p):
    """WNDCLASS: style, lpfnWndProc, cbClsExtra, cbWndExtra, hInstance, hIcon, hCursor, hbrBackground,
    lpszMenuName, lpszClassName."""
    style, proc, _cls_extra, extra, inst, _icon, _cursor, brush, menu, name = struct.unpack(
        "<HIhhHHHHII", w.read(w.lin(p), 26))
    st = _state(w)
    cls_name = _class_name(w, name)
    atom = add_atom(w, cls_name.encode("cp1252"), "classes")
    st["classes"][cls_name] = WindowClass(cls_name, proc, extra, style, inst, menu, brush, atom)
    return atom


@api16("USER", "UnregisterClass", "pw")
def UnregisterClass(w, name, inst):
    return int(_state(w)["classes"].pop(_class_name(w, name), None) is not None)


# The system classes' names as Windows 3.1 registered them, which GetClassName gives back (classes match without case,
# but a program comparing the name it gets, as CTL3D does with lstrcmp, sees these).
SYSTEM_CLASS_NAMES = {"BUTTON": "Button", "EDIT": "Edit", "STATIC": "Static", "LISTBOX": "ListBox",
                      "COMBOBOX": "ComboBox", "COMBOLBOX": "ComboLBox", "SCROLLBAR": "ScrollBar",
                      "MDICLIENT": "MDIClient"}


@api16("USER", "GetClassName", "wps", ret="s")
def GetClassName(w, hwnd, buf, size):
    win = window(w, hwnd)
    if win is None:
        return 0
    name = SYSTEM_CLASS_NAMES.get(win.cls.name, win.cls.name) if win.cls.python_proc else win.cls.name
    return copy_out(w, buf, size, name.encode("cp1252"))


def create_window(w: Win16, exstyle: int, cls_name: str, title: bytes, style: int, x: int, y: int, cx: int, cy: int,
                  parent: int, ident: int, inst: int, param: int, cls_ptr: int = 0, title_ptr: int = 0) -> int:
    st = _state(w)
    cls = st["classes"].get(cls_name)
    if cls is None:
        w.events.append(("CreateWindow", f"unknown class {cls_name}"))
        return 0
    if x == CW_USEDEFAULT:
        x, y = 0, 0
    if cx == CW_USEDEFAULT:
        cx, cy = 640, 480
    if not style & WS_CHILD and ident == 0 and cls.menu_name:
        ident = load_menu(w, cls.instance, cls.menu_name)
    hwnd = _new_hwnd(w)
    win = Window(hwnd, cls, cls.wndproc, parent, style, exstyle, [x, y, cx, cy], title, ident, inst,
                 bytearray(cls.extra), visible=bool(style & WS_VISIBLE), enabled=not style & WS_DISABLED)
    st["windows"][hwnd] = win
    if parent in st["windows"]:
        st["windows"][parent].children.append(hwnd)
    # CREATESTRUCT, which WM_NCCREATE and WM_CREATE point to
    if not cls_ptr:
        cls_ptr = w.far_string(cls_name.encode("cp1252"))
    if not title_ptr:
        title_ptr = w.far_string(title)
    cs = w.far_bytes(struct.pack("<IHHHhhhhIIII", param, inst, ident, parent, cy, cx, y, x, style, title_ptr, cls_ptr,
                                 exstyle), owner="CREATESTRUCT")
    try:
        if not cbt_create(w, hwnd, cs):
            _forget_window(w, hwnd)
            return 0
        if not send(w, hwnd, WM_NCCREATE, 0, cs):
            destroy_window(w, hwnd)
            return 0
        if _signed16(send(w, hwnd, WM_CREATE, 0, cs) & 0xFFFF) == -1:
            destroy_window(w, hwnd)
            return 0
    finally:
        w.global_free(cs >> 16)
    if hwnd in st["windows"]:
        send(w, hwnd, WM_SIZE, 0, (cy & 0xFFFF) << 16 | (cx & 0xFFFF))
        send(w, hwnd, WM_MOVE, 0, (y & 0xFFFF) << 16 | (x & 0xFFFF))
        if style & WS_VISIBLE:
            send(w, hwnd, WM_SHOWWINDOW, 1, 0)
    return hwnd


def _forget_window(w: Win16, hwnd: int) -> None:
    """Take a window out without messages: one a CBT hook refused before it was made."""
    ws = windows(w)
    win = ws.pop(hwnd, None)
    if win is not None and win.parent in ws and hwnd in ws[win.parent].children:
        ws[win.parent].children.remove(hwnd)


def destroy_window(w: Win16, hwnd: int) -> int:
    ws = windows(w)
    win = ws.get(hwnd)
    if win is None:
        return 0
    send(w, hwnd, WM_DESTROY)
    for child in list(win.children):
        destroy_window(w, child)
    send(w, hwnd, WM_NCDESTROY)
    ws.pop(hwnd, None)
    if win.parent in ws and hwnd in ws[win.parent].children:
        ws[win.parent].children.remove(hwnd)
    st = _state(w)
    for key in ("focus", "active", "capture"):
        if st[key] == hwnd:
            st[key] = 0
    return 1


@api16("USER", "CreateWindow", "pplsssswwwp")
def CreateWindow(w, cls, title, style, x, y, cx, cy, parent, menu, inst, param):
    return create_window(w, 0, _class_name(w, cls), w.far_cstr(title) if title >> 16 else b"", style, x, y, cx, cy,
                         parent, menu, inst, param, cls, title)


@api16("USER", "CreateWindowEx", "lpplsssswwwp")
def CreateWindowEx(w, exstyle, cls, title, style, x, y, cx, cy, parent, menu, inst, param):
    return create_window(w, exstyle, _class_name(w, cls), w.far_cstr(title) if title >> 16 else b"", style, x, y, cx,
                         cy, parent, menu, inst, param, cls, title)


@api16("USER", "DestroyWindow", "w")
def DestroyWindow(w, hwnd):
    return destroy_window(w, hwnd)


@api16("USER", "IsWindow", "w")
def IsWindow(w, hwnd):
    return int(hwnd in windows(w))


@api16("USER", "GetParent", "w")
def GetParent(w, hwnd):
    win = window(w, hwnd)
    return win.parent if win else 0


@api16("USER", "GetDesktopWindow", "")
def GetDesktopWindow(w):
    return 0x0FFC


@api16("USER", "GetWindow", "ww")
def GetWindow(w, hwnd, cmd):
    ws = windows(w)
    win = ws.get(hwnd)
    if win is None:
        return 0
    if cmd == 5:  # GW_CHILD
        return win.children[0] if win.children else 0
    if cmd == 4:  # GW_OWNER
        return win.parent if not win.style & WS_CHILD else 0
    siblings = ws[win.parent].children if win.parent in ws else [h for h, x in ws.items() if not x.parent]
    i = siblings.index(hwnd) if hwnd in siblings else 0
    if cmd == 0:
        return siblings[0] if siblings else 0
    if cmd == 1:
        return siblings[-1] if siblings else 0
    if cmd == 2:
        return siblings[i + 1] if i + 1 < len(siblings) else 0
    if cmd == 3:
        return siblings[i - 1] if i > 0 else 0
    return 0


@api16("USER", "FindWindow", "pp")
def FindWindow(w, cls, title):
    want_cls = _class_name(w, cls) if cls else None
    want_title = w.far_cstr(title) if title >> 16 else None
    for hwnd, win in windows(w).items():
        if (want_cls is None or win.cls.name == want_cls) and (want_title is None or win.text == want_title):
            return hwnd
    return 0


def _get_word_or_long(w, hwnd, index, size):
    win = window(w, hwnd)
    if win is None:
        return 0
    if index >= 0:
        return int.from_bytes(win.extra[index:index + size], "little") if index + size <= len(win.extra) else 0
    if index == GWL_WNDPROC:
        return win.wndproc or w.thunk(f"USER.{win.cls.name}Proc")
    if index == GWL_STYLE:
        return win.style
    if index == GWL_EXSTYLE:
        return win.exstyle
    if index == GWW_HINSTANCE:
        return win.instance
    if index == GWW_HWNDPARENT:
        return win.parent
    if index == GWW_ID:
        return win.ident
    return 0


def _set_word_or_long(w, hwnd, index, value, size):
    win = window(w, hwnd)
    if win is None:
        return 0
    old = _get_word_or_long(w, hwnd, index, size)
    if index >= 0:
        if index + size <= len(win.extra):
            win.extra[index:index + size] = (value & ((1 << 8 * size) - 1)).to_bytes(size, "little")
    elif index == GWL_WNDPROC:
        win.wndproc = 0 if value >> 16 == w.thunk_selector and win.cls.python_proc else value
    elif index == GWL_STYLE:
        win.style = value
    elif index == GWL_EXSTYLE:
        win.exstyle = value
    elif index == GWW_ID:
        win.ident = value
    elif index == GWW_HWNDPARENT:
        win.parent = value
    return old


api16("USER", "GetWindowWord", "ws")(lambda w, h, i: _get_word_or_long(w, h, i, 2))
api16("USER", "GetWindowLong", "ws", ret="l")(lambda w, h, i: _get_word_or_long(w, h, i, 4))
api16("USER", "SetWindowWord", "wsw")(lambda w, h, i, v: _set_word_or_long(w, h, i, v, 2))
api16("USER", "SetWindowLong", "wsl", ret="l")(lambda w, h, i, v: _set_word_or_long(w, h, i, v, 4))


@api16("USER", "GetWindowText", "wps", ret="s")
def GetWindowText(w, hwnd, buf, size):
    return send(w, hwnd, WM_GETTEXT, size, buf) & 0xFFFF


@api16("USER", "SetWindowText", "wp", ret="")
def SetWindowText(w, hwnd, text):
    send(w, hwnd, WM_SETTEXT, 0, text)


def _write_rect(w, p, left, top, right, bottom):
    w.write(w.lin(p), struct.pack("<4h", left, top, right, bottom))


def read_rect(w, p) -> List[int]:
    return list(struct.unpack("<4h", w.read(w.lin(p), 8)))


@api16("USER", "GetClientRect", "wp", ret="")
def GetClientRect(w, hwnd, p):
    win = window(w, hwnd)
    width, height = (win.rect[2], win.rect[3]) if win else SCREEN
    _write_rect(w, p, 0, 0, width, height)


def screen_origin(w: Win16, hwnd: int) -> Tuple[int, int]:
    x = y = 0
    ws = windows(w)
    while hwnd in ws:
        x += ws[hwnd].rect[0]
        y += ws[hwnd].rect[1]
        hwnd = ws[hwnd].parent
    return x, y


@api16("USER", "GetWindowRect", "wp", ret="")
def GetWindowRect(w, hwnd, p):
    win = window(w, hwnd)
    if win is None:
        _write_rect(w, p, 0, 0, *SCREEN)
        return
    x, y = screen_origin(w, hwnd)
    _write_rect(w, p, x, y, x + win.rect[2], y + win.rect[3])


@api16("USER", "ClientToScreen", "wp", ret="")
def ClientToScreen(w, hwnd, p):
    x, y = struct.unpack("<hh", w.read(w.lin(p), 4))
    ox, oy = screen_origin(w, hwnd)
    w.write(w.lin(p), struct.pack("<hh", x + ox, y + oy))


@api16("USER", "ScreenToClient", "wp", ret="")
def ScreenToClient(w, hwnd, p):
    x, y = struct.unpack("<hh", w.read(w.lin(p), 4))
    ox, oy = screen_origin(w, hwnd)
    w.write(w.lin(p), struct.pack("<hh", x - ox, y - oy))


@api16("USER", "MoveWindow", "wsssss", ret="")
def MoveWindow(w, hwnd, x, y, cx, cy, repaint):
    win = window(w, hwnd)
    if win is None:
        return
    moved, sized = win.rect[:2] != [x, y], win.rect[2:] != [cx, cy]
    win.rect = [x, y, cx, cy]
    if sized:
        send(w, hwnd, WM_SIZE, 0, (cy & 0xFFFF) << 16 | (cx & 0xFFFF))
    if moved:
        send(w, hwnd, WM_MOVE, 0, (y & 0xFFFF) << 16 | (x & 0xFFFF))


@api16("USER", "GetWindowPlacement", "wp")
def GetWindowPlacement(w, hwnd, p):
    win = window(w, hwnd)
    rect = win.rect if win else [0, 0, *SCREEN]
    w.write(w.lin(p), struct.pack("<HHH4h4h", 22, 0, 1, -1, -1, -1, -1, rect[0], rect[1], rect[0] + rect[2],
                                  rect[1] + rect[3]))
    return 1


@api16("USER", "ShowWindow", "ws")
def ShowWindow(w, hwnd, cmd):
    win = window(w, hwnd)
    if win is None:
        return 0
    was = win.visible
    win.visible = cmd != 0
    if win.visible != was:
        send(w, hwnd, WM_SHOWWINDOW, int(win.visible), 0)
    if cmd == 3 and win.parent:  # SW_SHOWMAXIMIZED: fill the parent
        parent = window(w, win.parent)
        if parent:
            MoveWindow(w, hwnd, 0, 0, parent.rect[2], parent.rect[3], 1)
    return int(was)


api16("USER", "IsWindowVisible", "w")(lambda w, h: int(bool(window(w, h) and window(w, h).visible)))
api16("USER", "IsIconic", "w")(lambda w, h: 0)
api16("USER", "IsWindowEnabled", "w")(lambda w, h: int(bool(window(w, h) and window(w, h).enabled)))


@api16("USER", "EnableWindow", "ww")
def EnableWindow(w, hwnd, enable):
    win = window(w, hwnd)
    if win is None:
        return 0
    was_disabled = not win.enabled
    win.enabled = bool(enable)
    if was_disabled == bool(enable):
        send(w, hwnd, WM_ENABLE, enable, 0)
    return int(was_disabled)


def _swap(w, key, value):
    st = _state(w)
    old, st[key] = st[key], value
    return old


@api16("USER", "SetFocus", "w")
def SetFocus(w, hwnd):
    old = _swap(w, "focus", hwnd)
    if old != hwnd:
        if old in windows(w):
            send(w, old, WM_KILLFOCUS, hwnd, 0)
        if hwnd in windows(w):
            send(w, hwnd, WM_SETFOCUS, old, 0)
    return old


api16("USER", "GetFocus", "")(lambda w: _state(w)["focus"])
api16("USER", "SetActiveWindow", "w")(lambda w, h: _swap(w, "active", h))
api16("USER", "GetActiveWindow", "")(lambda w: _state(w)["active"])
api16("USER", "SetCapture", "w")(lambda w, h: _swap(w, "capture", h))
api16("USER", "ReleaseCapture", "", ret="")(lambda w: _swap(w, "capture", 0) and None)
const16("USER", "BringWindowToTop", "w", 0, ret="")
const16("USER", "UpdateWindow", "w", 0, ret="")
const16("USER", "InvalidateRect", "wpw", 0, ret="")
const16("USER", "ValidateRect", "wp", 0, ret="")
const16("USER", "ScrollWindow", "wsspp", 0, ret="")


@api16("USER", "GetUpdateRect", "wpw")
def GetUpdateRect(w, hwnd, p, erase):
    if p >> 16:
        _write_rect(w, p, 0, 0, 0, 0)
    return 0


@api16("USER", "SetTimer", "wwwp")
def SetTimer(w, hwnd, ident, ms, proc):
    _state(w)["timers"][(hwnd, ident)] = (ms, proc)
    return ident or 1


@api16("USER", "KillTimer", "ww")
def KillTimer(w, hwnd, ident):
    return int(_state(w)["timers"].pop((hwnd, ident), None) is not None)


# ----- scroll bars ------------------------------------------------------------------


def _scroll(w, hwnd, bar):
    win = window(w, hwnd)
    if win is None:
        return {"pos": 0, "range": (0, 0)}
    return win.props.setdefault(f"scroll{bar}", {"pos": 0, "range": (0, 0)})


@api16("USER", "SetScrollPos", "wssw", ret="s")
def SetScrollPos(w, hwnd, bar, pos, redraw):
    sb = _scroll(w, hwnd, bar)
    old, sb["pos"] = sb["pos"], pos
    return old


api16("USER", "GetScrollPos", "ws", ret="s")(lambda w, h, b: _scroll(w, h, b)["pos"])


@api16("USER", "SetScrollRange", "wsssw", ret="")
def SetScrollRange(w, hwnd, bar, low, high, redraw):
    _scroll(w, hwnd, bar)["range"] = (low, high)


@api16("USER", "GetScrollRange", "wspp", ret="")
def GetScrollRange(w, hwnd, bar, plow, phigh):
    low, high = _scroll(w, hwnd, bar)["range"]
    w.write(w.lin(plow), struct.pack("<h", low))
    w.write(w.lin(phigh), struct.pack("<h", high))


# ----- painting -------------------------------------------------------------------


@api16("USER", "BeginPaint", "wp")
def BeginPaint(w, hwnd, p):
    from . import gdi16

    hdc = gdi16.new_dc(w)
    win = window(w, hwnd)
    width, height = (win.rect[2], win.rect[3]) if win else (0, 0)
    w.write(w.lin(p), struct.pack("<HH4hHH16s", hdc, 0, 0, 0, width, height, 0, 0, bytes(16)))
    return hdc


@api16("USER", "EndPaint", "wp", ret="")
def EndPaint(w, hwnd, p):
    from . import gdi16

    gdi16.release_dc(w, w.u16(w.lin(p)))


# ----- MDI ---------------------------------------------------------------------------


def _mdi_client_proc(w: Win16, win: Window, msg: int, wparam: int, lparam: int) -> int:
    if msg == WM_NCCREATE:
        return 1
    if msg == WM_CREATE:  # CLIENTCREATESTRUCT: hWindowMenu, idFirstChild
        params = w.u32(w.lin(lparam))
        if params >> 16:
            menu, first = struct.unpack("<HH", w.read(w.lin(params), 4))
            win.props.update(window_menu=menu, first_child=first)
        return 0
    if msg == WM_MDICREATE:
        # MDICREATESTRUCT: szClass, szTitle, hOwner, x, y, cx, cy, style, lParam
        cls, title, owner, x, y, cx, cy, style, param = struct.unpack("<IIHhhhhII", w.read(w.lin(lparam), 26))
        if cx == CW_USEDEFAULT:
            x, y, cx, cy = 0, 0, win.rect[2], win.rect[3]
        children = [h for h in win.children if window(w, h)]
        ident = win.props.get("first_child", 0) + len(children)
        child = create_window(w, 0x40, _class_name(w, cls), w.far_cstr(title) if title >> 16 else b"",
                              style | WS_CHILD | WS_VISIBLE, x, y, cx, cy, win.hwnd, ident, owner, lparam, cls, title)
        if child:
            _mdi_activate(w, win, child)
        return child
    if msg == WM_MDIGETACTIVE:
        return win.props.get("active", 0)
    if msg == WM_MDIACTIVATE:
        _mdi_activate(w, win, wparam)
        return 0
    if msg == WM_MDIDESTROY:
        if win.props.get("active") == wparam:
            _mdi_activate(w, win, 0)
        destroy_window(w, wparam)
        rest = [h for h in win.children if window(w, h)]
        if rest and not win.props.get("active"):
            _mdi_activate(w, win, rest[-1])
        return 0
    if msg in (WM_MDIMAXIMIZE, WM_MDIRESTORE):
        return 0
    if msg == WM_MDISETMENU:
        return 0
    return 0


def _mdi_activate(w: Win16, client: Window, child: int) -> None:
    """Windows 3.1's WM_MDIACTIVATE to the children: wParam TRUE for the one activated, lParam
    MAKELONG(activated, deactivated)."""
    old = client.props.get("active", 0)
    if old == child:
        return
    client.props["active"] = child
    if old and window(w, old):
        send(w, old, WM_MDIACTIVATE, 0, (old << 16) | child)
    if child:
        send(w, child, WM_MDIACTIVATE, 1, (old << 16) | child)


# ----- dialogs and controls ---------------------------------------------------------

BM_GETCHECK, BM_SETCHECK, BM_GETSTATE, BM_SETSTATE, BM_SETSTYLE = 0x400, 0x401, 0x402, 0x403, 0x404
EM_GETSEL, EM_SETSEL, EM_LIMITTEXT = 0x400, 0x401, 0x415
WM_GETDLGCODE = 0x87
LB_ERR = 0xFFFF

# Windows 3.1's list and combo box messages, to the operations they share
LISTBOX = {0x401: "add", 0x402: "insert", 0x403: "delete", 0x405: "reset", 0x406: "setsel", 0x407: "setcursel",
           0x408: "getsel", 0x409: "getcursel", 0x40A: "gettext", 0x40B: "gettextlen", 0x40C: "count",
           0x40D: "select", 0x40F: "gettop", 0x410: "find", 0x411: "getselcount", 0x412: "getselitems",
           0x418: "settop", 0x41A: "getdata", 0x41B: "setdata", 0x41C: "selrange", 0x41F: "setcaret",
           0x420: "getcaret", 0x421: "setheight", 0x422: "getheight", 0x423: "findexact"}
COMBOBOX = {0x403: "add", 0x404: "delete", 0x406: "count", 0x407: "getcursel", 0x408: "gettext",
            0x409: "gettextlen", 0x40A: "insert", 0x40B: "reset", 0x40C: "find", 0x40D: "select", 0x40E: "setcursel",
            0x410: "getdata", 0x411: "setdata", 0x413: "setheight", 0x414: "getheight", 0x418: "findexact"}


def _control(win: Window) -> dict:
    return win.props.setdefault("control", {"check": 0, "items": [], "cursel": -1, "selected": set()})


def control_proc(w: Win16, win: Window, msg: int, wparam: int, lparam: int) -> int:
    """The window procedure of a standard control, with Windows 3.1's messages."""
    st = _control(win)
    kind = win.cls.name
    if msg == WM_NCCREATE:
        return 1
    if msg in (WM_SETTEXT, WM_GETTEXT, WM_GETTEXTLENGTH):
        return default_proc(w, win.hwnd, msg, wparam, lparam)
    if msg == WM_SETFONT:
        st["font"] = wparam
        return 0
    if msg == WM_GETFONT:
        return st.get("font", 0)
    if msg == WM_GETDLGCODE:
        if kind == "BUTTON":
            style = win.style & 0xF
            if style in (4, 9):
                return 0x2000 | 0x40
            return 0x2000 | {0: 0x20, 1: 0x10}.get(style, 0)
        if kind == "EDIT":
            return 0x80 | 0x8 | 0x1
        return 0
    if kind == "BUTTON":
        if msg == BM_GETCHECK:
            return st["check"]
        if msg == BM_SETCHECK:
            st["check"] = wparam
            if wparam and win.style & 0xF in (4, 9):  # radio buttons: clear the others in the group
                for other in _siblings(w, win):
                    if other is not win and other.cls.name == "BUTTON" and other.style & 0xF in (4, 9):
                        _control(other)["check"] = 0
            return 0
        if msg == BM_GETSTATE:
            return st["check"] | (4 if st.get("pushed") else 0)
        if msg == BM_SETSTATE:
            st["pushed"] = bool(wparam)
            return 0
        return 0
    if kind == "EDIT":
        if msg == EM_LIMITTEXT:
            st["limit"] = wparam
        if msg == EM_GETSEL:
            return len(win.text) << 16
        return 0
    table = LISTBOX if kind == "LISTBOX" else COMBOBOX if kind == "COMBOBOX" else {}
    op = table.get(msg)
    if op is None:
        return 0
    return _list_op(w, win, st, op, wparam, lparam)


def _list_op(w: Win16, win: Window, st: dict, op: str, wparam: int, lparam: int) -> int:
    items = st["items"]
    # an owner-drawn list without LBS_HASSTRINGS (CBS_HASSTRINGS) keeps item data, not strings
    if win.cls.name == "LISTBOX":
        no_strings = bool(win.style & 0x30) and not win.style & 0x40
        sort = win.style & 0x2  # LBS_SORT
    else:
        no_strings = bool(win.style & 0x30) and not win.style & 0x200
        sort = win.style & 0x100  # CBS_SORT (0x2 is part of CBS_DROPDOWNLIST)
    if op in ("add", "insert"):
        entry = [b"", lparam] if no_strings else [w.far_cstr(lparam) if lparam >> 16 else b"", 0]
        if op == "add":
            if sort and not no_strings:
                index = next((i for i, (t, _) in enumerate(items) if t.lower() > entry[0].lower()), len(items))
            else:
                index = len(items)
        else:
            index = len(items) if wparam == 0xFFFF else wparam
        items.insert(index, entry)
        return index
    if op == "delete":
        if wparam < len(items):
            del items[wparam]
        return len(items)
    if op == "reset":
        items.clear()
        st["cursel"] = -1
        st["selected"] = set()
        return 0
    if op == "count":
        return len(items)
    if op == "setcursel":
        st["cursel"] = -1 if wparam == 0xFFFF or wparam >= len(items) else wparam
        if win.cls.name == "COMBOBOX":
            win.text = items[st["cursel"]][0] if st["cursel"] >= 0 else b""
        return st["cursel"] & 0xFFFF
    if op == "getcursel":
        return st["cursel"] & 0xFFFF
    if op in ("gettext", "gettextlen"):
        if wparam >= len(items):
            return LB_ERR
        if no_strings:
            if op == "gettext":
                w.write(w.lin(lparam), struct.pack("<I", items[wparam][1]))
            return 4
        if op == "gettext":
            w.write(w.lin(lparam), items[wparam][0] + b"\0")
        return len(items[wparam][0])
    if op in ("find", "findexact", "select"):
        start = -1 if wparam == 0xFFFF else _signed16(wparam)
        text = w.far_cstr(lparam).lower() if lparam >> 16 else None
        order = list(range(start + 1, len(items))) + list(range(0, start + 1))
        for i in order:
            t, data = items[i]
            if no_strings:
                hit = data == lparam
            else:
                hit = t.lower() == text if op == "findexact" else t.lower().startswith(text)
            if hit:
                if op == "select":
                    st["cursel"] = i
                    if win.cls.name == "COMBOBOX":
                        win.text = t
                return i
        return LB_ERR
    if op == "getdata":
        return items[wparam][1] if wparam < len(items) else 0xFFFFFFFF
    if op == "setdata":
        if wparam < len(items):
            items[wparam][1] = lparam
            return 0
        return LB_ERR
    if op == "getsel":
        return int(wparam in st["selected"] or wparam == st["cursel"])
    if op == "setsel":
        index = lparam & 0xFFFF
        targets = range(len(items)) if index == 0xFFFF else [index]
        for i in targets:
            (st["selected"].add if wparam else st["selected"].discard)(i)
        return 0
    if op == "selrange":
        for i in range(lparam & 0xFFFF, (lparam >> 16) + 1):
            (st["selected"].add if wparam else st["selected"].discard)(i)
        return 0
    if op == "getselcount":
        return len(st["selected"])
    if op == "getselitems":
        chosen = sorted(st["selected"])[:wparam]
        w.write(w.lin(lparam), struct.pack(f"<{len(chosen)}H", *chosen))
        return len(chosen)
    if op == "gettop":
        return st.get("top", 0)
    if op == "settop":
        st["top"] = wparam
        return 0
    if op == "getcaret":
        return st.get("caret", max(st["cursel"], 0))
    if op == "setcaret":
        st["caret"] = wparam
        return 0
    if op == "getheight":
        return st.get("height", 13)
    if op == "setheight":
        st["height"] = lparam & 0xFFFF
        return 0
    return 0


_SYSTEM_PROCS = {f"USER.{name}Proc": control_proc for name in ("BUTTON", "EDIT", "STATIC", "LISTBOX", "COMBOBOX",
                                                                 "SCROLLBAR")}


def _siblings(w: Win16, win: Window) -> List[Window]:
    parent = window(w, win.parent)
    return [windows(w)[h] for h in parent.children if h in windows(w)] if parent else []


def _dialog_proc(w: Win16, win: Window, msg: int, wparam: int, lparam: int) -> int:
    """Messages to a dialog go to the program's dialog procedure; what it doesn't handle, DefDlgProc does."""
    if msg == WM_NCCREATE:
        return 1
    proc = win.props.get("dlgproc", 0)
    if proc:
        handled = w.call((proc >> 16, proc & 0xFFFF), "wwwl", (win.hwnd, msg, wparam, lparam)) & 0xFFFF
        if handled:
            return handled
    if msg == WM_GETFONT:
        return win.props.get("font", 0)
    if msg == WM_CLOSE:
        _end(w, win.hwnd, IDCANCEL)
    return 0


@dataclass
class Dialog:
    """What a dialog script sees: the controls, and ways to act on them as a user would."""

    w: Win16
    hwnd: int
    name: object
    ended: bool = False
    result: int = IDCANCEL
    log: List[str] = field(default_factory=list)

    def item(self, ident: int) -> Window:
        return windows(self.w)[GetDlgItem(self.w, self.hwnd, ident)]

    def controls(self) -> Dict[int, dict]:
        out = {}
        for h in window(self.w, self.hwnd).children:
            win = window(self.w, h)
            st = win.props.get("control", {})
            out[win.ident] = {"class": win.cls.name, "text": win.text.decode("cp1252", "replace"),
                              "check": st.get("check"), "cursel": st.get("cursel"),
                              "items": [t.decode("cp1252", "replace") for t, _ in st.get("items", [])]}
        return out

    def text(self, ident: int) -> str:
        return self.item(ident).text.decode("cp1252", "replace")

    def set_text(self, ident: int, text: str) -> None:
        self.item(ident).text = text.encode("cp1252")
        self._notify(ident, 0x0300)  # EN_CHANGE

    def check(self, ident: int, on: bool = True) -> None:
        control_proc(self.w, self.item(ident), BM_SETCHECK, int(on), 0)
        self._notify(ident, 0)  # BN_CLICKED

    def select(self, ident: int, index: int) -> None:
        """Choose item `index` of a list or combo box, as a click would."""
        win = self.item(ident)
        st = _control(win)
        st["cursel"] = index
        if win.cls.name == "COMBOBOX" and 0 <= index < len(st["items"]):
            win.text = st["items"][index][0]
        self._notify(ident, 1)  # LBN_SELCHANGE, CBN_SELCHANGE

    def select_text(self, ident: int, text: str) -> None:
        items = [t.decode("cp1252") for t, _ in _control(self.item(ident))["items"]]
        self.select(ident, items.index(text))

    def double_click(self, ident: int) -> None:
        self._notify(ident, 2)  # LBN_DBLCLK

    def click(self, ident: int) -> None:
        self._notify(ident, 0)

    def ok(self) -> None:
        self.click(IDOK)

    def cancel(self) -> None:
        self.click(IDCANCEL)

    def _notify(self, ident: int, code: int) -> None:
        if self.ended:
            return
        ctrl = GetDlgItem(self.w, self.hwnd, ident)
        self.log.append(f"{code:#x} from {ident}")
        send(self.w, self.hwnd, WM_COMMAND, ident, (code << 16) | ctrl)


def _template(w: Win16, inst: int, name: int):
    data = w.resource(inst, 5, name)
    if data is None:
        raise EmuError("resource", f"no dialog template {name:#x} in module {inst:#x}", 0)
    key = name & 0xFFFF if name >> 16 == 0 else w.far_cstr(name).decode("latin-1").upper()
    return key, data


def _parse_template(data: bytes):
    """A Windows 3.x dialog template: (style, title, rect, font, [(id, class, text, style, rect)])."""
    from . import orgplus3

    style, count = struct.unpack_from("<IB", data, 0)
    rect = list(struct.unpack_from("<4h", data, 5))
    _menu, pos = orgplus3._string(data, 13)
    _cls, pos = orgplus3._string(data, pos)
    title, pos = orgplus3._string(data, pos)
    font = None
    if style & 0x40:
        points = struct.unpack_from("<H", data, pos)[0]
        face, pos = orgplus3._string(data, pos + 2)
        font = (points, face)
    controls = []
    for _ in range(count):
        x, y, cx, cy, ident, cstyle = struct.unpack_from("<5HI", data, pos)
        pos += 14
        if data[pos] & 0x80:
            kind, pos = orgplus3._CLASSES.get(data[pos], hex(data[pos])).upper(), pos + 1
        else:
            kind, pos = orgplus3._string(data, pos)
            kind = kind.upper()
        text, pos = orgplus3._string(data, pos)
        pos += 1 + data[pos]
        controls.append((ident, kind, text, cstyle, [_signed16(v) for v in (x, y, cx, cy)]))
    return style, title, rect, font, controls


def _build_dialog(w: Win16, key, data: bytes, parent: int, proc: int, inst: int) -> int:
    style, title, rect, font, controls = _parse_template(data)
    st = _state(w)
    hwnd = _new_hwnd(w)
    win = Window(hwnd, st["classes"][DIALOG_CLASS], 0, parent, style, 0, rect, title.encode("cp1252"), 0, inst,
                 bytearray(30))
    win.props["dlgproc"] = proc
    st["windows"][hwnd] = win
    _cbt_existing(w, win)
    if font:
        from . import gdi16

        win.props["font"] = gdi16.make_font(w, -(font[0] * 96 // 72), font[1].encode("latin-1"))
    for ident, kind, text, cstyle, crect in controls:
        if kind in st["classes"] and st["classes"][kind].python_proc is not None:
            child = _new_hwnd(w)
            st["windows"][child] = Window(child, st["classes"][kind], 0, hwnd, cstyle | WS_CHILD, 0, crect,
                                          text.encode("cp1252"), ident, inst, bytearray(), visible=True)
            win.children.append(child)
            if font:
                _control(st["windows"][child])["font"] = win.props["font"]
            _cbt_existing(w, st["windows"][child])
        elif kind in st["classes"]:  # one of the program's own classes, or a DLL's: its procedure runs
            create_window(w, 0, kind, text.encode("cp1252"), cstyle | WS_CHILD, *crect, hwnd, ident, inst, 0)
        else:
            w.events.append(("dialog control of unknown class", key, kind, ident))
            child = _new_hwnd(w)
            st["windows"][child] = Window(child, st["classes"]["STATIC"], 0, hwnd, cstyle | WS_CHILD, 0, crect,
                                          text.encode("cp1252"), ident, inst, bytearray(), visible=True)
            win.children.append(child)
    return hwnd


def _cbt_existing(w: Win16, win: Window) -> None:
    """The CBT hook's HCBT_CREATEWND for a window the harness makes itself (a dialog and its system controls), with
    the CREATESTRUCT CreateWindow would have given it."""
    if not any(h[0] == WH_CBT for h in _hooks(w)):
        return
    x, y, cx, cy = win.rect
    cls_ptr = WC_DIALOG if win.cls.atom == WC_DIALOG else w.far_string(win.cls.name.encode("cp1252"))
    title_ptr = w.far_string(win.text)
    cs = w.far_bytes(struct.pack("<IHHHhhhhIIII", 0, win.instance, win.ident, win.parent, cy, cx, y, x, win.style,
                                 title_ptr, cls_ptr, win.exstyle), owner="CREATESTRUCT")
    try:
        cbt_create(w, win.hwnd, cs)
    finally:
        for p in (cs, title_ptr, cls_ptr):
            if p >> 16:
                w.global_free(p >> 16)


def run_modal(w: Win16, key, data: bytes, parent: int, proc: int, param: int, inst: int) -> int:
    hwnd = _build_dialog(w, key, data, parent, proc, inst)
    dialog = Dialog(w, hwnd, key)
    window(w, hwnd).props["dialog"] = dialog
    scripts = w.state.get("dialog_scripts", {})
    script = scripts.get(key, scripts.get("*"))
    try:
        result = send(w, hwnd, WM_INITDIALOG, _state(w)["focus"], param)
        if result:
            first = next((h for h in window(w, hwnd).children if window(w, h)), 0)
            _state(w)["focus"] = first
        if script is not None and not dialog.ended:
            script(dialog)
        if not dialog.ended:
            dialog.cancel()
        if not dialog.ended:
            raise EmuError("dialog", f"dialog {key!r} didn't end when cancelled", 0)
    finally:
        w.events.append(("dialog", key, dialog.result, list(dialog.log)))
        destroy_window(w, hwnd)
    return dialog.result


def _end(w: Win16, hwnd: int, result: int) -> int:
    win = window(w, hwnd)
    dialog = win.props.get("dialog") if win else None
    if dialog is None:
        if win is not None:  # a modeless dialog: EndDialog hides it
            win.visible = False
            return 1
        return 0
    dialog.ended, dialog.result = True, result
    return 1


@api16("USER", "DialogBox", "wpwp", ret="s")
def DialogBox(w, inst, name, parent, proc):
    key, data = _template(w, inst, name)
    return run_modal(w, key, data, parent & 0xFFFF, proc, 0, inst)


@api16("USER", "DialogBoxParam", "wpwpl", ret="s")
def DialogBoxParam(w, inst, name, parent, proc, param):
    key, data = _template(w, inst, name)
    return run_modal(w, key, data, parent, proc, param, inst)


@api16("USER", "CreateDialog", "wpwp")
def CreateDialog(w, inst, name, parent, proc):
    key, data = _template(w, inst, name)
    hwnd = _build_dialog(w, key, data, parent, proc, inst)
    send(w, hwnd, WM_INITDIALOG, 0, 0)
    return hwnd


@api16("USER", "EndDialog", "ws", ret="")
def EndDialog(w, hwnd, result):
    _end(w, hwnd, result & 0xFFFF)


@api16("USER", "GetDlgItem", "ws")
def GetDlgItem(w, hwnd, ident):
    win = window(w, hwnd)
    if win is None:
        return 0
    for child in win.children:
        c = window(w, child)
        if c and c.ident == ident & 0xFFFF:
            return child
    return 0


@api16("USER", "GetDlgCtrlID", "w")
def GetDlgCtrlID(w, hwnd):
    win = window(w, hwnd)
    return win.ident if win else 0


@api16("USER", "SendDlgItemMessage", "wswwl", ret="l")
def SendDlgItemMessage(w, hwnd, ident, msg, wparam, lparam):
    return send(w, GetDlgItem(w, hwnd, ident), msg, wparam, lparam)


@api16("USER", "SetDlgItemText", "wsp", ret="")
def SetDlgItemText(w, hwnd, ident, text):
    send(w, GetDlgItem(w, hwnd, ident), WM_SETTEXT, 0, text)


@api16("USER", "GetDlgItemText", "wsps", ret="s")
def GetDlgItemText(w, hwnd, ident, buf, size):
    return send(w, GetDlgItem(w, hwnd, ident), WM_GETTEXT, size, buf) & 0xFFFF


@api16("USER", "SetDlgItemInt", "wsww", ret="")
def SetDlgItemInt(w, hwnd, ident, value, signed):
    text = str(_signed16(value) if signed else value).encode()
    win = window(w, GetDlgItem(w, hwnd, ident))
    if win:
        win.text = text


@api16("USER", "GetDlgItemInt", "wspw")
def GetDlgItemInt(w, hwnd, ident, ok, signed):
    win = window(w, GetDlgItem(w, hwnd, ident))
    text = win.text.strip() if win else b""
    try:
        value, good = int(text), 1
    except ValueError:
        value, good = 0, 0
    if ok >> 16:
        w.write(w.lin(ok), struct.pack("<H", good))
    return value & 0xFFFF


@api16("USER", "CheckDlgButton", "wsw", ret="")
def CheckDlgButton(w, hwnd, ident, check):
    send(w, GetDlgItem(w, hwnd, ident), BM_SETCHECK, check, 0)


@api16("USER", "IsDlgButtonChecked", "ws")
def IsDlgButtonChecked(w, hwnd, ident):
    return send(w, GetDlgItem(w, hwnd, ident), BM_GETCHECK, 0, 0) & 0xFFFF


@api16("USER", "CheckRadioButton", "wsss", ret="")
def CheckRadioButton(w, hwnd, first, last, check):
    for ident in range(first, last + 1):
        send(w, GetDlgItem(w, hwnd, ident), BM_SETCHECK, int(ident == check), 0)


# ----- menus ---------------------------------------------------------------------------
# A menu is a list of [flags, id or submenu handle, text].

MF_GRAYED, MF_DISABLED, MF_BITMAP, MF_CHECKED, MF_POPUP, MF_MENUBARBREAK, MF_MENUBREAK, MF_END = (
    1, 2, 4, 8, 0x10, 0x20, 0x40, 0x80)
MF_OWNERDRAW, MF_SEPARATOR, MF_BYPOSITION = 0x100, 0x800, 0x400


def menus(w: Win16) -> Dict[int, list]:
    return _state(w)["menus"]


def _new_menu(w: Win16, items: list) -> int:
    st = _state(w)
    handle = st["next_menu"]
    st["next_menu"] += 0x14
    st["menus"][handle] = items
    return handle


def _parse_menu(w: Win16, data: bytes, pos: int) -> Tuple[int, int]:
    items = []
    while pos < len(data):
        flags = struct.unpack_from("<H", data, pos)[0]
        pos += 2
        if flags & MF_POPUP:
            end = data.index(b"\0", pos)
            text = data[pos:end]
            sub, pos = _parse_menu(w, data, end + 1)
            items.append([flags & ~MF_END, sub, text])
        else:
            ident = struct.unpack_from("<H", data, pos)[0]
            end = data.index(b"\0", pos + 2)
            items.append([(flags & ~MF_END) | (MF_SEPARATOR if ident == 0 and end == pos + 2 else 0), ident,
                          data[pos + 2:end]])
            pos = end + 1
        if flags & MF_END:
            break
    return _new_menu(w, items), pos


def load_menu(w: Win16, inst: int, name: int) -> int:
    data = w.resource(inst, 4, name)
    return _parse_menu(w, data, 4)[0] if data is not None else 0


@api16("USER", "LoadMenu", "wp")
def LoadMenu(w, inst, name):
    return load_menu(w, inst, name)


def _find(w: Win16, menu: int, item: int, flags: int):
    """(list, index) of a menu item, by position or by command id (searching submenus)."""
    items = menus(w).get(menu)
    if items is None:
        return None
    if flags & MF_BYPOSITION:
        return (items, item) if item < len(items) else None
    for i, entry in enumerate(items):
        if entry[0] & MF_POPUP:
            found = _find(w, entry[1], item, flags)
            if found:
                return found
        elif entry[1] == item:
            return items, i
    return None


def find_command(w: Win16, menu: int, ident: int):
    found = _find(w, menu, ident, 0)
    return found[0][found[1]] if found else None


@api16("USER", "GetMenu", "w")
def GetMenu(w, hwnd):
    win = window(w, hwnd)
    return win.ident if win and not win.style & WS_CHILD else 0


@api16("USER", "SetMenu", "ww")
def SetMenu(w, hwnd, menu):
    win = window(w, hwnd)
    if win:
        win.ident = menu
    return 1


@api16("USER", "GetSubMenu", "ws")
def GetSubMenu(w, menu, pos):
    items = menus(w).get(menu, [])
    return items[pos][1] if 0 <= pos < len(items) and items[pos][0] & MF_POPUP else 0


@api16("USER", "GetSystemMenu", "ww")
def GetSystemMenu(w, hwnd, revert):
    win = window(w, hwnd)
    if win is None:
        return 0
    if "system_menu" not in win.props:
        win.props["system_menu"] = _new_menu(w, [[0, 0xF120, b"&Restore"], [0, 0xF010, b"&Move"],
                                                 [0, 0xF000, b"&Size"], [0, 0xF020, b"Mi&nimize"],
                                                 [0, 0xF030, b"Ma&ximize"], [MF_SEPARATOR, 0, b""],
                                                 [0, 0xF060, b"&Close\tAlt+F4"]])
    return win.props["system_menu"]


api16("USER", "GetMenuItemCount", "w", ret="s")(lambda w, m: len(menus(w)[m]) if m in menus(w) else -1)


@api16("USER", "GetMenuItemID", "ws")
def GetMenuItemID(w, menu, pos):
    items = menus(w).get(menu, [])
    if not 0 <= pos < len(items):
        return 0xFFFF
    return 0xFFFF if items[pos][0] & MF_POPUP else items[pos][1]


@api16("USER", "GetMenuState", "www")
def GetMenuState(w, menu, item, flags):
    found = _find(w, menu, item, flags)
    if not found:
        return 0xFFFF
    entry = found[0][found[1]]
    if entry[0] & MF_POPUP:
        return (len(menus(w).get(entry[1], [])) << 8) | (entry[0] & 0xFF)
    return entry[0] & 0xFFFF


@api16("USER", "GetMenuString", "wwpsw", ret="s")
def GetMenuString(w, menu, item, buf, size, flags):
    found = _find(w, menu, item, flags)
    if not found:
        return 0
    return copy_out(w, buf, size, found[0][found[1]][2])


def _set_flags(w, menu, item, flags, mask):
    found = _find(w, menu, item, flags)
    if not found:
        return 0xFFFF
    entry = found[0][found[1]]
    old = entry[0] & mask
    entry[0] = (entry[0] & ~mask) | (flags & mask)
    return old


api16("USER", "EnableMenuItem", "www")(lambda w, m, i, f: _set_flags(w, m, i, f, MF_GRAYED | MF_DISABLED))
api16("USER", "CheckMenuItem", "www")(lambda w, m, i, f: _set_flags(w, m, i, f, MF_CHECKED))


def _new_item(w, flags, ident, item):
    if flags & (MF_BITMAP | MF_OWNERDRAW) or flags & MF_SEPARATOR:
        return [flags, ident, b""]
    return [flags, ident, w.far_cstr(item) if item >> 16 else b""]


@api16("USER", "AppendMenu", "wwwp")
def AppendMenu(w, menu, flags, ident, item):
    if menu not in menus(w):
        return 0
    menus(w)[menu].append(_new_item(w, flags, ident, item))
    return 1


@api16("USER", "ModifyMenu", "wwwwp")
def ModifyMenu(w, menu, item, flags, ident, new):
    found = _find(w, menu, item, flags)
    if not found:
        return 0
    found[0][found[1]] = _new_item(w, flags & ~MF_BYPOSITION, ident, new)
    return 1


def _remove(w, menu, item, flags, destroy):
    found = _find(w, menu, item, flags)
    if not found:
        return 0
    entry = found[0].pop(found[1])
    if destroy and entry[0] & MF_POPUP:
        menus(w).pop(entry[1], None)
    return 1


api16("USER", "RemoveMenu", "www")(lambda w, m, i, f: _remove(w, m, i, f, False))
api16("USER", "DeleteMenu", "www")(lambda w, m, i, f: _remove(w, m, i, f, True))
api16("USER", "DestroyMenu", "w")(lambda w, m: int(menus(w).pop(m, None) is not None))
const16("USER", "DrawMenuBar", "w", 0, ret="")
const16("USER", "GetMenuCheckMarkDimensions", "", 0x000D000D, ret="l")


@api16("USER", "TrackPopupMenu", "wwssswp")
def TrackPopupMenu(w, menu, flags, x, y, reserved, hwnd, rect):
    w.events.append(("TrackPopupMenu", menu))
    return 0


# ----- resources -------------------------------------------------------------------------


@api16("USER", "LoadString", "wwps", ret="s")
def LoadString(w, inst, ident, buf, size):
    text = w.strings(inst).get(ident)
    if text is None:
        return 0
    return copy_out(w, buf, size, text.encode("latin-1"))


def _resource_handle(w: Win16, kind: str, name: int) -> int:
    st = _state(w)
    key = (kind, name if name >> 16 == 0 else w.far_cstr(name))
    handles = st.setdefault("resources", {})
    if key not in handles:
        handles[key] = 0x0E06 + 0x10 * len(handles)
    return handles[key]


api16("USER", "LoadCursor", "wp")(lambda w, i, n: _resource_handle(w, "cursor", n))
api16("USER", "LoadIcon", "wp")(lambda w, i, n: _resource_handle(w, "icon", n))
api16("USER", "LoadAccelerators", "wp")(lambda w, i, n: _resource_handle(w, "accelerators", n))


@api16("USER", "LoadBitmap", "wp")
def LoadBitmap(w, inst, name):
    from . import gdi16

    return gdi16.make_bitmap(w, 16, 16, ("resource", name if name >> 16 == 0 else w.far_cstr(name)))


const16("USER", "SetCursor", "w", 0)


# ----- message boxes, help, sounds ------------------------------------------------------


@api16("USER", "MessageBox", "wppw", ret="s")
def MessageBox(w, hwnd, text, caption, style):
    message = w.far_cstr(text).decode("cp1252") if text >> 16 else ""
    w.messages.append(message)
    answer = w.state.get("message_box_answer")
    if callable(answer):
        return answer(message, style)
    # the default button, as Enter would press it: the first unless MB_DEFBUTTON2 or MB_DEFBUTTON3 says otherwise
    buttons = {0: (1,), 1: (1, 2), 2: (3, 4, 5), 3: (6, 7, 2), 4: (6, 7), 5: (4, 2)}.get(style & 0xF, (1,))
    return buttons[min((style >> 8) & 3, len(buttons) - 1)]


const16("USER", "MessageBeep", "w", 0, ret="")


@api16("USER", "WinHelp", "wpwl")
def WinHelp(w, hwnd, path, command, data):
    w.events.append(("WinHelp", w.far_cstr(path).decode("cp1252") if path >> 16 else "", command))
    return 1


# ----- system information -------------------------------------------------------------

METRICS = {0: 1024, 1: 768, 2: 17, 3: 17, 4: 18, 5: 1, 6: 1, 7: 4, 8: 4, 9: 17, 10: 17, 11: 32, 12: 32, 13: 32,
           14: 32, 15: 18, 16: 1024, 17: 750, 18: 0, 19: 1, 20: 17, 21: 17, 22: 0, 23: 0, 28: 100, 29: 100,
           30: 18, 31: 18, 32: 4, 33: 4, 34: 112, 35: 27, 36: 4, 37: 4}

COLOURS = [0xC0C0C0, 0x808000, 0x800000, 0x808080, 0xFFFFFF, 0xFFFFFF, 0x000000, 0x000000, 0x000000, 0xFFFFFF,
           0xC0C0C0, 0xC0C0C0, 0xFFFFFF, 0x800000, 0xFFFFFF, 0xC0C0C0, 0x808080, 0x808080, 0x000000, 0xC0C0C0,
           0xFFFFFF]


api16("USER", "GetSystemMetrics", "s", ret="s")(lambda w, i: METRICS.get(i, 0))
api16("USER", "GetSysColor", "s", ret="l")(lambda w, i: COLOURS[i] if 0 <= i < len(COLOURS) else 0)
const16("USER", "GetDoubleClickTime", "", 500)
const16("USER", "GetCaretBlinkTime", "", 530)
const16("USER", "GetFreeSystemResources", "w", 80)


@api16("USER", "GetTickCount", "", ret="l")
def GetTickCount(w):
    ticks = w.state["ticks"] = w.state.get("ticks", 1_000_000) + 55
    return ticks


api16("USER", "GetCurrentTime", "", ret="l")(GetTickCount)


@api16("USER", "GetKeyState", "s", ret="s")
def GetKeyState(w, key):
    return 0


@api16("USER", "GetCursorPos", "p", ret="")
def GetCursorPos(w, p):
    w.write(w.lin(p), struct.pack("<hh", *w.state.get("cursor", (0, 0))))


# ----- rectangles -----------------------------------------------------------------------


@api16("USER", "SetRect", "pssss", ret="")
def SetRect(w, p, left, top, right, bottom):
    _write_rect(w, p, left, top, right, bottom)


@api16("USER", "CopyRect", "pp", ret="")
def CopyRect(w, dst, src):
    w.write(w.lin(dst), w.read(w.lin(src), 8))


@api16("USER", "EqualRect", "pp")
def EqualRect(w, a, b):
    return int(w.read(w.lin(a), 8) == w.read(w.lin(b), 8))


@api16("USER", "PtInRect", "pl")
def PtInRect(w, p, point):
    left, top, right, bottom = read_rect(w, p)
    x, y = _signed16(point & 0xFFFF), _signed16(point >> 16)
    return int(left <= x < right and top <= y < bottom)


@api16("USER", "OffsetRect", "pss", ret="")
def OffsetRect(w, p, dx, dy):
    left, top, right, bottom = read_rect(w, p)
    _write_rect(w, p, left + dx, top + dy, right + dx, bottom + dy)


@api16("USER", "InflateRect", "pss", ret="")
def InflateRect(w, p, dx, dy):
    left, top, right, bottom = read_rect(w, p)
    _write_rect(w, p, left - dx, top - dy, right + dx, bottom + dy)


@api16("USER", "IntersectRect", "ppp")
def IntersectRect(w, dst, a, b):
    ra, rb = read_rect(w, a), read_rect(w, b)
    r = [max(ra[0], rb[0]), max(ra[1], rb[1]), min(ra[2], rb[2]), min(ra[3], rb[3])]
    if r[0] >= r[2] or r[1] >= r[3]:
        _write_rect(w, dst, 0, 0, 0, 0)
        return 0
    _write_rect(w, dst, *r)
    return 1


@api16("USER", "UnionRect", "ppp")
def UnionRect(w, dst, a, b):
    ra, rb = read_rect(w, a), read_rect(w, b)
    def empty(r):
        return r[0] >= r[2] or r[1] >= r[3]

    if empty(ra) and empty(rb):
        _write_rect(w, dst, 0, 0, 0, 0)
        return 0
    if empty(ra):
        ra = rb
    if empty(rb):
        rb = ra
    _write_rect(w, dst, min(ra[0], rb[0]), min(ra[1], rb[1]), max(ra[2], rb[2]), max(ra[3], rb[3]))
    return 1


# ----- strings ----------------------------------------------------------------------------


@api16("USER", "lstrcmp", "pp", ret="s")
def lstrcmp(w, a, b):
    x, y = w.far_cstr(a), w.far_cstr(b)
    return (x > y) - (x < y)


@api16("USER", "lstrcmpi", "pp", ret="s")
def lstrcmpi(w, a, b):
    x, y = w.far_cstr(a).lower(), w.far_cstr(b).lower()
    return (x > y) - (x < y)


@api16("USER", "AnsiNext", "p", ret="l")
def AnsiNext(w, p):
    return p if w.read(w.lin(p), 1) == b"\0" else p + 1


@api16("USER", "IsCharUpper", "w")
def IsCharUpper(w, c):
    ch = bytes([c & 0xFF]).decode("cp1252", "replace")
    return int(ch.isupper())


@api16("USER", "_wsprintf", None, ret="s")
def _wsprintf(w, sp):
    """cdecl: (lpOut, lpFormat, ...), the caller pops."""
    from .win16 import _signed32

    ss = w.base_of(w.reg("ss"))
    out, fmt = struct.unpack("<II", w.read(ss + sp + 4, 8))
    args = ss + sp + 12
    text = format_wsprintf(w, w.far_cstr(fmt), args)
    w.write(w.lin(out), text + b"\0")
    return len(text)


def format_wsprintf(w: Win16, fmt: bytes, args: int) -> bytes:
    """Windows 3.1's wsprintf: %[-][#][0][width][.precision][l]type with d i u x X c s; strings are far pointers."""
    out = bytearray()
    i = 0
    while i < len(fmt):
        c = fmt[i]
        if c != 0x25:
            out.append(c)
            i += 1
            continue
        j = i + 1
        flags = b""
        while j < len(fmt) and fmt[j] in b"-#0":
            flags += bytes([fmt[j]])
            j += 1
        width = b""
        while j < len(fmt) and fmt[j] in b"0123456789":
            width += bytes([fmt[j]])
            j += 1
        precision = None
        if j < len(fmt) and fmt[j] == 0x2E:
            j += 1
            digits = b""
            while j < len(fmt) and fmt[j] in b"0123456789":
                digits += bytes([fmt[j]])
                j += 1
            precision = int(digits or b"0")
        long_ = False
        if j < len(fmt) and fmt[j] in b"lL":
            long_ = True
            j += 1
        if j >= len(fmt):
            break
        kind = chr(fmt[j])
        i = j + 1
        if kind == "%":
            out.append(0x25)
            continue
        if kind == "s":
            p = w.u32(args)
            args += 4
            piece = w.far_cstr(p) if p >> 16 else b"(null)"
            if precision is not None:
                piece = piece[:precision]
        elif kind == "c":
            piece = bytes([w.u16(args) & 0xFF])
            args += 2
        else:
            if long_:
                value = w.u32(args)
                args += 4
                bits = 32
            else:
                value = w.u16(args)
                args += 2
                bits = 16
            if kind in "di" and value >> (bits - 1):
                value -= 1 << bits
            if kind in "di" or kind == "u":
                piece = str(value).encode()
            elif kind in "xX":
                piece = (f"{value:x}" if kind == "x" else f"{value:X}").encode()
                if b"#" in flags and value:
                    piece = (b"0x" if kind == "x" else b"0X") + piece
            else:
                piece = b""
            if precision is not None and len(piece.lstrip(b"-")) < precision:
                sign = b"-" if piece.startswith(b"-") else b""
                piece = sign + piece.lstrip(b"-").rjust(precision, b"0")
        if width:
            n = int(width)
            if b"-" in flags:
                piece = piece.ljust(n)
            elif b"0" in flags and kind not in "sc":
                sign = b"-" if piece.startswith(b"-") else b""
                piece = sign + piece[len(sign):].rjust(n - len(sign), b"0")
            else:
                piece = piece.rjust(n)
        out += piece
    return bytes(out)


# ----- atoms and the clipboard -------------------------------------------------------


api16("USER", "GlobalAddAtom", "p")(lambda w, p: add_atom(w, w.far_cstr(p), "global") if p >> 16 else p & 0xFFFF)
api16("USER", "GlobalDeleteAtom", "w")(lambda w, a: delete_atom(w, a, "global"))


@api16("USER", "GlobalGetAtomName", "wps")
def GlobalGetAtomName(w, atom, buf, size):
    name = atom_name(w, atom, "global")
    return copy_out(w, buf, size, name) if name is not None else 0


@api16("USER", "RegisterClipboardFormat", "p")
def RegisterClipboardFormat(w, name):
    return add_atom(w, w.far_cstr(name), "clipboard formats")


const16("USER", "OpenClipboard", "w", 1)
const16("USER", "CloseClipboard", "", 1)
const16("USER", "GetClipboardOwner", "", 0)


@api16("USER", "EmptyClipboard", "")
def EmptyClipboard(w):
    _state(w)["clipboard"].clear()
    return 1


@api16("USER", "SetClipboardData", "ww")
def SetClipboardData(w, fmt, handle):
    _state(w)["clipboard"][fmt] = handle
    return handle


api16("USER", "GetClipboardData", "w")(lambda w, f: _state(w)["clipboard"].get(f, 0))
api16("USER", "IsClipboardFormatAvailable", "w")(lambda w, f: int(f in _state(w)["clipboard"]))


# ----- palettes (USER exports these in Windows 3.1) ---------------------------------


@api16("USER", "SelectPalette", "www")
def SelectPalette(w, hdc, palette, background):
    from . import gdi16

    return gdi16.select_palette(w, hdc, palette)


const16("USER", "RealizePalette", "w", 0)


# ----- window properties ------------------------------------------------------------------
# A property's name is a string or an atom (MAKEINTATOM), the same property either way, as Windows keys them.


def _prop_key(w: Win16, name: int) -> bytes:
    if name >> 16:
        return w.far_cstr(name).upper()
    text = atom_name(w, name & 0xFFFF, "global")
    return (text or b"#%d" % (name & 0xFFFF)).upper()


@api16("USER", "SetProp", "wpw")
def SetProp(w, hwnd, name, value):
    win = window(w, hwnd)
    if win is None:
        return 0
    win.props.setdefault("properties", {})[_prop_key(w, name)] = value
    return 1


@api16("USER", "GetProp", "wp")
def GetProp(w, hwnd, name):
    win = window(w, hwnd)
    return win.props.get("properties", {}).get(_prop_key(w, name), 0) if win else 0


@api16("USER", "RemoveProp", "wp")
def RemoveProp(w, hwnd, name):
    win = window(w, hwnd)
    return win.props.get("properties", {}).pop(_prop_key(w, name), 0) if win else 0


@api16("USER", "IsChild", "ww")
def IsChild(w, parent, hwnd):
    win = window(w, hwnd)
    while win is not None and win.style & WS_CHILD:
        if win.parent == parent:
            return 1
        win = window(w, win.parent)
    return 0


# The caret is drawn by Windows, not the program: hiding and showing it change nothing a run can see.
const16("USER", "HideCaret", "w", 0, ret="")
const16("USER", "ShowCaret", "w", 0, ret="")
# No window has an update region outside BeginPaint, headless: nothing to exclude (NULLREGION).
const16("USER", "ExcludeUpdateRgn", "ww", 1, ret="s")


@api16("USER", "AnsiPrev", "pp", ret="l")
def AnsiPrev(w, start, current):
    """The character before `current`: one byte back, in a single-byte code page, but never before `start`."""
    return current - 1 if (current & 0xFFFF) > (start & 0xFFFF) else start


DT_CENTER, DT_RIGHT, DT_VCENTER, DT_BOTTOM, DT_WORDBREAK, DT_SINGLELINE = 0x1, 0x2, 0x4, 0x8, 0x10, 0x20
DT_EXPANDTABS, DT_NOCLIP, DT_CALCRECT, DT_NOPREFIX = 0x40, 0x100, 0x400, 0x800


@api16("USER", "DrawText", "wpsps", ret="s")
def DrawText(w, hdc, text, count, p, flags):
    """Text in a rectangle: lines broken at line feeds (and, with DT_WORDBREAK, between words to fit), `&` marking
    the next character's underline unless DT_NOPREFIX, aligned by the flags. Each line is drawn as TextOut would;
    DT_CALCRECT only measures, setting the rectangle's right and bottom. Returns the height drawn."""
    from . import fonts, gdi16

    raw = w.far_cstr(text) if _signed16(count) < 0 else w.read(w.lin(text), count)
    if not flags & DT_NOPREFIX:
        raw = raw.replace(b"&&", b"\0").replace(b"&", b"").replace(b"\0", b"&")
    if flags & DT_EXPANDTABS:
        raw = raw.replace(b"\t", b" " * 8)
    f, m = gdi16._metrics(w, hdc)
    d = gdi16.dc(w, hdc)
    extra = d.char_extra if d else 0

    def width(b: bytes) -> int:
        return fonts.text_width(f, m, b, extra)

    left, top, right, bottom = read_rect(w, p)
    lines: List[bytes] = []
    for paragraph in ([raw.replace(b"\r", b"").replace(b"\n", b" ")] if flags & DT_SINGLELINE
                      else raw.replace(b"\r", b"").split(b"\n")):
        if not flags & DT_WORDBREAK:
            lines.append(paragraph)
            continue
        line = b""
        for word in paragraph.split(b" "):
            candidate = line + b" " + word if line else word
            if line and width(candidate) > right - left:
                lines.append(line)
                line = word
            else:
                line = candidate
        lines.append(line)
    height = m.height * len(lines)
    if flags & DT_CALCRECT:
        widest = max((width(line) for line in lines), default=0)
        _write_rect(w, p, left, top, left + widest, top + height)
        return height
    y = top
    if flags & DT_SINGLELINE and flags & DT_VCENTER:
        y = top + (bottom - top - m.height) // 2
    elif flags & DT_SINGLELINE and flags & DT_BOTTOM:
        y = bottom - m.height
    for line in lines:
        size = width(line)
        x = left + (right - left - size) // 2 if flags & DT_CENTER else right - size if flags & DT_RIGHT else left
        gdi16.log(w, "Text", hdc, (x, y), line, dict(gdi16._font(w, hdc), colour=d.text_colour if d else 0,
                                                     align=d.text_align if d else 0))
        y += m.height
    return height


# A dialog's and the MDI client's procedures, as GetWindowLong and GetClassInfo give them, for subclassing.
_SYSTEM_PROCS.update({f"USER.{DIALOG_CLASS}Proc": _dialog_proc, "USER.MDICLIENTProc": _mdi_client_proc})
