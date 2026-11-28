"""Modal dialogs that run for real, answered by scripts.

When the program calls DialogBoxParamA for a template that has a script
(registered with ui.UI.answer), the dialog is built from its resource: a
window for the dialog and one for each control. The program's dialog
procedure gets WM_INITDIALOG, then the script runs with a Dialog object. It
can read and set controls and press buttons. EndDialog ends it, and its
result is what DialogBoxParamA returns. If the script returns without the
dialog ending, Cancel is pressed.

The standard controls (buttons, check boxes, edit boxes, statics, list and
combo boxes) are modelled in Python, with the messages the program uses.
Controls of the program's own classes run their real window procedures.
"""

from __future__ import annotations

import struct
from dataclasses import dataclass, field
from typing import Dict, List, Optional

from .emu import EmuError

WM_INITDIALOG = 0x0110
WM_COMMAND = 0x0111
BN_CLICKED = 0
IDOK, IDCANCEL = 1, 2

BUILTIN = {0x80: "BUTTON", 0x81: "EDIT", 0x82: "STATIC", 0x83: "LISTBOX", 0x84: "SCROLLBAR", 0x85: "COMBOBOX"}


@dataclass
class ControlTemplate:
    id: int
    cls: str
    text: str
    style: int
    rect: tuple


@dataclass
class Template:
    style: int
    title: str
    rect: tuple
    controls: List[ControlTemplate]


def _sz_or_ord(data: bytes, pos: int):
    (first,) = struct.unpack_from("<H", data, pos)
    if first == 0xFFFF:
        return struct.unpack_from("<H", data, pos + 2)[0], pos + 4
    end = pos
    while data[end:end + 2] != b"\0\0":
        end += 2
    return data[pos:end].decode("utf-16-le"), end + 2


def parse(data: bytes) -> Template:
    style, exstyle, count, x, y, cx, cy = struct.unpack_from("<IIHhhhh", data, 0)
    pos = 18
    _, pos = _sz_or_ord(data, pos)  # menu
    _, pos = _sz_or_ord(data, pos)  # class
    title, pos = _sz_or_ord(data, pos)
    if style & 0x40:  # DS_SETFONT
        pos += 2
        _, pos = _sz_or_ord(data, pos)
    controls = []
    for _ in range(count):
        pos = (pos + 3) & ~3
        cstyle, cexstyle, x, y, w, h, ident = struct.unpack_from("<IIhhhhH", data, pos)
        pos += 18
        cls, pos = _sz_or_ord(data, pos)
        text, pos = _sz_or_ord(data, pos)
        (extra,) = struct.unpack_from("<H", data, pos)
        pos += 2 + extra
        cls = BUILTIN.get(cls, f"#{cls}") if isinstance(cls, int) else cls.upper()
        controls.append(ControlTemplate(ident, cls, text if isinstance(text, str) else "", cstyle, (x, y, w, h)))
    return Template(style, title if isinstance(title, str) else "", (x, y, cx, cy), controls)


def template(emu, name) -> Optional[Template]:
    key = name if isinstance(name, int) else name.upper()
    for kind in emu.pe.DIRECTORY_ENTRY_RESOURCE.entries:
        if kind.id != 5:  # RT_DIALOG
            continue
        for entry in kind.directory.entries:
            ident = entry.id if entry.id is not None else str(entry.name).upper()
            if ident == key:
                lang = entry.directory.entries[0]
                rva, size = lang.data.struct.OffsetToData, lang.data.struct.Size
                return parse(bytes(emu.image[rva:rva + size]))
    return None


# ----- standard controls ------------------------------------------------------

WM_SETTEXT, WM_GETTEXT, WM_GETTEXTLENGTH = 0x000C, 0x000D, 0x000E
BM_GETCHECK, BM_SETCHECK = 0x00F0, 0x00F1
LIST = {  # list box and combo box messages -> operation
    0x0180: "add", 0x0143: "add", 0x0181: "insert", 0x014A: "insert", 0x0182: "delete", 0x0144: "delete",
    0x0184: "reset", 0x014B: "reset", 0x0186: "setcursel", 0x014E: "setcursel", 0x0188: "getcursel",
    0x0147: "getcursel", 0x0189: "gettext", 0x0148: "gettext", 0x018A: "gettextlen", 0x0149: "gettextlen",
    0x018B: "count", 0x0146: "count", 0x018F: "find", 0x014C: "find", 0x01A2: "find", 0x0158: "find",
    0x014D: "select", 0x018C: "select", 0x0199: "getdata", 0x0150: "getdata", 0x019A: "setdata",
    0x0151: "setdata", 0x0187: "getsel", 0x0185: "setsel",
}
LB_ERR = 0xFFFFFFFF


def control_proc(emu, win, msg, wparam, lparam):
    """The window procedure of a standard control."""
    st = win.__dict__.setdefault("control", {"check": 0, "items": [], "cursel": -1, "selected": set()})
    if msg == 0x0081:  # WM_NCCREATE
        return 1
    if msg == WM_SETTEXT:
        win.text = emu.cstr(lparam) if lparam else b""
        return 1
    if msg == WM_GETTEXT:
        text = win.text[: max(wparam, 1) - 1]
        if wparam:
            emu.write(lparam, text + b"\0")
        return len(text)
    if msg == WM_GETTEXTLENGTH:
        return len(win.text)
    if msg == BM_GETCHECK:
        return st["check"]
    if msg == BM_SETCHECK:
        st["check"] = wparam
        if wparam and win.style & 0xF in (4, 9):  # BS_RADIOBUTTON, BS_AUTORADIOBUTTON: clear the others in its group
            for other in _siblings(emu, win):
                if other is not win and other.style & 0xF in (4, 9):
                    other.__dict__.setdefault("control", {"check": 0, "items": [], "cursel": -1})["check"] = 0
        return 0
    op = LIST.get(msg)
    if op is None:
        return 0
    items = st["items"]
    if op == "add":
        items.append([emu.cstr(lparam) if lparam > 0xFFFF else bytes([lparam & 0xFF]), 0])
        return len(items) - 1
    if op == "insert":
        index = len(items) if wparam == 0xFFFFFFFF else wparam
        items.insert(index, [emu.cstr(lparam) if lparam > 0xFFFF else b"", 0])
        return index
    if op == "delete":
        if wparam < len(items):
            del items[wparam]
        return len(items)
    if op == "reset":
        items.clear()
        st["cursel"] = -1
        return 0
    if op == "setcursel":
        st["cursel"] = -1 if wparam == 0xFFFFFFFF or wparam >= len(items) else wparam
        return st["cursel"] & 0xFFFFFFFF
    if op == "getcursel":
        return st["cursel"] & 0xFFFFFFFF
    if op in ("gettext", "gettextlen"):
        if wparam >= len(items):
            return LB_ERR
        if op == "gettext":
            emu.write(lparam, items[wparam][0] + b"\0")
        return len(items[wparam][0])
    if op == "count":
        return len(items)
    if op in ("find", "select"):
        text = emu.cstr(lparam).lower() if lparam > 0xFFFF else b""
        for i, (t, _) in enumerate(items):
            if t.lower().startswith(text):
                if op == "select":
                    st["cursel"] = i
                return i
        return LB_ERR
    if op == "getdata":
        return items[wparam][1] if wparam < len(items) else LB_ERR
    if op == "setdata":
        if wparam < len(items):
            items[wparam][1] = lparam
        return 0
    if op == "getsel":
        return 1 if wparam in st.setdefault("selected", set()) or wparam == st["cursel"] else 0
    if op == "setsel":
        if wparam:
            st.setdefault("selected", set()).add(lparam)
        else:
            st.setdefault("selected", set()).discard(lparam)
        return 0
    return 0


def _siblings(emu, win):
    from . import user32

    ws = user32.windows(emu)
    parent = ws.get(win.parent)
    return [ws[h] for h in parent.children] if parent else []


# ----- running a dialog -------------------------------------------------------


@dataclass
class Dialog:
    """What a script sees: the dialog's controls, and ways to act on them."""

    emu: object
    hwnd: int
    name: str
    template: Template
    ended: bool = False
    result: int = IDCANCEL
    log: List[str] = field(default_factory=list)

    def _ctrl(self, ident: int):
        from . import user32

        hwnd = user32.GetDlgItem(self.emu, self.hwnd, ident)
        return user32.windows(self.emu)[hwnd]

    def controls(self) -> Dict[int, dict]:
        out = {}
        for c in self.template.controls:
            win = self._ctrl(c.id)
            st = win.__dict__.get("control", {})
            out[c.id] = {"class": c.cls, "label": c.text, "text": win.text.decode("cp1252", "replace"),
                         "check": st.get("check"), "items": [t.decode("cp1252", "replace") for t, _ in st.get("items", [])],
                         "cursel": st.get("cursel")}
        return out

    def text(self, ident: int) -> str:
        return self._ctrl(ident).text.decode("cp1252", "replace")

    def set_text(self, ident: int, text: str) -> None:
        self._ctrl(ident).text = text.encode("cp1252")
        self._notify(ident, 0x0300)  # EN_CHANGE

    def check(self, ident: int, on: bool = True) -> None:
        win = self._ctrl(ident)
        control_proc(self.emu, win, BM_SETCHECK, 1 if on else 0, 0)
        self._notify(ident, BN_CLICKED)

    def select(self, ident: int, index: int) -> None:
        """Choose item index of a list or combo box, as a click would."""
        win = self._ctrl(ident)
        win.__dict__.setdefault("control", {"check": 0, "items": [], "cursel": -1})["cursel"] = index
        self._notify(ident, 1)  # LBN_SELCHANGE / CBN_SELCHANGE

    def click(self, ident: int) -> None:
        self._notify(ident, BN_CLICKED)

    def click_at(self, ident: int, x: int, y: int) -> None:
        """A mouse click at (x, y) in a control's client area (for the program's own controls)."""
        from . import user32

        ctrl = user32.GetDlgItem(self.emu, self.hwnd, ident)
        where = ((y & 0xFFFF) << 16) | (x & 0xFFFF)
        self.log.append(f"click {ident} at {x},{y}")
        user32.send(self.emu, ctrl, 0x0201, 1, where)  # WM_LBUTTONDOWN, MK_LBUTTON
        user32.send(self.emu, ctrl, 0x0202, 0, where)  # WM_LBUTTONUP

    def size(self, ident: int):
        """(width, height) of a control."""
        return tuple(self._ctrl(ident).rect[2:4])

    def ok(self) -> None:
        self.click(IDOK)

    def cancel(self) -> None:
        self.click(IDCANCEL)

    def _notify(self, ident: int, code: int) -> None:
        if self.ended:
            return
        from . import user32

        ctrl = user32.GetDlgItem(self.emu, self.hwnd, ident)
        self.log.append(f"{code:#x} from {ident}")
        user32.send(self.emu, self.hwnd, WM_COMMAND, (code << 16) | ident, ctrl)


def run_modal(emu, name: str, tmpl: Template, parent: int, proc: int, param: int, script) -> int:
    from . import user32

    st = user32._state(emu)
    hwnd = st["next_hwnd"]
    st["next_hwnd"] += 4
    dialog_cls = user32.WindowClass("#DIALOG", 0, 64, python_proc=_dialog_proc)
    win = user32.Window(hwnd, dialog_cls, 0, parent, tmpl.style, 0, list(tmpl.rect), tmpl.title.encode("cp1252", "replace"),
                        0, bytearray(64))
    win.dlgproc = proc
    st["windows"][hwnd] = win
    for c in tmpl.controls:
        cls = c.cls if c.cls in st["classes"] else "STATIC"
        if st["classes"][cls].python_proc is not None:
            child = st["next_hwnd"]
            st["next_hwnd"] += 4
            st["windows"][child] = user32.Window(child, user32.WindowClass(c.cls, 0, 64, python_proc=control_proc), 0, hwnd,
                                                 c.style | user32.WS_CHILD, 0, list(c.rect),
                                                 c.text.encode("cp1252", "replace"), c.id, bytearray(64))
            win.children.append(child)
        else:  # one of the program's own control classes: its window procedure runs
            name_ptr = emu.alloc_bytes(c.cls.encode() + b"\0")
            text_ptr = emu.alloc_bytes(c.text.encode("cp1252", "replace") + b"\0")
            user32.create_window(emu, 0, name_ptr, text_ptr, c.style | user32.WS_CHILD, *c.rect, hwnd, c.id, emu.base, 0)
    dialog = Dialog(emu, hwnd, name, tmpl)
    win.dialog = dialog
    dialogs = emu.state.setdefault("dialogs_run", [])
    try:
        emu.call(proc, hwnd, WM_INITDIALOG, 0, param)
        script(dialog)
        if not dialog.ended:
            dialog.cancel()
    finally:
        dialogs.append((name, dialog.result, list(dialog.log)))
        user32.destroy_window(emu, hwnd)
    return dialog.result


def _dialog_proc(emu, win, msg, wparam, lparam):
    """Messages sent to a dialog go to the program's dialog procedure."""
    if msg == 0x0081:
        return 1
    proc = getattr(win, "dlgproc", 0)
    if not proc:
        return 0
    return emu.call(proc, win.hwnd, msg, wparam, lparam)


def end_dialog(emu, hwnd, result) -> int:
    from . import user32

    win = user32.windows(emu).get(hwnd)
    dialog = getattr(win, "dialog", None) if win else None
    if dialog is None:
        return 0
    dialog.ended = True
    dialog.result = result
    return 1
