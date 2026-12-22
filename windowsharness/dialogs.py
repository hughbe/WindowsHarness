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

from unicorn import UcError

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
    exstyle: int = 0


@dataclass
class Template:
    style: int
    title: str
    rect: tuple
    controls: List[ControlTemplate]
    font: Optional[tuple] = None  # (points, face) when the template has DS_SETFONT
    cls: Optional[str] = None  # the dialog's own window class, when the template names one
    exstyle: int = 0
    menu: object = None  # the menu resource the dialog's window has (an ID or a name), when the template names one


def _sz_or_ord(data: bytes, pos: int):
    (first,) = struct.unpack_from("<H", data, pos)
    if first == 0xFFFF:
        return struct.unpack_from("<H", data, pos + 2)[0], pos + 4
    end = pos
    while data[end:end + 2] != b"\0\0":
        end += 2
    return data[pos:end].decode("utf-16-le"), end + 2


def template_at(emu, address: int) -> Template:
    """The dialog template at `address` in the program's memory. A template doesn't say how long it is, so what is there is read a
    page at a time, up to the end of the memory the program has there (a template in a block from the heap may end next to it)."""
    data = b""
    while len(data) < 0x4000:
        at = address + len(data)
        try:
            data += bytes(emu.read(at, 0x1000 - (at & 0xFFF)))
        except UcError:
            if not data:
                raise
            break
    return parse(data)


def parse(data: bytes) -> Template:
    if data[:4] == b"\x01\x00\xff\xff":
        return _parse_ex(data)
    style, exstyle, count, dx, dy, cx, cy = struct.unpack_from("<IIHhhhh", data, 0)
    pos = 18
    menu, pos = _sz_or_ord(data, pos)
    dialog_cls, pos = _sz_or_ord(data, pos)
    title, pos = _sz_or_ord(data, pos)
    font = None
    if style & 0x40:  # DS_SETFONT
        (points,) = struct.unpack_from("<H", data, pos)
        pos += 2
        face, pos = _sz_or_ord(data, pos)
        font = (points, face if isinstance(face, str) else "")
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
        controls.append(ControlTemplate(ident, cls, text if isinstance(text, str) else "", cstyle, (x, y, w, h),
                                        cexstyle))
    return Template(style, title if isinstance(title, str) else "", (dx, dy, cx, cy), controls, font,
                    dialog_cls.upper() if isinstance(dialog_cls, str) and dialog_cls else None, exstyle,
                    menu or None)


def _parse_ex(data: bytes) -> Template:
    """A DLGTEMPLATEEX: version 1, signature 0xFFFF, help ID, then as DLGTEMPLATE with wider items."""
    _, _, _, exstyle, style, count, x, y, cx, cy = struct.unpack_from("<HHIIIHhhhh", data, 0)
    pos = 26
    menu, pos = _sz_or_ord(data, pos)
    dialog_cls, pos = _sz_or_ord(data, pos)
    title, pos = _sz_or_ord(data, pos)
    font = None
    if style & 0x40:  # DS_SETFONT: point size, weight, italic, character set, face
        (points,) = struct.unpack_from("<H", data, pos)
        pos += 6
        face, pos = _sz_or_ord(data, pos)
        font = (points, face if isinstance(face, str) else "")
    controls = []
    for _ in range(count):
        pos = (pos + 3) & ~3
        _, cexstyle, cstyle, cx_, cy_, w, h, ident = struct.unpack_from("<IIIhhhhI", data, pos)
        pos += 24
        cls, pos = _sz_or_ord(data, pos)
        text, pos = _sz_or_ord(data, pos)
        (extra,) = struct.unpack_from("<H", data, pos)
        pos += 2 + extra
        cls = BUILTIN.get(cls, f"#{cls}") if isinstance(cls, int) else cls.upper()
        controls.append(ControlTemplate(ident & 0xFFFF, cls, text if isinstance(text, str) else "", cstyle,
                                        (cx_, cy_, w, h), cexstyle))
    return Template(style, title if isinstance(title, str) else "", (x, y, cx, cy), controls, font,
                    dialog_cls.upper() if isinstance(dialog_cls, str) and dialog_cls else None, exstyle,
                    menu or None)


def template(emu, name, module=0) -> Optional[Template]:
    key = name if isinstance(name, int) else name.upper()
    from .winapi import language_copy

    loaded = emu.module(module)
    pe, image = (loaded.pe, loaded.image) if loaded else (emu.pe, emu.image)
    for kind in pe.DIRECTORY_ENTRY_RESOURCE.entries:
        if kind.id != 5:  # RT_DIALOG
            continue
        for entry in kind.directory.entries:
            ident = entry.id if entry.id is not None else str(entry.name).upper()
            if ident == key:
                lang = language_copy(entry)
                rva, size = lang.data.struct.OffsetToData, lang.data.struct.Size
                return parse(bytes(image[rva:rva + size]))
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
    0x0151: "setdata", 0x0187: "getsel", 0x0185: "setsel", 0x0190: "getselcount", 0x0191: "getselitems",
    0x019F: "getcaret", 0x019E: "setcaret",
    0x01A1: "getheight", 0x0154: "getheight", 0x01A0: "setheight", 0x0153: "setheight", 0x018E: "gettop",
    0x0197: "settop", 0x0198: "getrect",
}
LB_ERR = 0xFFFFFFFF


def control_proc(emu, win, msg, wparam, lparam):
    """The window procedure of a standard control."""
    st = win.__dict__.setdefault("control", {"check": 0, "items": [], "cursel": -1, "selected": set()})
    if msg == 0x0081:  # WM_NCCREATE
        return 1
    if win.cls.name == "COMBOBOX" and win.style & 0x3 in (1, 2):  # CBS_SIMPLE, CBS_DROPDOWN: with an edit field
        handled = _combo_edit(emu, win, st, msg, wparam, lparam)
        if handled is not None:
            return handled
    if win.cls.name == "EDIT" and _in_combo(emu, win):
        handled = _edit_in_combo(emu, win, msg, wparam)
        if handled is not None:
            return handled
    if msg == 0x0001 and owner_drawn(win) == ODT_LISTBOX and win.style & 0x10:  # WM_CREATE, LBS_OWNERDRAWFIXED
        st["height"] = _measure(emu, win, 0, 0) or st.get("height", 13)
        return 0
    if msg == 0x0002 and win.cls.name in ("LISTBOX", "COMBOBOX"):  # WM_DESTROY: each item is deleted, last first
        for index in reversed(range(len(st["items"]))):
            _delete_item(emu, win, st, index)
    if msg == 0x000F and owner_drawn(win):  # WM_PAINT: the owner draws each part (WM_DRAWITEM)
        from . import user32

        st.setdefault("ps", emu.alloc(64))
        hdc = user32.BeginPaint(emu, win.hwnd, st["ps"])
        _draw_items(emu, win, st, hdc)
        user32.EndPaint(emu, win.hwnd, st["ps"])
        return 0
    if msg in (0x0007, 0x0008) and owner_drawn(win):  # WM_SETFOCUS, WM_KILLFOCUS: the focus rectangle moves
        if owner_drawn(win) == ODT_LISTBOX:
            _draw_focus(emu, win, st, msg == 0x0007)
        _redraw(emu, win)
    if msg == WM_SETTEXT:
        win.text = emu.cstr(lparam) if lparam else b""
        if win.cls.name == "EDIT" and not win.style & 0x4 and not _in_combo(emu, win):  # not ES_MULTILINE
            # A single-line edit control tells its parent of text set with WM_SETTEXT (SetWindowText,
            # SetDlgItemText) as of text typed: Microsoft's EN_CHANGE "is not sent when the ES_MULTILINE style is
            # used and the text is sent through WM_SETTEXT". (EN_UPDATE isn't modelled, for typing either. A combo
            # box's own edit field is left as it was: the docs don't say that setting its text tells the combo
            # box's parent.)
            _notify_parent(emu, win, 0x0300)  # EN_CHANGE
        return 1
    if msg == WM_GETTEXT:
        text = win.text[: max(wparam, 1) - 1]
        if wparam:
            emu.write(lparam, text + b"\0")
        return len(text)
    if msg == WM_GETTEXTLENGTH:
        return len(win.text)
    if msg == 0x0087:  # WM_GETDLGCODE: what kind of control this is (MFC's DDX_Radio looks for radio buttons)
        if win.cls.name == "BUTTON":
            kind = win.style & 0xF
            if kind in (4, 9):
                return 0x2000 | 0x40  # DLGC_BUTTON | DLGC_RADIOBUTTON
            if kind == 7:
                return 0x100  # a group box: DLGC_STATIC
            return 0x2000 | {0: 0x20, 1: 0x10}.get(kind, 0)  # DLGC_BUTTON, with DLGC_UNDEFPUSHBUTTON or DLGC_DEFPUSHBUTTON
        if win.cls.name == "EDIT":
            if lparam:  # asked by the dialog manager about a message: the control is in a dialog box
                st["dialog_mode"] = True
            code = 0x80 | 0x8 | 0x1  # DLGC_WANTCHARS | DLGC_HASSETSEL | DLGC_WANTARROWS
            # A multiline edit control takes Enter itself with ES_WANTRETURN, or as Ctrl+Enter: without the style,
            # Enter is the dialog's default button (Microsoft's "About Edit Controls")
            if win.style & 0x4 and wparam == 0x0D and not win.style & 0x800 and (
                    win.style & 0x1000 or 0x11 in emu.state.get("keys_down", set())):
                code |= 0x4  # DLGC_WANTMESSAGE
            return code
        if win.cls.name == "COMBOBOX" and st.get("dropped") and wparam in (0x0D, 0x1B):
            return 0x80 | 0x1 | 0x4  # and DLGC_WANTMESSAGE: Enter and Esc close the open list
        if win.cls.name in ("LISTBOX", "COMBOBOX"):
            return 0x80 | 0x1  # DLGC_WANTCHARS | DLGC_WANTARROWS
        if win.cls.name == "STATIC":
            return 0x100  # DLGC_STATIC
        return 0
    if msg == 0x0030:  # WM_SETFONT: the font the control draws its text in
        st["font"] = wparam
        return 0
    if msg == 0x0031:  # WM_GETFONT
        return st.get("font", 0)
    if msg == 0x0201 and win.cls.name in ("BUTTON", "EDIT"):  # WM_LBUTTONDOWN: a click takes the keyboard focus
        from . import user32

        if user32.GetFocus(emu) != win.hwnd and win.style & 0xF != 7:  # not a group box, which takes no focus
            user32.set_focus(emu, win.hwnd)
        if win.cls.name == "BUTTON" and win.style & 0xF != 7:  # and is highlighted while the button is held down
            _set_pushed(emu, win, st, True)
        if win.cls.name == "EDIT":  # and moves the insertion point to the character clicked
            at = _char_at(emu, win, st, _signed(lparam & 0xFFFF))
            st["sel"], st["caret"] = (at, at), at
        return 0
    if msg == 0x00F5 and win.cls.name == "BUTTON":  # BM_CLICK
        _click(emu, win)
        return 0
    if msg == 0x0202 and win.cls.name == "BUTTON":  # WM_LBUTTONUP: the highlight goes, and a click
        _set_pushed(emu, win, st, False)
        _click(emu, win)
        return 0
    if msg == 0x0101 and wparam == 0x20 and win.cls.name == "BUTTON":  # WM_KEYUP, the space bar: pressed
        _click(emu, win)
        return 0
    if win.cls.name == "EDIT" and msg in (0x00C5, 0x00D5):  # EM_LIMITTEXT, EM_GETLIMITTEXT
        # Microsoft's EM_LIMITTEXT: 32,767 until it is set; 0 sets 0x7FFFFFFE, or -1 for a multiline control
        if msg == 0x00D5:
            return st.get("limit", 0x7FFF)
        st["limit"] = wparam or (0xFFFFFFFF if win.style & 0x4 else 0x7FFFFFFE)
        return 0
    if win.cls.name == "EDIT" and msg in (0x0102, 0x00B1, 0x00B0):
        return _edit(emu, win, st, msg, wparam, lparam)
    if win.cls.name == "EDIT" and msg == 0x0100 and wparam in _EDIT_KEYS:  # WM_KEYDOWN
        return _edit_key(emu, win, st, wparam)
    if msg in (0x0100, 0x0102) and win.cls.name == "LISTBOX":
        return _list_key(emu, win, st, msg, wparam)
    if msg in (0x0201, 0x0202, 0x0203) and win.cls.name == "LISTBOX":
        return _list_mouse(emu, win, st, msg, lparam)
    if msg == 0x01A9 and win.cls.name == "LISTBOX":  # LB_ITEMFROMPOINT
        x, y = lparam & 0xFFFF, lparam >> 16
        index, outside = _item_at(win, st, y)
        return (int(outside or not 0 <= x < win.client_size[0]) << 16) | (index & 0xFFFF)
    if win.cls.name == "COMBOBOX" and win.style & 0x3 in (2, 3):  # CBS_DROPDOWN, CBS_DROPDOWNLIST: a drop-down list
        handled = _drop_down(emu, win, st, msg, wparam, lparam)
        if handled is not None:
            return handled
    if msg == 0x0100 and win.cls.name == "COMBOBOX" and wparam in (0x26, 0x28, 0x24, 0x23):
        _move_selection(emu, win, st, {0x26: st["cursel"] - 1, 0x28: st["cursel"] + 1, 0x24: 0,
                                       0x23: len(st["items"]) - 1}[wparam])
        return 0
    if msg == BM_GETCHECK:
        return st["check"]
    if msg == 0x00F2:  # BM_GETSTATE: the check state in the low bits, and BST_PUSHED (0x4) while it is held down
        return st["check"] | (0x4 if st.get("pushed") else 0)
    if msg == 0x00F3:  # BM_SETSTATE
        st["pushed"] = bool(wparam)
        return 0
    if msg == BM_SETCHECK:
        st["check"] = wparam
        if wparam and win.style & 0xF in (4, 9):  # BS_RADIOBUTTON, BS_AUTORADIOBUTTON: clear the others in its group
            for other in _siblings(emu, win):
                if other is not win and other.style & 0xF in (4, 9):
                    other.__dict__.setdefault("control", {"check": 0, "items": [], "cursel": -1})["check"] = 0
        return 0
    op = LIST.get(msg)
    if op in ("add", "insert", "delete", "reset", "setcursel", "select", "setsel", "settop", "setcaret",
              "setheight") and win.cls.name in ("LISTBOX", "COMBOBOX"):
        _redraw(emu, win)
    if msg == 0x00F3 and owner_drawn(win):  # BM_SETSTATE: an owner-drawn button is drawn pushed or not
        _redraw(emu, win)
    if op is None or win.cls.name not in ("LISTBOX", "COMBOBOX"):
        from . import user32

        return user32.default_proc(emu, win.hwnd, msg, wparam, lparam)
    items = st["items"]
    # An owner-drawn list box without LBS_HASSTRINGS, or combo box without CBS_HASSTRINGS, keeps no strings: what
    # is added is the item's data, and LB_GETTEXT / CB_GETLBTEXT give that data back (4 bytes).
    no_strings = (win.cls.name == "LISTBOX" and win.style & 0x30 and not win.style & 0x40
                  or win.cls.name == "COMBOBOX" and win.style & 0x30 and not win.style & 0x200)
    if op == "add":
        if no_strings:
            items.append([b"", lparam])
        else:
            items.append([emu.cstr(lparam) if lparam > 0xFFFF else bytes([lparam & 0xFF]), 0])
        return len(items) - 1
    if op == "insert":
        index = len(items) if wparam == 0xFFFFFFFF else wparam
        items.insert(index, [b"", lparam] if no_strings else [emu.cstr(lparam) if lparam > 0xFFFF else b"", 0])
        return index
    if no_strings and op in ("gettext", "gettextlen"):
        if wparam >= len(items):
            return LB_ERR
        if op == "gettext":
            emu.write(lparam, struct.pack("<I", items[wparam][1]))
        return 4
    if op == "delete":
        if wparam >= len(items):
            return LB_ERR  # LB_DELETESTRING / CB_DELETESTRING: an index past the last item
        _delete_item(emu, win, st, wparam)
        return len(items)
    if op == "reset":
        for index in reversed(range(len(items))):
            _delete_item(emu, win, st, index)
        st["cursel"] = -1
        return 0
    if op == "setcursel":
        before = _selected(win, st)
        st["cursel"] = -1 if wparam == 0xFFFFFFFF or wparam >= len(items) else wparam
        _selection_drawn(emu, win, st, before)
        st.pop("caret", None)
        _show_combo_choice(emu, win, st)
        return st["cursel"] & 0xFFFFFFFF
    if op == "getcursel":
        return st["cursel"] & 0xFFFFFFFF
    if op == "getheight":  # 13 pixels, the height of 8-point MS Sans Serif, until the program sets one
        return st.get("height", 13)
    if op == "setheight":
        st["height"] = lparam & 0xFFFF
        return 0
    if op == "gettop":  # the first visible item
        return st.get("top", 0)
    if op == "settop":  # scrolls so the item is at the top, or as far as the list scrolls (its last full page)
        if wparam >= max(len(st["items"]), 1) and wparam != 0:
            return 0xFFFFFFFF  # LB_ERR
        rows = max(1, win.client_size[1] // max(1, st.get("height", 13)))
        top = max(0, min(wparam, len(st["items"]) - rows))
        if top != st.get("top", 0):
            st["top"] = top
            _redraw(emu, win)
        return 0
    if op == "getrect" and win.cls.name == "LISTBOX":
        # LB_GETITEMRECT, as Wine's LISTBOX_GetItemRect for a list of one column: the item's row across the client
        # area, counted from the top item. Index 0 is allowed in an empty list; a later index past the end is
        # LB_ERR with an empty rectangle. Returns whether the row is in the client area.
        if wparam and wparam >= len(items):
            emu.write(lparam, bytes(16))
            return LB_ERR
        width, height = win.client_size
        line = st.get("height", 13)
        top = (wparam - st.get("top", 0)) * line
        emu.write(lparam, struct.pack("<4i", 0, top, width, top + line))
        return int(width > 0 and top < height and top + line > 0)
    if op == "getcaret":  # the item with the focus rectangle: the last one selected or set
        return st.get("caret", max(st["cursel"], 0))
    if op == "setcaret":
        st["caret"] = wparam
        return 0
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
                if op == "select":  # CB_SELECTSTRING shows the item in the edit field too (Wine's COMBO_SelectString)
                    before = _selected(win, st)
                    st["cursel"] = i
                    _selection_drawn(emu, win, st, before)
                    _show_combo_choice(emu, win, st)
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
    if op in ("getselcount", "getselitems"):
        # A multiple-selection box's selected items (LB_GETSELCOUNT; LB_GETSELITEMS fills an array of at most
        # wparam indexes, in order); a single-selection box answers LB_ERR.
        if not win.style & 0x808 or win.cls.name != "LISTBOX":
            return LB_ERR
        chosen = sorted(i for i in st.setdefault("selected", set()) if i < len(items))
        if op == "getselcount":
            return len(chosen)
        chosen = chosen[:wparam]
        emu.write(lparam, struct.pack(f"<{len(chosen)}i", *chosen))
        return len(chosen)
    if op == "setsel":
        before = _selected(win, st)
        if wparam:
            st.setdefault("selected", set()).add(lparam)
        else:
            st.setdefault("selected", set()).discard(lparam)
        _selection_drawn(emu, win, st, before)
        return 0
    return 0


def _delete_item(emu, win, st, index: int) -> None:
    """An item removed from a list or combo box (LB_DELETESTRING, LB_RESETCONTENT, CB_ the same, or the box
    destroyed). An owner-drawn box's owner hears WM_DELETEITEM for it, with a DELETEITEMSTRUCT (CtlType, CtlID,
    itemID, hwndItem, itemData): Microsoft's WM_DELETEITEM, "Windows NT and later: Windows sends a WM_DELETEITEM
    message only for items deleted from an owner-drawn list box ... or owner-drawn combo box". The message comes
    while the item is still in the list, as Wine's LISTBOX_RemoveItem and LISTBOX_ResetContent send it
    (LISTBOX_DeleteItem) before they take the item out, so the owner can still ask the list for the item's data. A
    single-selection list's selection is cleared if it was the item, and follows it down if it was below; a
    multiple-selection list's selected items below it move up a place."""
    from . import user32

    items = st["items"]
    combo = win.cls.name == "COMBOBOX" and win.style & 0x30  # CBS_OWNERDRAWFIXED, CBS_OWNERDRAWVARIABLE
    if (owner_drawn(win) == ODT_LISTBOX or combo) and win.parent in user32.windows(emu):
        p = st.setdefault("delete_item", emu.alloc(20))
        emu.write(p, struct.pack("<5I", ODT_COMBOBOX if combo else ODT_LISTBOX, win.menu & 0xFFFF, index, win.hwnd,
                                 items[index][1]))
        user32.send(emu, win.parent, 0x002D, win.menu & 0xFFFF, p)  # WM_DELETEITEM
    if index >= len(items):  # the owner took it out meanwhile
        return
    del items[index]
    if st["cursel"] == index:
        st["cursel"] = -1
    elif st["cursel"] > index:
        st["cursel"] -= 1
    if st.get("selected"):
        st["selected"] = {i - (i > index) for i in st["selected"] if i != index}
    if st.get("caret", -1) >= len(items):
        st["caret"] = len(items) - 1


def _selected(win, st) -> set:
    """The items a list box has selected: a multiple-selection box's set, else its one selection."""
    if win.style & 0x808:  # LBS_MULTIPLESEL, LBS_EXTENDEDSEL
        return set(st.get("selected", ()))
    return {st["cursel"]} if st["cursel"] >= 0 else set()


def _selection_drawn(emu, win, st, before: set) -> None:
    """An owner-drawn list box whose selection changed: as Windows' list box does, its owner is asked at once to
    draw each item whose selection state changed (the one no longer selected first), with ODA_SELECT and the new
    state in itemState (Microsoft's DRAWITEMSTRUCT: ODA_SELECT "The selection status has changed. The itemState
    member should be checked to determine the new selection state."). Only items in view of a visible list are
    drawn."""
    if owner_drawn(win) != ODT_LISTBOX or win.cls.name != "LISTBOX":
        return
    from . import user32
    from .winapi import HANDLERS

    after = _selected(win, st)
    changed = sorted(before - after) + sorted(after - before)
    if not changed or not HANDLERS["IsWindowVisible"][0](emu, win.hwnd):
        return
    items, line, top = st["items"], max(1, st.get("height", 13)), st.get("top", 0)
    focused = user32._state(emu).get("focus") == win.hwnd
    caret = st.get("caret", max(st["cursel"], 0))
    hdc = HANDLERS["GetDC"][0](emu, win.hwnd)
    p = st.setdefault("dis", emu.alloc(48))
    for i in changed:
        y = (i - top) * line
        if not 0 <= i < len(items) or not -line < y < win.client_size[1]:
            continue
        state = (0x1 if i in after else 0) | (0x10 if focused and i == caret else 0) | (0 if win.enabled else 0x4)
        emu.write(p, struct.pack("<7I4iI", ODT_LISTBOX, win.menu & 0xFFFF, i, 0x2, state, win.hwnd, hdc, 0, y,
                                 win.client_size[0], y + line, items[i][1]))  # ODA_SELECT
        user32.send(emu, win.parent, 0x002B, win.menu & 0xFFFF, p)  # WM_DRAWITEM
    HANDLERS["ReleaseDC"][0](emu, win.hwnd, hdc)


# ----- owner-drawn controls ---------------------------------------------------

ODT_LISTBOX, ODT_COMBOBOX, ODT_BUTTON, ODT_STATIC = 2, 3, 4, 5


def owner_drawn(win) -> int:
    """The ODT_ type of a control its owner draws (an owner-drawn list box, BS_OWNERDRAW button or SS_OWNERDRAW
    static), or 0. Owner-drawn combo boxes aren't modelled."""
    name = win.cls.name if win.cls else ""
    if name == "LISTBOX" and win.style & 0x30:  # LBS_OWNERDRAWFIXED, LBS_OWNERDRAWVARIABLE
        return ODT_LISTBOX
    if name == "BUTTON" and win.style & 0xF == 0xB:
        return ODT_BUTTON
    if name == "STATIC" and win.style & 0x1F == 0xD:
        return ODT_STATIC
    return 0


def _redraw(emu, win) -> None:
    if owner_drawn(win):
        from . import user32

        user32.invalidate(emu, win.hwnd)


def _measure(emu, win, item: int, data: int) -> int:
    """WM_MEASUREITEM to the owner, as a list box asks when it is created: the item height it answers, or 0."""
    from . import user32

    p = emu.alloc(24)
    emu.write(p, struct.pack("<6I", ODT_LISTBOX, win.menu & 0xFFFF, item, win.client_size[0], 0, data))
    user32.send(emu, win.parent, 0x002C, win.menu & 0xFFFF, p)
    return emu.u32(p + 16)


def _draw_item(emu, win, st, kind: int, item: int, state: int, hdc: int, rect, data: int) -> None:
    from . import user32

    p = st.setdefault("dis", emu.alloc(48))
    emu.write(p, struct.pack("<7I4iI", kind, win.menu & 0xFFFF, item & 0xFFFFFFFF, 1, state, win.hwnd, hdc, *rect,
                             data))  # ODA_DRAWENTIRE
    user32.send(emu, win.parent, 0x002B, win.menu & 0xFFFF, p)  # WM_DRAWITEM


def _set_pushed(emu, win, st, pushed: bool) -> None:
    """A button highlighted as the left mouse button goes down on it, and no longer as it comes up (BM_SETSTATE: "A
    button is automatically highlighted when the user positions the cursor over it and presses and holds the left
    mouse button. The highlighting is removed when the user releases the mouse button."). An owner-drawn button's
    owner is asked at once to draw the change: WM_DRAWITEM with ODA_SELECT, ODS_SELECTED while it is held."""
    if bool(st.get("pushed")) == pushed:
        return
    st["pushed"] = pushed
    if owner_drawn(win) != ODT_BUTTON:
        return
    from . import user32
    from .winapi import HANDLERS

    focused = user32._state(emu).get("focus") == win.hwnd
    state = (0x1 if pushed else 0) | (0x10 if focused else 0) | (0 if win.enabled else 0x4)
    hdc = HANDLERS["GetDC"][0](emu, win.hwnd)
    p = st.setdefault("dis", emu.alloc(48))
    emu.write(p, struct.pack("<7I4iI", ODT_BUTTON, win.menu & 0xFFFF, 0, 0x2, state, win.hwnd, hdc, 0, 0,
                             *win.client_size, 0))  # ODA_SELECT
    user32.send(emu, win.parent, 0x002B, win.menu & 0xFFFF, p)  # WM_DRAWITEM
    HANDLERS["ReleaseDC"][0](emu, win.hwnd, hdc)


def _draw_focus(emu, win, st, gained: bool) -> None:
    """An owner-drawn list box gaining or losing the focus: its owner gets WM_DRAWITEM with ODA_FOCUS for the caret
    item, ODS_FOCUS in itemState if the list now has the focus (DRAWITEMSTRUCT: ODA_FOCUS "The control has lost or
    gained the keyboard focus. The itemState member should be checked to determine whether the control has the
    focus."). An empty list box gives itemID -1 and the first line's rectangle, so that only the focus rectangle is
    drawn."""
    from .winapi import HANDLERS

    items, line, top = st["items"], max(1, st.get("height", 13)), st.get("top", 0)
    caret = st.get("caret", max(st["cursel"], 0)) if items else -1
    y = (caret - top) * line if items else 0
    if items and not 0 <= y < win.client_size[1]:
        return  # the caret item is scrolled out of view
    multi = win.style & 0x808  # LBS_MULTIPLESEL, LBS_EXTENDEDSEL
    selected = items and (caret in st.get("selected", ()) if multi else caret == st["cursel"])
    state = (0x1 if selected else 0) | (0x10 if gained else 0) | (0 if win.enabled else 0x4)
    hdc = HANDLERS["GetDC"][0](emu, win.hwnd)
    p = st.setdefault("dis", emu.alloc(48))
    emu.write(p, struct.pack("<7I4iI", ODT_LISTBOX, win.menu & 0xFFFF, caret & 0xFFFFFFFF, 0x4, state, win.hwnd, hdc,
                             0, y, win.client_size[0], y + line, items[caret][1] if items else 0))  # ODA_FOCUS
    from . import user32

    user32.send(emu, win.parent, 0x002B, win.menu & 0xFFFF, p)  # WM_DRAWITEM
    HANDLERS["ReleaseDC"][0](emu, win.hwnd, hdc)


def _draw_items(emu, win, st, hdc: int) -> None:
    """Draw an owner-drawn control as Windows does on WM_PAINT: a list box asks for each visible item from the top
    one, with ODS_SELECTED for a selected item and ODS_FOCUS for the caret item while it has the focus; a button or
    static is one item the size of its client area."""
    from . import user32

    kind = owner_drawn(win)
    width, height = win.client_size
    focused = user32._state(emu).get("focus") == win.hwnd
    disabled = 0 if win.enabled else 0x4  # ODS_DISABLED
    if kind != ODT_LISTBOX:
        state = (0x1 if kind == ODT_BUTTON and st.get("pushed") else 0) | (0x10 if focused else 0) | disabled
        _draw_item(emu, win, st, kind, 0, state, hdc, (0, 0, width, height), 0)
        return
    items, line = st["items"], max(1, st.get("height", 13))
    multi = win.style & 0x808  # LBS_MULTIPLESEL, LBS_EXTENDEDSEL
    caret = st.get("caret", max(st["cursel"], 0))
    for i in range(st.get("top", 0), len(items)):
        y = (i - st.get("top", 0)) * line
        if y >= height:
            break
        selected = i in st.get("selected", ()) if multi else i == st["cursel"]
        state = (0x1 if selected else 0) | (0x10 if focused and i == caret else 0) | disabled
        _draw_item(emu, win, st, ODT_LISTBOX, i, state, hdc, (0, y, width, y + line), items[i][1])


CBN_SELCHANGE, CBN_DROPDOWN, CBN_CLOSEUP, CBN_SELENDOK, CBN_SELENDCANCEL = 1, 7, 8, 9, 10


COMBO_EDIT = 1001  # the ID of an editable combo box's edit field
CBN_EDITCHANGE, CBN_EDITUPDATE = 5, 6


def _combo_edit(emu, win, st, msg: int, wparam: int, lparam: int):
    """An editable combo box (CBS_SIMPLE, CBS_DROPDOWN), as Windows' keeps one: it makes a child edit control (ID
    1001) beside its arrow button when it is created, and gives it the focus whenever it gets the focus. What is
    typed there is the combo box's text: the edit's EN_UPDATE and EN_CHANGE reach the combo box's parent as
    CBN_EDITUPDATE and CBN_EDITCHANGE. WM_SETTEXT and a selection from the list set the edit's text;
    CB_LIMITTEXT and CB_SETEDITSEL go to it as EM_LIMITTEXT and EM_SETSEL, CB_GETEDITSEL as EM_GETSEL. Returns
    None for a message this doesn't handle."""
    from . import user32

    if msg == 0x0001:  # WM_CREATE
        w, h = win.client_size
        arrow = _system_metric(emu, 2) if win.style & 0x3 == 2 else 0  # SM_CXVSCROLL: the arrow button
        st["edit"] = user32.create_window(emu, 0, emu.alloc_bytes(b"EDIT\0"), emu.alloc_bytes(win.text + b"\0"),
                                          0x50000080, 0, 0, max(w - arrow, 0), h, win.hwnd, COMBO_EDIT, 0, 0)
        return None
    edit = st.get("edit")
    if edit not in user32.windows(emu):
        return None
    if msg == 0x0007:  # WM_SETFOCUS
        user32.set_focus(emu, edit)
        return 0
    if msg == 0x0111 and lparam == edit:  # WM_COMMAND from the edit field
        code = wparam >> 16
        if code == 0x0300:  # EN_CHANGE
            win.text = user32.windows(emu)[edit].text
            _notify_parent(emu, win, CBN_EDITCHANGE)
        elif code == 0x0400:  # EN_UPDATE
            _notify_parent(emu, win, CBN_EDITUPDATE)
        return 0
    if msg == WM_SETTEXT:
        win.text = emu.cstr(lparam) if lparam else b""
        user32.send(emu, edit, WM_SETTEXT, 0, lparam)
        return 1
    forwarded = {0x0141: 0x00C5, 0x0142: 0x00B1, 0x0140: 0x00B0}.get(msg)  # CB_LIMITTEXT, CB_SETEDITSEL, CB_GETEDITSEL
    if forwarded == 0x00B1:
        return user32.send(emu, edit, forwarded, lparam & 0xFFFF, lparam >> 16)
    if forwarded:
        return user32.send(emu, edit, forwarded, wparam, lparam)
    return None


def _show_combo_choice(emu, win, st) -> None:
    """A drop-down combo box (CBS_DROPDOWN, CBS_DROPDOWNLIST) shows the item selected, in its edit field if it has
    one (Wine's CBUpdateEdit)."""
    if win.cls.name == "COMBOBOX" and win.style & 0x3 in (2, 3):
        win.text = st["items"][st["cursel"]][0] if st["cursel"] >= 0 else b""
        _set_combo_edit_text(emu, st, win.text)


def _set_combo_edit_text(emu, st, text: bytes) -> None:
    """An editable combo box's edit field shows the item chosen from the list."""
    from . import user32

    edit = st.get("edit")
    if edit in user32.windows(emu):
        user32.send(emu, edit, WM_SETTEXT, 0, emu.alloc_bytes(text + b"\0"))


def _in_combo(emu, win):
    from . import user32

    parent = user32.windows(emu).get(win.parent)
    if parent is not None and parent.cls.name == "COMBOBOX" and win.menu == COMBO_EDIT:
        return parent
    return None


def _edit_in_combo(emu, win, msg: int, wparam: int):
    """An editable combo box's edit field passes the combo box's keys on to it: Up, Down and F4, Alt+Up and
    Alt+Down, and Enter and Esc while the list is open (which it then also asks the dialog manager for)."""
    from . import user32

    combo = _in_combo(emu, win)
    dropped = combo.__dict__.get("control", {}).get("dropped")
    if msg == 0x0087 and dropped and wparam in (0x0D, 0x1B):  # WM_GETDLGCODE
        return 0x80 | 0x8 | 0x1 | 0x4  # DLGC_WANTMESSAGE too
    if (msg == 0x0100 and (wparam in (0x26, 0x28, 0x73) or (dropped and wparam in (0x0D, 0x1B)))) or (
            msg == 0x0104 and wparam in (0x26, 0x28)):
        return user32.send(emu, combo.hwnd, msg, wparam, 0)
    return None


def _system_metric(emu, index: int) -> int:
    from .winapi import HANDLERS

    return HANDLERS["GetSystemMetrics"][0](emu, index)


def _drop_down(emu, win, st, msg: int, wparam: int, lparam: int):
    """A drop-down combo box's list, as Windows' combo box keeps it. A click on the box (on its arrow button, for an
    editable one), F4 or Alt+Down/Up opens it
    (CBN_DROPDOWN to the parent) or, when it is open, closes it on the item selected; Enter does that too. Picking
    an item ends with CBN_SELENDOK, Esc or the focus going elsewhere with CBN_SELENDCANCEL, and either way the list
    closes (CBN_CLOSEUP). The arrow keys move the selection, open or not (CBN_SELCHANGE). CB_SHOWDROPDOWN opens and
    closes it; CB_GETDROPPEDSTATE tells whether it is open. Returns None for a message this doesn't handle."""
    from . import user32

    if msg == 0x0201:  # WM_LBUTTONDOWN
        if user32.GetFocus(emu) != win.hwnd:
            user32.set_focus(emu, win.hwnd)
        # A drop-down list opens from anywhere on it; an editable drop-down (CBS_DROPDOWN) only from its arrow
        # button, the width of a scroll bar's arrow at its right edge
        arrow = win.client_size[0] - _system_metric(emu, 2)  # SM_CXVSCROLL
        if win.style & 0x3 == 3 or (lparam & 0xFFFF) >= arrow or st.get("dropped"):
            _close_list(emu, win, st, True) if st.get("dropped") else _open_list(emu, win, st)
        return 0
    if msg == 0x014F:  # CB_SHOWDROPDOWN
        _open_list(emu, win, st) if wparam else _close_list(emu, win, st, True)
        return 1
    if msg == 0x0157:  # CB_GETDROPPEDSTATE
        return int(bool(st.get("dropped")))
    toggle = (msg == 0x0100 and wparam == 0x73) or (msg == 0x0104 and wparam in (0x26, 0x28))  # F4, Alt+Up/Down
    if toggle:
        _close_list(emu, win, st, True) if st.get("dropped") else _open_list(emu, win, st)
        return 0
    if msg == 0x0100 and st.get("dropped") and wparam in (0x0D, 0x1B):  # Enter, Esc
        _close_list(emu, win, st, wparam == 0x0D)
        return 0
    if msg == 0x0008 and st.get("dropped"):  # WM_KILLFOCUS
        _close_list(emu, win, st, False)
    return None


def _open_list(emu, win, st) -> None:
    if not st.get("dropped"):
        _notify_parent(emu, win, CBN_DROPDOWN)
        st["dropped"] = True


def _close_list(emu, win, st, ok: bool) -> None:
    if st.get("dropped"):
        st["dropped"] = False
        _notify_parent(emu, win, CBN_SELENDOK if ok else CBN_SELENDCANCEL)
        _notify_parent(emu, win, CBN_CLOSEUP)


def _move_selection(emu, win, st, new: int) -> None:
    """Select item `new` (kept in range) of a list or combo box; the parent is told when it changes and the box
    notifies (a combo box always does, a list box with LBS_NOTIFY)."""
    n = len(st["items"])
    if not n:
        return
    new = max(0, min(new, n - 1))
    if new == st["cursel"]:
        return
    before = _selected(win, st) if win.cls.name == "LISTBOX" else set()
    st["cursel"] = new
    _selection_drawn(emu, win, st, before)
    _redraw(emu, win)
    if win.cls.name == "COMBOBOX" and win.style & 0x3 in (2, 3):
        win.text = st["items"][new][0]
        if st.get("edit"):
            from . import user32

            user32.send(emu, st["edit"], WM_SETTEXT, 0, emu.alloc_bytes(win.text + b"\0"))
    if win.cls.name == "COMBOBOX" or win.style & 0x1:  # LBS_NOTIFY
        _notify_parent(emu, win, 1)  # LBN_SELCHANGE / CBN_SELCHANGE


def _item_at(win, st, y: int):
    """The item at y in a list box's client area (fixed-height items, from the top one) and whether y is past them."""
    y = y - 0x10000 if y & 0x8000 else y
    index = st.get("top", 0) + max(y, 0) // max(1, st.get("height", 13))
    last = len(st["items"]) - 1
    return (min(index, max(last, 0)), y < 0 or index > last)


def _list_mouse(emu, win, st, msg: int, lparam: int) -> int:
    """A list box under the mouse, as Windows' list box handles it: the button going down takes the focus and the
    capture and selects the item under it (in a multiple-selection box, toggles it); going up releases the capture
    and, with LBS_NOTIFY, tells the parent LBN_SELCHANGE. A double click is LBN_DBLCLK."""
    from . import user32

    if msg == 0x0203:  # WM_LBUTTONDBLCLK
        if win.style & 0x1:
            _notify_parent(emu, win, 2)  # LBN_DBLCLK
        return 0
    if msg == 0x0201:  # WM_LBUTTONDOWN
        if user32.GetFocus(emu) != win.hwnd:
            user32.set_focus(emu, win.hwnd)
        user32.SetCapture(emu, win.hwnd)
        st["captured"] = True
        index, outside = _item_at(win, st, lparam >> 16)
        if st["items"] and not outside:
            before = _selected(win, st)
            if win.style & 0x808:  # LBS_MULTIPLESEL, LBS_EXTENDEDSEL
                st.setdefault("selected", set()).symmetric_difference_update({index})
                st["caret"] = index
            st["cursel"] = index
            _selection_drawn(emu, win, st, before)
            _redraw(emu, win)
        return 0
    if st.pop("captured", False):  # WM_LBUTTONUP
        user32.ReleaseCapture(emu)
        if win.style & 0x1 and st["items"]:
            _notify_parent(emu, win, 1)  # LBN_SELCHANGE
    return 0


def _list_key(emu, win, st, msg: int, wparam: int) -> int:
    """A list box's WM_KEYDOWN or WM_CHAR. With LBS_WANTKEYBOARDINPUT the owner is asked first (WM_VKEYTOITEM for a
    key, WM_CHARTOITEM for a character in an owner-drawn box without strings): -2 means it handled the key, -1 asks
    for the list box's own handling, and an index moves the selection there. The list box's own keys: Up, Down,
    Page Up, Page Down, Home and End move the selection; a character selects the next item starting with it."""
    from . import user32

    caret = -1
    if win.style & 0x400:  # LBS_WANTKEYBOARDINPUT
        owner_draw_no_strings = win.style & 0x30 and not win.style & 0x40
        ask = 0x002E if msg == 0x0100 else (0x002F if owner_draw_no_strings else 0)  # WM_VKEYTOITEM, WM_CHARTOITEM
        if ask:
            caret = user32.send(emu, win.parent, ask, ((max(st["cursel"], 0) & 0xFFFF) << 16) | (wparam & 0xFFFF),
                                win.hwnd)
            caret = caret - (1 << 32) if caret & 0x80000000 else caret
            if caret == -2:
                return 0
    if caret >= 0:
        _move_selection(emu, win, st, caret)
        return 0
    n, cur = len(st["items"]), st["cursel"]
    if msg == 0x0100:
        page = max(1, win.client_size[1] // max(1, st.get("height", 13)) - 1)  # a page less one item
        target = {0x26: cur - 1, 0x28: cur + 1, 0x21: cur - page, 0x22: cur + page, 0x24: 0, 0x23: n - 1}.get(wparam)
        if target is not None:
            _move_selection(emu, win, st, target)
        return 0
    if not (win.style & 0x30 and not win.style & 0x40):  # a character: the next item that starts with it
        ch = bytes([wparam & 0xFF]).lower()
        for k in range(1, n + 1):
            i = (cur + k) % n
            if st["items"][i][0][:1].lower() == ch:
                _move_selection(emu, win, st, i)
                break
    return 0


def _notify_parent(emu, win, code: int) -> None:
    from . import user32

    user32.send(emu, win.parent, WM_COMMAND, (code << 16) | (win.menu & 0xFFFF), win.hwnd)


def _click(emu, win) -> None:
    """A button is clicked: an automatic check box or radio button changes, then the parent gets BN_CLICKED."""
    st = win.__dict__.setdefault("control", {"check": 0, "items": [], "cursel": -1, "selected": set()})
    kind = win.style & 0xF
    if kind == 3:  # BS_AUTOCHECKBOX
        st["check"] = 0 if st["check"] else 1
    elif kind == 6:  # BS_AUTO3STATE
        st["check"] = (st["check"] + 1) % 3
    elif kind == 9:  # BS_AUTORADIOBUTTON
        control_proc(emu, win, BM_SETCHECK, 1, 0)
    _notify_parent(emu, win, BN_CLICKED)


_EDIT_KEYS = (0x23, 0x24, 0x25, 0x27, 0x2E)  # End, Home, Left, Right, Delete


def _edit_key(emu, win, st, key: int) -> int:
    """An edit control's keys, as Windows' edit control takes them. Home and End go to the start and end of the line
    (of the text, in a single-line box), Left and Right one character. With Shift held the selection runs from where
    it started (its anchor) to the caret's new place; without it, the caret moves and nothing is selected. Delete
    removes the selection, or the character after the caret, and the parent gets EN_CHANGE."""
    text = win.text
    start, end = st.get("sel", (len(text), len(text)))
    start, end = min(start, len(text)), min(end, len(text))
    caret = min(st.get("caret", end), len(text))
    anchor = start if caret == end else end
    shift = 0x10 in emu.state.get("keys_down", ())
    if key == 0x2E:  # Delete
        if win.style & 0x800:  # ES_READONLY
            return 0
        if start == end:
            end = min(start + (2 if text[start:start + 2] == b"\r\n" else 1), len(text))
        if start == end:
            return 0
        win.text = text[:start] + text[end:]
        st["sel"], st["caret"] = (start, start), start
        _notify_parent(emu, win, 0x0300)  # EN_CHANGE
        return 0
    multiline = win.style & 0x4  # ES_MULTILINE
    line_start = text.rfind(b"\n", 0, caret) + 1 if multiline else 0
    line_end = (text.find(b"\r", caret) if text.find(b"\r", caret) >= 0 else len(text)) if multiline else len(text)
    if key == 0x24:  # Home
        caret = line_start
    elif key == 0x23:  # End
        caret = line_end
    elif key == 0x25:  # Left
        caret = start if start != end and not shift else max(caret - 1, 0)
    elif key == 0x27:  # Right
        caret = end if start != end and not shift else min(caret + 1, len(text))
    if not shift:
        anchor = caret
    st["sel"], st["caret"] = (min(anchor, caret), max(anchor, caret)), caret
    return 0


def _signed(v: int) -> int:
    return v - 0x10000 if v & 0x8000 else v


def _char_at(emu, win, st, x: int) -> int:
    """The character boundary in a single-line edit control's text nearest x, in the control's font (or its
    dialog's), measured from the left edge."""
    from . import fonts, gdi32, user32

    handle = st.get("font") or getattr(user32.windows(emu).get(win.parent), "font", 0)
    font = gdi32.obj(emu, handle) if handle else None
    face, metrics = gdi32._face_metrics(font.data if font else {"height": -13, "face": b"System"})
    best, best_gap = 0, abs(x)
    for n in range(1, len(win.text) + 1):
        gap = abs(fonts.text_width(face, metrics, win.text[:n], 0) - x)
        if gap < best_gap:
            best, best_gap = n, gap
    return best


def _edit(emu, win, st, msg, wparam, lparam) -> int:
    """An edit control's typing: a character replaces the selection, or goes at the end; Backspace removes the
    selection or the last character. The parent gets EN_CHANGE. EM_SETSEL and EM_GETSEL keep the selection."""
    text = win.text
    start, end = st.get("sel", (len(text), len(text)))
    start, end = min(start, len(text)), min(end, len(text))
    if msg == 0x00B1:  # EM_SETSEL: -1 for the end is the end of the text
        a = len(text) if wparam == 0xFFFFFFFF else wparam
        b = len(text) if lparam == 0xFFFFFFFF else lparam
        if wparam == 0xFFFFFFFF:  # -1 as the start: no selection
            a = b = len(text)
        st["sel"] = (min(a, b, len(text)), min(max(a, b), len(text)))
        st["caret"] = min(b, len(text))
        return 1
    if msg == 0x00B0:  # EM_GETSEL
        if wparam:
            emu.put_u32(wparam, start)
        if lparam:
            emu.put_u32(lparam, end)
        return (end << 16) | start
    ch = wparam & 0xFF
    lead = st.pop("lead_byte", None)
    if lead is None and ch >= 0x80 and _lead_byte(emu, ch):
        # A double-byte character comes as two WM_CHAR messages, the lead byte first (WM_IME_CHAR): the lead byte is
        # held until its trail byte comes, as Wine's map_wparam_AtoW holds it for its Unicode edit control
        st["lead_byte"] = ch
        return 0
    if ch == 0x08:  # Backspace: the whole character before the insertion point
        if start == end and start > 0:
            start = _char_before(emu, text, start)
        text = text[:start] + text[end:]
        pos = start
    elif (ch >= 0x20 or ch == 0x0A and win.style & 0x4 or ch == 0x0D and win.style & 0x4 and (
            win.style & 0x1000 or not st.get("dialog_mode"))) and not win.style & 0x800:
        # a character, unless ES_READONLY; Enter (with ES_WANTRETURN) or Ctrl+Enter starts a line in a multiline one
        add = b"\r\n" if ch in (0x0A, 0x0D) else bytes(([lead] if lead is not None else []) + [ch])
        limit = st.get("limit", 0x7FFF)
        if len(text) - (end - start) + len(add) > limit:
            return 0
        text = text[:start] + add + text[end:]
        pos = start + len(add)
    else:
        return 0
    if win.style & 0x2000 and ch != 0x08 and not chr(ch).isdigit():  # ES_NUMBER
        return 0
    win.text = text
    st["sel"], st["caret"] = (pos, pos), pos
    _notify_parent(emu, win, 0x0300)  # EN_CHANGE
    return 0


def _lead_byte(emu, ch: int) -> bool:
    from . import codepages

    return codepages.is_lead(codepages.ansi(emu), ch)


def _char_before(emu, text: bytes, pos: int) -> int:
    """Where the character before `pos` starts, a double-byte character's lead byte included (CharPrevA)."""
    at = 0
    while at < pos:
        nxt = at + (2 if _lead_byte(emu, text[at]) and at + 1 < len(text) else 1)
        if nxt >= pos:
            break
        at = nxt
    return at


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

    def drag(self, ident: int, start, end, to: Optional[int] = None, steps: int = 4) -> None:
        """A drag with the mouse from `start` in a control's client area to `end` in the client area of control `to`
        (the same control when None), delivered as Windows delivers it (user32.drag)."""
        from . import user32

        ctrl = user32.GetDlgItem(self.emu, self.hwnd, ident)
        target = ctrl if to is None else user32.GetDlgItem(self.emu, self.hwnd, to)
        self.log.append(f"drag {ident} from {start[0]},{start[1]} to {'' if to is None else f'{to} '}{end[0]},{end[1]}")
        user32.drag(self.emu, ctrl, start, end, target, steps)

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
    # As Windows lays out a dialog (user32._create_dialog): the template is in dialog units, turned into pixels by the
    # font's base units, and gives the client area, around which the frame goes.
    units = user32.dialog_base_units(tmpl)
    exstyle = getattr(tmpl, "exstyle", 0) | (user32.WS_EX_DLGMODALFRAME if tmpl.style & user32.DS_MODALFRAME else 0)
    win = user32.Window(hwnd, dialog_cls, 0, parent, tmpl.style, exstyle,
                        user32.dialog_window_rect(emu, tmpl, parent, exstyle), tmpl.title.encode("cp1252", "replace"),
                        0, bytearray(64))
    win.nc = user32.frame_insets(tmpl.style, exstyle, False)
    win.dlgproc = proc
    font = 0
    if tmpl.font:
        from . import gdi32

        points, face = tmpl.font
        font = win.font = gdi32.new_font(emu, -round(points * 96 / 72), face.encode("cp1252", "replace"))
    st["windows"][hwnd] = win
    for c in tmpl.controls:
        rect = user32.dialog_units(c.rect, units)
        cls = c.cls if c.cls in st["classes"] else "STATIC"
        if st["classes"][cls].python_proc is not None:
            child = st["next_hwnd"]
            st["next_hwnd"] += 4
            st["windows"][child] = user32.Window(child, user32.WindowClass(c.cls, 0, 64, python_proc=control_proc), 0, hwnd,
                                                 c.style | user32.WS_CHILD, 0, rect,
                                                 c.text.encode("cp1252", "replace"), c.id, bytearray(64))
            win.children.append(child)
        else:  # one of the program's own control classes: its window procedure runs
            name_ptr = emu.alloc_bytes(c.cls.encode() + b"\0")
            text_ptr = emu.alloc_bytes(c.text.encode("cp1252", "replace") + b"\0")
            child = user32.create_window(emu, 0, name_ptr, text_ptr, c.style | user32.WS_CHILD, *rect, hwnd, c.id,
                                         emu.base, 0)
            if font and child:
                user32.send(emu, child, 0x0030, font, 0)  # WM_SETFONT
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
    from . import user32

    return user32.dialog_message(emu, win.hwnd, msg, wparam, lparam)


def end_dialog(emu, hwnd, result) -> int:
    from . import user32

    win = user32.windows(emu).get(hwnd)
    dialog = getattr(win, "dialog", None) if win else None
    if dialog is None:
        return 0
    dialog.ended = True
    dialog.result = result
    return 1
