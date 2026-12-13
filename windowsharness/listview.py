"""COMCTL32's list view (SysListView32), as comctl32 4.7x behaves, for the report view programs of the time use.
Items are kept here, by index, each with its sub-items' texts; the program sees them through LVITEMA and
LVCOLUMNA structures. The parent hears of changes with WM_NOTIFY in Windows' order: LVN_INSERTITEM after an item
goes in, LVN_ITEMCHANGING then LVN_ITEMCHANGED when an item's state (selection, focus) changes, LVN_DELETEITEM for
each item that goes (LVN_DELETEALLITEMS first, when they all go: a nonzero answer means no LVN_DELETEITEM for
each, as Windows takes it), LVN_GETDISPINFOA for texts the program keeps itself (LPSTR_TEXTCALLBACK), LVN_KEYDOWN
for each key, and NM_SETFOCUS, NM_KILLFOCUS, NM_CLICK, NM_DBLCLK and NM_RETURN. The keyboard moves the focus
and selection as Windows does: Up, Down, Home, End, Page Up and Page Down; Space selects the focused item. A click
selects the item under the mouse. Nothing is drawn, but WM_PAINT asks for the shown items' callback texts, as
comctl32's painting does."""

from __future__ import annotations

import struct
from dataclasses import dataclass, field
from typing import Dict, List, Optional

LVM_GETBKCOLOR, LVM_SETBKCOLOR, LVM_GETIMAGELIST, LVM_SETIMAGELIST = 0x1000, 0x1001, 0x1002, 0x1003
LVM_GETITEMCOUNT, LVM_GETITEMA, LVM_SETITEMA, LVM_INSERTITEMA = 0x1004, 0x1005, 0x1006, 0x1007
LVM_DELETEITEM, LVM_DELETEALLITEMS, LVM_GETCALLBACKMASK, LVM_SETCALLBACKMASK = 0x1008, 0x1009, 0x100A, 0x100B
LVM_GETNEXTITEM, LVM_FINDITEMA, LVM_GETITEMRECT, LVM_GETSTRINGWIDTHA = 0x100C, 0x100D, 0x100E, 0x1011
LVM_HITTEST, LVM_ENSUREVISIBLE, LVM_REDRAWITEMS, LVM_ARRANGE = 0x1012, 0x1013, 0x1015, 0x1016
LVM_GETCOLUMNA, LVM_SETCOLUMNA, LVM_INSERTCOLUMNA, LVM_DELETECOLUMN = 0x1019, 0x101A, 0x101B, 0x101C
LVM_GETCOLUMNWIDTH, LVM_SETCOLUMNWIDTH, LVM_GETHEADER = 0x101D, 0x101E, 0x101F
LVM_GETTEXTCOLOR, LVM_SETTEXTCOLOR, LVM_GETTEXTBKCOLOR, LVM_SETTEXTBKCOLOR = 0x1023, 0x1024, 0x1025, 0x1026
LVM_GETTOPINDEX, LVM_GETCOUNTPERPAGE, LVM_UPDATE = 0x1027, 0x1028, 0x102A
LVM_SETITEMSTATE, LVM_GETITEMSTATE, LVM_GETITEMTEXTA, LVM_SETITEMTEXTA = 0x102B, 0x102C, 0x102D, 0x102E
LVM_SETITEMCOUNT, LVM_SORTITEMS, LVM_GETSELECTEDCOUNT = 0x102F, 0x1030, 0x1032
LVM_SETEXTENDEDLISTVIEWSTYLE, LVM_GETEXTENDEDLISTVIEWSTYLE = 0x1036, 0x1037

LVIF_TEXT, LVIF_IMAGE, LVIF_PARAM, LVIF_STATE, LVIF_INDENT = 0x1, 0x2, 0x4, 0x8, 0x10
LVIS_FOCUSED, LVIS_SELECTED = 0x1, 0x2
LVNI_ALL, LVNI_FOCUSED, LVNI_SELECTED, LVNI_ABOVE, LVNI_BELOW = 0x0, 0x1, 0x2, 0x100, 0x200
LVCF_FMT, LVCF_WIDTH, LVCF_TEXT, LVCF_SUBITEM = 0x1, 0x2, 0x4, 0x8
LVFI_PARAM, LVFI_STRING, LVFI_PARTIAL = 0x1, 0x2, 0x8
LVHT_NOWHERE, LVHT_ONITEMLABEL, LVHT_ABOVE, LVHT_BELOW = 0x1, 0x4, 0x8, 0x10
LVS_SINGLESEL = 0x4
TEXTCALLBACK = 0xFFFFFFFF

LVN_ITEMCHANGING, LVN_ITEMCHANGED, LVN_INSERTITEM, LVN_DELETEITEM, LVN_DELETEALLITEMS = -100, -101, -102, -103, -104
LVN_GETDISPINFOA, LVN_KEYDOWN = -150, -155
NM_CLICK, NM_DBLCLK, NM_RETURN, NM_SETFOCUS, NM_KILLFOCUS = -2, -3, -4, -7, -8

WM_NOTIFY = 0x004E
VK_SPACE, VK_PRIOR, VK_NEXT, VK_END, VK_HOME, VK_UP, VK_DOWN = 0x20, 0x21, 0x22, 0x23, 0x24, 0x26, 0x28

CLASS = "SYSLISTVIEW32"
ROW_HEIGHT = 16  # MS Sans Serif 8's rows, with a small icon list's 16 pixels
HEADER_HEIGHT = 20  # the report view's header


@dataclass
class Item:
    texts: List[Optional[bytes]] = field(default_factory=lambda: [b""])  # by sub-item; None: the program gives it
    image: int = 0
    state: int = 0
    param: int = 0
    indent: int = 0
    text_ptrs: Dict[int, int] = field(default_factory=dict)  # sub-item: its text in the emulator's memory


@dataclass
class Column:
    fmt: int = 0
    width: int = 0
    text: bytes = b""
    sub_item: int = 0


def _list(emu, win) -> dict:
    lv = win.__dict__.get("list_view")
    if lv is None:
        lv = win.__dict__["list_view"] = {
            "items": [], "columns": [], "top": 0, "notify": win.parent, "images": {}, "extended": 0,
            "colours": {"bk": 0xFFFFFF, "text": 0, "text_bk": 0xFFFFFF}, "callback_mask": 0, "font": 0}
    return lv


def rows(emu, win) -> List[List[bytes]]:
    """Each item's texts, column by column, as the list shows them (callback texts asked for)."""
    lv = _list(emu, win)
    count = max(1, len(lv["columns"]))
    return [[_text(emu, win, i, s) for s in range(count)] for i in range(len(lv["items"]))]


def selected(emu, win) -> List[int]:
    return [i for i, item in enumerate(_list(emu, win)["items"]) if item.state & LVIS_SELECTED]


# ----- notifications -----------------------------------------------------------------------------------------------

def _send_notify(emu, win, code: int, body: bytes) -> int:
    from . import user32

    lv = _list(emu, win)
    p = emu.alloc(12 + len(body))
    emu.write(p, struct.pack("<IIi", win.hwnd, win.menu & 0xFFFF, code) + body)
    if lv["notify"] not in user32.windows(emu):
        return 0
    return user32.send(emu, lv["notify"], WM_NOTIFY, win.menu & 0xFFFF, p) & 0xFFFFFFFF


def _nmlistview(index: int, sub_item: int = 0, new: int = 0, old: int = 0, changed: int = 0, param: int = 0,
                point=(0, 0)) -> bytes:
    """NMLISTVIEW after its NMHDR."""
    return struct.pack("<iiIIIiiI", index, sub_item, new, old, changed, point[0], point[1], param)


def _text(emu, win, index: int, sub_item: int) -> bytes:
    """An item's text in a column: the program's own (LVN_GETDISPINFOA) for a callback text."""
    item = _list(emu, win)["items"][index]
    text = item.texts[sub_item] if sub_item < len(item.texts) else b""
    if text is not None:
        return text
    buf = emu.alloc(260)
    emu.write(buf, b"\0")
    p = emu.alloc(12 + 40)
    emu.write(p, struct.pack("<IIi", win.hwnd, win.menu & 0xFFFF, LVN_GETDISPINFOA)
              + struct.pack("<IiiIIIiiI", LVIF_TEXT, index, sub_item, item.state, 0, buf, 260, item.image,
                            item.param) + bytes(4))
    from . import user32

    lv = _list(emu, win)
    if lv["notify"] in user32.windows(emu):
        user32.send(emu, lv["notify"], WM_NOTIFY, win.menu & 0xFFFF, p)
    given = emu.u32(p + 12 + 20)
    return emu.cstr(given) if given and given != TEXTCALLBACK else b""


def _set_state(emu, win, index: int, state: int, mask: int) -> bool:
    """Change one item's state bits (mask), with LVN_ITEMCHANGING (which can refuse) and LVN_ITEMCHANGED."""
    item = _list(emu, win)["items"][index]
    new = (item.state & ~mask) | (state & mask)
    if new == item.state:
        return True
    body = _nmlistview(index, 0, new, item.state, LVIF_STATE, item.param)
    if _send_notify(emu, win, LVN_ITEMCHANGING, body):
        return False
    old, item.state = item.state, new
    _send_notify(emu, win, LVN_ITEMCHANGED, _nmlistview(index, 0, new, old, LVIF_STATE, item.param))
    return True


def _set_states(emu, win, index: int, state: int, mask: int) -> int:
    """LVM_SETITEMSTATE: index -1 is every item. A single-selection list loses its other selection first, and
    the focus is on one item only."""
    lv = _list(emu, win)
    targets = range(len(lv["items"])) if index == -1 else [index]
    if index != -1 and not 0 <= index < len(lv["items"]):
        return 0
    for i in targets:
        if index != -1 and state & mask & LVIS_FOCUSED:
            for j, other in enumerate(lv["items"]):
                if j != i and other.state & LVIS_FOCUSED:
                    _set_state(emu, win, j, 0, LVIS_FOCUSED)
        if index != -1 and state & mask & LVIS_SELECTED and win.style & LVS_SINGLESEL:
            for j, other in enumerate(lv["items"]):
                if j != i and other.state & LVIS_SELECTED:
                    _set_state(emu, win, j, 0, LVIS_SELECTED)
        _set_state(emu, win, i, state, mask)
    return 1


# ----- items -------------------------------------------------------------------------------------------------------

def _read_text(emu, p: int) -> Optional[bytes]:
    if p == TEXTCALLBACK:
        return None
    return emu.cstr(p) if p else b""


def insert(emu, win, p: int) -> int:
    mask, index, _, state, state_mask, text, _, image, param = struct.unpack("<IiiIIIiiI", emu.read(p, 36))
    lv = _list(emu, win)
    index = max(0, min(index, len(lv["items"])))
    item = Item(texts=[_read_text(emu, text) if mask & LVIF_TEXT else b""],
                image=image if mask & LVIF_IMAGE else 0, param=param if mask & LVIF_PARAM else 0)
    lv["items"].insert(index, item)
    _send_notify(emu, win, LVN_INSERTITEM, _nmlistview(index, param=item.param))
    if mask & LVIF_STATE and state & state_mask:
        _set_states(emu, win, index, state, state_mask)
    _changed(emu, win)
    return index


def delete(emu, win, index: int) -> int:
    lv = _list(emu, win)
    if not 0 <= index < len(lv["items"]):
        return 0
    _send_notify(emu, win, LVN_DELETEITEM, _nmlistview(index, param=lv["items"][index].param))
    del lv["items"][index]
    lv["top"] = min(lv["top"], max(0, len(lv["items"]) - 1))
    _changed(emu, win)
    return 1


def delete_all(emu, win) -> int:
    lv = _list(emu, win)
    if lv["items"] and not _send_notify(emu, win, LVN_DELETEALLITEMS, _nmlistview(-1)):
        for index in range(len(lv["items"])):
            _send_notify(emu, win, LVN_DELETEITEM, _nmlistview(index, param=lv["items"][index].param))
    lv["items"], lv["top"] = [], 0
    _changed(emu, win)
    return 1


def _get_item(emu, win, p: int) -> int:
    mask, index, sub_item, _, state_mask, text, size = struct.unpack("<IiiIIIi", emu.read(p, 28))
    lv = _list(emu, win)
    if not 0 <= index < len(lv["items"]):
        return 0
    item = lv["items"][index]
    if mask & LVIF_TEXT and text and size > 0:
        value = _text(emu, win, index, sub_item)[:size - 1]
        emu.write(text, value + b"\0")
    if mask & LVIF_STATE:
        emu.write(p + 12, struct.pack("<I", item.state & state_mask))
    if mask & LVIF_IMAGE:
        emu.write(p + 28, struct.pack("<i", item.image))
    if mask & LVIF_PARAM:
        emu.write(p + 32, struct.pack("<I", item.param))
    return 1


def _set_item(emu, win, p: int) -> int:
    mask, index, sub_item, state, state_mask, text, _, image, param = struct.unpack("<IiiIIIiiI", emu.read(p, 36))
    lv = _list(emu, win)
    if not 0 <= index < len(lv["items"]):
        return 0
    item = lv["items"][index]
    if mask & LVIF_TEXT:
        while len(item.texts) <= sub_item:
            item.texts.append(b"")
        item.texts[sub_item] = _read_text(emu, text)
        item.text_ptrs.pop(sub_item, None)
    if sub_item == 0:
        if mask & LVIF_IMAGE:
            item.image = image
        if mask & LVIF_PARAM:
            item.param = param
        if mask & LVIF_STATE:
            _set_states(emu, win, index, state, state_mask)
    _changed(emu, win)
    return 1


def next_item(emu, win, start: int, flags: int) -> int:
    """LVM_GETNEXTITEM: the next item after start (-1: from the first) with the state bits flags asks for, going
    down, or up with LVNI_ABOVE."""
    lv = _list(emu, win)
    want = flags & (LVNI_FOCUSED | LVNI_SELECTED)
    count = len(lv["items"])
    if flags & LVNI_ABOVE:
        order = range(start - 1, -1, -1)
    elif flags & LVNI_BELOW or start != -1:
        order = range(start + 1, count)
    else:
        order = range(count)
    for i in order:
        if lv["items"][i].state & want == want:
            return i
    return -1


def find(emu, win, start: int, p: int) -> int:
    flags, text, param = struct.unpack("<III", emu.read(p, 12))
    lv = _list(emu, win)
    wanted = emu.cstr(text).lower() if flags & LVFI_STRING and text else b""
    for i in range(start + 1, len(lv["items"])):
        if flags & LVFI_PARAM and lv["items"][i].param != param:
            continue
        if flags & LVFI_STRING:
            mine = _text(emu, win, i, 0).lower()
            if not (mine.startswith(wanted) if flags & LVFI_PARTIAL else mine == wanted):
                continue
        return i
    return -1


def _sort(emu, win, data: int, compare: int) -> int:
    """LVM_SORTITEMS: a merge sort, calling the program's comparison with the two items' lParams."""
    lv = _list(emu, win)

    def merge(items):
        if len(items) < 2:
            return items
        half = len(items) // 2
        left, right, out = merge(items[:half]), merge(items[half:]), []
        while left and right:
            r = emu.call(compare, left[0].param, right[0].param, data) & 0xFFFFFFFF
            out.append(right.pop(0) if r and r < 0x80000000 else left.pop(0))
        return out + left + right

    lv["items"] = merge(list(lv["items"]))
    _changed(emu, win)
    return 1


# ----- columns -----------------------------------------------------------------------------------------------------

def _insert_column(emu, win, index: int, p: int) -> int:
    mask, fmt, width, text, _, sub_item = struct.unpack("<IiiIii", emu.read(p, 24))
    lv = _list(emu, win)
    index = max(0, min(index, len(lv["columns"])))
    lv["columns"].insert(index, Column(fmt if mask & LVCF_FMT else 0, width if mask & LVCF_WIDTH else 0,
                                       emu.cstr(text) if mask & LVCF_TEXT and text else b"",
                                       sub_item if mask & LVCF_SUBITEM else index))
    return index


def _get_column(emu, win, index: int, p: int) -> int:
    mask, _, _, text, size, _ = struct.unpack("<IiiIii", emu.read(p, 24))
    lv = _list(emu, win)
    if not 0 <= index < len(lv["columns"]):
        return 0
    column = lv["columns"][index]
    emu.write(p + 4, struct.pack("<ii", column.fmt, column.width))
    if mask & LVCF_TEXT and text and size > 0:
        emu.write(text, column.text[:size - 1] + b"\0")
    emu.write(p + 20, struct.pack("<i", column.sub_item))
    return 1


# ----- layout and input --------------------------------------------------------------------------------------------

def _per_page(win) -> int:
    return max(1, (win.rect[3] - HEADER_HEIGHT) // ROW_HEIGHT)


def item_rect(emu, win, index: int):
    lv = _list(emu, win)
    y = HEADER_HEIGHT + (index - lv["top"]) * ROW_HEIGHT
    width = sum(c.width for c in lv["columns"]) or win.rect[2]
    return 0, y, width, y + ROW_HEIGHT


def hit_test(emu, win, x: int, y: int):
    lv = _list(emu, win)
    if y < HEADER_HEIGHT:
        return -1, LVHT_ABOVE if y < 0 else LVHT_NOWHERE
    index = lv["top"] + (y - HEADER_HEIGHT) // ROW_HEIGHT
    if index >= len(lv["items"]):
        return -1, LVHT_NOWHERE
    return index, LVHT_ONITEMLABEL


def ensure_visible(emu, win, index: int) -> int:
    lv = _list(emu, win)
    if not 0 <= index < len(lv["items"]):
        return 0
    if index < lv["top"]:
        lv["top"] = index
    elif index >= lv["top"] + _per_page(win):
        lv["top"] = index - _per_page(win) + 1
    return 1


def _changed(emu, win) -> None:
    from . import user32

    if win.hwnd in user32.windows(emu):
        user32.InvalidateRect(emu, win.hwnd, 0, 1)


def _choose(emu, win, index: int) -> None:
    """The user moves to an item: it gets the focus and is the only one selected."""
    for j in selected(emu, win):
        if j != index:
            _set_state(emu, win, j, 0, LVIS_SELECTED)
    _set_states(emu, win, index, LVIS_FOCUSED | LVIS_SELECTED, LVIS_FOCUSED | LVIS_SELECTED)
    ensure_visible(emu, win, index)


def _key(emu, win, vk: int) -> None:
    lv = _list(emu, win)
    count = len(lv["items"])
    if not count:
        return
    focused = next_item(emu, win, -1, LVNI_FOCUSED)
    if vk == VK_SPACE:
        if focused >= 0:
            _set_states(emu, win, focused, LVIS_SELECTED, LVIS_SELECTED)
        return
    moves = {VK_UP: focused - 1, VK_DOWN: focused + 1, VK_HOME: 0, VK_END: count - 1,
             VK_PRIOR: focused - _per_page(win) + 1, VK_NEXT: focused + _per_page(win) - 1}
    if vk not in moves:
        return
    target = 0 if focused < 0 and vk in (VK_UP, VK_DOWN) else moves[vk]
    _choose(emu, win, max(0, min(count - 1, target)))


def _click(emu, win, lparam: int, double: bool) -> None:
    from . import user32

    x, y = struct.unpack("<hh", struct.pack("<I", lparam & 0xFFFFFFFF))
    user32.SetFocus(emu, win.hwnd)
    index, _ = hit_test(emu, win, x, y)
    if index >= 0:
        _choose(emu, win, index)
    else:
        for j in selected(emu, win):
            _set_state(emu, win, j, 0, LVIS_SELECTED)
    _send_notify(emu, win, NM_DBLCLK if double else NM_CLICK, b"")


# ----- the window procedure ----------------------------------------------------------------------------------------

def list_proc(emu, win, msg, wparam, lparam):
    from . import user32

    lv = _list(emu, win)
    index = wparam - (1 << 32) if wparam & 0x80000000 else wparam
    if msg == 0x0081:  # WM_NCCREATE
        return 1
    if msg == 0x0001:  # WM_CREATE: comctl32 tells the window that is the parent now
        lv["notify"] = win.parent
        return 0
    if msg == LVM_INSERTITEMA:
        return insert(emu, win, lparam) & 0xFFFFFFFF
    if msg == LVM_DELETEITEM:
        return delete(emu, win, index)
    if msg == LVM_DELETEALLITEMS:
        return delete_all(emu, win)
    if msg == LVM_GETITEMCOUNT:
        return len(lv["items"])
    if msg == LVM_GETITEMA:
        return _get_item(emu, win, lparam)
    if msg == LVM_SETITEMA:
        return _set_item(emu, win, lparam)
    if msg == LVM_GETITEMTEXTA:  # the LVITEMA gives the sub-item and the buffer
        sub_item, text, size = emu.u32(lparam + 8), emu.u32(lparam + 20), emu.u32(lparam + 24)
        if not 0 <= index < len(lv["items"]) or not text or not 0 < size < 0x80000000:
            return 0
        value = _text(emu, win, index, sub_item)[:size - 1]
        emu.write(text, value + b"\0")
        return len(value)
    if msg == LVM_SETITEMTEXTA:
        if not 0 <= index < len(lv["items"]):
            return 0
        sub_item, text = emu.u32(lparam + 8), emu.u32(lparam + 20)
        item = lv["items"][index]
        while len(item.texts) <= sub_item:
            item.texts.append(b"")
        item.texts[sub_item] = _read_text(emu, text)
        _changed(emu, win)
        return 1
    if msg == LVM_SETITEMSTATE:
        state, mask = struct.unpack("<II", emu.read(lparam + 12, 8))
        return _set_states(emu, win, index, state, mask)
    if msg == LVM_GETITEMSTATE:
        return lv["items"][index].state & lparam if 0 <= index < len(lv["items"]) else 0
    if msg == LVM_GETNEXTITEM:
        return next_item(emu, win, index, lparam) & 0xFFFFFFFF
    if msg == LVM_GETSELECTEDCOUNT:
        return len(selected(emu, win))
    if msg == LVM_FINDITEMA:
        return find(emu, win, index, lparam) & 0xFFFFFFFF
    if msg == LVM_GETITEMRECT:
        if not 0 <= index < len(lv["items"]):
            return 0
        emu.write(lparam, struct.pack("<4i", *item_rect(emu, win, index)))
        return 1
    if msg == LVM_HITTEST:
        x, y = struct.unpack("<ii", emu.read(lparam, 8))
        hit, flags = hit_test(emu, win, x, y)
        emu.write(lparam + 8, struct.pack("<Ii", flags, hit))
        return hit & 0xFFFFFFFF
    if msg == LVM_ENSUREVISIBLE:
        return ensure_visible(emu, win, index)
    if msg == LVM_SORTITEMS:
        return _sort(emu, win, wparam, lparam)
    if msg == LVM_INSERTCOLUMNA:
        return _insert_column(emu, win, index, lparam)
    if msg == LVM_DELETECOLUMN:
        if not 0 <= index < len(lv["columns"]):
            return 0
        del lv["columns"][index]
        return 1
    if msg == LVM_GETCOLUMNA:
        return _get_column(emu, win, index, lparam)
    if msg == LVM_SETCOLUMNA:
        mask, fmt, width, text, _, _ = struct.unpack("<IiiIii", emu.read(lparam, 24))
        if not 0 <= index < len(lv["columns"]):
            return 0
        column = lv["columns"][index]
        column.fmt = fmt if mask & LVCF_FMT else column.fmt
        column.width = width if mask & LVCF_WIDTH else column.width
        column.text = emu.cstr(text) if mask & LVCF_TEXT and text else column.text
        return 1
    if msg == LVM_GETCOLUMNWIDTH:
        return lv["columns"][index].width if 0 <= index < len(lv["columns"]) else 0
    if msg == LVM_SETCOLUMNWIDTH:
        if 0 <= index < len(lv["columns"]):
            lv["columns"][index].width = lparam & 0xFFFF
        return 1
    if msg == LVM_GETSTRINGWIDTHA:
        return 6 * len(emu.cstr(lparam)) if lparam else 0
    if msg == LVM_GETIMAGELIST:
        return lv["images"].get(wparam, 0)
    if msg == LVM_SETIMAGELIST:
        old, lv["images"][wparam] = lv["images"].get(wparam, 0), lparam
        return old
    if msg in (LVM_SETBKCOLOR, LVM_SETTEXTCOLOR, LVM_SETTEXTBKCOLOR):
        key = {LVM_SETBKCOLOR: "bk", LVM_SETTEXTCOLOR: "text", LVM_SETTEXTBKCOLOR: "text_bk"}[msg]
        lv["colours"][key] = lparam
        return 1
    if msg in (LVM_GETBKCOLOR, LVM_GETTEXTCOLOR, LVM_GETTEXTBKCOLOR):
        return lv["colours"][{LVM_GETBKCOLOR: "bk", LVM_GETTEXTCOLOR: "text", LVM_GETTEXTBKCOLOR: "text_bk"}[msg]]
    if msg == LVM_GETCALLBACKMASK:
        return lv["callback_mask"]
    if msg == LVM_SETCALLBACKMASK:
        lv["callback_mask"] = wparam
        return 1
    if msg == LVM_SETEXTENDEDLISTVIEWSTYLE:
        old = lv["extended"]
        lv["extended"] = (old & ~wparam) | (lparam & wparam) if wparam else lparam
        return old
    if msg == LVM_GETEXTENDEDLISTVIEWSTYLE:
        return lv["extended"]
    if msg == LVM_GETTOPINDEX:
        return lv["top"]
    if msg == LVM_GETCOUNTPERPAGE:
        return _per_page(win)
    if msg in (LVM_REDRAWITEMS, LVM_UPDATE, LVM_ARRANGE, LVM_SETITEMCOUNT):
        _changed(emu, win)
        return 1
    if msg == LVM_GETHEADER:
        emu.events.append(("ListView", "LVM_GETHEADER"))  # the header control isn't modelled
        return 0
    if msg == 0x0087:  # WM_GETDLGCODE
        return 0x0001  # DLGC_WANTARROWS
    if msg == 0x0007:  # WM_SETFOCUS: the focused item is selected again, or the first item gets the focus
        if lv["items"] and next_item(emu, win, -1, LVNI_FOCUSED) < 0:
            _set_states(emu, win, 0, LVIS_FOCUSED, LVIS_FOCUSED)
        _send_notify(emu, win, NM_SETFOCUS, b"")
        return 0
    if msg == 0x0008:  # WM_KILLFOCUS
        _send_notify(emu, win, NM_KILLFOCUS, b"")
        return 0
    if msg == 0x0100:  # WM_KEYDOWN
        _send_notify(emu, win, LVN_KEYDOWN, struct.pack("<HHI", wparam & 0xFFFF, 0, 0))
        if wparam == 0x0D:  # VK_RETURN
            _send_notify(emu, win, NM_RETURN, b"")
        _key(emu, win, wparam)
        return 0
    if msg in (0x0201, 0x0203):  # WM_LBUTTONDOWN, WM_LBUTTONDBLCLK
        _click(emu, win, lparam, msg == 0x0203)
        return 0
    if msg == 0x0030:  # WM_SETFONT
        lv["font"] = wparam
        return 0
    if msg == 0x0031:  # WM_GETFONT
        return lv["font"]
    if msg == 0x000F:  # WM_PAINT: the shown items' callback texts are asked for
        ps = lv.setdefault("ps", emu.alloc(64))
        user32.BeginPaint(emu, win.hwnd, ps)
        for i in range(lv["top"], min(len(lv["items"]), lv["top"] + _per_page(win) + 1)):
            for s in range(max(1, len(lv["columns"]))):
                _text(emu, win, i, s)
        user32.EndPaint(emu, win.hwnd, ps)
        return 0
    if msg == 0x0002:  # WM_DESTROY: every item goes, and the parent hears of it
        if lv["items"]:
            delete_all(emu, win)
        return 0
    return user32.default_proc(emu, win.hwnd, msg, wparam, lparam)
