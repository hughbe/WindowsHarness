"""COMCTL32's tree view (SysTreeView32), as comctl32 4.7x behaves. Items are kept here; the program sees them
through HTREEITEM handles (addresses, as comctl32's are) and TVITEMA structures. The parent hears of changes with
WM_NOTIFY in Windows' order: TVN_SELCHANGING then TVN_SELCHANGED, TVN_ITEMEXPANDING then TVN_ITEMEXPANDED (from
TVM_EXPAND only the first time an item is expanded, from the user every time), TVN_DELETEITEM for each item that
goes (an item before its children, and every item when the window is destroyed), TVN_GETDISPINFO for text, images
and child counts the program supplies itself (LPSTR_TEXTCALLBACK, I_IMAGECALLBACK, I_CHILDRENCALLBACK),
TVN_KEYDOWN for each key, and NM_SETFOCUS, NM_KILLFOCUS, NM_CLICK, NM_DBLCLK and NM_RETURN. The keyboard moves
the selection as Windows does: Up, Down, Home, End, Page Up, Page Down, Left (collapse, then the parent),
Right (expand, then the first child), Backspace (the parent), the keypad's + - and *, and typed letters search
the visible items' text."""

from __future__ import annotations

import struct
from dataclasses import dataclass, field
from typing import Dict, List, Optional

TVM_INSERTITEMA, TVM_DELETEITEM, TVM_EXPAND, TVM_GETITEMRECT = 0x1100, 0x1101, 0x1102, 0x1104
TVM_GETCOUNT, TVM_GETINDENT, TVM_SETINDENT, TVM_GETIMAGELIST, TVM_SETIMAGELIST = 0x1105, 0x1106, 0x1107, 0x1108, 0x1109
TVM_GETNEXTITEM, TVM_SELECTITEM, TVM_GETITEMA, TVM_SETITEMA, TVM_EDITLABELA = 0x110A, 0x110B, 0x110C, 0x110D, 0x110E
TVM_GETEDITCONTROL, TVM_GETVISIBLECOUNT, TVM_HITTEST, TVM_CREATEDRAGIMAGE = 0x110F, 0x1110, 0x1111, 0x1112
TVM_SORTCHILDREN, TVM_ENSUREVISIBLE, TVM_SORTCHILDRENCB, TVM_ENDEDITLABELNOW = 0x1113, 0x1114, 0x1115, 0x1116
TVM_GETISEARCHSTRINGA, TVM_SETTOOLTIPS, TVM_GETTOOLTIPS = 0x1117, 0x1118, 0x1119
TVM_SETITEMHEIGHT, TVM_GETITEMHEIGHT, TVM_SETBKCOLOR, TVM_SETTEXTCOLOR = 0x111B, 0x111C, 0x111D, 0x111E
TVM_GETBKCOLOR, TVM_GETTEXTCOLOR = 0x111F, 0x1120

TVI_ROOT, TVI_FIRST, TVI_LAST, TVI_SORT = 0xFFFF0000, 0xFFFF0001, 0xFFFF0002, 0xFFFF0003
TVIF_TEXT, TVIF_IMAGE, TVIF_PARAM, TVIF_STATE, TVIF_HANDLE = 0x1, 0x2, 0x4, 0x8, 0x10
TVIF_SELECTEDIMAGE, TVIF_CHILDREN, TVIF_INTEGRAL = 0x20, 0x40, 0x80
TVIS_SELECTED, TVIS_EXPANDED, TVIS_EXPANDEDONCE = 0x2, 0x20, 0x40
TVGN_ROOT, TVGN_NEXT, TVGN_PREVIOUS, TVGN_PARENT, TVGN_CHILD = 0, 1, 2, 3, 4
TVGN_FIRSTVISIBLE, TVGN_NEXTVISIBLE, TVGN_PREVIOUSVISIBLE, TVGN_DROPHILITE, TVGN_CARET = 5, 6, 7, 8, 9
TVE_COLLAPSE, TVE_EXPAND, TVE_TOGGLE, TVE_COLLAPSERESET = 0x1, 0x2, 0x3, 0x8000
TVC_UNKNOWN, TVC_BYMOUSE, TVC_BYKEYBOARD = 0, 1, 2
TVS_HASBUTTONS, TVS_HASLINES, TVS_LINESATROOT = 0x1, 0x2, 0x4
TVHT_NOWHERE, TVHT_ONITEMICON, TVHT_ONITEMLABEL, TVHT_ONITEMINDENT = 0x1, 0x2, 0x4, 0x8
TVHT_ONITEMBUTTON, TVHT_ONITEMRIGHT, TVHT_ABOVE, TVHT_BELOW = 0x10, 0x20, 0x100, 0x200
TEXTCALLBACK, CALLBACK = 0xFFFFFFFF, -1

TVN_SELCHANGINGA, TVN_SELCHANGEDA, TVN_GETDISPINFOA, TVN_SETDISPINFOA = -401, -402, -403, -404
TVN_ITEMEXPANDINGA, TVN_ITEMEXPANDEDA, TVN_DELETEITEMA, TVN_KEYDOWN = -405, -406, -409, -412
NM_CLICK, NM_DBLCLK, NM_RETURN, NM_SETFOCUS, NM_KILLFOCUS = -2, -3, -4, -7, -8

WM_NOTIFY = 0x004E
SEARCH_PAUSE = 1000  # milliseconds between typed letters before a search starts again

CLASS = "SYSTREEVIEW32"


@dataclass
class Item:
    handle: int
    parent: int  # 0 for an item at the top
    children: List[int] = field(default_factory=list)
    text: Optional[bytes] = b""  # None: the program gives it (LPSTR_TEXTCALLBACK)
    text_ptr: int = 0  # the text in the emulator's memory, where TVITEM.pszText points in notifications
    image: int = 0
    selected_image: int = 0
    child_count: Optional[int] = None  # cChildren when set (I_CHILDRENCALLBACK is -1); None: from the children
    state: int = 0
    param: int = 0
    integral: int = 1


def _tree(emu, win) -> dict:
    tree = win.__dict__.get("tree")
    if tree is None:
        tree = win.__dict__["tree"] = {
            "items": {}, "top": [], "caret": 0, "drop": 0, "first_visible": 0, "indent": 19, "height": 16,
            "images": {0: 0, 2: 0}, "notify": win.parent, "search": b"", "search_time": None,
            "colours": {"bk": 0xFFFFFFFF, "text": 0xFFFFFFFF}, "tooltips": 0, "font": 0, "lnmhdr": 0}
    return tree


# ----- notifications -----------------------------------------------------------------------------------------------

def _send_notify(emu, win, code: int, body: bytes) -> int:
    from . import user32

    tree = _tree(emu, win)
    p = emu.alloc(12 + len(body))
    emu.write(p, struct.pack("<IIi", win.hwnd, win.menu & 0xFFFF, code) + body)
    if tree["notify"] not in user32.windows(emu):
        return 0
    return user32.send(emu, tree["notify"], WM_NOTIFY, win.menu & 0xFFFF, p) & 0xFFFFFFFF


def _tvitem(emu, tree, handle: int, mask: int) -> bytes:
    """A TVITEMA for a notification: the fields `mask` names."""
    item = tree["items"].get(handle)
    if item is None:
        return bytes(40)
    text = TEXTCALLBACK if item.text is None else _text_ptr(emu, item)
    return struct.pack("<10I", mask, handle, item.state, 0xFFFFFFFF, text, 0, item.image & 0xFFFFFFFF,
                       item.selected_image & 0xFFFFFFFF, _children_field(item) & 0xFFFFFFFF, item.param)


def _nmtreeview(emu, tree, action: int, old: int, new: int, mask: int, point=(0, 0)) -> bytes:
    return (struct.pack("<I", action) + _tvitem(emu, tree, old, mask) + _tvitem(emu, tree, new, mask)
            + struct.pack("<ii", *point))


def _text_ptr(emu, item: Item) -> int:
    if not item.text_ptr:
        item.text_ptr = emu.alloc_bytes((item.text or b"") + b"\0")
    return item.text_ptr


def _children_field(item: Item) -> int:
    if item.child_count is not None:
        return item.child_count
    return 1 if item.children else 0


def _disp_info(emu, win, item: Item, mask: int) -> dict:
    """What the program says for the fields it keeps itself (TVN_GETDISPINFO), for the fields `mask` asks for."""
    tree = _tree(emu, win)
    ask = 0
    if mask & TVIF_TEXT and item.text is None:
        ask |= TVIF_TEXT
    if mask & TVIF_IMAGE and item.image == CALLBACK:
        ask |= TVIF_IMAGE
    if mask & TVIF_SELECTEDIMAGE and item.selected_image == CALLBACK:
        ask |= TVIF_SELECTEDIMAGE
    if mask & TVIF_CHILDREN and item.child_count == CALLBACK:
        ask |= TVIF_CHILDREN
    if not ask:
        return {}
    buf = emu.alloc(260)
    emu.write(buf, b"\0")
    p = emu.alloc(52)
    emu.write(p, struct.pack("<IIi", win.hwnd, win.menu & 0xFFFF, TVN_GETDISPINFOA)
              + struct.pack("<10I", ask, item.handle, item.state, 0xFFFFFFFF, buf, 260, 0, 0, 0, item.param))
    from . import user32

    if tree["notify"] in user32.windows(emu):
        user32.send(emu, tree["notify"], WM_NOTIFY, win.menu & 0xFFFF, p)
    _, _, state, _, text, _, image, selected, children, _ = struct.unpack("<IIIIIiiiiI", emu.read(p + 12, 40))
    out = {}
    if ask & TVIF_TEXT:
        out["text"] = emu.cstr(text) if text and text != TEXTCALLBACK else b""
    if ask & TVIF_IMAGE:
        out["image"] = image
    if ask & TVIF_SELECTEDIMAGE:
        out["selected_image"] = selected
    if ask & TVIF_CHILDREN:
        out["children"] = children
    return out


def text_of(emu, win, handle: int) -> bytes:
    """An item's text, as the tree view shows it (asking the program when it keeps the text)."""
    item = _tree(emu, win)["items"][handle]
    return item.text if item.text is not None else _disp_info(emu, win, item, TVIF_TEXT).get("text", b"")


def _has_children(emu, win, item: Item) -> bool:
    if item.child_count == CALLBACK:
        return bool(_disp_info(emu, win, item, TVIF_CHILDREN).get("children", 0))
    return bool(_children_field(item))


# ----- the item tree ----------------------------------------------------------------------------------------------

def _siblings(tree, item: Item) -> List[int]:
    return tree["items"][item.parent].children if item.parent else tree["top"]


def _visible(tree) -> List[int]:
    """The items that are shown, top to bottom: every item whose ancestors are all expanded."""
    out = []

    def walk(handles):
        for h in handles:
            out.append(h)
            item = tree["items"][h]
            if item.state & TVIS_EXPANDED:
                walk(item.children)

    walk(tree["top"])
    return out


def _depth(tree, item: Item) -> int:
    depth = 0
    while item.parent:
        item = tree["items"][item.parent]
        depth += 1
    return depth


def _is_within(tree, handle: int, ancestor: int) -> bool:
    item = tree["items"].get(handle)
    while item is not None and item.parent:
        if item.parent == ancestor:
            return True
        item = tree["items"].get(item.parent)
    return False


def _read_item_fields(emu, item: Item, p: int) -> None:
    mask, _, state, state_mask, text, _, image, selected, children, param = struct.unpack(
        "<IIIIIiiiiI", emu.read(p, 40))
    if mask & TVIF_TEXT:
        item.text = None if text == TEXTCALLBACK else (emu.cstr(text) if text else b"")
        item.text_ptr = 0
    if mask & TVIF_IMAGE:
        item.image = image
    if mask & TVIF_SELECTEDIMAGE:
        item.selected_image = selected
    if mask & TVIF_CHILDREN:
        item.child_count = children
    if mask & TVIF_PARAM:
        item.param = param
    if mask & TVIF_STATE:
        item.state = (item.state & ~state_mask) | (state & state_mask)
    if mask & TVIF_INTEGRAL:
        item.integral = max(1, struct.unpack("<i", emu.read(p + 40, 4))[0])


def insert(emu, win, p_insert: int) -> int:
    tree = _tree(emu, win)
    parent, after = struct.unpack("<II", emu.read(p_insert, 8))
    if parent in (0, TVI_ROOT):
        parent = 0
    elif parent not in tree["items"]:
        return 0
    handle = emu.alloc(0x30)
    item = Item(handle, parent)
    _read_item_fields(emu, item, p_insert + 8)
    siblings = tree["items"][parent].children if parent else tree["top"]
    if after == TVI_FIRST:
        siblings.insert(0, handle)
    elif after == TVI_SORT and item.text is not None:
        key = item.text.lower()
        at = len(siblings)
        for i, h in enumerate(siblings):
            other = tree["items"][h].text
            if other is not None and other.lower() > key:
                at = i
                break
        siblings.insert(at, handle)
    elif after in siblings:
        siblings.insert(siblings.index(after) + 1, handle)
    else:  # TVI_LAST, a callback item sorted, or an item that isn't a sibling
        siblings.append(handle)
    tree["items"][handle] = item
    if not tree["first_visible"]:
        tree["first_visible"] = handle
    _changed(emu, win)
    return handle


def _remove(emu, win, handle: int) -> None:
    """TVN_DELETEITEM for the item, then its children go the same way."""
    tree = _tree(emu, win)
    item = tree["items"].get(handle)
    if item is None:
        return
    _send_notify(emu, win, TVN_DELETEITEMA, _nmtreeview(emu, tree, TVC_UNKNOWN, handle, 0, TVIF_HANDLE | TVIF_PARAM))
    for child in list(item.children):
        _remove(emu, win, child)
    siblings = _siblings(tree, item)
    if handle in siblings:
        siblings.remove(handle)
    del tree["items"][handle]
    for key in ("caret", "drop"):
        if tree[key] == handle:
            tree[key] = 0


def delete(emu, win, handle: int) -> int:
    tree = _tree(emu, win)
    if handle in (0, TVI_ROOT):
        for h in list(tree["top"]):
            _remove(emu, win, h)
        tree["caret"] = tree["first_visible"] = 0
        _changed(emu, win)
        return 1
    item = tree["items"].get(handle)
    if item is None:
        return 0
    successor = 0
    caret = tree["caret"]
    if caret and (caret == handle or _is_within(tree, caret, handle)):
        siblings = _siblings(tree, item)
        i = siblings.index(handle)
        if i + 1 < len(siblings):
            successor = siblings[i + 1]
        elif item.parent:
            successor = item.parent
        elif i > 0:
            successor = siblings[i - 1]
    parent = item.parent
    _remove(emu, win, handle)
    if parent and not tree["items"][parent].children:
        tree["items"][parent].state &= ~TVIS_EXPANDED
    visible = _visible(tree)
    if tree["first_visible"] not in visible:
        tree["first_visible"] = visible[0] if visible else 0
    if not tree["caret"] and successor in tree["items"]:
        select(emu, win, TVGN_CARET, successor, TVC_UNKNOWN)
    _changed(emu, win)
    return 1


def expand(emu, win, handle: int, action: int, user: bool = False) -> int:
    tree = _tree(emu, win)
    item = tree["items"].get(handle)
    if item is None:
        return 0
    kind = action & 0x3
    if kind == TVE_TOGGLE:
        kind = TVE_COLLAPSE if item.state & TVIS_EXPANDED else TVE_EXPAND
    if kind == TVE_EXPAND:
        if item.state & TVIS_EXPANDED:
            return 1
        if not _has_children(emu, win, item):
            return 0
        tell = user or not item.state & TVIS_EXPANDEDONCE
        if tell and _send_notify(emu, win, TVN_ITEMEXPANDINGA,
                                 _nmtreeview(emu, tree, TVE_EXPAND, 0, handle, TVIF_HANDLE | TVIF_STATE | TVIF_PARAM)):
            return 0
        item.state |= TVIS_EXPANDED | TVIS_EXPANDEDONCE
        if tell:
            _send_notify(emu, win, TVN_ITEMEXPANDEDA,
                         _nmtreeview(emu, tree, TVE_EXPAND, 0, handle, TVIF_HANDLE | TVIF_STATE | TVIF_PARAM))
    elif kind == TVE_COLLAPSE:
        if not item.state & TVIS_EXPANDED:
            return 0
        tell = user or not item.state & TVIS_EXPANDEDONCE
        if tell and _send_notify(emu, win, TVN_ITEMEXPANDINGA,
                                 _nmtreeview(emu, tree, TVE_COLLAPSE, 0, handle, TVIF_HANDLE | TVIF_STATE | TVIF_PARAM)):
            return 0
        item.state &= ~TVIS_EXPANDED
        if action & TVE_COLLAPSERESET:
            item.state &= ~TVIS_EXPANDEDONCE
            for child in list(item.children):
                _remove(emu, win, child)
        if tell:
            _send_notify(emu, win, TVN_ITEMEXPANDEDA,
                         _nmtreeview(emu, tree, TVE_COLLAPSE, 0, handle, TVIF_HANDLE | TVIF_STATE | TVIF_PARAM))
        if tree["caret"] and _is_within(tree, tree["caret"], handle):
            select(emu, win, TVGN_CARET, handle, TVC_UNKNOWN)
        visible = _visible(tree)
        if tree["first_visible"] not in visible:
            tree["first_visible"] = handle
    else:
        return 0
    _changed(emu, win)
    return 1


def ensure_visible(emu, win, handle: int) -> int:
    tree = _tree(emu, win)
    item = tree["items"].get(handle)
    if item is None:
        return 0
    parent = item.parent
    while parent:
        if not tree["items"][parent].state & TVIS_EXPANDED:
            expand(emu, win, parent, TVE_EXPAND, user=True)
        parent = tree["items"][parent].parent
    visible = _visible(tree)
    rows = _rows(emu, win)
    if handle in visible:
        top = visible.index(tree["first_visible"]) if tree["first_visible"] in visible else 0
        at = visible.index(handle)
        if at < top:
            tree["first_visible"] = handle
        elif rows and at >= top + rows:
            tree["first_visible"] = visible[at - rows + 1]
    return 1


def select(emu, win, how: int, handle: int, cause: int = TVC_UNKNOWN) -> int:
    tree = _tree(emu, win)
    if handle and handle not in tree["items"]:
        return 0
    if how == TVGN_CARET:
        old = tree["caret"]
        if old == handle:
            if handle:
                ensure_visible(emu, win, handle)
            return 1
        mask = TVIF_TEXT | TVIF_HANDLE | TVIF_STATE | TVIF_PARAM
        if _send_notify(emu, win, TVN_SELCHANGINGA, _nmtreeview(emu, tree, cause, old, handle, mask)):
            return 0
        if old in tree["items"]:
            tree["items"][old].state &= ~TVIS_SELECTED
        if handle:
            tree["items"][handle].state |= TVIS_SELECTED
        tree["caret"] = handle
        _send_notify(emu, win, TVN_SELCHANGEDA, _nmtreeview(emu, tree, cause, old, handle, mask))
        if handle:
            ensure_visible(emu, win, handle)
    elif how == TVGN_DROPHILITE:
        tree["drop"] = handle
    elif how == TVGN_FIRSTVISIBLE:
        if handle:
            ensure_visible(emu, win, handle)
            tree["first_visible"] = handle
    else:
        return 0
    _changed(emu, win)
    return 1


def next_item(emu, win, how: int, handle: int) -> int:
    tree = _tree(emu, win)
    if how == TVGN_ROOT:
        return tree["top"][0] if tree["top"] else 0
    if how == TVGN_CARET:
        return tree["caret"]
    if how == TVGN_DROPHILITE:
        return tree["drop"]
    if how == TVGN_FIRSTVISIBLE:
        return tree["first_visible"]
    if how == TVGN_CHILD and handle in (0, TVI_ROOT):
        return tree["top"][0] if tree["top"] else 0
    item = tree["items"].get(handle)
    if item is None:
        return 0
    if how in (TVGN_NEXT, TVGN_PREVIOUS):
        siblings = _siblings(tree, item)
        i = siblings.index(handle) + (1 if how == TVGN_NEXT else -1)
        return siblings[i] if 0 <= i < len(siblings) else 0
    if how == TVGN_PARENT:
        return item.parent
    if how == TVGN_CHILD:
        return item.children[0] if item.children else 0
    if how in (TVGN_NEXTVISIBLE, TVGN_PREVIOUSVISIBLE):
        visible = _visible(tree)
        if handle not in visible:
            return 0
        i = visible.index(handle) + (1 if how == TVGN_NEXTVISIBLE else -1)
        return visible[i] if 0 <= i < len(visible) else 0
    return 0


def _get_item(emu, win, p: int) -> int:
    tree = _tree(emu, win)
    mask, handle = struct.unpack("<II", emu.read(p, 8))
    item = tree["items"].get(handle)
    if item is None:
        return 0
    given = _disp_info(emu, win, item, mask)
    if mask & TVIF_STATE:
        emu.put_u32(p + 8, item.state)
    if mask & TVIF_TEXT:
        text = given.get("text", item.text if item.text is not None else b"")
        p_text, size = struct.unpack("<Ii", emu.read(p + 16, 8))
        if p_text and size > 0:
            emu.write(p_text, text[:size - 1] + b"\0")
    if mask & TVIF_IMAGE:
        emu.put_u32(p + 24, given.get("image", item.image) & 0xFFFFFFFF)
    if mask & TVIF_SELECTEDIMAGE:
        emu.put_u32(p + 28, given.get("selected_image", item.selected_image) & 0xFFFFFFFF)
    if mask & TVIF_CHILDREN:
        emu.put_u32(p + 32, given.get("children", _children_field(item)) & 0xFFFFFFFF)
    if mask & TVIF_PARAM:
        emu.put_u32(p + 36, item.param)
    if mask & TVIF_INTEGRAL:
        emu.put_u32(p + 40, item.integral)
    return 1


def _set_item(emu, win, p: int) -> int:
    tree = _tree(emu, win)
    item = tree["items"].get(emu.u32(p + 4))
    if item is None:
        return 0
    shown = lambda: (item.text, item.image, item.selected_image, item.child_count, item.state, item.integral)  # noqa: E731
    before = shown()
    _read_item_fields(emu, item, p)
    if shown() != before:  # an item is drawn again only when it changed, as comctl32 does
        _changed(emu, win)
    return 1


def _sort(emu, win, parent: int, recurse: bool, compare: int = 0, data: int = 0) -> int:
    tree = _tree(emu, win)
    if parent in (0, TVI_ROOT):
        siblings = tree["top"]
    elif parent in tree["items"]:
        siblings = tree["items"][parent].children
    else:
        return 0
    import functools

    if compare:
        def cmp(a, b):
            r = emu.call(compare, tree["items"][a].param, tree["items"][b].param, data)
            return struct.unpack("<i", struct.pack("<I", r & 0xFFFFFFFF))[0]
        siblings.sort(key=functools.cmp_to_key(cmp))
    else:
        siblings.sort(key=lambda h: text_of(emu, win, h).lower())
    if recurse:
        for h in list(siblings):
            _sort(emu, win, h, True, compare, data)
    _changed(emu, win)
    return 1


# ----- geometry ------------------------------------------------------------------------------------------------

def _rows(emu, win) -> int:
    return max(0, win.client_size[1] // _tree(emu, win)["height"])


def _image_width(emu, tree) -> int:
    from . import comctl32

    images = comctl32._list(emu, tree["images"][0]) if tree["images"][0] else None
    return images["cx"] + 3 if images else 0


def _level_left(emu, win, item: Item) -> int:
    tree = _tree(emu, win)
    level = _depth(tree, item)
    if win.style & TVS_LINESATROOT and win.style & (TVS_HASLINES | TVS_HASBUTTONS):
        level += 1
    return level * tree["indent"]


def item_rect(emu, win, handle: int, text_only: bool):
    """The item's row (or its text) in client coordinates, or None when it isn't shown."""
    tree = _tree(emu, win)
    visible = _visible(tree)
    if handle not in visible:
        return None
    top = visible.index(tree["first_visible"]) if tree["first_visible"] in visible else 0
    y = (visible.index(handle) - top) * tree["height"]
    if not text_only:
        return 0, y, win.client_size[0], y + tree["height"]
    left = _level_left(emu, win, tree["items"][handle]) + _image_width(emu, tree)
    return left, y, left + _text_width(emu, tree, text_of(emu, win, handle)) + 4, y + tree["height"]


def _text_width(emu, tree, text: bytes) -> int:
    """The text's width in the window's font (WM_SETFONT), or the system font's."""
    from . import fonts, gdi32

    font = gdi32.obj(emu, tree["font"]) if tree["font"] else None
    f, m = gdi32._face_metrics(font.data if font else {"height": -13, "face": b"System"})
    return fonts.text_width(f, m, text)


def hit_test(emu, win, x: int, y: int):
    """(item, TVHT_ flags) for a point in client coordinates."""
    tree = _tree(emu, win)
    w, h = win.client_size
    if y < 0:
        return 0, TVHT_ABOVE
    if y >= h:
        return 0, TVHT_BELOW
    visible = _visible(tree)
    top = visible.index(tree["first_visible"]) if tree["first_visible"] in visible else 0
    row = top + y // tree["height"]
    if row >= len(visible):
        return 0, TVHT_NOWHERE
    handle = visible[row]
    item = tree["items"][handle]
    left = _level_left(emu, win, item)
    icon = _image_width(emu, tree)
    text = item_rect(emu, win, handle, True)
    if x < left:
        button = left - tree["indent"] <= x and win.style & TVS_HASBUTTONS and _has_children(emu, win, item)
        return handle, TVHT_ONITEMBUTTON if button else TVHT_ONITEMINDENT
    if x < left + icon:
        return handle, TVHT_ONITEMICON
    if x < text[2]:
        return handle, TVHT_ONITEMLABEL
    return handle, TVHT_ONITEMRIGHT


def _changed(emu, win) -> None:
    from . import user32

    if win.hwnd in user32.windows(emu):
        user32.invalidate(emu, win.hwnd)


# ----- the keyboard and the mouse ---------------------------------------------------------------------------------

def _key(emu, win, vk: int) -> None:
    tree = _tree(emu, win)
    old = tree["caret"]
    visible = _visible(tree)
    new = 0
    if vk == 0x0D:  # VK_RETURN
        _send_notify(emu, win, NM_RETURN, b"")
        return
    if not visible:
        return
    if not old:
        new = visible[0] if vk in (0x26, 0x28, 0x21, 0x22, 0x24, 0x23) else 0
    elif vk == 0x24:  # VK_HOME
        new = visible[0]
    elif vk == 0x23:  # VK_END
        new = visible[-1]
    elif vk == 0x26:  # VK_UP
        i = visible.index(old)
        new = visible[i - 1] if i > 0 else visible[0]
    elif vk == 0x28:  # VK_DOWN
        i = visible.index(old)
        new = visible[i + 1] if i + 1 < len(visible) else old
    elif vk in (0x21, 0x22):  # VK_PRIOR, VK_NEXT
        step = max(1, _rows(emu, win) - 1)
        i = visible.index(old) + (-step if vk == 0x21 else step)
        new = visible[max(0, min(len(visible) - 1, i))]
    elif vk == 0x08:  # VK_BACK
        new = tree["items"][old].parent
    elif vk == 0x25:  # VK_LEFT
        if tree["items"][old].state & TVIS_EXPANDED:
            expand(emu, win, old, TVE_COLLAPSE, user=True)
        else:
            new = tree["items"][old].parent
    elif vk == 0x27:  # VK_RIGHT
        item = tree["items"][old]
        if _has_children(emu, win, item):
            if not item.state & TVIS_EXPANDED:
                expand(emu, win, old, TVE_EXPAND, user=True)
            elif item.children:
                new = item.children[0]
    elif vk == 0x6B:  # VK_ADD
        expand(emu, win, old, TVE_EXPAND, user=True)
    elif vk == 0x6D:  # VK_SUBTRACT
        expand(emu, win, old, TVE_COLLAPSE, user=True)
    elif vk == 0x6A:  # VK_MULTIPLY: the item and everything under it
        def walk(h):
            expand(emu, win, h, TVE_EXPAND, user=True)
            for c in list(tree["items"][h].children):
                walk(c)
        walk(old)
    if new and new != old:
        select(emu, win, TVGN_CARET, new, TVC_BYKEYBOARD)


def _char(emu, win, ch: int) -> None:
    """A typed character searches the shown items' text from the one after the selection; letters typed quickly
    one after another make a longer search."""
    from . import clock

    tree = _tree(emu, win)
    if ch < 0x20:
        return
    now = clock.ticks(emu)
    if tree["search_time"] is None or now - tree["search_time"] > SEARCH_PAUSE:
        tree["search"] = b""
    tree["search_time"] = now
    tree["search"] += bytes([ch & 0xFF])
    visible = _visible(tree)
    if not visible:
        return
    want = tree["search"].lower()
    start = visible.index(tree["caret"]) if tree["caret"] in visible else -1
    order = visible[start + (1 if len(want) == 1 else 0):] + visible[:start + (1 if len(want) == 1 else 0)]
    for h in order:
        if text_of(emu, win, h).lower().startswith(want):
            select(emu, win, TVGN_CARET, h, TVC_BYKEYBOARD)
            return


def _click(emu, win, lparam: int, double: bool) -> None:
    from . import user32

    x, y = struct.unpack("<hh", struct.pack("<I", lparam & 0xFFFFFFFF))
    handle, flags = hit_test(emu, win, x, y)
    if user32.GetFocus(emu) != win.hwnd:
        user32.set_focus(emu, win.hwnd)
    if not handle:
        return
    if flags & TVHT_ONITEMBUTTON:
        expand(emu, win, handle, TVE_TOGGLE, user=True)
        return
    if double:
        if not _send_notify(emu, win, NM_DBLCLK, b""):
            expand(emu, win, handle, TVE_TOGGLE, user=True)
        return
    if flags & (TVHT_ONITEMICON | TVHT_ONITEMLABEL | TVHT_ONITEMRIGHT | TVHT_ONITEMINDENT):
        select(emu, win, TVGN_CARET, handle, TVC_BYMOUSE)
    _send_notify(emu, win, NM_CLICK, b"")


# ----- the window procedure -------------------------------------------------------------------------------------

def tree_proc(emu, win, msg, wparam, lparam):
    from . import user32

    tree = _tree(emu, win)
    if msg == 0x0081:  # WM_NCCREATE
        return 1
    if msg == 0x0001:  # WM_CREATE: comctl32 tells the window that is the parent now
        tree["notify"] = win.parent
        return 0
    if msg == TVM_INSERTITEMA:
        return insert(emu, win, lparam)
    if msg == TVM_DELETEITEM:
        return delete(emu, win, lparam)
    if msg == TVM_EXPAND:
        return expand(emu, win, lparam, wparam)
    if msg == TVM_GETITEMRECT:
        rect = item_rect(emu, win, emu.u32(lparam), bool(wparam))
        if rect is None:
            return 0
        emu.write(lparam, struct.pack("<4i", *rect))
        return 1
    if msg == TVM_GETCOUNT:
        return len(tree["items"])
    if msg == TVM_GETINDENT:
        return tree["indent"]
    if msg == TVM_SETINDENT:
        tree["indent"] = max(int(wparam), 4)
        _changed(emu, win)
        return 0
    if msg == TVM_GETIMAGELIST:
        return tree["images"].get(wparam, 0)
    if msg == TVM_SETIMAGELIST:
        old = tree["images"].get(wparam, 0)
        tree["images"][wparam] = lparam
        _changed(emu, win)
        return old
    if msg == TVM_GETNEXTITEM:
        return next_item(emu, win, wparam, lparam)
    if msg == TVM_SELECTITEM:
        return select(emu, win, wparam, lparam)
    if msg == TVM_GETITEMA:
        return _get_item(emu, win, lparam)
    if msg == TVM_SETITEMA:
        return _set_item(emu, win, lparam)
    if msg in (TVM_EDITLABELA, TVM_GETEDITCONTROL, TVM_CREATEDRAGIMAGE, TVM_ENDEDITLABELNOW):
        emu.events.append(("TreeView", hex(msg)))  # label editing and drag images aren't modelled
        return 0
    if msg == TVM_GETVISIBLECOUNT:
        return _rows(emu, win)
    if msg == TVM_HITTEST:
        x, y = struct.unpack("<ii", emu.read(lparam, 8))
        handle, flags = hit_test(emu, win, x, y)
        emu.write(lparam + 8, struct.pack("<II", flags, handle))
        return handle
    if msg == TVM_SORTCHILDREN:
        return _sort(emu, win, lparam, bool(wparam))
    if msg == TVM_SORTCHILDRENCB:
        parent, compare, data = struct.unpack("<III", emu.read(lparam, 12))
        return _sort(emu, win, parent, bool(wparam), compare, data)
    if msg == TVM_ENSUREVISIBLE:
        return ensure_visible(emu, win, lparam)
    if msg == TVM_GETISEARCHSTRINGA:
        if lparam:
            emu.write(lparam, tree["search"] + b"\0")
        return len(tree["search"])
    if msg == TVM_SETTOOLTIPS:
        old, tree["tooltips"] = tree["tooltips"], wparam
        return old
    if msg == TVM_GETTOOLTIPS:
        return tree["tooltips"]
    if msg == TVM_SETITEMHEIGHT:
        old = tree["height"]
        tree["height"] = old if wparam == 0xFFFFFFFF else max(1, wparam)
        return old
    if msg == TVM_GETITEMHEIGHT:
        return tree["height"]
    if msg in (TVM_SETBKCOLOR, TVM_SETTEXTCOLOR):
        key = "bk" if msg == TVM_SETBKCOLOR else "text"
        old, tree["colours"][key] = tree["colours"][key], lparam
        return old
    if msg in (TVM_GETBKCOLOR, TVM_GETTEXTCOLOR):
        return tree["colours"]["bk" if msg == TVM_GETBKCOLOR else "text"]
    if msg == 0x0087:  # WM_GETDLGCODE
        return 0x0001 | 0x0080  # DLGC_WANTARROWS | DLGC_WANTCHARS
    if msg == 0x0007:  # WM_SETFOCUS: with nothing selected, the first shown item is
        if not tree["caret"] and tree["first_visible"]:
            select(emu, win, TVGN_CARET, tree["first_visible"], TVC_UNKNOWN)
        _send_notify(emu, win, NM_SETFOCUS, b"")
        return 0
    if msg == 0x0008:  # WM_KILLFOCUS
        _send_notify(emu, win, NM_KILLFOCUS, b"")
        return 0
    if msg == 0x0100:  # WM_KEYDOWN
        _send_notify(emu, win, TVN_KEYDOWN, struct.pack("<HHI", wparam & 0xFFFF, 0, 0))
        _key(emu, win, wparam)
        return 0
    if msg == 0x0102:  # WM_CHAR
        _char(emu, win, wparam)
        return 0
    if msg in (0x0201, 0x0203):  # WM_LBUTTONDOWN, WM_LBUTTONDBLCLK
        _click(emu, win, lparam, msg == 0x0203)
        return 0
    if msg == 0x0030:  # WM_SETFONT
        tree["font"] = wparam
        if lparam:
            _changed(emu, win)
        return 0
    if msg == 0x0031:  # WM_GETFONT
        return tree["font"]
    if msg == 0x000F:  # WM_PAINT: the shown items the program keeps the text of are asked for it
        ps = tree.setdefault("ps", emu.alloc(64))
        user32.BeginPaint(emu, win.hwnd, ps)
        visible = _visible(tree)
        top = visible.index(tree["first_visible"]) if tree["first_visible"] in visible else 0
        for h in visible[top:top + _rows(emu, win) + 1]:
            item = tree["items"][h]
            _disp_info(emu, win, item, TVIF_TEXT | TVIF_IMAGE | TVIF_SELECTEDIMAGE | TVIF_CHILDREN)
        user32.EndPaint(emu, win.hwnd, ps)
        return 0
    if msg == 0x0002:  # WM_DESTROY: every item goes, and the parent hears of each
        for h in list(tree["top"]):
            _remove(emu, win, h)
        return 0
    return user32.default_proc(emu, win.hwnd, msg, wparam, lparam)
