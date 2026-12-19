"""Rich Edit 2.0 (RICHED20.DLL), which Outlook loads for its edit boxes and message text: loading it registers its
window classes, RichEdit20A and RichEdit20W. Rich Edit 1.0 (RICHED32.DLL, class RICHEDIT), which MAPI's address
book uses, is the same stand-in. Its code is not run: the DLL is on the Office CD, so it is stood in
for here, as Rich Edit behaves (Wine's riched20 is the reference for the details).

The control keeps plain text and a selection. Typing replaces the selection; Backspace and Delete remove it or
the character before or after the caret; Left, Right, Home and End move the caret, and with Shift extend the
selection. EM_SETSEL, EM_EXSETSEL, EM_REPLACESEL, EM_GETSELTEXT, EM_GETTEXTRANGE, EM_GETTEXTLENGTHEX, text limits
(EM_LIMITTEXT, EM_EXLIMITTEXT; 32767 characters to begin with) and plain-text streaming (EM_STREAMIN, EM_STREAMOUT
with SF_TEXT) work on that text. Unlike an edit box, Rich Edit tells its parent of changes only when its event
mask asks (EM_SETEVENTMASK): EN_UPDATE and EN_CHANGE by WM_COMMAND, EN_SELCHANGE by WM_NOTIFY. EN_SETFOCUS,
EN_KILLFOCUS and EN_MAXTEXT are always sent. In a dialog (WM_GETDLGCODE with a message), Tab moves to the next
control itself (WM_NEXTDLGCTL to the parent). Character and paragraph formats are kept as they were set, and
nothing is drawn."""

from __future__ import annotations

import struct

from . import rtf
from .mapi import _IUNKNOWN, INTERFACES, MapiObject, S_OK, call_method
from .winapi import FAKE_MODULE_LOADERS, FAKE_MODULES

RICHEDIT_CLASSES = ("RICHEDIT20A", "RICHEDIT20W")

WM_USER = 0x0400
EM_GETSEL, EM_SETSEL, EM_GETMODIFY, EM_SETMODIFY, EM_GETLINECOUNT = 0x00B0, 0x00B1, 0x00B8, 0x00B9, 0x00BA
EM_REPLACESEL, EM_LIMITTEXT, EM_CANUNDO, EM_UNDO, EM_EMPTYUNDOBUFFER = 0x00C2, 0x00C5, 0x00C6, 0x00C7, 0x00CD
EM_SETREADONLY, EM_GETLIMITTEXT = 0x00CF, 0x00D5
EM_GETCHARFORMAT, EM_GETEVENTMASK, EM_EXGETSEL, EM_EXLIMITTEXT = WM_USER + 58, WM_USER + 59, WM_USER + 52, WM_USER + 53
EM_EXSETSEL, EM_GETPARAFORMAT, EM_GETSELTEXT, EM_SETBKGNDCOLOR = WM_USER + 55, WM_USER + 61, WM_USER + 62, WM_USER + 67
EM_SETCHARFORMAT, EM_SETEVENTMASK, EM_SETPARAFORMAT, EM_SETTARGETDEVICE = WM_USER + 68, WM_USER + 69, WM_USER + 71, \
    WM_USER + 72
EM_STREAMIN, EM_STREAMOUT, EM_GETTEXTRANGE, EM_SETOPTIONS, EM_GETOPTIONS = WM_USER + 73, WM_USER + 74, WM_USER + 75, \
    WM_USER + 77, WM_USER + 78
EM_GETTEXTLENGTHEX = WM_USER + 95
EM_GETOLEINTERFACE, EM_SETOLECALLBACK = WM_USER + 60, WM_USER + 70

ENM_CHANGE, ENM_UPDATE, ENM_SELCHANGE = 0x1, 0x2, 0x80000
EN_SETFOCUS, EN_KILLFOCUS, EN_CHANGE, EN_UPDATE, EN_MAXTEXT, EN_SELCHANGE = 0x100, 0x200, 0x300, 0x400, 0x501, 0x702
ES_MULTILINE, ES_READONLY, ES_WANTRETURN, ES_SAVESEL = 0x4, 0x800, 0x1000, 0x8000
SF_TEXT, SF_RTF, SF_RTFNOOBJS, SF_UNICODE, SFF_SELECTION = 0x1, 0x2, 0x3, 0x10, 0x8000
DLGC_WANTARROWS, DLGC_WANTTAB, DLGC_WANTMESSAGE, DLGC_HASSETSEL, DLGC_WANTCHARS = 0x1, 0x2, 0x4, 0x8, 0x80
VK_SHIFT, VK_CONTROL = 0x10, 0x11


# ----- embedded objects (IRichEditOle) ----------------------------------------------------------------------------

INTERFACES.setdefault("IRichEditOle", _IUNKNOWN + [
    ("GetClientSite", 2), ("GetObjectCount", 1), ("GetLinkCount", 1), ("GetObject", 4), ("InsertObject", 2),
    ("ConvertObject", 4), ("ActivateAs", 3), ("SetHostNames", 3), ("SetLinkAvailable", 3), ("SetDvaspect", 3),
    ("HandsOffStorage", 2), ("SaveCompleted", 3), ("InPlaceDeactivate", 1), ("ContextSensitiveHelp", 2),
    ("GetClipboardData", 4), ("ImportDataObject", 4),
])
INTERFACES.setdefault("IRichEditOleCallback", _IUNKNOWN + [
    ("GetNewStorage", 2), ("GetInPlaceContext", 4), ("ShowContainerUI", 2), ("QueryInsertObject", 4),
    ("DeleteObject", 2), ("QueryAcceptData", 6), ("ContextSensitiveHelp", 2), ("GetClipboardData", 4),
    ("GetDragDropEffect", 4), ("GetContextMenu", 5),
])
INTERFACES.setdefault("IOleClientSite", _IUNKNOWN + [
    ("SaveObject", 1), ("GetMoniker", 4), ("GetContainer", 2), ("ShowObject", 1), ("OnShowWindow", 2),
    ("RequestNewObjectLayout", 1),
])
INTERFACES.setdefault("IOleObject", _IUNKNOWN + [
    ("SetClientSite", 2), ("GetClientSite", 2), ("SetHostNames", 3), ("Close", 2), ("SetMoniker", 3),
    ("GetMoniker", 4), ("InitFromData", 4), ("GetClipboardData", 3), ("DoVerb", 7), ("EnumVerbs", 2), ("Update", 1),
    ("IsUpToDate", 1), ("GetUserClassID", 2), ("GetUserType", 3), ("SetExtent", 3), ("GetExtent", 3),
    ("Advise", 3), ("Unadvise", 2), ("EnumAdvise", 2), ("GetMiscStatus", 3), ("SetColorScheme", 2),
])

REOBJECT_SIZE = 56  # cbStruct, cp, clsid, poleobj, pstg, polesite, sizel, dvaspect, dwFlags, dwUser
REO_IOB_SELECTION, REO_IOB_USE_CP = -1, -2
REO_CP_SELECTION = -1
REO_GETOBJ_POLEOBJ, REO_GETOBJ_PSTG, REO_GETOBJ_POLESITE = 0x1, 0x2, 0x4
E_INVALIDARG, E_NOTIMPL, E_FAIL = 0x80070057, 0x80004001, 0x80004005
OBJECT_CHAR = b" "  # what an object reads as in the text [Wine's riched20 puts a space for it]


def _addref(emu, p: int) -> None:
    if p:
        call_method(emu, p, "IUnknown", "AddRef")


def _release(emu, p: int) -> None:
    if p:
        call_method(emu, p, "IUnknown", "Release")


def _objects(win) -> dict:
    """The control's objects by character position: each is its REOBJECT's fields."""
    return _state(win).setdefault("objects", {})


def _drop_object(emu, win, obj: dict) -> None:
    """An object leaves the text: the callback hears of it first (IRichEditOleCallback::DeleteObject), then the
    control lets go of the object, its storage and its site."""
    callback = _state(win).get("callback")
    if callback and obj["poleobj"]:
        call_method(emu, callback, "IRichEditOleCallback", "DeleteObject", obj["poleobj"])
    for key in ("poleobj", "pstg", "polesite"):
        _release(emu, obj[key])


def _splice_objects(emu, win, start: int, end: int, inserted: int) -> None:
    """Text from start to end is replaced by `inserted` characters: the objects in it go, the ones after move."""
    objects = _objects(win)
    moved = {}
    for cp in sorted(objects):
        obj = objects[cp]
        if start <= cp < end:
            _drop_object(emu, win, obj)
        elif cp >= end:
            obj["cp"] = cp - (end - start) + inserted
            moved[obj["cp"]] = obj
        else:
            moved[cp] = obj
    objects.clear()
    objects.update(moved)


class ClientSite(MapiObject):
    """The IOleClientSite IRichEditOle::GetClientSite gives: the control's site for a new object."""

    interface = "IOleClientSite"

    def __init__(self, emu, win):
        super().__init__(emu)
        self.win = win

    def SaveObject(self, emu):
        return S_OK

    def GetMoniker(self, emu, assign, which, p_out):
        if p_out:
            emu.put_u32(p_out, 0)
        return E_NOTIMPL

    def GetContainer(self, emu, p_out):
        if p_out:
            emu.put_u32(p_out, 0)
        return 0x80004002  # E_NOINTERFACE

    def ShowObject(self, emu):
        return S_OK

    def OnShowWindow(self, emu, show):
        return S_OK

    def RequestNewObjectLayout(self, emu):
        return E_NOTIMPL


class RichEditOle(MapiObject):
    """EM_GETOLEINTERFACE's object. Each object takes one character of the text; GetObject finds it by its index
    in text order, at the selection, or by its character position."""

    interface = "IRichEditOle"

    def __init__(self, emu, win):
        super().__init__(emu)
        self.win = win

    def GetClientSite(self, emu, p_out):
        if not p_out:
            return E_INVALIDARG
        emu.put_u32(p_out, ClientSite(emu, self.win).address)
        return S_OK

    def GetObjectCount(self, emu):
        return len(_objects(self.win))

    def GetLinkCount(self, emu):
        return 0

    def GetObject(self, emu, index, p_reobject, flags):
        if not p_reobject or emu.u32(p_reobject) < REOBJECT_SIZE:
            return E_INVALIDARG
        objects = _objects(self.win)
        index = struct.unpack("<i", struct.pack("<I", index & 0xFFFFFFFF))[0]
        if index == REO_IOB_USE_CP:
            obj = objects.get(struct.unpack("<i", emu.read(p_reobject + 4, 4))[0])
        elif index == REO_IOB_SELECTION:
            start, end = _state(self.win)["sel"]
            obj = objects.get(start) if end == start + 1 else None
        else:
            ordered = [objects[cp] for cp in sorted(objects)]
            obj = ordered[index] if 0 <= index < len(ordered) else None
        if obj is None:
            return E_INVALIDARG
        wanted = {"poleobj": REO_GETOBJ_POLEOBJ, "pstg": REO_GETOBJ_PSTG, "polesite": REO_GETOBJ_POLESITE}
        given = {}
        for key, bit in wanted.items():
            given[key] = obj[key] if flags & bit else 0
            _addref(emu, given[key])
        emu.write(p_reobject + 4, struct.pack("<i", obj["cp"]) + obj["clsid"]
                  + struct.pack("<IIIiiIII", given["poleobj"], given["pstg"], given["polesite"], *obj["sizel"],
                                obj["aspect"], obj["flags"], obj["user"]))
        return S_OK

    def InsertObject(self, emu, p_reobject):
        if not p_reobject or emu.u32(p_reobject) < REOBJECT_SIZE:
            return E_INVALIDARG
        raw = emu.read(p_reobject, REOBJECT_SIZE)
        cp = struct.unpack_from("<i", raw, 4)[0]
        poleobj, pstg, polesite, cx, cy, aspect, flags, user = struct.unpack_from("<IIIiiIII", raw, 24)
        win = self.win
        if cp != REO_CP_SELECTION:
            _select(emu, win, cp, cp)
        start = _state(win)["sel"][0]
        if not replace_selection(emu, win, OBJECT_CHAR):
            return E_FAIL
        for p in (poleobj, pstg, polesite):
            _addref(emu, p)
        _objects(win)[start] = {"cp": start, "clsid": raw[8:24], "poleobj": poleobj, "pstg": pstg,
                                "polesite": polesite, "sizel": (cx, cy), "aspect": aspect, "flags": flags,
                                "user": user}
        emu.events.append(("IRichEditOle::InsertObject", win.hwnd, start, raw[8:24].hex()))
        return S_OK

    def ConvertObject(self, emu, index, clsid, user_type):
        return E_NOTIMPL

    def ActivateAs(self, emu, clsid, as_clsid):
        return E_NOTIMPL

    def SetHostNames(self, emu, app, document):
        return S_OK

    def SetLinkAvailable(self, emu, index, available):
        return E_INVALIDARG

    def SetDvaspect(self, emu, index, aspect):
        ordered = [_objects(self.win)[cp] for cp in sorted(_objects(self.win))]
        if not 0 <= index < len(ordered):
            return E_INVALIDARG
        ordered[index]["aspect"] = aspect
        return S_OK

    def HandsOffStorage(self, emu, index):
        return S_OK

    def SaveCompleted(self, emu, index, p_storage):
        return S_OK

    def InPlaceDeactivate(self, emu):
        return S_OK

    def ContextSensitiveHelp(self, emu, enter):
        return S_OK

    def GetClipboardData(self, emu, p_range, operation, p_out):
        if p_out:
            emu.put_u32(p_out, 0)
        return E_NOTIMPL

    def ImportDataObject(self, emu, p_data, format, hmeta):
        return E_NOTIMPL


def _register(emu, names=RICHEDIT_CLASSES) -> None:
    from . import user32

    classes = user32._state(emu)["classes"]
    for name in names:
        if name not in classes or classes[name].python_proc is not richedit_proc:
            classes[name] = user32.WindowClass(name, 0, 64, python_proc=richedit_proc)


FAKE_MODULES["RICHED20.DLL"] = {}
FAKE_MODULE_LOADERS["RICHED20.DLL"] = _register
# Rich Edit 1.0 (RICHED32.DLL, class "RICHEDIT"), which MAPI's address book uses for its name box: the same stand-in.
FAKE_MODULES["RICHED32.DLL"] = {}
FAKE_MODULE_LOADERS["RICHED32.DLL"] = lambda emu: _register(emu, ("RICHEDIT",))


def _state(win) -> dict:
    st = win.__dict__.get("richedit")
    if st is None:
        st = win.__dict__["richedit"] = {"sel": (0, 0), "anchor": 0, "limit": 32767, "mask": 0, "modified": False,
                                         "dialog": False, "charformat": b"", "paraformat": b"", "options": 0,
                                         "background": 0, "font": 0}
    return st


def _command(emu, win, code: int) -> None:
    from . import user32

    if win.parent in user32.windows(emu):
        user32.send(emu, win.parent, 0x0111, (code << 16) | (win.menu & 0xFFFF), win.hwnd)


def _changed(emu, win) -> None:
    st = _state(win)
    st["modified"] = True
    if st["mask"] & ENM_UPDATE:
        _command(emu, win, EN_UPDATE)
    if st["mask"] & ENM_CHANGE:
        _command(emu, win, EN_CHANGE)


def _select(emu, win, start: int, end: int, anchor=None) -> None:
    """Set the selection (start ≤ end, within the text); the parent hears of a change when it asked."""
    from . import user32

    st = _state(win)
    n = len(win.text)
    start, end = max(0, min(start, n)), max(0, min(end, n))
    if start > end:
        start, end = end, start
    old = st["sel"]
    st["sel"] = (start, end)
    st["anchor"] = start if anchor is None else anchor
    if (start, end) != old and st["mask"] & ENM_SELCHANGE and win.parent in user32.windows(emu):
        p = emu.alloc(24)
        kind = 0 if start == end else (2 if end - start == 1 else 4)  # SEL_EMPTY, SEL_TEXT or SEL_MULTICHAR
        emu.write(p, struct.pack("<IIiiiH", win.hwnd, win.menu & 0xFFFF, EN_SELCHANGE, start, end, kind))
        user32.send(emu, win.parent, 0x004E, win.menu & 0xFFFF, p)


def replace_selection(emu, win, text: bytes, typed: bool = False) -> bool:
    """Put text in place of the selection, as far as the limit allows; the caret goes after it."""
    st = _state(win)
    start, end = st["sel"]
    room = st["limit"] - (len(win.text) - (end - start))
    if len(text) > room:
        text = text[:max(room, 0)]
        _command(emu, win, EN_MAXTEXT)
        if not text and typed:
            return False
    _splice_objects(emu, win, start, end, len(text))
    win.text = win.text[:start] + text + win.text[end:]
    _select(emu, win, start + len(text), start + len(text))
    _changed(emu, win)
    return True


def _key(emu, win, vk: int) -> int:
    from . import user32

    st = _state(win)
    down = emu.state.get("keys_down", set())
    shift = VK_SHIFT in down
    start, end = st["sel"]
    caret = end if st["anchor"] == start else start
    n = len(win.text)
    if vk == 0x09:  # VK_TAB: in a dialog, the next control
        if st["dialog"] and win.parent in user32.windows(emu):
            user32.send(emu, win.parent, 0x0028, int(shift), 0)  # WM_NEXTDLGCTL
        return 0
    if vk == 0x2E:  # VK_DELETE
        if win.style & ES_READONLY:
            return 0
        if start == end:
            if start >= n:
                return 0
            _select(emu, win, start, start + 1)
        replace_selection(emu, win, b"")
        return 0
    moves = {0x25: caret - 1, 0x27: caret + 1, 0x24: 0, 0x23: n}  # Left, Right, Home, End
    if vk in moves:
        to = max(0, min(n, moves[vk]))
        if shift:
            anchor = st["anchor"]
            _select(emu, win, min(anchor, to), max(anchor, to), anchor)
        elif start != end and vk in (0x25, 0x27):  # an arrow ends a selection at its side
            side = start if vk == 0x25 else end
            _select(emu, win, side, side)
        else:
            _select(emu, win, to, to)
        return 0
    return 0


def _char(emu, win, ch: int) -> int:
    st = _state(win)
    ch &= 0xFF
    if win.style & ES_READONLY:
        return 0
    if ch == 0x08:  # Backspace
        start, end = st["sel"]
        if start == end:
            if start == 0:
                return 0
            _select(emu, win, start - 1, start)
        replace_selection(emu, win, b"")
        return 0
    if ch == 0x0D and win.style & ES_MULTILINE and (win.style & ES_WANTRETURN or not st["dialog"]):
        replace_selection(emu, win, b"\r", typed=True)
        return 0
    if ch == 0x09 and win.style & ES_MULTILINE and not st["dialog"]:
        replace_selection(emu, win, b"\t", typed=True)
        return 0
    if ch >= 0x20:
        replace_selection(emu, win, bytes([ch]), typed=True)
    return 0


def _stream(emu, win, flags: int, p_stream: int, out: bool) -> int:
    """EM_STREAMIN and EM_STREAMOUT, as plain text or RTF: the program's callback is called with the cookie until it
    gives (or takes) no more. RTF out is what the real RICHED20.DLL writes for the control's text, in the
    CHARFORMAT the program last set (rtf.from_text); RTF in is read for its text (rtf.to_text)."""
    cookie, _, callback = struct.unpack("<III", emu.read(p_stream, 12))
    is_rtf = flags & 0x3 in (SF_RTF, SF_RTFNOOBJS)
    if not flags & 0x3 or flags & SF_UNICODE:
        emu.events.append(("RichEdit", "stream format", hex(flags)))  # SF_TEXTIZED and SF_UNICODE aren't modelled
    st = _state(win)
    buf, got = emu.alloc(4096), emu.alloc(4)
    if out:
        start, end = st["sel"] if flags & SFF_SELECTION else (0, len(win.text))
        if is_rtf:
            from .codepages import ansi

            data = rtf.from_text(bytes(win.text[start:end]), bytes(st["charformat"]) or None, ansi(emu))
        else:
            data = win.text[start:end].replace(b"\r", b"\r\n")
        done = 0
        while done < len(data):
            piece = data[done:done + 4096]
            emu.write(buf, piece)
            emu.put_u32(got, 0)
            error = emu.call(callback, cookie, buf, len(piece), got)
            if error:
                emu.write(p_stream + 4, struct.pack("<I", error))
                break
            done += emu.u32(got) or len(piece)
        return done
    data = b""
    while True:
        emu.put_u32(got, 0)
        error = emu.call(callback, cookie, buf, 4096, got)
        if error:
            emu.write(p_stream + 4, struct.pack("<I", error))
            break
        n = emu.u32(got)
        if not n:
            break
        data += emu.read(buf, n)
    if is_rtf and data.lstrip().startswith(b"{\\rtf"):
        data = rtf.to_text(data)
        if data.endswith(b"\r"):  # the last paragraph's mark is the control's own
            data = data[:-1]
    data = data.replace(b"\r\n", b"\r")
    if flags & SFF_SELECTION:
        replace_selection(emu, win, data)
    else:
        _splice_objects(emu, win, 0, len(win.text), 0)
        win.text = data[:st["limit"]]
        _select(emu, win, 0, 0)
        _changed(emu, win)
    return len(data)


def richedit_proc(emu, win, msg, wparam, lparam):
    from . import user32

    st = _state(win)
    text = win.text
    n = len(text)
    if msg == 0x0081:  # WM_NCCREATE
        return 1
    if msg == 0x000C:  # WM_SETTEXT: the caret goes to the start
        _splice_objects(emu, win, 0, n, 0)
        win.text = (emu.cstr(lparam) if lparam else b"").replace(b"\r\n", b"\r")[:st["limit"]]
        _select(emu, win, 0, 0)
        st["modified"] = False
        if not win.style & ES_MULTILINE:
            _changed(emu, win)
            st["modified"] = False
        return 1
    if msg == 0x000D:  # WM_GETTEXT
        out = text.replace(b"\r", b"\r\n")[: max(wparam, 1) - 1]
        if wparam:
            emu.write(lparam, out + b"\0")
        return len(out)
    if msg == 0x000E:  # WM_GETTEXTLENGTH
        return len(text.replace(b"\r", b"\r\n"))
    if msg == EM_GETTEXTLENGTHEX:
        flags = emu.u32(wparam) if wparam else 0
        return len(text.replace(b"\r", b"\r\n")) if flags & 0x1 else n  # GTL_USECRLF
    if msg == 0x0087:  # WM_GETDLGCODE
        if lparam:
            st["dialog"] = True
        code = DLGC_WANTCHARS | DLGC_WANTTAB | DLGC_WANTARROWS
        if win.style & ES_MULTILINE:
            code |= DLGC_WANTMESSAGE
        if not win.style & ES_SAVESEL:
            code |= DLGC_HASSETSEL
        return code
    if msg == 0x0007:  # WM_SETFOCUS
        _command(emu, win, EN_SETFOCUS)
        return 0
    if msg == 0x0008:  # WM_KILLFOCUS
        _command(emu, win, EN_KILLFOCUS)
        return 0
    if msg == 0x0100:  # WM_KEYDOWN
        return _key(emu, win, wparam)
    if msg == 0x0102:  # WM_CHAR
        return _char(emu, win, wparam)
    if msg == EM_SETSEL:
        a, b = struct.unpack("<ii", struct.pack("<II", wparam & 0xFFFFFFFF, lparam & 0xFFFFFFFF))
        if a == -1:  # no selection: the caret stays at the selection's end
            _select(emu, win, st["sel"][1], st["sel"][1])
        elif a == 0 and b == -1:
            _select(emu, win, 0, n)
        else:
            _select(emu, win, a, n if b == -1 else b, a)
        return st["sel"][1]
    if msg == EM_GETSEL:
        start, end = st["sel"]
        if wparam:
            emu.put_u32(wparam, start)
        if lparam:
            emu.put_u32(lparam, end)
        return -1 if max(start, end) > 0xFFFF else (end << 16) | start
    if msg == EM_EXSETSEL:
        a, b = struct.unpack("<ii", emu.read(lparam, 8))
        if a == 0 and b == -1:
            _select(emu, win, 0, n)
        elif a == -1:
            _select(emu, win, st["sel"][1], st["sel"][1])
        else:
            _select(emu, win, a, n if b == -1 else b, a)
        return st["sel"][1]
    if msg == EM_EXGETSEL:
        emu.write(lparam, struct.pack("<ii", *st["sel"]))
        return 0
    if msg == EM_REPLACESEL:
        replace_selection(emu, win, (emu.cstr(lparam) if lparam else b"").replace(b"\r\n", b"\r"))
        return 0
    if msg == EM_GETSELTEXT:
        start, end = st["sel"]
        emu.write(lparam, text[start:end] + b"\0")
        return end - start
    if msg == EM_GETTEXTRANGE:
        a, b, p = struct.unpack("<iiI", emu.read(lparam, 12))
        b = n if b == -1 else min(b, n)
        piece = text[max(a, 0):b] if a < b else b""
        emu.write(p, piece + b"\0")
        return len(piece)
    if msg == EM_LIMITTEXT or msg == EM_EXLIMITTEXT:
        limit = lparam if msg == EM_EXLIMITTEXT else wparam
        st["limit"] = limit if limit else (65536 if msg == EM_EXLIMITTEXT else 0x7FFFFFFE)
        return 0
    if msg == EM_GETLIMITTEXT:
        return st["limit"]
    if msg == EM_SETEVENTMASK:
        old, st["mask"] = st["mask"], lparam
        return old
    if msg == EM_GETEVENTMASK:
        return st["mask"]
    if msg == EM_GETMODIFY:
        return int(st["modified"])
    if msg == EM_SETMODIFY:
        st["modified"] = bool(wparam)
        return 0
    if msg == EM_SETREADONLY:
        win.style = (win.style | ES_READONLY) if wparam else (win.style & ~ES_READONLY)
        return 1
    if msg == EM_GETLINECOUNT:
        return text.count(b"\r") + 1
    if msg in (EM_CANUNDO, EM_UNDO):
        return 0  # no undo is kept
    if msg == EM_EMPTYUNDOBUFFER:
        return 0
    if msg == EM_GETOLEINTERFACE:  # one object per control, AddRef'd for the caller
        ole = st.get("ole")
        if ole is None:
            ole = st["ole"] = RichEditOle(emu, win)
        else:
            ole.refs += 1
        if lparam:
            emu.put_u32(lparam, ole.address)
        return 1
    if msg == EM_SETOLECALLBACK:
        _addref(emu, lparam)
        _release(emu, st.get("callback", 0))
        st["callback"] = lparam
        return 1
    if msg == 0x0002:  # WM_DESTROY: the objects and the callback are let go
        _splice_objects(emu, win, 0, n, 0)
        _release(emu, st.pop("callback", 0))
        return 0
    if msg == EM_SETBKGNDCOLOR:
        old, st["background"] = st["background"], lparam
        return old
    if msg in (EM_SETCHARFORMAT, EM_SETPARAFORMAT):
        key = "charformat" if msg == EM_SETCHARFORMAT else "paraformat"
        size = emu.u32(lparam) if lparam else 0
        st[key] = emu.read(lparam, size) if 0 < size <= 0x200 else st[key]
        return 1
    if msg in (EM_GETCHARFORMAT, EM_GETPARAFORMAT):
        kept = st["charformat" if msg == EM_GETCHARFORMAT else "paraformat"]
        size = emu.u32(lparam)
        if kept and size >= 8:
            emu.write(lparam + 4, kept[4:size])
        return struct.unpack_from("<I", kept, 4)[0] if len(kept) >= 8 else 0
    if msg == EM_SETOPTIONS:
        ops = {1: lambda o: lparam, 2: lambda o: o | lparam, 3: lambda o: o & ~lparam, 4: lambda o: o ^ lparam}
        st["options"] = ops.get(wparam, lambda o: o)(st["options"])
        return st["options"]
    if msg == EM_GETOPTIONS:
        return st["options"]
    if msg == EM_SETTARGETDEVICE:
        return 1
    if msg in (EM_STREAMIN, EM_STREAMOUT):
        return _stream(emu, win, wparam, lparam, msg == EM_STREAMOUT)
    if msg == 0x0303:  # WM_CLEAR
        replace_selection(emu, win, b"")
        return 0
    if msg == 0x0030:  # WM_SETFONT
        st["font"] = wparam
        return 0
    if msg == 0x0031:  # WM_GETFONT
        return st["font"]
    return user32.default_proc(emu, win.hwnd, msg, wparam, lparam)
