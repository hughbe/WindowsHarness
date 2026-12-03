"""Property sheets and wizards (COMCTL32's PropertySheetA), driven by a script instead of a user.

A program shows a wizard with PropertySheetA: a frame window with Back, Next, Finish and Cancel, and one
dialog per page. Windows creates each page from its template when it is first shown, sends it WM_NOTIFY
messages (PSN_SETACTIVE when it is shown, PSN_WIZNEXT/PSN_WIZBACK/PSN_WIZFINISH when a button is pressed),
and the page answers through DWL_MSGRESULT. Pages talk to the frame with PSM_ messages, for example
PSM_SETWIZBUTTONS to say which buttons are enabled.

There is no message loop here, so PropertySheetA runs `emu.state["property_sheet_script"]` (a callable
taking the Sheet) while the wizard is open; the script works the current page's controls and presses
buttons with Sheet.press. When the script returns, or a press finishes or cancels the wizard,
PropertySheetA returns: 1 for Finish, 0 for Cancel. With no script, the wizard is cancelled.

A modeless sheet (PSH_MODELESS, which MFC's CPropertySheet::DoModal uses before running its own modal loop)
also runs the script at once, then returns the frame window. Once the sheet has closed, a WM_NULL is queued
so that the program's loop wakes, asks for the current page (PSM_GETCURRENTPAGEHWND gives 0) and stops.
"""

from __future__ import annotations

import struct
from typing import Callable, List, Optional

from .emu import EmuError
from .winapi import HANDLERS, api

PSH_PROPSHEETPAGE, PSH_WIZARD, PSH_USECALLBACK, PSH_MODELESS = 0x8, 0x20, 0x100, 0x400
PSP_DLGINDIRECT, PSP_USECALLBACK = 0x1, 0x80
PSPCB_RELEASE, PSPCB_CREATE = 1, 2
PSCB_INITIALIZED, PSCB_PRECREATE = 1, 2
PSN_SETACTIVE, PSN_KILLACTIVE, PSN_APPLY, PSN_RESET = -200, -201, -202, -203
PSN_WIZBACK, PSN_WIZNEXT, PSN_WIZFINISH, PSN_QUERYCANCEL = -206, -205, -208, -209
PSM_SETCURSEL, PSM_CHANGED, PSM_PRESSBUTTON, PSM_SETWIZBUTTONS, PSM_GETCURRENTPAGEHWND = 0x465, 0x468, 0x471, 0x470, 0x476
PSM_SETFINISHTEXTA, PSM_SETTITLEA, PSM_CANCELTOCLOSE, PSM_QUERYSIBLINGS, PSM_UNCHANGED = 0x473, 0x46F, 0x46B, 0x46C, 0x46D
PSWIZB_BACK, PSWIZB_NEXT, PSWIZB_FINISH, PSWIZB_DISABLEDFINISH = 0x1, 0x2, 0x4, 0x8
WM_NOTIFY, WM_COMMAND, WM_NULL, WM_INITDIALOG = 0x004E, 0x0111, 0x0000, 0x0110
IDC_BACK, IDC_NEXT, IDC_FINISH = 0x3023, 0x3024, 0x3025
BUTTONS = {"back": IDC_BACK, "next": IDC_NEXT, "finish": IDC_FINISH, "cancel": 2}


class Sheet:
    """An open property sheet: its frame window, its pages and the current page."""

    def __init__(self, emu, frame: int, instance: int, pages: List[int]):
        self.emu, self.hwnd, self.instance = emu, frame, instance
        self.pages = pages  # PROPSHEETPAGE pointers, in order
        self.page_windows: dict = {}
        self.current = -1
        self.buttons = 0  # the PSWIZB_ flags the current page set
        self.finish_text = None
        self.result: Optional[int] = None
        self.history: List[int] = []  # pages shown, in order
        self.callback = 0  # PSH_USECALLBACK's callback
        self.start = 0

    # ----- pages ----------------------------------------------------------------------------------
    def page_window(self, index: Optional[int] = None) -> int:
        return self.page_windows.get(self.current if index is None else index, 0)

    def template_id(self, index: Optional[int] = None) -> int:
        """The resource ID of a page's dialog template, or 0 if the page gives the template itself."""
        psp = self.pages[self.current if index is None else index]
        flags = self.emu.u32(psp + 4)
        return 0 if flags & PSP_DLGINDIRECT else self.emu.u32(psp + 12)

    def _create(self, index: int) -> int:
        from . import user32
        from .winapi import find_resource

        emu = self.emu
        psp = self.pages[index]
        _, flags, inst, template = struct.unpack("<IIII", emu.read(psp, 16))
        proc = emu.u32(psp + 24)
        if not flags & PSP_DLGINDIRECT:
            found = find_resource(emu, 5, template)  # RT_DIALOG
            if not found:
                raise EmuError("propsheet", f"page template 0x{template:X} not found", 0)
            template = found[0]
        if flags & PSP_USECALLBACK and emu.u32(psp + 32):
            emu.call(emu.u32(psp + 32), 0, PSPCB_CREATE, psp)  # as Windows does just before creating the page
        hwnd = user32.CreateDialogIndirectParamA(emu, inst or self.instance, template, self.hwnd, proc, psp)
        self.page_windows[index] = hwnd
        return hwnd

    def notify(self, code: int, index: Optional[int] = None) -> int:
        """Send a page a PSN_ notification and return its answer (DWL_MSGRESULT, else what it returned)."""
        from . import user32

        emu = self.emu
        hwnd = self.page_window(index)
        nmhdr = emu.alloc(12)
        emu.write(nmhdr, struct.pack("<IIi", self.hwnd, 0, code))
        win = user32.windows(emu).get(hwnd)
        if win is not None:
            struct.pack_into("<I", win.extra, 0, 0)
        returned = user32.send(emu, hwnd, WM_NOTIFY, 0, nmhdr)
        answer = struct.unpack_from("<i", win.extra, 0)[0] if win is not None else 0
        return answer if answer else _signed(returned)

    def show(self, index: int) -> None:
        from . import user32

        if self.current >= 0 and self.current != index:
            user32.ShowWindow(self.emu, self.page_window(), 0)
        if index not in self.page_windows:
            self._create(index)
        self.current = index
        self.history.append(index)
        user32.ShowWindow(self.emu, self.page_window(), 5)
        self.notify(PSN_SETACTIVE)

    # ----- buttons --------------------------------------------------------------------------------
    def press(self, button: str) -> None:
        """Press "next", "back", "finish" or "cancel" as a user would: the button tells the frame it was clicked
        (WM_COMMAND, BN_CLICKED), so a program that subclassed the frame sees the click first."""
        from . import user32

        if self.result is not None:
            raise EmuError("propsheet", "the wizard has already closed", 0)
        ident = BUTTONS[button]
        ws = user32.windows(self.emu)
        child = next((c for c in ws[self.hwnd].children if ws[c].menu == ident), 0)
        user32.send(self.emu, self.hwnd, WM_COMMAND, ident, child)  # BN_CLICKED is 0

    def _pressed(self, button: str) -> None:
        if self.result is not None:
            return
        if button in ("next", "back"):
            answer = self.notify(PSN_WIZNEXT if button == "next" else PSN_WIZBACK)
            if answer == -1:
                return  # the page refused
            if answer:
                target = next((i for i in range(len(self.pages)) if self.template_id(i) == answer), None)
            else:
                target = self.current + (1 if button == "next" else -1)
            if target is None or not 0 <= target < len(self.pages):
                return
            if self.notify(PSN_KILLACTIVE):
                return
            self.show(target)
        elif button == "finish":
            if self.notify(PSN_WIZFINISH):
                return
            self.result = 1
        elif button == "cancel":
            if self.notify(PSN_QUERYCANCEL):
                return
            for index in list(self.page_windows):
                self.notify(PSN_RESET, index)
            self.result = 0
        else:
            raise ValueError(button)


def _signed(v: int) -> int:
    return v - (1 << 32) if v & 0x80000000 else v


def _frame_proc(emu, win, msg, wparam, lparam):
    """The wizard frame: the PSM_ messages its pages send."""
    sheet: Sheet = win.sheet
    if msg == WM_INITDIALOG:
        # COMCTL32's own start-up, which a program that subclassed the frame (MFC's OnInitDialog) runs first:
        # the PSCB_INITIALIZED callback, then the start page.
        if sheet.callback:
            emu.call(sheet.callback, win.hwnd, PSCB_INITIALIZED, 0)
        sheet.show(sheet.start)
        return 1
    if msg == WM_COMMAND and wparam >> 16 == 0:
        button = next((name for name, ident in BUTTONS.items() if ident == wparam & 0xFFFF), None)
        if button is not None:
            sheet._pressed(button)
        return 0
    if msg == PSM_SETWIZBUTTONS:
        sheet.buttons = lparam
        return 0
    if msg == PSM_GETCURRENTPAGEHWND:
        return 0 if sheet.result is not None else sheet.page_window()  # 0 once the sheet has closed
    if msg == PSM_PRESSBUTTON:
        if sheet.result is None:
            sheet.press({0: "back", 1: "next", 2: "finish", 5: "cancel"}.get(wparam, "cancel"))
        return 0
    if msg == PSM_SETCURSEL:
        if lparam and lparam in sheet.pages:
            sheet.show(sheet.pages.index(lparam))
        elif wparam < len(sheet.pages):
            sheet.show(wparam)
        return 1
    if msg == PSM_SETFINISHTEXTA:
        sheet.finish_text = emu.cstr(lparam).decode("cp1252") if lparam else ""
        return 0
    if msg in (PSM_CHANGED, PSM_UNCHANGED, PSM_CANCELTOCLOSE, PSM_SETTITLEA, PSM_QUERYSIBLINGS):
        return 0
    return 0


@api("PropertySheetA", 1)
def PropertySheetA(emu, p_header):
    from . import user32
    from .user32 import Window, WindowClass, WS_CHILD

    size, flags, parent, instance, _, caption, count, start, p_pages, callback = struct.unpack("<10I", emu.read(p_header, 40))
    if not flags & PSH_PROPSHEETPAGE:
        pages = [emu.u32(p_pages + 4 * i) for i in range(count)]  # HPROPSHEETPAGE: CreatePropertySheetPageA's copies
    else:
        pages, p = [], p_pages
        for _ in range(count):
            pages.append(p)
            p += emu.u32(p)  # each PROPSHEETPAGE gives its own size
    st = user32._state(emu)
    hwnd = st["next_hwnd"]
    st["next_hwnd"] += 4
    title = emu.cstr(caption) if caption and caption >= 0x10000 else b""
    frame = Window(hwnd, WindowClass("#PROPSHEET", 0, 64, python_proc=_frame_proc), 0, parent, 0x10000000, 0,
                   [0, 0, 300, 200], title, 0, bytearray(64))
    st["windows"][hwnd] = frame
    sheet = Sheet(emu, hwnd, instance, pages)
    frame.sheet = sheet
    # As Windows does for any window: the WH_CBT hooks hear of it first (MFC attaches its CPropertySheet here).
    cs = emu.alloc(48)
    emu.write(cs, struct.pack("<12I", 0, instance, 0, parent, 200, 300, 0, 0, frame.style, caption, 0, 0))
    user32.call_cbt_hooks(emu, hwnd, cs)
    for ident, text in ((IDC_BACK, b"< &Back"), (IDC_NEXT, b"&Next >"), (IDC_FINISH, b"Finish"), (2, b"Cancel")):
        child = st["next_hwnd"]
        st["next_hwnd"] += 4
        from . import dialogs

        st["windows"][child] = Window(child, WindowClass("BUTTON", 0, 64, python_proc=dialogs.control_proc), 0, hwnd,
                                      WS_CHILD, 0, [0, 0, 50, 14], text, ident, bytearray(64))
        frame.children.append(child)
    emu.events.append(("PropertySheetA", hwnd, count, bool(flags & PSH_WIZARD)))
    sheet.callback = callback if flags & PSH_USECALLBACK else 0
    sheet.start = start if start < count else 0
    sheets(emu).append(sheet)
    user32.send(emu, hwnd, WM_INITDIALOG, 0, 0)  # through the frame's window procedure, which MFC subclassed
    script: Optional[Callable] = emu.state.pop("property_sheet_script", None)
    if script is not None and sheet.result is None:
        script(sheet)
    if sheet.result is None:
        sheet.press("cancel")
    if sheet.result is None:
        sheet.result = 0  # the page refused even Cancel: close it anyway
    if flags & PSH_MODELESS:
        user32.PostMessageA(emu, hwnd, WM_NULL, 0, 0)
        return hwnd
    return sheet.result


def sheets(emu) -> list:
    """Every property sheet shown, in order."""
    return emu.__dict__.setdefault("_property_sheets", [])


assert "PropertySheetA" in HANDLERS


@api("COMCTL32#8", 5)
def CreateMappedBitmap(emu, instance, bitmap_id, flags, color_map, count):
    """A bitmap resource with its colours mapped: a plain bitmap here (the pixels don't matter)."""
    return HANDLERS["CreateCompatibleBitmap"][0](emu, 0, 64, 16)


# ----- COMCTL32's own resources ---------------------------------------------------------------------------
# MFC (AfxGetPropSheetFont) gives its property pages the font of COMCTL32's own sheet templates: it finds
# COMCTL32.DLL with GetModuleHandleA and reads the font of dialog 1006 (IDD_PROPSHEET) or 1020 (IDD_WIZARD).
# Without them it uses a size it never set. Windows 95's COMCTL32 uses 8-point MS Sans Serif for both.

COMCTL32_MODULE = 0x7FE00000  # a module handle; nothing is read from it
COMCTL32_DIALOGS = {1006: "PROPSHEET", 1020: "WIZARD"}


def _comctl32_dialog(emu, ident: int) -> int:
    cache = emu.state.setdefault("comctl32_dialogs", {})  # kept with the heap, which snapshots restore together
    if ident not in cache:
        face = "MS Sans Serif".encode("utf-16-le") + b"\0\0"
        data = struct.pack("<IIHhhhh", 0x80C800C0 | 0x40, 0, 0, 0, 0, 212, 188)  # DS_SETFONT
        data += b"\0\0" + b"\0\0" + b"\0\0" + struct.pack("<H", 8) + face  # no menu, class or title
        cache[ident] = (emu.alloc_bytes(data), len(data))
    return cache[ident][0]


_get_module_handle = HANDLERS["GetModuleHandleA"][0]
_find_resource = HANDLERS["FindResourceA"][0]
_sizeof_resource = HANDLERS["SizeofResource"][0]


@api("GetModuleHandleA", 1)
def GetModuleHandleA(emu, name):
    if name and emu.cstr(name).decode("cp1252", "replace").upper().split(".")[0] == "COMCTL32":
        return COMCTL32_MODULE
    return _get_module_handle(emu, name)


@api("FindResourceA", 3)
def FindResourceA(emu, module, name, kind):
    if module == COMCTL32_MODULE:
        return _comctl32_dialog(emu, name) if kind == 5 and name in COMCTL32_DIALOGS else 0
    return _find_resource(emu, module, name, kind)


@api("SizeofResource", 2)
def SizeofResource(emu, module, res):
    if module == COMCTL32_MODULE:
        return next((size for address, size in emu.state.get("comctl32_dialogs", {}).values() if address == res), 0)
    return _sizeof_resource(emu, module, res)
