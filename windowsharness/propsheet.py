"""Property sheets and wizards (COMCTL32's PropertySheetA), driven by a script instead of a user.

A program shows a wizard with PropertySheetA: a frame window with Back, Next, Finish and Cancel, and one
dialog per page. A sheet that isn't a wizard has a tab for each page (a SysTabControl32 named by the pages'
titles) and OK, Cancel and Apply; Ctrl+Tab and Ctrl+Shift+Tab move between its pages, and OK and Apply send each
page that was made PSN_APPLY. Windows creates each page from its template when it is first shown, sends it WM_NOTIFY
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

PSH_PROPSHEETPAGE, PSH_WIZARD, PSH_USECALLBACK, PSH_HASHELP, PSH_MODELESS = 0x8, 0x20, 0x100, 0x200, 0x400
PSP_DLGINDIRECT, PSP_HASHELP, PSP_USECALLBACK = 0x1, 0x20, 0x80
PSPCB_RELEASE, PSPCB_CREATE = 1, 2
PSCB_INITIALIZED, PSCB_PRECREATE = 1, 2
PSN_SETACTIVE, PSN_KILLACTIVE, PSN_APPLY, PSN_RESET, PSN_HELP = -200, -201, -202, -203, -205
PSN_WIZBACK, PSN_WIZNEXT, PSN_WIZFINISH, PSN_QUERYCANCEL = -206, -207, -208, -209
PSM_SETCURSEL, PSM_CHANGED, PSM_PRESSBUTTON, PSM_SETWIZBUTTONS, PSM_GETCURRENTPAGEHWND = 0x465, 0x468, 0x471, 0x470, 0x476
PSM_GETTABCONTROL = 0x474
TCM_GETITEMCOUNT, TCM_GETCURSEL, TCM_SETCURSEL = 0x1304, 0x130B, 0x130C
PSM_SETFINISHTEXTA, PSM_SETTITLEA, PSM_CANCELTOCLOSE, PSM_QUERYSIBLINGS, PSM_UNCHANGED = 0x473, 0x46F, 0x46B, 0x46C, 0x46D
PSWIZB_BACK, PSWIZB_NEXT, PSWIZB_FINISH, PSWIZB_DISABLEDFINISH = 0x1, 0x2, 0x4, 0x8
WM_NOTIFY, WM_COMMAND, WM_NULL, WM_INITDIALOG = 0x004E, 0x0111, 0x0000, 0x0110
IDC_BACK, IDC_NEXT, IDC_FINISH = 0x3023, 0x3024, 0x3025
IDC_TABCONTROL, IDC_APPLY, IDHELP = 0x3020, 0x3021, 9
BUTTONS = {"back": IDC_BACK, "next": IDC_NEXT, "finish": IDC_FINISH, "cancel": 2, "ok": 1, "apply": IDC_APPLY,
           "help": IDHELP}
PSP_USETITLE = 0x8
PSNRET_NOERROR = 0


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
        self.live = False  # a real window the user works, rather than a script
        self.page_origin = (0, 0)
        self.wizard = True
        self.applied = False  # Apply was pressed: the sheet returns 1 even if it is then cancelled
        self.has_help = False  # PSH_HASHELP: the Help button is shown, enabled on pages with PSP_HASHELP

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
            name = template if template < 0x10000 else emu.cstr(template).decode("cp1252")
            found = find_resource(emu, 5, name, inst or self.instance)  # RT_DIALOG, in the page's own module
            if not found:
                raise EmuError("propsheet", f"page template 0x{template:X} not found", 0)
            template = found[0]
        if flags & PSP_USECALLBACK and emu.u32(psp + 32):
            emu.call(emu.u32(psp + 32), 0, PSPCB_CREATE, psp)  # as Windows does just before creating the page
        # COMCTL32 makes the page a hidden child of the frame that holds controls: WS_CHILD, WS_TABSTOP and
        # DS_CONTROL, without a caption, frame or popup style, with WS_EX_CONTROLPARENT; it goes in the page area.
        from . import dialogs

        tmpl = dialogs.template_at(emu, template)
        tmpl.style = (tmpl.style | 0x40000000 | 0x00010000 | 0x400) & ~(0x80 | 0x00C00000 | 0x00080000 | 0x80000000
                                                                       | 0x08000000 | 0x10000000 | 0x00040000)
        tmpl.exstyle = getattr(tmpl, "exstyle", 0) | 0x10000
        tmpl.rect = (0, 0) + tuple(tmpl.rect[2:])
        hwnd = user32._create_dialog(emu, inst or self.instance, tmpl, self.hwnd, proc, psp)
        win = user32.windows(emu).get(hwnd)
        if win is not None:
            win.rect[0:2] = list(self.page_origin)
        emu.events.append(("CreateDialogIndirectParamA", hwnd, tmpl.title))
        self.page_windows[index] = hwnd
        return hwnd

    def title(self, index: int) -> bytes:
        """A page's tab text: its PSP_USETITLE title (text, or a string resource of the page's module), else its
        template's caption."""
        from . import dialogs
        from .winapi import find_resource

        emu = self.emu
        psp = self.pages[index]
        flags, inst, template, title = emu.u32(psp + 4), emu.u32(psp + 8), emu.u32(psp + 12), emu.u32(psp + 20)
        if flags & PSP_USETITLE and title:
            if title >= 0x10000:
                return emu.cstr(title)
            from .winapi import HANDLERS as handlers

            buf = emu.alloc(256)
            n = handlers["LoadStringA"][0](emu, inst or self.instance, title, buf, 256)
            return emu.read(buf, n) if n else b""
        if not flags & PSP_DLGINDIRECT:
            found = find_resource(emu, 5, template if template < 0x10000 else emu.cstr(template).decode("cp1252"),
                                  inst or self.instance)
            if not found:
                return b""
            template = found[0]
        return dialogs.template_at(emu, template).title or b""

    def select(self, index: int) -> bool:
        """Change to another tab, as a click on it does: the page shown is asked first (PSN_KILLACTIVE) and may
        refuse."""
        if self.result is not None or index == self.current or not 0 <= index < len(self.pages):
            return False
        if self.current >= 0 and self.notify(PSN_KILLACTIVE):
            return False
        self.show(index)
        return True

    def _apply(self) -> bool:
        """OK and Apply: the page shown is asked to leave (PSN_KILLACTIVE), then every page made hears PSN_APPLY,
        in order. A page that answers PSNRET_INVALID or PSNRET_INVALID_NOCHANGEPAGE stops it (and with the latter
        becomes the page shown)."""
        if self.current >= 0 and self.notify(PSN_KILLACTIVE):
            return False
        for index in sorted(self.page_windows):
            answer = self.notify(PSN_APPLY, index)
            if answer in (1, 2):
                if answer == 2 and index != self.current:
                    self.show(index)
                return False
        self.applied = True
        return True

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

    def show(self, index: int, direction: int = 1) -> None:
        """Make page `index` the one shown. The page is told first (PSN_SETACTIVE), hidden, and may answer -1 to have
        the page after it shown instead (or before it, for `direction` -1), or another page's resource ID, which is
        then asked in turn (Microsoft's PSN_SETACTIVE; Wine's PROPSHEET_SetCurSel)."""
        from . import user32

        before = self.current
        for _ in range(4 * len(self.pages)):
            if index not in self.page_windows:
                self._create(index)
            self.current = index
            answer = self.notify(PSN_SETACTIVE)
            if answer == -1:
                target = index + direction
                if target < 0:
                    target, direction = 0, 1
            elif answer:
                target = next((i for i in range(len(self.pages)) if self.template_id(i) == answer), index)
            else:
                break
            if target == index or target >= len(self.pages):
                break
            index = target
        if before >= 0 and before != index:
            user32.ShowWindow(self.emu, self.page_window(before), 0)
        self.history.append(index)
        tabs = _button(self.emu, self, IDC_TABCONTROL)
        if tabs:  # the tab control follows the page shown, in a wizard too
            user32.windows(self.emu)[tabs].control["cursel"] = index
        user32.ShowWindow(self.emu, self.page_window(), 5)
        if self.has_help:  # PSP_HASHELP: "Enables the property sheet Help button when the page is active"
            _enable(self.emu, self, IDHELP, bool(self.emu.u32(self.pages[index] + 4) & PSP_HASHELP))
        if self.live:  # the page's first control gets the focus
            first = user32.GetNextDlgTabItem(self.emu, self.page_window(), 0, 0)
            if first:
                user32.set_focus(self.emu, first)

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
            self.show(target, -1 if button == "back" else 1)
        elif button == "finish":
            if self.notify(PSN_WIZFINISH):
                return
            self.result = 1
        elif button == "ok":
            if self._apply():
                self.result = 1
        elif button == "apply":
            if self._apply():
                _enable(self.emu, self, IDC_APPLY, False)
        elif button == "help":  # PSN_HELP: "Notifies a page that the user has clicked the Help button"
            self.notify(PSN_HELP)
        elif button == "cancel":
            if self.wizard and self.notify(PSN_QUERYCANCEL):
                return
            for index in list(self.page_windows):
                self.notify(PSN_RESET, index)
            self.result = 1 if self.applied else 0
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
    if msg == 0x0475:  # PSM_ISDIALOGMESSAGE: the sheet's keyboard, as IsDialogMessage on the frame
        from . import user32

        return user32.IsDialogMessageA(emu, win.hwnd, lparam) if sheet.result is None else 0
    if msg == PSM_SETWIZBUTTONS:
        sheet.buttons = lparam
        _set_buttons(emu, sheet)
        return 0
    if msg == PSM_GETCURRENTPAGEHWND:
        return 0 if sheet.result is not None else sheet.page_window()  # 0 once the sheet has closed
    if msg == PSM_GETTABCONTROL:  # a wizard has one too, hidden
        return _button(emu, sheet, IDC_TABCONTROL)
    if msg == PSM_PRESSBUTTON:  # the button's work, done at once, without a click the frame would hear again
        button = {0: "back", 1: "next", 2: "finish", 3: "ok", 4: "apply", 5: "cancel"}.get(wparam)  # PSBTN_
        if sheet.result is None and button is not None:
            sheet._pressed(button)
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
    if msg in (PSM_CHANGED, PSM_UNCHANGED):  # a page's settings changed (or went back): Apply on or off
        if not sheet.wizard:
            _enable(emu, sheet, IDC_APPLY, msg == PSM_CHANGED)
        return 0
    if msg in (PSM_CANCELTOCLOSE, PSM_SETTITLEA, PSM_QUERYSIBLINGS):
        return 0
    from . import user32

    return user32.dialog_default(emu, win.hwnd, msg, wparam, lparam)


def _tab_proc(emu, win, msg, wparam, lparam):
    """A sheet's tab control: one item for each page, the selected one the page shown."""
    st = win.__dict__.setdefault("control", {"items": [], "cursel": -1})
    if msg == TCM_GETITEMCOUNT:
        return len(st["items"])
    if msg == TCM_GETCURSEL:
        return st["cursel"] & 0xFFFFFFFF
    if msg == TCM_SETCURSEL:  # selects the tab only: no TCN_ notification, and the page isn't changed
        if wparam >= len(st["items"]):
            return 0xFFFFFFFF
        previous, st["cursel"] = st["cursel"], wparam
        return previous & 0xFFFFFFFF
    from . import dialogs

    return dialogs.control_proc(emu, win, msg, wparam, lparam)


def _button(emu, sheet: Sheet, ident: int) -> int:
    from . import user32

    ws = user32.windows(emu)
    return next((c for c in ws[sheet.hwnd].children if c in ws and ws[c].menu == ident), 0)


def _enable(emu, sheet: Sheet, ident: int, on: bool) -> None:
    from . import user32

    hwnd = _button(emu, sheet, ident)
    if hwnd:
        user32.EnableWindow(emu, hwnd, 1 if on else 0)


def _set_buttons(emu, sheet: Sheet) -> None:
    """A wizard's buttons, as PSM_SETWIZBUTTONS sets them: Back and Next enabled by their flags; Finish shown, in
    Next's place, with PSWIZB_FINISH or PSWIZB_DISABLEDFINISH (disabled with the latter)."""
    from . import user32

    if not sheet.live or not sheet.wizard:
        return
    ws = user32.windows(emu)
    flags = sheet.buttons
    back, nxt, finish = (_button(emu, sheet, i) for i in (IDC_BACK, IDC_NEXT, IDC_FINISH))
    finishing = bool(flags & (PSWIZB_FINISH | PSWIZB_DISABLEDFINISH))
    for hwnd, shown, enabled in ((back, True, flags & PSWIZB_BACK), (nxt, not finishing, flags & PSWIZB_NEXT),
                                 (finish, finishing, flags & PSWIZB_FINISH)):
        if hwnd in ws:
            ws[hwnd].visible = bool(shown)
            user32.EnableWindow(emu, hwnd, 1 if enabled else 0)
            if shown and enabled and hwnd in (nxt, finish):
                user32.send(emu, sheet.hwnd, 0x0401, ws[hwnd].menu, 0)  # DM_SETDEFID: Enter presses it


def _layout(emu, sheet: Sheet, wizard: bool) -> None:
    """The frame's size, from its largest page, and its buttons along the bottom, right-aligned, as Wine's COMCTL32
    lays them out from its templates (dlls/comctl32/comctl32.rc, propsheet.c).

    A property sheet (IDD_PROPSHEET, PROPSHEET_AdjustSize and PROPSHEET_AdjustButtons): the padding is where the tab
    control sits, 4 by 4 dialog units. The tab control holds the largest page, grown by TCM_ADJUSTRECT (tab.c): one
    row of tabs, the font's height plus 2 plus the vertical item padding of 3 (TAB_SetItemBounds), above, and 2
    pixels of padding and 2 of border on each side. The client area is the tab control and a padding each side,
    and, below it, the buttons (50 by 14 dialog units) with a padding above and below. The buttons are
    right-aligned, each followed by a padding.

    A wizard (IDD_WIZARD, PROPSHEET_AdjustSizeWizard and PROPSHEET_AdjustButtonsWizard): the page fills the top, and
    the client area is 29 dialog units taller (the template's 159 less its sunken line's top, 129, less 1). Its
    buttons are 55 by 14; the padding is the template's gap from the line to the buttons, 8 dialog units, across and
    down. Back and Next touch; Cancel and Help each follow a padding; the last ends a padding from the right."""
    from . import dialogs, user32
    from .winapi import find_resource

    width = height = 0
    units = (6, 13)
    for psp in sheet.pages:
        flags, template = sheet.emu.u32(psp + 4), sheet.emu.u32(psp + 12)
        if not flags & PSP_DLGINDIRECT:
            found = find_resource(emu, 5, template)
            if not found:
                continue
            template = found[0]
        tmpl = dialogs.template_at(emu, template)
        units = user32.dialog_base_units(tmpl)
        _, _, w, h = user32.dialog_units(tmpl.rect, units)
        width, height = max(width, w), max(height, h)
    ws = user32.windows(emu)
    if wizard:
        pad = user32._muldiv(8, units[1], 8)
        bw, bh = user32._muldiv(55, units[0], 4), user32._muldiv(14, units[1], 8)
        sheet.page_origin = (0, 0)
        client_w, client_h = width, height + user32._muldiv(29, units[1], 8)
        order = (IDC_BACK, IDC_NEXT, 2) + ((IDHELP,) if sheet.has_help else ())
        x = client_w - (pad + bw) * (len(order) - 1) - bw
        steps = [bw] + [pad + bw] * (len(order) - 2)
    else:
        pad_x, pad_y = user32._muldiv(4, units[0], 4), user32._muldiv(4, units[1], 8)
        bw, bh = user32._muldiv(50, units[0], 4), user32._muldiv(14, units[1], 8)
        tab_row = units[1] + 2 + 3  # the font's height (the base units' height) + 2 + uVItemPadding
        border = 2 + 2  # DISPLAY_AREA_PADDING and CONTROL_BORDER_SIZE
        tab_w, tab_h = width + 2 * border, height + tab_row + 2 * border
        sheet.page_origin = (pad_x + border, pad_y + border + tab_row)
        tabs = _button(emu, sheet, IDC_TABCONTROL)
        if tabs:
            ws[tabs].rect = [pad_x, pad_y, tab_w, tab_h]
        client_w, client_h = tab_w + 2 * pad_x, tab_h + bh + 3 * pad_y
        pad = pad_y
        order = (1, 2, 0x3021) + ((IDHELP,) if sheet.has_help else ())  # IDOK, IDCANCEL, Apply
        x = client_w - (pad_x + bw) * len(order)
        steps = [pad_x + bw] * (len(order) - 1)
    buttons_y = client_h - (pad + bh)
    frame = ws[sheet.hwnd]
    frame.nc = user32.frame_insets(frame.style, frame.exstyle, False)
    w = client_w + frame.nc[0] + frame.nc[2]
    h = client_h + frame.nc[1] + frame.nc[3]
    work = (user32.SCREEN[0], user32.SCREEN[1] - 28)
    frame.rect = [(work[0] - w) // 2, (work[1] - h) // 2, w, h]
    for k, ident in enumerate(order):
        hwnd = _button(emu, sheet, ident)
        if hwnd:
            ws[hwnd].rect = [x, buttons_y, bw, bh]
            if ident == IDC_NEXT:
                finish = _button(emu, sheet, IDC_FINISH)
                if finish:  # without PSH_WIZARDHASFINISH, Finish takes Next's place
                    ws[finish].rect = [x, buttons_y, bw, bh]
        if k < len(steps):
            x += steps[k]


# An HPROPSHEETPAGE starts with a header of COMCTL32's own; its copy of the PROPSHEETPAGE follows. Outlook 97's
# WMSUI32.DLL, on Windows NT, writes a page's title pointer at the handle's offset 0x1C: pszTitle (PROPSHEETPAGE
# offset 0x14) 8 bytes in. What the header holds isn't known: it stays zero.
HPAGE_HEADER = 8


def page_of_handle(handle: int) -> int:
    """The PROPSHEETPAGE copy an HPROPSHEETPAGE holds."""
    return handle + HPAGE_HEADER


@api("CreatePropertySheetPageA", 1)
def CreatePropertySheetPageA(emu, p_page):
    """An HPROPSHEETPAGE: Windows' own copy of the PROPSHEETPAGE (its dwSize bytes) after COMCTL32's header, which
    PropertySheetA takes in place of the structures (without PSH_PROPSHEETPAGE). A PSP_USETITLE title given as text
    is copied with it, so a caller may pass a buffer it reuses."""
    size = emu.u32(p_page)
    handle = emu.alloc(HPAGE_HEADER + max(size, 4))
    copy = page_of_handle(handle)
    emu.write(copy, emu.read(p_page, size))
    flags, title = emu.u32(p_page + 4), emu.u32(p_page + 20)
    if flags & PSP_USETITLE and title >= 0x10000 and size >= 24:  # the title's text is copied too, at once
        emu.write(copy + 20, struct.pack("<I", emu.alloc_bytes(emu.cstr(title) + b"\0")))
    return handle


@api("DestroyPropertySheetPage", 1)
def DestroyPropertySheetPage(emu, page):
    """A page that was never added to a sheet: its callback hears PSPCB_RELEASE, as when a sheet closes."""
    psp = page_of_handle(page) if page else 0
    if psp and emu.u32(psp + 4) & PSP_USECALLBACK and emu.u32(psp + 32):
        emu.call(emu.u32(psp + 32), 0, PSPCB_RELEASE, psp)
    return 1


@api("PropertySheetA", 1)
def PropertySheetA(emu, p_header):
    from . import user32
    from .user32 import Window, WindowClass, WS_CHILD

    size, flags, parent, instance, _, caption, count, start, p_pages, callback = struct.unpack("<10I", emu.read(p_header, 40))
    if not flags & PSH_PROPSHEETPAGE:
        pages = [page_of_handle(emu.u32(p_pages + 4 * i)) for i in range(count)]  # CreatePropertySheetPageA's
    else:
        pages, p = [], p_pages
        for _ in range(count):
            pages.append(p)
            p += emu.u32(p)  # each PROPSHEETPAGE gives its own size
    st = user32._state(emu)
    hwnd = st["next_hwnd"]
    st["next_hwnd"] += 4
    title = emu.cstr(caption) if caption and caption >= 0x10000 else b""
    live = "property_sheet_script" not in emu.state and getattr(emu, "run_modal_dialogs", False)
    style = 0x80C800C0 | 0x10000000 if not live else 0x80C800C0  # WS_POPUP, WS_CAPTION, DS_MODALFRAME
    frame = Window(hwnd, WindowClass("#PROPSHEET", 0, 64, python_proc=_frame_proc), 0, parent, style,
                   0x1 | 0x10000, [0, 0, 300, 200], title, 0, bytearray(64))
    st["windows"][hwnd] = frame
    if parent in st["windows"]:
        st["windows"][parent].children.append(hwnd)  # an owned window, as dialogs are kept
    sheet = Sheet(emu, hwnd, instance, pages)
    sheet.wizard = bool(flags & PSH_WIZARD)
    # PSH_HASHELP: "If any of the initial property sheet pages enable a Help button, PSH_HASHELP will be set
    # automatically" (Microsoft's PROPSHEETHEADER)
    sheet.has_help = bool(flags & PSH_HASHELP) or any(emu.u32(psp + 4) & PSP_HASHELP for psp in pages)
    frame.sheet = sheet
    # The frame is made from COMCTL32's own template, whose DS_SETFONT font (8-point MS Sans Serif, as
    # _comctl32_dialog's) the dialog manager answers WM_GETFONT with and gives each of its controls
    from . import gdi32

    frame.font = gdi32.new_font(emu, -round(8 * 96 / 72), b"MS Sans Serif")
    # As Windows does for any window: the WH_CBT hooks hear of it first (MFC attaches its CPropertySheet here).
    cs = emu.alloc(48)
    emu.write(cs, struct.pack("<12I", 0, instance, 0, parent, 200, 300, 0, 0, frame.style, caption, 0, 0))
    user32.call_cbt_hooks(emu, hwnd, cs)
    wizard = bool(flags & PSH_WIZARD)
    # A wizard keeps the tab control, hidden: COMCTL32 makes every sheet from one template, and a wizard's pages
    # are still the control's items (PSM_GETTABCONTROL, TCM_GETCURSEL), which MFC's CPropertySheet reads.
    # Every sheet's template has a Help button (IDHELP), hidden unless the sheet has help [Wine's COMCTL32
    # templates, and its "&Help" text]
    controls = (((IDC_TABCONTROL, b""), (IDC_BACK, b"< &Back"), (IDC_NEXT, b"&Next >"), (IDC_FINISH, b"Finish"),
                 (2, b"Cancel"), (IDHELP, b"&Help")) if wizard
                else ((IDC_TABCONTROL, b""), (1, b"OK"), (2, b"Cancel"), (IDC_APPLY, b"&Apply"), (IDHELP, b"&Help")))
    for ident, text in controls:
        child = st["next_hwnd"]
        st["next_hwnd"] += 4
        from . import dialogs

        tab = ident == IDC_TABCONTROL
        cls = "SysTabControl32" if tab else "BUTTON"
        shown = not (tab and wizard) and (ident != IDHELP or sheet.has_help)
        style = WS_CHILD | (0x50010000 if live and shown else 0)
        st["windows"][child] = Window(child, WindowClass(cls, 0, 64, python_proc=_tab_proc if tab else
                                                         dialogs.control_proc), 0, hwnd, style, 0, [0, 0, 50, 14],
                                      text, ident, bytearray(64))
        frame.children.append(child)
        user32.send(emu, child, 0x0030, frame.font, 0)  # WM_SETFONT
        if ident == IDC_APPLY and live:
            st["windows"][child].enabled = False  # until a page says it changed (PSM_CHANGED)
    emu.events.append(("PropertySheetA", hwnd, count, bool(flags & PSH_WIZARD)))
    sheet.callback = callback if flags & PSH_USECALLBACK else 0
    sheet.start = start if start < count else 0
    sheet.live = bool(live)
    sheets(emu).append(sheet)
    tabs = _button(emu, sheet, IDC_TABCONTROL)
    st["windows"][tabs].control = {"items": [sheet.title(i) for i in range(count)], "cursel": -1}
    if live:
        _layout(emu, sheet, bool(flags & PSH_WIZARD))
    user32.send(emu, hwnd, WM_INITDIALOG, 0, 0)  # through the frame's window procedure, which MFC subclassed
    if live:
        return _run_live(emu, sheet, flags)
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


def _run_live(emu, sheet: Sheet, flags: int) -> int:
    """A sheet the user works: shown and activated. A modeless one returns its frame at once, for the program's own
    loop (which asks PSM_GETCURRENTPAGEHWND, 0 once Finish or Cancel was pressed); a modal one runs the dialog
    manager's loop, with its owner disabled, until then, and returns 1 for Finish and 0 for Cancel."""
    from . import user32

    _set_buttons(emu, sheet)
    user32.show_window(emu, sheet.hwnd, 1)  # SW_SHOWNORMAL
    if flags & PSH_MODELESS:
        return sheet.hwnd
    ws = user32.windows(emu)
    owner = user32.root_window(emu, ws[sheet.hwnd].parent) if ws[sheet.hwnd].parent in ws else 0
    disabled = bool(owner) and ws[owner].enabled
    if disabled:
        user32.EnableWindow(emu, owner, 0)
    p = emu.alloc(28)
    try:
        while sheet.result is None and sheet.hwnd in ws:
            if not user32._take_message(emu, p):
                if not user32._input_ready(emu):
                    user32.wait_for_user(emu)
                continue
            if not sheet.wizard and _ctrl_tab(emu, sheet, p):
                continue
            if not user32.IsDialogMessageA(emu, sheet.hwnd, p):
                user32.TranslateMessage(emu, p)
                user32.DispatchMessageA(emu, p)
    finally:
        if disabled and owner in ws:
            user32.EnableWindow(emu, owner, 1)
    if sheet.hwnd in ws:
        user32.destroy_window(emu, sheet.hwnd)
    return sheet.result or 0


def _ctrl_tab(emu, sheet: Sheet, msg: int) -> bool:
    """Ctrl+Tab (Ctrl+Shift+Tab back) moves to the next tab, wrapping, as COMCTL32's sheet does for its keyboard."""
    from . import user32

    _, message, wparam = struct.unpack("<III", emu.read(msg, 12))
    if message != 0x0100 or wparam != 0x09 or not user32.GetKeyState(emu, 0x11) & 0x8000:
        return False
    step = -1 if user32.GetKeyState(emu, 0x10) & 0x8000 else 1
    sheet.select((sheet.current + step) % len(sheet.pages))
    return True


def sheets(emu) -> list:
    """Every property sheet shown, in order."""
    return emu.__dict__.setdefault("_property_sheets", [])


assert "PropertySheetA" in HANDLERS
