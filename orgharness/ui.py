"""Drive the emulated Org Chart through its own user interface.

    chart = OrgChart()
    chart.open(data)
    ui = UI(chart)
    ui.command(1101)        # Select > All
    ui.command(305)         # Styles > 25
    data = chart.save()

A command is sent the way a menu click sends it: the program first gets
WM_INITMENU and WM_INITMENUPOPUP for the popups on the way to the item, so it
can enable, grey and check items, and a command it has greyed out is refused
(CommandDisabled), as Windows would. `commands()` lists every menu item with
its state.

Dialogs are answered by scripts (see `answer`); a dialog with no script is
cancelled.
"""

from __future__ import annotations

from dataclasses import dataclass
from typing import Callable, Dict, List, Optional

from . import user32
from .app import OrgChart

WM_COMMAND = 0x0111
WM_INITMENU = 0x0116
WM_INITMENUPOPUP = 0x0117


class CommandDisabled(RuntimeError):
    pass


@dataclass
class MenuItem:
    id: int
    path: str  # "Styles > 25"
    enabled: bool
    checked: bool


class UI:
    def __init__(self, chart: OrgChart):
        self.chart = chart
        self.zoomed = False  # whether actual_size() changed the view

    @property
    def emu(self):
        return self.chart.emu

    def _window(self, cls: str) -> int:
        for hwnd, win in user32.windows(self.emu).items():
            if win.cls.name == cls:
                return hwnd
        raise LookupError(f"no {cls} window")

    @property
    def frame(self) -> int:
        return self._window("MSOCHART32")

    @property
    def menu(self) -> int:
        return user32.windows(self.emu)[self.frame].menu

    def _prepare(self, path) -> None:
        """What Windows sends as the user opens the menus on the way to an item."""
        user32.send(self.emu, self.frame, WM_INITMENU, self.menu, 0)
        for menu, index in path[:-1]:
            sub = user32.menus(self.emu)[menu][index]["sub"]
            user32.send(self.emu, self.frame, WM_INITMENUPOPUP, sub, index)

    def commands(self) -> List[MenuItem]:
        """Every menu command with its current state (each popup is initialised first)."""
        out: List[MenuItem] = []
        user32.send(self.emu, self.frame, WM_INITMENU, self.menu, 0)

        def walk(menu, prefix):
            for index, item in enumerate(user32.menus(self.emu).get(menu, [])):
                text = item["text"].decode("cp1252").replace("&", "").split("\t")[0]
                if item["sub"]:
                    user32.send(self.emu, self.frame, WM_INITMENUPOPUP, item["sub"], index)
                    walk(item["sub"], f"{prefix}{text} > ")
                elif item["id"] and not item["state"] & user32.MF_SEPARATOR:
                    out.append(MenuItem(item["id"], prefix + text,
                                        not item["state"] & (user32.MF_GRAYED | user32.MF_DISABLED),
                                        bool(item["state"] & user32.MF_CHECKED)))

        walk(self.menu, "")
        return out

    def command(self, ident: int) -> int:
        found = user32.find_command(self.emu, self.menu, ident)
        if found is None:
            raise LookupError(f"no menu command {ident}")
        self._prepare(found[1])
        item = found[0]
        if item["state"] & (user32.MF_GRAYED | user32.MF_DISABLED):
            raise CommandDisabled(f"command {ident} ({item['text'].decode('cp1252')}) is greyed out")
        return user32.send(self.emu, self.frame, WM_COMMAND, ident, 0)

    # the mouse -----------------------------------------------------------

    def _mouse(self, hwnd: int, msg: int, x: int, y: int, buttons: int) -> None:
        ox, oy = user32._screen_origin(self.emu, hwnd)
        self.emu.state["cursor"] = (ox + x, oy + y)
        self.emu.state["keys_down"] = {1} if buttons & 1 else set()  # VK_LBUTTON
        user32.send(self.emu, hwnd, msg, buttons, ((y & 0xFFFF) << 16) | (x & 0xFFFF))

    def click(self, hwnd: int, x: int, y: int) -> None:
        """A left click at (x, y) in a window's client area."""
        self._mouse(hwnd, 0x0200, x, y, 0)  # WM_MOUSEMOVE
        self._mouse(hwnd, 0x0201, x, y, 1)  # WM_LBUTTONDOWN
        self._mouse(hwnd, 0x0202, x, y, 0)  # WM_LBUTTONUP

    def drag(self, hwnd: int, start, end, steps: int = 4) -> None:
        """Press at start, move to end in steps, release there."""
        (x1, y1), (x2, y2) = start, end
        self._mouse(hwnd, 0x0200, x1, y1, 0)
        self._mouse(hwnd, 0x0201, x1, y1, 1)
        for i in range(1, steps + 1):
            self._mouse(hwnd, 0x0200, x1 + (x2 - x1) * i // steps, y1 + (y2 - y1) * i // steps, 1)
        self._mouse(hwnd, 0x0202, x2, y2, 0)

    def tool(self, ident: int) -> None:
        """Press one of the palette's tool buttons (3001-3012)."""
        for hwnd, win in user32.windows(self.emu).items():
            if win.cls.name == "SEICONBUTTONCLASS" and win.menu == ident:
                self.click(hwnd, 8, 8)
                return
        raise LookupError(f"no tool button {ident}")

    @property
    def chart_window(self) -> int:
        return self._window("OPWCHARTCLASS")

    def actual_size(self) -> None:
        """View > Actual Size, for mouse work. Zoomed out to fit the window the
        painter draws some boxes as outlines only, so they can't be found.
        The program keeps the middle of the page in view, so the window is then
        scrolled to the page's top left, where a chart starts, with the scroll
        bars. restore_view() puts the view back."""
        if not self.zoomed:
            self.command(904)
            self.zoomed = True
            for message in (0x0114, 0x0115):  # WM_HSCROLL, WM_VSCROLL
                user32.send(self.emu, self.chart_window, message, 6, 0)  # SB_TOP
                user32.send(self.emu, self.chart_window, message, 8, 0)  # SB_ENDSCROLL

    def restore_view(self) -> None:
        if self.zoomed:
            self.command(902)  # View > Size to Window, the samples' view
            self.zoomed = False

    def box_rects(self) -> List[tuple]:
        """The boxes' rectangles (left, top, right, bottom) in the chart window's
        client coordinates, from the filled rectangles the painter draws, at actual size."""
        from .gdi32 import to_device

        self.actual_size()
        start = len(self.emu.gdi_log)
        self.chart.paint()
        rects = []
        for name, hdc, args, transform in self.emu.gdi_log[start:]:
            if name == "Polygon" and len(args[0]) == 5:
                xs, ys = zip(*(to_device(transform, x, y) for x, y in args[0]))
                rect = (min(xs), min(ys), max(xs), max(ys))
                if rect not in rects:
                    rects.append(rect)
        del self.emu.gdi_log[start:]
        return rects

    def box_centres(self) -> List[tuple]:
        return [((l + r) // 2, (t + b) // 2) for l, t, r, b in self.box_rects()]

    def connect(self, first, second, first_edge: str = "bottom", second_edge: str = "bottom") -> None:
        """Draw a connector (tool 3011) from one box to another.

        The program picks each end's anchor from where in the box the button is
        pressed or released: the left part gives left (1), the right part right
        (3), the middle top (2) or bottom (4). So the points used are inside those
        zones. Some combinations are refused ("Drag FROM the edge of one box ..."),
        such as ending on the side of a box that faces the start box."""
        def point(rect, edge):
            l, t, r, b = rect
            w, h = r - l, b - t
            return {"top": ((l + r) // 2, t + 1), "bottom": ((l + r) // 2, b - 1),
                    "left": (l + w // 8, (t + b) // 2), "right": (r - w // 8, (t + b) // 2)}[edge]

        self.actual_size()
        self.tool(3011)
        self.drag(self.chart_window, point(first, first_edge), point(second, second_edge), steps=8)

    # dialogs -------------------------------------------------------------

    def answer(self, template: str, script: Callable) -> None:
        """Answer dialog `template` (its resource name or "#id") with script(dialog)."""
        self.emu.state.setdefault("dialog_scripts", {})[template.upper()] = script

    def clipboard_object_data(self, fmt: int, tymed: int = 1) -> Optional[bytes]:
        """Ask the IDataObject the program put on the clipboard (OleSetClipboard) for format `fmt`, through its
        GetData, as a pasting application would. `tymed` is 1 for a global memory block (TYMED_HGLOBAL). Returns
        the block's bytes, or None when the object refuses."""
        import struct

        from . import winapi

        obj = self.emu.state.get("ole_clipboard")
        if not obj:
            return None
        vtable = self.emu.u32(obj)
        get_data = self.emu.u32(vtable + 3 * 4)
        formatetc = self.emu.alloc_bytes(struct.pack("<HHIIiI", fmt, 0, 0, 1, -1, tymed))  # DVASPECT_CONTENT
        medium = self.emu.alloc_bytes(bytes(12))
        result = self.emu.call(get_data, obj, formatetc, medium)
        if result != 0:
            return None
        handle = self.emu.u32(medium + 4)
        size = winapi.HANDLERS["GlobalSize"][0](self.emu, handle)
        return self.emu.read(winapi.HANDLERS["GlobalLock"][0](self.emu, handle), size)

    def set_clipboard(self, fmt: int, data: bytes) -> None:
        """Put data on the clipboard, as another application would (fmt 8 is CF_DIB)."""
        self.emu.state.setdefault("clipboard", {})[fmt] = bytes(data)

    def choose_font(self, **choice) -> None:
        """Answer the common Font dialog: face, points, bold, italic, underline, strikeout, colour."""
        self.answer("CHOOSEFONT", lambda current: dict(choice))
