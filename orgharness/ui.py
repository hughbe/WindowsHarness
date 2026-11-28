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

    def box_centres(self) -> List[tuple]:
        """Where the boxes are in the chart window: the centres of the filled
        rectangles the painter draws for them, in client coordinates."""
        from .gdi32 import to_device

        start = len(self.emu.gdi_log)
        self.chart.paint()
        centres = []
        for name, hdc, args, transform in self.emu.gdi_log[start:]:
            if name == "Polygon" and len(args[0]) == 5:
                xs, ys = zip(*(to_device(transform, x, y) for x, y in args[0]))
                centre = ((min(xs) + max(xs)) // 2, (min(ys) + max(ys)) // 2)
                if centre not in centres:
                    centres.append(centre)
        del self.emu.gdi_log[start:]
        return centres

    # dialogs -------------------------------------------------------------

    def answer(self, template: str, script: Callable) -> None:
        """Answer dialog `template` (its resource name or "#id") with script(dialog)."""
        self.emu.state.setdefault("dialog_scripts", {})[template.upper()] = script

    def choose_font(self, **choice) -> None:
        """Answer the common Font dialog: face, points, bold, italic, underline, strikeout, colour."""
        self.answer("CHOOSEFONT", lambda current: dict(choice))
