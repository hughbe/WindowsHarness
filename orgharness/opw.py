"""Boot Org Plus for Windows 3.0 (`OPW.EXE`) once, then open and save charts in it, as `app.OrgChart` does with the
1995 build.

    opw = OrgPlus()                          # boots OPW.EXE and its DLLs to its message loop (≈0.5 s)
    verdict = opw.open(data, save=True)      # restores the booted state, opens data, saves it
    verdict.accepted, verdict.code, verdict.saved

Booting runs `OPW.EXE` from its entry point under `win16`: the C runtime, WinMain, its window classes, the frame,
MDI client, toolbar and status bar, and the New Chart dialog it shows at start-up (cancelled, as nothing scripts it).
That state is saved, and every open starts from it.

A file is opened through the exported `OEMOPENCHART(lpszFile)` (`16:4880`), which reads it as the File Open command
does (`16:446A`) into a new chart window; it returns 0 when it accepted the file, otherwise an error code.
`OEMSAVECHART(lpszFile)` (`16:5EEE`) writes the active chart window's chart to the file.

Between the two, `command` gives the program a menu command, as a click on the menu would, and `dialogs` scripts
the dialogs it opens (`user16.Dialog`): Edit > Define Labels... (208) and its Options... button, for instance, make an
amount field and its formula. `import_picture` adds a picture with File > Import Picture... (111).

The DLLs on the disc run as they are, installed where its installer puts them: CTL3DV2 in the Windows system
directory, which gives every dialog its 3-D look, and IMAGEMAN with its BMP driver IMGBMP.DIL beside the program,
which read a picture.
"""

from __future__ import annotations

from typing import Callable, Dict, Optional

from . import opw16, orgplus3, user16  # noqa: F401  (opw16 registers the stand-ins for OPW's own DLLs)
from .app import Verdict
from .emu import EmuError
from .win16 import Win16

DIRECTORY = "C:\\OPW\\"
SYSTEM_DIRECTORY = "C:\\WINDOWS\\SYSTEM\\"
INSTALLED = ("IMAGEMAN.DLL", "IMGBMP.DIL", "BBDISP.DLL", "OPWAA000.OVL", "OPW.HLP")
CHART_PATH = DIRECTORY + "CHART.OPX"
SAVE_PATH = DIRECTORY + "SAVED.OPX"
WM_COMMAND = 0x0111
IMPORT_PICTURE = 111  # File > Import Picture...
DEFINE_LABELS = 208  # Edit > Define Labels...
RECALCULATE = 616  # Chart > Recalculate Amounts


class OrgPlus:
    def __init__(self, exe: Optional[bytes] = None, budget: int = 500_000_000):
        disc = orgplus3.files()
        if exe is None:
            exe = disc["OPW.EXE"]
        # where its installer puts them: CTL3DV2 in the system directory, the rest beside the program
        installed = {SYSTEM_DIRECTORY + "CTL3DV2.DLL": disc["CTL3DV2.DLL"]}
        installed.update({DIRECTORY + name: disc[name] for name in INSTALLED})
        self.w = Win16(exe, files=installed, module_path=(DIRECTORY + "OPW.EXE").encode())
        self.budget = budget
        self.w.start(budget=budget)
        self.boot_log = list(self.w.api_log)
        self.boot_events = list(self.w.events)  # the libraries' start-up among them
        self.booted = self.w.snapshot()

    def open(self, data: bytes, save: bool = False, name: str = CHART_PATH,
             dialogs: Optional[Dict[str, Callable]] = None, answer: Optional[int] = None) -> Verdict:
        """Open data as `name` and return the program's verdict; with `save`, save it again (Verdict.saved).
        `dialogs` scripts the dialogs the program runs (keyed by template name, as `user16.run_modal` reads them)
        and `answer` is the reply to every message box (IDOK when not given)."""
        w = self.w
        w.restore(self.booted)
        w.state.setdefault("dialog_scripts", {}).update({k.upper(): v for k, v in (dialogs or {}).items()})
        if answer is not None:
            w.state["message_box_answer"] = answer
        w.files[name.upper()] = bytearray(data)
        code = saved = error = None
        try:
            code = w.call(w.export("OEMOPENCHART"), "p", [w.far_string(name.encode())], budget=self.budget) & 0xFFFF
            if code == 0 and save:
                saved = self.save()
        except EmuError as exc:
            error = exc
        message = w.messages[0] if w.messages else None
        return Verdict(code, message, list(w.messages), error, list(w.events), {}, saved)

    def save(self, name: str = SAVE_PATH) -> Optional[bytes]:
        """Save the active chart with OEMSAVECHART and return the file it wrote."""
        w = self.w
        w.files.pop(name.upper(), None)
        w.call(w.export("OEMSAVECHART"), "p", [w.far_string(name.encode())], budget=self.budget)
        out = w.files.get(name.upper())
        return bytes(out) if out is not None else None

    @property
    def frame(self) -> int:
        """The main window: the one with the menu."""
        return next(h for h, win in user16.windows(self.w).items()
                    if win.ident and not win.style & user16.WS_CHILD and user16.menus(self.w).get(win.ident))

    def command(self, ident: int, dialogs: Optional[Dict[str, Callable]] = None) -> None:
        """Choose menu command `ident`, with `dialogs` scripting the dialogs it opens."""
        self.w.state.setdefault("dialog_scripts", {}).update({k.upper(): v for k, v in (dialogs or {}).items()})
        user16.send(self.w, self.frame, WM_COMMAND, ident, 0)

    def import_picture(self, data: bytes, name: str = "C:\\PICTURES\\PICTURE.BMP") -> None:
        """File > Import Picture... with `data` as the file chosen in the Open dialog. OPW reads it through
        IMAGEMAN, which loads the driver for its extension (IMGBMP.DIL for .BMP), and adds it to the active chart
        as a picture shape."""
        self.w.files[name.upper()] = bytearray(data)
        self.w.state["file_dialog"] = name
        try:
            self.command(IMPORT_PICTURE)
        finally:
            self.w.state.pop("file_dialog", None)
