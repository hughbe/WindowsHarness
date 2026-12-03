"""Boot Org Chart once, then open files in it and report what the program says.

    chart = OrgChart()           # boots the program to its message loop (≈1 s)
    verdict = chart.open(data)   # restores the booted state, then opens data
    verdict.accepted, verdict.code, verdict.message

Booting runs the program from its entry point. It registers its window
classes, builds its main windows and its object store, asks for a file (the
stub cancels the dialog), and stops when it waits for input. That state is
saved, and every open starts from it, so no run sees another's state.

A file is opened through the exported `OEMOpenChart(path)`. It makes the
document and chart windows and then runs the OPX loader (`0x48B920`).
The loader's return value is the verdict: 0 when the file was accepted,
otherwise the id of the string resource the program shows (`0x5DD`–`0x60E`)
or another error code.
"""

from __future__ import annotations

from dataclasses import dataclass, field
from typing import Callable, Dict, List, Optional, Sequence

from .emu import EmuError, Emulator

OEM_OPEN_CHART = 0x4B4568
OPX_LOADER = 0x48B920
# The three calls to the OPX loader; execution reaches each address right after one returns.
LOADER_RETURNS = (0x4B3AEA + 5, 0x4B7A0A + 5, 0x4B854E + 5)
CHART_PATH = "C:\\CHART.OPX"
SAVE_PATH = "C:\\SAVED.OPX"
WM_PAINT = 0x000F
OEM_SAVE_CHART = 0x4B620F
RENDER_METAFILE = 0x4CF20C  # (chart window, RECT *area): the picture an OLE host prints or pastes
# The area of the chart to draw, in view units (144 to the inch): the first page. A host asks
# for the chart's own extent; the program leaves out what is outside the area, and a larger
# area takes in more of a chart wider or taller than a page without moving it. An area whose
# corner isn't at 0, 0 moves the picture.
METAFILE_AREA = (0, 0, 1224, 1584)
# An area for every chart's whole picture: 20 pages across and 10 down.
WHOLE_CHART = (0, 0, 20 * 1224, 10 * 1584)
PHASES = ("paint", "metafile", "save")


@dataclass
class Verdict:
    code: Optional[int]  # what the loader returned; None if it never returned
    message: Optional[str]  # the string resource the code names, if it names one
    shown: List[str] = field(default_factory=list)  # every message box during the open
    error: Optional[EmuError] = None  # the run itself failed (a missing stub, a crash, a loop)
    events: List[tuple] = field(default_factory=list)
    drawing: Dict[str, List[tuple]] = field(default_factory=dict)  # phase -> drawing calls made in it
    saved: Optional[bytes] = None  # the file the program wrote in the save phase

    @property
    def accepted(self) -> bool:
        return self.code == 0 and self.error is None

    def __str__(self) -> str:
        if self.error is not None:
            return f"run failed: {self.error}"
        if self.code == 0:
            return "accepted"
        if self.message:
            return f"refused 0x{self.code:X}: {self.message}"
        return f"refused, code {self.code}"


class OrgChart:
    def __init__(self, emu: Optional[Emulator] = None, budget: int = 500_000_000):
        self.emu = emu or Emulator()
        self.budget = budget
        self._results: List[int] = []
        for address in LOADER_RETURNS:
            self.emu.watch(address, self._loader_returned)
        self.boot_error = self._boot()
        self.booted = self.emu.snapshot()

    def _loader_returned(self, emu: Emulator) -> None:
        self._results.append(emu.reg("eax"))

    def _boot(self) -> EmuError:
        emu = self.emu
        entry = emu.base + emu.pe.OPTIONAL_HEADER.AddressOfEntryPoint
        try:
            emu.call(entry, budget=self.budget)
        except EmuError as exc:
            if exc.kind != "idle":
                raise RuntimeError(f"Org Chart did not start: {exc}; messages: {emu.messages}") from exc
            return exc
        raise RuntimeError("Org Chart exited during start-up")

    def open(self, data: bytes, probes: Sequence = (), paint: bool = False, metafile: bool = False,
             save: bool = False, name: str = CHART_PATH, dialogs: Optional[Dict[str, Callable]] = None,
             answers: Optional[Dict[str, int]] = None, area=METAFILE_AREA) -> Verdict:
        """Open data as C:\\CHART.OPX (or `name`) and return the program's verdict.

        The program picks how to read a file by its extension (OPX, OPS, OPW, ORG, TXT, TAB), so `name` with
        another extension makes it import the data instead (docs/format/versions.md). An import can ask questions:
        `dialogs` scripts the dialogs it runs (as UI.answer does) and `answers` replies to its message boxes,
        mapping a piece of the message's text to IDYES (6), IDNO (7) or another reply.

        Each probe gets start(emu) just before the open and stop(emu) after it
        (see orgharness.probes). An accepted chart can then go through more
        phases, in this order; each probe with a phase() method is told the
        phase's name as it starts:

        - paint: WM_PAINT to each chart window, as on screen;
        - metafile: the chart drawn into a metafile, the picture an OLE host
          (Word, PowerPoint) prints and pastes, of `area` (the first page unless
          given). This edition has no Print command of its own;
        - save: OEMSaveChart writes the chart to C:\\SAVED.OPX (Verdict.saved).

        The drawing calls of each phase are in Verdict.drawing.
        """
        emu = self.emu
        emu.restore(self.booted)
        self._results = []
        emu.state.setdefault("dialog_scripts", {}).update({k.upper(): v for k, v in (dialogs or {}).items()})
        emu.message_answers = dict(answers or {})
        emu.files[name.upper()] = bytearray(data)
        path = emu.alloc_bytes(name.encode() + b"\0")
        wanted = {"paint": paint, "metafile": metafile, "save": save}
        drawing: Dict[str, List[tuple]] = {}
        saved = None
        error = None
        for probe in probes:
            probe.start(emu)
        try:
            emu.call(OEM_OPEN_CHART, path, budget=self.budget)
            if self._results[:1] == [0]:
                for phase in PHASES:
                    if not wanted[phase]:
                        continue
                    for probe in probes:
                        if hasattr(probe, "phase"):
                            probe.phase(phase)
                    start = len(emu.gdi_log)
                    if phase == "paint":
                        self.paint()
                    elif phase == "metafile":
                        metafiles = self.render_metafile(area)
                    else:
                        saved = self.save()
                    drawing[phase] = emu.gdi_log[start:]
                    if phase == "metafile":
                        # only what went into the metafile, not the screen drawing done alongside
                        drawing[phase] = [call for call in drawing[phase] if call[1] in metafiles]
        except EmuError as exc:
            error = exc
        finally:
            for probe in probes:
                probe.stop(emu)
        code = self._results[0] if self._results else None
        if code is not None and code & 0x80000000:
            code -= 1 << 32
        message = emu.strings.get(code) if code else None
        if code is None and error is None and emu.messages:
            message = emu.messages[0]  # refused before the loader ran
        return Verdict(code, message, list(emu.messages), error, list(emu.events), drawing, saved)

    def _chart_windows(self) -> List[int]:
        from . import user32

        return [h for h, w in user32.windows(self.emu).items() if w.cls.name == "OPWCHARTCLASS"]

    def render_metafile(self, area=METAFILE_AREA) -> set:
        """Draw each chart into a metafile; the calls go to emu.gdi_log. Returns the
        metafile DCs, so their calls can be told from screen drawing done meanwhile."""
        import struct

        start = len(self.emu.api_log)
        for hwnd in self._chart_windows():
            rect = self.emu.alloc_bytes(struct.pack("<4i", *area))
            self.emu.call(RENDER_METAFILE, hwnd, rect, budget=self.budget)
        return {call.ret for call in self.emu.api_log[start:] if call.name == "CreateMetaFileA"}

    def save(self) -> Optional[bytes]:
        """Save the active chart with OEMSaveChart and return the file it wrote."""
        emu = self.emu
        emu.files.pop(SAVE_PATH, None)
        emu.call(OEM_SAVE_CHART, emu.alloc_bytes(SAVE_PATH.encode() + b"\0"), budget=self.budget)
        out = emu.files.get(SAVE_PATH)
        return bytes(out) if out is not None else None

    def paint(self) -> None:
        """Paint every chart window; the drawing calls go to emu.gdi_log."""
        from . import user32

        for hwnd in self._chart_windows():
            user32.send(self.emu, hwnd, WM_PAINT)
