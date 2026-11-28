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
from typing import List, Optional, Sequence

from .emu import EmuError, Emulator

OEM_OPEN_CHART = 0x4B4568
OPX_LOADER = 0x48B920
# The three calls to the OPX loader; execution reaches each address right after one returns.
LOADER_RETURNS = (0x4B3AEA + 5, 0x4B7A0A + 5, 0x4B854E + 5)
CHART_PATH = "C:\\CHART.OPX"
WM_PAINT = 0x000F


@dataclass
class Verdict:
    code: Optional[int]  # what the loader returned; None if it never returned
    message: Optional[str]  # the string resource the code names, if it names one
    shown: List[str] = field(default_factory=list)  # every message box during the open
    error: Optional[EmuError] = None  # the run itself failed (a missing stub, a crash, a loop)
    events: List[tuple] = field(default_factory=list)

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

    def open(self, data: bytes, probes: Sequence = (), paint: bool = False) -> Verdict:
        """Open data as C:\\CHART.OPX and return the program's verdict.

        Each probe gets start(emu) just before the open and stop(emu) after it
        (see orgharness.probes). With paint, an accepted chart is then painted
        (WM_PAINT to each chart window, drawing into emu.gdi_log), and each
        probe with a phase() method is told phase("paint") first.
        """
        emu = self.emu
        emu.restore(self.booted)
        self._results = []
        emu.files[CHART_PATH] = bytearray(data)
        path = emu.alloc_bytes(CHART_PATH.encode() + b"\0")
        error = None
        for probe in probes:
            probe.start(emu)
        try:
            emu.call(OEM_OPEN_CHART, path, budget=self.budget)
            if paint and self._results[:1] == [0]:
                for probe in probes:
                    if hasattr(probe, "phase"):
                        probe.phase("paint")
                self.paint()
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
        return Verdict(code, message, list(emu.messages), error, list(emu.events))

    def paint(self) -> None:
        """Paint every chart window; the drawing calls go to emu.gdi_log."""
        from . import user32

        for hwnd, win in list(user32.windows(self.emu).items()):
            if win.cls.name == "OPWCHARTCLASS":
                user32.send(self.emu, hwnd, WM_PAINT)
