"""What each byte does: change it, open and paint the chart, and compare.

For every payload byte of the chosen records, each flip (an XOR mask) is
applied on its own, the footer is fixed, and the chart is opened and painted.
The result is compared with the unchanged file:

    refused   the program refused the file (the message says why)
    failed    the run itself failed (a crash or a loop in the program)
    shown     the program showed a different message (a conversion, say)
    drawn     the chart was drawn differently
    same      no difference that the open or the paint shows

"same" is evidence, not proof, that the program ignores a byte: a value can
matter for printing, saving or editing, or only in combination with others,
and a flip only tries one other value.
"""

from __future__ import annotations

from dataclasses import dataclass
from typing import Callable, Iterable, List, Optional, Sequence, Tuple

from . import opx
from .app import OrgChart
from .probes import _records_with_paths

ORDER = ("refused", "failed", "shown", "drawn", "same")


@dataclass
class Effect:
    id: int
    path: str
    offset: int  # payload offset
    flip: int
    outcome: str
    detail: str = ""


def _short(value, limit=60) -> str:
    text = repr(value)
    return text if len(text) <= limit else text[: limit - 1] + "…"


def _first_difference(before: List[tuple], after: List[tuple]) -> str:
    for i, (a, b) in enumerate(zip(before, after)):
        if a != b:
            if a[0] != b[0]:
                return f"call {i}: {a[0]} became {b[0]}"
            args_a, args_b = a[2], b[2]
            for j, (x, y) in enumerate(zip(args_a, args_b)):
                if x != y:
                    return f"call {i} {a[0]}: {_short(x)} -> {_short(y)}"
            return f"call {i} {a[0]} changed"
    return f"{len(before)} drawing calls became {len(after)}"


def run(chart: OrgChart, data: bytes, keep: Optional[Callable[[opx.Item, str], bool]] = None,
        flips: Sequence[int] = (0x01, 0x80)) -> List[Effect]:
    """Try every payload byte of the records keep(record, section path) accepts."""
    base = chart.open(data, paint=True)
    if not base.accepted:
        raise ValueError(f"the unchanged file isn't accepted: {base}")
    base_log = list(chart.emu.gdi_log)
    base_shown = list(base.shown)
    out: List[Effect] = []
    for item, path in _records_with_paths(opx.parse(data)):
        if keep is not None and not keep(item, path):
            continue
        for i in range(len(item.payload)):
            at = item.payload_offset + i
            for flip in flips:
                mutant = bytearray(data)
                mutant[at] ^= flip
                v = chart.open(opx.fix_footer(bytes(mutant)), paint=True)
                if v.error is not None:
                    outcome, detail = "failed", str(v.error)
                elif not v.accepted:
                    outcome, detail = "refused", str(v)
                elif v.shown != base_shown:
                    outcome, detail = "shown", " / ".join(m.replace("\n", " ") for m in v.shown)
                elif chart.emu.gdi_log != base_log:
                    outcome, detail = "drawn", _first_difference(base_log, chart.emu.gdi_log)
                else:
                    outcome, detail = "same", ""
                out.append(Effect(item.id, path, i, flip, outcome, detail))
    return out


def by_offset(effects: Iterable[Effect]) -> List[Tuple[int, str, int, str, str]]:
    """Combine the flips of each byte: (id, path, offset, strongest outcome, its detail)."""
    merged = {}
    for e in effects:
        key = (e.id, e.path, e.offset)
        best = merged.get(key)
        if best is None or ORDER.index(e.outcome) < ORDER.index(best[0]):
            merged[key] = (e.outcome, e.detail)
    return [(k[0], k[1], k[2], v[0], v[1]) for k, v in merged.items()]
