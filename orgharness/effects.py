"""What each byte does: change it, run the chart through the program, and compare.

For every payload byte of the chosen records, each flip (an XOR mask) is
applied on its own, the footer is fixed, and the chart is opened, painted,
drawn as a metafile (what an OLE host prints) and saved. The result is
compared with the unchanged file's, in this order:

    refused   the program refused the file (the message says why)
    failed    the run itself failed (a crash or a loop in the program)
    shown     the program showed a different message (a conversion, say)
    drawn     the chart was painted differently
    printed   the metafile was drawn differently
    saved     the file the program saved is different
    same      no difference at all: the program ignores the byte, or drops
              or recomputes it when it saves

"same" is strong evidence, not proof, that the program ignores a byte: a
value can matter only in combination with others, or for editing, and a flip
tries only one other value.
"""

from __future__ import annotations

from dataclasses import dataclass
from typing import Callable, Iterable, List, Optional, Sequence, Tuple

from . import opx
from .app import OrgChart
from .probes import _records_with_paths

ORDER = ("refused", "failed", "shown", "drawn", "printed", "saved", "same")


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
    phases = dict(paint=True, metafile=True, save=True)
    base = chart.open(data, **phases)
    if not base.accepted:
        raise ValueError(f"the unchanged file isn't accepted: {base}")
    out: List[Effect] = []
    for item, path in _records_with_paths(opx.parse(data)):
        if keep is not None and not keep(item, path):
            continue
        for i in range(len(item.payload)):
            at = item.payload_offset + i
            for flip in flips:
                mutant = bytearray(data)
                mutant[at] ^= flip
                v = chart.open(opx.fix_footer(bytes(mutant)), **phases)
                outcome, detail = _compare(base, v)
                out.append(Effect(item.id, path, i, flip, outcome, detail))
    return out


def _compare(base, v) -> Tuple[str, str]:
    if v.error is not None:
        return "failed", str(v.error)
    if not v.accepted:
        return "refused", str(v)
    if v.shown != base.shown:
        return "shown", " / ".join(m.replace("\n", " ") for m in v.shown)
    for phase, outcome in (("paint", "drawn"), ("metafile", "printed")):
        if v.drawing.get(phase) != base.drawing.get(phase):
            return outcome, _first_difference(base.drawing.get(phase, []), v.drawing.get(phase, []))
    if v.saved != base.saved:
        return "saved", _saved_difference(base.saved or b"", v.saved or b"")
    return "same", ""


def _saved_difference(before: bytes, after: bytes) -> str:
    if len(before) != len(after):
        return f"saved file {len(before)} bytes became {len(after)}"
    diffs = [i for i in range(len(before) - opx.FOOTER_SIZE) if before[i] != after[i]]
    return f"saved bytes differ at {', '.join(f'0x{i:X}' for i in diffs[:4])}" + (" …" if len(diffs) > 4 else "")


def by_offset(effects: Iterable[Effect]) -> List[Tuple[int, str, int, str, str]]:
    """Combine the flips of each byte: (id, path, offset, strongest outcome, its detail)."""
    merged = {}
    for e in effects:
        key = (e.id, e.path, e.offset)
        best = merged.get(key)
        if best is None or ORDER.index(e.outcome) < ORDER.index(best[0]):
            merged[key] = (e.outcome, e.detail)
    return [(k[0], k[1], k[2], v[0], v[1]) for k, v in merged.items()]
