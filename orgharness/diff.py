"""Compare two charts record by record.

    python -m orgharness.diff A.opx B.opx

Records are matched by their section path, id and occurrence, so a change
shows as (record, payload offsets, old bytes -> new bytes) rather than as a
shifted byte stream. Added and removed records are listed too.
"""

from __future__ import annotations

import sys
from collections import defaultdict
from typing import Dict, List, Tuple

from . import opx
from .probes import _records_with_paths


def _keyed(data: bytes) -> Dict[Tuple[str, int, int], opx.Item]:
    seen = defaultdict(int)
    out = {}
    for item, path in _records_with_paths(opx.parse(data)):
        key = (path, item.id, seen[(path, item.id)])
        seen[(path, item.id)] += 1
        out[key] = item
    return out


def diff(a: bytes, b: bytes) -> List[str]:
    ka, kb = _keyed(a), _keyed(b)
    lines = []
    for key in sorted(set(ka) | set(kb)):
        path, rid, n = key
        name = f"0x{rid:04X}#{n} {path}"
        if key not in kb:
            lines.append(f"- {name} ({len(ka[key].payload)} bytes)")
            continue
        if key not in ka:
            lines.append(f"+ {name}: {bytes(kb[key].payload).hex(' ')}")
            continue
        pa, pb = bytes(ka[key].payload), bytes(kb[key].payload)
        if pa == pb:
            continue
        if len(pa) != len(pb):
            lines.append(f"~ {name}: length {len(pa)} -> {len(pb)}")
            continue
        runs, i = [], 0
        while i < len(pa):
            if pa[i] != pb[i]:
                j = i
                while j < len(pa) and pa[j] != pb[j]:
                    j += 1
                runs.append(f"[{i}{'-' + str(j - 1) if j - 1 > i else ''}] {pa[i:j].hex()}->{pb[i:j].hex()}")
                i = j
            else:
                i += 1
        lines.append(f"~ {name}: " + ", ".join(runs))
    return lines


def main(argv=None) -> int:
    argv = argv or sys.argv[1:]
    with open(argv[0], "rb") as f:
        a = f.read()
    with open(argv[1], "rb") as f:
        b = f.read()
    for line in diff(a, b):
        print(line)
    return 0


if __name__ == "__main__":
    sys.exit(main())
