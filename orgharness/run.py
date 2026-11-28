"""Open files in the emulated Org Chart and report what it says.

    python -m orgharness.run open FILE...
    python -m orgharness.run sweep FILE SEL:OFF:TYPE START:STOP[:STEP]
    python -m orgharness.run edit FILE OP [OP ...]
    python -m orgharness.run trace FILE
    python -m orgharness.run fields FILE...

`sweep` writes each value into the field in memory (see orgharness.mutate
for selectors), opens the result and prints one line per run of values that
got the same verdict. `edit` applies mutate operations and opens the result.

`trace` opens a file and lists, for each record, the payload offsets the
program read and the functions that read them. `fields` traces many files
and combines the results by record id and section, so an offset that no
file had read is one the program ignores. "copied" offsets were copied into
the program's data but not read during the open.
"""

from __future__ import annotations

import argparse
import sys
from typing import Iterable, List, Sequence, Tuple

from . import mutate
from .app import OrgChart, Verdict
from .probes import ReadTrace, ranges, summarise


def describe(v: Verdict) -> str:
    text = str(v)
    extra = [m for m in v.shown if not (v.message and m.startswith(v.message))]
    if extra:
        text += "  | shown: " + " / ".join(m.replace("\n", " ") for m in extra)
    return text


def sweep(chart: OrgChart, data: bytes, field: str, values: Iterable[int]) -> List[Tuple[int, int, str]]:
    """Return (first, last, verdict) for each run of values with the same verdict."""
    runs: List[Tuple[int, int, str]] = []
    for value, mutant in mutate.sweep(data, field, values):
        verdict = describe(chart.open(mutant))
        if runs and runs[-1][2] == verdict:
            runs[-1] = (runs[-1][0], value, verdict)
        else:
            runs.append((value, value, verdict))
    return runs


def main(argv: Sequence[str] = None) -> int:
    ap = argparse.ArgumentParser(prog="orgharness.run", description=__doc__,
                                 formatter_class=argparse.RawDescriptionHelpFormatter)
    sub = ap.add_subparsers(dest="cmd", required=True)
    p = sub.add_parser("open")
    p.add_argument("files", nargs="+")
    p = sub.add_parser("sweep")
    p.add_argument("file")
    p.add_argument("field")
    p.add_argument("range")
    p = sub.add_parser("edit")
    p.add_argument("file")
    p.add_argument("ops", nargs="+")
    p = sub.add_parser("trace")
    p.add_argument("file")
    p = sub.add_parser("fields")
    p.add_argument("files", nargs="+")
    args = ap.parse_args(argv)

    def read(path: str) -> bytes:
        with open(path, "rb") as f:
            return f.read()

    chart = OrgChart()
    if args.cmd == "open":
        refused = 0
        for path in args.files:
            v = chart.open(read(path))
            refused += not v.accepted
            print(f"{path}: {describe(v)}")
        return 1 if refused else 0
    if args.cmd == "edit":
        print(describe(chart.open(mutate.edit(read(args.file), args.ops))))
        return 0
    if args.cmd == "trace":
        data = read(args.file)
        trace = ReadTrace()
        print(describe(chart.open(data, probes=[trace])))
        for r in trace.record_reads(data):
            readers = ", ".join(f"{f:06X}" for f in sorted(r.readers()))
            copied = f"  copied {ranges(r.copied_only())}" if r.copied_only() else ""
            print(f"{r.offset:06X} 0x{r.id:04X} {r.path:24} len {r.length:<4} read {ranges(r.read):20} "
                  f"by {readers or '-'}{copied}")
        return 0
    if args.cmd == "fields":
        traces = []
        for path in args.files:
            data = read(path)
            trace = ReadTrace()
            verdict = chart.open(data, probes=[trace])
            if not verdict.accepted:
                print(f"{path}: {describe(verdict)}", file=sys.stderr)
            traces.append(trace.record_reads(data))
        print(f"{'id':6} {'section':24} {'count':>5}  {'lengths':12} {'read':24} {'copied':10} never read")
        for (rid, section), use in summarise(traces).items():
            lengths = ",".join(str(n) for n in sorted(use.lengths))
            if len(lengths) > 12:
                lengths = lengths[:11] + "…"
            print(f"0x{rid:04X} {section:24} {use.seen:5}  {lengths:12} {ranges(use.read):24} "
                  f"{ranges(use.copied_only()):10} {ranges(use.never_read())}")
        return 0
    for first, last, verdict in sweep(chart, read(args.file), args.field, mutate.parse_range(args.range)):
        span = f"{first}" if first == last else f"{first}..{last}"
        print(f"{span:>14}  {verdict}")
    return 0


if __name__ == "__main__":
    sys.exit(main())
