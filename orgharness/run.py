"""Open files in the emulated Org Chart and report what it says.

    python -m orgharness.run open FILE...
    python -m orgharness.run sweep FILE SEL:OFF:TYPE START:STOP[:STEP] [--effects]
    python -m orgharness.run edit FILE OP [OP ...]
    python -m orgharness.run trace FILE
    python -m orgharness.run fields FILE...
    python -m orgharness.run effects FILE [--id ID ...] [--section PATH] [--flip MASK ...]

`sweep` writes each value into the field in memory (see orgharness.mutate
for selectors), opens the result and prints one line per run of values that
got the same verdict. `edit` applies mutate operations and opens the result.

`trace` opens a file and lists, for each record, the payload offsets the
program read and the functions that read them. `fields` traces many files
and combines the results by record id and section, so an offset that no
file had read is one the program ignores. "copied" offsets were copied into
the program's data but not read during the open. Both also paint the chart
after opening it: "painted" offsets are ones the painter read.

`effects` changes each payload byte of the chosen records (XOR with each
mask), opens and paints the chart, and says whether the program refused it,
showed something different, drew it differently or did nothing visible.
"""

from __future__ import annotations

import argparse
import multiprocessing
import sys
from typing import Iterable, List, Sequence, Tuple

from . import mutate
from .app import OrgChart, Verdict
from . import effects as effect_probe
from .probes import ReadTrace, ranges, summarise


def describe(v: Verdict) -> str:
    text = str(v)
    extra = [m for m in v.shown if not (v.message and m.startswith(v.message))]
    if extra:
        text += "  | shown: " + " / ".join(m.replace("\n", " ") for m in extra)
    return text


def sweep(chart: OrgChart, data: bytes, field: str, values: Iterable[int],
          effects: bool = False) -> List[Tuple[int, int, str]]:
    """Return (first, last, result) for each run of values with the same result.

    The result is the verdict, or with effects=True what the value changes:
    each value is opened, painted, drawn as a metafile and saved, and compared
    with the unchanged file (orgharness.effects): refused, drawn, printed,
    saved or same, with the first difference for the run's first value."""
    base = chart.open(data, paint=True, metafile=True, save=True) if effects else None
    runs: List[Tuple[int, int, str]] = []
    keys: List[str] = []
    for value, mutant in mutate.sweep(data, field, values):
        if effects:
            outcome, detail = effect_probe._compare(base, chart.open(mutant, paint=True, metafile=True, save=True))
            key = outcome if outcome in ("drawn", "printed", "saved", "same") else f"{outcome}: {detail}"
            result = key if outcome in ("same",) or not detail else f"{key}  (e.g. {detail})"
        else:
            key = result = describe(chart.open(mutant))
        if runs and keys[-1] == key:
            runs[-1] = (runs[-1][0], value, runs[-1][2])
        else:
            runs.append((value, value, result))
            keys.append(key)
    return runs


_worker_chart: OrgChart = None


def _start_worker() -> None:
    global _worker_chart
    _worker_chart = OrgChart()


def _trace_file(path: str):
    """Trace one file in a worker process: (path, verdict if not accepted, record reads)."""
    with open(path, "rb") as f:
        data = f.read()
    trace = ReadTrace()
    verdict = _worker_chart.open(data, probes=[trace], paint=True, metafile=True, save=True)
    return path, None if verdict.accepted else describe(verdict), trace.record_reads(data)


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
    p.add_argument("--effects", action="store_true",
                   help="say what each value changes (screen, metafile, saved file), not just the verdict")
    p = sub.add_parser("edit")
    p.add_argument("file")
    p.add_argument("ops", nargs="+")
    p = sub.add_parser("trace")
    p.add_argument("file")
    p = sub.add_parser("fields")
    p.add_argument("files", nargs="+")
    p.add_argument("--jobs", type=int, default=0, help="processes to use (default: one per CPU)")
    p = sub.add_parser("effects")
    p.add_argument("file")
    p.add_argument("--id", action="append", type=lambda t: int(t, 0), help="record id (repeatable)")
    p.add_argument("--section", help="only records whose section path ends with this, such as 4007")
    p.add_argument("--flip", action="append", type=lambda t: int(t, 0), help="XOR mask (repeatable)")
    p.add_argument("--details", action="store_true", help="say what changed for each byte")
    args = ap.parse_args(argv)

    def read(path: str) -> bytes:
        with open(path, "rb") as f:
            return f.read()

    chart = OrgChart() if args.cmd != "fields" else None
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
        print(describe(chart.open(data, probes=[trace], paint=True, metafile=True, save=True)))
        for r in trace.record_reads(data):
            readers = ", ".join(f"{f:06X}" for f in sorted(r.readers()))
            copied = f"  copied {ranges(r.copied_only())}" if r.copied_only() else ""
            painted = f"  painted {ranges(r.painted)}" if r.painted else ""
            painted += f"  printed {ranges(r.printed)}" if r.printed else ""
            painted += f"  saved {ranges(r.saved)}" if r.saved else ""
            calls = sorted(set().union(*r.calls.values())) if r.calls else []
            calls_text = f"  calls {', '.join(calls)}" if calls else ""
            print(f"{r.offset:06X} 0x{r.id:04X} {r.path:24} len {r.length:<4} used {ranges(r.read):20} "
                  f"by {readers or '-'}{copied}{painted}{calls_text}")
        return 0
    if args.cmd == "fields":
        traces = []
        with multiprocessing.Pool(args.jobs or None, initializer=_start_worker) as pool:
            for path, verdict, records in pool.imap(_trace_file, args.files):
                if verdict:
                    print(f"{path}: {verdict}", file=sys.stderr)
                traces.append(records)
        print(f"{'id':6} {'section':24} {'count':>5}  {'lengths':12} {'used':22} {'painted':14} {'printed':14} "
              f"{'saved':14} {'kept':12} never read")
        for (rid, section), use in summarise(traces).items():
            lengths = ",".join(str(n) for n in sorted(use.lengths))
            if len(lengths) > 12:
                lengths = lengths[:11] + "…"
            print(f"0x{rid:04X} {section:24} {use.seen:5}  {lengths:12} {ranges(use.read):22} "
                  f"{ranges(use.painted):14} {ranges(use.printed):14} {ranges(use.saved):14} "
                  f"{ranges(use.copied_only()):12} {ranges(use.never_read())}")
        return 0
    if args.cmd == "effects":
        ids = set(args.id or ())

        def keep(item, path):
            return (not ids or item.id in ids) and (not args.section or path.endswith(args.section))

        found = effect_probe.run(chart, read(args.file), keep, args.flip or (0x01, 0x80))
        rows = effect_probe.by_offset(found)
        groups = {}
        for rid, path, offset, outcome, detail in rows:
            groups.setdefault((rid, path), []).append((offset, outcome, detail))
        for (rid, path), items in groups.items():
            print(f"0x{rid:04X} {path}")
            for outcome in effect_probe.ORDER:
                offsets = [o for o, oc, _ in items if oc == outcome]
                if offsets:
                    print(f"    {outcome:8} {ranges(offsets)}")
            if args.details:
                for offset, outcome, detail in items:
                    if outcome != "same":
                        print(f"      {offset:4} {outcome}: {detail}")
        return 0
    for first, last, verdict in sweep(chart, read(args.file), args.field, mutate.parse_range(args.range), args.effects):
        span = f"{first}" if first == last else f"{first}..{last}"
        print(f"{span:>14}  {verdict}")
    return 0


if __name__ == "__main__":
    sys.exit(main())
