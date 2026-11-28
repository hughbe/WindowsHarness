"""Coverage-guided search: mutate charts and keep the ones that reach new code.

    python -m orgharness.search OUTDIR [--seconds N] [--seed S] [--corpus DIR ...]

The corpus starts with the samples (and any --corpus directories, such as
the output of orgharness.generate). Each round picks a chart, mutates it,
and runs it through the program: open, paint, metafile and save. Coverage is
the set of the program's basic blocks that ran. A mutant that ran a block no
earlier run had is kept in OUTDIR, joins the corpus, and is listed in
OUTDIR/found.json with its parent, the mutation, the program's verdict and
the functions it reached for the first time.

Mutations work on the record tree, so the container stays well formed and
the footer is always right. They include records the reader handles but no
sample contains (pictures, arrows, anchors, the colour palette), inserted
into a section that accepts them, so the search can reach their readers.
"""

from __future__ import annotations

import argparse
import copy
import glob
import json
import os
import random
import struct
import sys
import time
from typing import Dict, List, Optional, Set, Tuple

from unicorn import UC_HOOK_BLOCK

from . import disasm, opx
from .app import OrgChart
from .binary import REPO_DIR
from .probes import _records_with_paths

TEXT = (0x401000, 0x52C000)
INTERESTING = [0, 1, 2, 3, 4, 0x7F, 0x80, 0xFF, 0x100, 0x7FFF, 0x8000, 0xFFFF]

# Records the program writes (or accepts) that no sample has: id -> (sections, fixed length or None)
PROGRAM_ONLY = {
    0x0080: (("4008", "400E"), 40),  # PictureSize
    0x0081: (("4008", "400E"), 40),  # BitmapHeader (a BITMAPINFOHEADER)
    0x0082: (("4008", "400E"), None),  # BitmapData
    0x0085: (("4008", "400E"), None),  # PictureData
    0x0087: (("4007",), 2),  # PictureBox
    0x009A: (("4007",), 4),  # ExcludeFromCalculations
    0x0090: (("4003",), None),  # ColorPalette
    0x0091: (("4003",), 6),  # EmbeddedSize
    0x0094: (("400C", "4012", "400E"), 14),  # Arrow
    0x0097: (("400E",), 22),  # Anchor
    0x0013: (("4008",), None),  # Formula
    0x0070: (("4008",), 8),  # NumericValue
    0x0071: (("4008",), 18),  # NumberFormat
    0x0099: (("4008",), 4),  # FieldFlags
}


class Coverage:
    """Basic blocks of the program that ran, collected with a block hook."""

    def __init__(self, emu):
        self.emu = emu
        self.blocks: Set[int] = set()
        self._handle = None

    def __enter__(self):
        self.blocks = set()
        add = self.blocks.add
        self._handle = self.emu.uc.hook_add(UC_HOOK_BLOCK, lambda uc, a, size, _: add(a),
                                            begin=TEXT[0], end=TEXT[1] - 1)
        self.emu.uc.ctl_flush_tb()
        return self

    def __exit__(self, *exc):
        self.emu.uc.hook_del(self._handle)
        self.emu.uc.ctl_flush_tb()


def run(chart: OrgChart, data: bytes) -> Tuple[object, Set[int]]:
    with Coverage(chart.emu) as cov:
        verdict = chart.open(data, paint=True, metafile=True, save=True)
    return verdict, cov.blocks


# ----- mutations ------------------------------------------------------------------


def _sections(tree: opx.OpxFile):
    """(section item, path) for every section."""
    def walk(item, path):
        for child in item.children:
            if child.is_section:
                p = path if child.id == opx.ROOT_START else path + [f"{child.id:04X}"]
                yield child, "/".join(p)
                yield from walk(child, p)
    yield from walk(tree.root, [])


def _payload(rng, length: Optional[int]) -> bytearray:
    n = length if length is not None else rng.choice([2, 4, 8, 16, 40, 64])
    data = bytearray(n) if rng.random() < 0.5 else bytearray(rng.getrandbits(8) for _ in range(n))
    if length is not None and n >= 2:
        data[0:2] = struct.pack("<H", n)  # fixed-size records start with their length
    return data


def mutate(rng: random.Random, data: bytes, corpus: List[bytes]) -> Tuple[bytes, str]:
    tree = opx.parse(data)
    records = [(item, path) for item, path in _records_with_paths(tree)]
    kind = rng.choice(["flip", "flip", "value", "value", "delete", "dup", "truncate", "extend", "splice",
                       "insert", "insert", "retype"])
    item, path = rng.choice(records)
    name = f"0x{item.id:04X} in {path}"
    parent = _parent(tree, item)
    if kind == "flip" and item.payload:
        i = rng.randrange(len(item.payload))
        bit = rng.randrange(8)
        item.payload[i] ^= 1 << bit
        what = f"flip bit {bit} of {name} offset {i}"
    elif kind == "value" and len(item.payload) >= 2:
        i = rng.randrange(len(item.payload) - 1)
        v = rng.choice(INTERESTING)
        item.payload[i:i + 2] = struct.pack("<H", v)
        what = f"set {name} offset {i} to u16 {v}"
    elif kind == "delete" and parent is not None:
        parent.children.remove(item)
        what = f"delete {name}"
    elif kind == "dup" and parent is not None:
        parent.children.insert(parent.children.index(item) + 1, copy.deepcopy(item))
        what = f"duplicate {name}"
    elif kind == "truncate" and item.payload:
        n = rng.randrange(len(item.payload))
        del item.payload[n:]
        what = f"truncate {name} to {n} bytes"
    elif kind == "extend":
        extra = rng.choice([1, 2, 4, 16])
        item.payload += bytes(rng.getrandbits(8) for _ in range(extra))
        what = f"extend {name} by {extra} bytes"
    elif kind == "splice" and corpus:
        other = opx.parse(rng.choice(corpus))
        donors = list(_records_with_paths(other))
        donor, donor_path = rng.choice(donors)
        targets = [s for s, p in _sections(tree) if p == donor_path]
        if not targets:
            return mutate(rng, data, corpus)
        target = rng.choice(targets)
        target.children.insert(rng.randrange(len(target.children) + 1), copy.deepcopy(donor))
        what = f"splice 0x{donor.id:04X} into {donor_path}"
    elif kind == "insert":
        rid = rng.choice(list(PROGRAM_ONLY))
        sections, length = PROGRAM_ONLY[rid]
        targets = [s for s, p in _sections(tree) if p.split("/")[-1] in sections]
        if not targets:
            return mutate(rng, data, corpus)
        target = rng.choice(targets)
        record = opx.Item(id=rid, offset=0, payload=_payload(rng, length))
        target.children.insert(rng.randrange(len(target.children) + 1), record)
        what = f"insert 0x{rid:04X} ({len(record.payload)} bytes) into {target.id:04X}"
    elif kind == "retype" and parent is not None:
        siblings = [c.id for c in parent.children if not c.is_section and c.id != item.id]
        if not siblings:
            return mutate(rng, data, corpus)
        new = rng.choice(siblings)
        what = f"change {name} to id 0x{new:04X}"
        item.id = new
    else:
        return mutate(rng, data, corpus)
    return opx.serialize(tree), what


def _parent(tree: opx.OpxFile, target: opx.Item):
    for item, _ in tree.root.walk():
        if any(child is target for child in item.children):
            return item
    return None


# ----- the search -----------------------------------------------------------------


def seeds(extra_dirs: List[str]) -> List[Tuple[str, bytes]]:
    paths = glob.glob(os.path.join(REPO_DIR, "Samples", "**", "*"), recursive=True)
    for d in extra_dirs:
        paths += glob.glob(os.path.join(d, "**", "*.opx"), recursive=True)
    out = []
    for p in sorted(paths):
        if p.lower().endswith((".opx", ".ops")):
            with open(p, "rb") as f:
                out.append((os.path.relpath(p, REPO_DIR), f.read()))
    return out


def search(outdir: str, seconds: float, seed: int, extra_dirs: List[str], log=print) -> List[dict]:
    rng = random.Random(seed)
    chart = OrgChart()
    covered: Set[int] = set()
    functions: Set[int] = set()
    corpus: List[Tuple[str, bytes]] = []
    for name, data in seeds(extra_dirs):
        _, blocks = run(chart, data)
        covered |= blocks
        corpus.append((name, data))
    functions = {disasm.function_start(b) for b in covered}
    log(f"seeds: {len(corpus)} charts, {len(covered)} blocks in {len(functions)} functions")
    os.makedirs(outdir, exist_ok=True)
    found: List[dict] = []
    end = time.time() + seconds
    runs = 0
    while time.time() < end:
        parent_name, parent = rng.choice(corpus)
        try:
            child, what = mutate(rng, parent, [d for _, d in corpus])
        except (opx.OpxError, ValueError, IndexError):
            continue
        verdict, blocks = run(chart, child)
        runs += 1
        new = blocks - covered
        if not new:
            continue
        covered |= blocks
        new_functions = sorted({disasm.function_start(b) for b in new} - functions)
        functions.update(new_functions)
        name = f"{len(found):04}.opx"
        with open(os.path.join(outdir, name), "wb") as f:
            f.write(child)
        entry = {"file": name, "parent": parent_name, "mutation": what, "verdict": str(verdict),
                 "shown": [m.replace("\n", " ") for m in verdict.shown], "new_blocks": len(new),
                 "new_functions": [f"0x{f:06X}" for f in new_functions]}
        found.append(entry)
        corpus.append((name, child))
        log(f"{name}: +{len(new)} blocks, +{len(new_functions)} functions  {what}  -> {verdict}")
    with open(os.path.join(outdir, "found.json"), "w") as f:
        json.dump({"runs": runs, "blocks": len(covered), "functions": len(functions), "found": found}, f, indent=2)
    log(f"{runs} runs, {len(found)} kept, {len(covered)} blocks in {len(functions)} functions")
    return found


def main(argv=None) -> int:
    ap = argparse.ArgumentParser(prog="orgharness.search", description=__doc__,
                                 formatter_class=argparse.RawDescriptionHelpFormatter)
    ap.add_argument("outdir")
    ap.add_argument("--seconds", type=float, default=300)
    ap.add_argument("--seed", type=int, default=1)
    ap.add_argument("--corpus", action="append", default=[], help="more charts to start from (a directory)")
    args = ap.parse_args(argv)
    search(args.outdir, args.seconds, args.seed, args.corpus)
    return 0


if __name__ == "__main__":
    sys.exit(main())
