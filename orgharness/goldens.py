"""Record how the program lays out charts, as golden data for a renderer of our own.

    python -m orgharness.goldens OUT.json [--trees N] [--styled N] [--jobs N]

For every sample chart (Samples/**/*.opx and *.ops) the program opens it and prints it, and the
outline of every box it draws is recorded in page view units (orgharness.scene). With --trees, N
random trees are first built record by record (orgharness.trees), opened and saved by the
program, and written to Samples/Generated/Trees, so they become samples too. With --styled, N random trees whose
groups each have one of this edition's layout styles (0, 2, 3, 4, 5 and 6) go to Samples/Generated/StyledTrees.

The output maps each sample's path (relative to Samples, with forward slashes) to:

    {"boxes": [[left, top, right, bottom, pen, brush], ...],  # drawn box outlines
     "lines": [[[x1, y1], [x2, y2], pen(, clip)], ...],     # straight segments; clip [l, t, r, b] when clipped
     "polygons": [[[x, y], ...], ...],                      # other filled shapes: shadows, arrowheads
     "polygon_brushes": [brush, ...],                       # in the order of "polygons"
     "texts": [[x, y, text, [face, height, weight, italic, underline, colour, align]], ...]}

where a pen is [style, width, colour] and a brush [style, colour] (colours as COLORREF 0x00BBGGRR), or null.

each list sorted, so a renderer's output can be compared as a set.

Charts the program refuses are left out. The whole chart is drawn, every page of it (app.WHOLE_CHART).
With --jobs, that many processes share the samples, each with its own copy of the program.
"""

from __future__ import annotations

import argparse
import glob
import json
import os
import random
import sys
from typing import Dict, List, Sequence

from . import trees
from .app import WHOLE_CHART, OrgChart
from .binary import REPO_DIR
from .scene import Scene

SAMPLES = os.path.join(REPO_DIR, "Samples")
TREES = os.path.join(SAMPLES, "Generated", "Trees")
STYLED = os.path.join(SAMPLES, "Generated", "StyledTrees")
STYLES = [0, 2, 3, 4, 5, 6]  # the group styles on this edition's Styles menu (file codes)

WORDS = ["Ann", "Bob", "Chief Executive", "Director of Finance", "Engineer", "Sales", "Marketing Lead",
         "Operations", "HR", "Product Manager", "Research", "Support", "QA", "Legal Counsel"]


def random_tree(rng: random.Random, depth: int = 0, max_depth: int = 3) -> list:
    if depth >= max_depth:
        return []
    count = rng.choice([0, 1, 2, 3, 4] if depth else [1, 2, 3, 4, 5])
    return [random_tree(rng, depth + 1, max_depth) for _ in range(count)]


def count_boxes(tree: list) -> int:
    return 1 + sum(count_boxes(child) for child in tree)


def count_groups(tree: list) -> int:
    return (1 if tree else 0) + sum(count_groups(child) for child in tree)


def random_trees(n: int, seed: int = 1, styled: bool = False):
    """The n random trees, in order: (k, tree, texts, styles). The same seed gives the same trees. styles maps each
    group's number (trees.build) to a style, or is empty."""
    rng = random.Random(seed)
    for k in range(n):
        tree = random_tree(rng, max_depth=rng.choice([2, 3]))
        texts = {}
        for number in range(1, count_boxes(tree) + 1):
            lines = rng.choice([0, 1, 1, 2, 2, 3])
            if lines:
                texts[number] = [rng.choice(WORDS) for _ in range(lines)]
        styles = {g: rng.choice(STYLES) for g in range(1, count_groups(tree) + 1)} if styled else {}
        yield k, tree, texts, styles


# (folder, file prefix, option, seed, styled)
KINDS = {"Trees": ("Tree", "--trees", 1, False), "StyledTrees": ("Styled", "--styled", 2, True)}


def make_trees(chart: OrgChart, n: int, kind: str = "Trees") -> List[str]:
    """Build n random trees, have the program save them, write them to Samples/Generated/<kind>, and list them
    in Samples/Generated/manifest.json."""
    prefix, _, seed, styled = KINDS[kind]
    folder = os.path.join(SAMPLES, "Generated", kind)
    os.makedirs(folder, exist_ok=True)
    written = []
    for k, tree, texts, styles in random_trees(n, seed, styled):
        verdict = chart.open(trees.build(tree, texts=texts, styles=styles), save=True)
        if not verdict.accepted:
            continue
        path = os.path.join(folder, f"{prefix}{k:02}.opx")
        with open(path, "wb") as f:
            f.write(verdict.saved)
        written.append(path)
    write_manifest(n, kind)
    return written


def write_manifest(n: int, kind: str = "Trees") -> None:
    """Replace the entries of one kind of tree in Samples/Generated/manifest.json with one for each file present."""
    prefix, option, seed, styled = KINDS[kind]
    manifest_path = os.path.join(SAMPLES, "Generated", "manifest.json")
    with open(manifest_path) as f:
        manifest = [m for m in json.load(f) if not m["name"].startswith(kind + "/")]
    for k, tree, texts, styles in random_trees(n, seed, styled):
        name = f"{kind}/{prefix}{k:02}"
        if not os.path.exists(os.path.join(SAMPLES, "Generated", name + ".opx")):
            continue  # the program refused it
        entry = {
            "name": name,
            "base": None,
            "note": f"random tree {k} of orgharness.goldens {option} {n} (seed {seed}), built record by record "
                    "by orgharness.trees and saved by the program",
            "tree": tree,
            "texts": {str(b): lines for b, lines in sorted(texts.items())},
        }
        if styles:
            entry["styles"] = {str(g): s for g, s in sorted(styles.items())}
        entry.update({"commands": [], "edits": [], "refused": [], "messages": [], "dialogs": [], "file": name + ".opx"})
        manifest.append(entry)
    with open(manifest_path, "w") as f:
        json.dump(sorted(manifest, key=lambda m: m["name"]), f, indent=2)


def _font(font: dict) -> list:
    face = font.get("face", b"")
    face = face.decode("cp1252", "replace") if isinstance(face, bytes) else str(face)
    return [face.rstrip("\0"), font.get("height", 0), font.get("weight", 400), int(bool(font.get("italic"))),
            int(bool(font.get("underline"))), font.get("colour", 0) & 0xFFFFFF, font.get("align", 0)]


def _pen(pen) -> list:
    return None if pen is None else [pen.get("style", 0), pen.get("width", 0), pen.get("colour", 0) & 0xFFFFFF]


def _brush(brush) -> list:
    return None if brush is None else [brush.get("style", 0), brush.get("colour", 0) & 0xFFFFFF]


def layout(chart: OrgChart, data: bytes) -> Dict[str, list]:
    """Everything the program prints, in page view units: the whole picture, not just the boxes, so a
    renderer can be held to drawing the same primitives with the same pens, brushes and fonts. It is
    the picture of the whole chart, every page of it, not just the first."""
    verdict = chart.open(data, metafile=True, area=WHOLE_CHART)
    if not verdict.accepted:
        return {}
    scene = Scene.of(verdict)
    key = lambda item: json.dumps(item)
    polygons = sorted(zip(([list(p) for p in poly] for poly in scene.polygons), map(_brush, scene.polygon_brushes),
                          map(_pen, scene.polygon_pens)), key=key)
    return {
        "boxes": sorted(([*b, _pen(p), _brush(r)] for b, p, r in zip(scene.boxes, scene.box_pens, scene.box_brushes)), key=key),
        "lines": sorted(([list(a), list(b), _pen(p)] + ([list(c)] if c else [])
                         for (a, b), p, c in zip(scene.lines, scene.line_pens, scene.line_clips)), key=key),
        "polygons": [p for p, _, _ in polygons],
        "polygon_brushes": [b for _, b, _ in polygons],
        "polygon_pens": [p for _, _, p in polygons],
        "round_rects": sorted(([*r, _brush(b)] for r, b in zip(scene.round_rects, scene.round_rect_brushes)), key=key),
        "arcs": sorted(([*a, _pen(p)] + ([list(c)] if c else []) for a, p, c in zip(scene.arcs, scene.arc_pens, scene.arc_clips)), key=key),
        "texts": sorted(([t.x, t.y, t.text, _font(t.font)] for t in scene.texts), key=key),
    }


def write(result: Dict[str, dict], f) -> None:
    """JSON with one drawn primitive per line, so a change to the goldens reads as a diff of what is drawn."""
    compact = lambda value: json.dumps(value, separators=(",", ":"))
    f.write("{\n")
    for n, path in enumerate(sorted(result)):
        f.write(f"{compact(path)}: {{\n")
        entry = result[path]
        for k, kind in enumerate(sorted(entry)):
            items = entry[kind]
            body = ",\n".join(compact(item) for item in items)
            f.write(f"  {compact(kind)}: [\n{body}\n  ]" if items else f"  {compact(kind)}: []")
            f.write(",\n" if k + 1 < len(entry) else "\n")
        f.write("}" + (",\n" if n + 1 < len(result) else "\n"))
    f.write("}\n")


def sample_paths() -> List[str]:
    found = glob.glob(os.path.join(SAMPLES, "**", "*"), recursive=True)
    return sorted(p for p in found if p.lower().endswith((".opx", ".ops")) and not p.rstrip(".opsx").endswith(tuple(f" {d}" for d in "0123456789")))


def _layouts(paths: Sequence[str], chart: OrgChart = None) -> Dict[str, dict]:
    chart = chart or OrgChart()
    result = {}
    for path in paths:
        with open(path, "rb") as f:
            data = f.read()
        entry = layout(chart, data)
        if entry:
            result[os.path.relpath(path, SAMPLES).replace(os.sep, "/")] = entry
    return result


def main(argv: Sequence[str] = None) -> int:
    ap = argparse.ArgumentParser(prog="orgharness.goldens", description=__doc__,
                                 formatter_class=argparse.RawDescriptionHelpFormatter)
    ap.add_argument("out")
    ap.add_argument("--trees", type=int, default=0)
    ap.add_argument("--styled", type=int, default=0)
    ap.add_argument("--jobs", type=int, default=1)
    args = ap.parse_args(argv)
    chart = OrgChart()
    if args.trees:
        print(f"{len(make_trees(chart, args.trees))} trees written to {os.path.relpath(TREES, REPO_DIR)}")
    if args.styled:
        print(f"{len(make_trees(chart, args.styled, 'StyledTrees'))} trees written to {os.path.relpath(STYLED, REPO_DIR)}")
    paths = sample_paths()
    if args.jobs > 1:
        import multiprocessing

        with multiprocessing.Pool(args.jobs) as pool:
            parts = pool.map(_layouts, [paths[k::args.jobs] for k in range(args.jobs)])
    else:
        parts = [_layouts(paths, chart)]
    result = {key: entry for part in parts for key, entry in part.items()}
    with open(args.out, "w") as f:
        write(result, f)
    print(f"{len(result)} charts written to {args.out}")
    return 0


if __name__ == "__main__":
    sys.exit(main())
