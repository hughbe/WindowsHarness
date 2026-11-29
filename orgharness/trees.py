"""Build charts of any shape, record by record, for layout experiments.

    data = trees.build([[[], []], []])          # a root with two children; the first has two of its own
    data = trees.build([[], []], texts={2: ["Name", "Title"]}, style=2)

A tree is the list of the root box's children, each child being the list of its own children. Boxes are numbered
in the order their groups are written: the root is 1, then each group's boxes in turn, depth first. `texts` maps a
box number to its lines (one string per field); boxes not named have empty fields. Every group gets layout style
`style` (a file style code, Notes.md §5.6), or the one `styles` gives for its number: groups are numbered from 1 in
the order they are written, the root's children first, then depth first.

The records are copied from a chart the program itself wrote (Samples/Generated/Structure/SubordinateOfSubordinate),
so everything but the tree comes from the program's own defaults.
"""

from __future__ import annotations

import copy
import os
import struct
from functools import lru_cache
from typing import Dict, List, Optional, Sequence, Union

from . import opx
from .binary import REPO_DIR

SOURCE = os.path.join(REPO_DIR, "Samples", "Generated", "Structure", "SubordinateOfSubordinate.opx")

Tree = List["Tree"]
Lines = Union[str, Sequence[str]]


@lru_cache(maxsize=1)
def _source() -> opx.OpxFile:
    with open(SOURCE, "rb") as f:
        return opx.parse(f.read())


def _groups(tree: opx.OpxFile):
    return next(s for s, _ in tree.root.walk() if s.is_section and s.id == 0x4006)


def _set_lines(box_section, lines: Lines) -> None:
    text = next(s for s in box_section.children if s.is_section and s.id == 0x4008)
    fields = [c for c in text.children if c.id == 0x0060]
    lines = [lines] if isinstance(lines, str) else list(lines)
    for k, field in enumerate(fields):
        field.payload = bytearray((lines[k] if k < len(lines) else "").encode("cp1252") + b"\0")


def build(tree: Tree, style: int = 0, texts: Optional[Dict[int, Lines]] = None,
          styles: Optional[Dict[int, int]] = None) -> bytes:
    texts = texts or {}
    chart = copy.deepcopy(_source())
    groups = _groups(chart)
    starts = [k for k, c in enumerate(groups.children) if c.id == 0x0041]
    root = groups.children[: starts[1]]
    group41, group42, boxes, lines = groups.children[starts[1] : starts[1] + 4]
    template_box = [c for c in boxes.children if c.id != 0x0088]  # one empty box, not selected

    out = copy.deepcopy(root)
    if 1 in texts:
        _set_lines(next(s for s in out if s.is_section and s.id == 0x4007), texts[1])
    count = {"box": 1, "group": 0}

    def emit(children: Tree, parent_group: int, parent_box: int) -> None:
        if not children:
            return
        count["group"] += 1
        gid = count["group"]
        g41 = copy.deepcopy(group41)
        g41.payload[2:12] = bytearray(struct.pack("<HHhHH", gid, gid, parent_group, parent_box, len(children)))
        g42 = copy.deepcopy(group42)
        g42.payload[12:16] = bytearray(struct.pack("<HH", *[(styles or {}).get(gid, style)] * 2))
        section = copy.deepcopy(boxes)
        section.children = []
        numbers = []
        for _ in children:
            count["box"] += 1
            numbers.append(count["box"])
            box = copy.deepcopy(template_box)
            next(c for c in box if c.id == 0x0050).payload = bytearray(struct.pack("<H", count["box"]))
            holder = copy.deepcopy(boxes)
            holder.children = box
            if count["box"] in texts:
                _set_lines(holder, texts[count["box"]])
            section.children += holder.children
        out.extend([g41, g42, section, copy.deepcopy(lines)])
        for child, number in zip(children, numbers):
            emit(child, gid, number)

    emit(tree, 0, 1)
    groups.children = out
    return opx.serialize(chart)
