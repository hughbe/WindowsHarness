"""Build charts of any shape, record by record, for layout experiments.

    data = trees.build([[[], []], []])          # a root with two children; the first has two of its own
    data = trees.build([[], []], texts={2: ["Name", "Title"]}, style=2)

A tree is the list of the root box's children, each child being the list of its own children. Boxes are numbered
in the order their groups are written: the root is 1, then each group's boxes in turn, depth first. `texts` maps a
box number to its lines (one string per field); boxes not named have empty fields. Every group gets layout style
`style` (a file style code, docs/format/layout-styles.md), or the one `styles` gives for its number: groups are numbered from 1 in
the order they are written, the root's children first, then depth first.

A child written "M" is a co-manager: a box's co-managers go in a group of style 34, and its other children hang
below them. A child written "A", or ("A", its children), is an assistant. A box's assistants go in a group of style 25 with a
silent position after them, numbered after the assistants, and the box's other children hang from the silent
position, as the program keeps them.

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
NORMAL, CO_MANAGER, ASSISTANT, SILENT = 0, 1, 2, 4  # box types (0x0051 offset 2)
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

    def assistant(child) -> bool:
        return child == "A" or isinstance(child, tuple) and child[:1] == ("A",)

    def group(kinds: List[int], parent_group: int, parent_box: int, assistants: int = 0):
        """Write a group of boxes of the given 0x0051 types; return its id and the boxes' numbers."""
        count["group"] += 1
        gid = count["group"]
        co = CO_MANAGER in kinds
        g41 = copy.deepcopy(group41)
        g41.payload[2:14] = bytearray(struct.pack("<HHhHHH", gid, gid, parent_group, parent_box, len(kinds), assistants))
        g41.payload[16] = 1 if co else 0  # a co-manager group: its silent position isn't written
        g42 = copy.deepcopy(group42)
        default = 25 if assistants else 34 if co else style
        g42.payload[12:16] = bytearray(struct.pack("<HH", *[(styles or {}).get(gid, default)] * 2))
        section = copy.deepcopy(boxes)
        section.children = []
        numbers = []
        for kind in kinds:
            count["box"] += 1
            numbers.append(count["box"])
            box = copy.deepcopy(template_box)
            next(c for c in box if c.id == 0x0050).payload = bytearray(struct.pack("<H", count["box"]))
            record = next(c for c in box if c.id == 0x0051)
            record.payload[2:4] = struct.pack("<H", kind)
            if kind in (ASSISTANT, SILENT):
                # As the program writes them: its own layout, with no gap above its joining line (offset 10) and
                # a silent position 180 × 180.
                layout = struct.pack("<10H", 20, 0, 0, 180, 36 if kind == ASSISTANT else 180, 0, 22, 22, 14, 22)
                at = next(k for k, c in enumerate(box) if c.id == 0x0092) + 1
                box.insert(at, opx.Item(id=0x0054, offset=0, payload=bytearray(layout)))
            if kind == SILENT:
                record.payload[10:14] = bytes(4)  # it joins no shared sizes
                record.payload[32:34] = struct.pack("<H", 0xFFFF)  # and has no template, so no fields
                box = [c for c in box if not (c.is_section and c.id == 0x4008)]
            holder = copy.deepcopy(boxes)
            holder.children = box
            if count["box"] in texts and kind != SILENT:
                _set_lines(holder, texts[count["box"]])
            section.children += holder.children
        out.extend([g41, g42, section, copy.deepcopy(lines)])
        return gid, numbers

    def emit(children: Tree, parent_group: int, parent_box: int) -> None:
        if not children:
            return
        if "M" in children:
            # Co-managers in a style 34 group; the other children hang below them, written with the first
            # co-manager as their parent (docs/format/structure.md).
            gid, numbers = group([CO_MANAGER] * children.count("M"), parent_group, parent_box)
            emit([c for c in children if c != "M"], gid, numbers[0])
            return
        helpers = [c for c in children if assistant(c)]
        others = [c for c in children if not assistant(c)]
        if helpers:
            # The assistants and a silent position after them, in a style 25 group; the parent's other children
            # hang from the silent position (docs/rendering/assistants-and-co-managers.md).
            gid, numbers = group([ASSISTANT] * len(helpers) + [SILENT], parent_group, parent_box, len(helpers) + 1)
            for child, number in zip(helpers, numbers):
                emit(list(child[1]) if isinstance(child, tuple) and len(child) > 1 else [], gid, number)
            emit(others, gid, numbers[-1])
            return
        gid, numbers = group([NORMAL] * len(children), parent_group, parent_box)
        for child, number in zip(children, numbers):
            emit(child, gid, number)

    emit(tree, 0, 1)
    groups.children = out
    return opx.serialize(chart)
