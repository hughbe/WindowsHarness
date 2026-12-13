"""Make sample charts by having the program edit and save them.

Each recipe starts from a sample, runs menu commands through orgharness.ui
(optionally answering dialogs), and saves with the program's own save code.
An `org` recipe instead has the program import a .ORG chart built by
orgharness.orgfile, and keeps that file beside the .opx it saves.
The files are what the 1995 program writes for each feature, so they
document the format and give the C# reader real files to test against.

    python -m orgharness.generate OUTDIR [--only NAME ...]

OUTDIR gets one .opx per recipe and manifest.json, which records what made
each file, the program's messages and which commands it refused.
"""

from __future__ import annotations

import argparse
import json
import os
import struct
import sys
from dataclasses import dataclass, field
from typing import Callable, Dict, List, Optional, Sequence

from . import mutate, opx, orgfile, trees
from .app import OrgChart
from .binary import REPO_DIR
from .emu import EmuError
from .ui import UI, CommandDisabled

SELECT_ALL = 1101
SELECT_LINES = 1109


@dataclass
class Recipe:
    name: str
    base: str  # path relative to the repository
    commands: Sequence  # menu command ids, or functions of the UI (mouse and tool steps)
    dialogs: Dict[str, Callable] = field(default_factory=dict)
    note: str = ""
    edits: Sequence[str] = ()  # mutate operations applied to the base before the program opens it
    tree: Optional[list] = None  # instead of a base: a tree built by orgharness.trees, with these texts
    texts: Optional[Dict[int, Sequence[str]]] = None
    org: Optional[dict] = None  # instead of a base: a .ORG chart to import, as orgfile.build's arguments
    # instead of a base: a text file to import, {"data", "ext" ("TXT" or "TAB"), "employee", "manager"}, the columns
    # dragged to the names in the matching dialog (both None to answer that the records don't name their managers)
    text: Optional[dict] = None


def _numbered(count, extra=None):
    """Texts "B1" to "Bn", as the harness's probe trees are labelled, with some replaced."""
    return {**{i: [f"B{i}"] for i in range(1, count + 1)}, **(extra or {})}


def _menu_recipes() -> List[Recipe]:
    lots = "Samples/Lots.opx"
    one = "Samples/Layout/OneBox.opx"
    out: List[Recipe] = []
    styles = {300: "2", 303: "5", 306: "23", 313: "22", 305: "25", 314: "26", 325: "28", 334: "40"}
    for ident, label in styles.items():
        out.append(Recipe(f"Style/Style{label}", lots, [SELECT_ALL, ident], note=f"Styles > {label}"))
    for n in range(1, 9):
        out.append(Recipe(f"Shadow/Shadow{n}", one, [SELECT_ALL, 1600 + n], note=f"Boxes > Shadow > {n}"))
    borders = BORDER_COMMANDS
    for n, ident in enumerate(borders, 1):
        out.append(Recipe(f"Border/Border{n}", one, [SELECT_ALL, ident], note=f"Boxes > Border Style > {n}"))
    for n, ident in enumerate(borders, 1):  # columns of every border, for where a column's line starts
        out.append(Recipe(f"Border/ColumnBorder{n}", lots, [SELECT_ALL, 300, ident],
                          note=f"Styles > 2, then Boxes > Border Style > {n}"))
    for ident, label in ((2101, "Solid"), (2102, "Dotted"), (2103, "Dashed")):
        out.append(Recipe(f"Border/BorderLine{label}", one, [SELECT_ALL, ident],
                          note=f"Boxes > Border Line Style > {label}"))
    for ident, label in ((1700, "None"), (1701, "Hairline"), (1702, "1pt"), (1704, "2pt"), (1706, "3pt"),
                         (1708, "4pt"), (1710, "5pt"), (1712, "6pt")):
        out.append(Recipe(f"Lines/Thickness{label}", lots, [SELECT_LINES, ident], note=f"Lines > Thickness > {label}"))
    for ident, label in ((1801, "Solid"), (1802, "Dotted"), (1803, "Dashed")):
        out.append(Recipe(f"Lines/Style{label}", lots, [SELECT_LINES, ident], note=f"Lines > Style > {label}"))
    for ident, label in ((407, "Left"), (408, "Right"), (409, "Center")):
        out.append(Recipe(f"Text/Align{label}", one, [SELECT_ALL, ident], note=f"Text > {label}"))
    for ident, label in ((902, "SizeToWindow"), (903, "Half"), (904, "Actual"), (912, "Double")):
        out.append(Recipe(f"View/{label}", lots, [ident], note=f"View > {label}"))
    return out


# The colour dialog's swatches (COLORMENU_CONTROL): two rows of nine. Swatch n of a recipe is row n // 8, column
# n % 8: the first eight columns hold the 16 colours of the standard palette, the top row's ninth is white (no recipe
# picks it) and the bottom row's ninth is "default", which isn't painted as a swatch. The control fits the grid to
# its size, so the cells are found where it paints them.
DEFAULT_SWATCH = (1, 8)


def swatch_grid(dialog):
    """The colour dialog's swatch grid as the control paints it, from the rectangles it fills after its background:
    the left of each column, the top of each row, and a swatch's size."""
    from . import user32

    emu = dialog.emu
    control = user32.GetDlgItem(emu, dialog.hwnd, 1023)
    start = len(emu.gdi_log)
    user32.send(emu, control, 0x000F, 0, 0)  # WM_PAINT
    fills = [args[0] for name, _, args, _ in emu.gdi_log[start:] if name == "FillRect"][1:]
    return sorted({r[0] for r in fills}), sorted({r[1] for r in fills}), fills[0][2] - fills[0][0]


def _pick(row: int, column: int):
    def script(dialog):
        lefts, tops, size = swatch_grid(dialog)
        dialog.click_at(1023, lefts[column] + size // 2, tops[row] + size // 2)
        dialog.ok()
    return script


def _colour_recipes() -> List[Recipe]:
    lots = "Samples/Lots.opx"
    one = "Samples/Layout/OneBox.opx"
    targets = [  # (name, menu command, selection command, base)
        ("Text", 404, SELECT_ALL, one),
        ("Box", 511, SELECT_ALL, one),
        ("Border", 513, SELECT_ALL, one),
        ("Line", 512, SELECT_LINES, lots),
        ("Background", 611, None, one),
    ]
    out = []
    for name, command, select, base in targets:
        commands = ([select] if select else []) + [command]
        for row in range(2):
            for column in range(8):
                out.append(Recipe(f"Colour/{name}{row * 8 + column:02}", base, commands,
                                  {"ColorDlgName": _pick(row, column)},
                                  note=f"{name} colour, swatch {row * 8 + column} (row {row}, column {column})"))
        out.append(Recipe(f"Colour/{name}Default", base, commands, {"ColorDlgName": _pick(*DEFAULT_SWATCH)},
                          note=f"{name} colour, the default swatch"))
    return out


def _font_recipes() -> List[Recipe]:
    one = "Samples/Layout/OneBox.opx"
    out = []

    def font(**choice):
        return {"CHOOSEFONT": lambda current: dict(choice)}

    for face in ("Arial", "Times New Roman", "Courier New", "Arial Narrow", "Wingdings", "Verdana"):
        out.append(Recipe(f"Font/Face{face.replace(' ', '')}", one, [SELECT_ALL, 401], font(face=face, points=12),
                          note=f"Text > Font: {face} 12"))
    for points in (6, 8, 10, 14, 18, 24, 36, 72):
        out.append(Recipe(f"Font/Size{points}", one, [SELECT_ALL, 401], font(face="Arial", points=points),
                          note=f"Text > Font: Arial {points}"))
    for label, style in (("Bold", dict(bold=True)), ("Italic", dict(italic=True)), ("Underline", dict(underline=True)),
                         ("Strikeout", dict(strikeout=True)), ("BoldItalic", dict(bold=True, italic=True))):
        out.append(Recipe(f"Font/Style{label}", one, [SELECT_ALL, 401], font(face="Arial", points=12, **style),
                          note=f"Text > Font: Arial 12 {label}"))
    return out


def _on_box(tool: int, index: int = 0):
    def step(ui):
        (x, y) = ui.box_centres()[index]
        ui.tool(tool)
        ui.click(ui.chart_window, x, y)
    step.__doc__ = f"tool {tool} on box {index}"
    return step


def _drag(tool: int, start, end):
    def step(ui):
        ui.actual_size()
        ui.tool(tool)
        ui.drag(ui.chart_window, start, end)
    step.__doc__ = f"tool {tool} drag {start}->{end}"
    return step


def _connect(first_edge: str, second_edge: str, pairs=((0, 1),)):
    """Connectors between boxes of the second row (sorted left to right)."""
    def step(ui):
        rects = ui.box_rects()
        top = min(r[1] for r in rects)
        row = sorted((r for r in rects if r[1] > top), key=lambda r: r[0]) or sorted(rects, key=lambda r: r[0])
        for a, b in pairs:
            ui.connect(row[a], row[b], first_edge, second_edge)
    step.__doc__ = f"connector {first_edge} to {second_edge} between boxes {pairs}"
    return step


def _connect_column(first_edge: str, second_edge: str, reverse: bool = False):
    """A connector between the first two boxes of a column: one above the other, their left edges lined up."""
    def step(ui):
        rects = ui.box_rects()
        lefts = {}
        for r in rects:
            lefts.setdefault(r[0], []).append(r)
        column = sorted(max((c for c in lefts.values() if len(c) > 1), key=len), key=lambda r: r[1])
        upper, lower = column[0], column[1]
        ui.connect(*((lower, upper) if reverse else (upper, lower)), first_edge, second_edge)
    step.__doc__ = f"connector {first_edge} to {second_edge} from the {'lower' if reverse else 'upper'} of two boxes in a column"
    return step


def _select_lowest():
    """The select tool on the lowest box (the bottom of the chart)."""
    def step(ui):
        x, y = max(ui.box_centres(), key=lambda c: (c[1], -c[0]))
        ui.tool(3001)
        ui.click(ui.chart_window, x, y)
    step.__doc__ = "select the lowest box"
    return step


def _on_lowest(tool: int):
    def step(ui):
        x, y = max(ui.box_centres(), key=lambda c: (c[1], -c[0]))
        ui.tool(tool)
        ui.click(ui.chart_window, x, y)
    step.__doc__ = f"tool {tool} on the lowest box"
    return step


def _on_top(tool: int):
    def step(ui):
        x, y = min(ui.box_centres(), key=lambda c: (c[1], c[0]))
        ui.tool(tool)
        ui.click(ui.chart_window, x, y)
    step.__doc__ = f"tool {tool} on the top box"
    return step


TOOLS = {3004: "Subordinate", 3005: "CoWorkerLeft", 3006: "CoWorkerRight", 3007: "Manager", 3008: "Assistant"}


def _structure_recipes() -> List[Recipe]:
    one = "Samples/Layout/OneBox.opx"
    lots = "Samples/Lots.opx"
    tree = "Samples/Generated/Trees/Tree00.opx"  # a group of two under one box
    out = [Recipe(f"Structure/{name}", one, [_on_box(tool)], note=f"the {name} tool on the box")
           for tool, name in TOOLS.items()]
    out += [
        Recipe("Structure/ThreeSubordinates", one, [_on_top(3004), _on_top(3004), _on_top(3004)],
               note="three subordinates under the top box"),
        Recipe("Structure/AssistantAndSubordinate", one, [_on_top(3008), _on_top(3004)],
               note="an assistant and a subordinate of the top box"),
        Recipe("Structure/SubordinateOfSubordinate", one, [_on_top(3004), _on_lowest(3004)],
               note="a subordinate of a subordinate"),
        Recipe("Structure/CoManagers", one, [_on_top(3004), _on_lowest(3005), _select_lowest(), 1106, 334],
               note="two co-workers, the group selected (Select > Group) and made co-managers (Styles > 40)"),
        # Drawn at actual size with the window scrolled to the page's top left (ui.actual_size), in window pixels.
        Recipe("Draw/LineStraight", one, [_drag(3009, (190, 300), (490, 300))], note="the straight line tool"),
        Recipe("Draw/LineDiagonal", one, [_drag(3010, (190, 300), (490, 450))], note="the diagonal line tool"),
        Recipe("Draw/LineShallow", one, [_drag(3010, (190, 300), (490, 302))],
               note="the diagonal line tool dragged 2 down: the line is made 10 tall"),
        Recipe("Draw/Rectangle", one, [_drag(3012, (190, 300), (490, 450))], note="the rectangle tool"),
        Recipe("Connector/BottomToBottom", lots, [_connect("bottom", "bottom")], note="a connector, bottom edge to bottom edge"),
        Recipe("Connector/TopToTop", lots, [_connect("top", "top")], note="a connector, top edge to top edge"),
        Recipe("Connector/TopToBottom", lots, [_connect("top", "bottom")], note="a connector, top edge to bottom edge"),
        Recipe("Connector/BottomToTop", lots, [_connect("bottom", "top")], note="a connector, bottom edge to top edge"),
        *[Recipe(f"Connector/{a.title()}To{b.title()}", lots, [_connect(a, b)], note=f"a connector, {a} side to {b} side")
          for a in ("left", "right") for b in ("left", "right", "top", "bottom") if a != b],
        # A connector between two sides of the same kind runs outward: left to left only
        # towards a box further left, right to right only towards a box further right.
        # The other direction is refused, and those two recipes record the refusal.
        Recipe("Connector/LeftToLeft", lots, [_connect("left", "left", pairs=((1, 0),))],
               note="a connector, left side to left side, from the right box to the left one"),
        Recipe("Connector/RightToRight", lots, [_connect("right", "right")],
               note="a connector, right side to right side, from the left box to the right one"),
        Recipe("Connector/LeftToLeftRefused", lots, [_connect("left", "left")],
               note="left side to left side towards a box further right: the program refuses it"),
        Recipe("Connector/RightToRightRefused", lots, [_connect("right", "right", pairs=((1, 0),))],
               note="right side to right side towards a box further left: the program refuses it"),
        *[Recipe(f"Connector/{a.title()}To{b.title()}", lots, [_connect(a, b)], note=f"a connector, {a} to {b} side")
          for a in ("top", "bottom") for b in ("left", "right")],
        *[Recipe(f"Connector/Column{a.title()}To{b.title()}", tree, [SELECT_ALL, 306, _connect_column(a, b)],
                 note=f"Styles > 23 (columns), then a connector from the upper box's {a} to the lower's {b}")
          for a in ("top", "bottom", "left", "right") for b in ("bottom", "left", "right")],
        # A drag to the lower box's top is refused ("Drag FROM the edge of one box TO the edge of another box");
        # a connector the other way round makes one.
        Recipe("Connector/ColumnUpBottomToTop", tree, [SELECT_ALL, 306, _connect_column("bottom", "top", reverse=True)],
               note="Styles > 23 (columns), then a connector from the lower box's bottom to the upper's top"),
        # The column sample with every group made an enclosed stack (style 19) or fours, and its connector's sides set.
        Recipe("Connector/EnclosedLeftToLeft", "Samples/Generated/Connector/ColumnTopToBottom.opx", [],
               edits=["set=0x0042#*:12:u16=19", "set=0x0042#*:14:u16=19", "set=0x0055#0:6:u16=1", "set=0x0055#0:12:u16=1"],
               note="the column connector sample's groups made style 19, its connector from the left of an enclosed box to the left of one enclosing a group"),
        Recipe("Connector/EnclosedBottomToLeft", "Samples/Generated/Connector/ColumnTopToBottom.opx", [],
               edits=["set=0x0042#*:12:u16=19", "set=0x0042#*:14:u16=19", "set=0x0055#0:6:u16=1", "set=0x0055#0:12:u16=4"],
               note="the column connector sample's groups made style 19, its connector from the bottom of a box enclosing a group to the left of an enclosed box above it"),
        Recipe("Style/FoursOuterColumnClearsSecondLine", "Samples/Generated/Connector/ColumnTopToBottom.opx", [],
               edits=["set=0x0042#*:12:u16=4", "set=0x0042#*:14:u16=4"],
               note="the column connector sample's groups made fours: a box right of the second line in the first row, its subtree reaching left, stands clear of that line down to where the first line runs"),
        Recipe("Connector/Two", lots, [_connect("bottom", "bottom"), _connect("top", "top")],
               note="two connectors between the same boxes"),
    ]
    return out


def _dib(width: int, height: int, bpp: int = 24) -> bytes:
    """A packed bitmap (CF_DIB) with a recognisable pattern: stripes of the colour table, or of red, green, blue."""
    import struct

    row = ((width * bpp + 31) // 32) * 4
    colours = {1: 2, 4: 16, 8: 256}.get(bpp, 0)
    header = struct.pack("<IiiHHIIiiII", 40, width, height, 1, bpp, 0, row * height, 2835, 2835, colours, 0)
    table = b"".join(bytes([(i * 37) % 256, (i * 91) % 256, (i * 151) % 256, 0]) for i in range(colours))
    pixels = bytearray()
    for y in range(height):
        line = bytearray(row)
        for x in range(width):
            index = (x * 3 // width) if bpp == 24 else (x * colours // width)
            if bpp == 24:
                line[3 * x:3 * x + 3] = (b"\x00\x00\xff", b"\x00\xff\x00", b"\xff\x00\x00")[index]
            elif bpp == 8:
                line[x] = index
            elif bpp == 4:
                line[x // 2] |= index << (4 if x % 2 == 0 else 0)
            elif index:
                line[x // 8] |= 0x80 >> (x % 8)
        pixels += line
    return header + table + bytes(pixels)


def _paste(width: int, height: int, bpp: int = 24):
    def step(ui):
        ui.set_clipboard(8, _dib(width, height, bpp))  # CF_DIB
        ui.command(205)  # Edit > Paste, with nothing selected
    step.__doc__ = f"paste a {width} x {height} {bpp}-bit bitmap"
    return step


def _arrow(end: int) -> str:
    return f"0e000000000000000{end}0000000000"  # 0x0094: cb 14, end, item 0


def _wrap_edits(tree: list, texts: Dict[int, Sequence[str]], fields: Sequence[tuple]) -> List[str]:
    """Edits that turn on wrapping (text-style property 6) for the given (box number, field index) pairs of a tree
    built by orgharness.trees: each field's own style record, picked by its place among the 0x0061 records."""
    tree_file = opx.parse(trees.build(tree, texts=dict(texts)))
    edits, k = [], 0

    def visit(node, box, field):
        nonlocal k
        for ch in node.children:
            if not ch.is_section and ch.id == 0x0050:
                box = struct.unpack_from("<H", ch.payload, 0)[0]
            elif not ch.is_section and ch.id == 0x0011:
                field = struct.unpack_from("<H", ch.payload, 0)[0]
            elif not ch.is_section and ch.id == 0x0061:
                if struct.unpack_from("<H", ch.payload, 0)[0] == 6 and node.id == 0x4010 and (box, field) in fields:
                    edits.append(f"set=0x0061#{k}:2:u32=1")
                k += 1
            if ch.is_section:
                box, field = visit(ch, box, field)
        return box, field

    visit(tree_file.root, None, None)
    return edits


BORDER_COMMANDS = [1500, 1502, 1506, 1542, 1562, 1582, 1501, 1504, 1508, 1524, 1526, 1528]  # Boxes > Border Style > 1-12


def _edited_recipes() -> List[Recipe]:
    """Records the menus can't make, added to a sample before the program opens and saves it."""
    line = "Samples/Generated/Draw/LineStraight.opx"
    connector = "Samples/Generated/Connector/BottomToBottom.opx"
    one = "Samples/Layout/OneBox.opx"
    out = []
    for name, ends in (("Start", [0]), ("End", [1]), ("Both", [0, 1])):
        out.append(Recipe(f"Arrow/Line{name}", line, [], edits=[f"insert=0x0083:0x0094:{_arrow(e)}" for e in reversed(ends)],
                          note=f"an arrowhead at {' and '.join(('the start', 'the end')[e] for e in ends)} of a drawn line"))
        out.append(Recipe(f"Arrow/Connector{name}", connector, [],
                          edits=[f"insert=0x0056#1:0x0094:{_arrow(e)}" for e in reversed(ends)],
                          note=f"an arrowhead at {' and '.join(('the start', 'the end')[e] for e in ends)} of a connector"))
    # A line shadow (0x0093, which no menu sets on a line) under an arrowhead: 3 down and 2 right, colours 11 22 33
    # and 44 55 66; a drop, a block and a raised frame
    for kind, label in ((1, "Drop"), (2, "Block"), (7, "Frame")):
        shadow = struct.pack("<HHhh", 16, kind, 3, 2).hex() + "1122330044556600"
        out.append(Recipe(f"Arrow/LineShadow{label}", line, [],
                          edits=[f"insert=0x0083:0x0094:{_arrow(1)}", f"insert=0x0083:0x0093:{shadow}"],
                          note=f"an arrowhead at the end of a drawn line with a {label.lower()} line shadow"))
        out.append(Recipe(f"Arrow/ConnectorShadow{label}", connector, [],
                          edits=[f"insert=0x0056#1:0x0094:{_arrow(1)}", f"insert=0x0056#1:0x0093:{shadow}"],
                          note=f"an arrowhead at the end of a connector with a {label.lower()} line shadow"))
    # An anchor (0x0097, which Microsoft's edition has no command for) on a drawn shape: centred on the box + offsets
    for name, base, dx, dy in (("AnchoredRectangle", "Samples/Generated/Draw/Rectangle.opx", 100, 50),
                               ("AnchoredLine", "Samples/Generated/Draw/LineDiagonal.opx", -251, 31)):
        anchor = struct.pack("<HHHiiii", 22, 0, 1, dx, dy, 140, 134)[:22].hex()
        out.append(Recipe(f"Draw/{name}", base, [], edits=[f"insert=0x0083:0x0097:{anchor}"],
                          note=f"the shape anchored to the box, its centre {dx}, {dy} from the box's"))
    # A diagonal line under 10 tall: the loader (0x44803B) and the mouse (0x448F0C) both make it 10
    out.append(Recipe("Draw/LineThin", "Samples/Generated/Draw/LineDiagonal.opx", [], edits=["set=0x0083#0:16:u32=303"],
                      note="a diagonal line stored 3 tall, saved 10 tall"))
    # Wrapping fields (text-style property 6, which no menu sets in this edition), on trees built record by record
    quick = "The quick brown fox jumps over"
    for name, tree, texts, fields, note in (
            ("WrapAlone", [], {1: [quick, "Title"]}, {(1, 0)}, "a box alone wraps a word to a line"),
            ("WrapBesideWide", [[], []], {2: [quick, "Title"], 3: ["Sibling of 180ish"]}, {(2, 0)},
             "a box wraps to the width it shares with a wider sibling"),
            ("WrapEmpty", [[]], {1: ["", "Title"], 2: ["Name"]}, {(1, 0)}, "an empty wrapping field still takes a line"),
            ("WrapRounded", [[], []], {2: [quick, "Title"], 3: ["Sibling of 180ish"]}, {(2, 0)},
             "a rounded box wraps, grows again from its wrapped height, and wraps within its natural insets"),
            ("WrapOctagonRoot", [[], []], {1: [quick, "Boss"], 2: ["Kid"], 3: ["Other kid"]}, {(1, 0)},
             "an octagonal root that sets its level's width wraps at its own text width, and is widened by its growth"),
            ("WrapRoundedRoot", [[], []], {1: ["a b c d e f", "Boss"], 2: ["Kid"], 3: ["Other kid"]}, {(1, 0)},
             "a rounded root under wider children wraps at the width it shares with them")):
        edits = _wrap_edits(tree, texts, fields)
        if name in ("WrapRounded", "WrapRoundedRoot"):
            edits.append("set=0x0053#*:4:u16=1")
        elif name == "WrapOctagonRoot":
            edits.append("set=0x0053#*:4:u16=2")
        out.append(Recipe(f"Text/{name}", None, [], edits=edits, tree=tree, texts=texts, note=note))
    # Wrapping fields on a line of several: each wraps within its own share, the others at the line's top
    for name, program, texts, fields, note in (
            ("WrapInRow", "0401000101060102060103060000", {1: [quick, "Title"]}, {(1, 0)},
             "a wrapping name beside a title on one line: it wraps within its half, the title at the line's top"),
            ("WrapInRowSecond", "0401010100060102060103060000", {1: [quick, "Title"]}, {(1, 0)},
             "the same with the wrapping field second"),
            ("WrapInRowOverRow", "04010001010601020600000000", {1: [quick, "Title", "Comment here"]}, {(1, 0)},
             "a wrapping name beside a title, over a comment: the comment below the name's last line"),
            ("WrapInRowBoth", "0401000101060102060103060000", {1: [quick, "Title is long one"]}, {(1, 0), (1, 1)},
             "two wrapping fields on one line, each within its half"),
            ("WrapInRowOfThree", "0401000101010206010306000000", {1: [quick, "Title", "Comm"]}, {(1, 0)},
             "a wrapping name on a line of three")):
        out.append(Recipe(f"Text/{name}", None, [], edits=_wrap_edits([], texts, fields)
                          + ["truncate=0x0023#*:10", f"extend=0x0023#*:{program}"], tree=[], texts=texts, note=note))
    # Trailing spaces don't count in a field's width and aren't drawn (docs/rendering/text.md#which-lines-a-box-has)
    out.append(Recipe("Text/TrailingSpaces", None, [], tree=[[], []],
                      texts={1: ["Box "], 2: ["Bo x  "], 3: ["Box two  ", "VP "]},
                      note="fields with trailing spaces: sized and drawn without them"))
    # Several fields on one template line (no menu edits templates in this edition): the master template's
    # instructions rewritten in place, padded to the same length
    for name, instructions, note in (("TwoFieldsOnALine", "0401000101060102060103060000", "Name and Title on one line"),
                                     ("ThreeFieldsOnALine", "0401000101010206010306000000", "Name, Title and Comment1 on one line")):
        out.append(Recipe(f"Text/{name}", one, [], edits=[f"set=0x0023#0:10:hex={instructions}"], note=note))
    # Lines inside boxes, template opcodes 02 (a vertical line after a field) and 03 (a horizontal line under its row),
    # with operand 01 kept inside the insets and 00 run to the border (no command makes them in this edition): every
    # template's instructions replaced (docs/rendering/drawing.md#lines-inside-boxes)
    for name, program, shape, note in (
            ("HorizontalInset", "0401000301060101060102060000", 0, "a line under the name, inside the insets"),
            ("HorizontalFull", "0401000300060101060102060000", 0, "a line under the name, to the border"),
            ("HorizontalMiddle", "0401000601010301060102060000", 0, "a line under the second of three rows, inside the insets"),
            ("HorizontalTwo", "040100030106010103010601020600", 0, "lines under the first two of three rows, inside the insets"),
            ("HorizontalLast", "0401000601010301060000", 0, "a line under the last row, inside the insets: the program keeps its room but doesn't draw it, and saves the template without it"),
            ("HorizontalLastFull", "0401000601010300060000", 0, "a line under the last row, to the border: the program keeps its room but doesn't draw it, and saves the template without it"),
            ("VerticalUneven", "040100020101010601020600", 0, "a line between the name and the title, a row of two over a row of one: the program ignores it, and saves the template without it"),
            ("VerticalOneRow", "04010002010101060000", 0, "a line between the name and the title on the only row, inside the insets"),
            ("VerticalOneRowFull", "04010002000101060000", 0, "a line between the name and the title on the only row, to the border"),
            ("VerticalTable", "04010002010101060102020101030600", 0, "two rows of two fields, a line after the first of each, inside the insets"),
            ("VerticalTableFull", "04010002000101060102020001030600", 0, "two rows of two fields, a line after the first of each, to the border"),
            ("VerticalTableFirstRow", "04010002010101060102010306000000", 0, "two rows of two fields, a line after the first field of the first row only"),
            ("VerticalTableLastField", "04010001010201060102010302010600", 0, "two rows of two fields, a line after the last field of each"),
            ("Grid", "040100020003000101030006010202000103060000", 0, "two rows of two fields, lines after the first of each and under the first row, to the border"),
            ("GridInset", "040100020103010101030106010202010103060000", 0, "two rows of two fields, lines after the first of each and under the first row, inside the insets"),
            ("HorizontalFullRounded", "0401000300060101060102060000", 1, "a line under the name to the border of a rounded box"),
            ("HorizontalFullOctagon", "0401000300060101060102060000", 2, "a line under the name to the border of an octagonal box"),
            ("VerticalTableFullRounded", "04010002000101060102020001030600", 1, "two rows of two fields, lines to the border of a rounded box"),
            ("VerticalTableFullOctagon", "04010002000101060102020001030600", 2, "two rows of two fields, lines to the border of an octagonal box"),
            ("HorizontalFullThick", "0401000300060101060102060000", 3, "a line under the name to the border of a box with a thick border"),
            ("VerticalTableFullThick", "04010002000101060102020001030600", 3, "two rows of two fields, lines to the border of a box with a thick border")):
        edits = ["truncate=0x0023#*:10", f"extend=0x0023#*:{program}"]
        edits += ["set=0x0053#*:4:u16=%d" % shape] if shape in (1, 2) else ["set=0x0053#*:2:u16=4"] if shape == 3 else []
        out.append(Recipe(f"Text/LinesInside{name}", None, [], edits=edits, tree=[[]],
                          texts={1: ["Anna Smith", "Chief", "Note", "Room 4"], 2: ["Bo", "Vice President", "x", "Annex"]}, note=note))
    shadow = ["set=0x0092#*:2:u16=1", "set=0x0092#*:4:i16=6", "set=0x0092#*:6:i16=6"]
    for name, program, edits, texts, note in (
            ("HorizontalAfterEmptyField", "0401000101030106010206000000", [], ["Anna Smith", "", "Note"],
             "a line after an empty field on the name's row, inside the insets: it lies along the row's top"),
            ("HorizontalEmptyRows", "0401000301060101030106010203010601030600", [], ["Anna Smith", "", "", ""],
             "lines under the name and two empty rows below it: each is drawn 4 below the last, the box measured for the first"),
            ("HorizontalOneRow", "04010003010600", [], ["Anna Smith"],
             "a line under the only row, inside the insets: drawn, the frame having one line"),
            ("HorizontalShadow", "0401000301060101060102060000", shadow, ["Anna Smith", "Chief", "Note"],
             "a line under the name of a box with a drop shadow: its clip takes in the shadow"),
            ("HorizontalInsetRounded", "0401000301060101060102060000", ["set=0x0053#*:4:u16=1"], ["Anna Smith", "Chief", "Note"],
             "a line under the name of a rounded box, inside the insets but not the shape's"),
            ("VerticalTableInsetOctagon", "04010002010101060102020101030600", ["set=0x0053#*:4:u16=2"], ["Anna Smith", "Chief", "Note", "Room 4"],
             "two rows of two fields in an octagonal box, lines after the first of each inside the insets but not the shape's")):
        out.append(Recipe(f"Text/LinesInside{name}", None, [], edits=["truncate=0x0023#*:10", f"extend=0x0023#*:{program}"] + edits,
                          tree=[[]], texts={1: texts, 2: ["Bo", "Vice President", "x", "Annex"]}, note=note))
    four = ["Anna Smith", "Chief", "Note", "Room 4"]
    for name, program, tree, edits, texts, note in (
            ("VerticalOverEmptyRow", "04010001010201060102060000", [[]], [], {1: ["Anna Smith", "Chief", ""], 2: ["Bo", "Vice President", ""]},
             "a line after the title on a row of two over a row whose only field is empty: the rows hold different numbers of fields, so no line and no gap"),
            ("Stacked", "0401000301060101030006010206000000", [[]],
             ["set=0x0042#*:12:u16=2", "set=0x0042#0:12:u16=9", "set=0x0042#1:12:u16=9", "set=0x0053#*:2:u16=14"],
             {1: four, 2: four}, "lines under the name, inside the insets, and the title, to the border, in style 9 stacked boxes with 8-wide borders: they lie inside the border though it isn't drawn"),
            ("TextList", "0401000301060101030006010206000000", [[], []],
             ["set=0x0042#*:12:u16=0", "set=0x0042#1:12:u16=5", "set=0x0053#*:2:u16=14"],
             {1: four, 2: four, 3: four}, "the same lines in a text list's boxes with 8-wide borders: placed from a rectangle 1 wider each side and 1 lower than the list box's"),
            ("Encloser", "0401000201010106010202010103060000", [[[]]],
             ["set=0x0042#*:12:u16=2", "set=0x0042#0:12:u16=0", "set=0x0042#2:12:u16=19"],
             {1: four, 2: four, 3: four}, "lines after the name and comment in rows of two, in a box enclosing a style 19 group: clipped to the box's own part"),
            ("OverwrittenRoom", "010003000604010106050102060103060000", [], [], {1: ["Boss", "VP", "Note", ""]},
             "a line under the name, above the frame, and the last field on a line below it: the program overwrites the name's room with 0, so the frame isn't moved down"),
            ("VerticalOutsideGaps", "0405010002000101020001020200010302000600", [], [], {1: ["Anna", "Chief", "Note", "Room 4"]},
             "lines after four fields on a line outside the frame: the first two have gaps of 1 and 0, the last two keep their gaps of 4"),
            ("VerticalAloneOutside", "010002000604010106010206000000", [], [], {1: ["Anna Smith", "Chief", "Note"]},
             "a line after the name, alone on its line above the frame: 1 right of the box's rectangle"),
            ("EmptyFrame", "010003000604010103010601020300060103060000", [[]], [], {1: ["Boss", "", "", ""], 2: ["Kid", "", "", ""]},
             "lines under the frame's rows, all empty: the frame counts 9 tall, as with no rows"),
            ("DrawnFrameBelowEmptyRow", "0401010301060100060501020103060000", [[]], [], {1: ["Boss", "", "Note", "Room"], 2: ["Kid", "", "Note", "Room"]},
             "a line under an empty row in the frame, the second marker on a later line: the program draws the frame, the line below it and the stem 4 lower than it lays the box out"),
            ("TextListMarkerMidLine", "0100020004010102000605010206000000", [[], []],
             ["set=0x0042#*:12:u16=0", "set=0x0042#1:12:u16=5"], {1: four, 2: four, 3: four},
             "a text list whose first marker follows the name on its line: the whole line shows, and both its lines after fields are drawn with their gaps")):
        out.append(Recipe(f"Text/LinesInside{name}", None, [], edits=["truncate=0x0023#*:10", f"extend=0x0023#*:{program}"] + edits,
                          tree=tree, texts=texts, note=note))
    out.append(Recipe("Text/EmptyFieldKeepsItsShare", None, [], edits=["truncate=0x0023#*:10", "extend=0x0023#*:0401000101010206010306000000"],
                      tree=[], texts={1: ["Anna Smith", "", "Note", "Room 4"]},
                      note="three fields on a line, the middle one empty: it takes no height but keeps its share, so Note stays in the third"))
    out.append(Recipe("Text/NarrowText", None, [], edits=[], tree=[], texts={1: ["x"]},
                      note="a box holding only an x: its text is measured 18 wide"))
    out.append(Recipe("Shape/OctagonNarrowText", None, [], edits=["set=0x0053#*:4:u16=2"], tree=[], texts={1: ["x"]},
                      note="an octagonal box with only an x: its text is measured at least 18 wide"))
    out.append(Recipe("Text/FieldsSpread", None, [], edits=["set=0x0023#0:10:hex=0401000101060102060103060000"],
                      tree=[], texts={1: ["A", "Bee", "A much wider comment line", "x"]},
                      note="two short fields on a line of a box made wide by another line: their shares fill it"))
    # The template markers 04 and 05 (no menu edits templates in this edition): every template's instructions
    # replaced, so the lines before 04 stand above the box's frame and those from 05 on below it
    # (docs/rendering/text.md#lines-outside-the-markers)
    def markers(program: str) -> List[str]:
        return ["truncate=0x0023#*:10", f"extend=0x0023#*:{program}"]

    frame = markers("010006040101060501020601030600")  # Name / 04 Title / 05 Comment1 / Comment2
    above = markers("0100060401010601020601030600")  # Name / 04 Title / Comment1 / Comment2
    first = markers("040100060501010601020601030600")  # 04 Name / 05 Title / Comment1 / Comment2
    for name, base, tree, texts, edits, note in (
            ("Text/MarkersFrame", None, [[], []],
             {1: ["Boss", "Chief", "Notes"], 2: ["Kid", "VP", "A"], 3: ["Other", "VP", "B"]}, frame,
             "Name above each box's frame, Title in it, the comments below: the stem leaves from the frame"),
            ("Style/MarkersPairsMeetHighestMiddle", None, [[], []], {1: ["Boss", "VP"], 2: ["Left", "VP"], 3: ["", "VP"]},
             above + ["set=0x0042#1:12:u16=3", "set=0x0042#1:14:u16=3"],
             "pairs whose left box has a line above its frame and the right none: the line meets both at the higher middle"),
            ("Style/MarkersColumnPassesLinesBelow", None, [[], []],
             {1: ["Boss", "VP", "Note", "More"], 2: ["Kid", "T"], 3: ["Other", "T"]}, frame + ["set=0x0042#1:12:u16=2"],
             "a column under a box with two lines below its frame: its line starts below them"),
            ("Style/MarkersOrgPlus16StartsAtFrame", None, [[], []],
             {1: ["Boss", "VP", "Note"], 2: ["Kid", "T"], 3: ["Other", "T"]}, frame + ["set=0x0042#1:12:u16=16"],
             "style 16 under a box whose second line below its frame is empty: its line starts at the frame"),
            ("Style/MarkersStemAfterSideColumn", None, [[[], []], [[], []], [[], []]],
             {**{i: [f"B{i}", "T"] for i in range(1, 11)}, 3: ["B3"]},
             markers("0100060501010601020601030600") + ["set=0x0042#2:12:u16=2", "set=0x0042#2:14:u16=2"],
             "a row whose first box has a column below it: the line below every box after it starts below that box's lines under its frame"),
            ("Style/MarkersPairsHangFromOwnBox", None, [[], [[], []], [], []],
             {**{i: [f"B{i}", ""] for i in range(1, 9)}, 2: ["B2", "T"]},
             markers("0100060501010601020601030600") + ["set=0x0042#1:12:u16=3", "set=0x0042#1:14:u16=3"],
             "pairs whose first box has a line below its frame: the second box's row hangs from that box's own frame"),
            ("Style/MarkersRowPackedFromJoiningLine", None, [[[[], []]], [[[], []], []]],
             {**{i: [f"N{i}"] for i in range(1, 14)}, 7: ["N7", "T", "C"]}, markers("0100060501010601020601030600"),
             "a row hung below its parent's lower sibling, its joining line above the bottom of a box beside it at the same level: packed clear of that box"),
            ("Style/MarkersRowPackedToRunBottom", None, [[[[], []]], [[[], []], []]],
             {**{i: [f"N{i}"] for i in range(1, 14)}, 7: ["N7", "T", "C", "D"], 5: ["N5", "T"]},
             markers("0100060501010601020601030600"),
             "a row whose joining line is below a box beside it, but above the bottom of that box's row: packed clear of the box"),
            ("Style/MarkersEncloserGivesOrdinaryWidth", None, [[[], []], []],
             {1: ["Box 1", "VP", "C"], 2: ["B2", ""], 3: ["Box 3", "VP", "C"], 4: ["Box 4", "VP", "C"], 5: ["Box 5", "VP", "C"]},
             markers("010006040101060501020600") + ["set=0x0042#2:12:u16=19", "set=0x0042#2:14:u16=19"],
             "a box enclosing a group, nothing between its markers: drawn as an empty box, it widens the root only as an ordinary box"),
            ("Connector/MarkersHeadsSwapped", "Samples/Generated/Arrow/ConnectorStart.opx", None, None, frame,
             "the arrowhead sample with markers that leave its start box's bottom the lower: the head goes to the other box"),
            ("Connector/MarkersRoundAbove", "Samples/Generated/Connector/LeftToRight.opx", None, None, above,
             "the left-to-right connector sample with markers that leave its end box the higher: the route goes round above"),
            ("Draw/MarkersAnchoredLine", "Samples/Generated/Draw/AnchoredLine.opx", None, None, first,
             "the anchored line sample with lines below its box's frame: the line follows the whole box"),
            ("Text/MarkersFourFieldsOutside", None, [], {1: ["Widermm", "Narrowishx", "Comment1", "iiiimm"]},
             markers("0405010001010102010306000000"),
             "four fields on a line below an empty frame: gaps of 1, 0, 1 after them, the outer shares take the insets"),
            ("Text/MarkersThreeFieldsOutside", None, [], {1: ["Name", "Title", "Comment1", "Comment2"]},
             markers("0405010001010102060103060000"),
             "three fields on a line below an empty frame: a gap after the first only"),
            ("Text/MarkersFieldAboveFieldsInFrame", None, [], {1: ["a", "abcx", "Comment1mm", "Comment1"]},
             markers("01000604010101020103060500"),
             "a field above the frame and three in it: the frame's line keeps its gaps"),
            ("Text/MarkersWrapOutside", "Samples/Generated/Text/WrapOctagonRoot.opx", None, None, above,
             "the wrapping octagon sample with its name above the frame: it wraps across the box, the octagon fits the frame"),
            ("Text/MarkersSecondLineFirst", None, [[], []], {1: ["Frances Long-Name", "VP"], 2: ["Box 2", "VP"], 3: ["Box 3", "VP"]},
             markers("050100060401010601020601030600"),
             "05 on the name's line, 04 on the title's after it: every line is below the frame, which is drawn upside down, from the title's line up to the name's"),
            ("Style/MarkersSecondLineFirstTextList", None, [[], []], {1: ["Frances Long-Name", "VP"], 2: ["Box 2", "VP"], 3: ["Box 3", "VP"]},
             markers("050100060401010601020601030600") + ["set=0x0042#*:12:u16=18"],
             "the same template in a text list: nothing shows, the list ending at 05's line before 04's"),
            ("Style/MarkersChainLinksWholeMiddle", "Samples/Generated/Style/Assistants24.opx", None, None, first,
             "a chain of assistants with lines below their frames: the links meet each box's whole middle")):
        out.append(Recipe(name, base, [], edits=list(edits), tree=tree, texts=texts, note=note))
    # The Org Plus column styles, greyed out on this edition's Styles menu but laid out: every group set by edit
    # (0x0042 offset 12) on a root with four children, the first two with two of their own
    tree = [[[], []], [[], []], [], []]
    texts = {i: [f"Box {i}", "T"] for i in range(1, 10)}
    for style, extra, label, note in (
            (12, [], "12", "a column right of a line hung from under the parent's centre"),
            (16, [], "16", "a column left of a line from the parent's right side"),
            (22, [], "22", "a column left of a line hung from under the parent's centre"),
            (16, ["set=0x0053#*:2:u16=0"], "16NoBorder", "style 16 under boxes without borders: the line stays where style 2 has it"),
            (16, ["set=0x0053#*:4:u16=1"], "16Rounded", "style 16 under rounded boxes: the line is width / 8 in from the right, the corner being larger"),
            (12, ["set=0x0053#*:2:u16=0"], "12NoBorder", "style 12 under boxes without borders: the hung lines clear those below by the gap, not the near gap"),
            (22, ["set=0x0053#*:2:u16=22"], "22DoubleBorder", "style 22 under a 4 + 2 + 2 double border: the hung lines clear those below by the gap, not the near gap"),
            (12, ["set=0x0056#*:4:u16=8"], "12Pen8", "style 12 with 8-wide lines: what the lines reach, and the space kept beyond them, grow with the pen"),
            (16, ["set=0x0056#*:4:u16=8"], "16Pen8", "style 16 with 8-wide lines: the mirrored lines reach half the pen further"),
            (8, [], "8", "rows of four hung from a trunk down from the parent's centre, two boxes either side"),
            (15, [], "15", "pairs hung from a trunk, each pair from a joining line of its own"),
            (15, ["set=0x0053#*:2:u16=0"], "15NoBorder", "style 15 without borders: each later row's line is the vertical gap + o/2 below the row above"),
            (18, [], "18", "a text list hung left of its line: style 5 mirrored"),
            (1, [], "1", "staggered rows: the second and fourth boxes a level lower, each lower box's drop the near gap from the boxes beside it"),
            (2, ["set=0x0042#1:12:u16=1"], "1Columns", "a staggered row over columns: the outline reaches a box's width left of the first column line's mirror image"),
            (19, [], "19", "stacked inside the parent's box: the top-level group framed as a stack, each child's own children inside its box below a hairline"),
            (19, ["set=0x0042#1:12:u16=0"], "19UnderRow", "a row whose first two boxes enclose their children: each widened to its stack and the row's line meeting it at the top"),
            (19, ["set=0x0053#*:4:u16=1"], "19Rounded", "style 19 under rounded boxes: a box enclosing others is drawn as a rectangle"),
            (19, ["set=0x0092#*:2:u16=1", "set=0x0092#*:4:i16=-6", "set=0x0092#*:6:i16=-6"], "19Shadow",
             "style 19 with shadows up and left: the frame takes the first box's shadow and stands its room lower"),
            (6, ["set=0x0053#*:2:u16=22"], "6DoubleBorder", "stacks under a 4 + 2 + 2 double border: the frames are drawn double, a whole border width from the boxes"),
            (7, [], "7", "stacks left of a column's line, joined halfway down the frame; the boxes' rectangles lined up"),
            (9, [], "9", "stacks right of a column's line, joined halfway down the frame; the boxes' rectangles lined up"),
            (2, ["set=0x0042#1:12:u16=9"], "9Columns", "a style 9 stack whose boxes have columns below: the boxes stand as near the line as a column's would")):
        out.append(Recipe(f"Style/OrgPlus{label}", None, [], edits=[f"set=0x0042#*:12:u16={style}"] + extra,
                          tree=tree, texts=texts, note=note))
    out.append(Recipe("Style/TextListNoBorder", None, [], edits=["set=0x0042#*:12:u16=5", "set=0x0053#*:2:u16=0"],
                      tree=tree, texts=texts, note="a text list whose boxes have no border: placed as if they had the default one"))
    # A stacked box over narrower groups counts narrower in its frame, and a frame's shadow counts in the stack's reach
    # (docs/rendering/lists-and-stacks.md#across)
    long = "Frances Long-Name"
    out.append(Recipe("Style/OrgPlus6OverNarrowStack", None, [], tree=[[[]]], texts={1: ["Bo"], 2: [long], 3: ["x"]},
                      edits=["set=0x0042#*:12:u16=6", "set=0x0042#0:12:u16=0", "set=0x0053#*:2:u16=4"],
                      note="a stack of one box over a narrower stack, under a double border: its frame is half the whole width nearer"))
    out.append(Recipe("Style/OrgPlus6ShadowedOverStack", None, [], tree=[[], []], texts={1: [long], 2: ["x"], 3: ["y"]},
                      edits=["set=0x0042#*:12:u16=6", "set=0x0092#*:2:u16=1", "set=0x0092#*:4:i16=5", "set=0x0092#*:6:i16=-3"],
                      note="top-level stacks with a drop shadow 3 left and 5 down: the frame narrows by the shadow and reaches below the inner frame's shadow"))
    out.append(Recipe("Style/OrgPlus6ShadowedNested", None, [], tree=[[[]], []], texts={1: [long], 2: [long], 3: ["x"], 4: [long]},
                      edits=["set=0x0042#*:12:u16=6", "set=0x0092#*:2:u16=1", "set=0x0092#*:6:i16=8"],
                      note="stacks in stacks with a drop shadow 8 right: each parent stands over its stack's frame and shadow"))
    # A narrow stacked box over a column: the frame keeps clear of the column's line (docs/rendering/lists-and-stacks.md#exceptions)
    for style, border, tree, label in ((6, 13, [[[]]], "6NarrowOverColumnThickBorder"), (6, 22, [[[]]], "6NarrowOverColumnDoubleBorder"),
                                       (6, 13, [[[], []]], "6NarrowOverLongerColumn"), (7, 13, [[[]]], "7NarrowOverColumnThickBorder"),
                                       (9, 22, [[[]]], "9NarrowOverColumnDoubleBorder")):
        out.append(Recipe(f"Style/OrgPlus{label}", None, [], tree=tree, texts={1: ["B1"], 2: ["B"], 3: ["B3"], 4: ["B4"]},
                          edits=["set=0x0042#*:12:u16=2", "set=0x0042#0:12:u16=0", f"set=0x0042#1:12:u16={style}", f"set=0x0053#*:2:u16={border}"],
                          note=f"a 51-wide style {style} box over a column, border {border}: the frame stays clear of the column's line"))
    # A shadow's room either side counts in the width that places a column's line (docs/rendering/columns.md#where-the-line-is)
    for kind, v, h, label in ((1, 0, 8, "DropShadowRight"), (1, 0, -12, "DropShadowLeft"), (4, 6, 8, "FlaredShadow")):
        out.append(Recipe(f"Style/ColumnUnder{label}", None, [], tree=[[]], texts={1: [long, "T"], 2: ["Box 2", "T"]},
                          edits=["set=0x0042#*:12:u16=2", f"set=0x0092#*:2:u16={kind}", f"set=0x0092#*:4:i16={v}", f"set=0x0092#*:6:i16={h}"],
                          note=f"a column under a box with shadow type {kind}, {h} across and {v} down: the line moves an eighth of the shadow's room"))
    # Style 22 lines its boxes up with the parent's right and the room its shadow keeps on its left (docs/rendering/columns.md#styles-12-and-22)
    for style, h, label in ((22, 8, "Right"), (22, -12, "Left"), (12, 8, "Right"), (12, -12, "Left")):
        side = "right edges line up with the parent's right" if style == 22 else "left edges line up with the parent's left"
        out.append(Recipe(f"Style/OrgPlus{style}UnderDropShadow{label}", None, [], tree=[[], []],
                          texts={1: [long, "T"], 2: ["Box 2", "T"], 3: ["Another box here"]},
                          edits=[f"set=0x0042#*:12:u16={style}", "set=0x0092#1:2:u16=1", f"set=0x0092#1:6:i16={h}"],
                          note=f"style {style} under a box with a drop shadow {h} across: the boxes' {side} and its shadow's room on its left"))
    # A plain column under a stacked box: the frame is sized as if the box and the column were half the border's
    # whole width narrower each side, the box centred as if half its outer width (docs/rendering/lists-and-stacks.md#exceptions)
    for border, label in ((22, "DoubleBorder"), (51, "ThickInnerBorder"), (10, "Hairline")):
        out.append(Recipe(f"Style/OrgPlus6OverColumn{label}", None, [], tree=[[[], []]], texts={1: ["R"], 2: ["N"], 3: ["Q"], 4: ["Quentin"]},
                          edits=["set=0x0042#1:12:u16=6", "set=0x0042#2:12:u16=2", f"set=0x0053#*:2:u16={border}"],
                          note=f"a stacked box over a column, border {border}: the frame and the box's place count different narrowings"))
    # Listed stacks (styles 7 and 9) whose every box has a column or pairs below (docs/rendering/lists-and-stacks.md#listed-stacks-styles-7-and-9)
    gen_texts = lambda n: {i: ["Frances Long-Name" if i % 3 == 1 else f"Box {i}", "VP"] for i in range(1, n + 1)}
    for label, style, below, tree, border, note in (
            ("OrgPlus7OverColumnsDoubleBorder", 7, 2, [[[], []], [[], []]], 22,
             "style 7 boxes over columns, border 22: W inside the frame's right line, the frame's left line at the boxes' reach, 2 inside them"),
            ("OrgPlus7OverPairsHairline", 7, 3, [[[]]], 10,
             "a hairline style 7 box over pairs, the box reaching furthest right: the stack's width counts it at its reach"),
            ("OrgPlus9OverColumns", 9, 2, [[[], []], [[], []]], 1,
             "style 9 boxes over columns: the boxes stand as near the line as a column's would, but the frame's left line stays the near gap from it"),
            ("OrgPlus9OverPairsThickBorder", 9, 3, [[[]]], 12,
             "a style 9 box over pairs reaching across its line, border 12: the outline keeps the near gap, 24, clear of the frame"),
            ("OrgPlus9OverPairsHairline", 9, 3, [[[], []]], 10,
             "a hairline style 9 box over pairs reaching past it on the right: the frame's outline reaches a unit further right")):
        out.append(Recipe(f"Style/{label}", None, [], tree=tree, texts=gen_texts(str(tree).count("[")), note=note,
                          edits=[f"set=0x0042#*:12:u16={below}", "set=0x0042#0:12:u16=0", f"set=0x0042#1:12:u16={style}",
                                 f"set=0x0053#*:2:u16={border}"]))
    # A hairline frame round a stack whose width is even starts a unit further right in the outline the chart is centred
    # by (docs/rendering/lists-and-stacks.md#exceptions)
    out.append(Recipe("Style/OrgPlus6HairlineEvenStack", None, [], tree=[[], []], texts={1: ["Box 2"], 2: ["Box 2"], 3: ["Box 2"]},
                      edits=["set=0x0042#1:12:u16=6", "set=0x0053#*:2:u16=10"],
                      note="a hairline stack of two boxes as wide as their parent, an even width: centred by the frame's outline from a unit past its left line"))
    # A hung column (12, 22) under a stacked box: its line counts half the outer width, less one, nearer the box; in
    # style 22 a box wider than its column sizes its frame half the whole width narrower each side; under a hairline
    # such a box's frame ends at its reach (docs/rendering/lists-and-stacks.md#exceptions)
    for style, label, name, border in ((12, "OrgPlus6OverHungColumn", "N", 22), (22, "OrgPlus6WideOverHungColumn", "A much longer name", 22),
                                       (12, "OrgPlus6WideOverHungColumn12Hairline", "A much longer name", 10),
                                       (22, "OrgPlus6WideOverHungColumn22Hairline", "A much longer name", 10)):
        out.append(Recipe(f"Style/{label}", None, [], tree=[[[], []]], texts={1: ["R"], 2: [name], 3: ["Q"], 4: ["Quentin"]},
                          edits=["set=0x0042#1:12:u16=6", f"set=0x0042#2:12:u16={style}", f"set=0x0053#*:2:u16={border}"],
                          note=f"a stacked box over a style {style} column under " + ("a double border" if border == 22 else "a hairline")))
    # A hairline stacked box reaching furthest right itself over a hung column: the parent over the frame's middle,
    # rounded as if a unit wider (docs/rendering/lists-and-stacks.md#exceptions)
    out.append(Recipe("Style/OrgPlus6WideOverHungColumn12HairlineOdd", None, [], tree=[[[], []]],
                      texts={1: ["R"], 2: ["A much longer name"], 3: ["Q"], 4: ["Quentin"]},
                      edits=["set=0x0042#1:12:u16=6", "set=0x0042#2:12:u16=12", "set=0x0053#*:2:u16=10",
                             "truncate=0x0023#*:10", "extend=0x0023#*:04010001010600"],
                      note="a hairline stacked box over a style 12 column, two fields to a line: the box reaches furthest right itself, so the parent stands over the odd frame's middle rounded up"))
    # A text list under an ordinary box, under a border other than the default: its boxes stand off the line by their
    # own border, a row below a bordered subtree goes half the outer width less one lower, and a hung column below a
    # text-list box lines up with where its own border would put its edge (docs/rendering/lists-and-stacks.md#place)
    for border, label in ((0, "NoBorder"), (12, "ThickBorder")):
        out.append(Recipe(f"Style/TextListUnderBox{label}", None, [], tree=[[[], []], [[]], []],
                          texts={1: ["Bo", "VP"], 2: ["Box 2"], 3: ["Box 3"], 4: ["Box 4"], 5: ["Box 5"], 6: ["Frances Long-Name"], 7: ["Box 7"]},
                          edits=["set=0x0042#1:12:u16=5", "set=0x0042#2:12:u16=5", f"set=0x0053#*:2:u16={border}"],
                          note=f"a text list under a box, border {border}, with a row of one below its second box"))
    out.append(Recipe("Style/TextListOverHungColumn", None, [], tree=[[[], []]], texts={1: ["R"], 2: ["N"], 3: ["Q"], 4: ["Quentin"]},
                      edits=["set=0x0042#1:12:u16=5", "set=0x0042#2:12:u16=12", "set=0x0053#*:2:u16=22"],
                      note="a style 12 column under a text-list box with a double border"))
    # A style 8 group of one box with groups below counts its trunk in packing only down to its joining line, as drawn
    # (docs/rendering/columns.md#trunks-styles-8-and-15)
    out.append(Recipe("Style/TrunkOfOneBesideRow", None, [], tree=[[[[]]], [[], []]],
                      texts={i: ["x"] for i in range(1, 8)},
                      edits=["set=0x0042#*:12:u16=0", "set=0x0042#1:12:u16=8", "set=0x0042#2:12:u16=8"],
                      note="two boxes left of a trunk; the first has a trunk of one box over a box, the second a row of two that stands 12 from that trunk"))
    # Below its box, that trunk counts again, down to the bottom of what hangs below (docs/rendering/columns.md#trunks-styles-8-and-15)
    out.append(Recipe("Style/TrunkOfOneBesideLowerBox", None, [], tree=[[[[]]], [[[]]]],
                      texts={i: ["x"] for i in range(1, 8)},
                      edits=["set=0x0042#*:12:u16=0", "set=0x0042#1:12:u16=8", "set=0x0042#2:12:u16=8",
                             "set=0x0042#3:12:u16=15", "set=0x0042#5:12:u16=3"],
                      note="two boxes left of a trunk; the first has a trunk of one box over a trunk of one, the second a box over pairs of one, whose box stands 23 from the first trunk: the two stand 46 apart"))
    # A fours group of three whose boxes have groups below keeps its second line clear of a line above beside it
    # (docs/rendering/columns.md#fours-beside-a-neighbour)
    out.append(Recipe("Style/FoursOfThreeBesidePairsLine", None, [], tree=[[], [], [[], [], [[]]], [], []],
                      texts={i: ["x"] for i in range(1, 11)},
                      edits=["set=0x0042#*:12:u16=0", "set=0x0042#1:12:u16=3", "set=0x0042#2:12:u16=4"],
                      note="pairs of five, the third over fours of three whose last box has a box below: the pairs line stands 22 from the fours' second line"))
    # In fours, the second line leaves out the push from the middle column's last-row subtrees reaching left of their
    # boxes, so it can run through the box left of it (docs/rendering/columns.md#fours-style-4)
    out.append(Recipe("Style/FoursSecondLineThroughBox", None, [], tree=[[[]], [[], []], []],
                      texts={1: ["A"]}, edits=["set=0x0042#1:12:u16=4"],
                      note="fours of three, a box under the first and a row of two under the second: the second line runs through the third box"))
    # In fours, a box right of its line in the last row whose subtree starts well inside it moves its column out
    # from the line; one in an earlier row doesn't (docs/rendering/columns.md#the-right-columns-can-stand-off-further)
    out.append(Recipe("Style/FoursLastRowStandsOff", None, [], tree=[[], [], [], [[]], [], [[]]],
                      texts={**{i: [f"Box {i}"] for i in range(1, 10)}, 5: ["Box 5", "WWWWWWWW"], 7: ["Box 7", "WWWWWWWW"]},
                      edits=["set=0x0042#1:12:u16=4", "set=0x0042#2:12:u16=5", "set=0x0042#3:12:u16=5"],
                      note="fours of six with text lists under the fourth and sixth boxes: the sixth's column stands 27 from its line"))
    # A style 8 trunk's outer column keeps its subtree clear of the trunk where it runs; a style 16 line to one box
    # reaches twice as far whatever is below; a right box with groups below clears the subtree beside it only down to
    # its own; a fours parent counts the first line moved out with its packed column (docs/rendering/columns.md)
    for label, tree, edits, texts, note in (
            ("TrunkOuterColumnClearsTrunk", [[[], [], [], []], [], [], [], []], ["set=0x0042#1:12:u16=8"], {},
             "a trunk of five with a row of four under the first box: the trunk stands 23 clear of the row"),
            ("OrgPlus16OneBoxOverRow", [[[[]]], [[[]]]],
             ["set=0x0042#1:12:u16=3", "set=0x0042#2:12:u16=16", "set=0x0042#4:12:u16=4"],
             {2: ["Carla", "VP"], 3: ["G", "T"], 4: ["Dominique Smith", "Manager"], 6: ["Frances Long-Name", "T"]},
             "pairs whose left box has a style 16 column of one box over a row: the right side stands 25 from its line"),
            ("OrgPlus16OneBoxBesideFours", [[[[]]], [[], []]],
             ["set=0x0042#1:12:u16=3", "set=0x0042#2:12:u16=16", "set=0x0042#4:12:u16=4"],
             {2: ["Carla", "VP"], 3: ["G", "T"], 4: ["Dominique Smith", "Manager"], 6: ["Frances Long-Name", "T"]},
             "pairs whose left box has a style 16 column of one box over a row, beside fours of boxes with nothing below: the right side stands 24 from its line"),
            ("ColumnNearerOverNarrowRow", [[[]], []], ["set=0x0042#1:12:u16=2"], {2: ["Dominique Smith", "Manager"]},
             "a column whose first box has a row narrower than it below: the boxes stand 22 from the line, nearer"),
            ("OrgPlus12NearerOverNarrowRow", [[[]], []], ["set=0x0042#1:12:u16=12"], {2: ["Dominique Smith", "Manager"]},
             "style 12 whose first box has a row narrower than it below: the line stands 22 from the boxes and reaches twice"),
            ("PairsRightOverNearerColumn", [[], [[[]], []]], ["set=0x0042#1:12:u16=3", "set=0x0042#2:12:u16=2"],
             {4: ["Dominique Smith", "Manager"]},
             "pairs whose right box has a nearer column: the right side stands where the column's boxes less 23 start, + 1"),
            ("OrgPlus16OneBoxBesideLowerRow", [[[[]]], [[[], []]]], ["set=0x0042#1:12:u16=3", "set=0x0042#2:12:u16=16"], {},
             "pairs whose left box has a style 16 column of one box over a box, beside a row of two below the box: the row stands 25 from the line"),
            ("OrgPlus16OverhangBelowBox", [[[[], []]], [[[]]]],
             ["set=0x0042#1:12:u16=3", "set=0x0042#2:12:u16=16", "set=0x0042#4:12:u16=3", "set=0x0042#5:12:u16=3"], {},
             "a style 16 box over a row reaching past it, beside pairs of one over pairs of one: the lower pairs box keeps the overhang, 47 past the row"),
            ("OrgPlus16OverhangUnderColumn", [[[[[], []]]], [[[]]]],
             ["set=0x0042#1:12:u16=3", "set=0x0042#2:12:u16=12", "set=0x0042#3:12:u16=16", "set=0x0042#5:12:u16=3",
              "set=0x0042#6:12:u16=3"], {},
             "the same style 16 column under a style 12 column: at its line's heights the pairs beside keep its overhang too"),
            ("OrgPlus16OverhangUnderStyle22", [[[[[], []]]], [[[]]]],
             ["set=0x0042#1:12:u16=3", "set=0x0042#2:12:u16=22", "set=0x0042#3:12:u16=16", "set=0x0042#5:12:u16=3",
              "set=0x0042#6:12:u16=3"], {},
             "the same style 16 column under a style 22 column: the style 22 overhang, kept below its box, runs past the style 16 one's"),
            ("ColumnOverhangBesideFours", [[[[], []], [[[], []]], []]],
             ["set=0x0042#2:12:u16=4", "set=0x0042#4:12:u16=2"], {},
             "a column under the second of fours of three, its box's row reaching past the line: the column beside packs against the line, not the overhang"),
            ("OrgPlus12OverhangBesideFours", [[[[], []], [[[], []]], []]],
             ["set=0x0042#2:12:u16=4", "set=0x0042#4:12:u16=12"], {},
             "the same with a style 12 column: it too packs against the line"),
            ("OrgPlus16LineToLastBoxBottom", [[[[], []], [[[], []]], []]],
             ["set=0x0042#1:12:u16=4", "set=0x0042#3:12:u16=16"], {},
             "a style 16 column of two beside a row that starts below its last box's middle: the row stays 24 from the line"),
            ("ColumnLineToLastBoxBottom", [[[[[], []]], [[], []], []]],
             ["set=0x0042#1:12:u16=4", "set=0x0042#5:12:u16=2"], {},
             "a column of two beside a row that starts below its last box's middle: the row stays 24 from the line"),
            ("ColumnBlockToSubtreeBottom", [[[[]]], [[[]]]],
             ["set=0x0042#2:12:u16=2", "set=0x0042#3:12:u16=16", "set=0x0042#5:12:u16=16"], {},
             "a column box over one style 16 box, beside a style 16 box two levels down: it stays 24 past the column box"),
            ("FoursMiddleSubtreeBelowFirstRow", [[[[], [], [[]], [], []]]],
             ["set=0x0042#0:12:u16=4", "set=0x0042#1:12:u16=22", "set=0x0042#2:12:u16=4", "set=0x0042#3:12:u16=4", "set=0x0042#4:12:u16=22"], {},
             "fours of five whose third box has a style 22 box below: the fourth box clears its line, where the first line runs"),
            ("FoursParentOverMiddleColumns", [[[[], [[]], [], [], []]]],
             ["set=0x0042#0:12:u16=12", "set=0x0042#1:12:u16=12", "set=0x0042#2:12:u16=3", "set=0x0042#3:12:u16=4", "set=0x0042#4:12:u16=4"], {},
             "fours of five whose second box's subtree pushes its column out: the parent stays over the middle columns"),
            ("FoursSecondLineShortOfDeepRow", [[[[], []], [[[], []]], []]],
             ["set=0x0042#2:12:u16=4"], {},
             "fours of three: the row two levels under the second box reaches 30 left, so the second line leaves out the 8 push"),
            ("FoursLastBoxClearsUnpushed", [[[[[], []], [], [], [], [[]], [[]]]]],
             ["set=0x0042#3:12:u16=4", "set=0x0042#4:12:u16=3", "set=0x0042#5:12:u16=22"], {12: ["x"], 13: ["x"]},
             "fours of six: the last box clears the style 22 line beside as if the first column weren't pushed by the first box's pairs"),
            ("FoursLastBoxOwnPush", [[[[], [], [], [], [[]], [[], []]]]],
             ["set=0x0042#0:12:u16=16", "set=0x0042#1:12:u16=12", "set=0x0042#3:12:u16=4", "set=0x0042#4:12:u16=22"], {12: ["x"]},
             "fours of six: the last box's row packs against the style 22 line beside, and that push stays with the last box"),
            ("OrgPlus16LineAboveOverhang", [[[[]], [[], [], []], []], [[]]],
             ["set=0x0042#2:12:u16=16", "set=0x0042#5:12:u16=16"], {},
             "a style 16 column of three whose second box's row reaches behind it: the box beside the first stands 23 from the line"),
            ("ColumnLineAboveOverhang", [[[]], [[[]], [[], [], []], []]],
             ["set=0x0042#2:12:u16=2", "set=0x0042#3:12:u16=2"], {},
             "a column of three whose second box's row reaches behind it: the box beside the first stands 23 from the line"),
            ("TextListColumnLine", [[], []],
             ["set=0x0042#0:12:u16=5", "set=0x0042#1:12:u16=2"], {1: ["A", "Manager"]},
             "a column under a top-level text list whose text is 112 wide: its line is 112 / 8 + 1 = 15 into the box"),
            ("OrgPlus19TopOverStyle22", [[], []],
             ["set=0x0042#0:12:u16=19", "set=0x0042#1:12:u16=22"], {1: ["A", "Manager"]},
             "a top-level style 19 group over a style 22 column: framed as a style 6 stack, narrowed beside the column"),
            ("OrgPlus7TopOverStyle22", [[], []],
             ["set=0x0042#0:12:u16=7", "set=0x0042#1:12:u16=22"], {1: ["A", "Manager"]},
             "a top-level style 7 group over a style 22 column: its frame is narrowed, its boxes keep their place"),
            ("StackOverHungColumnRow", [[[], []], []],
             ["set=0x0042#0:12:u16=6", "set=0x0042#1:12:u16=12", "set=0x0053#*:2:u16=14"], {1: ["A", "Manager"]},
             "a stacked box over a style 12 column whose first box has a row below, under an 8-wide border: the line clears the row's outline by 23"),
            ("OrgPlus9TopPen4", [[], []],
             ["set=0x0042#0:12:u16=9", "set=0x0042#1:12:u16=2", "set=0x0056#*:4:u16=4"], {1: ["A", "Manager"]},
             "a top-level style 9 stack over a column with a pen of 4: the frame's left line comes in, the chart stays put"),
            ("HairlineStackOverStyle16", [[], []],
             ["set=0x0042#0:12:u16=6", "set=0x0042#1:12:u16=16", "set=0x0053#*:2:u16=10"], {1: ["A", "Manager"]},
             "a hairline stacked box over a style 16 column: the frame's right line is on the box's"),
            ("OrgPlus9HairlineTop", [[], []],
             ["set=0x0042#0:12:u16=9", "set=0x0042#1:12:u16=2", "set=0x0053#*:2:u16=10"], {1: ["A", "Manager"]},
             "a top-level style 9 stack under a hairline: the chart is centred on an outline reaching the frame's right line"),
            ("StackOverStaggeredRowBorder14", [[[]], [], []],
             ["set=0x0042#*:12:u16=6", "set=0x0042#1:12:u16=1", "set=0x0053#*:2:u16=14"], {2: ["x", "N"]},
             "a stack over a staggered row under a border of 8: the frame's left line is W - o/2 outside the outline point"),
            ("StackWideOverStaggeredRowBorder14", [[[]], [], []],
             ["set=0x0042#*:12:u16=6", "set=0x0042#1:12:u16=1", "set=0x0053#*:2:u16=14"],
             {1: ["Director of Finance and Planning"], 2: ["x", "N"]},
             "a stacked box wider than the staggered row below it, under a border of 8: the row's outline point keeps the frame W outside the box on its right"),
            ("EnclosedInRowBorder14", [[[]], [], []],
             ["set=0x0042#*:12:u16=19", "set=0x0042#0:12:u16=0", "set=0x0042#1:12:u16=0", "set=0x0053#*:2:u16=14"],
             {3: ["x", "N"]},
             "a box enclosing a group in a row under a border of 8: its hairline is o/2 below the others' outlines, and it keeps its height"),
            ("EnclosedInStaggeredRow", [[[]], [], []],
             ["set=0x0042#*:12:u16=19", "set=0x0042#0:12:u16=0", "set=0x0042#1:12:u16=1"], {2: ["x", "N"]},
             "an upper box enclosing a group in a staggered row: the lower box counts it W short, and its hairline is below the lower box"),
            ("EnclosedBoxesShareHairline", [[[[]]], [[]], []],
             ["set=0x0042#*:12:u16=19", "set=0x0042#0:12:u16=0", "set=0x0042#1:12:u16=0"], {2: ["x", "N"]},
             "two boxes enclosing groups in a row: both draw their hairline at the lower one's"),
            ("EnclosedInColumnNearer", [[[[]]], []],
             ["set=0x0042#*:12:u16=2", "set=0x0042#0:12:u16=0", "set=0x0042#1:12:u16=2", "set=0x0042#2:12:u16=19",
              "set=0x0053#*:2:u16=1"],
             {1: ["x", "VP"], 2: ["Wide Wide Wide Name", "VP"], 3: ["Wide Wide Wide Name", "VP"], 4: ["x", "VP"], 5: ["x", "VP"]},
             "a wide box in a column enclosing a box over a column, border 1: its enclosure stays inside it, so the column's boxes stand 22 from their line"),
            ("EnclosedOddReach", [[[[], []]], []],
             ["set=0x0042#*:12:u16=2", "set=0x0042#0:12:u16=0", "set=0x0042#1:12:u16=2", "set=0x0042#2:12:u16=19",
              "set=0x0053#*:2:u16=14"],
             {1: ["x", "VP"], 2: ["Wide Wide Wide Name", "VP"], 3: ["Wide Wide Wide Name", "VP"], 4: ["x", "VP"], 5: ["x", "VP"], 6: ["x", "VP"]},
             "a wide box enclosing a box over a column of two, border 14: the group reaches 3 past the frame, so the enclosure stands a unit left of its middle"),
            ("EnclosedInHungColumn", [[[[]]], []],
             ["set=0x0042#*:12:u16=2", "set=0x0042#0:12:u16=0", "set=0x0042#1:12:u16=12", "set=0x0042#2:12:u16=19"],
             {i: ["x"] for i in range(1, 6)},
             "a narrow box in a style 12 column enclosing a box over a column, no border: the enclosure reaches past the box"),
            ("NestedEnclosuresNoBorder", [[[[[]]]]],
             ["set=0x0042#*:12:u16=2", "set=0x0042#0:12:u16=0", "set=0x0042#1:12:u16=6", "set=0x0042#2:12:u16=19",
              "set=0x0042#3:12:u16=19", "set=0x0053#*:2:u16=0"],
             {i: ["x"] for i in range(1, 6)},
             "a stacked box enclosing a box that encloses a box over a column, no border: both enclosers 59 wide, so the root keeps its 34"),
            ("EnclosedLeafInColumn", [[[[]]]],
             ["set=0x0042#*:12:u16=2", "set=0x0042#0:12:u16=0", "set=0x0042#1:12:u16=2", "set=0x0042#2:12:u16=19",
              "set=0x0053#*:2:u16=14"],
             {i: ["x"] for i in range(1, 5)},
             "a box alone in a column enclosing a childless box, border 14"),
            ("EnclosedEncloserBesideSubtree", [[[[]], [[]]]],
             ["set=0x0042#*:12:u16=0", "set=0x0042#1:12:u16=6", "set=0x0042#2:12:u16=19", "set=0x0042#3:12:u16=19",
              "set=0x0053#*:2:u16=12"],
             {i: ["x"] for i in range(1, 6)},
             "a stacked box enclosing a box that encloses another and a box over a box, border 12: the encloser counts from its rectangle's left, its margins past its right"),
            ("EnclosureFirstMeasureWidensRoot", [[[[[]]], [[]]]],
             ["set=0x0042#*:12:u16=0", "set=0x0042#1:12:u16=6", "set=0x0042#2:12:u16=19", "set=0x0042#3:12:u16=19",
              "set=0x0053#*:2:u16=12"],
             {i: ["x"] for i in range(1, 8)},
             "a stacked box enclosing a wide encloser and a narrower box over a box, border 12: measured before the two share their width, the stacked box is 54 wide, which the root keeps; laid out again, 50"),
            ("TopTextListOnANarrowPage", [[]],
             ["set=0x0042#*:12:u16=2", "set=0x0042#0:12:u16=5", "set=0x0042#1:12:u16=9", "set=0x0053#*:2:u16=0",
              "set=0x0022#0:12:u32=0", "set=0x0022#0:16:u32=1144"],
             {i: ["x"] for i in range(1, 3)},
             "a top-level text list of one box over a style 9 stack, no border, centred on a page 1,144 wide: its outline counts 78 towards the pages, a unit narrower each side than the one it is centred by, so it fits on one page, its title wrapped"),
            ("TopColumnOverHungColumnOverColumnOfOne", [[[]]],
             ["set=0x0042#*:12:u16=2", "set=0x0042#0:12:u16=2", "set=0x0042#1:12:u16=12", "set=0x0053#*:2:u16=0",
              "set=0x0056#*:4:u16=4", "set=0x0022#0:10:u16=0", "set=0x0022#0:36:i32=1"],
             {i: ["x"] for i in range(1, 4)},
             "a top-level column over a hung column (style 12) whose box is over a column of one, no border, 4-wide pens, on a page anchored left: the chart keeps clear to a unit inside the hung column's measure, 27 left of the hung line"),
            ("TopColumnOverHungColumnOverColumn", [[[], []]],
             ["set=0x0042#*:12:u16=2", "set=0x0042#0:12:u16=2", "set=0x0042#1:12:u16=12", "set=0x0053#*:2:u16=0",
              "set=0x0056#*:4:u16=4", "set=0x0022#0:10:u16=0", "set=0x0022#0:36:i32=1"],
             {i: ["x"] for i in range(1, 5)},
             "a top-level column over a hung column (style 12) whose box is over a column of two, no border, 4-wide pens, on a page anchored left: the chart keeps clear to a unit inside the hung column's measure, its box counted where its column reaches, 2 right of its own edge"),
            ("TopColumnOverMirroredHungColumnOverColumn", [[[]]],
             ["set=0x0042#*:12:u16=2", "set=0x0042#0:12:u16=2", "set=0x0042#1:12:u16=22", "set=0x0053#*:2:u16=14",
              "set=0x0056#*:4:u16=8", "set=0x0022#0:10:u16=0", "set=0x0022#0:36:i32=1"],
             {i: ["x"] for i in range(1, 4)},
             "a top-level column over a mirrored hung column (style 22) whose box is over a column, border 14, 8-wide pens, on a page anchored left: the chart keeps clear to a unit inside where the column below the hung box reaches"),
            ("HairlineStackInStack", [[[[[]]]]],
             ["set=0x0042#*:12:u16=2", "set=0x0042#0:12:u16=0", "set=0x0042#1:12:u16=6", "set=0x0042#2:12:u16=6",
              "set=0x0042#3:12:u16=6", "set=0x0053#*:2:u16=10"],
             {i: ["x"] for i in range(1, 6)},
             "style 6 stacks nested three deep, the innermost over a column, under a hairline border: each frame 1 outside the frame within it, the innermost counted at its right line though its column's box reaches a unit past it"),
            ("HairlineEncloserInStack", [[[[]]], [[[], []]]],
             ["set=0x0042#*:12:u16=0", "set=0x0042#0:12:u16=0", "set=0x0042#1:12:u16=6", "set=0x0042#2:12:u16=19",
              "set=0x0042#3:12:u16=19", "set=0x0053#*:2:u16=10"],
             {i: ["x"] for i in range(1, 9)},
             "a style 6 stack of a box enclosing an encloser and a box over a row, under a hairline border: the enclosure is measured at its outline, a unit short of its reach, so the two boxes' rectangles line up"),
            ("StackedEncloserBesideColumn", [[[[]]], [[[], []]]],
             ["set=0x0042#*:12:u16=2", "set=0x0042#0:12:u16=0", "set=0x0042#1:12:u16=6", "set=0x0042#2:12:u16=19",
              "set=0x0042#3:12:u16=19", "set=0x0053#*:2:u16=12"],
             {i: ["x"] for i in range(1, 9)},
             "a style 6 stack of a box enclosing an encloser and a box over a column, border 12: widened to 42 the box's column is laid out again, its line 5 inside it, and the frame is the program's measure"),
            ("EnclosedHairlineFrame", [[[[]]], []],
             ["set=0x0042#*:12:u16=2", "set=0x0042#0:12:u16=0", "set=0x0042#1:12:u16=0", "set=0x0042#2:12:u16=19",
              "set=0x0053#*:2:u16=14"],
             {2: ["x" * 12], 3: ["x" * 12], 4: ["x"], 5: ["x"]},
             "a wide box enclosing a narrow style 19 group over a column, border 14: the hairline runs across the frame, 3 outside the box's rectangle each side"),
            ("HairlineStackOverRowOfStack", [[[]]],
             ["set=0x0042#*:12:u16=6", "set=0x0042#1:12:u16=0", "set=0x0053#*:2:u16=10"], {1: ["x"]},
             "a hairline stack over a row whose box has a stack below: the frame ends W below that stack's box's reach"),
            ("HairlineNestedStacks", [[[[]]], [[]], []],
             ["set=0x0042#*:12:u16=6", "set=0x0042#1:12:u16=1", "set=0x0053#*:2:u16=10"], {2: ["x", "Frances Long-Name"]},
             "hairline stacks in stacks: a frame round an even-width hairline frame is W outside its lines"),
            ("LineBesideRowBoxBorder14", [[[]], [[]]],
             ["set=0x0042#*:12:u16=2", "set=0x0042#0:12:u16=0", "set=0x0042#1:12:u16=0", "set=0x0053#*:2:u16=14"], {},
             "a row of two boxes over columns of one, border 8: the first column box stands 28 from the second box's line"),
            ("HairlineStackOverPairsOfStack", [[[]], [], []],
             ["set=0x0042#*:12:u16=6", "set=0x0042#1:12:u16=3", "set=0x0053#*:2:u16=10"], _numbered(5),
             "a hairline stack over pairs whose first box has a stack below: the next row stands 15 below its frame, as below a box"),
            ("HairlineStackOverPairsLeft", [[[]]],
             ["set=0x0042#*:12:u16=0", "set=0x0042#0:12:u16=6", "set=0x0042#1:12:u16=3", "set=0x0053#*:2:u16=10"], _numbered(3),
             "a hairline stacked box over pairs of one hanging left of it: the frame's right line is on the box's right edge"),
            ("HairlineStacksNestedInRow", [[[[]]], [[]], []],
             ["set=0x0042#*:12:u16=6", "set=0x0042#1:12:u16=0", "set=0x0053#*:2:u16=10"], _numbered(7, {2: ["B2", "N"]}),
             "hairline stacks in a row, the first round a stack in a stack: the next frame stands 23 from it"),
            ("HairlineStacksThreeDeep", [[[[]]]],
             ["set=0x0042#*:12:u16=6", "set=0x0042#1:12:u16=0", "set=0x0053#*:2:u16=10"], _numbered(4, {2: ["B2", "N"]}),
             "hairline stacks nested three deep, each of one box: the frames stand a unit apart"),
            ("TextListBoxOverRowBorder14", [[[]], []],
             ["set=0x0042#*:12:u16=0", "set=0x0042#1:12:u16=5", "set=0x0053#*:2:u16=14"], _numbered(4),
             "a text list of two, the first over a row of one, border 8: the row's box stands 26 from the list's line"),
            ("TextListBoxOverStackHairline", [[[]], []],
             ["set=0x0042#*:12:u16=6", "set=0x0042#0:12:u16=0", "set=0x0042#1:12:u16=5", "set=0x0053#*:2:u16=10"], _numbered(4),
             "a hairline text list of two, the first over a stack 52 wide: the frame's left line stands 22 from the list's line"),
            ("TextListBoxOverStackBorder14", [[[]], []],
             ["set=0x0042#*:12:u16=6", "set=0x0042#0:12:u16=0", "set=0x0042#1:12:u16=5", "set=0x0053#*:2:u16=14"], _numbered(4),
             "a text list of two, the first over a stack, border 8: the chart is centred on the frame's outline, 3 beyond its reach"),
            ("OrgPlus6OverTextListOverRowBorder14", [[[]], []],
             ["set=0x0042#*:12:u16=0", "set=0x0042#0:12:u16=6", "set=0x0042#1:12:u16=5", "set=0x0053#*:2:u16=14"], _numbered(4),
             "a stacked box over a text list of two, the first over a row of one, border 8: the frame is 5 outside the row's box"),
            ("HairlineStackOverNarrowRow", [[]],
             ["set=0x0042#*:12:u16=0", "set=0x0042#0:12:u16=6", "set=0x0053#*:2:u16=10"], {},
             "a hairline stacked box wider than its row of one: the frame a unit outside it on the left, a unit inside on the right"),
            ("StackOverColumnThroughRowBorder14", [[[[]]]],
             ["set=0x0042#*:12:u16=2", "set=0x0042#0:12:u16=6", "set=0x0042#1:12:u16=0", "set=0x0053#*:2:u16=14"], {},
             "a stacked box over a row of one over columns, border 8: the frame is 4 outside the column reaching past the box"),
            ("PairsRightBoxOverShallowerSubtree", [[[[], [], []]], [[]]], ["set=0x0042#1:12:u16=3"], {},
             "pairs of two whose left box's subtree hangs below the right one's: the right box stays the near gap from the line"),
            ("FoursOfThreeParentAfterPackedColumn", [[[], []], [[]], []], ["set=0x0042#1:12:u16=4"], {},
             "fours of three whose second box is packed out by the first's row: the parent counts the first line moved with it")):
        all_texts = {i: ["x"] for i in range(2, 12)}
        all_texts.update({1: ["Bo", "Manager"], **texts})
        out.append(Recipe(f"Style/{label}", None, [], tree=tree, texts=all_texts, edits=edits, note=note))
    # A top-level text list of several boxes: beside its line, what hangs below a box but the last clears it by its
    # outline, and the outline starts at the line's left half (docs/rendering/lists-and-stacks.md#a-top-level-text-list)
    top_list = ["set=0x0042#0:12:u16=5", "set=0x0042#0:14:u16=5", "delete=0x4012", "set=0x0041#1:8:u16=1"]
    out.append(Recipe("Style/TopTextListOverRowBorder12", "Samples/Generated/Connector/TopToTop.opx", [],
                      edits=["set=0x0042#*:12:u16=0", "set=0x0042#*:14:u16=0", *top_list, "set=0x0053#*:2:u16=12"],
                      note="a top-level text list whose first box has a row below, border 12: what hangs below it clears the line by its outline"))
    out.append(Recipe("Style/TopTextListOverHungColumns", "Samples/Generated/Connector/TopToTop.opx", [],
                      edits=["set=0x0042#*:12:u16=12", "set=0x0042#*:14:u16=12", *top_list, "set=0x0053#*:2:u16=1"],
                      note="a top-level text list of three boxes over hung columns: its outline starts at its line's left half and counts a unit further right"))
    # A top-level text list with nothing left of its line is centred as if a unit wider on the right (docs/rendering/page.md#centred)
    out.append(Recipe("Style/TopTextListOverColumn", None, [], tree=[[[], []], [[[], []]], []],
                      texts={i: ["Frances Long-Name" if i % 3 == 1 else f"Box {i}", "VP"] for i in range(1, 11)},
                      edits=["set=0x0042#0:12:u16=5", "set=0x0042#1:12:u16=2", "set=0x0042#2:12:u16=2"],
                      note="a top-level text list over columns: centred a unit left of its outline's middle"))
    # The same with a line 1 wide, which counts from a unit right of its x: no extra unit (docs/rendering/page.md#centred)
    out.append(Recipe("Style/TopTextListThinLine", "Samples/Generated/Style/Style22.opx", [], edits=["set=0x0056#*:4:u16=1"],
                      note="a top-level text list whose line is 1 wide: its outline starts a unit right of the line, and the chart is centred on it as it is"))
    # A staggered row whose first box has groups below, under a top-level stacked box: the frame takes in the row's outline
    # point (docs/rendering/lists-and-stacks.md#exceptions)
    out.append(Recipe("Style/OrgPlus6OverStaggeredRow", None, [], tree=[[[]], [], []],
                      texts={i: [f"Box {i}", "VP"] for i in range(1, 6)},
                      edits=["set=0x0042#*:12:u16=6", "set=0x0042#1:12:u16=1"],
                      note="a stacked box over a staggered row whose first box has a box below: the frame's left line is at the row's outline point"))
    # Stacked boxes over text lists under borders other than the default: the frame, the boxes' places and the spacing
    # down the stack count the lists' boxes by their own border at their right and bottom
    # (docs/rendering/lists-and-stacks.md#a-text-list-below)
    for label, tree, border, texts, note in (
            ("OrgPlus6OverTextListsThickBorder", [[[], []], [[], []]], 13, None,
             "stacked boxes over text lists of two, border 6: the frame m = 1 outside the box on the left, m + 1 − 1 outside the lists on the right"),
            ("OrgPlus6OverTextListDoubleBorder", [[], [[], []]], 22, None,
             "a childless stacked box and one over a text list, border 22: the list counts its border's half less one nearer at its right"),
            ("OrgPlus6OverTextListHairline", [[], [[], []]], 10, None,
             "the same under a hairline: the parent stands over the frame's middle with no extra unit"),
            ("OrgPlus6WideOverTextList", [[[]]], 51, {1: ["B1"], 2: ["A much longer name"], 3: ["B3"]},
             "a stacked box wider than its text list of one, border 2 + 2 + 8: centred as wide as its own band, the list no narrower"),
            ("OrgPlus6WideOverWideTextList", [[[]]], 22, {1: ["B1"], 2: ["A much longer name"], 3: ["A much longer name"]},
             "a wide stacked box over a wider text list, border 22: the frame a column's would have, 2 outside the box and the list"),
            ("OrgPlus7OverTextListsThickBorder", [[[], []], [[], []]], 13, None,
             "style 7 boxes over text lists, border 6: the frame W - floor(o/2) + 1 outside the lists, as wide as in style 6"),
            ("OrgPlus9OverTextListsDoubleBorder", [[[], []], [[], []]], 22, None,
             "style 9 boxes over text lists, border 22: the boxes moved off the line to keep the frame the near gap from it"),
            ("OrgPlus9OverTextListHairline", [[[]]], 10, None,
             "a hairline style 9 box over a text list of one: the frame's left line the near gap from the line"),
            ("OrgPlus9OverTextListWithinBox", [[[]]], 51, {1: ["B1"], 2: ["Box two"], 3: ["B3"]},
             "a style 9 box 117 wide over a text list within it, border 0x33: the frame's left line a unit inside the box"),
            ("OrgPlus9OverTextListAndBox", [[[], []], []], 22, None,
             "a style 9 box over a text list above a childless one, border 22: the boxes stand off the line as if the list had its own frame")):
        style = 7 if "OrgPlus7" in label else 9 if "OrgPlus9" in label else 6
        out.append(Recipe(f"Style/{label}", None, [], tree=tree, note=note,
                          texts=texts or {i: [f"B{i}"] for i in range(1, str(tree).count("[") + 1)},
                          edits=["set=0x0042#*:12:u16=5", "set=0x0042#0:12:u16=0", f"set=0x0042#1:12:u16={style}",
                                 f"set=0x0053#*:2:u16={border}"]))
    # A style 9 box over a column beside the line keeps the column's line 23 + W from it (docs/rendering/lists-and-stacks.md#listed-stacks-styles-7-and-9)
    out.append(Recipe("Style/OrgPlus9NarrowOverColumnBesideLine", None, [], tree=[[[], []], []],
                      texts={i: [f"B{i}"] for i in range(1, 6)},
                      edits=["set=0x0042#1:12:u16=9", "set=0x0042#2:12:u16=2", "set=0x0053#*:2:u16=22"],
                      note="a style 9 box 51 wide over a column, above a childless box, border 22: the boxes stand 25 from the line, not 21"))
    # The title word-wraps to the page's width less the margins and an inset of 4 each side (docs/rendering/drawing.md#the-title)
    for label, left, usable, note in (("TitleWrapped", 300, 306, "a page 306 wide between its margins: the title wraps to 298, between its words"),
                                      ("TitleWrappedInWords", 583, 58, "a page 58 wide between its margins: the title wraps to 50, breaking within words")):
        out.append(Recipe(f"Layout/{label}", None, [], tree=[], texts={1: ["Bo", "VP"]}, note=note,
                          edits=[f"set=0x0022#0:12:u32={left}", f"set=0x0022#0:16:u32={1224 - left - usable}"]))
    # As many pages as hold the chart and both margins (docs/rendering/page.md#centred)
    out.append(Recipe("Layout/MarginsTwoPagesWide", None, [], tree=[[], [], [], []],
                      texts={i: ["Director of Finance and Planning East"] for i in range(1, 6)},
                      edits=["set=0x0022#0:12:u32=200", "set=0x0022#0:16:u32=100"],
                      note="a row more than twice the space between margins of 200 and 100, but narrower than two pages less them: centred across two pages"))
    # The assistant styles, which only an assistant group may have: three assistants, the second with two children,
    # and two subordinates, the first with two children (docs/rendering/assistants-and-co-managers.md#other-assistant-styles)
    helpers = ["A", ("A", [[], []]), "A", [[], []], []]
    named = {i: ["Frances Long-Name" if i % 3 == 1 else f"Box {i}", "VP"] for i in range(1, 12)}
    for style, note in ((23, "assistants in a column left of the manager's stem"),
                        (29, "assistants in a column right of the manager's stem"),
                        (24, "assistants in a chain left of the manager, at its height, each joined to the next"),
                        (32, "assistants in a chain right of the manager"),
                        (26, "assistants in a chain, the larger half left of the manager and the rest right"),
                        (28, "assistants stacked in a frame under the manager, the subordinates hung below the frame"),
                        (33, "assistants stacked inside the manager's box, the subordinates hung below it")):
        out.append(Recipe(f"Style/Assistants{style}", None, [], edits=[f"set=0x0042#1:12:u16={style}", f"set=0x0042#1:14:u16={style}"],
                          tree=helpers, texts=named, note=note))
    # A text list stands off its line as with the default border; what hangs below a box stands its own near gap from
    # the line, a text list's at the default border's (docs/rendering/lists-and-stacks.md#place). A style 9 box over
    # a text list beside the line moves the boxes one past its frame's widening (#a-text-list-below). A narrow stacked
    # box over a longer column is centred no further left than a unit outside its narrowed reach (#exceptions)
    for label, tree, edits, texts, note in (
            ("TextListBorder8", [[], []], ["set=0x0042#*:12:u16=0", "set=0x0042#1:12:u16=5", "set=0x0053#*:2:u16=14"], {},
             "a text list of two under a box, every border 8 wide: the list's boxes stand 23 from the line, as with the default border"),
            ("TextListOverStyle16Border8", [[[]], []],
             ["set=0x0042#*:12:u16=0", "set=0x0042#1:12:u16=5", "set=0x0042#2:12:u16=16", "set=0x0053#*:2:u16=14"],
             {4: ["Frances Long-Name"]},
             "a text list of two, the first over a style 16 column of one, every border 8 wide: the column's box stands 26 from the list's line"),
            ("TextListOverStyle18Border8", [[[]], []],
             ["set=0x0042#*:12:u16=0", "set=0x0042#1:12:u16=5", "set=0x0042#2:12:u16=18", "set=0x0053#*:2:u16=14"],
             {4: ["Frances Long-Name"]},
             "the same over a style 18 text list: its box stands 23 from the list's line"),
            ("OrgPlus9OverTextListBesideLine", [[[]], []],
             ["set=0x0042#*:12:u16=0", "set=0x0042#1:12:u16=9", "set=0x0042#2:12:u16=5", "set=0x0053#*:2:u16=14"],
             {2: ["x"], 3: ["x"], 4: ["Frances Long-Name 0"]},
             "a style 9 stack of a narrow box over a text list of one and a childless box, border 8: the boxes stand 28 from the line"),
            ("OrgPlus6NarrowOverLongerColumnBorder8", [[[], [], []]],
             ["set=0x0042#*:12:u16=2", "set=0x0042#0:12:u16=6", "set=0x0053#*:2:u16=14"],
             {i: ["x"] for i in range(1, 6)},
             "a top-level stack of a narrow box over a column of one over a column of three, border 8: the box starts 3 inside the frame"),
            ("OrgPlus6OverColumnThickPen", [[[], [], []]],
             ["set=0x0042#*:12:u16=2", "set=0x0042#0:12:u16=6", "set=0x0053#*:2:u16=12", "set=0x0056#*:4:u16=10"],
             {i: ["x"] for i in range(1, 6)},
             "a top-level stack of a narrow box over a column of one over a column of three, border 12, pen 10: the frame's left line is 31 left of the first column box"),
            ("Style9StackOverColumnUnderBox", [[[[]], []]],
             ["set=0x0042#*:12:u16=2", "set=0x0042#0:12:u16=0", "set=0x0042#1:12:u16=9", "set=0x0053#*:2:u16=12"],
             {i: ["x"] for i in range(1, 6)},
             "a style 9 stack under a box, its first box over a column, border 12: the stack's reach and frame by the program's measure"),
            ("StackOverStyle9Stack", [[[[]], []]],
             ["set=0x0042#*:12:u16=2", "set=0x0042#0:12:u16=0", "set=0x0042#1:12:u16=6", "set=0x0042#2:12:u16=9", "set=0x0053#*:2:u16=12"],
             {i: ["x"] for i in range(1, 6)},
             "a stack under a box whose first box is over a style 9 stack, border 12: the stack is framed and centred by the program's measure"),
            ("ColumnOverNestedHungColumns", [[[], [[], []]], []],
             ["set=0x0042#*:12:u16=12", "set=0x0042#*:14:u16=12", "set=0x0042#0:12:u16=0", "set=0x0042#1:12:u16=2", "set=0x0042#1:14:u16=2", "set=0x0053#*:2:u16=0"],
             {i: ["x"] for i in range(1, 8)},
             "a column whose first box is over a hung column (style 12) whose last box is over another: the program counts the inner column's reach again beyond the outer one's line"),
            ("TextListOverNestedHungColumns", [[[], [[], []]], []],
             ["set=0x0042#*:12:u16=12", "set=0x0042#*:14:u16=12", "set=0x0042#0:12:u16=0", "set=0x0042#1:12:u16=5", "set=0x0042#1:14:u16=5", "set=0x0053#*:2:u16=12"],
             {i: ["x"] for i in range(1, 8)},
             "a text list whose first box is over nested hung columns, border 12: the boxes stand the near gap and the program's measure of the columns from the line"),
            ("StackOverHungColumnsOfHungColumns", [[[[], []], [[], []]], []],
             ["set=0x0042#*:12:u16=12", "set=0x0042#*:14:u16=12", "set=0x0042#0:12:u16=0", "set=0x0042#1:12:u16=6", "set=0x0042#1:14:u16=6", "set=0x0053#*:2:u16=12"],
             {i: ["x"] for i in range(1, 10)},
             "a stacked box over a hung column whose boxes are over hung columns, border 12: its line stands the gap from theirs"),
            ("MirroredColumnOverNestedHungColumns", [[[], [[], []]], []],
             ["set=0x0042#*:12:u16=22", "set=0x0042#*:14:u16=22", "set=0x0042#0:12:u16=0", "set=0x0042#1:12:u16=16", "set=0x0042#1:14:u16=16", "set=0x0053#*:2:u16=0"],
             {i: ["x"] for i in range(1, 8)},
             "a style 16 column whose first box is over nested style 22 columns: the program's measure mirrored"),
            ("RowOverNestedHungColumnsBorder14", [[[], [[], []]], []],
             ["set=0x0042#*:12:u16=12", "set=0x0042#*:14:u16=12", "set=0x0042#0:12:u16=0", "set=0x0042#1:12:u16=0", "set=0x0042#1:14:u16=0", "set=0x0053#*:2:u16=14"],
             {i: ["x"] for i in range(1, 8)},
             "a top-level row whose first box is over nested hung columns, border 14: the root is centred across the program's outline"),
            ("Style7StackOverNestedEnclosures", [[[[[]]]]],
             ["set=0x0042#*:12:u16=2", "set=0x0042#0:12:u16=0", "set=0x0042#1:12:u16=7", "set=0x0042#2:12:u16=19", "set=0x0042#3:12:u16=19", "set=0x0053#*:2:u16=12"],
             {i: ["x"] for i in range(1, 6)},
             "a style 7 stack whose box encloses a stack whose box encloses another, border 12: a box whose only group is enclosed doesn't narrow the frame as one over groups within it"),
            ("Style9StackOverEnclosingBox", [[[]]],
             ["set=0x0042#*:12:u16=2", "set=0x0042#0:12:u16=0", "set=0x0042#1:12:u16=9", "set=0x0042#2:12:u16=19", "set=0x0053#*:2:u16=12"],
             {i: ["x"] for i in range(1, 4)},
             "a style 9 stack of one box enclosing a stack, border 12: the box has a border, and stands by its outer edge, W further from the line"),
            ("Style7StackOverRowOverColumn", [[[[]]]],
             ["set=0x0042#*:12:u16=2", "set=0x0042#0:12:u16=0", "set=0x0042#1:12:u16=7", "set=0x0042#2:12:u16=0", "set=0x0053#*:2:u16=12"],
             {i: ["x"] for i in range(1, 5)},
             "a style 7 stack whose box is over a row of one box over a column, border 12: the frame keeps its whole width on the left, as the column isn't right below the box"),
            ("Style7WideBoxOverRowOverColumn", [[[[]]]],
             ["set=0x0042#*:12:u16=2", "set=0x0042#0:12:u16=0", "set=0x0042#1:12:u16=7", "set=0x0042#2:12:u16=0", "set=0x0053#*:2:u16=12",
              "truncate=0x0023#*:10", "extend=0x0023#*:0100060401010601020601030600"],
             {i: ["x"] for i in range(1, 5)},
             "Style7StackOverRowOverColumn with each frame left empty by the name above it, so the stacked box is wider than its groups below: the frame's left line is W nearer, 2 inside the box"),
            ("StackOverColumnOverStacksHairline", [[[[[]]], [[]], []]],
             ["set=0x0042#*:12:u16=6", "set=0x0042#1:12:u16=2", "set=0x0053#*:2:u16=10"],
             {i: ["x"] for i in range(1, 8)},
             "a top-level stack over a column whose first box is over a stack over a stack, hairline border: that stack is measured at its frame's outline, a unit past its line, so the top frame is a unit wider on the right"),
            ("StackOverTextListOverStackHairline", [[[[[]]], []]],
             ["set=0x0042#*:12:u16=6", "set=0x0042#1:12:u16=5", "set=0x0053#*:2:u16=10"],
             {i: ["x"] for i in range(1, 8)},
             "a top-level stack over a text list whose first box is over a stack over a stack, hairline border: the outer stack is measured at its frame's outline, a unit past its line, so the top frame's right line is a unit further out"),
            ("Style9StackOverTextListOverColumn", [[[[]]]],
             ["set=0x0042#*:12:u16=2", "set=0x0042#0:12:u16=0", "set=0x0042#1:12:u16=9", "set=0x0042#2:12:u16=5", "set=0x0053#*:2:u16=12"],
             {i: ["x"] for i in range(1, 5)},
             "a style 9 stack whose box is over a text list whose box is over a column, border 12: the column's box sets the right, counted as any box, not with the list's border"),
            ("Style7StackOverTextListOverColumn", [[[[]]]],
             ["set=0x0042#*:12:u16=2", "set=0x0042#0:12:u16=0", "set=0x0042#1:12:u16=7", "set=0x0042#2:12:u16=5", "set=0x0053#*:2:u16=12"],
             {i: ["x"] for i in range(1, 5)},
             "a style 7 stack whose box is over a text list whose box is over a column, border 12: the frame is no wider on the left for the column's box's outline"),
            ("Style9StackOverTextListWidePen", [[[]], []],
             ["set=0x0042#*:12:u16=5", "set=0x0042#0:12:u16=0", "set=0x0042#1:12:u16=9", "set=0x0053#*:2:u16=12", "set=0x0056#*:4:u16=4"],
             {i: ["x"] for i in range(1, 5)},
             "a style 9 stack whose first box is over a text list of one, border 12, 4-wide lines: the list stays the gap, W and twice the half pen from the stack's line"),
            ("Style9StackOverTextListPen1", [[[]], []],
             ["set=0x0042#*:12:u16=5", "set=0x0042#0:12:u16=0", "set=0x0042#1:12:u16=9", "set=0x0053#*:2:u16=12", "set=0x0056#*:4:u16=1"],
             {i: ["x"] for i in range(1, 5)},
             "the same with 1-wide lines: no unit is kept between the list's frame and the line"),
            ("Style9StackOverTextListOfTwoWidePen", [[[], []], []],
             ["set=0x0042#*:12:u16=5", "set=0x0042#0:12:u16=0", "set=0x0042#1:12:u16=9", "set=0x0053#*:2:u16=14", "set=0x0056#*:4:u16=6"],
             {i: ["x"] for i in range(1, 6)},
             "a style 9 stack whose first box is over a text list of two, border 14, 6-wide lines: the frame stays W − ⌊o/2⌋ left of the boxes as the list's line reaches into them"),
            ("TopStyle9StackOverEnclosure", [[]],
             ["set=0x0042#*:12:u16=2", "set=0x0042#0:12:u16=9", "set=0x0042#1:12:u16=19", "set=0x0053#*:2:u16=1"],
             {i: ["x"] for i in range(1, 3)},
             "a top-level style 9 stack of one box enclosing a stack, border 1: the box has nothing below it, so its frame goes with it"),
            ("TopTextListOverEnclosure", [[]],
             ["set=0x0042#*:12:u16=2", "set=0x0042#0:12:u16=5", "set=0x0042#1:12:u16=19", "set=0x0053#*:2:u16=12"],
             {i: ["x"] for i in range(1, 3)},
             "a top-level text list of one box enclosing a stack, border 12: the outline isn't counted a unit further right"),
            ("TopStyle9StackOverStyle9Stack", [[]],
             ["set=0x0042#*:12:u16=2", "set=0x0042#0:12:u16=9", "set=0x0042#1:12:u16=9", "set=0x0053#*:2:u16=4"],
             {i: ["x"] for i in range(1, 3)},
             "a top-level style 9 stack over a style 9 stack, double border 4: the frame's left line is W − ⌊o/2⌋ left of the program's count of the stack below"),
            ("TopStyle7StackOverStyle9Stack", [[], []],
             ["set=0x0042#*:12:u16=2", "set=0x0042#0:12:u16=7", "set=0x0042#1:12:u16=9", "set=0x0053#*:2:u16=12"],
             {i: ["x"] for i in range(1, 4)},
             "a top-level style 7 stack over a style 9 stack of two, border 12: framed as over a column, its left line inside the box"),
            ("TopStyle7StackOverStyle9StackOfOne", [[]],
             ["set=0x0042#*:12:u16=2", "set=0x0042#0:12:u16=7", "set=0x0042#1:12:u16=9", "set=0x0053#*:2:u16=12"],
             {i: ["x"] for i in range(1, 3)},
             "a top-level style 7 stack over a style 9 stack of one childless box, border 12: the frame's left line W − ⌊o/2⌋ left of the program's count of the stack below"),
            ("TopStyle7StackOverStyle9StackHairline", [[], []],
             ["set=0x0042#*:12:u16=2", "set=0x0042#0:12:u16=7", "set=0x0042#1:12:u16=9", "set=0x0053#*:2:u16=10"],
             {i: ["x"] for i in range(1, 4)},
             "a top-level hairline style 7 stack over a hairline style 9 stack: the frame below counts at its right line, not a unit past it"),
            ("TopStyle7StackOverTextListOverColumnHairline", [[[]]],
             ["set=0x0042#*:12:u16=2", "set=0x0042#0:12:u16=7", "set=0x0042#1:12:u16=5", "set=0x0053#*:2:u16=10"],
             {i: ["x"] for i in range(1, 4)},
             "a top-level hairline style 7 stack over a text list over a column: the column's box at its outline makes the frame a unit wider on the left"),
            ("TopColumnOverRowWidePen", [[[]]],
             ["set=0x0042#*:12:u16=2", "set=0x0042#0:12:u16=2", "set=0x0042#1:12:u16=0", "set=0x0053#*:2:u16=14", "set=0x0056#*:4:u16=8"],
             {i: ["x"] for i in range(1, 4)},
             "a top-level column over a row of one over a column of one, border 14, 8-wide lines: the program measures the row as its box, so the chart is centred 2 further right"),
            ("TopColumnOverStyle9Stack", [[]],
             ["set=0x0042#*:12:u16=2", "set=0x0042#0:12:u16=2", "set=0x0042#1:12:u16=9", "set=0x0053#*:2:u16=12"],
             {i: ["x"] for i in range(1, 3)},
             "a top-level column over a style 9 stack of one box, border 12: the chart is centred on the program's measure of the column, a unit inside it, which reaches 2 further left than the stack's frame"),
            ("TopTextListOverStyle9Stack", [[]],
             ["set=0x0042#*:12:u16=2", "set=0x0042#0:12:u16=5", "set=0x0042#1:12:u16=9", "set=0x0053#*:2:u16=1"],
             {i: ["x"] for i in range(1, 3)},
             "a top-level text list over a style 9 stack of one box, border 1: centred on the program's measure of the list"),
            ("TopColumnOverStyle9StackWidePen", [[]],
             ["set=0x0042#*:12:u16=2", "set=0x0042#0:12:u16=2", "set=0x0042#1:12:u16=9", "set=0x0053#*:2:u16=0", "set=0x0056#*:4:u16=8",
              "set=0x0022#0:10:u16=0", "set=0x0022#0:36:i32=1"],
             {i: ["x"] for i in range(1, 3)},
             "a top-level column over a style 9 stack of one box, 8-wide lines, the page not centred and anchored at its left: the chart starts at the program's measure of the column, 8 further left than its line's reach"),
            ("TopStyle9StackOverRowWidePen", [[]],
             ["set=0x0042#*:12:u16=2", "set=0x0042#0:12:u16=9", "set=0x0042#1:12:u16=0", "set=0x0053#*:2:u16=0", "set=0x0056#*:4:u16=8"],
             {i: ["x"] for i in range(1, 3)},
             "a top-level style 9 stack of a box without a border over a row of one, 8-wide lines: the frame's left line is at the box below's edge, so the chart is centred as if it reached there"),
            ("TopStyle9StackOverRowOverColumnOfTwo", [[[], []]],
             ["set=0x0042#*:12:u16=2", "set=0x0042#0:12:u16=9", "set=0x0042#1:12:u16=0", "set=0x0053#*:2:u16=14", "set=0x0056#*:4:u16=8"],
             {i: ["x"] for i in range(1, 5)},
             "a top-level style 9 stack over a row of one over a column of two, border 14, 8-wide lines: the column's line below its last box counts toward a box packed against it as above it, so the frame stays 8 left of the row's box"),
            ("ColumnBelowNotBehindItsBox", [[[[]]]],
             ["set=0x0042#*:12:u16=2", "set=0x0042#0:12:u16=9", "set=0x0042#1:12:u16=0", "set=0x0053#*:2:u16=14", "set=0x0056#*:4:u16=6"],
             {i: ["x"] for i in range(1, 5)},
             "a column of one box whose own column's line reaches exactly to its rectangle, border 14, 6-wide lines: it isn't behind the box, so nothing is kept clear beyond the line"),
            ("ColumnBelowBehindItsBox", [[[[]]]],
             ["set=0x0042#*:12:u16=2", "set=0x0042#0:12:u16=9", "set=0x0042#1:12:u16=0", "set=0x0053#*:2:u16=14", "set=0x0056#*:4:u16=8"],
             {i: ["x"] for i in range(1, 5)},
             "a column of one box whose own column's line reaches 2 behind its rectangle, border 14, 8-wide lines: the space kept beyond the line is counted from that line, not from the box's outline"),
            ("StackOverTextListOfTwoWidePen", [[[], []], []],
             ["set=0x0042#*:12:u16=5", "set=0x0042#0:12:u16=0", "set=0x0042#1:12:u16=6", "set=0x0053#*:2:u16=14", "set=0x0056#*:4:u16=12"],
             {i: ["x"] for i in range(1, 6)},
             "a stacked box over a text list of two, border 14, 12-wide lines: the list's line counts where it packs toward the box, so the frame is only a unit wider than with the default pen"),
            ("Style7StackOverTextListNoBorderWidePen", [[[]]],
             ["set=0x0042#*:12:u16=5", "set=0x0042#0:12:u16=0", "set=0x0042#1:12:u16=7", "set=0x0053#*:2:u16=0", "set=0x0056#*:4:u16=6"],
             {i: ["x"] for i in range(1, 4)},
             "a style 7 stack of a box without a border over a text list of one, 6-wide lines: the list's line counts at its reach, not a unit further"),
            ("Style7StackLineWidePen", [[[], []], []],
             ["set=0x0042#*:12:u16=5", "set=0x0042#0:12:u16=0", "set=0x0042#1:12:u16=7", "set=0x0053#*:2:u16=1", "set=0x0056#*:4:u16=12"],
             {i: ["x"] for i in range(1, 6)},
             "a style 7 stack under a box, 12-wide lines: the stack's line reaches past the parent's right and counts for centring"),
            ("ColumnOverEnclosingBox", [[[[[]]]]],
             ["set=0x0042#*:12:u16=2", "set=0x0042#0:12:u16=0", "set=0x0042#1:12:u16=6", "set=0x0042#3:12:u16=19", "set=0x0053#*:2:u16=12"],
             {i: ["x"] for i in range(1, 6)},
             "a column whose box encloses a stack, under a stacked box, border 12: the enclosing box counts as a box with nothing below"),
            ("NestedEnclosuresWidenRoot", [[[[[]]]]],
             ["set=0x0042#*:12:u16=2", "set=0x0042#0:12:u16=0", "set=0x0042#1:12:u16=6", "set=0x0042#2:12:u16=19", "set=0x0042#3:12:u16=19", "set=0x0053#*:2:u16=1"],
             {i: ["x"] for i in range(1, 6)},
             "a stacked box enclosing a stack whose box encloses another over a column: the root takes the stacked box's widened width"),
            ("EnclosureWidensStackedBoxAbove", [[[[[]]]]],
             ["set=0x0042#*:12:u16=2", "set=0x0042#0:12:u16=0", "set=0x0042#1:12:u16=6", "set=0x0042#2:12:u16=6", "set=0x0042#3:12:u16=19", "set=0x0053#*:2:u16=1"],
             {i: ["x"] for i in range(1, 6)},
             "a stacked box over a stacked box that encloses a stack: the upper stacked box takes the enclosing box's widened width, the root doesn't"),
            ("NestedEnclosuresKeepRoot", [[[[[]]]]],
             ["set=0x0042#*:12:u16=2", "set=0x0042#0:12:u16=0", "set=0x0042#1:12:u16=6", "set=0x0042#2:12:u16=19", "set=0x0042#3:12:u16=19", "set=0x0053#*:2:u16=1",
              "truncate=0x0023#*:10", "extend=0x0023#*:0100060401010601020601030600"],
             {i: ["x"] for i in range(1, 6)},
             "NestedEnclosuresWidenRoot with each frame left empty by the name above it: the inner encloser is already wider than its stack, so the root keeps its width"),
            ("WideEncloserInEnclosure", [[[[[]]]]],
             ["set=0x0042#*:12:u16=2", "set=0x0042#0:12:u16=0", "set=0x0042#1:12:u16=6", "set=0x0042#2:12:u16=6", "set=0x0042#3:12:u16=19",
              "truncate=0x0023#*:10", "extend=0x0023#*:0100060401010601020601030600"],
             {i: ["x"] for i in range(1, 6)},
             "a stacked box enclosing a box wider than the stack it encloses: that box counts half the difference less than W left of its rectangle"),
            ("ColumnNearerOverThickColumn", [[[], []], []],
             ["set=0x0042#*:12:u16=2", "set=0x0042#0:12:u16=6", "set=0x0053#*:2:u16=14", "set=0x0056#*:4:u16=8"],
             {i: ["x"] for i in range(1, 6)},
             "a top-level stack over a column whose first box has a column of two, border 8, pen 8: the column stands 2 nearer its line, not 4"),
            ("StackOverColumnOfColumns", [[[]], [[], []]],
             ["set=0x0042#*:12:u16=2", "set=0x0042#0:12:u16=6", "set=0x0053#*:2:u16=12"],
             {i: ["x"] for i in range(1, 7)},
             "a stack over a column whose two boxes each have a column below, border 12: the column reaches half the pen inside its line, so the frame's left line is at the stacked box's left"),
            ("StackOverNestedTextList", [[[], []], []],
             ["set=0x0042#*:12:u16=5", "set=0x0042#0:12:u16=6", "set=0x0053#*:2:u16=13"],
             {i: ["x"] for i in range(1, 6)},
             "a stack over a text list whose first box has a text list of two, border 13: the frame's lines are the program's measure of the list + 2W - o, 89, apart"),
            ("EnclosedStackOverColumns", [[[[]]], [[[], []]]],
             ["set=0x0042#*:12:u16=2", "set=0x0042#0:12:u16=0", "set=0x0042#1:12:u16=19", "set=0x0053#*:2:u16=1"],
             {i: ["x"] for i in range(1, 9)},
             "an enclosed stack of two boxes over columns, border 1: each box is centred by its own subtree, so the first, a unit narrower, stands a unit right of the second"),
            ("EnclosedStackOverTextLists", [[[[]]], [[[], []]]],
             ["set=0x0042#*:12:u16=5", "set=0x0042#0:12:u16=0", "set=0x0042#1:12:u16=19", "set=0x0053#*:2:u16=12"],
             {i: ["x"] for i in range(1, 9)},
             "an enclosed stack of two boxes over text lists, border 12: the enclosure runs from the lists' reach to their items' rectangles"),
            ("HairlineStackOfWideBoxes", [[[[]]], [[[], []]]],
             ["set=0x0042#*:12:u16=2", "set=0x0042#0:12:u16=0", "set=0x0042#1:12:u16=6", "set=0x0053#*:2:u16=10"],
             {i: ["Wide Wide Wide Name" if i in (2, 3) else "x", "VP"] for i in range(1, 9)},
             "a hairline stack of two wide boxes over columns, an odd width: the frame's outline starts a unit past its left line, so the chart is centred as the parent alone"),
            ("HairlineStackOverColumnsPen6", [[[[]], [[], []]]],
             ["set=0x0042#*:12:u16=2", "set=0x0042#0:12:u16=0", "set=0x0042#1:12:u16=6", "set=0x0053#*:2:u16=10", "set=0x0056#*:4:u16=6"],
             {i: ["x"] for i in range(1, 8)},
             "a hairline stack under a box of a box over a column of one and one over a column of two, pens 6: the frame is 90 wide and the stacked boxes stand a unit inside its left line"),
            ("StackOverTextListsBorder14", [[[[[]]]], [[]]],
             ["set=0x0042#*:12:u16=5", "set=0x0042#0:12:u16=0", "set=0x0042#1:12:u16=6", "set=0x0053#*:2:u16=14"],
             {i: ["x"] for i in range(1, 8)},
             "a stack under a box of a box over text lists three deep and one over a text list, border 14: the frame is the program's measure + 2W - o, 115, wide, the first box 3 inside its left line"),
            ("Style9OverNestedTextList", [[[[], []]], []],
             ["set=0x0042#*:12:u16=5", "set=0x0042#0:12:u16=0", "set=0x0042#1:12:u16=9", "set=0x0053#*:2:u16=24"],
             {i: ["Frances Long-Name" if i % 3 == 1 else f"Box {i}", "VP"] for i in range(1, 6)},
             "a style 9 stack under a box, of a box over a text list whose item has a list of two and a childless box, border 24: the lists count by the program's measure, so the frame is 322 wide, 15 from the parent's line, the first box 8 inside it")):
        out.append(Recipe(f"Style/{label}", None, [], tree=tree, texts=texts, edits=edits, note=note))
    # Microsoft's edition has no command for a box's shape (0x0053 offset 4): rounded and octagonal boxes by edit
    lots = "Samples/Lots.opx"
    for shape, label in ((1, "Rounded"), (2, "Octagon")):
        edit = [f"set=0x0053#*:4:u16={shape}"]
        kind = label.lower()
        out.append(Recipe(f"Shape/{label}", one, [], edits=edit, note=f"a {kind} box"))
        out.append(Recipe(f"Shape/{label}Chart", lots, [], edits=edit, note=f"every box {kind}"))
        for n, ident in enumerate(BORDER_COMMANDS, 1):
            out.append(Recipe(f"Shape/{label}Border{n}", one, [SELECT_ALL, ident], edits=edit,
                              note=f"a {kind} box, then Boxes > Border Style > {n}"))
        for n in range(1, 9):
            out.append(Recipe(f"Shape/{label}Shadow{n}", one, [SELECT_ALL, 1600 + n], edits=edit,
                              note=f"a {kind} box, then Boxes > Shadow > {n}"))
        out.append(Recipe(f"Shape/{label}Dotted", one, [SELECT_ALL, 2102], edits=edit,
                          note=f"a {kind} box, then Boxes > Border Line Style > Dotted"))
    # A palette whose first entry is 12 34 56, then the box filled with the dialog's first swatch
    palette = "4400" + "1000" + "12345600" + "80000000" * 15
    out.append(Recipe("Palette/FirstSwatch", one, [SELECT_ALL, 511], {"ColorDlgName": _pick(0, 0)},
                      edits=[f"insert=0x0020:0x0090:{palette}"],
                      note="a 16-colour palette whose first entry is 12 34 56; the box filled with the first swatch"))
    return out


def _picture_recipes() -> List[Recipe]:
    one = "Samples/Layout/OneBox.opx"
    return [
        Recipe("Picture/Paste24Bit", one, [_paste(64, 32, 24)], note="a 64 x 32 24-bit bitmap pasted"),
        Recipe("Picture/Paste8Bit", one, [_paste(64, 32, 8)], note="a 64 x 32 8-bit bitmap pasted"),
        Recipe("Picture/Paste4Bit", one, [_paste(64, 32, 4)], note="a 64 x 32 4-bit bitmap pasted"),
        Recipe("Picture/Paste1Bit", one, [_paste(64, 32, 1)], note="a 64 x 32 1-bit bitmap pasted"),
        Recipe("Picture/PasteLarge", one, [_paste(400, 100, 24)], note="a 400 x 100 bitmap, stored in two chunks"),
        Recipe("Picture/PasteScaled", one, [_paste(1000, 800, 8)], note="a 1000 x 800 bitmap, scaled to fit 720 x 576"),
    ]


def _org(items=None, records=(), version="400") -> dict:
    # Items 7, 8, 9 and 0x12 show fields 0-3 (text lines 0, 2, 4 and 6) in the boxes, so the text survives
    # the conversion every import goes through; item 0x2E = 1 says the amounts need no recalculating
    # (docs/format/org.md).
    return {"version": version, "items": {0x2E: "1", 7: "1", 8: "1", 9: "1", 0x12: "1", **(items or {})},
            "records": [list(r) for r in records]}


def _org_recipes() -> List[Recipe]:
    rec = orgfile.record
    tree = [rec({1: 1}, ["Ann", "", "President", "", "Head office", "", "Room 1"]),
            rec({1: 2, 2: 1}, ["Bob", "", "Sales"]), rec({1: 3, 2: 1}, ["Cy", "", "Finance"]),
            rec({1: 4, 2: 2}, ["Di"]), rec({1: 5, 2: 2}, ["Ed"]), rec({1: 6, 2: 3}, ["Flo"])]
    names = {0xB4: "<Name>", 0xB5: "<Phone>", 0xB6: "<Title>", 0xB7: "<Room>"}

    def kids(fields):
        """A manager with two subordinates, the manager's record given these fields."""
        return [rec({1: 1}, ["Top"]), rec({1: 2, 2: 1, **fields}, ["Mid"]), rec({1: 3, 2: 2}, ["Low A"]),
                rec({1: 4, 2: 2}, ["Low B"])]

    out = [Recipe("Org/Tree", "", [], note="a .ORG chart of six boxes on three levels, with field names", org=_org(names, tree))]
    for version in ("300", "499"):
        out.append(Recipe(f"Org/Version{version}", "", [], note=f"a version {version} .ORG chart",
                          org=_org(records=tree, version=version)))
    out += [
        Recipe("Org/OemText", "", [], note="text in code page 437: bytes 0x82, 0x81 and 0x9C for é, ü and £",
               org=_org(records=[rec({1: 1}, ["Caf\u00e9 M\u00fcller", "", "\u00a35"])])),
        Recipe("Org/HiddenBox", "", [], note="record field 5 = 1: a hidden box, which the conversion after the import removes",
               org=_org(records=[rec({1: 1}, ["Top"]), rec({1: 2, 2: 1, 5: 1}, ["Hidden"]), rec({1: 3, 2: 1}, ["Shown"])])),
        Recipe("Org/Assistant", "", [], note="record field 5 = 2: an assistant",
               org=_org(records=[rec({1: 1}, ["Top"]), rec({1: 2, 2: 1, 5: 2}, ["Assistant"]), rec({1: 3, 2: 1}, ["Staff"])])),
        Recipe("Org/LineStyles", "", [], note="record field 6: 0 no drop line to the box, 2 a dotted one, 1 the group's line",
               org=_org(records=[rec({1: 1}, ["Top"]), rec({1: 2, 2: 1, 6: 0}, ["No line"]), rec({1: 3, 2: 1, 6: 2}, ["Dotted"]),
                                 rec({1: 4, 2: 1, 6: 1}, ["Solid"])])),
        Recipe("Org/BoxStyles", "", [], note="record fields 7 and 8: box styles 2 to 7, one box each",
               org=_org(records=[rec({1: 1}, ["Top"])] + [rec({1: n, 2: 1, 7: n, 8: 1}, [f"Style {n}"]) for n in range(2, 8)])),
        Recipe("Org/DefaultBoxStyle", "", [], note="item 0x22 = 2: every box dashed",
               org=_org({0x22: "2"}, tree)),
        Recipe("Org/FontStyles", "", [], note="item 0x70 = 132: the name field bold, the title italic, the other fields underlined (the conversion drops the underline)",
               org=_org({0x70: "132"}, tree)),
        Recipe("Org/Title", "", [], note="items 0x7B-0x7D: the chart title's three lines",
               org=_org({0x7B: "Company", 0x7C: "Organization", 0x7D: "1995"}, tree)),
        Recipe("Org/PrinterEdge", "", [], note="item 0xE = 1: a printer edge allowance of 36",
               org=_org({0xE: "1"}, tree)),
        Recipe("Org/LowestLevelStyle", "", [], note="item 0xF = 8: the lowest level as a text list, the level above as a column",
               org=_org({0xF: "8"}, tree)),
    ]
    only = {7: "1", 8: "0", 9: "0", 0x12: "0"}  # the ordinary template shows field 0 alone
    staff = [rec({1: 1}, ["Top", "", "President", "", "Room 1"]),
             rec({1: 2, 2: 1, 5: 2}, ["Asst", "", "Helper", "", "Desk"]),
             rec({1: 3, 2: 1, 12: 4, 13: 1}, ["Mid", "", "Manager", "", "Room 2"]),
             rec({1: 4, 2: 3}, ["Low A", "", "Clerk", "", "Room 3"]), rec({1: 5, 2: 3}, ["Low B", "", "Typist", "", "Room 4"])]
    paid = [rec({1: 1}, ["Top"], ["100", "200"]), rec({1: 2, 2: 1, 5: 2}, ["Asst"], ["10", "20"]),
            rec({1: 3, 2: 1}, ["Mid"], ["30", "40"]), rec({1: 4, 2: 3}, ["Low"], ["50", "60"])]
    deep = [rec({1: 1}, ["L1"]), rec({1: 2, 2: 1}, ["L2"]), rec({1: 3, 2: 2}, ["L3a"]), rec({1: 4, 2: 2}, ["L3b"]),
            rec({1: 5, 2: 3}, ["L4a"]), rec({1: 6, 2: 3}, ["L4b"])]
    out += [
        Recipe("Org/TemplateSets", "", [], note="items 7, 0x16 and 0x1D: ordinary boxes show field 0, boxes in a column "
               "(the middle box's subordinates, field 12 = 4) field 1, assistants field 2",
               org=_org({**only, 0x16: "1", 0x1D: "1"}, staff)),
        Recipe("Org/TextListBranch", "", [], note="record field 12 = 2: the middle box's branch is a text list, whose "
               "boxes show field 0 alone though the ordinary template shows fields 0 and 1",
               org=_org({8: "1", 9: "0", 0x12: "0"}, [rec({1: 1}, ["Top", "", "President"]),
                                                    rec({1: 2, 2: 1, 12: 2, 13: 1}, ["Mid", "", "Manager"]),
                                                    rec({1: 3, 2: 2}, ["Low", "", "Clerk"]),
                                                    rec({1: 4, 2: 3}, ["Lower", "", "Typist"])])),
        Recipe("Org/NameLast", "", [], note="item 0x2C = 1: the title comes before the name, and the conversion makes "
               "the title its Name field",
               org=_org({**only, 8: "1", 0x2C: "1"}, tree)),
        Recipe("Org/AmountLevels", "", [], note="items 0x41, 0x42 show two amounts; 0x75 = 1 leaves amount 0 out of the "
               "top box and 0x76 = 2 amount 1 out of the lowest level's boxes and the assistant",
               org=_org({**only, 0x1B: "1", 0x41: "1", 0x42: "1", 0x75: "1", 0x76: "2"}, paid)),
        Recipe("Org/HidesAmounts", "", [], note="record field 17 = 1 on the middle box: it shows no amounts",
               org=_org({**only, 0x1B: "1", 0x41: "1", 0x42: "1"},
                        [r if r[0] != "3" else r[:16] + ["1"] + r[17:] for r in paid])),
        Recipe("Org/FiveFields", "", [], note="items 7, 8, 9, 0x12 and 0x41: the boxes show four text fields and an "
               "amount, and the conversion keeps the first four",
               org=_org({0x41: "1"}, [rec({1: 1}, ["Ann", "", "President", "", "Room 1", "", "Ext 1"], ["5"]),
                                      rec({1: 2, 2: 1}, ["Bob", "", "Sales", "", "Room 2", "", "Ext 2"], ["6"])])),
        Recipe("Org/NameFormat", "", [], note="version 499, item 0x55 = 4 and field 0 named Name: the import shows "
               "\"J. Q. Public, Jr.\", but the conversion drops the name format",
               org=_org({0x55: "4", 0xB4: "Name"}, [rec({1: 1}, ["John Quincy Public, Jr.", "", "President"])], "499")),
        Recipe("Org/LowestLevelStyle14", "", [], note="item 0xF = 14 on four levels: the three lowest a column, a column "
               "and a stack", org=_org({0xF: "14"}, deep)),
    ]
    for code in range(1, 7):
        out.append(Recipe(f"Org/GroupStyle{code}", "", [], note=f"record fields 12 and 13: style code {code} for the middle box's subordinates"
                          + (" (the conversion makes style 1 a row)" if code == 1 else ""),
                          org=_org(records=kids({12: code, 13: 1}))))
    out += [
        Recipe("Org/MarkerLines", "", [], note="marker lines: an @ line on the frame's first line keeps its text at font size "
               "code 1, a later @ line and a ] line lose their field, a ^ line is emptied, and a ) line hides nothing",
               org=_org(records=[rec({1: 1}, ["Top"]), rec({1: 2, 2: 1}, ["@at", "", "Title"]),
                                 rec({1: 3, 2: 1}, ["Ann", "", "@at", "", "]x"]), rec({1: 4, 2: 1}, ["^c", "", "Clerk"]),
                                 rec({1: 5, 2: 1}, [")p", ")q"]), rec({1: 6, 2: 5}, ["Below"])])),
        Recipe("Org/GreaterThanLines", "", [], note="> lines: a box without subordinates gets a text list below it, a box "
               "for each > line; a box with subordinates keeps its > line as text",
               org=_org(records=[rec({1: 1}, ["Top"]), rec({1: 2, 2: 1}, ["Mid", "", ">One", "", "Room", "", ">Two"]),
                                 rec({1: 3, 2: 1}, [">Kept"]), rec({1: 4, 2: 3}, ["Low"])])),
        Recipe("Org/AtLineLevel", "", [], note="item 0x2C = 1 puts field 0 last; no ordinary box at its level fills "
               "fields 1-3, so an @ line in field 0 is the frame's first line and keeps its text",
               org=_org({0x2C: "1"}, [rec({1: 1}, ["Top", "", "Chief"]), rec({1: 2, 2: 1}, ["@at"]),
                                      rec({1: 3, 2: 1, 5: 2}, ["Asst", "", "Helper"]), rec({1: 4, 2: 1}, ["Staff", "", "^gone"])])),
        Recipe("Org/DeepestLevel", "", [], note="item 0x75 = 2 leaves amount 0 out at the chart's deepest level only: "
               "A1, at the bottom of a shorter branch, keeps it",
               org=_org({**only, 0x41: "1", 0x75: "2"}, [rec({1: 1}, ["T"], ["1"]), rec({1: 2, 2: 1}, ["A"], ["2"]),
                                                         rec({1: 3, 2: 2}, ["A1"], ["3"]), rec({1: 4, 2: 1}, ["B"], ["4"]),
                                                         rec({1: 5, 2: 4}, ["B1"], ["5"]), rec({1: 6, 2: 5}, ["B2"], ["6"])])),
        Recipe("Org/Field17DeepestLevel", "", [], note="record field 17 at the deepest level: Low A, whose manager sets its "
               "group's style with field 13, shows no amount; Low B, in a group styled by item 0x0F, does",
               org=_org({**only, 0x41: "1"}, [rec({1: 1}, ["Top"], ["1"]), rec({1: 2, 2: 1, 12: 0, 13: 1}, ["Mid A"], ["2"]),
                                             rec({1: 3, 2: 2, 17: 1}, ["Low A"], ["3"]), rec({1: 4, 2: 1}, ["Mid B"], ["4"]),
                                             rec({1: 5, 2: 4, 17: 1}, ["Low B"], ["5"])])),
        Recipe("Org/OrphanRow", "", [], note="item 0xF = 2 makes the lowest level a text list, but the orphan's group is "
               "a row, and the group above it is no longer the lowest",
               org=_org({0xF: "2"}, [rec({1: 1}, ["Top"]), rec({1: 2, 2: 1}, ["Mid"]), rec({1: 9, 2: 7}, ["Orphan"])])),
        Recipe("Org/BranchOrder", "", [], note="B makes its subordinates' group a text list; Low's record comes before "
               "its manager Mid's, so Low passes the branch on to nobody and Below's group is a row",
               org=_org({}, [rec({1: 1}, ["Top"]), rec({1: 2, 2: 1, 12: 2, 13: 1}, ["B"]), rec({1: 5, 2: 4}, ["Below"]),
                             rec({1: 4, 2: 3}, ["Low"]), rec({1: 3, 2: 2}, ["Mid"])])),
        Recipe("Org/PairsSplit", "", [], note="item 0xF = 5: pairs with an ordinary box first and three assistants; the "
               "group below keeps the whole group's lines past its first places",
               org=_org({0xF: "5"}, [rec({1: 1}, ["Top"]), rec({1: 2, 2: 1}, ["Mid"]), rec({1: 3, 2: 2, 6: 2}, ["Staff"]),
                                     rec({1: 4, 2: 2, 5: 2, 6: 0}, ["Asst 1"]), rec({1: 5, 2: 2, 5: 2, 6: 2}, ["Asst 2"]),
                                     rec({1: 6, 2: 2, 5: 2, 6: 0}, ["Asst 3"])])),
        Recipe("Org/SharedIds", "", [], note="two records with id 6: W's manager is Shallow, the first in group order "
               "(manager 1's group before manager 5's), though Deep's record comes first",
               org=_org({**only}, [rec({1: 1}, ["Top"]), rec({1: 5, 2: 1}, ["X"]), rec({1: 6, 2: 5}, ["Deep"]),
                                   rec({1: 6, 2: 1}, ["Shallow"]), rec({1: 9, 2: 6}, ["W"])])),
        Recipe("Org/HiddenOrder", "", [], note="two hidden boxes, H2 below H1 though H1's record comes first: H2 goes "
               "first, so the group C's group moves into keeps its number",
               org=_org({**only, 0x15: "1", 0x1B: "1"}, [rec({1: 1}, ["A"]), rec({1: 6, 2: 2, 5: 1}, ["H1"]),
                                                       rec({1: 7, 2: 6, 5: 2, 6: 2}, ["S"]), rec({1: 2, 2: 1}, ["B"]),
                                                       rec({1: 11, 2: 6, 5: 1}, ["H2"]), rec({1: 9, 2: 2, 6: 0}, ["C"])])),
        Recipe("Org/HiddenLines", "", [], note="a hidden box's assistants join the assistants above, going in after them "
               "with the lines their own group laid out: E and F keep their dotted drops, H, past the pairs layout of "
               "three assistants, has the default line",
               org=_org({**only, 0x15: "1", 0x1B: "1"}, [rec({1: 2}, ["Top"]), rec({1: 3, 2: 2}, ["Mid"]),
                                                       rec({1: 4, 2: 3, 5: 2}, ["Asst C"]), rec({1: 9, 2: 3, 5: 2}, ["Asst G"]),
                                                       rec({1: 5, 2: 3, 5: 1}, ["Hidden"]), rec({1: 6, 2: 5, 5: 2, 6: 2}, ["E"]),
                                                       rec({1: 7, 2: 5, 5: 2, 6: 2}, ["F"]), rec({1: 8, 2: 5, 5: 2, 6: 2}, ["H"])])),
        Recipe("Org/OrphanGroups", "", [], note="orphans make a group for each missing manager id, and the groups go in "
               "one at a time under the first box without subordinates then: the assistant B under Top, then C and D "
               "under B; an orphan group of assistants alone may have subordinates",
               org=_org({**only, 0x15: "1", 0x1B: "1"}, [rec({1: 2}, ["Top"]), rec({1: 6, 2: 5, 5: 2}, ["B"]),
                                                       rec({1: 18, 2: 16, 5: 2}, ["C"]), rec({1: 20, 2: 16}, ["D"])])),
        Recipe("Org/HiddenTarget", "", [], note="in a group whose boxes are all hidden, H1's subordinate C is the target; "
               "the program loses H2's assistant O, and after that only H3's assistant E, so F joins C",
               org=_org({**only, 0x15: "1", 0x1B: "1"}, [rec({1: 2}, ["Top"]), rec({1: 3, 2: 2, 5: 1}, ["H1"]),
                                                       rec({1: 4, 2: 3}, ["C"]), rec({1: 8, 2: 2, 5: 1}, ["H2"]),
                                                       rec({1: 10, 2: 8, 5: 2}, ["O"]), rec({1: 12, 2: 2, 5: 1}, ["H3"]),
                                                       rec({1: 13, 2: 12, 5: 2}, ["E"]), rec({1: 15, 2: 12}, ["F"])])),
        Recipe("Org/LostBranch", "", [], note="P's boxes are all hidden and H2 has the assistant E and F, so the "
               "branch is lost; P isn't hidden, so the hidden-box pass then stops: the hidden Q stays with Z below it",
               org=_org({**only, 0x15: "1", 0x1B: "1"}, [rec({1: 2}, ["Top"]), rec({1: 3, 2: 2}, ["P"]),
                                                       rec({1: 4, 2: 3, 5: 1}, ["H1"]), rec({1: 5, 2: 4}, ["C"]),
                                                       rec({1: 6, 2: 3, 5: 1}, ["H2"]), rec({1: 7, 2: 6, 5: 2}, ["E"]),
                                                       rec({1: 8, 2: 6}, ["F"]), rec({1: 9, 2: 2, 5: 1}, ["Q"]),
                                                       rec({1: 10, 2: 9}, ["Z"])])),
        Recipe("Org/EmptyAssistant", "", [], note="item 0xF = 2: an assistant in a text list that shows none of the kept "
               "fields, beside another assistant that shows text, right-aligns the empty text of the field its template "
               "shows (item 0x1C: field 1)",
               org=_org({7: "1", 8: "1", 9: "0", 0x12: "0", 0xF: "2", 0x1C: "1"},
                        [rec({1: 1}, ["Top"]), rec({1: 2, 2: 1, 5: 2}, ["x"]), rec({1: 3, 2: 1}, ["B", "", "b"]),
                         rec({1: 4, 2: 1, 5: 2}, ["C", "", "c"])])),
    ]
    return out


def _edition_recipes() -> List[Recipe]:
    """Charts marked as another edition's (writer id 2), which the program converts as it opens them
    (docs/format/versions.md#opening-a-chart-from-another-edition). Each is a sample the program wrote, with the writer
    id and the feature set by edits, so that a conversion of the same bytes can be compared with what it saves."""
    other = "set=0x0002:2:u16=2"
    generated = "Samples/Generated/"

    def hide(*boxes):
        return [f"set=0x0051#{b}:6:u16=1" for b in boxes]

    return [
        # The base of Edition/HiddenAssistantsAbove: groups 0 to 5, an assistant of the top box, and below its silent
        # position B, over C and D, C over assistant A2 and E.
        Recipe("Structure/AssistantsBelowAssistants", "", [], tree=["A", [["A", []], []]],
               texts={1: ["R"], 2: ["A"], 4: ["B"], 5: ["C"], 6: ["D"], 7: ["A2"], 9: ["E"]},
               note="an assistant of the top box, and below its silent position a branch with assistants two levels down"),
        Recipe("Edition/HiddenAssistantsAbove", generated + "Structure/AssistantsBelowAssistants.opx", [],
               edits=[other, *hide(1, 3, 4)],
               note="A, B and C hidden: A's group loses its only assistant before A2 comes up, so A2's group takes its place"),
        Recipe("Edition/HiddenAssistant", generated + "Structure/AssistantAndSubordinate.opx", [], edits=[other, *hide(1)],
               note="the only assistant hidden: its group goes, and the subordinate below its silent position hangs from the top box"),
        Recipe("Edition/HiddenCoManager", generated + "Structure/CoManagers.opx", [], edits=[other, *hide(1)],
               note="the first of two co-managers hidden"),
        Recipe("Edition/HiddenTopBoxLines", generated + "Lines/StyleDotted.opx", [], edits=[other, *hide(1)],
               note="the middle top box hidden: its two subordinates take its place among the top boxes, and the dotted segments move"),
        Recipe("Edition/HiddenTopBox", generated + "Connector/BottomToBottom.opx", [], edits=[other, *hide(1)],
               note="a top box hidden: its subordinates take its place, and the connector between them is renumbered"),
        Recipe("Edition/HiddenConnectedBox", generated + "Connector/BottomToBottom.opx", [], edits=[other, *hide(3)],
               note="a box a connector starts from hidden: the connector goes"),
        Recipe("Edition/HiddenBranchConnected", generated + "Connector/BottomToBottom.opx", [],
               edits=[other, "set=0x0051#1:8:u16=1"],
               note="a hidden branch below a top box, with a connector between its boxes: the branch and the connector go"),
        Recipe("Edition/Spacing", generated + "Style/Style5.opx", [], edits=[other, "set=0x0054#0:10:u16=40"],
               note="the canvas's spacing changed: every group is reset, and each text list's boxes keep a 0x0054 with a stacking gap of 0"),
    ]


def _text(data: bytes, employee=None, manager=None, ext="TXT") -> dict:
    return {"data": data, "ext": ext, "employee": employee, "manager": manager}


def _text_recipes() -> List[Recipe]:
    """Text files imported (docs/format/text.md), each kept beside the chart the program saved, with a .json saying how
    its columns were matched."""
    return [
        Recipe("TextImport/Quotes", "", [], note="a quote quotes in a comma file and is dropped; \"\" inside quotes "
               "gives nothing", text=_text(b'"Smith, John","B""C"\r\nab"c,d"e,f\r\n')),
        Recipe("TextImport/Tab", "", [], note="a .TAB file: fields end at tabs, and quotes and commas are text",
               text=_text(b'"a,b"\t"c"\r\nd\te\r\n', ext="TAB")),
        Recipe("TextImport/LineEnds", "", [], note="a record ends at a carriage return; line feeds are dropped; the "
               "last line, without one, is no record", text=_text(b"a\nb,c\rd,e\r\nlast,line")),
        Recipe("TextImport/FieldCount", "", [], note="the first record has two fields, so the import ends before the "
               "second, which has three", text=_text(b"Ann,x\r\nBob,y,z\r\nCy\r\n")),
        Recipe("TextImport/RecordSize", "", [], note="the second record's third field doesn't fit in its 3000 bytes",
               text=_text(b"Boss,,z\r\nAnn," + b"x" * 2994 + b",t\r\n", [0], [1])),
        Recipe("TextImport/Managers", "", [], note="column 2 names each box's manager; Nobody names no box, so C goes "
               "below the first box with no subordinates", text=_text(b"R,\r\nA,R\r\nB,R\r\nC,Nobody\r\n", [0], [1])),
        Recipe("TextImport/NameColumns", "", [], note="the employee's name is columns 1 and 0, the manager's column 2; "
               "names match in any case, but not with a trailing space",
               text=_text(b"Smith,John,,Boss\r\nRoe,Ann,JOHN SMITH,VP\r\nDay,Cy,john smith,VP\r\nLee,Bo,Cy Day ,Clerk\r\n",
                          [1, 0], [2])),
        Recipe("TextImport/LongNames", "", [], note="names are compared to 30 characters",
               text=_text(b"Alexander Maximilian Worthington III,\r\nBob,Alexander Maximilian WorthingtQQ\r\n"
                          b"Cat,Alexander Maximilian Worthing\r\n", [0], [1])),
        Recipe("TextImport/TopGroup", "", [], note="the top group is the first not placed below a box: the third made",
               text=_text(b"t,Ann,Z\r\nu,Bob,Ann\r\nv,Cy,Ann\r\nw,Z,\r\n", [1], [2])),
        Recipe("TextImport/Unnamed", "", [], note="no names: a box at the top, then groups of ten below the first box "
               "with no subordinates", text=_text(b"".join(b"B%d,%d\r\n" % (i, i) for i in range(25)))),
        Recipe("TextImport/EmployeeOnly", "", [], note="only the employee's columns matched, 0 and 2: their field is "
               "both, and the tree is as with no names", text=_text(b"A,x,a\r\nB,y,b\r\n", [0, 2], [])),
        Recipe("TextImport/KeptFields", "", [], note="the manager's column 1 makes no field, so the conversion adds a "
               "new field 1, Comment 2", text=_text(b"Ann,,Boss,x\r\nBob,Ann,Clerk,y\r\n", [0], [1])),
        Recipe("TextImport/Loop", "", [], note="A and B are each other's managers: the program refuses the file",
               text=_text(b"R,\r\nA,B\r\nB,A\r\n", [0], [1])),
    ]


RECIPES: List[Recipe] = (_menu_recipes() + _colour_recipes() + _font_recipes() + _structure_recipes()
                         + _picture_recipes() + _edited_recipes() + _org_recipes() + _edition_recipes()
                         + _text_recipes())


def _base(recipe: Recipe) -> bytes:
    if recipe.text is not None:
        return recipe.text["data"]
    if recipe.org is not None:
        return orgfile.build(**recipe.org)
    if recipe.tree is not None:
        return trees.build(recipe.tree, texts=dict(recipe.texts or {}))
    with open(os.path.join(REPO_DIR, recipe.base), "rb") as f:
        return f.read()


def make(chart: OrgChart, recipe: Recipe) -> dict:
    data = _base(recipe)
    if recipe.edits:
        data = mutate.edit(data, list(recipe.edits))
    if recipe.org is not None:
        # The program picks the importer by the extension. An import returns no loader code, so the
        # chart is taken once the open ran without error.
        verdict = chart.open(data, name="C:\\CHART.ORG")
        accepted = verdict.error is None
    elif recipe.text is not None:
        from .textcorpus import match

        matched = recipe.text["employee"] is not None
        verdict = chart.open(data, name=f"C:\\CHART.{recipe.text['ext']}",
                             answers={"name of its manager": 6 if matched else 7, "same number of fields": 6},
                             dialogs={"PASTEDLG": match(recipe.text["employee"], recipe.text["manager"])} if matched else {})
        accepted = verdict.error is None
    else:
        verdict = chart.open(data)
        accepted = verdict.accepted
    result = {"name": recipe.name, "base": recipe.base, "note": recipe.note,
              "commands": [getattr(c, "__doc__", None) or repr(c) if callable(c) else c for c in recipe.commands]}
    if recipe.tree is not None:
        result["tree"] = recipe.tree
        result["texts"] = {str(b): list(lines) for b, lines in sorted((recipe.texts or {}).items())}
    if recipe.edits:
        result["edits"] = list(recipe.edits)
    if recipe.org is not None:
        result["org"] = {"version": recipe.org["version"],
                         "items": {f"0x{n:02X}": v for n, v in sorted(recipe.org["items"].items())},
                         # each record's non-empty fields, by number
                         "records": [{str(i): f for i, f in enumerate(r, 1) if f} for r in recipe.org["records"]]}
        result["source"] = recipe.name + ".org"
        result["data"] = data
    if recipe.text is not None:
        result["text"] = {k: recipe.text[k] for k in ("ext", "employee", "manager")}
        result["source"] = recipe.name + "." + recipe.text["ext"].lower()
        result["data"] = data
    if not accepted:
        result["error"] = f"base not accepted: {verdict}"
        return result
    ui = UI(chart)
    for name, script in recipe.dialogs.items():
        ui.answer(name, script)
    refused = []
    try:
        for step in recipe.commands:
            try:
                if callable(step):
                    step(ui)
                else:
                    ui.command(step)
            except CommandDisabled as exc:
                refused.append(str(exc))
        ui.restore_view()
        saved = chart.save()
    except EmuError as exc:
        result["error"] = str(exc)
        return result
    result.update(refused=refused, messages=list(chart.emu.messages), saved=saved,
                  dialogs=[d[0] for d in chart.emu.state.get("dialogs_run", [])])
    return result


def main(argv: Sequence[str] = None) -> int:
    ap = argparse.ArgumentParser(prog="orgharness.generate", description=__doc__,
                                 formatter_class=argparse.RawDescriptionHelpFormatter)
    ap.add_argument("outdir")
    ap.add_argument("--only", action="append", help="recipe name prefix (repeatable)")
    args = ap.parse_args(argv)
    chart = OrgChart()
    manifest_path = os.path.join(args.outdir, "manifest.json")
    previous = []
    if args.only and os.path.exists(manifest_path):
        with open(manifest_path) as f:
            previous = json.load(f)  # keep the entries of recipes not run this time
    manifest = []
    failed = 0
    for recipe in RECIPES:
        if args.only and not any(recipe.name.startswith(p) for p in args.only):
            continue
        result = make(chart, recipe)
        saved = result.pop("saved", None)
        source = result.pop("data", None)
        if source is not None:
            path = os.path.join(args.outdir, result["source"])
            os.makedirs(os.path.dirname(path), exist_ok=True)
            with open(path, "wb") as f:
                f.write(source)
            if "text" in result:  # how the columns were matched, for the C# tests
                with open(os.path.join(args.outdir, recipe.name + ".json"), "w") as f:
                    json.dump({"employee": result["text"]["employee"], "manager": result["text"]["manager"]}, f)
        if saved:
            path = os.path.join(args.outdir, recipe.name + ".opx")
            os.makedirs(os.path.dirname(path), exist_ok=True)
            with open(path, "wb") as f:
                f.write(saved)
            result["file"] = os.path.relpath(path, args.outdir)
        else:
            failed += 1
        manifest.append(result)
        status = result.get("error") or ("refused: " + "; ".join(result["refused"]) if result.get("refused") else "ok")
        print(f"{recipe.name:28} {status}")
    os.makedirs(args.outdir, exist_ok=True)
    done = {m["name"] for m in manifest}
    manifest = [m for m in previous if m["name"] not in done] + manifest
    with open(manifest_path, "w") as f:
        json.dump(sorted(manifest, key=lambda m: m["name"]), f, indent=2)
    return 1 if failed else 0


if __name__ == "__main__":
    sys.exit(main())
