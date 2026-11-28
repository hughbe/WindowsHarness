"""The experiments behind Notes.md's findings, kept so they can be run again.

Each test changes a sample the way the experiment did and checks what the
program does with it: what it draws (the printed, metafile output), what it
saves, or what its dialogs offer.
"""

import os
import struct

import pytest

from orgharness import generate, mutate, opx
from orgharness.app import OrgChart
from orgharness.scene import Scene
from orgharness.ui import UI

from conftest import REPO, read

ONE_BOX = os.path.join(REPO, "Samples", "Layout", "OneBox.opx")
LOTS = os.path.join(REPO, "Samples", "Lots.opx")
SHADOW = os.path.join(REPO, "Samples", "Shadow", "ShadowBottom.opx")
LINE = os.path.join(REPO, "Samples", "Generated", "Draw", "LineStraight.opx")


@pytest.fixture(scope="module")
def chart():
    return OrgChart()


def _sections(tree):
    """Every section with the path of section ids leading to it."""
    found = []

    def walk(item, path):
        for child in item.children:
            if child.is_section:
                found.append((child, path + [child.id]))
                walk(child, path + [child.id])

    walk(tree.root, [])
    return found


def _insert_after(section, after_id, record_id, payload):
    index = next(i for i, child in enumerate(section.children) if child.id == after_id) + 1
    section.children.insert(index, opx.Item(id=record_id, offset=0, payload=bytearray(payload)))


def _canvas(tree):
    return next(s for s, path in _sections(tree) if path[-1] == 0x4003)


def _texts(verdict):
    return [call[2][1].decode("cp1252") for call in verdict.drawing["metafile"] if call[0] == "Text"]


# §5.9 Name formats


def _named(name, fmt):
    """OneBox with its Name field holding `name` and drawn in name format `fmt`."""
    tree = opx.parse(read(ONE_BOX))
    sections = _sections(tree)
    fields = next(s for s, path in sections if path[-1] == 0x4008 and 0x4007 in path)
    next(c for c in fields.children if c.id == 0x0060).payload = bytearray(name.encode("cp1252") + b"\0")
    style = next(s for s, path in sections if path[-2:] == [0x4008, 0x4010] and 0x4007 in path)
    style.children.append(opx.Item(id=0x0061, offset=0, payload=bytearray(struct.pack("<HHI", 8, fmt, 0))))
    definitions = next(s for s, path in sections if path[-1] == 0x4008 and 0x4005 in path)
    next(c for c in definitions.children if c.id == 0x0012).payload[0:2] = struct.pack("<H", 1)
    return opx.serialize(tree)


@pytest.mark.parametrize("name, fmt, shown", [
    ("Ludwig van Beethoven", 2, "Ludwig van Beethoven"),
    ("Ludwig van Beethoven", 4, "L. van Beethoven"),
    ("Ludwig van Beethoven", 7, "van Beethoven"),
    ("Ludwig van Beethoven", 15, "van Beethoven, Ludwig"),
    ("Ludwig van Beethoven", 18, "van Beethoven, L."),
    ("Anna Van Dyke Smith", 2, "Anna V. Smith"),
    ("Mary\\Ann\\ Lee", 2, "Mary Lee"),
    ("Mary \\Ann Lee\\", 15, "Ann Lee, Mary"),
    ("John Quincy Public, Jr.", 2, "John Q. Public, Jr."),
])
def test_name_formats_are_applied_when_drawn(chart, name, fmt, shown):
    verdict = chart.open(_named(name, fmt), metafile=True)
    assert verdict.accepted
    assert shown in _texts(verdict)


def test_names_are_stored_as_typed(chart):
    saved = chart.open(_named("John Quincy Public, Jr.", 2), save=True).saved
    names = [bytes(r.payload) for r in opx.parse(saved).find(0x0060)]
    assert b"John Quincy Public, Jr.\0" in names
    assert "John Q. Public, Jr." in _texts(chart.open(saved, metafile=True))


# Unused fields


@pytest.mark.parametrize("field", ["0x0021:2:u16", "0x0022:6:u16"])
def test_unused_fields_change_nothing_and_are_written_as_zero(chart, field):
    data = read(LOTS)
    base = chart.open(data, metafile=True)
    for value in (1, 0x1234, 0xFFFF):
        verdict = chart.open(mutate.edit(data, [f"set={field}={value}"]), metafile=True, save=True)
        assert verdict.drawing["metafile"] == base.drawing["metafile"]
        record, offset, _ = field.split(":")
        payload = opx.parse(verdict.saved).find(int(record, 16))[0].payload
        assert payload[int(offset):int(offset) + 2] == b"\0\0"


# 0x0092 offset 12: the shadow's highlight colour


def _outline_colours(chart, shadow_type):
    data = mutate.edit(read(SHADOW), [f"set=0x0092#1:2:u16={shadow_type}",
                                      "set=0x0092#1:8:hex=00ff00", "set=0x0092#1:12:hex=0000ff"])
    lines = {}
    for call in chart.open(data, metafile=True).drawing["metafile"]:
        if call[0] == "Line":
            lines.setdefault(call[2][2]["colour"] & 0xFFFFFF, []).append((call[2][0], call[2][1]))
    return lines


def test_shadow_highlight_colours_the_outline_away_from_the_shadow(chart):
    # Type 5: the shadow colour (offset 8) one unit towards (-h, -v), the highlight (offset 12) one unit the other way.
    lines = _outline_colours(chart, 5)
    assert ((4, 4), (160, 4)) in lines[0x00FF00]
    assert ((6, 6), (162, 6)) in lines[0xFF0000]


def test_shadow_type_6_swaps_the_two_colours(chart):
    lines = _outline_colours(chart, 6)
    assert ((4, 4), (160, 4)) in lines[0xFF0000]
    assert ((6, 6), (162, 6)) in lines[0x00FF00]


# Text-style property 0x01 bit 2: underline


def test_underline_is_drawn_and_kept_on_save(chart):
    tree = opx.parse(read(ONE_BOX))
    style = next(s for s, path in _sections(tree) if path[-2:] == [0x4008, 0x4010] and 0x4007 in path)
    style.children.append(opx.Item(id=0x0061, offset=0, payload=bytearray(struct.pack("<HHI", 1, 4 | 1, 0))))
    saved = chart.open(opx.serialize(tree), save=True).saved
    verdict = chart.open(saved, metafile=True)
    font = next(call[2][2] for call in verdict.drawing["metafile"] if call[0] == "Text" and call[2][1] == b"Name")
    assert (font["weight"], font["underline"]) == (700, 1)


# 0x0094 arrowheads


def _arrowed_line(thickness):
    tree = opx.parse(read(LINE))
    line = next(s for s, path in _sections(tree) if path[-1] == 0x400E)
    _insert_after(line, 0x0083, 0x0094, struct.pack("<7H", 14, 0, 0, 0, 1, 0, 0))  # end 1
    _insert_after(line, 0x0083, 0x0056, struct.pack("<5HI", 14, 1, thickness, 0, 0, 0)[:14])
    return opx.serialize(tree)


def _heads(verdict):
    return [call[2][0] for call in verdict.drawing["metafile"] if call[0] == "Polygon" and len(call[2][0]) == 3]


def test_arrowhead_is_a_triangle_the_line_stops_inside(chart):
    verdict = chart.open(_arrowed_line(2), metafile=True, save=True)
    assert _heads(verdict) == [((490, 300), (482, 305), (482, 295))]
    lines = [(c[2][0], c[2][1]) for c in verdict.drawing["metafile"] if c[0] == "Line" and c[2][0][1] == 300]
    assert lines == [((190, 300), (485, 300))]
    assert len(opx.parse(verdict.saved).find(0x0094)) == 1


@pytest.mark.parametrize("thickness, head", [
    (1, ((490, 299), (482, 304), (482, 294))),  # thin lines get the head of thickness 2
    (4, ((490, 301), (473, 311), (473, 291))),
    (8, ((490, 303), (456, 323), (456, 283))),
])
def test_arrowhead_grows_with_the_line(chart, thickness, head):
    assert _heads(chart.open(_arrowed_line(thickness), metafile=True)) == [head]


# 0x0090 palette and 0x0091 embedded size


def _with_canvas_record(record_id, payload):
    tree = opx.parse(read(ONE_BOX))
    _insert_after(_canvas(tree), 0x0020, record_id, payload)
    return opx.serialize(tree)


def _fill_after_top_left_swatch(chart, data):
    assert chart.open(data).accepted
    ui = UI(chart)
    ui.command(1101)  # select all
    ui.answer("ColorDlgName", generate._pick(generate.SWATCH_X[0], generate.SWATCH_Y[0]))
    ui.command(511)  # Boxes > Color...
    ui.restore_view()
    saved = opx.parse(chart.save())
    return bytes(saved.find(0x0051)[0].payload[28:31]), saved.find(0x0090)


def test_palette_replaces_the_colour_dialogs_swatches(chart):
    entries = [bytes([0x12, 0x34, 0x56, 0])] + [bytes([0x80, 0, 0, 0])] * 15
    data = _with_canvas_record(0x0090, struct.pack("<HH", 4 + 4 * 16, 16) + b"".join(entries))
    fill, palette = _fill_after_top_left_swatch(chart, data)
    assert fill == bytes([0x12, 0x34, 0x56])
    assert len(palette) == 1 and bytes(palette[0].payload[4:8]) == entries[0]


def test_palette_is_not_written_for_a_chart_without_one(chart):
    fill, palette = _fill_after_top_left_swatch(chart, read(ONE_BOX))
    assert fill == bytes([0x80, 0, 0]) and palette == []


def test_embedded_size_is_unused_and_dropped(chart):
    base = chart.open(_with_canvas_record(0x0091, struct.pack("<3H", 6, 0, 0)), metafile=True)
    verdict = chart.open(_with_canvas_record(0x0091, struct.pack("<3H", 6, 720, 540)), metafile=True, save=True)
    assert verdict.accepted
    assert verdict.drawing["metafile"] == base.drawing["metafile"]
    assert opx.parse(verdict.saved).find(0x0091) == []


# Pictures


def test_pasted_bitmap_is_saved_as_a_picture(chart):
    recipe = next(r for r in generate.RECIPES if r.name == "Picture/Paste8Bit")
    result = generate.make(chart, recipe)
    assert "error" not in result
    pictures = opx.parse(result["saved"]).find(0x0085)
    assert pictures
    dib = generate._dib(64, 32, 8)
    assert dib[:40] in b"".join(bytes(p.payload) for p in pictures)


@pytest.mark.parametrize("length, accepted", [(32767, True), (32768, False), (65000, False)])
def test_picture_chunk_length_is_read_as_signed(chart, length, accepted):
    tree = opx.parse(read(os.path.join(REPO, "Samples", "Generated", "Picture", "Paste24Bit.opx")))
    chunk = tree.find(0x0085)[0]
    payload = bytearray(chunk.payload) + bytes(max(0, 16 + length - len(chunk.payload)))
    payload[2:4] = struct.pack("<H", length)
    chunk.payload = payload
    verdict = chart.open(opx.serialize(tree))
    assert verdict.accepted == accepted
    if not accepted:
        assert verdict.code == 13


# 0x0FFD offset 0


def test_global_info_version_is_ignored_and_written_as_4(chart):
    data = read(LOTS)
    base = chart.open(data, metafile=True)
    for value in (0, 8, 16):
        verdict = chart.open(mutate.edit(data, [f"set=0x0FFD:0:u16={value}"]), metafile=True, save=True)
        assert verdict.drawing["metafile"] == base.drawing["metafile"]
        assert opx.parse(verdict.saved).find(0x0FFD)[0].payload[0:2] == b"\x04\0"


# 0x4009 title parts


SUBORDINATE = os.path.join(REPO, "Samples", "Generated", "Structure", "Subordinate.opx")


def _titled(part, text):
    tree = opx.parse(read(SUBORDINATE))
    title = next(s for s, path in _sections(tree) if path[-1] == 0x4009)
    index = None
    for child in title.children:
        if child.id == 0x0026:
            index = int.from_bytes(child.payload[:2], "little")
        elif child.id == 0x0060 and index == part:
            child.payload = bytearray(text.encode("cp1252") + b"\0")
    return opx.serialize(tree)


def test_text_in_a_side_title_part_hangs_the_open():
    chart = OrgChart(budget=5_000_000)
    assert chart.open(read(SUBORDINATE)).accepted  # a normal open fits the budget easily
    verdict = chart.open(_titled(0, "Left"))
    assert verdict.code is None and "budget" in str(verdict.error)


def test_text_in_title_part_4_is_kept_but_not_drawn(chart):
    verdict = chart.open(_titled(4, "Footer"), metafile=True, save=True)
    assert verdict.accepted
    assert "Footer" not in _texts(verdict)
    assert b"Footer\0" in [bytes(r.payload) for r in opx.parse(verdict.saved).find(0x0060)]


# 0x0054 and 0x0051: the size a box is drawn at


def _box_sizes(verdict):
    sizes = []
    for call in verdict.drawing["metafile"]:
        if call[0] == "Polygon" and len(call[2][0]) == 5:
            xs, ys = zip(*call[2][0])
            sizes.append((max(xs) - min(xs) - 2, max(ys) - min(ys) - 2))
    return sizes  # [the empty subordinate, the top box with four lines of text]


@pytest.mark.parametrize("width, height, empty, text", [
    (180, 36, (180, 36), (180, 148)),
    (180, 300, (180, 300), (180, 148)),  # the stored height only applies to the empty box
    (180, 10, (180, 25), (180, 148)),
    (100, 36, (100, 36), (154, 148)),  # the text box is never narrower than its text
    (300, 36, (300, 36), (300, 148)),
])
def test_box_size_drawn(chart, width, height, empty, text):
    data = mutate.edit(read(SUBORDINATE), [f"set=0x0054#0:6:u16={width}", f"set=0x0054#0:8:u16={height}"])
    assert _box_sizes(chart.open(data, metafile=True)) == [empty, text]


@pytest.mark.parametrize("lines, height", [(1, 49), (2, 82), (3, 115), (4, 148)])
def test_box_height_is_16_plus_33_per_line(chart, lines, height):
    tree = opx.parse(mutate.edit(read(SUBORDINATE), ["set=0x0054#0:8:u16=300"]))
    for record in tree.find(0x0060)[10 + lines:14]:  # the top box's fields after the first `lines`
        record.payload = bytearray(b"\0")
    assert _box_sizes(chart.open(opx.serialize(tree), metafile=True))[1] == (180, height)


# 0x0080: the Picture Sizing dialog


def _sized_picture(chart, height, width, distort=False):
    from orgharness.gdi32 import to_device

    assert chart.open(read(ONE_BOX)).accepted
    ui = UI(chart)
    ui.set_clipboard(8, generate._dib(64, 32, 24))
    ui.command(205)
    ui.actual_size()
    start = len(chart.emu.gdi_log)
    chart.paint()
    name, _, args, transform = next(c for c in chart.emu.gdi_log[start:] if c[0] == "StretchDIBits")
    x, y, w, h = args[0]
    (left, top), (right, bottom) = to_device(transform, x, y), to_device(transform, x + w, y + h)

    def script(dialog):
        if distort:
            dialog.check(101)
        dialog.check(202)  # Scale to fit area
        for ident, value in ((206, height), (207, width)):
            dialog.set_text(ident, value)
            dialog._notify(ident, 0x0200)  # EN_KILLFOCUS: the dialog reads the field when it loses focus
        dialog.ok()

    ui.answer("PICTSIZE", script)
    centre = ((left + right) // 2, (top + bottom) // 2)
    ui._mouse(ui.chart_window, 0x0201, *centre, 1)
    ui._mouse(ui.chart_window, 0x0202, *centre, 0)
    ui._mouse(ui.chart_window, 0x0203, *centre, 1)  # double-click
    ui._mouse(ui.chart_window, 0x0202, *centre, 0)
    ui.restore_view()
    saved = chart.save()
    tree = opx.parse(saved)
    shape = struct.unpack("<4i", bytes(tree.find(0x0083)[0].payload[4:20]))
    size = struct.unpack("<8I", bytes(tree.find(0x0080)[0].payload[2:34]))
    drawn = [c[2][0] for c in chart.open(saved, metafile=True).drawing["metafile"] if c[0] == "StretchDIBits"]
    return shape, size, drawn


@pytest.mark.parametrize("height, width, distort, picture", [
    ("1.00", "2.00", False, (288, 144)),
    ("1.00", "1.00", False, (144, 72)),  # the proportions are kept: the height becomes 0.50
    ("1.00", "1.00", True, (144, 144)),
])
def test_picture_sizing_dialog(chart, height, width, distort, picture):
    shape, size, drawn = _sized_picture(chart, height, width, distort)
    w, h = picture
    assert drawn == [(150, 150, w, h)]
    assert shape == (146, 146, 146 + w + 8, 146 + h + 8)
    assert size == (w + 20, h + 20) * 2 + (0, 0) + (w + 20, h + 20)


# §3.6 Layout, on charts built record by record (orgharness.trees)


def _layout(chart, tree, texts=None, width=40, style=0):
    from orgharness import trees
    from orgharness.scene import Scene

    data = mutate.edit(trees.build(tree, style=style, texts=texts), [f"set=0x0054#0:6:u16={width}"])
    verdict = chart.open(data, metafile=True)
    assert verdict.accepted
    return Scene.of(verdict)


def _rows(scene):
    tops = sorted({b[1] for b in scene.boxes})
    return [sorted(b for b in scene.boxes if b[1] == top) for top in tops]


def _centre(box):
    return (box[0] + box[2]) / 2


def test_subtrees_pack_row_by_row(chart):
    # The middle box sits beside the left one although the left one's children spread out below it.
    rows = _rows(_layout(chart, [[[], [], []], [], []]))
    assert [b[0] - a[2] for a, b in zip(rows[1], rows[1][1:])] == [24, 24]
    assert [b[0] - a[2] for a, b in zip(rows[2], rows[2][1:])] == [24, 24]


def test_neighbouring_subtrees_keep_the_box_gap_at_every_level(chart):
    rows = _rows(_layout(chart, [[[], [], []], [[], [], []], []]))
    assert {b[0] - a[2] for a, b in zip(rows[2], rows[2][1:])} == {24}


@pytest.mark.parametrize("grandchildren, offset", [(1, 66), (2, 49), (3, 33), (4, 16), (5, 10), (8, 10)])
def test_parent_is_centred_over_its_childrens_subtrees(chart, grandchildren, offset):
    # The root's first child has the grandchildren. The root is centred over the whole span below it,
    # but stays at least 10 inside its first child's centre.
    rows = _rows(_layout(chart, [[[]] * grandchildren, [], []]))
    assert int(_centre(rows[0][0]) - _centre(rows[1][0])) == offset


def test_height_is_shared_by_level(chart):
    # Box 5 is a child of box 2; boxes 6 and 7 belong to box 3. All of level 2 gets box 5's height.
    scene = _layout(chart, [[[], []], [[], []]], texts={5: ["a", "b", "c", "d"]})
    rows = _rows(scene)
    assert [b[3] - b[1] for b in rows[1]] == [38, 38]
    assert {b[3] - b[1] for b in rows[2]} == {150}


@pytest.mark.parametrize("wide, widths", [
    (5, [214, 214, 214]),  # a wide box at level 2 widens levels 0, 1 and 2
    (2, [214, 214, 42]),  # a wide box at level 1 leaves level 2 alone
])
def test_width_is_shared_by_level_and_the_levels_above(chart, wide, widths):
    rows = _rows(_layout(chart, [[[], []], [[], []]], texts={wide: "Wide wide wide"}))
    assert [{b[2] - b[0] for b in row} for row in rows] == [{w} for w in widths]


def test_stored_width_only_sizes_empty_boxes(chart):
    rows = _rows(_layout(chart, [[]], texts={2: ["Ab", "Abcdefgh"]}, width=400))
    assert rows[1][0][2] - rows[1][0][0] == 139  # the text (121) + 16 + the outline


def test_levels_are_spaced_by_the_gaps(chart):
    scene = _layout(chart, [[], [], []], width=180)
    rows = _rows(scene)
    joining = min(l[0][1] for l in scene.horizontal() if rows[0][0][3] < l[0][1] < rows[1][0][1])
    assert joining - rows[0][0][3] == 22 + 1  # offset 10, plus half the outline
    assert rows[1][0][1] - joining == 22 + 1  # offset 12, plus half the outline
    assert [_centre(b) for b in rows[1]] == [406, 612, 818]


def test_style_5_draws_a_text_list(chart):
    scene = _layout(chart, [[], [], []], texts={2: "Two", 3: "Three", 4: "Four"}, style=5)
    assert len(scene.boxes) == 1  # only the root keeps its outline
    for name in ("Two", "Three", "Four"):
        (text,) = scene.text_at(name)
        assert any(l[0][1] < text.y and l[1][0] < text.x for l in scene.horizontal())


@pytest.mark.parametrize("program, shown", [
    ([0x04, 1, 0, 6, 1, 1, 6, 1, 2, 6, 1, 3, 6, 0], ["L0", "L1", "L2", "L3"]),  # the standard template
    ([1, 0, 6, 1, 1, 6, 1, 2, 6, 0x04, 1, 3, 6, 0], ["L3"]),  # only the lines from marker 04
    ([1, 0, 6, 0x05, 1, 1, 6, 1, 2, 6, 1, 3, 6, 0], ["L0"]),  # only the lines before marker 05
])
def test_style_5_shows_the_lines_between_the_template_markers(chart, program, shown):
    from orgharness import trees
    from orgharness.scene import Scene

    tree = opx.parse(trees.build([[]], style=5, texts={2: ["L0", "L1", "L2", "L3"]}))
    for template in tree.find(0x0023):
        template.payload = bytearray(template.payload[:10] + bytes(program))
    scene = Scene.of(chart.open(opx.serialize(tree), metafile=True))
    assert [t.text for t in scene.texts if t.text.startswith("L")] == shown


@pytest.mark.parametrize("stem, offset", [(0, 0), (1, -58), (2, 57)])
def test_stem_position(chart, stem, offset):
    from orgharness import trees
    from orgharness.scene import Scene

    data = mutate.edit(trees.build([[], [], []]), ["set=0x0054#0:6:u16=60", f"set=0x0042#1:16:u16={stem}"])
    rows = _rows(Scene.of(chart.open(data, metafile=True)))
    first, last = _centre(rows[1][0]), _centre(rows[1][-1])
    root = _centre(rows[0][0])
    assert root == {0: (first + last) / 2, 1: first + 10, 2: last - 10}[stem]


@pytest.mark.parametrize("style, sides", [(2, ["right"] * 4), (3, ["left", "right"] * 2)])
def test_column_styles(chart, style, sides):
    scene = _layout(chart, [[]] * 4, width=60, style=style)
    rows = sorted(scene.boxes, key=lambda b: (b[1], b[0]))
    root, boxes = rows[0], rows[1:]
    lines = {l[0][0] for l in scene.vertical() if l[0][1] >= root[3] - 1} - {x for b in scene.boxes for x in (b[0], b[2])}
    (line,) = lines
    for box, side in zip(boxes, sides):
        assert (box[0] - line if side == "right" else line - box[2]) == 22 + 1  # offset 14, plus half the outline
    tops = sorted({b[1] for b in boxes})
    assert {b - a for a, b in zip(tops, tops[1:])} == {38 + 14 + 2}  # box height + offset 16 + the outline
    if style == 3:
        assert line == _centre(root)


# Leads from the coverage search


def test_global_info_is_optional(chart):
    data = read(os.path.join(REPO, "Samples", "Generated", "Draw", "Rectangle.opx"))
    verdict = chart.open(mutate.edit(data, ["delete=0x0FFD"]), save=True)
    assert verdict.accepted
    saved = opx.parse(verdict.saved)
    info = saved.find(0x0FFD)[0].payload
    assert (struct.unpack_from("<h", info, 12)[0], struct.unpack_from("<h", info, 20)[0]) == (0, 0)  # Actual Size, the root
    # No box was selected, so the program selects the root box instead of the rectangle.
    assert [path for path in _selected_paths(saved)] == ["4007"]


def _selected_paths(tree):
    from orgharness.probes import _records_with_paths

    return [path.split("/")[-1] for record, path in _records_with_paths(tree) if record.id == 0x0088]


def test_field_labels_are_drawn(chart):
    tree = opx.parse(read(os.path.join(REPO, "Samples", "Layout", "Text.opx")))
    canvas_style = next(s for s, _ in tree.root.walk() if s.is_section and s.id == 0x4010)
    for record in canvas_style.children:
        if record.payload[0] == 0x05:
            record.payload[2:6] = struct.pack("<I", 1)
    texts = {t.text: t for t in Scene.of(chart.open(opx.serialize(tree), metafile=True)).texts}
    assert texts["Name: "].x == texts["Title: "].x == texts["Comment 1: "].x  # labels at the left inset
    assert texts["Comment1"].x == texts["Comment 1: "].x + 162  # the value right after the widest label


def test_chart_size_limit(chart):
    from orgharness import trees

    assert chart.open(trees.build([[]] * 14)).accepted  # 2860 view units wide
    verdict = chart.open(trees.build([[]] * 15))  # 3066
    assert not verdict.accepted and "exceeds the maximum size" in verdict.shown[0]
    tall = read(os.path.join(REPO, "Samples", "Generated", "Structure", "SubordinateOfSubordinate.opx"))
    assert chart.open(mutate.edit(tall, ["set=0x0042#1:6:u32=1796"])).accepted
    assert not chart.open(mutate.edit(tall, ["set=0x0042#1:6:u32=1797"])).accepted


def _anchored(group, box, dx=0, dy=0):
    data = read(os.path.join(REPO, "Samples", "Generated", "Draw", "Rectangle.opx"))
    return mutate.edit(data, [f"insert=0x0083:0x0097:{struct.pack('<HHHiiii', 22, group, box, dx, dy, 140, 134)[:22].hex()}"])


def test_anchored_shape_is_centred_on_its_box_plus_the_offset(chart):
    scene = Scene.of(chart.open(_anchored(0, 1, 100, 50), metafile=True))
    box = scene.boxes[0]
    points = [p for line in scene.lines for p in line if not (box[0] <= p[0] <= box[2] and box[1] <= p[1] <= box[3])]
    xs, ys = zip(*points)
    assert ((min(xs) + max(xs)) // 2, (min(ys) + max(ys)) // 2) == ((box[0] + box[2]) // 2 + 100, (box[1] + box[3]) // 2 + 50)


@pytest.mark.parametrize("group, box, code", [(5, 1, 11), (0, 9, 1514)])
def test_anchor_to_a_missing_box_is_refused(chart, group, box, code):
    assert chart.open(_anchored(group, box)).code == code


@pytest.mark.parametrize("item, end, tip", [(0, 0, (612, 236)), (0, 1, (612, 259)), (1, 1, (406, 282)), (3, 1, (818, 282))])
def test_arrowheads_on_connecting_lines(chart, item, end, tip):
    from orgharness import trees

    tree = opx.parse(trees.build([[], [], []]))
    lines = [s for s, _ in tree.root.walk() if s.is_section and s.id == 0x400C][1]
    lines.children.append(opx.Item(id=0x0094, offset=0, payload=bytearray(struct.pack("<7H", 14, 0, 0, 0, end, 0, item))))
    heads = [p for p in Scene.of(chart.open(opx.serialize(tree), metafile=True)).polygons if len(p) == 3]
    assert [h[0] for h in heads] == [tip]


# §3.7 Copies on the clipboard, and 0x0091


ORGPLUS = 0xC004  # the registered format "ORGPLUS.4" (the harness numbers atoms in registration order)


def _copy(chart, select):
    chart.open(read(LOTS))
    ui = UI(chart)
    ui.command(select)
    ui.command(203)  # Edit > Copy
    return ui


def test_copy_offers_a_complete_opx_file(chart):
    ui = _copy(chart, 1101)  # Edit > Select > All
    block = ui.clipboard_object_data(ORGPLUS)
    (length,) = struct.unpack_from("<I", block)
    copied = block[4:4 + length]
    assert copied[:4] == b"UOCF" and opx.footer_status(copied)[0]
    assert len(opx.parse(copied).find(0x0051)) == 5


def test_partial_copy_makes_the_copied_group_the_root(chart):
    ui = _copy(chart, 1108)  # Edit > Select > Lowest Level
    block = ui.clipboard_object_data(ORGPLUS)
    copied = opx.parse(block[4:])
    (group,) = copied.find(0x0041)
    group_id, _, parent, parent_box = struct.unpack_from("<HHhH", group.payload, 2)
    assert (parent, parent_box) == (-1, 0)
    assert struct.unpack("<H", bytes(copied.find(0x0024)[0].payload))[0] == group_id
    assert chart.open(block[4:]).accepted


def test_embedding_save_writes_the_host_size(chart):
    import unicorn

    ui = _copy(chart, 1101)
    uc = chart.emu.uc

    def embedding(u, address, size, _):  # what the embedding save (0x51C8B1) does around the inner save
        u.mem_write(0x531630, struct.pack("<I", 1))
        u.mem_write(0x531634, struct.pack("<ii", 1234, 567))

    hook = uc.hook_add(unicorn.UC_HOOK_CODE, embedding, begin=0x51C159, end=0x51C159)
    uc.ctl_flush_tb()
    try:
        block = ui.clipboard_object_data(ORGPLUS)
    finally:
        uc.hook_del(hook)
        uc.ctl_flush_tb()
    assert [bytes(r.payload) for r in opx.parse(block[4:]).find(0x0091)] == [struct.pack("<3H", 6, 1234, 567)]


# §3.6: line heights, wrapping, the title, co-managers


def _with_text_property(data, prop, value, everywhere=False):
    tree = opx.parse(data)
    records = tree.find(0x0061) if everywhere else next(
        s for s, _ in tree.root.walk() if s.is_section and s.id == 0x4010).children
    for record in records:
        if record.payload[0] == prop:
            record.payload[2:6] = struct.pack("<I", value)
    return opx.serialize(tree)


@pytest.mark.parametrize("points, step, baseline", [(6, 16, 20), (14, 33, 34), (24, 55, 52), (72, 163, 139)])
def test_line_height_follows_the_font(chart, points, step, baseline):
    from orgharness import trees

    data = _with_text_property(trees.build([], texts={1: ["Ab", "Cd"]}), 0x09, points)
    scene = Scene.of(chart.open(data, metafile=True))
    box = scene.boxes[0]
    first, second = scene.text_at("Ab")[0], scene.text_at("Cd")[0]
    assert (second.y - first.y, first.y - box[1], box[3] - box[1]) == (step, baseline, 2 + 16 + 2 * step)


def test_wrapping_puts_each_word_on_its_own_line(chart):
    from orgharness import trees

    data = _with_text_property(trees.build([[]], texts={2: "The quick brown fox"}), 0x06, 1, everywhere=True)
    texts = [t.text for t in Scene.of(chart.open(data, metafile=True)).texts]
    assert ["The", "quick", "brown", "fox"] == [t for t in texts if t in ("The", "quick", "brown", "fox")]


@pytest.mark.parametrize("ops, centre, baseline", [([], 611.5, 29), (["set=0x0022:12:u32=100"], 661.5, 29), (["set=0x0022:20:u32=100"], 611.5, 129)])
def test_title_is_centred_between_the_margins(chart, ops, centre, baseline):
    from orgharness import fonts, trees

    scene = Scene.of(chart.open(mutate.edit(trees.build([[]]), ops), metafile=True))
    (title,) = scene.text_at("Organization Chart Title")
    face = fonts.face("Arial")
    width = fonts.text_width(face, fonts.metrics(face, title.font["height"]), title.text.encode())
    assert (title.x + width / 2, title.y) == (centre, baseline)


@pytest.mark.parametrize("ops, gap", [([], 23), (["set=0x0054#0:12:u16=50"], 51), (["set=0x0054#0:10:u16=50"], 23)])
def test_co_managers_second_line_uses_offset_12(chart, ops, gap):
    data = read(os.path.join(REPO, "Samples", "Generated", "Structure", "CoManagers.opx"))
    scene = Scene.of(chart.open(mutate.edit(data, ops), metafile=True))
    co = sorted(scene.boxes, key=lambda b: (b[1], b[0]))[1]
    below = [l[0][1] for l in scene.horizontal() if l[0][1] > co[3]]
    assert min(below) - co[3] == gap


@pytest.mark.parametrize("op", ["set=0x0080:2:u32=500", "set=0x0080:6:u32=300", "set=0x0080:34:u16=0"])
def test_picture_shape_ignores_its_picture_size(chart, op):
    data = read(os.path.join(REPO, "Samples", "Generated", "Picture", "Paste24Bit.opx"))
    verdict = chart.open(mutate.edit(data, [op]), metafile=True, save=True)
    assert [c[2][0] for c in verdict.drawing["metafile"] if c[0] == "StretchDIBits"] == [(150, 150, 64, 32)]
    assert struct.unpack("<2I", bytes(opx.parse(verdict.saved).find(0x0080)[0].payload[2:10])) == (84, 52)
