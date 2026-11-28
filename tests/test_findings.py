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
