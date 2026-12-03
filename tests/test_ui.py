"""Driving the program's menus and dialogs, and the samples that makes."""

import os

import pytest

from orgharness import diff, generate, opx
from orgharness.app import OrgChart
from orgharness.ui import UI, CommandDisabled

from conftest import REPO, read

LOTS = os.path.join(REPO, "Samples", "Lots.opx")
ONE_BOX = os.path.join(REPO, "Samples", "Layout", "OneBox.opx")


@pytest.fixture(scope="module")
def chart():
    return OrgChart()


def _codes(data):
    return [int.from_bytes(g.payload[12:14], "little") for g in opx.parse(data).find(0x0042)]


def test_menus_come_from_the_resource(chart):
    chart.open(read(LOTS))
    ui = UI(chart)
    paths = {item.path for item in ui.commands()}
    assert {"File > Save", "Edit > Select > All", "Boxes > Shadow > 3", "Help > Chart Info..."} <= paths


def test_greyed_commands_are_refused(chart):
    chart.open(read(LOTS))
    ui = UI(chart)
    ui.command(1101)
    with pytest.raises(CommandDisabled):
        ui.command(311)  # Styles > 1, an Org Plus style this edition greys out


def test_styles_menu_writes_this_editions_codes(chart):
    # docs/format/layout-styles.md: Microsoft's edition offers file codes 0, 2, 3, 4, 5, 6 (and 25, 34)
    found = {}
    for ident in (300, 303, 306, 313, 305, 314):
        chart.open(read(LOTS))
        ui = UI(chart)
        ui.command(1101)
        ui.command(ident)
        found[ident] = set(_codes(chart.save()))
    assert set().union(*found.values()) == {0, 2, 3, 4, 5, 6}


def test_chart_info_dialog_reports_the_box_count(chart):
    chart.open(read(LOTS))
    ui = UI(chart)
    info = {}
    ui.answer("CHARTINFO", lambda dialog: info.update(boxes=dialog.text(102)))
    ui.command(804)
    assert info == {"boxes": "5"}


def test_generated_border_styles(chart):
    recipes = [r for r in generate.RECIPES if r.name.startswith("Border/Border") and "Line" not in r.name]
    codes = []
    base = chart.open(read(ONE_BOX), save=True).saved
    for recipe in recipes:
        result = generate.make(chart, recipe)
        assert not result.get("error") and not result["refused"]
        changes = diff.diff(base, result["saved"])
        border = [line for line in changes if line.startswith("~ 0x0053#0 4002/4003/4006/4007")]
        codes.append(border[0].split("->")[-1] if border else "01")
    # twelve menu styles, twelve different codes in 0x0053 offset 2
    assert len(set(codes)) == 12


def _make(chart, name):
    recipe = next(r for r in generate.RECIPES if r.name == name)
    result = generate.make(chart, recipe)
    assert not result.get("error") and not result["refused"] and result["messages"] == [], result
    return opx.parse(result["saved"])


def test_colour_dialog_writes_rbg_fill(chart):
    # swatch 0 is maroon (0x800000 as RGB); a box fill is written red, blue, green
    tree = _make(chart, "Colour/Box00")
    assert bytes(tree.find(0x0051)[0].payload[28:31]) == b"\x80\x00\x00"
    tree = _make(chart, "Colour/Box01")  # the olive swatch: red 0x80, green 0x80
    assert bytes(tree.find(0x0051)[0].payload[28:31]) == b"\x80\x00\x80"


def test_font_dialog_adds_the_face(chart):
    tree = _make(chart, "Font/FaceTimesNewRoman")
    faces = [bytes(f.payload[2:]).split(b"\0")[0] for f in tree.find(0x0025)]
    assert b"Times New Roman" in faces


def test_assistant_tool_adds_a_silent_position(chart):
    # docs/format/structure.md: an assistant group ends with a silent position (box type 4)
    tree = _make(chart, "Structure/Assistant")
    assert [int.from_bytes(b.payload[2:4], "little") for b in tree.find(0x0051)] == [0, 2, 4]


def test_co_managers_have_no_silent_position_on_disk(chart):
    tree = _make(chart, "Structure/CoManagers")
    assert [int.from_bytes(b.payload[2:4], "little") for b in tree.find(0x0051)] == [0, 1, 1]
    assert 34 in [int.from_bytes(g.payload[12:14], "little") for g in tree.find(0x0042)]


def test_connectors_take_their_anchors_from_where_the_drag_starts_and_ends(chart):
    # docs/format/records/0x0055-connector.md: anchor sides 1 left, 2 top, 3 right, 4 bottom, at offsets 6 and 12
    for name, anchors in (("Connector/BottomToBottom", (4, 4)), ("Connector/TopToBottom", (2, 4)),
                          ("Connector/RightToLeft", (3, 1)), ("Connector/LeftToTop", (1, 2)),
                          ("Connector/LeftToLeft", (1, 1)), ("Connector/RightToRight", (3, 3))):
        tree = _make(chart, name)
        (connector,) = tree.find(0x0055)
        p = connector.payload
        assert (int.from_bytes(p[6:8], "little"), int.from_bytes(p[12:14], "little")) == anchors, name
        assert int.from_bytes(p[14:18], "little") == 18  # the first segment offset, 1/8 inch


def test_chart_window_keeps_its_own_dc(chart):
    from orgharness import gdi32, user32

    chart.open(read(LOTS))
    ui = UI(chart)
    hwnd = ui.chart_window
    assert gdi32.GetDC(chart.emu, hwnd) == gdi32.GetDC(chart.emu, hwnd)  # CS_OWNDC


def test_same_side_connectors_only_run_outward(chart):
    # docs/format/records/0x0055-connector.md: left to left only towards a box further left, right to right further right
    for name in ("Connector/LeftToLeftRefused", "Connector/RightToRightRefused"):
        recipe = next(r for r in generate.RECIPES if r.name == name)
        result = generate.make(chart, recipe)
        assert result["messages"] and result["messages"][0].startswith("Drag FROM the edge"), name
        assert opx.parse(result["saved"]).find(0x0055) == []
    tree = _make(chart, "Connector/LeftToLeft")
    (connector,) = tree.find(0x0055)
    start, end = (int.from_bytes(connector.payload[i:i + 2], "little") for i in (2, 8))
    assert start > end  # from the box on the right (5) to the one on the left (4)
