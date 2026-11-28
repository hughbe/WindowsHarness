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
    # Notes.md §5.6: Microsoft's edition offers file codes 0, 2, 3, 4, 5, 6 (and 25, 34)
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
