import os

import pytest

from orgharness import effects
from orgharness.app import OrgChart

from conftest import REPO, read

ONE_BOX = os.path.join(REPO, "Samples", "Layout", "OneBox.opx")


@pytest.fixture(scope="module")
def border():
    chart = OrgChart()
    found = effects.run(chart, read(ONE_BOX), keep=lambda item, path: item.id == 0x0053 and path.endswith("4007"))
    return {offset: (outcome, detail) for _, _, offset, outcome, detail in effects.by_offset(found)}


def test_paint_is_reproducible():
    chart = OrgChart()
    data = read(ONE_BOX)
    chart.open(data, paint=True)
    first = list(chart.emu.gdi_log)
    chart.open(data, paint=True)
    assert first and chart.emu.gdi_log == first


def test_border_colour_bytes_change_the_pen(border):
    # docs/format/records/0x0053-border.md: 0x0053 offsets 10-12 are the border colour
    for offset in (10, 11, 12):
        outcome, detail = border[offset]
        assert outcome == "drawn" and "Line" in detail and "colour" in detail


def test_border_style_and_shape_change_the_drawing(border):
    assert border[2][0] == "drawn"
    assert border[4][0] == "drawn"


def test_length_word_and_padding_change_nothing(border):
    for offset in (0, 1, 13, 14, 15):
        assert border[offset][0] == "same"


@pytest.fixture(scope="module")
def global_info():
    chart = OrgChart()
    found = effects.run(chart, read(ONE_BOX), keep=lambda item, path: item.id == 0x0FFD, flips=(0x01,))
    return {offset: outcome for _, _, offset, outcome, _ in effects.by_offset(found)}


def test_saved_and_dropped_bytes(global_info):
    assert global_info[6] == "saved"  # the property-only flag: kept and written back
    for offset in range(22, 30):  # rewritten when saving (docs/format/records/0x0053-border.md: leftover bytes)
        assert global_info[offset] == "same"


def test_sweep_effects_match_the_border_style_table():
    # docs/format/records/0x0053-border.md: values the reader knows draw a different border; any other value
    # is the 1 pt default, so it changes nothing, not even the saved file
    from orgharness import run

    runs = run.sweep(OrgChart(), read(ONE_BOX), "0x0053#1:2:u16", range(0, 16), effects=True)
    by_value = {v: result.split()[0] for first, last, result in runs for v in range(first, last + 1)}
    for value in (0, 3, 4, 5, 10, 12, 13, 14):
        assert by_value[value] == "drawn", value
    for value in (1, 2, 6, 7, 8, 9, 11, 15):
        assert by_value[value] == "same", value
