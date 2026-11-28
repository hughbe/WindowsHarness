"""The read trace, checked against what Notes.md says the reader ignores."""

import os

import pytest

from orgharness import opx
from orgharness.app import OrgChart
from orgharness.probes import ReadTrace, summarise

from conftest import REPO, read

ONE_BOX = os.path.join(REPO, "Samples", "Layout", "OneBox.opx")
LOTS = os.path.join(REPO, "Samples", "Lots.opx")


@pytest.fixture(scope="module")
def chart():
    return OrgChart()


@pytest.fixture(scope="module")
def fields(chart):
    traces = []
    for path in (ONE_BOX, LOTS):
        data = read(path)
        trace = ReadTrace()
        assert chart.open(data, probes=[trace]).accepted
        traces.append(trace.record_reads(data))
    return summarise(traces)


def test_trace_does_not_change_the_verdict(chart):
    data = read(ONE_BOX)
    assert chart.open(data, probes=[ReadTrace()]).accepted
    assert chart.open(data).accepted  # and the hooks are gone afterwards


def test_checksum_reads_are_kept_apart(chart):
    data = read(ONE_BOX)
    trace = ReadTrace()
    chart.open(data, probes=[trace])
    assert trace.checksummed == set(range(len(data) - opx.FOOTER_SIZE))


def test_ignored_records_are_never_read(fields):
    # Notes.md §4.9: 0x0052 and the canvas copy of 0x0023 are ignored wherever they appear
    assert fields[(0x0052, "4002/4003")].read == {}
    assert fields[(0x0023, "4002/4003")].read == {}
    assert fields[(0x0023, "4002/4003/400A")].never_read() == []
    # 0x0010 isn't one of the ids the 0x4005 reader handles
    assert fields[(0x0010, "4002/4005")].read == {}


def test_ignored_box_fields_are_never_read(fields):
    # Notes.md §4.5: 0x0051 offsets 4 and 16 and the fill colour HH word at 34
    box = fields[(0x0051, "4002/4003/4006/4007")]
    assert {4, 5, 16, 17, 34, 35} <= set(box.never_read())
    assert {2, 6, 10, 12} <= set(box.read)
    # 0x0041 offset 15, the group flag, is written but not read
    assert 15 in fields[(0x0041, "4002/4003/4006")].never_read()


def test_text_is_read_through_copies(fields):
    text = fields[(0x0060, "4002/4005/4008")]
    assert text.never_read() == []


def test_register_copies_are_followed(fields):
    # The canvas reader copies border records through registers; the border
    # decoder 0x496232 reads the copy, and only the length word and padding
    # are left as copied.
    border = fields[(0x0053, "4002/4003")]
    assert set(border.read) == set(range(2, 13))
    assert 0x496232 in set().union(*border.read.values())
    layout = fields[(0x0054, "4002/4003")]
    assert set(layout.read) == set(range(6, 18))
    assert {0, 1, 18, 19} <= set(layout.copied_only())


def test_stub_moves_are_not_reads(fields):
    # GlobalReAlloc moving the object store isn't a read by its caller 0x474064
    for use in fields.values():
        for funcs in use.read.values():
            assert 0x474064 not in funcs


def test_paint_phase_sees_text_and_shadow(chart):
    data = read(ONE_BOX)
    trace = ReadTrace()
    assert chart.open(data, probes=[trace], paint=True).accepted
    painted = {(r.id, r.path): r.painted for r in trace.record_reads(data) if r.painted}
    assert painted[(0x0092, "4002/4003/4006/4007")] == {2, 3}
    assert painted[(0x0053, "4002/4003/4006/4007")] == {4, 5}
