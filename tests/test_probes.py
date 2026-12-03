"""The read trace, checked against what docs/format says the reader ignores."""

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
    # docs/format/records/README.md: 0x0052 and the canvas copy of 0x0023 are ignored wherever they appear
    assert fields[(0x0052, "4002/4003")].read == {}
    assert fields[(0x0023, "4002/4003")].read == {}
    assert fields[(0x0023, "4002/4003/400A")].never_read() == []
    # 0x0010 isn't one of the ids the 0x4005 reader handles
    assert fields[(0x0010, "4002/4005")].read == {}


def test_ignored_box_fields_are_never_read(fields):
    # docs/format/records/0x0051-box.md: 0x0051 offsets 4 and 16 and the fill colour HH word at 34
    box = fields[(0x0051, "4002/4003/4006/4007")]
    assert {4, 5, 16, 17, 34, 35} <= set(box.never_read())
    assert {2, 6, 10, 12} <= set(box.read)
    # 0x0041 offset 15, the group flag, is written but not read
    assert 15 in fields[(0x0041, "4002/4003/4006")].never_read()


def test_text_is_read_through_copies(fields):
    text = fields[(0x0060, "4002/4005/4008")]
    assert text.never_read() == []


BOX = "4002/4003/4006/4007"


@pytest.fixture(scope="module")
def painted(chart):
    data = read(ONE_BOX)
    trace = ReadTrace()
    assert chart.open(data, probes=[trace], paint=True, metafile=True, save=True).accepted
    return {(r.id, r.path): r for r in trace.record_reads(data)}


def test_values_reach_the_calls_that_draw_them(painted):
    border = painted[(0x0053, BOX)]
    for offset in (10, 11, 12):  # the border colour (docs/format/records/0x0053-border.md)
        assert "ExtCreatePen" in border.calls[offset]
    assert {4, 10, 11, 12} <= border.painted  # box shape and colour
    assert {28, 29, 30} <= painted[(0x0051, BOX)].painted  # the fill colour, rebuilt from three bytes
    assert 2 in painted[(0x0092, BOX)].painted  # the shadow type


def test_stored_but_unused_values_are_only_copied(painted):
    # docs/reverse-engineering/open-questions.md: 0x0051 offset 24 and 0x0020 offset 20 are stored but never used: only saved
    for key, offset in (((0x0051, BOX), 24), ((0x0020, "4002/4003"), 20)):
        assert offset not in painted[key].read and offset in painted[key].saved
    # the canvas box layout is the default for boxes: the painter uses offsets 10-13
    layout = painted[(0x0054, "4002/4003")]
    assert {10, 11, 12, 13} <= layout.painted


def test_flag_helper_carries_the_value(painted):
    # 0x0FFD offsets 8-11 become flag bits that nothing reads during the open, paint or save
    info = painted[(0x0FFD, "4002/4005")]
    assert {8, 9, 10, 11} <= set(info.copied_only())
    for funcs in info.read.values():
        assert 0x4E43FC not in funcs


def test_stub_copies_carry_marks():
    from orgharness.emu import Emulator

    emu = Emulator()
    trace = ReadTrace()
    trace.start(emu)
    try:
        src, dst = emu.alloc(4), emu.alloc(4)
        for i in range(4):
            trace._mem[src + i] = frozenset((100 + i,))
        emu.in_stub = ("GlobalReAlloc", 0x4740BC)
        emu.copy(src, dst, 4)  # what GlobalReAlloc does when it moves a block
        emu.in_stub = None
        assert [trace._mem.get(dst + i) for i in range(4)] == [frozenset((100 + i,)) for i in range(4)]
        assert not trace.reads  # a move isn't a use
    finally:
        trace.stop(emu)


SHADOW = os.path.join(REPO, "Samples", "Shadow", "ShadowBottom.opx")


@pytest.fixture(scope="module")
def shadow(chart):
    data = read(SHADOW)
    trace = ReadTrace()
    assert chart.open(data, probes=[trace], paint=True, metafile=True, save=True).accepted
    return {(r.id, r.path): r for r in trace.record_reads(data)}


def test_values_written_through_branches_are_followed(shadow):
    # The box type and the hidden flags are turned into the box's state by branches
    # (a switch on the type, flag tests); implicit flows carry them to the painter and the saved file.
    box = shadow[(0x0051, BOX)]
    for offset in (2, 6):
        assert offset in box.painted and offset in box.saved


def test_shadow_reaches_screen_metafile_and_file(shadow):
    shadow_ = shadow[(0x0092, BOX)]
    assert set(range(2, 11)) <= shadow_.painted
    assert set(range(2, 11)) <= shadow_.printed
    assert set(range(2, 11)) <= set(shadow_.saved)
    assert {"MoveToEx", "LineTo"} <= shadow_.calls[4]  # the shadow's x offset


def test_saving_a_flag_is_not_a_use(painted):
    # 0x0FFD offset 6 is tested only by the saver, to write it back
    info = painted[(0x0FFD, "4002/4005")]
    assert 6 not in info.read and 6 in info.saved
