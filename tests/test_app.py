"""Open files in the emulated program and check what it says.

These boot ORGCHART.EXE once per session (about a second) and take about
0.2 s per file.
"""

import os

import pytest

from orgharness import mutate, opx, run
from orgharness.app import OrgChart

from conftest import REPO, read, sample_files

ONE_BOX = os.path.join(REPO, "Samples", "Layout", "OneBox.opx")
LOTS = os.path.join(REPO, "Samples", "Lots.opx")


@pytest.fixture(scope="module")
def chart():
    return OrgChart()


# Samples saved by another Org Plus edition, and what the program converts in them (docs/format/versions.md)
CONVERTED = {"3DGOLD.OPS": "Change the size of some boxes"}

# Samples the program wrote but refuses to open again: their picture chunks are 32 768 bytes or more,
# and the reader takes a chunk's length as signed (docs/format/records/0x0085-picture-data.md)
REFUSED = {"PasteLarge.opx", "PasteScaled.opx"}


@pytest.mark.parametrize("path", sample_files(), ids=os.path.basename)
def test_program_opens_every_sample(chart, path):
    verdict = chart.open(read(path))
    if os.path.basename(path) in REFUSED:
        assert verdict.code == 13
        return
    assert verdict.accepted, str(verdict)
    change = CONVERTED.get(os.path.basename(path))
    if change is None:
        assert verdict.shown == []
    else:
        assert len(verdict.shown) == 1 and change in verdict.shown[0]


def _bad_crc(data):
    out = bytearray(data)
    out[0x10] ^= 1
    return bytes(out)


# (what to do to OneBox.opx, the string id the program refuses it with), from docs/format/reading.md
REFUSALS = {
    "bad checksum": (_bad_crc, 0x5EF),
    "bad signature": (lambda d: opx.fix_footer(b"XOCF" + d[4:]), 0x5DD),
    "version above 1001": (lambda d: mutate.edit(d, ["set=0x0003:2:u16=1002"]), 0x5E4),
    "password": (lambda d: mutate.edit(d, ["set=0x0001:2:u8=1"]), 0x5DF),
    "no VIEWUNITS": (lambda d: mutate.edit(d, ["delete=0x0021"]), 0x5E7),
    "character set 2": (lambda d: mutate.edit(d, ["set=0x0020:14:u16=2"]), 0x5E6),
    "truncated": (lambda d: opx.fix_footer(d[:300] + d[-14:]), 0x5DD),
}


@pytest.mark.parametrize("name", REFUSALS)
def test_program_refuses(chart, name):
    change, code = REFUSALS[name]
    verdict = chart.open(change(read(ONE_BOX)))
    assert verdict.code == code, str(verdict)
    assert verdict.message == chart.emu.strings[code]
    assert verdict.shown and verdict.shown[0].startswith(verdict.message)


def test_version_boundary(chart):
    runs = run.sweep(chart, read(ONE_BOX), "0x0003:2:u16", range(1000, 1003))
    assert [(a, b, v.startswith("accepted")) for a, b, v in runs] == [(1000, 1001, True), (1002, 1002, False)]


def test_other_edition_is_converted(chart):
    data = mutate.edit(read(LOTS), ["set=0x0002:2:u16=3", "set=0x0042#*:12:u16=1"])
    verdict = chart.open(data)
    assert verdict.accepted
    assert any("Change some of the chart styles" in m for m in verdict.shown)


def test_same_style_in_this_edition_is_not_converted(chart):
    verdict = chart.open(mutate.edit(read(LOTS), ["set=0x0042#*:12:u16=1"]))
    assert verdict.accepted and verdict.shown == []


def test_runs_do_not_leak(chart):
    bad = chart.open(_bad_crc(read(ONE_BOX)))
    good = chart.open(read(ONE_BOX))
    assert not bad.accepted and good.accepted and good.shown == []


def test_metafile_and_save_phases(chart):
    verdict = chart.open(read(ONE_BOX), paint=True, metafile=True, save=True)
    assert verdict.accepted
    assert any(call[0] == "Text" for call in verdict.drawing["paint"])
    assert any(call[0] == "Text" for call in verdict.drawing["metafile"])
    assert verdict.saved and opx.footer_status(verdict.saved)[0]
    again = chart.open(verdict.saved, save=True)
    assert again.accepted and again.saved == verdict.saved  # saving a saved chart changes nothing


@pytest.mark.parametrize("path", [p for p in sample_files() if os.path.basename(p) not in REFUSED][::9],
                         ids=os.path.basename)
def test_samples_save_and_reopen(chart, path):
    verdict = chart.open(read(path), save=True)
    assert verdict.accepted and verdict.saved
    assert chart.open(verdict.saved).accepted
