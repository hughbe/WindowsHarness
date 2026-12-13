"""ORGCHART.EXE's own routines, called one at a time (orgharness.routines)."""

import os

import pytest

from orgharness import opx, routines

from conftest import read, sample_files


@pytest.fixture
def emu(emulator):
    if not hasattr(emulator, "_clean"):
        emulator._clean = emulator.snapshot()
    emulator.restore(emulator._clean)
    return emulator


@pytest.mark.parametrize("path", sample_files(), ids=os.path.basename)
def test_program_checksum_matches_spec(emu, path):
    body = read(path)[: -opx.FOOTER_SIZE]
    assert routines.checksum(emu, body) == opx.checksum(body)


def test_checksum_over_several_chunks(emu):
    body = bytes(range(256)) * 600  # longer than one 0xFFFE chunk
    assert routines.checksum(emu, body) == opx.checksum(body)
