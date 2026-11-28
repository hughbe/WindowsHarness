import os

import pytest

from orgharness import mutate, opx

from conftest import REPO, read, sample_files

ONE_BOX = os.path.join(REPO, "Samples", "Layout", "OneBox.opx")


@pytest.mark.parametrize("path", sample_files(), ids=os.path.basename)
def test_sample_round_trips(path):
    data = read(path)
    assert opx.footer_status(data) == (True, "ok")
    assert opx.serialize(opx.parse(data)) == data


def test_set_keeps_footer_valid():
    out = mutate.edit(read(ONE_BOX), ["set=0x0051:24:u16=0x1234"])
    assert opx.footer_status(out)[0]
    (box,) = opx.parse(out).find(0x0051)
    assert box.payload[24:26] == b"\x34\x12"


def test_delete_and_dup_change_length():
    data = read(ONE_BOX)
    border = opx.parse(data).find(0x0053)[0]
    record_size = 4 + len(border.payload)
    dup = mutate.edit(data, ["dup=0x0053"])
    gone = mutate.edit(data, ["delete=0x0053"])
    assert len(dup) == len(data) + record_size
    assert len(gone) == len(data) - record_size
    assert len(opx.parse(dup).find(0x0053)) == len(opx.parse(data).find(0x0053)) + 1
    for out in (dup, gone):
        assert opx.footer_status(out)[0]


def test_poke_is_rechecksummed():
    out = mutate.edit(read(ONE_BOX), ["poke=0x10:ff"])
    assert out[0x10] == 0xFF
    assert opx.footer_status(out)[0]


def test_sweep_writes_each_value():
    values = [v for v, out in mutate.sweep(read(ONE_BOX), "0x0051:24:u16", range(3))]
    assert values == [0, 1, 2]


def test_bad_checksum_is_reported():
    data = bytearray(read(ONE_BOX))
    data[0x10] ^= 1
    ok, message = opx.footer_status(bytes(data))
    assert not ok and "checksums" in message
