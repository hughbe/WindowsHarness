"""Files through one Outlook version's rules load and save (rwzversions.py), each in its own fork."""
import pickle
import struct

import pytest

from test_outlook2002_rules import OUTLOOK97_FILE, OUTLOOK2002_FILE
from windowsharness import rwzversions


def newer_rule() -> bytes:
    """OUTLOOK2002_FILE with its rule, but not the file, stamped 1200000."""
    old, new = struct.pack("<I", 1000000), struct.pack("<I", 1200000)
    at = OUTLOOK2002_FILE.index(old, 4)
    assert OUTLOOK2002_FILE.count(old) >= 2
    while OUTLOOK2002_FILE.find(old, at + 1) != -1:
        at = OUTLOOK2002_FILE.index(old, at + 1)
    return OUTLOOK2002_FILE[:at] + new + OUTLOOK2002_FILE[at + 4:]


FILES = {"2002": OUTLOOK2002_FILE, "97": OUTLOOK97_FILE, "cut": OUTLOOK2002_FILE[:-1], "newer": newer_rule()}


@pytest.fixture(scope="module", params=["2002", "2003"])
def results(request):
    return request.param, dict(rwzversions.run(request.param, FILES.items()))


def test_every_file_has_a_result(results):
    version, by_name = results
    assert set(by_name) == set(FILES) and not any(result.stopped for result in by_name.values())


def test_a_good_file_loads_and_is_exported(results):
    version, by_name = results
    result = by_name["2002"]
    assert result.accepted and result.imported == result.owned == (0, len(OUTLOOK2002_FILE)) and result.rules == 1
    assert 1000000 in result.exports and result.exports[1000000][0] == 0
    assert result.own_copy == (0, OUTLOOK2002_FILE)


def test_a_cut_file_is_refused(results):
    version, by_name = results
    assert not by_name["cut"].accepted and not by_name["cut"].exports and by_name["cut"].own_copy is None


def test_an_export_loses_a_newer_rule_s_elements(results):
    """Outlook keeps a rule newer than itself as bytes, which no export has, nor Outlook 2002's own copy."""
    version, by_name = results
    if version == "2003":  # it reads rules up to 1100000
        assert by_name["newer"].own_copy == (0, FILES["newer"])
    else:
        assert len(by_name["newer"].own_copy[1]) < len(OUTLOOK2002_FILE)
    assert len(by_name["newer"].exports[1000000][1]) < len(by_name["2002"].exports[1000000][1])


def test_outlook_2000_loads_and_saves_its_own_file():
    files = {"97": OUTLOOK97_FILE, "2002": OUTLOOK2002_FILE}
    by_name = dict(rwzversions.run("2000", files.items()))
    assert by_name["97"].accepted and by_name["97"].rules == 1 and not by_name["97"].exports
    assert not by_name["2002"].stopped


def test_nearest_stamp():
    stamps = (970812, 980413, 1000000)
    assert rwzversions.nearest_stamp(struct.pack("<I", 980413), stamps) == 980413
    assert rwzversions.nearest_stamp(struct.pack("<I", 1200000), stamps) == 1000000
    assert rwzversions.nearest_stamp(OUTLOOK97_FILE, stamps) == 970812  # no stamp


def test_the_command_saves_results_that_load_elsewhere(tmp_path):
    source, out = tmp_path / "a.rwz", tmp_path / "out.pkl"
    source.write_bytes(OUTLOOK2002_FILE)
    rwzversions.main(["2002", str(source), "--out", str(out), "--exports", "none"])
    results = pickle.loads(out.read_bytes())
    assert results[str(source)].accepted and not results[str(source)].exports
