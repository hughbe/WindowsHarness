"""Outlook 2016's own rules load and save (outlook2016_rules.py), called without starting Outlook."""
import struct

import pytest

from test_outlook2002_rules import OUTLOOK97_FILE, OUTLOOK2002_FILE
from windowsharness import outlook2016_rules
from windowsharness.outlook2016_rules import EXPORT, IMPORT, OWN, Rules


@pytest.fixture(scope="module")
def emu():
    return outlook2016_rules.emulator()


def test_a_file_comes_back_the_same(emu):
    rules = Rules(emu)
    assert rules.load(OUTLOOK2002_FILE, OWN) == (0, len(OUTLOOK2002_FILE))
    assert (rules.count, rules.stream_version, rules.writer_version & 0xFFFFFF) == (1, 1000000, 1200000)
    assert rules.save(1000000, OWN) == (0, OUTLOOK2002_FILE)


def test_outlook_isn_t_started(emu):
    """OUTLOOK.EXE is the machine's program, but its entry point hasn't run, so it has no window."""
    assert emu.module_path.decode().upper().endswith("\\OUTLOOK.EXE")
    assert not {"CreateWindowExA", "CreateWindowExW", "MsiCollectUserInfo"} & {event[0] for event in emu.events}


def test_every_export_reads_back(emu):
    for data, mode in ((OUTLOOK2002_FILE, OWN), (OUTLOOK97_FILE, IMPORT)):
        rules = Rules(emu)
        assert rules.load(data, mode) == (0, len(data))
        for version in outlook2016_rules.VERSIONS:
            result, saved = rules.save(version, EXPORT)
            assert result == 0 and struct.unpack_from("<I", saved)[0] == version
            again = Rules(emu)
            assert again.load(saved, IMPORT) == (0, len(saved)) and again.count == 1
            again.free()
        rules.free()
