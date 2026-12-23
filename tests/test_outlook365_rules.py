"""The rules load and save of Microsoft 365's Outlook (outlook365_rules.py), called without starting Outlook."""
import struct

import pytest

from test_outlook2002_rules import OUTLOOK97_FILE, OUTLOOK2002_FILE
from windowsharness import outlook365_rules
from windowsharness.outlook365_rules import EXPORT, IMPORT, OWN, Rules


@pytest.fixture(scope="module")
def emu():
    return outlook365_rules.emulator()


def test_a_file_comes_back_the_same(emu):
    rules = Rules(emu)
    assert rules.load(OUTLOOK2002_FILE, OWN) == (0, len(OUTLOOK2002_FILE))
    assert (rules.count, rules.stream_version) == (1, 1000000)
    assert rules.save(1000000, OWN) == (0, OUTLOOK2002_FILE)


def test_outlook_isn_t_started(emu):
    """OUTLOOK.EXE is the machine's program, but its entry point hasn't run, so it has no window."""
    assert emu.module_path.decode().upper().endswith("\\OUTLOOK.EXE")
    assert not {"CreateWindowExA", "CreateWindowExW", "MsiCollectUserInfo"} & {event[0] for event in emu.events}


def test_mapi_makes_a_profile_with_a_personal_folders_file(emu):
    assert bytes(emu.files["C:\\RULES.PST"][:4]) == b"!BDN"


def test_every_export_reads_back(emu):
    for data, mode in ((OUTLOOK2002_FILE, OWN), (OUTLOOK97_FILE, IMPORT)):
        rules = Rules(emu)
        assert rules.load(data, mode) == (0, len(data))
        for version in outlook365_rules.VERSIONS:
            result, saved = rules.save(version, EXPORT)
            assert result == 0 and struct.unpack_from("<I", saved)[0] == version
            again = Rules(emu)
            assert again.load(saved, IMPORT) == (0, len(saved)) and again.count == 1
            again.free()
        rules.free()
