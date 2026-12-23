"""Every version's own MAPI on the machine messaging.emulator makes for it, where its files are on this computer."""

import pytest

from windowsharness import messaging, realmapi

PST = "C:\\PERSONAL.PST"


def machine(version: str):
    """messaging.emulator's machine, or the test is skipped if the version's disc image isn't on this computer."""
    try:
        return messaging.emulator(version)
    except RuntimeError as e:
        if "wasn't found" not in str(e):
            raise
        pytest.skip(str(e))


# Outlook 2024's and Microsoft 365's Inbox Repair Tools aren't among their files here, so test_outlook2024_rules.py and
# test_outlook365_rules.py make their profiles in OUTLOOK.EXE.
@pytest.mark.parametrize("version", [version for version in messaging.VERSIONS if version not in ("2024", "365")])
def test_mapi_makes_a_profile_with_a_personal_folders_file(version):
    """MAPI starts, finds the Personal Folders service in MAPISVC.INF, and MSPST32 makes the service's file. That takes
    each file in the folder its setup puts it in: MSMAPI32.DLL reads the MAPISVC.INF beside it, and the Visual C++ 2005
    and 2008 run-time libraries refuse to start in the system folder on Windows XP."""
    emu = machine(version)
    realmapi.initialize(emu)
    realmapi.create_profile(emu, "Test", PST)
    assert bytes(emu.files[PST][:4]) == b"!BDN"
