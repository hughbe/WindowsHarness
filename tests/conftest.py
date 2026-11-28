import glob
import os

import pytest

REPO = os.path.dirname(os.path.dirname(os.path.dirname(os.path.abspath(__file__))))


def sample_files():
    found = glob.glob(os.path.join(REPO, "Samples", "**", "*"), recursive=True)
    found += glob.glob(os.path.join(REPO, "Tests", "**", "*"), recursive=True)
    return sorted(f for f in found if f.lower().endswith((".opx", ".ops")))


def read(path):
    with open(path, "rb") as f:
        return f.read()


@pytest.fixture(scope="session")
def emulator():
    from orgharness.emu import Emulator

    return Emulator()
