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


@pytest.hookimpl(optionalhook=True)
def pytest_xdist_make_scheduler(config, log):
    """With -n, xdist's default "load" schedule hands each worker a run of consecutive tests up front and can't take
    them back, so the Outlook tests, which are slow and next to each other in test_exchange.py and test_realmapi.py,
    end up queued behind one worker while the others sit idle. Work stealing lets an idle worker take tests queued
    on a busy one. Another --dist given on the command line is kept."""
    if config.getvalue("dist") == "load":
        from xdist.scheduler import WorkStealingScheduling

        return WorkStealingScheduling(config, log)
    return None
