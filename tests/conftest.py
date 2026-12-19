import pytest


@pytest.fixture(scope="session")
def emulator():
    from windowsharness.emu import Emulator

    return Emulator()


@pytest.fixture(autouse=True)
def _end_parked_threads():
    """After each test, end the threads still waiting inside a callback (threads.end_parked): each holds a host
    thread and a Unicorn engine, and the test's emulators are done with."""
    yield
    from windowsharness import threads

    threads.end_parked()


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
