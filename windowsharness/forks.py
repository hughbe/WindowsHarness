"""Many pieces of work from one started emulator, each in a child process forked from it.

Starting a program takes seconds, and one emulator that does piece after piece gathers memory and state, so that a
result can depend on the pieces before it. A forked child begins with the started emulator as it is, shares its memory
until either of them writes to it, does one piece, and ends. A result then depends on its own piece alone, whatever the
order and however many run at once.

macOS copies an engine's memory for translated code at every fork, in a time that grows with the size reserved for it.
Setting emu.CODE_BUFFER to CODE_BUFFER before the emulator is made has a fork take about a third of the time. The code
translated so far is copied too, so a started emulator that gets new engines (Emulator.renew_engines) before its first
piece of work, with the smaller buffer that such a piece needs, forks in about a quarter of the time that is left. The
outlook*_rules modules, from Outlook 2002 on, give theirs new engines with WORK_CODE_BUFFER once Outlook's DLLs have
started."""

from __future__ import annotations

import gc
import os
import pickle
import select
import tempfile
import time
from typing import Callable, Iterable, Iterator, Tuple


CODE_BUFFER = 128 << 20
# For work that runs little of a program: loading and saving rules translates 3 MB of code. See emu.CODE_BUFFER for what
# goes wrong when a run needs more than its buffer.
WORK_CODE_BUFFER = 32 << 20


class ChildError(Exception):
    """What a child raised, or how it ended without giving a result."""


def each(items: Iterable, work: Callable, workers: int = 1, ready: Callable[[], bool] = lambda: True
         ) -> Iterator[Tuple[object, object]]:
    """(item, work(item)) for each item, as its child finishes, with up to `workers` children at a time. The result comes
    back pickled. An exception in the child gives a ChildError in place of the result, and the other items go on.
    While `ready()` is false (too little disk or memory left, say) only one child runs."""
    waiting, children = enumerate(items), {}
    more = True
    with tempfile.TemporaryDirectory(prefix="forks-") as folder:
        try:
            while more or children:
                while more and len(children) < max(workers, 1) and (not children or ready()):
                    try:
                        number, item = next(waiting)
                    except StopIteration:
                        more = False
                        break
                    path = os.path.join(folder, str(number))
                    pid = os.fork()
                    if not pid:
                        _child(work, item, path)
                    children[pid] = item, path
                if not children:
                    break
                pid, status = _wait(children)
                item, path = children.pop(pid)
                yield item, _result(path, status)
        finally:  # the caller stopped early
            for pid in children:
                os.kill(pid, 9)
                os.waitpid(pid, 0)


def _child(work: Callable, item, path: str) -> None:
    status = 1
    try:
        gc.freeze()  # a collection would write to every object that came from the parent, and so copy its memory
        try:
            found = True, work(item)
        except BaseException as exc:
            found = False, f"{type(exc).__name__}: {exc}"
        with open(path, "wb") as f:
            pickle.dump(found, f)
        status = 0
    finally:
        os._exit(status)  # without the parent's exit handlers and buffered output


def _wait(children) -> Tuple[int, int]:
    """The first of these children to end. Only they are waited for: the caller may have child processes of its own."""
    if hasattr(select, "kqueue"):
        queue = select.kqueue()
        try:
            for pid in children:
                try:
                    queue.control([select.kevent(pid, select.KQ_FILTER_PROC, select.KQ_EV_ADD, select.KQ_NOTE_EXIT)], 0)
                except ProcessLookupError:  # ended already
                    return os.waitpid(pid, 0)
            pid = queue.control(None, 1)[0].ident
            return os.waitpid(pid, 0)
        finally:
            queue.close()
    while True:
        for pid in children:
            found, status = os.waitpid(pid, os.WNOHANG)
            if found:
                return found, status
        time.sleep(0.005)


def _result(path: str, status: int):
    try:
        with open(path, "rb") as f:
            good, value = pickle.load(f)
    except (OSError, EOFError, pickle.UnpicklingError):
        return ChildError(f"ended with status {status}")
    finally:
        if os.path.exists(path):
            os.unlink(path)
    return value if good else ChildError(value)
