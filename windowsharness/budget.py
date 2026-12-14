"""Count the blocks of code an emulated run executes, and stop it when a budget is spent.

The emulator's budget stops a run that sends the program into a loop. It counts translated blocks, the runs
of straight-line code Unicorn executes at a time (a `rep` string instruction is one per repetition), through a
Unicorn block hook. Unicorn's own instruction count (`emu_start(count=)`) calls a hook for every instruction,
which made an open of an Org Chart file about half as slow again; a block averages five or six instructions.

The hook is a few lines of C, compiled once into `.cache` with the system's C compiler and called by Unicorn
directly. Without a compiler, a Python hook counts the same blocks, so a run stops at the same place, only more
slowly.
"""

from __future__ import annotations

import ctypes
import hashlib
import os
import subprocess
import sys
import tempfile
import warnings
from typing import Optional, Sequence, Tuple

from unicorn import UC_HOOK_BLOCK, UcError
from unicorn.unicorn_py3.unicorn import HOOK_CODE_CFUNC, uclib  # unicorn 2.1.4's binding, as pyproject.toml pins

from .binary import CACHE_DIR

SOURCE = r"""
#include <stdint.h>
struct budget { uint64_t used; uint64_t limit; int (*stop)(void *uc); };
void budget_block(void *uc, uint64_t address, uint32_t size, struct budget *b) {
    if (++b->used > b->limit) b->stop(uc);
}
"""


class Counter(ctypes.Structure):
    _fields_ = [("used", ctypes.c_uint64), ("limit", ctypes.c_uint64), ("stop", ctypes.c_void_p)]


_native: Optional[ctypes.c_void_p] = None
_tried = False


def _library_path() -> str:
    digest = hashlib.sha256(SOURCE.encode()).hexdigest()[:12]
    return os.path.join(CACHE_DIR, f"budget-{digest}{'.dylib' if sys.platform == 'darwin' else '.so'}")


def native_hook() -> Optional[ctypes.c_void_p]:
    """The C hook's address, compiling it the first time; None when it can't be built."""
    global _native, _tried
    if _tried:
        return _native
    _tried = True
    path = _library_path()
    try:
        if not os.path.exists(path):
            os.makedirs(CACHE_DIR, exist_ok=True)
            with tempfile.TemporaryDirectory() as tmp:
                source = os.path.join(tmp, "budget.c")
                with open(source, "w") as f:
                    f.write(SOURCE)
                built = os.path.join(tmp, os.path.basename(path))
                subprocess.run([os.environ.get("CC", "cc"), "-O2", "-shared", "-fPIC", "-o", built, source],
                               check=True, capture_output=True)
                os.replace(built, path)  # whole, even when another process builds it at the same time
        _native = ctypes.cast(ctypes.CDLL(path).budget_block, ctypes.c_void_p)
    except (OSError, subprocess.CalledProcessError) as exc:
        warnings.warn(f"no C compiler for the emulator's budget hook, so runs are slower: {exc}")
    return _native


class Budget:
    """A block budget on one Unicorn engine: `used` counts up as blocks starting in `ranges` (inclusive (begin,
    end) pairs) run, and the run stops once it passes `limit`. Add it before any code is translated, or flush
    the translations, so every block counts."""

    def __init__(self, uc, ranges: Sequence[Tuple[int, int]] = ((0, 0xFFFFFFFF),)) -> None:
        self.counter = Counter(0, 0, ctypes.cast(uclib.uc_emu_stop, ctypes.c_void_p))
        self._ref = ctypes.byref(self.counter)
        hook = native_hook()
        if hook is None:
            counter, stop = self.counter, uc.emu_stop

            def count(handle, address, size, user):
                counter.used += 1
                if counter.used > counter.limit:
                    stop()

            self._python = HOOK_CODE_CFUNC(count)  # kept, so it isn't freed while Unicorn holds it
            hook = ctypes.cast(self._python, ctypes.c_void_p)
        for begin, end in ranges:
            handle = ctypes.c_size_t()
            status = uclib.uc_hook_add(uc._uch, ctypes.byref(handle), UC_HOOK_BLOCK, hook, self._ref,
                                       ctypes.c_uint64(begin), ctypes.c_uint64(end))
            if status:
                raise UcError(status)

    @property
    def used(self) -> int:
        return self.counter.used

    @used.setter
    def used(self, value: int) -> None:
        self.counter.used = value

    @property
    def limit(self) -> int:
        return self.counter.limit

    @limit.setter
    def limit(self, value: int) -> None:
        self.counter.limit = value
