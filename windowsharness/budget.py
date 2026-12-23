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
from typing import List, Optional, Sequence, Tuple

from unicorn import UC_HOOK_BLOCK, UcError
from unicorn.unicorn_py3.unicorn import HOOK_CODE_CFUNC, uclib  # unicorn 2.1.4's binding, as pyproject.toml pins

from . import native

SOURCE = r"""
#include <stdint.h>
struct budget { uint64_t used; uint64_t limit; int (*stop)(void *uc); };
void budget_block(void *uc, uint64_t address, uint32_t size, struct budget *b) {
    if (++b->used > b->limit) b->stop(uc);
}
"""


class Counter(ctypes.Structure):
    _fields_ = [("used", ctypes.c_uint64), ("limit", ctypes.c_uint64), ("stop", ctypes.c_void_p)]


def native_hook() -> Optional[ctypes.c_void_p]:
    """The C hook's address, or None when it can't be built."""
    return native.function("budget", SOURCE, "budget_block")


class Budget:
    """A block budget on one Unicorn engine: `used` counts up as blocks starting in `ranges` (inclusive (begin,
    end) pairs) run, and the run stops once it passes `limit`. Add it before any code is translated, or flush
    the translations, so every block counts.

    The hook costs time on every block even with no limit, so a run that has none takes it off (`detach`), and one
    that needs it puts it back (`attach`). Each drops the engine's translations, which have the hook's call in them or
    don't, so neither may be done while the engine is running."""

    def __init__(self, uc, ranges: Sequence[Tuple[int, int]] = ((0, 0xFFFFFFFF),), attached: bool = True) -> None:
        self.uc, self.ranges = uc, ranges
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
        self._hook = hook
        self._handles: List[int] = []
        if attached:
            self._add()

    def _add(self) -> None:
        for begin, end in self.ranges:
            handle = ctypes.c_size_t()
            status = uclib.uc_hook_add(self.uc._uch, ctypes.byref(handle), UC_HOOK_BLOCK, self._hook, self._ref,
                                       ctypes.c_uint64(begin), ctypes.c_uint64(end))
            if status:
                raise UcError(status)
            self._handles.append(handle.value)

    @property
    def attached(self) -> bool:
        return bool(self._handles)

    def attach(self) -> None:
        if not self._handles:
            self._add()
            self.uc.ctl_flush_tb()

    def detach(self) -> None:
        if self._handles:
            for handle in self._handles:
                status = uclib.uc_hook_del(self.uc._uch, ctypes.c_size_t(handle))
                if status:
                    raise UcError(status)
            self._handles = []
            self.uc.ctl_flush_tb()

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
