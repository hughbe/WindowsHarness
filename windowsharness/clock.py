"""Time on the emulated machine: one clock, in microseconds since the machine started, so runs repeat.

The clock starts 65.536 seconds after boot (GetTickCount's first answer is 0x10000) and the wall clock then reads
1 January 1996, 00:00 UTC. Running code takes no time; time passes only when a program asks it to:
- a thread sleeps, or a wait with a timeout runs out;
- every thread waits, so the machine jumps to the first moment something is due: a timer, the end of a sleep or
  of a timed wait. A driver says how far it may jump (`allow_idle`); by default it may not, so a program with
  nothing to do is idle at once, as the drivers expect. While a driver waits for something (`skip_repeats`), a
  timer that has fired since a moment the driver gives doesn't count as due: the machine jumps past its ticks to
  the next thing that is new, and the timer fires once there, as Windows posts one WM_TIMER however many of its
  intervals have passed;
- a program reads the tick count or the performance counter, which moves the clock on by READ_COST, so a loop that
  waits for the tick count to reach some value ends. On a real machine time passes while the loop's code runs;
  Windows doesn't say how much, and here running code takes none, so the harness counts it at the reads instead.
  READ_COST is one millisecond, GetTickCount's unit: the least that makes each read of the tick count differ from
  the one before.
Waits and timers are kept by threads.py and user32.py; each registers a function giving its next due time.

The clock is kept in the emulated memory of the machine's first process, at CLOCK_WORDS: whole milliseconds as 64 bits,
then the microseconds left over as 32. The x86 routines of the calls that read it (winapi.CLOCK_ROUTINES) read it and
move it on there."""

from __future__ import annotations

import struct
from typing import Callable, List, Optional

START_US = 0x10000 * 1000
READ_COST = 1000  # µs a read of the tick count or performance counter moves the clock on: 1 ms
PERFORMANCE_FREQUENCY = 1_193_182  # the PC's timer chip, as Windows 95 reports it

_CLOCK = struct.Struct("<QI")

DUE_SOURCES: List[Callable[[object], Optional[int]]] = []


def _machine(emu):
    """The emulator that keeps the machine's clock: the first process's (processes.py)."""
    return emu.__dict__.get("clock_root") or emu


def now(emu) -> int:
    from .emu import CLOCK_WORDS

    ms, us = _CLOCK.unpack(_machine(emu).uc.read_bytes(CLOCK_WORDS, _CLOCK.size))
    return ms * 1000 + us


def set_now(emu, when: int) -> None:
    """Put the machine's clock at `when`, in µs since it started."""
    from .emu import CLOCK_WORDS

    _machine(emu).uc.mem_write(CLOCK_WORDS, _CLOCK.pack(*divmod(when, 1000)))


def ticks(emu) -> int:
    return (now(emu) // 1000) & 0xFFFFFFFF


def elapsed(emu) -> int:
    """µs since the machine's wall clock last read its starting time."""
    return now(emu) - START_US


def advance(emu, us: int) -> None:
    if us > 0:
        set_now(emu, now(emu) + us)


def advance_to(emu, when: int) -> None:
    if when > now(emu):
        set_now(emu, when)


def skip_repeats(emu, since: Optional[int]) -> None:
    """For a driver: from now on, a timer that has fired at or after `since` doesn't count as due (next_due), so
    the machine jumps past an animation's ticks to the next thing that is new. None counts every timer again."""
    _machine(emu).repeats_since = since


def repeats_since(emu) -> Optional[int]:
    """The moment skip_repeats gave: timers that have fired since then aren't due. None: every timer is."""
    return _machine(emu).__dict__.get("repeats_since")


def next_due(emu) -> Optional[int]:
    """The first moment something is due: a timer, a sleep or timed wait ending. While skip_repeats is in force, a
    timer that has fired since it began isn't counted."""
    found = [d for d in (source(emu) for source in DUE_SOURCES) if d is not None]
    return min(found) if found else None


def allow_idle(emu, seconds: float) -> None:
    """For a driver: let the machine jump ahead, while every thread waits, until `seconds` from now. A later time
    already allowed stays."""
    m = _machine(emu)
    m.idle_horizon = max(m.__dict__.get("idle_horizon", 0), now(emu) + int(seconds * 1_000_000))


def allow_until(emu, when: int) -> None:
    """For a driver: let the machine jump ahead, while every thread waits, as far as `when` (a moment in µs, such as
    next_due's), and no further."""
    _machine(emu).idle_horizon = max(now(emu), when)


def hold(emu) -> None:
    """For a driver: take back what allow_idle allowed, so the machine jumps no further than now until a driver
    allows it again (to act before a program's timer, say, as a user who moves the mouse at once)."""
    _machine(emu).idle_horizon = now(emu)


def jump(emu, limit: Optional[int] = None) -> bool:
    """Every thread waits: move the clock on to the next due time. True when something is due now, or the clock
    moved to it. The clock moves no further than the driver's horizon, except to `limit`: the end of a wait or
    sleep the program itself asked for, which comes whatever the driver allows."""
    due = next_due(emu)
    if limit is not None:
        due = limit if due is None else min(due, limit)
    if due is None:
        return False
    if due <= now(emu):
        return True
    if due > max(_machine(emu).__dict__.get("idle_horizon", 0), limit or 0):
        return False
    set_now(emu, due)
    return True
