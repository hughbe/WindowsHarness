"""The OutlookRulesReader library against each Outlook version's own rules load and save.

`run` puts files through the load and save functions of one version, Outlook 2002 to Microsoft 365, that the
outlook*_rules modules call without starting Outlook. Each file is loaded as Import Rules loads one and as Outlook loads
its own copy. A file that Import Rules takes is then saved in every format that the version exports. Each file runs in
its own fork of one started emulator (forks.each), so no result depends on another file.

Outlook 2000's functions work differently, so for "2000" there are no exports. Its Import Rules load gives a verdict and a
count of rules. Its own copy is the profile's rules file, which it loads and saves again: `own_copy` is that file. It has
a profile and is logged on to it, because it looks up the names of document properties in the mail store and refuses a
file that has any when there is none.

    python -m windowsharness.rwzversions 2007 FILE... --out results.pkl
"""

from __future__ import annotations

import argparse
import importlib
import pickle
import signal
import sys
from dataclasses import dataclass, field
from typing import Dict, Iterable, Iterator, Optional, Tuple

from . import forks

VERSIONS = ("2000", "2002", "2003", "2007", "2010", "2013", "2016", "2019", "2021", "2024", "365")


@dataclass
class Result:
    """What one version did with a file. A load is its HRESULT and how many bytes it read."""

    imported: Optional[Tuple[int, int]] = None  # Import Rules
    owned: Optional[Tuple[int, int]] = None  # Outlook's own copy
    rules: int = 0  # how many rules the import gave
    exports: Dict[int, Tuple[int, bytes]] = field(default_factory=dict)  # by stamp: the save's HRESULT, and the bytes
    own_copy: Optional[Tuple[int, bytes]] = None  # the own copy, saved again at its own stamp
    stopped: str = ""  # why the emulator stopped, if it did: an access violation, say

    @property
    def accepted(self) -> bool:
        """Whether Import Rules or the own copy's load takes the file."""
        return any(load is not None and not load[0] & 0x80000000 for load in (self.imported, self.owned))


def nearest_stamp(data: bytes, stamps) -> int:
    """The export format that a file is already in, or the oldest one for a file from before all of them."""
    stamp = int.from_bytes(data[:4], "little")
    return max((s for s in stamps if s <= stamp < 0x1000000), default=min(stamps))


def _limit(seconds: int) -> None:
    """Ends this child with SIGALRM after `seconds`: a damaged count can have Outlook go round a loop for hours."""
    signal.signal(signal.SIGALRM, signal.SIG_DFL)
    signal.alarm(seconds)


def _work(module, emu, exports: str, seconds: int):
    def work(item: Tuple[object, bytes]) -> Result:
        from .emu import EmuError

        _limit(seconds)
        data, result = item[1], Result()
        try:
            rules = module.Rules(emu)
            result.imported = rules.load(data, module.IMPORT)
            if not result.imported[0] & 0x80000000:
                result.rules = rules.count
                stamps = {"all": module.VERSIONS, "same": (nearest_stamp(data, module.VERSIONS),), "none": ()}[exports]
                for stamp in stamps:
                    result.exports[stamp] = rules.save(stamp, module.EXPORT)
            own = module.Rules(emu)
            result.owned = own.load(data, module.OWN)
            if exports == "all" and not result.owned[0] & 0x80000000:
                result.own_copy = own.save(own.stream_version, module.OWN)
        except EmuError as exc:
            result.stopped = str(exc)[:300]
        return result
    return work


def _work_2000(module, emu, mapi: int, exports: str, seconds: int):
    def work(item: Tuple[object, bytes]) -> Result:
        from .emu import EmuError

        _limit(seconds)
        result = Result()
        try:
            hresult, count = module.load_import(emu, item[1])
            result.imported, result.rules = (hresult, len(item[1])), count
            if exports != "none" and not hresult & 0x80000000:
                emu.files[module.RULES_FILE] = bytearray(item[1])
                own = module.OwnRules(emu, mapi, delete=module.YES)
                own.load()
                if own.count == count:
                    saved = own.save()
                    result.own_copy = saved, bytes(emu.files.get(module.RULES_FILE, b""))
        except EmuError as exc:
            result.stopped = str(exc)[:300]
        return result
    return work


def run(version: str, files: Iterable[Tuple[object, bytes]], workers: int = 2, exports: str = "all",
        seconds: int = 120) -> Iterator[Tuple[object, Result]]:
    """(name, what the version did) for each (name, bytes), as each finishes. `exports` is the formats to save a file in
    that Import Rules takes: "all" of them, the "same" one as the file's, or "none". A file that takes longer than
    `seconds` is stopped."""
    module = importlib.import_module(f".outlook{version}_rules", __package__)
    if version == "2000":
        emu, mapi = module.session()
        module.OwnRules(emu, mapi, delete=module.YES)  # the same function asks whether to import newer rules
        work = _work_2000(module, emu, mapi, exports, seconds)
    else:
        emu = module.emulator()
        work = _work(module, emu, exports, seconds)
    for (name, _), result in forks.each(files, work, workers):
        yield name, result if isinstance(result, Result) else Result(stopped=str(result))


def main(argv=None) -> None:
    parser = argparse.ArgumentParser(description=__doc__.split("\n")[0])
    parser.add_argument("version", choices=VERSIONS)
    parser.add_argument("files", nargs="*", help="the files, or none to read their paths from standard input")
    parser.add_argument("--out", required=True)
    parser.add_argument("--workers", type=int, default=2)
    parser.add_argument("--exports", choices=("all", "same", "none"), default="all")
    parser.add_argument("--seconds", type=int, default=120, help="stop a file that takes longer")
    args = parser.parse_args(argv)
    paths = args.files or [line.rstrip("\n") for line in sys.stdin if line.strip()]

    def read():
        for path in paths:
            with open(path, "rb") as f:
                yield path, f.read()
    results = {}
    for name, result in run(args.version, read(), args.workers, args.exports, args.seconds):
        results[name] = result
        if len(results) * 10 // len(paths) != (len(results) - 1) * 10 // len(paths):
            print(f"{args.version}: {len(results)} of {len(paths)}", flush=True)
    with open(args.out, "wb") as f:
        pickle.dump(results, f)


if __name__ == "__main__":
    # The module by its own name, so that the saved results can be loaded elsewhere.
    importlib.import_module("windowsharness.rwzversions").main()
