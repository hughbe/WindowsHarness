"""Parity fuzzing: the OutlookRulesReader library against Outlook 97's own Rules Wizard.

Each case is an Outlook 97 rules stream (the G1 stream Outlook 97 keeps its own rules in, ruleswiz.profile_stream),
usually one of the repository's Outlook 97 samples with a few bytes changed. Outlook 97 loads it
(RulesWizard.load) and, if it takes it, saves it again (RulesWizard.save). The library reads the case and Outlook
97's saved copy through its command-line tool rwzjson (OutlookRulesReader/Tools/RulesParity). A difference is a
finding:

    o97-only       Outlook 97 loads the stream; the library throws.
    library-only   The library reads the stream; Outlook 97 refuses it with a message.
    o97-crash      Outlook 97's loader fails in the emulator (an EmuError): no verdict.
    reread         Both read it, but the library reads Outlook 97's saved copy differently from the stream:
                   Outlook 97 understood (or rewrote) something otherwise than the library did.
    o97-output     The library can't read what Outlook 97 saved.
    writes-differently  Both read it alike, but the library writes other bytes than Outlook 97 saves.
    lossy          The library doesn't write the stream back byte for byte, and makes a change Outlook 97 doesn't
                   make (Outlook 97 may change more).

Findings are grouped by a signature (the kind, the library's error and Outlook 97's message), and the first case
of each group is kept in the output directory with what each side said.

    python -m windowsharness.rwzparity --cases 500 --out /tmp/parity [--seed 1] [--mutations 1-3]
"""

from __future__ import annotations

import argparse
import glob
import json
import os
import random
import re
import struct
import subprocess
import sys
from dataclasses import dataclass, field
from typing import Dict, List, Optional, Sequence, Tuple

from . import binary

RULES_REPO = os.path.join(os.path.dirname(binary.REPO_DIR), "OutlookRulesReader")
RESOURCES = os.path.join(RULES_REPO, "Tests", "OutlookRulesReaderTests", "Resources")
RWZJSON = os.path.join(RULES_REPO, "Tools", "RulesParity", ".build", "release", "rwzjson")

INTERESTING_8 = (0x00, 0x01, 0x02, 0x7F, 0x80, 0xFE, 0xFF)
INTERESTING_32 = (0, 1, 2, 3, 4, 0x7F, 0x80, 0xFF, 0x100, 0x7FFF, 0x8000, 0xFFFF, 0x10000, 0x7FFFFFFF, 0x80000000,
                  0xFFFFFFFE, 0xFFFFFFFF)
STAMP = 4  # the version stamp: Outlook 97 refuses any stream outside 960706-970102, so it is mostly left alone


def seeds() -> List[Tuple[str, bytes]]:
    """The repository's Outlook 97 samples, each as Outlook 97's own copy (a G1 stream)."""
    from .ruleswiz import profile_stream

    out = []
    for path in sorted(glob.glob(os.path.join(RESOURCES, "**", "Outlook97_*.rwz"), recursive=True)):
        with open(path, "rb") as f:
            out.append((os.path.basename(path), profile_stream(f.read())))
    return out


def mutations(data: bytes, rng: random.Random, count: int) -> List[tuple]:
    """`count` random changes for `data`, each a tuple apply() replays: (op, offset, argument)."""
    ops, size = [], len(data)
    for _ in range(count):
        low = 0 if rng.random() < 0.05 else STAMP
        if size <= low:
            break
        at = rng.randrange(low, size)
        op = rng.choice(("flip", "byte", "u16", "u32", "u32", "delete", "insert", "duplicate", "truncate"))
        if op == "flip":
            ops.append((op, at, rng.randrange(8)))
        elif op == "byte":
            ops.append((op, at, rng.choice(INTERESTING_8)))
        elif op in ("u16", "u32"):
            n = 2 if op == "u16" else 4
            if at + n > size:
                continue
            old = int.from_bytes(apply(data, ops)[at:at + n], "little")
            value = rng.choice(INTERESTING_32 + (old + 1, old - 1, old * 2, size - at))
            ops.append((op, at, value & ((1 << 8 * n) - 1)))
        elif op == "delete":
            ops.append((op, at, rng.randint(1, 8)))
            size -= ops[-1][2]
        elif op == "insert":
            chunk = bytes(rng.choice(INTERESTING_8) if rng.random() < 0.5 else rng.randrange(256)
                          for _ in range(rng.randint(1, 8)))
            ops.append((op, at, chunk.hex()))
            size += len(chunk)
        elif op == "duplicate":
            ops.append((op, at, rng.randint(1, 32)))
            size += ops[-1][2]
        else:
            ops.append((op, at, None))
            size = at
    return ops


def apply(data: bytes, ops: Sequence[tuple]) -> bytes:
    """`data` with the changes made in order. A change past the end of the data is skipped."""
    buf = bytearray(data)
    for op, at, arg in ops:
        if at >= len(buf):
            continue
        if op == "flip":
            buf[at] ^= 1 << arg
        elif op == "byte":
            buf[at] = arg
        elif op in ("u16", "u32"):
            n = 2 if op == "u16" else 4
            if at + n <= len(buf):
                buf[at:at + n] = arg.to_bytes(n, "little")
        elif op == "delete":
            del buf[at:at + arg]
        elif op == "insert":
            buf[at:at] = bytes.fromhex(arg)
        elif op == "duplicate":
            buf[at:at] = buf[at:at + arg]
        elif op == "truncate":
            del buf[at:]
    return bytes(buf)


def describe(ops: Sequence[tuple]) -> List[str]:
    return [f"{op} {at}" + ("" if arg is None else f" {arg:#x}" if isinstance(arg, int) else f" {arg}")
            for op, at, arg in ops]


@dataclass
class Case:
    name: str  # the sample it was made from
    seed: bytes  # that sample's stream
    ops: List[tuple] = field(default_factory=list)  # the changes made to it (mutations)
    data: bytes = b""
    o97: str = ""  # "accepted", "refused: <message>" or "crash: <kind>"
    o97_saved: Optional[bytes] = None
    library: dict = field(default_factory=dict)  # rwzjson's line for the stream
    library_saved: dict = field(default_factory=dict)  # and for Outlook 97's saved copy
    path: str = ""
    saved_path: str = ""

    def __post_init__(self):
        self.data = apply(self.seed, self.ops)


def run_o97(wizard, case: Case) -> None:
    verdict = wizard.load(case.data)
    if verdict.error is not None:
        case.o97 = f"crash: {verdict.error.kind}: {verdict.error}"
    elif verdict.messages:
        case.o97 = "refused: " + " | ".join(verdict.messages)
    else:
        case.o97 = "accepted"
        try:
            case.o97_saved = wizard.save()
        except Exception as exc:  # an EmuError while saving
            case.o97 = f"crash: save: {exc}"


def run_library(paths: Sequence[str]) -> Dict[str, dict]:
    out = subprocess.run([RWZJSON], input="\n".join(paths) + "\n", capture_output=True, text=True, check=True)
    lines = [json.loads(line) for line in out.stdout.splitlines() if line.strip()]
    return {line["path"]: line for line in lines}


def _error_kind(error: str) -> str:
    """The library's error without its values: "dataSizeMismatch", "lengthOutOfRange", ..."""
    return re.split(r"[(:\s]", error.split(".")[-1] if error.startswith("OutlookRulesReader.") else error, 1)[0]


def _message_kind(o97: str) -> str:
    return re.sub(r"\d+", "N", o97)[:100]


def judge(case: Case) -> List[Tuple[str, str]]:
    """Each finding for the case: (kind, signature)."""
    lib, o97 = case.library, case.o97
    found = []
    if o97.startswith("crash"):
        found.append(("o97-crash", _message_kind(o97.split(" at 0x")[0])))
    elif o97 == "accepted" and not lib.get("ok"):
        found.append(("o97-only", _error_kind(lib.get("error", ""))))
    elif o97.startswith("refused") and lib.get("ok"):
        found.append(("library-only", _message_kind(o97)))
    written = _written(case)
    if lib.get("ok") and not lib.get("roundtrip") and not _changes_as_outlook_97_does(case.data, written, case.o97_saved):
        found.append(("lossy", _first_difference(case.data, written)))  # the library changed the stream its own way
    if o97 == "accepted" and case.o97_saved is not None:
        saved = case.library_saved
        if not saved.get("ok"):
            found.append(("o97-output", _error_kind(saved.get("error", ""))))
        elif lib.get("ok") and saved.get("model") != lib.get("model"):
            found.append(("reread", _model_diff_kind(lib["model"], saved["model"])))
        elif lib.get("ok") and written != case.o97_saved:
            found.append(("writes-differently", _first_difference(written, case.o97_saved)))
    return found


def _changes_as_outlook_97_does(original: bytes, written: Optional[bytes], o97: Optional[bytes]) -> bool:
    """True when every byte the library changed, Outlook 97 changed the same way, though Outlook 97 may change more
    (such as Reserved fields it writes as 0, or bytes after the end it drops). When the library changes the length,
    its stream must be Outlook 97's exactly."""
    if written is None or o97 is None:
        return False
    if len(written) != len(original):
        return written == o97
    return all(i < len(o97) and written[i] == o97[i] for i in range(len(original)) if written[i] != original[i])


def _written(case: Case) -> Optional[bytes]:
    """What the library writes for the case: the stream itself when it round-trips."""
    if not case.library.get("ok"):
        return None
    if case.library.get("roundtrip"):
        return case.data
    with open(case.library["written"], "rb") as f:
        return f.read()


def _first_difference(library: bytes, o97: bytes) -> str:
    """How the library's output differs from Outlook 97's, coarsely, so one cause makes one group."""
    if library.startswith(o97):
        return "the library keeps bytes after the end that Outlook 97 drops"
    if o97.startswith(library):
        return "Outlook 97 writes bytes after the end that the library doesn't"
    if len(library) == len(o97):
        return "same length, other bytes"
    return "other length"


def _model_diff_kind(before: str, after: str) -> str:
    """The first line that differs, with numbers and quoted text taken out, so like differences group together."""
    a, b = before.splitlines(), after.splitlines()
    for x, y in zip(a, b):
        if x != y:
            return re.sub(r'"[^"]*"|\d+', "_", f"{x.strip()} -> {y.strip()}")[:160]
    return f"rule lines {len(a)} -> {len(b)}"


def check(wizard, cases: Sequence[Case], work: str) -> None:
    """Run each case through Outlook 97 and the library."""
    paths = []
    for i, case in enumerate(cases):
        run_o97(wizard, case)
        case.path = os.path.join(work, f"{i}.rwz")
        with open(case.path, "wb") as f:
            f.write(case.data)
        paths.append(case.path)
        if case.o97_saved is not None:
            case.saved_path = case.path + ".o97"
            with open(case.saved_path, "wb") as f:
                f.write(case.o97_saved)
            paths.append(case.saved_path)
    lines = run_library(paths)
    for case in cases:
        case.library = lines.get(case.path, {})
        case.library_saved = lines.get(case.saved_path, {})


def smallest(wizard, case: Case, kind: str, signature: str, work: str) -> Case:
    """The case with every change it doesn't need for the finding taken out, one at a time."""
    ops = list(case.ops)
    i = 0
    while i < len(ops):
        trial = Case(case.name, case.seed, ops[:i] + ops[i + 1:])
        check(wizard, [trial], work)
        if (kind, signature) in judge(trial):
            ops, case = trial.ops, trial
        else:
            i += 1
    return case


def fuzz(cases: int, out_dir: str, seed: int = 1, mutations_per_case: Tuple[int, int] = (1, 3), batch: int = 200,
         include_seeds: bool = True, minimise: bool = True, log=print) -> Dict[Tuple[str, str], dict]:
    from .ruleswiz import RulesWizard

    if not os.path.exists(RWZJSON):
        raise SystemExit(f"build the library's tool first: cd {os.path.dirname(os.path.dirname(os.path.dirname(RWZJSON)))}"
                         " && swift build -c release")
    os.makedirs(out_dir, exist_ok=True)
    work = os.path.join(out_dir, "work")
    os.makedirs(work, exist_ok=True)
    rng = random.Random(seed)
    corpus = seeds()
    wizard = RulesWizard()
    # Uncounted, as Outlook's emulators run (emu.Emulator.uncounted_over): a load can take a billion instructions and
    # still finish, as one with a string count read from past the end of the file does. The stub-call budget and
    # the watchdog still stop a real runaway.
    wizard.emu.uncounted_over = 20_000_000
    groups: Dict[Tuple[str, str], dict] = {}
    todo: List[Case] = [Case(name, data) for name, data in corpus] if include_seeds else []
    made = 0
    while made < cases or todo:
        while len(todo) < batch and made < cases:
            name, data = rng.choice(corpus)
            todo.append(Case(name, data, mutations(data, rng, rng.randint(*mutations_per_case))))
            made += 1
        chunk, todo = todo, []
        check(wizard, chunk, work)
        for case in chunk:
            for kind, signature in judge(case):
                group = groups.get((kind, signature))
                if group is None:
                    group = groups[(kind, signature)] = {"kind": kind, "signature": signature, "count": 0}
                    if minimise:
                        case = smallest(wizard, case, kind, signature, work)
                    _keep(out_dir, len(groups), group, case)
                group["count"] += 1
        log(f"{made}/{cases} cases, {len(groups)} kinds of difference")
    with open(os.path.join(out_dir, "findings.json"), "w") as f:
        json.dump(sorted(groups.values(), key=lambda g: (g["kind"], -g["count"])), f, indent=1)
    return groups


def _keep(out_dir: str, number: int, group: dict, case: Case) -> None:
    base = os.path.join(out_dir, f"{number:03d}-{group['kind']}")
    with open(base + ".rwz", "wb") as f:
        f.write(case.data)
    if case.o97_saved is not None:
        with open(base + ".o97.rwz", "wb") as f:
            f.write(case.o97_saved)
    group["example"] = os.path.basename(base) + ".rwz"
    group["sample"] = case.name
    group["changes"] = describe(case.ops) or ["(the sample as it is)"]
    group["o97"] = case.o97
    group["library"] = {k: v for k, v in case.library.items() if k != "path"}
    if case.library_saved:
        group["library_reading_o97_copy"] = {k: v for k, v in case.library_saved.items() if k != "path"}


def main(argv: Optional[Sequence[str]] = None) -> None:
    parser = argparse.ArgumentParser(description=__doc__.split("\n")[0])
    parser.add_argument("--cases", type=int, default=500)
    parser.add_argument("--out", required=True)
    parser.add_argument("--seed", type=int, default=1)
    parser.add_argument("--mutations", default="1-3", help="how many changes a case gets: MIN-MAX")
    args = parser.parse_args(argv)
    low, high = (int(x) for x in args.mutations.split("-"))
    groups = fuzz(args.cases, args.out, args.seed, (low, high))
    for group in sorted(groups.values(), key=lambda g: (g["kind"], -g["count"])):
        print(f"{group['count']:6d}  {group['kind']:13s} {group['signature']}")


if __name__ == "__main__":
    main()
