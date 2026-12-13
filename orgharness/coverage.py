"""Branch coverage of a program's code in the emulator: which sides of its conditional branches ever ran.

Unicorn calls a block hook at the start of each translated block it runs. A block ends at a branch, so a block that
ends with a conditional jump has two successors: the jump's target and the instruction after it. A successor that
never starts a block was never taken. Those untaken sides are the program's paths that nothing has run yet, which is
what a corpus is missing.

    cov = BranchCoverage(emu, start, end)   # hook the code in [start, end)
    ... run things ...
    cov.stop()
    data = cov.data()                       # {"blocks": {start: size}} (JSON-able), to merge across runs
    report(merge([data, ...]), "RULESWIZ.DLL")   # the untaken sides, by function
"""

from __future__ import annotations

import bisect
import json
from typing import Dict, Iterable, List, Optional, Tuple

import capstone
from unicorn import UC_HOOK_BLOCK

from . import disasm

_md = capstone.Cs(capstone.CS_ARCH_X86, capstone.CS_MODE_32)


class BranchCoverage:
    """Records the blocks run in [start, end): their start addresses and sizes. With `module` (an emulator module
    that was loaded away from its preferred base), the addresses are recorded at its preferred base, as the binary
    on disk and the report have them."""

    def __init__(self, emu, start: int, end: int, module=None):
        self.emu, self.blocks = emu, {}
        blocks = self.blocks
        # A module moved by the loader has its parsed headers moved with it (pefile's relocate_image rewrites
        # ImageBase), so its preferred base is read from the file itself.
        shift = module.base - disasm._load(module.file_name)[1] if module is not None else 0

        def on_block(uc, address, size, _user):
            blocks[address - shift] = size

        self.handle = emu.uc.hook_add(UC_HOOK_BLOCK, on_block, begin=start, end=end - 1)

    def stop(self) -> None:
        if self.handle is not None:
            self.emu.uc.hook_del(self.handle)
            self.handle = None

    def data(self) -> dict:
        return {"blocks": {str(a): s for a, s in self.blocks.items()}}


def merge(datas: Iterable[dict]) -> Dict[int, int]:
    blocks: Dict[int, int] = {}
    for data in datas:
        for a, s in data["blocks"].items():
            blocks[int(a)] = max(blocks.get(int(a), 0), s)
    return blocks


def _last_instruction(image: bytes, base: int, address: int, size: int):
    last = None
    for ins in _md.disasm(image[address - base: address - base + size], address):
        last = ins
    return last


def untaken(blocks: Dict[int, int], binary_name: str) -> List[Tuple[int, int, str]]:
    """The conditional branches run whose one side never ran: (branch address, untaken successor, which side)."""
    _, base, image, _, _, _ = disasm._load(binary_name)
    image = bytes(image)
    starts = set(blocks)
    # A block can be entered in the middle by another (Unicorn splits blocks where jumps land), so a successor counts
    # as run if any run block covers it.
    ordered = sorted(blocks)

    def ran(address: int) -> bool:
        if address in starts:
            return True
        i = bisect.bisect_right(ordered, address) - 1
        return i >= 0 and ordered[i] <= address < ordered[i] + blocks[ordered[i]]

    out = []
    for address, size in blocks.items():
        ins = _last_instruction(image, base, address, size)
        if ins is None or not ins.mnemonic.startswith(("j", "loop")) or ins.mnemonic == "jmp":
            continue
        try:
            target = int(ins.op_str, 16)
        except ValueError:
            continue
        after = ins.address + ins.size
        for successor, side in ((target, "jump"), (after, "fall-through")):
            if not ran(successor):
                out.append((ins.address, successor, side))
    return sorted(out)


def report(blocks: Dict[int, int], binary_name: str, lo: int = 0, hi: int = 1 << 32, context: int = 4) -> str:
    """The untaken sides in [lo, hi), grouped by the function they're in (by its prologue), with the first
    instructions of each untaken side."""
    disasm.use(binary_name)
    lines = []
    sides = [u for u in untaken(blocks, binary_name) if lo <= u[0] < hi]
    by_function: Dict[int, list] = {}
    for branch, successor, side in sides:
        try:
            function = disasm.function_start(branch)
        except ValueError:
            function = 0
        by_function.setdefault(function, []).append((branch, successor, side))
    total = len(blocks)
    lines.append(f"{total} blocks run; {len(sides)} branch sides never taken in {len(by_function)} functions")
    for function in sorted(by_function):
        lines.append(f"\nfunction 0x{function:08X}:")
        for branch, successor, side in by_function[function]:
            first = list(disasm.lines(successor, context, stop_at_ret=True))
            lines.append(f"  0x{branch:08X} {side} -> 0x{successor:08X}: " + " | ".join(l.split(": ", 1)[1] for l in first))
    return "\n".join(lines)


def main(argv=None) -> int:
    import argparse

    parser = argparse.ArgumentParser(description="Report the branch sides a coverage file never took.")
    parser.add_argument("files", nargs="+")
    parser.add_argument("--binary", required=True)
    parser.add_argument("--lo", type=lambda v: int(v, 0), default=0)
    parser.add_argument("--hi", type=lambda v: int(v, 0), default=1 << 32)
    args = parser.parse_args(argv)
    blocks = merge(json.load(open(f)) for f in args.files)
    print(report(blocks, args.binary, args.lo, args.hi))
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
