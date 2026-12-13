"""Control-flow graphs of ORGCHART.EXE's functions, for following control dependence.

A function is decoded by following its jumps from its first instruction, so
data inside the code (switch tables) is never mistaken for instructions.
`jmp [table + reg*4]` takes its targets from the table. The function ends
where the next one starts (every function has the same prologue, see
disasm.function_start).

For a conditional branch, `branch_info(address)` says where its two paths
meet again (the branch block's immediate post-dominator, or EXIT when they
only meet by returning) and whether it is a loop exit (the branch is in a
natural loop and one of its targets is outside it).
"""

from __future__ import annotations

import bisect
from dataclasses import dataclass, field
from typing import Dict, List, Optional, Set, Tuple

import capstone
from capstone import x86_const as cx

from . import disasm

EXIT = -1
MAX_TABLE = 512

_MD = capstone.Cs(capstone.CS_ARCH_X86, capstone.CS_MODE_32)
_MD.detail = True


@dataclass
class Function:
    start: int
    end: int
    blocks: Dict[int, List[int]] = field(default_factory=dict)  # block start -> successor block starts (EXIT)
    block_of: Dict[int, int] = field(default_factory=dict)  # instruction address -> its block start
    last: Dict[int, int] = field(default_factory=dict)  # block start -> address of its last instruction
    ipdom: Dict[int, int] = field(default_factory=dict)
    loops: List[Set[int]] = field(default_factory=list)


def _bounds(address: int) -> Tuple[int, int]:
    starts = disasm._starts()
    i = bisect.bisect_right(starts, address) - 1
    start = starts[i]
    end = starts[i + 1] if i + 1 < len(starts) else start + 0x10000
    return start, end


def _decode_all(start: int, end: int):
    """Follow the code from start; return {address: (size, kind, targets)}."""
    _, base, img, _, _, _ = disasm._image()
    insns: Dict[int, Tuple[int, str, List[int]]] = {}
    work = [start]
    while work:
        at = work.pop()
        while start <= at < end and at not in insns:
            insn = next(_MD.disasm(img[at - base: at - base + 16], at, 1), None)
            if insn is None:
                insns[at] = (1, "stop", [])
                break
            nxt = at + insn.size
            ops = insn.operands
            if insn.group(capstone.CS_GRP_RET) or insn.id in (cx.X86_INS_HLT, cx.X86_INS_INT3):
                insns[at] = (insn.size, "ret", [])
                break
            if insn.group(capstone.CS_GRP_JUMP):
                if ops and ops[0].type == cx.X86_OP_IMM:
                    target = ops[0].imm
                    inside = start <= target < end
                    if insn.id == cx.X86_INS_JMP:
                        insns[at] = (insn.size, "jmp", [target] if inside else [])
                        if inside:
                            work.append(target)
                        break
                    insns[at] = (insn.size, "jcc", ([target] if inside else []) + [nxt])
                    if inside:
                        work.append(target)
                    at = nxt
                    continue
                if insn.id == cx.X86_INS_JMP and ops and ops[0].type == cx.X86_OP_MEM and ops[0].mem.disp:
                    targets = []
                    table = ops[0].mem.disp & 0xFFFFFFFF
                    for k in range(MAX_TABLE):
                        off = table + 4 * k - base
                        if not 0 <= off < len(img) - 4:
                            break
                        t = int.from_bytes(img[off: off + 4], "little")
                        if not start <= t < end:
                            break
                        targets.append(t)
                    insns[at] = (insn.size, "switch", targets)
                    work.extend(targets)
                    break
                insns[at] = (insn.size, "ret", [])  # jmp reg: leaves as far as we can tell
                break
            insns[at] = (insn.size, "other", [])
            at = nxt
    return insns


def _blocks(fn: Function, insns) -> None:
    leaders = {fn.start}
    for at, (size, kind, targets) in insns.items():
        if kind in ("jcc", "jmp", "switch"):
            leaders.update(targets)
            leaders.add(at + size)
    order = sorted(insns)
    current = None
    for at in order:
        if at in leaders or current is None:
            current = at
            fn.blocks[current] = []
        fn.block_of[at] = current
        fn.last[current] = at
        size, kind, targets = insns[at]
        nxt = at + size
        if kind == "ret" or kind == "stop":
            fn.blocks[current] = [EXIT]
            current = None
        elif kind in ("jcc", "jmp", "switch"):
            succ = list(targets) if targets else ([EXIT] if kind != "jcc" else [])
            fn.blocks[current] = succ
            current = None
        elif nxt not in insns:
            fn.blocks[current] = [EXIT]
            current = None
        elif nxt in leaders:
            fn.blocks[current] = [nxt]
            current = None
    for b, succ in fn.blocks.items():
        fn.blocks[b] = [s if s == EXIT else fn.block_of.get(s, EXIT) for s in succ] or [EXIT]


def _idoms(nodes: List[int], preds: Dict[int, List[int]], root: int) -> Dict[int, int]:
    """Cooper, Harvey and Kennedy's iterative dominator algorithm over nodes in reverse postorder."""
    index = {n: i for i, n in enumerate(nodes)}
    idom = {root: root}
    changed = True
    while changed:
        changed = False
        for n in nodes:
            if n == root:
                continue
            ps = [p for p in preds.get(n, []) if p in idom]
            if not ps:
                continue
            new = ps[0]
            for p in ps[1:]:
                a, b = p, new
                while a != b:
                    while index[a] > index[b]:
                        a = idom[a]
                    while index[b] > index[a]:
                        b = idom[b]
                new = a
            if idom.get(n) != new:
                idom[n] = new
                changed = True
    return idom


def _postorder(succ: Dict[int, List[int]], root: int) -> List[int]:
    seen, out, stack = {root}, [], [(root, iter(succ.get(root, [])))]
    while stack:
        node, it = stack[-1]
        for nxt in it:
            if nxt not in seen:
                seen.add(nxt)
                stack.append((nxt, iter(succ.get(nxt, []))))
                break
        else:
            stack.pop()
            out.append(node)
    return out


def _analyse(fn: Function) -> None:
    succ = {b: list(s) for b, s in fn.blocks.items()}
    succ.setdefault(EXIT, [])
    preds: Dict[int, List[int]] = {}
    for b, ss in succ.items():
        for s in ss:
            preds.setdefault(s, []).append(b)
    # post-dominators: dominators of the reversed graph, rooted at EXIT
    rorder = list(reversed(_postorder(preds, EXIT)))
    pidom = _idoms(rorder, succ, EXIT)
    fn.ipdom = {b: pidom[b] for b in fn.blocks if b in pidom}
    # dominators and natural loops
    order = list(reversed(_postorder(succ, fn.start)))
    idom = _idoms(order, preds, fn.start)

    def dominates(a, b):
        while True:
            if a == b:
                return True
            if b == fn.start or b not in idom:
                return False
            b = idom[b]

    for b, ss in succ.items():
        for s in ss:
            if s != EXIT and b in idom and dominates(s, b):  # back edge b -> s
                body = {s, b}
                work = [b]
                while work:
                    n = work.pop()
                    for p in preds.get(n, []):
                        if p not in body and p != EXIT:
                            body.add(p)
                            work.append(p)
                fn.loops.append(body)


_FUNCTIONS: Dict[int, Function] = {}


def function(address: int) -> Function:
    start, end = _bounds(address)
    fn = _FUNCTIONS.get(start)
    if fn is None:
        fn = Function(start, end)
        _blocks(fn, _decode_all(start, end))
        _analyse(fn)
        _FUNCTIONS[start] = fn
    return fn


def branch_info(address: int) -> Tuple[Optional[int], bool]:
    """(join, loop_exit) for the conditional branch at address.

    join is the address where both paths meet again, EXIT if they only meet
    by returning, or None if the branch isn't in the function's graph.
    """
    fn = function(address)
    block = fn.block_of.get(address)
    if block is None or fn.last.get(block) != address:
        return None, False
    join = fn.ipdom.get(block)
    if join is None:
        return None, False
    succ = fn.blocks[block]
    loop_exit = any(block in loop and any(s not in loop for s in succ) for loop in fn.loops)
    return join, loop_exit
