"""Check the Win16 handlers' argument sizes against a program's own calls.

A Pascal callee pops its arguments, so a handler declared with the wrong size corrupts the caller's stack without any
error. For each import, this counts the bytes pushed before each call to it, scanning back from the call through the
routine's instructions to the previous call, jump or label, and compares the commonest count with the declared one.

    python -m orgharness.win16check          every import whose declared size disagrees, in OPW.EXE and the DLLs on
                                             its disc
"""

from __future__ import annotations

import collections
import re
import sys
from typing import Dict, List, Tuple


def pushed_bytes(ne, handlers) -> Dict[str, collections.Counter]:
    """Import name -> Counter of the bytes pushed before each call to it. The scan looks past calls whose result is
    an argument: an import with a declared size (its arguments are subtracted) and an internal cdecl call (its
    `add sp, n` cancels its pushes); it stops at any other call, a jump, a return or a label."""
    from .win16 import SIZES

    def size(name):
        handler = handlers.get(name)
        return None if handler is None or handler[1] is None else sum(SIZES[c] for c in handler[1])

    found: Dict[str, collections.Counter] = collections.defaultdict(collections.Counter)
    for number, (_offset, _length, flags) in enumerate(ne.segments, 1):
        if flags & 1:
            continue
        fixups = ne.fixups[number]
        lines = ne.listing(number)
        for i, line in enumerate(lines):
            m = re.match(r"\s+\d+:([0-9A-F]{4})\s+lcall\b", line)
            if not m:
                continue
            name = fixups.get(int(m.group(1), 16) + 1)
            if not name or ":" in name:
                continue
            total, cleanup = 0, False
            for prev in reversed(lines[max(0, i - 60):i]):
                parts = prev.split()
                if not prev.startswith("  ") or len(parts) < 2:
                    break
                op = parts[1]
                if op == "push":
                    total += 2
                elif op == "pop":
                    total -= 2
                elif op == "add" and prev.split(None, 2)[2].startswith("sp, "):
                    total -= int(prev.split("sp, ")[1].split()[0], 0)
                    cleanup = True
                    continue
                elif op == "lcall":
                    m2 = re.match(r"\s+\d+:([0-9A-F]{4})", prev)
                    callee = fixups.get(int(m2.group(1), 16) + 1, "")
                    if ":" not in callee and size(callee) is not None:
                        total -= size(callee)
                    elif not cleanup:
                        break
                elif op in ("call", "ret", "retf", "jmp", "ljmp", "leave") or op.startswith("j"):
                    break
                cleanup = False
            found[name][total] += 1
    return found


# Imports whose calls never push exactly the declared size, each checked by hand at its call sites, by module: the
# extra bytes are an outer call's arguments pushed first, or the routine's own prologue, or an argument is the result
# of a call the scan can't see past.
REVIEWED = {
    "OPW.EXE": {
        "GDI.CreateMetaFile", "GDI.GetMapMode", "GDI.GetROP2", "GDI.SetMapMode", "GDI.SetBrushOrg",
        "GDI.UnrealizeObject", "KERNEL.GetDOSEnvironment", "KERNEL.GetModuleHandle", "KERNEL.GetSystemDirectory",
        "KERNEL.GetWinFlags", "KERNEL.LocalReAlloc", "KERNEL.LocalSize", "OPWFEN.FEN_INITTABLE",
        "OPWFEN.FEN_KILLTABLE", "USER.DestroyMenu", "USER.DrawMenuBar", "USER.GetCaretBlinkTime",
        "USER.GetCurrentTime", "USER.GetDlgCtrlID", "USER.GetMenuCheckMarkDimensions", "USER.GetMessagePos",
        "USER.LoadIcon", "USER.LoadMenu", "USER.SetTimer", "USER.UnregisterClass",
    },
    "CTL3DV2.DLL": {
        "KERNEL.FindResource", "KERNEL.GetDOSEnvironment", "KERNEL.GetModuleHandle", "KERNEL.LoadResource",
        "KERNEL.LocalReAlloc", "KERNEL.LocalSize", "KERNEL.LockResource",
    },
    "IMAGEMAN.DLL": {
        "GDI.CreateBitmap", "GDI.GetStockObject", "GDI.RestoreDC", "KERNEL.GetModuleFileName",
        "KERNEL.LocalReAlloc", "KERNEL.LocalSize", "USER.IntersectRect", "USER.OffsetRect", "USER.lstrcmpi",
    },
    "BBDISP.DLL": {"USER.GetDC", "USER.GetDesktopWindow"},
    "IMGBMP.DIL": {
        "KERNEL.GetDOSEnvironment", "KERNEL.LocalReAlloc", "KERNEL.LocalSize", "KERNEL.lstrlen", "USER.LoadString",
    },
}


def mismatches(ne, handlers, reviewed=frozenset()) -> List[Tuple[str, int, collections.Counter]]:
    """Imports none of whose calls pushes the declared size, leaving out those reviewed."""
    from .win16 import SIZES

    out = []
    for name, counts in sorted(pushed_bytes(ne, handlers).items()):
        handler = handlers.get(name)
        if handler is None or handler[1] is None or name in reviewed:
            continue
        declared = sum(SIZES[c] for c in handler[1])
        if declared not in counts:
            out.append((name, declared, counts))
    return out


def main(argv=None) -> int:
    from . import orgplus3, win16
    from . import gdi16, kernel16, opw16, user16  # noqa: F401

    disc = orgplus3.files()
    bad = []
    for module, reviewed in REVIEWED.items():
        for name, declared, counts in mismatches(orgplus3.NE(disc[module]), win16.HANDLERS16, reviewed):
            print(f"{module:13} {name:36} declared {declared:2}  pushed {dict(counts.most_common())}")
            bad.append(name)
    return 1 if bad else 0


if __name__ == "__main__":
    sys.exit(main())
