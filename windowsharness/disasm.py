"""Disassemble a program with imports and exports annotated.

    python -m windowsharness.disasm 0x4B4568 [0x48C2BD ...] [-n 200] [--no-stop]
    python -m windowsharness.disasm --callers 0x4C0880
    python -m windowsharness.disasm --binary RULESWIZ.DLL 0x1000C713

The program is ORGCHART.EXE unless `use()` or `--binary` names another of
the programs `binary.path` knows.
"""

from __future__ import annotations

import argparse
import bisect
import re
import struct
import sys
from functools import lru_cache
from typing import Dict, Iterator, List

import capstone
import pefile

from . import binary


_target = "ORGCHART.EXE"


def use(name: str) -> None:
    """Disassemble another program from now on (a name `binary.path` knows)."""
    global _target
    _target = name


def _image():
    return _load(_target)


@lru_cache(maxsize=None)
def _load(name: str):
    with open(binary.path(name), "rb") as f:
        pe = pefile.PE(data=f.read())
    base = pe.OPTIONAL_HEADER.ImageBase
    img = pe.get_memory_mapped_image(ImageBase=base)
    imports: Dict[int, str] = {}
    for dll in pe.DIRECTORY_ENTRY_IMPORT:
        for imp in dll.imports:
            imports[imp.address] = imp.name.decode() if imp.name else f"{dll.dll.decode()}#{imp.ordinal}"
    exports = {}
    if hasattr(pe, "DIRECTORY_ENTRY_EXPORT"):
        exports = {base + e.address: e.name.decode() for e in pe.DIRECTORY_ENTRY_EXPORT.symbols if e.name}
    text = next(s for s in pe.sections if s.Name.startswith(b".text"))
    return pe, base, img, imports, exports, (base + text.VirtualAddress, text.Misc_VirtualSize)


def names() -> Dict[int, str]:
    _, _, _, imports, exports, _ = _image()
    return {**imports, **exports}


def lines(address: int, count: int = 200, stop_at_ret: bool = True) -> Iterator[str]:
    _, base, img, imports, exports, _ = _image()
    md = capstone.Cs(capstone.CS_ARCH_X86, capstone.CS_MODE_32)
    off = address - base
    for i, ins in enumerate(md.disasm(img[off : off + count * 16], address)):
        notes = []
        for m in re.findall(r"0x[0-9a-f]+", ins.op_str):
            v = int(m, 16)
            if v in imports:
                notes.append(imports[v])
            elif v in exports:
                notes.append(exports[v])
        note = f"  ; {', '.join(notes)}" if notes else ""
        yield f"{ins.address:08x}: {ins.mnemonic} {ins.op_str}{note}"
        if i + 1 >= count or (stop_at_ret and ins.mnemonic == "ret"):
            break


def callers(target: int) -> List[int]:
    """Addresses of direct `call rel32` and `jmp rel32` instructions to target."""
    _, base, img, _, _, (text_va, text_size) = _image()
    code = img[text_va - base : text_va - base + text_size]
    found = []
    for m in re.finditer(rb"[\xe8\xe9]", code):
        at = m.start()
        if at + 5 > len(code):
            break
        (rel,) = struct.unpack_from("<i", code, at + 1)
        if text_va + at + 5 + rel == target:
            found.append(text_va + at)
    return found


def _starts() -> List[int]:
    return _starts_of(_target)


@lru_cache(maxsize=None)
def _starts_of(name: str) -> List[int]:
    _, base, img, _, _, (text_va, text_size) = _load(name)
    code = img[text_va - base : text_va - base + text_size]
    return [text_va + m.start() for m in re.finditer(rb"\x55\x8b\xec", code)]


def function_start(address: int) -> int:
    """The nearest `push ebp; mov ebp, esp` at or before address.

    The program is unoptimised, so every function starts with this prologue.
    """
    starts = _starts()
    i = bisect.bisect_right(starts, address) - 1
    if i < 0:
        raise ValueError(f"no prologue before 0x{address:08X}")
    return starts[i]

def main(argv=None) -> int:
    ap = argparse.ArgumentParser(prog="windowsharness.disasm")
    ap.add_argument("addresses", nargs="+", type=lambda t: int(t, 16))
    ap.add_argument("-n", type=int, default=200)
    ap.add_argument("--no-stop", action="store_true", help="don't stop at the first ret")
    ap.add_argument("--callers", action="store_true")
    ap.add_argument("--binary", default="ORGCHART.EXE", help="the program to disassemble, for example RULESWIZ.DLL")
    args = ap.parse_args(argv)
    use(args.binary)
    for address in args.addresses:
        print(f"===== {address:08x}")
        if args.callers:
            for a in callers(address):
                print(f"{a:08x}")
        else:
            for line in lines(address, args.n, not args.no_stop):
                print(line)
    return 0


if __name__ == "__main__":
    sys.exit(main())

