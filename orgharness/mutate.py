"""Make controlled changes to an OPX file and keep its footer valid.

A record is selected as `ID` or `ID#N`, where ID is a record id such as
0x0051 and N picks the Nth occurrence in file order (default 0). `ID#*`
selects every occurrence.

Command line:

    python -m orgharness.mutate dump FILE
    python -m orgharness.mutate check FILE...
    python -m orgharness.mutate fix FILE -o OUT
    python -m orgharness.mutate edit FILE -o OUT  OP [OP ...]
    python -m orgharness.mutate sweep FILE -d DIR  SEL:OFF:TYPE  START:STOP[:STEP]

Edit operations (applied in order):

    set=SEL:OFF:TYPE=VALUE   TYPE is u8 u16 i16 u32 i32, or hex for raw bytes
    flip=SEL:OFF:BIT         toggle one bit of the payload byte at OFF
    delete=SEL               remove the record or section
    dup=SEL                  insert a copy right after it
    insert=SEL:ID:HEX        insert a new record ID with payload HEX right after it
    truncate=SEL:LEN         cut the payload to LEN bytes
    extend=SEL:HEX           append bytes to the payload
    poke=FILEOFF:HEX         overwrite raw file bytes (footer is still fixed)
"""

from __future__ import annotations

import argparse
import copy
import os
import struct
import sys
from typing import Callable, Iterable, List, Sequence

from . import opx

TYPES = {"u8": "<B", "u16": "<H", "i16": "<h", "u32": "<I", "i32": "<i"}


def _int(text: str) -> int:
    return int(text, 0)


def select(tree: opx.OpxFile, selector: str) -> List[opx.Item]:
    rid_text, _, which = selector.partition("#")
    rid = _int(rid_text)
    matches = tree.find(rid)
    if which == "*":
        if not matches:
            raise KeyError(f"no 0x{rid:04X} record")
        return matches
    index = _int(which) if which else 0
    if index >= len(matches):
        raise KeyError(f"0x{rid:04X}#{index}: only {len(matches)} found")
    return [matches[index]]


def _parent_of(tree: opx.OpxFile, target: opx.Item) -> opx.Item:
    for item, _ in tree.root.walk():
        if any(child is target for child in item.children):
            return item
    raise KeyError("item has no parent")


def set_value(item: opx.Item, offset: int, kind: str, value: str) -> None:
    if kind == "hex":
        raw = bytes.fromhex(value)
    else:
        raw = struct.pack(TYPES[kind], _int(value))
    if offset + len(raw) > len(item.payload):
        raise IndexError(
            f"0x{item.id:04X}: offset {offset}+{len(raw)} is past its {len(item.payload)} bytes"
        )
    item.payload[offset : offset + len(raw)] = raw


def apply_op(tree: opx.OpxFile, op: str) -> None:
    name, _, arg = op.partition("=")
    if name == "set":
        sel, off, rest = arg.split(":", 2)
        kind, _, value = rest.partition("=")
        for item in select(tree, sel):
            set_value(item, _int(off), kind, value)
    elif name == "flip":
        sel, off, bit = arg.split(":")
        for item in select(tree, sel):
            item.payload[_int(off)] ^= 1 << _int(bit)
    elif name == "delete":
        for item in select(tree, arg):
            _parent_of(tree, item).children.remove(item)
    elif name == "dup":
        for item in select(tree, arg):
            siblings = _parent_of(tree, item).children
            siblings.insert(siblings.index(item) + 1, copy.deepcopy(item))
    elif name == "insert":
        sel, ident, raw = arg.split(":")
        for item in select(tree, sel):
            siblings = _parent_of(tree, item).children
            siblings.insert(siblings.index(item) + 1, opx.Item(id=_int(ident), offset=0, payload=bytearray.fromhex(raw)))
    elif name == "truncate":
        sel, length = arg.split(":")
        for item in select(tree, sel):
            del item.payload[_int(length) :]
    elif name == "extend":
        sel, raw = arg.split(":")
        for item in select(tree, sel):
            item.payload += bytes.fromhex(raw)
    else:
        raise ValueError(f"unknown operation {name!r}")


def edit(data: bytes, ops: Sequence[str]) -> bytes:
    """Apply tree operations, then raw pokes, and return bytes with a valid footer."""
    tree_ops = [op for op in ops if not op.startswith("poke=")]
    pokes = [op for op in ops if op.startswith("poke=")]
    tree = opx.parse(data)
    for op in tree_ops:
        apply_op(tree, op)
    out = bytearray(opx.serialize(tree))
    for op in pokes:
        off, raw = op[len("poke=") :].split(":")
        b = bytes.fromhex(raw)
        out[_int(off) : _int(off) + len(b)] = b
    return opx.fix_footer(bytes(out))


def sweep(data: bytes, field: str, values: Iterable[int]) -> Iterable["tuple[int, bytes]"]:
    """Yield (value, file) for each value written to SEL:OFF:TYPE."""
    sel, off, kind = field.split(":")
    for value in values:
        yield value, edit(data, [f"set={sel}:{off}:{kind}={value}"])


def parse_range(text: str) -> range:
    parts = [_int(p) for p in text.split(":")]
    if len(parts) == 2:
        return range(parts[0], parts[1] + 1)
    return range(parts[0], parts[1] + 1, parts[2])


def main(argv: Sequence[str] = None) -> int:
    ap = argparse.ArgumentParser(prog="orgharness.mutate", description=__doc__,
                                 formatter_class=argparse.RawDescriptionHelpFormatter)
    sub = ap.add_subparsers(dest="cmd", required=True)
    p = sub.add_parser("dump")
    p.add_argument("file")
    p.add_argument("--bytes", type=int, default=32)
    p = sub.add_parser("check")
    p.add_argument("files", nargs="+")
    p = sub.add_parser("fix")
    p.add_argument("file")
    p.add_argument("-o", "--out", required=True)
    p = sub.add_parser("edit")
    p.add_argument("file")
    p.add_argument("-o", "--out", required=True)
    p.add_argument("ops", nargs="+")
    p = sub.add_parser("sweep")
    p.add_argument("file")
    p.add_argument("-d", "--dir", required=True)
    p.add_argument("field", help="SEL:OFF:TYPE")
    p.add_argument("range", help="START:STOP[:STEP], inclusive")
    args = ap.parse_args(argv)

    def read(path: str) -> bytes:
        with open(path, "rb") as f:
            return f.read()

    def write(path: str, data: bytes) -> None:
        with open(path, "wb") as f:
            f.write(data)

    if args.cmd == "dump":
        print(opx.dump(opx.parse(read(args.file)), args.bytes))
    elif args.cmd == "check":
        failed = 0
        for path in args.files:
            ok, msg = opx.footer_status(read(path))
            failed += not ok
            print(f"{'ok ' if ok else 'BAD'} {path}: {msg}")
        return 1 if failed else 0
    elif args.cmd == "fix":
        write(args.out, opx.fix_footer(read(args.file)))
    elif args.cmd == "edit":
        write(args.out, edit(read(args.file), args.ops))
    elif args.cmd == "sweep":
        os.makedirs(args.dir, exist_ok=True)
        stem = os.path.splitext(os.path.basename(args.file))[0]
        tag = args.field.replace(":", "_").replace("#", "-")
        count = 0
        for value, data in sweep(read(args.file), args.field, parse_range(args.range)):
            write(os.path.join(args.dir, f"{stem}.{tag}.{value}.opx"), data)
            count += 1
        print(f"wrote {count} files to {args.dir}")
    return 0


if __name__ == "__main__":
    sys.exit(main())
