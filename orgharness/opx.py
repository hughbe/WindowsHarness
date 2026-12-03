"""Read and rewrite the item tree of an OPX/OPS file, and keep its footer valid.

Only the container format is handled here (docs/format/container.md): the signature, the
id/length items and nested sections, the slack bytes and the footer. Record
payloads are left as raw bytes so that a mutation can touch any of them.
"""

from __future__ import annotations

import struct
from dataclasses import dataclass, field
from typing import Iterator, List, Optional

SIGNATURE = b"UOCF"
FOOTER_ID = 0x0FFF
FOOTER_SIZE = 14
ROOT_START = 0x4001
ROOT_END = 0x6001
EXTENDED_LENGTH = 0xFFFF


class OpxError(ValueError):
    pass


@dataclass
class Item:
    """A record or a section in the file.

    For a record, `payload` holds its bytes. For a section, `children` holds
    the items between its start and end markers.
    """

    id: int
    offset: int  # file offset of the id
    payload: bytearray = field(default_factory=bytearray)
    children: List["Item"] = field(default_factory=list)
    extended: bool = False  # length was written with the 0xFFFF escape
    end_offset: Optional[int] = None  # file offset of a section's end marker

    @property
    def is_section(self) -> bool:
        return 0x4000 <= self.id < 0x6000

    @property
    def header_size(self) -> int:
        if self.is_section:
            return 2
        return 8 if self.extended else 4

    @property
    def payload_offset(self) -> int:
        return self.offset + self.header_size

    def walk(self, depth: int = 0) -> Iterator["tuple[Item, int]"]:
        yield self, depth
        for child in self.children:
            yield from child.walk(depth + 1)


@dataclass
class OpxFile:
    root: Item
    slack: bytes  # bytes between the root's end marker and the footer
    footer: bytes  # the original 14 footer bytes

    def records(self) -> Iterator[Item]:
        for item, _ in self.root.walk():
            if not item.is_section and item is not self.root:
                yield item

    def find(self, record_id: int) -> List[Item]:
        return [item for item, _ in self.root.walk() if item.id == record_id and item is not self.root]


def checksum(data: bytes) -> "tuple[int, int]":
    """The footer checksums (docs/format/container.md): a 16-bit sum and a rotate-xor."""
    total = 0
    rotxor = 0
    for byte in data:
        total = (total + byte) & 0xFFFF
        rotxor ^= byte
        rotxor = ((rotxor << 1) | (rotxor >> 15)) & 0xFFFF
    return total, rotxor


def footer_for(body: bytes) -> bytes:
    total, rotxor = checksum(body)
    return struct.pack("<HHHHHI", FOOTER_ID, 10, 10, total, rotxor, len(body))


def footer_status(data: bytes) -> "tuple[bool, str]":
    """Check the footer the way the program does when it opens a file."""
    if len(data) < len(SIGNATURE) + FOOTER_SIZE:
        return False, "file too short"
    body, foot = data[:-FOOTER_SIZE], data[-FOOTER_SIZE:]
    rid, _, _, total, rotxor, _ = struct.unpack("<HHHHHI", foot)
    if rid != FOOTER_ID:
        return False, f"last record is 0x{rid:04X}, not the footer"
    want = checksum(body)
    if (total, rotxor) != want:
        return False, (
            f"checksums 0x{total:04X}/0x{rotxor:04X}, "
            f"expected 0x{want[0]:04X}/0x{want[1]:04X}"
        )
    return True, "ok"


def fix_footer(data: bytes) -> bytes:
    """Replace the last 14 bytes with a footer that matches the rest."""
    body = bytes(data[:-FOOTER_SIZE])
    return body + footer_for(body)


def parse(data: bytes) -> OpxFile:
    if data[:4].upper() != SIGNATURE:
        raise OpxError("missing UOCF signature")
    end = len(data) - FOOTER_SIZE
    pos = 4
    top = Item(id=0, offset=0)  # pseudo-root holding the header records and 0x4001
    stack = [top]
    root: Optional[Item] = None

    while pos < end:
        if pos + 2 > end:
            raise OpxError(f"truncated item at 0x{pos:X}")
        (rid,) = struct.unpack_from("<H", data, pos)
        if rid & 0x4000:
            if rid >= 0x6000:
                section = stack.pop()
                if len(stack) == 0 or section.id + 0x2000 != rid:
                    raise OpxError(f"unbalanced end marker 0x{rid:04X} at 0x{pos:X}")
                section.end_offset = pos
                pos += 2
                if rid == ROOT_END:
                    root = section
                    break
                continue
            section = Item(id=rid, offset=pos)
            stack[-1].children.append(section)
            stack.append(section)
            pos += 2
            continue

        if pos + 4 > end:
            raise OpxError(f"truncated record header at 0x{pos:X}")
        (length,) = struct.unpack_from("<H", data, pos + 2)
        extended = False
        header = 4
        if length == EXTENDED_LENGTH:
            (length,) = struct.unpack_from("<I", data, pos + 4)
            extended = True
            header = 8
        if pos + header + length > end:
            raise OpxError(f"record 0x{rid:04X} at 0x{pos:X} runs past the footer")
        item = Item(
            id=rid,
            offset=pos,
            payload=bytearray(data[pos + header : pos + header + length]),
            extended=extended,
        )
        stack[-1].children.append(item)
        pos += header + length

    if root is None:
        raise OpxError("root section 0x4001 is not closed")
    return OpxFile(root=top, slack=bytes(data[pos:end]), footer=bytes(data[end:]))


def _serialize_item(item: Item, out: bytearray) -> None:
    item.offset = len(out)
    if item.is_section:
        out += struct.pack("<H", item.id)
        for child in item.children:
            _serialize_item(child, out)
        item.end_offset = len(out)
        out += struct.pack("<H", item.id + 0x2000)
        return
    if item.extended or len(item.payload) >= EXTENDED_LENGTH:
        item.extended = True
        out += struct.pack("<HHI", item.id, EXTENDED_LENGTH, len(item.payload))
    else:
        out += struct.pack("<HH", item.id, len(item.payload))
    out += item.payload


def serialize(opx: OpxFile, keep_slack: bool = True) -> bytes:
    """Write the tree back out with a freshly computed footer.

    Offsets in the tree are updated to match the new bytes.
    """
    out = bytearray(SIGNATURE)
    for child in opx.root.children:
        _serialize_item(child, out)
    if keep_slack:
        out += opx.slack
    return bytes(out) + footer_for(bytes(out))


def dump(opx: OpxFile, max_bytes: int = 32) -> str:
    lines = []
    for item, depth in opx.root.walk():
        if item is opx.root:
            continue
        indent = "  " * (depth - 1)
        if item.is_section:
            lines.append(f"{item.offset:06X} {indent}[0x{item.id:04X}]")
        else:
            data = item.payload[:max_bytes].hex(" ")
            more = " …" if len(item.payload) > max_bytes else ""
            lines.append(
                f"{item.offset:06X} {indent}0x{item.id:04X} "
                f"len={len(item.payload)} @{item.payload_offset:06X}: {data}{more}"
            )
    if opx.slack:
        lines.append(f"slack: {len(opx.slack)} bytes")
    return "\n".join(lines)
