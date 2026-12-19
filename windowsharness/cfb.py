"""Compound files ([MS-CFB]), the format of OLE structured storage: reading one into a tree of storages and
streams, and writing a tree back out. Pure Python, with no emulator state, so anything can use it.

Written files are version 3 (512-byte sectors). Streams under 4096 bytes go in the mini stream, as the format
requires. Every directory entry is written black, with siblings in a balanced tree. [MS-CFB] 2.6.4 allows this: "The
simplest implementation of the preceding invariants would be to mark every node as black"."""

from __future__ import annotations

import struct
from dataclasses import dataclass, field
from typing import Dict, List, Optional

SIGNATURE = bytes.fromhex("d0cf11e0a1b11ae1")
FREESECT, ENDOFCHAIN, FATSECT, DIFSECT = 0xFFFFFFFF, 0xFFFFFFFE, 0xFFFFFFFD, 0xFFFFFFFC
NOSTREAM = 0xFFFFFFFF
STGTY_STORAGE, STGTY_STREAM, STGTY_ROOT = 1, 2, 5
MINI_CUTOFF = 4096


class CorruptFile(ValueError):
    pass


@dataclass
class Entry:
    name: str
    kind: int  # STGTY_STORAGE, STGTY_STREAM or STGTY_ROOT
    clsid: bytes = bytes(16)
    state_bits: int = 0
    created: int = 0  # FILETIME
    modified: int = 0
    data: bytearray = field(default_factory=bytearray)
    children: Dict[str, "Entry"] = field(default_factory=dict)  # by upper-case name

    def child(self, name: str) -> Optional["Entry"]:
        return self.children.get(name.upper())

    def add(self, entry: "Entry") -> "Entry":
        self.children[entry.name.upper()] = entry
        return entry

    def copy(self) -> "Entry":
        out = Entry(self.name, self.kind, self.clsid, self.state_bits, self.created, self.modified,
                    bytearray(self.data))
        for key, c in self.children.items():
            out.children[key] = c.copy()
        return out


def new_root() -> Entry:
    return Entry("Root Entry", STGTY_ROOT)


def sort_key(name: str):
    """[MS-CFB]'s order for siblings: shorter names first, then by upper-case code unit."""
    return (len(name), name.upper())


# ----- reading --------------------------------------------------------------------------------------------------------


def is_compound_file(data: bytes) -> bool:
    return len(data) >= 512 and data[:8] == SIGNATURE


def read(data: bytes) -> Entry:
    if not is_compound_file(data):
        raise CorruptFile("not a compound file")
    (minor, major, order, sshift, mshift) = struct.unpack_from("<HHHHH", data, 0x18)
    if order != 0xFFFE or major not in (3, 4):
        raise CorruptFile("bad header")
    ssize, msize = 1 << sshift, 1 << mshift
    (n_dir, n_fat, dir_start, _sig, cutoff, minifat_start, n_minifat, difat_start, n_difat) = \
        struct.unpack_from("<IIIIIIIII", data, 0x28)
    difat = list(struct.unpack_from("<109I", data, 0x4C))
    sector = difat_start
    for _ in range(n_difat):
        if sector >= ENDOFCHAIN:
            break
        words = struct.unpack_from(f"<{ssize // 4}I", _sector(data, sector, ssize))
        difat.extend(words[:-1])
        sector = words[-1]
    fat: List[int] = []
    for s in difat[:n_fat]:
        if s >= DIFSECT:
            continue
        fat.extend(struct.unpack(f"<{ssize // 4}I", _sector(data, s, ssize)))

    def chain(start: int) -> bytes:
        out, seen = bytearray(), set()
        while start < DIFSECT:
            if start in seen or start >= len(fat):
                raise CorruptFile("bad sector chain")
            seen.add(start)
            out += _sector(data, start, ssize)
            start = fat[start]
        return bytes(out)

    directory = chain(dir_start)
    entries = []
    for off in range(0, len(directory) - 127, 128):
        raw = directory[off:off + 128]
        name_len = struct.unpack_from("<H", raw, 64)[0]
        kind = raw[66]
        left, right, child = struct.unpack_from("<III", raw, 68)
        clsid = raw[80:96]
        bits, created, modified, start, size = struct.unpack_from("<IQQIQ", raw, 96)
        if major == 3:
            size &= 0xFFFFFFFF
        name = raw[:max(0, name_len - 2)].decode("utf-16-le", "replace")
        entries.append((name, kind, left, right, child, clsid, bits, created, modified, start, size))
    if not entries or entries[0][1] != STGTY_ROOT:
        raise CorruptFile("no root entry")
    root_info = entries[0]
    mini_stream = chain(root_info[9]) if root_info[9] < DIFSECT else b""
    minifat = list(struct.unpack(f"<{(n_minifat * ssize) // 4}I", chain(minifat_start)[:n_minifat * ssize])) \
        if n_minifat and minifat_start < DIFSECT else []

    def mini_chain(start: int, size: int) -> bytes:
        out, seen = bytearray(), set()
        while start < DIFSECT and len(out) < size:
            if start in seen or start >= len(minifat):
                raise CorruptFile("bad mini chain")
            seen.add(start)
            out += mini_stream[start * msize:(start + 1) * msize]
            start = minifat[start]
        return bytes(out[:size])

    def build(index: int) -> Entry:
        name, kind, _l, _r, child, clsid, bits, created, modified, start, size = entries[index]
        entry = Entry(name, kind, clsid, bits, created, modified)
        if kind == STGTY_STREAM:
            entry.data = bytearray(mini_chain(start, size) if size < cutoff else chain(start)[:size])
        else:
            for i in _siblings(entries, child):
                entry.add(build(i))
        return entry

    return build(0)


def _sector(data: bytes, n: int, size: int) -> bytes:
    off = (n + 1) * size
    chunk = data[off:off + size]
    return chunk + bytes(size - len(chunk))


def _siblings(entries, top: int) -> List[int]:
    out, stack, seen = [], [top], set()
    while stack:
        i = stack.pop()
        if i == NOSTREAM or i >= len(entries) or i in seen:
            continue
        seen.add(i)
        out.append(i)
        stack.extend((entries[i][2], entries[i][3]))
    return out


# ----- writing --------------------------------------------------------------------------------------------------------


def write(root: Entry) -> bytes:
    ssize, msize = 512, 64
    order: List[Entry] = [root]
    links: Dict[int, List[int]] = {}

    def number(entry: Entry) -> None:
        kids = sorted(entry.children.values(), key=lambda e: sort_key(e.name))
        start = len(order)
        order.extend(kids)
        links[id(entry)] = list(range(start, start + len(kids)))
        for kid in kids:
            number(kid)

    number(root)
    left = [NOSTREAM] * len(order)
    right = [NOSTREAM] * len(order)
    child = [NOSTREAM] * len(order)

    def tree(indices: List[int]) -> int:
        if not indices:
            return NOSTREAM
        mid = len(indices) // 2
        left[indices[mid]] = tree(indices[:mid])
        right[indices[mid]] = tree(indices[mid + 1:])
        return indices[mid]

    for i, entry in enumerate(order):
        if entry.kind != STGTY_STREAM:
            child[i] = tree(links[id(entry)])

    # The mini stream holds the small streams; it is itself a regular stream, the root entry's.
    mini = bytearray()
    minifat: List[int] = []
    starts = [ENDOFCHAIN] * len(order)
    big: List[int] = []
    for i, entry in enumerate(order):
        if entry.kind != STGTY_STREAM or not entry.data:
            continue
        if len(entry.data) < MINI_CUTOFF:
            n = (len(entry.data) + msize - 1) // msize
            first = len(minifat)
            minifat.extend(range(first + 1, first + n))
            minifat.append(ENDOFCHAIN)
            mini += entry.data + bytes(n * msize - len(entry.data))
            starts[i] = first
        else:
            big.append(i)

    sectors: List[bytes] = []
    fat: List[int] = []

    def put_chain(blob: bytes) -> int:
        if not blob:
            return ENDOFCHAIN
        n = (len(blob) + ssize - 1) // ssize
        first = len(sectors)
        for k in range(n):
            sectors.append(blob[k * ssize:(k + 1) * ssize].ljust(ssize, b"\0"))
            fat.append(first + k + 1 if k < n - 1 else ENDOFCHAIN)
        return first

    root_start = put_chain(bytes(mini))
    for i in big:
        starts[i] = put_chain(bytes(order[i].data))
    minifat_blob = struct.pack(f"<{len(minifat)}I", *minifat) if minifat else b""
    if minifat_blob:
        minifat_blob += struct.pack("<I", FREESECT) * ((-len(minifat_blob) // 4) % (ssize // 4))
    minifat_start = put_chain(minifat_blob)
    n_minifat = len(minifat_blob) // ssize

    directory = bytearray()
    for i, entry in enumerate(order):
        raw = bytearray(128)
        name = entry.name.encode("utf-16-le")[:62]
        raw[:len(name)] = name
        struct.pack_into("<H", raw, 64, len(name) + 2)
        raw[66] = entry.kind
        raw[67] = 1  # black
        struct.pack_into("<III", raw, 68, left[i], right[i], child[i])
        raw[80:96] = entry.clsid[:16].ljust(16, b"\0")
        if entry.kind == STGTY_ROOT:
            start, size = root_start, len(mini)
        elif entry.kind == STGTY_STREAM:
            start, size = starts[i], len(entry.data)
        else:
            start, size = 0, 0
        created = entry.created if entry.kind == STGTY_STORAGE else 0
        modified = entry.modified if entry.kind in (STGTY_STORAGE, STGTY_ROOT) else 0
        struct.pack_into("<IQQIQ", raw, 96, entry.state_bits, created, modified, start, size)
        directory += raw
    while len(directory) % ssize:
        empty = bytearray(128)
        struct.pack_into("<III", empty, 68, NOSTREAM, NOSTREAM, NOSTREAM)
        directory += empty
    dir_start = put_chain(bytes(directory))

    # FAT sectors (and DIFAT sectors past the header's 109) describe themselves too, so size them by fixpoint.
    n_fat = n_difat = 0
    while True:
        total = len(sectors) + n_fat + n_difat
        need_fat = (total + ssize // 4 - 1) // (ssize // 4)
        need_difat = 0 if need_fat <= 109 else (need_fat - 109 + (ssize // 4 - 1) - 1) // (ssize // 4 - 1)
        if (need_fat, need_difat) == (n_fat, n_difat):
            break
        n_fat, n_difat = need_fat, need_difat
    fat_first = len(sectors)
    fat.extend([FATSECT] * n_fat)
    difat_first = len(sectors) + n_fat
    fat.extend([DIFSECT] * n_difat)
    fat.extend([FREESECT] * (n_fat * (ssize // 4) - len(fat)))
    for k in range(n_fat):
        sectors.append(struct.pack(f"<{ssize // 4}I", *fat[k * (ssize // 4):(k + 1) * (ssize // 4)]))
    fat_sectors = list(range(fat_first, fat_first + n_fat))
    rest = fat_sectors[109:]
    for k in range(n_difat):
        words = rest[k * (ssize // 4 - 1):(k + 1) * (ssize // 4 - 1)]
        words += [FREESECT] * (ssize // 4 - 1 - len(words))
        words.append(difat_first + k + 1 if k < n_difat - 1 else ENDOFCHAIN)
        sectors.append(struct.pack(f"<{ssize // 4}I", *words))

    header = bytearray(512)
    header[:8] = SIGNATURE
    struct.pack_into("<HHHHH", header, 0x18, 0x3E, 3, 0xFFFE, 9, 6)
    struct.pack_into("<IIIIIIIII", header, 0x28, 0, n_fat, dir_start, 0, MINI_CUTOFF,
                     minifat_start if n_minifat else ENDOFCHAIN, n_minifat,
                     difat_first if n_difat else ENDOFCHAIN, n_difat)
    head = fat_sectors[:109] + [FREESECT] * (109 - min(109, n_fat))
    struct.pack_into("<109I", header, 0x4C, *head)
    return bytes(header) + b"".join(sectors)
