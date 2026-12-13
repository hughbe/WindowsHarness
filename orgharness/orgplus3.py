"""Org Plus for Windows 3.0, Banner Blue's own program (Version 3.00, December 16, 1994), read from its disc.

Microsoft Organization Chart 2.0 was cut from it: their messages, dialogs and records are the same. It is a 16-bit
Windows program, which the emulator can't run, so it is read instead: its resources (dialog templates) and its sample
charts. docs/format/versions.md says what it settles.

The disc image isn't committed. Set ORGPLUS3_ISO to it (volume ORGPLUS3, checked by SHA-256). Its files are
compressed with PKWARE's DCL "implode", one file in each `.EX$` or `.HL$` and several in each `.LIB`:

    python -m orgharness.orgplus3 OUT_DIR     unpack every file on the disc into OUT_DIR
"""

from __future__ import annotations

import hashlib
import os
import struct
import sys
from typing import Dict, List, NamedTuple, Optional, Tuple

from .binary import CACHE_DIR

ISO = os.environ.get(
    "ORGPLUS3_ISO",
    os.path.expanduser("~/Library/Mobile Documents/com~apple~CloudDocs/Documents/OrgPlus/iso/image.iso"),
)
ISO_SHA256 = "756448a4f53d80b5b3e3eb8d3a30b5514ef8bba49b886be3f151070b82c923ec"


def available() -> bool:
    return os.path.exists(ISO)


# PKWARE DCL "implode", after Mark Adler's blast.c

def _table(rep: bytes) -> Tuple[List[int], List[int]]:
    lengths = [n & 15 for n in rep for _ in range((n >> 4) + 1)]
    count = [0] * 14
    for n in lengths:
        count[n] += 1
    offs = [0] * 15
    for n in range(1, 13):
        offs[n + 1] = offs[n] + count[n]
    symbols = [0] * len(lengths)
    for s, n in enumerate(lengths):
        if n:
            symbols[offs[n]] = s
            offs[n] += 1
    return count, symbols


_LIT = _table(bytes([11, 124, 8, 7, 28, 7, 188, 13, 76, 4, 10, 8, 12, 10, 12, 10, 8, 23, 8, 9, 7, 6, 7, 8, 7, 6, 55, 8, 23,
                     24, 12, 11, 7, 9, 11, 12, 6, 7, 22, 5, 7, 24, 6, 11, 9, 6, 7, 22, 7, 11, 38, 7, 9, 8, 25, 11, 8, 11,
                     9, 12, 8, 12, 5, 38, 5, 38, 5, 11, 7, 5, 6, 21, 6, 10, 53, 8, 7, 24, 10, 27, 44, 253, 253, 253, 252,
                     252, 252, 13, 12, 45, 12, 45, 12, 61, 12, 45, 44, 173]))
_LEN = _table(bytes([2, 35, 36, 53, 38, 23]))
_DIST = _table(bytes([2, 20, 53, 230, 247, 151, 248]))
_BASE = [3, 2, 4, 5, 6, 7, 8, 9, 10, 12, 16, 24, 40, 72, 136, 264]
_EXTRA = [0, 0, 0, 0, 0, 0, 0, 0, 1, 2, 3, 4, 5, 6, 7, 8]


def explode(data: bytes, pos: int = 0) -> bytes:
    """Decompress the DCL stream at pos."""
    state = [pos, 0, 0]  # position, bit buffer, bits in it

    def bits(n: int) -> int:
        while state[2] < n:
            state[1] |= data[state[0]] << state[2]
            state[0] += 1
            state[2] += 8
        value = state[1] & ((1 << n) - 1)
        state[1] >>= n
        state[2] -= n
        return value

    def decode(table) -> int:
        count, symbols = table
        code = first = index = 0
        for n in range(1, 14):
            code |= bits(1) ^ 1  # the codes are stored inverted
            if code < first + count[n]:
                return symbols[index + code - first]
            index += count[n]
            first = (first + count[n]) << 1
            code <<= 1
        raise ValueError("bad DCL code")

    coded, dictionary = bits(8), bits(8)
    if coded > 1 or not 4 <= dictionary <= 6:
        raise ValueError("not a DCL stream")
    out = bytearray()
    while True:
        if bits(1):
            symbol = decode(_LEN)
            length = _BASE[symbol] + bits(_EXTRA[symbol])
            if length == 519:
                return bytes(out)
            shift = 2 if length == 2 else dictionary
            distance = (decode(_DIST) << shift) + bits(shift) + 1
            if distance > len(out):
                raise ValueError("DCL distance too far back")
            for _ in range(length):
                out.append(out[-distance])
        else:
            out.append(decode(_LIT) if coded else bits(8))


# The disc

def _iso_files(image: bytes) -> Dict[str, bytes]:
    """The files in an ISO 9660 image's root directory."""
    root = image[16 * 2048 + 156:16 * 2048 + 190]
    extent, size = struct.unpack_from("<I", root, 2)[0], struct.unpack_from("<I", root, 10)[0]
    files, pos = {}, extent * 2048
    while pos < extent * 2048 + size:
        n = image[pos]
        if n == 0:  # records don't cross sectors
            pos = (pos // 2048 + 1) * 2048
            continue
        start, length, flags, name_length = struct.unpack_from("<I4xI11xB6xB", image, pos + 2)
        name = image[pos + 33:pos + 33 + name_length].decode("ascii").split(";")[0]
        if not flags & 2 and name:
            files[name] = image[start * 2048:start * 2048 + length]
        pos += n
    return files


def unpack_archive(name: str, data: bytes) -> Dict[str, bytes]:
    """The files in one of the disc's archives. After a 12-byte header (`65 5D 13 8C`, version, u16 file count, 2
    bytes) each file has a 0x12 byte, a u32 packed size, a u32 offset of the next file (0 after the last, which can come before the count says), a DOS time
    and date, 2 bytes, a counted name, a NUL, then its DCL stream."""
    if data[:4] != bytes.fromhex("655d138c"):
        return {name: data}
    count = struct.unpack_from("<H", data, 8)[0]
    files, pos = {}, 0x0D
    for _ in range(count):
        packed, following = struct.unpack_from("<II", data, pos + 1)
        n = data[pos + 0x0F]
        member = data[pos + 0x10:pos + 0x10 + n].decode("ascii")
        start = pos + 0x11 + n
        files[member] = explode(data, start)
        if not following:  # COMMDLL.LIB counts 2 files but holds 1
            break
        pos = following
    return files


def files() -> Dict[str, bytes]:
    """Every file on the disc, unpacked, cached in Harness/.cache/orgplus3."""
    cache = os.path.join(CACHE_DIR, "orgplus3")
    if not os.path.isdir(cache):
        if not available():
            raise RuntimeError(f"The Org Plus 3.0 disc isn't at {ISO}: set ORGPLUS3_ISO")
        with open(ISO, "rb") as f:
            image = f.read()
        digest = hashlib.sha256(image).hexdigest()
        if digest != ISO_SHA256:
            raise RuntimeError(f"{ISO} has SHA-256 {digest}, not {ISO_SHA256}")
        out = {}
        for name, data in _iso_files(image).items():
            out.update(unpack_archive(name, data))
        os.makedirs(cache + ".tmp", exist_ok=True)
        for name, data in out.items():
            with open(os.path.join(cache + ".tmp", name), "wb") as f:
                f.write(data)
        os.replace(cache + ".tmp", cache)
    result = {}
    for name in sorted(os.listdir(cache)):
        with open(os.path.join(cache, name), "rb") as f:
            result[name] = f.read()
    return result


# Resources of a 16-bit (NE) executable

class Control(NamedTuple):
    kind: str  # button, edit, static, listbox, scrollbar, combobox, or a class name
    id: int
    rect: Tuple[int, int, int, int]  # x, y, width, height in dialog units
    style: int
    text: str


class Dialog(NamedTuple):
    caption: str
    size: Tuple[int, int]
    controls: List[Control]


def resources(exe: bytes) -> List[Tuple[object, object, bytes]]:
    """(type, name, data) for every resource; ids are ints, names strings."""
    ne = struct.unpack_from("<I", exe, 0x3C)[0]
    table = ne + struct.unpack_from("<H", exe, ne + 0x24)[0]
    shift = struct.unpack_from("<H", exe, table)[0]

    def name(value: int):
        if value & 0x8000:
            return value & 0x7FFF
        return exe[table + value + 1:table + value + 1 + exe[table + value]].decode("latin-1")

    found, pos = [], table + 2
    while True:
        kind, count = struct.unpack_from("<HH", exe, pos)
        if kind == 0:
            return found
        pos += 8
        for _ in range(count):
            offset, length, _flags, ident = struct.unpack_from("<HHHH", exe, pos)
            pos += 12
            found.append((name(kind), name(ident), exe[offset << shift:(offset + length) << shift]))


_CLASSES = {0x80: "button", 0x81: "edit", 0x82: "static", 0x83: "listbox", 0x84: "scrollbar", 0x85: "combobox"}


def _string(data: bytes, pos: int) -> Tuple[str, int]:
    if data[pos] == 0xFF:
        return f"#{struct.unpack_from('<H', data, pos + 1)[0]}", pos + 3
    end = data.index(0, pos)
    return data[pos:end].decode("latin-1"), end + 1


def dialog(exe: bytes, name: str) -> Optional[Dialog]:
    """A dialog template (Windows 3.x layout) by its resource name."""
    for kind, ident, data in resources(exe):
        if kind == 5 and ident == name:
            break
    else:
        return None
    style, count = struct.unpack_from("<IB", data, 0)
    width, height = struct.unpack_from("<HH", data, 9)
    _menu, pos = _string(data, 13)
    _class, pos = _string(data, pos)
    caption, pos = _string(data, pos)
    if style & 0x40:  # DS_SETFONT
        _font, pos = _string(data, pos + 2)
    controls = []
    for _ in range(count):
        x, y, cx, cy, ident, control_style = struct.unpack_from("<5HI", data, pos)
        pos += 14
        if data[pos] & 0x80:
            kind, pos = _CLASSES.get(data[pos], hex(data[pos])), pos + 1
        else:
            kind, pos = _string(data, pos)
        text, pos = _string(data, pos)
        pos += 1 + data[pos]
        controls.append(Control(kind, ident, (x, y, cx, cy), control_style, text))
    return Dialog(caption, (width, height), controls)


def main(argv=None) -> int:
    argv = sys.argv[1:] if argv is None else argv
    if len(argv) != 1:
        print(__doc__)
        return 2
    os.makedirs(argv[0], exist_ok=True)
    for name, data in files().items():
        with open(os.path.join(argv[0], name), "wb") as f:
            f.write(data)
        print(f"{name:14} {len(data):8}")
    return 0


if __name__ == "__main__":
    sys.exit(main())
