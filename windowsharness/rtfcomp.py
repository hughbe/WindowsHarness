"""Compressed RTF, as PR_RTF_COMPRESSED holds it ([MS-OXRTFCP]): a 16-byte header (the size after the first
field, the raw size, the type, a CRC) and then either the RTF itself ("MELA") or LZFu tokens that copy from a
4096-byte dictionary which starts with a fixed run of RTF text."""

from __future__ import annotations

import struct

PREBUF = (b"{\\rtf1\\ansi\\mac\\deff0\\deftab720{\\fonttbl;}{\\f0\\fnil \\froman \\fswiss \\fmodern \\fscript "
          b"\\fdecor MS Sans SerifSymbolArialTimes New RomanCourier{\\colortbl\\red0\\green0\\blue0\r\n\\par "
          b"\\pard\\plain\\f0\\fs20\\b\\i\\u\\tab\\tx")
assert len(PREBUF) == 207
COMPRESSED, UNCOMPRESSED = 0x75465A4C, 0x414C454D  # "LZFu", "MELA"
DICT_SIZE, MAX_MATCH = 4096, 17


class RtfError(ValueError):
    """The bytes aren't compressed RTF."""


def _crc_table() -> list[int]:
    table = []
    for n in range(256):
        c = n
        for _ in range(8):
            c = (c >> 1) ^ 0xEDB88320 if c & 1 else c >> 1
        table.append(c)
    return table


_CRC = _crc_table()


def crc(data: bytes) -> int:
    """The header's CRC: CRC-32's table, but starting at 0 with no final inversion."""
    c = 0
    for b in data:
        c = _CRC[(c ^ b) & 0xFF] ^ (c >> 8)
    return c


def decompress(data: bytes) -> bytes:
    if len(data) < 16:
        raise RtfError("shorter than the header")
    comp_size, raw_size, kind, check = struct.unpack_from("<IIII", data)
    body = data[16:4 + comp_size]
    if kind == UNCOMPRESSED:
        return bytes(body[:raw_size])
    if kind != COMPRESSED:
        raise RtfError(f"unknown type {kind:#x}")
    if crc(body) != check:
        raise RtfError("CRC mismatch")
    window = bytearray(PREBUF) + bytearray(DICT_SIZE - len(PREBUF))
    write = len(PREBUF)
    out = bytearray()
    i = 0
    while i < len(body):
        control = body[i]
        i += 1
        for bit in range(8):
            if i >= len(body):
                break
            if control & (1 << bit):
                if i + 1 >= len(body):
                    raise RtfError("truncated reference")
                ref = body[i] << 8 | body[i + 1]
                i += 2
                offset, length = ref >> 4, (ref & 0xF) + 2
                if offset == write:  # the end
                    return bytes(out[:raw_size])
                for k in range(length):
                    b = window[(offset + k) % DICT_SIZE]
                    out.append(b)
                    window[write] = b
                    write = (write + 1) % DICT_SIZE
            else:
                b = body[i]
                i += 1
                out.append(b)
                window[write] = b
                write = (write + 1) % DICT_SIZE
    return bytes(out[:raw_size])


def _longest_match(window: bytearray, filled: int, write: int, data: bytes, pos: int) -> tuple[int, int]:
    """The longest run at `pos` found in the dictionary, copied as the decompressor copies (a run may read bytes it
    has just written). Returns (offset, length)."""
    best_offset, best_length = 0, 0
    limit = min(MAX_MATCH, len(data) - pos)
    run = bytes(data[pos:pos + limit])
    # Only runs longer than the best so far matter. Where a run neither wraps nor reaches the bytes being written, the
    # dictionary holds it as it is, and one search finds the next longer one; the few offsets left are tried in turn.
    plain = ((0, write - limit + 1, True), (max(0, write - limit + 1), write, False),
             (write + 1, DICT_SIZE - limit + 1, True), (max(write + 1, DICT_SIZE - limit + 1), DICT_SIZE, False))
    for begin, end, whole in plain:
        end = min(end, filled)
        offset = begin - 1
        while best_length < limit:
            if whole:
                offset = window.find(run[:best_length + 1], offset + 1, max(0, end + best_length))
                if offset == -1:
                    break
                length = best_length + 1
                while length < limit and window[offset + length] == run[length]:
                    length += 1
                best_offset, best_length = offset, length
            else:
                offset = window.find(run[0], offset + 1, max(0, end))
                if offset == -1:
                    break
                length = _run_length(window, write, data, pos, offset, limit)
                if length > best_length:
                    best_offset, best_length = offset, length
    return best_offset, best_length


def _run_length(window: bytearray, write: int, data: bytes, pos: int, offset: int, limit: int) -> int:
    """How much of the data at `pos` a copy from `offset` gives, up to `limit` bytes."""
    length = 0
    while length < limit:
        src = (offset + length) % DICT_SIZE
        # A byte this run has already written replaces what the window held there.
        ahead = (src - write) % DICT_SIZE
        b = data[pos + ahead] if ahead < length else window[src]
        if b != data[pos + length]:
            break
        length += 1
    return length


def compress(rtf: bytes) -> bytes:
    """LZFu, greedily taking the longest match (two bytes or more) at each step, as [MS-OXRTFCP] 2.2.1 does."""
    window = bytearray(PREBUF) + bytearray(DICT_SIZE - len(PREBUF))
    write, filled = len(PREBUF), len(PREBUF)
    out = bytearray()
    pos = 0
    done = False
    while not done:
        control_at = len(out)
        out.append(0)
        control = 0
        for bit in range(8):
            if pos >= len(rtf):
                control |= 1 << bit
                out += struct.pack(">H", write << 4)  # a reference to the write position ends the data
                done = True
                break
            offset, length = _longest_match(window, filled, write, rtf, pos)
            if length >= 2:
                control |= 1 << bit
                out += struct.pack(">H", offset << 4 | (length - 2))
            else:
                length = 1
                out.append(rtf[pos])
            for k in range(length):
                window[write] = rtf[pos + k]
                write = (write + 1) % DICT_SIZE
            filled = min(DICT_SIZE, filled + length)
            pos += length
        out[control_at] = control
    return struct.pack("<IIII", len(out) + 12, len(rtf), COMPRESSED, crc(bytes(out))) + bytes(out)


def store_uncompressed(rtf: bytes) -> bytes:
    """The "MELA" form, which STORE_UNCOMPRESSED_RTF asks for: the header then the RTF, with a CRC of 0."""
    return struct.pack("<IIII", len(rtf) + 12, len(rtf), UNCOMPRESSED, 0) + rtf
