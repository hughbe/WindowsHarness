"""Build and read `.ORG` charts, the older Org Plus format the program imports (docs/format/org.md).

A `.ORG` file is a list of NUL-terminated strings: "ORG", the version, the header items 3 to 0xBF, any
further strings up to an empty one, then the records, 39 strings each. Items are numbered as the program
counts them, from 1 for "ORG"; record fields from 1. Text is in the OEM code page (437).
"""
from typing import Dict, List, Mapping, Optional, Sequence, Tuple

FIRST_ITEM = 3
LAST_ITEM = 0xBF
RECORD_FIELDS = 39
TEXT_LINES = 12  # fields 22 to 33
AMOUNTS = 6  # fields 34 to 39
VERSIONS = ("300", "400", "499")


def item_numbers(version: str) -> List[int]:
    """The header items a file of this version holds, in order. Version 300 has no items 0x6A-0x7A or 0xAE-0xBF."""
    if version == "300":
        return [n for n in range(FIRST_ITEM, 0xAE) if not 0x6A <= n <= 0x7A]
    return list(range(FIRST_ITEM, LAST_ITEM + 1))


def _encode(value) -> bytes:
    text = value if isinstance(value, str) else str(value)
    return text.encode("cp437") + b"\0"


def record(fields: Optional[Mapping[int, object]] = None, lines: Sequence[str] = (),
           amounts: Sequence[str] = ()) -> List[str]:
    """A record's 39 fields: `fields` by number (1 the box's id, 2 its manager's), then the text lines (fields
    22-33) and the amounts (fields 34-39)."""
    if len(lines) > TEXT_LINES or len(amounts) > AMOUNTS:
        raise ValueError("a record holds 12 text lines and 6 amounts")
    out = [""] * RECORD_FIELDS
    for number, value in (fields or {}).items():
        out[number - 1] = str(value)
    out[21:21 + len(lines)] = list(lines)
    out[33:33 + len(amounts)] = list(amounts)
    return out


def build(items: Optional[Mapping[int, object]] = None, records: Sequence[Sequence[str]] = (),
          version: str = "400", extra: Sequence[str] = ()) -> bytes:
    """A `.ORG` file: the header items by number (missing ones empty), `extra` strings after the last item,
    and the records (each a sequence of up to 39 fields)."""
    items = dict(items or {})
    numbers = item_numbers(version)
    unknown = set(items) - set(numbers)
    if unknown:
        raise ValueError(f"version {version} has no items {sorted(hex(n) for n in unknown)}")
    if any(s == "" for s in extra):
        raise ValueError("an empty string ends the header")
    out = bytearray(b"ORG\0" + _encode(version))
    for n in numbers:
        out += _encode(items.get(n, ""))
    for s in extra:
        out += _encode(s)
    out += b"\0"
    for rec in records:
        if len(rec) > RECORD_FIELDS:
            raise ValueError("a record has 39 fields")
        for f in list(rec) + [""] * (RECORD_FIELDS - len(rec)):
            out += _encode(f)
    return bytes(out)


def parse(data: bytes) -> Tuple[str, Dict[int, str], List[List[str]]]:
    """(version, items by number, records) as the program reads them: a record starts at every 39th string
    after the header that is not at the end of the file, and a short last record reads as empty fields."""
    strings = data.split(b"\0")
    if data.endswith(b"\0"):
        strings.pop()
    texts = [s.decode("cp437") for s in strings]
    if len(texts) < 2 or texts[0] != "ORG":
        raise ValueError("not a .ORG file")
    version = texts[1]
    pos = 2
    items: Dict[int, str] = {}
    for n in item_numbers(version):
        if pos >= len(texts):
            break
        items[n] = texts[pos]
        pos += 1
    while pos < len(texts) and texts[pos] != "":
        pos += 1
    pos += 1  # the empty string
    records = []
    while pos < len(texts):
        rec = texts[pos:pos + RECORD_FIELDS]
        records.append(rec + [""] * (RECORD_FIELDS - len(rec)))
        pos += RECORD_FIELDS
    return version, items, records
