"""Outlook's own functions that load and save the autocomplete list (the "nickname cache"), called on their own, as the
outlookNNNN_rules.py modules do for rules. Outlook isn't started.

Outlook 2000 keeps the list in a file named after the profile, with the extension .NICK, and finds it itself, which
needs a MAPI session (NickList).

Outlook 2002 to 2007 keep it in a file with the extension .NK2. The object that holds the
list has the file's handle, and its load and save read and write the whole file (FileList).

Outlook 2010 and later keep it in a stream that they store in the mailbox and in a local copy. The object is one of
several whose fields a table lists, each with a function that reads or writes it, and it loads from and saves to an
IStream (StreamList).

Below both, one function reads a set of rows from an IStream and another writes one (`read_rows`, `write_rows`): 2010 and
later use the same two for the .NK2 files they import. (The import isn't here: its last step needs the session of a
started Outlook.)
"""
from __future__ import annotations

import importlib
import struct
from dataclasses import dataclass
from typing import List, Optional, Tuple

from .outlook2002_rules import _stream
from .winapi import HANDLERS

BUDGET = 200_000_000
FILE = "C:\\OUTLOOK.NK2"
GENERIC_READ_WRITE, OPEN_EXISTING, OPEN_ALWAYS = 0xC0000000, 3, 4
Row = List[Tuple[int, object]]  # (property tag, value)


@dataclass(frozen=True)
class Version:
    read_rows: int  # (IStream *, SRowSet **, the block to allocate in or null)
    write_rows: int  # (IStream *, SRowSet *)
    load: int  # FileList: thiscall (); StreamList: (object, IStream *)
    save: int  # FileList: (object, unused); StreamList: (object, IStream *)
    new: int = 0  # the constructor
    inner: int = 0  # where the object that loads and saves is in the constructed one
    rows: int = 0  # its SRowSet *
    time: int = 0  # the time the list was last changed
    lock: int = 0  # FileList: its critical section
    wide: bool = False  # a 64-bit version


VERSIONS = {
    "2000": Version(0x3A8CBF0A, 0x3A8CBEB9, 0x3A564B46, 0x3A5333F1, rows=0x20),
    "2002": Version(0x3474BEF6, 0x34753090, 0x34736F53, 0x3472E969, rows=0x20),
    "2003": Version(0x30254000, 0x30257E47, 0x3023A1D8, 0x3022D41F, rows=0x20, time=0x538),
    "2007": Version(0x308A5E32, 0x309A8BF4, 0x307DDD1B, 0x309CFA5B, rows=0x24, time=0x53C, lock=4),
    "2010": Version(0x30B8EC2C, 0x30B8F045, 0x309B71BD, 0x309B721F, 0x3013E741, rows=0x9C, time=0xA4),
    "2013": Version(0xF9926C, 0xF99222, 0, 0, 0x536BB4, rows=0x94, time=0x9C),
    "2016": Version(0x141114288, 0x141114744, 0x140F15FD8, 0x140F1502C, 0x14019D670, 0, 0xE8, 0xF4, wide=True),
    "2019": Version(0x1416B7D0C, 0x1416B8178, 0x1414412C0, 0x141440730, 0x1401DF6DC, 0x10, 0xE8, 0xF4, wide=True),
    "2021": Version(0x1416A713C, 0x1416A75EC, 0x14150D220, 0x14150CCD0, 0x140289F98, 0x10, 0xE8, 0xF4, wide=True),
    "2024": Version(0x14097A06C, 0x1409A94D4, 0x140B33400, 0x140BE1C90, 0x1404C9B10, 0x10, 0xE8, 0xF4, wide=True),
    "365": Version(0x140B5B00C, 0x140B59FF0, 0x140D61C80, 0x140E3BE70, 0x140D30B30, 0, 0xE8, 0xF4, wide=True),
}
# Outlook 2000 gives Office its table of registry values as it starts: an import of MSO9.DLL's, and what it's called with
REGISTER_VALUES, VALUES = 0x3A421F14, (0x3A4249B0, 0x3A426718, 0x273, 0x109)
SLOTS_2013 = (0x5F82E8, 10, 11)  # Outlook 2013's load and save, taken from the object's table of functions
OBJECT_SIZE = 0x800


class List_:
    """An empty autocomplete list as a version holds it."""

    def __init__(self, emu, version: str):
        self.emu, self.version, self.v = emu, version, VERSIONS[version]
        self.outer = emu.alloc(OBJECT_SIZE)
        emu.write(self.outer, bytes(OBJECT_SIZE))
        self.address = self.outer + self.v.inner

    def _at(self, address: int) -> int:
        if not self.v.wide:
            return address
        return importlib.import_module(".outlook2016_rules", __package__).at(self.emu, address)

    def _call(self, address: int, *args: int, this: Optional[int] = None) -> int:
        """Call a function of the version's; `this` goes in ECX, or first in a 64-bit version."""
        if self.v.wide and this is not None:
            args, this = (this,) + args, None
        more = {} if this is None else {"this": this}
        return self.emu.call(self._at(address), *args, budget=BUDGET, **more) & 0xFFFFFFFF

    def _pointer(self, address: int) -> int:
        return struct.unpack("<Q", self.emu.read(address, 8))[0] if self.v.wide else self.emu.u32(address)

    # ----- a set of rows on its own

    def read_rows(self, data: bytes) -> Tuple[int, int, int]:
        """Read a set of rows: the HRESULT, the bytes read and the SRowSet's address (0 when there is none)."""
        stream, out = _stream(self.emu, data), self.emu.alloc(8)
        self.emu.write(out, bytes(8))
        result = self._call(self.v.read_rows, stream.address, out, 0)
        read = stream.pos
        stream.Release(self.emu)
        return result, read, self._pointer(out)

    def write_rows(self, rows: int) -> Tuple[int, bytes]:
        stream = _stream(self.emu)
        result = self._call(self.v.write_rows, stream.address, rows)
        data = bytes(stream._get())
        stream.Release(self.emu)
        return result, data

    # ----- what the list holds

    def rows(self, address: Optional[int] = None) -> Optional[List[Row]]:
        """The rows as the version has them in memory, or None when it has no set of rows."""
        emu, wide = self.emu, self.v.wide
        address = self._pointer(self.address + self.v.rows) if address is None else address
        if not address:
            return None
        first, size, value_size = (8, 16, 24) if wide else (4, 12, 16)
        rows = []
        for i in range(emu.u32(address)):
            row = address + first + size * i
            count, values = emu.u32(row + 4), self._pointer(row + 8)
            rows.append([self._value(values + value_size * j) for j in range(count)])
        return rows

    def _value(self, at: int) -> Tuple[int, object]:
        emu, tag, union = self.emu, self.emu.u32(at), at + 8
        kind = tag & 0xFFFF
        size = 8 if self.v.wide else 4  # of a pointer
        if kind == 0x1E:
            return tag, _text(emu, self._pointer(union), 1)
        if kind == 0x1F:
            return tag, _text(emu, self._pointer(union), 2)
        if kind == 0x102:
            return tag, bytes(emu.read(self._pointer(union + size), emu.u32(union))) if emu.u32(union) else b""
        if kind == 0x48:
            return tag, bytes(emu.read(self._pointer(union), 16))
        if kind == 0x1102 or kind in (0x101E, 0x101F) and self.version not in ("2000", "2002", "2003"):
            values = self._pointer(union + size)
            if kind == 0x1102:
                pairs = [values + 2 * size * i for i in range(emu.u32(union))]
                return tag, [bytes(emu.read(self._pointer(p + size), emu.u32(p))) if emu.u32(p) else b"" for p in pairs]
            return tag, [_text(emu, self._pointer(values + size * i), 1 + (kind & 1)) for i in range(emu.u32(union))]
        return tag, bytes(emu.read(union, 8))

    @property
    def changed(self) -> bytes:
        """The time the list was last changed, as its 8 bytes."""
        return bytes(self.emu.read(self.address + self.v.time, 8)) if self.v.time else b""


class FileList(List_):
    """Outlook 2002 to 2007's: `load` and `save` use a file on the emulated disk."""

    def __init__(self, emu, version: str):
        super().__init__(emu, version)
        HANDLERS["InitializeCriticalSection"][0](emu, self.address + self.v.lock)
        self.handle = self.v.rows + 8

    def _open(self) -> None:
        name = self.emu.alloc_bytes(FILE.encode() + b"\0")
        handle = HANDLERS["CreateFileA"][0](self.emu, name, GENERIC_READ_WRITE, 1, 0, OPEN_ALWAYS, 0x80, 0)
        self.emu.put_u32(self.address + self.handle, handle)

    def _close(self) -> None:
        HANDLERS["CloseHandle"][0](self.emu, self.emu.u32(self.address + self.handle))

    def load(self, data: bytes) -> int:
        self.emu.files[FILE] = bytearray(data)
        self._open()
        result = self._call(self.v.load, this=self.address)
        self._close()
        return result

    def save(self, over: bytes = b"") -> Tuple[int, bytes]:
        """Save to a file that already holds `over`: the HRESULT, and what the file holds then."""
        self.emu.files[FILE] = bytearray(over)
        self._open()
        result = self._call(self.v.save, self.address, 0)
        self._close()
        return result, bytes(self.emu.files[FILE])


class NickList(FileList):
    """Outlook 2000's: `load` and `save` use the profile's .NICK file on the emulated disk. `emu` and `session` are
    outlook2000_rules.session()'s."""

    PATH = "C:\\WINDOWS\\APPLICATION DATA\\MICROSOFT\\OUTLOOK\\OUTLOOK.NICK"  # of the profile "Outlook"

    def __init__(self, emu, version: str = "2000", session: int = 0):
        super().__init__(emu, version)
        self.session = session
        emu.put_u32(self.address + self.handle, 0xFFFFFFFF)
        emu.call(emu.u32(REGISTER_VALUES), *VALUES, budget=BUDGET)

    @property
    def flags(self) -> int:
        """1: loaded, 2: the file isn't to be written."""
        return self.emu.u32(self.address + self.v.rows + 4)

    def load(self, data: Optional[bytes]) -> int:
        """Load a file that holds `data`, or no file for None. The function returns 0 whatever happens (see `flags`)."""
        self.emu.files.pop(self.PATH, None)
        if data is not None:
            self.emu.files[self.PATH] = bytearray(data)
        return self._call(self.v.load, self.address, self.session)

    def save(self) -> Tuple[int, Optional[bytes]]:
        """Save to the file that `load` left open: the HRESULT, and what the file holds then."""
        result = self._call(self.v.save, self.address, self.session)
        data = self.emu.files.get(self.PATH)
        return result, None if data is None else bytes(data)


class StreamList(List_):
    """Outlook 2010 and later's: `load` and `save` use an IStream."""

    def __init__(self, emu, version: str):
        super().__init__(emu, version)
        self._call(self.v.new, 0, this=self.outer) if self.v.inner else self._call(self.v.new, this=self.outer)
        self.functions = self.v.load, self.v.save
        if version == "2013":
            table, load, save = SLOTS_2013
            self.functions = emu.u32(table + 4 * load), emu.u32(table + 4 * save)

    def load(self, data: bytes) -> int:
        stream = _stream(self.emu, data)
        result = self._call(self.functions[0], stream.address, this=self.address)
        self.read = stream.pos
        stream.Release(self.emu)
        return result

    def save(self) -> Tuple[int, bytes]:
        stream = _stream(self.emu)
        result = self._call(self.functions[1], stream.address, this=self.address)
        data = bytes(stream._get())
        stream.Release(self.emu)
        return result, data


def _text(emu, at: int, width: int) -> bytes:
    data = bytearray()
    while at:
        character = bytes(emu.read(at + len(data), width))
        if not any(character):
            break
        data += character
    return bytes(data)


def emulator(version: str):
    """The version's own Outlook file, ready for its functions to be called (see its outlookNNNN_rules.py)."""
    return importlib.import_module(f".outlook{version}_rules", __package__).emulator()


def new(emu, version: str) -> List_:
    """An empty list. Outlook 2000's needs a session too: see NickList."""
    return (FileList if version in ("2002", "2003", "2007") else StreamList)(emu, version)
