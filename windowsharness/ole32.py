"""OLE32's memory streams and structured storage.

CreateStreamOnHGlobal and CreateILockBytesOnHGlobal keep their bytes in a moveable global block, as Windows
does, so a program that takes the block with GetHGlobalFrom… and locks it sees what was written. Storages are
compound files (cfb.py) kept as a tree of entries. A root storage reads its file or ILockBytes when opened and
writes the whole tree back when it is committed. In direct mode (STGM_DIRECT, "each change to a storage or stream
element is written as it occurs", Microsoft's STGM Constants documentation) that is after every change: a
stream's Write or SetSize, a stream or storage released, an element created, destroyed or renamed. In transacted
mode it is only on the root's Commit, and Revert rereads the backing. The file is a compound file as [MS-CFB]
defines it, holding the same tree; where its sectors lie is cfb.py's choice, which MS-CFB leaves to the writer."""

from __future__ import annotations

import struct
from typing import Dict, List, Optional

from . import cfb, filesystem
from .mapi import INTERFACE_IIDS, INTERFACES, S_OK, MapiObject, _IUNKNOWN, _wstr, call_method, objects
from .winapi import HANDLERS, _moveable, api

S_FALSE = 1
E_INVALIDARG = 0x80070057
E_FAIL, E_NOTIMPL = 0x80004005, 0x80004001
E_UNEXPECTED = 0x8000FFFF
E_OUTOFMEMORY = 0x8007000E
STG_E_INVALIDFUNCTION = 0x80030001
STG_E_FILENOTFOUND = 0x80030002
STG_E_PATHNOTFOUND = 0x80030003
STG_E_ACCESSDENIED = 0x80030005
STG_E_INVALIDPOINTER = 0x80030009
STG_E_NOMOREFILES = 0x80030012
STG_E_FILEALREADYEXISTS = 0x80030050
STG_E_INVALIDHEADER = 0x800300FB
STG_E_INVALIDNAME = 0x800300FC
STG_E_INVALIDFLAG = 0x800300FF
STG_E_REVERTED = 0x80030102
STG_E_DOCFILECORRUPT = 0x80030109
STG_E_READFAULT = 0x8003001E

STGM_WRITE, STGM_READWRITE = 0x1, 0x2
STGM_CREATE, STGM_CONVERT = 0x1000, 0x20000
STGM_TRANSACTED, STGM_DELETEONRELEASE = 0x10000, 0x4000000
STGC_DEFAULT = 0
STATFLAG_NONAME = 1
GMEM_MOVEABLE, GMEM_NODISCARD = 0x2, 0x20

INTERFACES.setdefault("IStream", _IUNKNOWN + [
    ("Read", 4), ("Write", 4), ("Seek", 5), ("SetSize", 3), ("CopyTo", 6), ("Commit", 2), ("Revert", 1),
    ("LockRegion", 6), ("UnlockRegion", 6), ("Stat", 3), ("Clone", 2),
])
INTERFACES.setdefault("ILockBytes", _IUNKNOWN + [
    ("ReadAt", 6), ("WriteAt", 6), ("Flush", 1), ("SetSize", 3), ("LockRegion", 6), ("UnlockRegion", 6),
    ("Stat", 3),
])
INTERFACES.setdefault("IStorage", _IUNKNOWN + [
    ("CreateStream", 6), ("OpenStream", 6), ("CreateStorage", 6), ("OpenStorage", 7), ("CopyTo", 5),
    ("MoveElementTo", 5), ("Commit", 2), ("Revert", 1), ("EnumElements", 5), ("DestroyElement", 2),
    ("RenameElement", 3), ("SetElementTimes", 5), ("SetClass", 2), ("SetStateBits", 3), ("Stat", 3),
])
INTERFACES.setdefault("IEnumSTATSTG", _IUNKNOWN + [("Next", 4), ("Skip", 2), ("Reset", 1), ("Clone", 2)])


def _wide(emu, p) -> str:
    out = bytearray()
    while p:
        ch = emu.read(p + len(out), 2)
        if ch == b"\0\0":
            break
        out += ch
    return out.decode("utf-16-le")


def _alloc_wide(emu, text: str) -> int:
    """A string the caller frees with CoTaskMemFree, as STATSTG's name is."""
    return emu.alloc_bytes(text.encode("utf-16-le") + b"\0\0")


def _now(emu) -> int:
    from .mapistore import filetime_now

    return filetime_now(emu)


# Structures, as emu.unpack reads them. STATSTG: the name, type and size, the times modified, created and read, the mode,
# the kinds of lock, the class, the state bits and a reserved field. FORMATETC: the format, target device, aspect, index
# and media. STGMEDIUM: the medium, its handle or interface, and who releases it.
STATSTG, FORMATETC, STGMEDIUM = "PIQQQQII16sII", "HPIiI", "IPP"


def write_statstg(emu, p, name: Optional[str], kind: int, size: int, mode: int = 0, clsid: bytes = bytes(16),
                  bits: int = 0, created: int = 0, modified: int = 0, accessed: int = 0) -> None:
    emu.put(STATSTG, p, _alloc_wide(emu, name) if name is not None else 0, kind, size, modified, created, accessed, mode,
            0, clsid[:16].ljust(16, b"\0"), bits, 0)


def _put_seek(emu, p_new, pos):
    if p_new:
        emu.write(p_new, struct.pack("<Q", pos))


# ----- streams over bytes -----------------------------------------------------------------------------------------


class ByteStream(MapiObject):
    """IStream over bytes that subclasses keep: _get() gives them, _set(data) replaces them."""

    interface = "IStream"

    def __init__(self, emu, writable: bool = True):
        super().__init__(emu)
        self.pos, self.writable = 0, writable

    def _get(self) -> bytearray:
        raise NotImplementedError

    def _set(self, data: bytearray) -> None:
        raise NotImplementedError

    def _changed(self) -> None:
        pass

    def Read(self, emu, p_buf, count, p_read):
        """S_OK however much was read, the end of the stream included, as ole32's HGlobal and storage streams do
        (the count read says how much)."""
        data = self._get()
        chunk = bytes(data[self.pos:self.pos + count])
        if chunk:
            emu.write(p_buf, chunk)
        self.pos += len(chunk)
        if p_read:
            emu.put_u32(p_read, len(chunk))
        return S_OK

    def Write(self, emu, p_buf, count, p_written):
        if not self.writable:
            return STG_E_ACCESSDENIED
        data = self._get()
        chunk = emu.read(p_buf, count) if count else b""
        end = self.pos + len(chunk)
        if end > len(data):
            data = data + bytes(end - len(data))
        data[self.pos:end] = chunk
        self._set(data)
        self.pos = end
        self._changed()
        if p_written:
            emu.put_u32(p_written, len(chunk))
        return S_OK

    def Seek(self, emu, low, high, origin, p_new):
        move = low | (high << 32)
        move = move - (1 << 64) if move & (1 << 63) else move
        base = {0: 0, 1: self.pos, 2: len(self._get())}.get(origin)
        if base is None:
            return STG_E_INVALIDFUNCTION
        if base + move < 0:
            return STG_E_INVALIDFUNCTION
        self.pos = base + move
        _put_seek(emu, p_new, self.pos)
        return S_OK

    def SetSize(self, emu, low, high):
        if not self.writable:
            return STG_E_ACCESSDENIED
        size = low | (high << 32)
        data = self._get()
        data = data[:size] if size < len(data) else data + bytes(size - len(data))
        self._set(data)
        self._changed()
        return S_OK

    def CopyTo(self, emu, p_dest, low, high, p_read, p_written):
        count = low | (high << 32)
        chunk = bytes(self._get()[self.pos:self.pos + count])
        self.pos += len(chunk)
        block = emu.alloc_bytes(chunk) if chunk else emu.alloc(1)
        written = emu.alloc(4)
        call_method(emu, p_dest, "IStream", "Write", block, len(chunk), written)
        if p_read:
            emu.write(p_read, struct.pack("<Q", len(chunk)))
        if p_written:
            emu.write(p_written, struct.pack("<Q", emu.u32(written)))
        return S_OK

    def Commit(self, emu, flags):
        return S_OK

    def Revert(self, emu):
        return S_OK

    def LockRegion(self, emu, *args):
        return STG_E_INVALIDFUNCTION

    def UnlockRegion(self, emu, *args):
        return STG_E_INVALIDFUNCTION

    def Stat(self, emu, p_stat, flags):
        write_statstg(emu, p_stat, None, cfb.STGTY_STREAM, len(self._get()), STGM_READWRITE if self.writable else 0)
        return S_OK


class HGlobalStream(ByteStream):
    """CreateStreamOnHGlobal's stream. Its size is its own; the block is at least that big."""

    def __init__(self, emu, hglobal: int, delete_on_release: bool):
        super().__init__(emu)
        self.hglobal, self.delete_on_release = hglobal, delete_on_release
        self.size = HANDLERS["GlobalSize"][0](emu, hglobal)
        self.shared = [1]  # clones share the block, and it is freed when the last of them goes

    def _memory(self) -> int:
        """Where the block is. The stream locks it only while it reads or writes, so its lock count stays as it was."""
        block = _moveable(self.emu, self.hglobal)
        return self.hglobal if block is None else block[0]

    def _resize(self, size: int) -> bool:
        """Have the block hold `size` bytes, if it holds fewer."""
        block = _moveable(self.emu, self.hglobal)
        if size > (HANDLERS["GlobalSize"][0](self.emu, self.hglobal) if block is None else block[1]):
            return bool(HANDLERS["GlobalReAlloc"][0](self.emu, self.hglobal, size, GMEM_MOVEABLE))
        return True

    def _get(self) -> bytearray:
        return bytearray(self.emu.read(self._memory(), self.size)) if self.size else bytearray()

    def _set(self, data: bytearray) -> None:
        self._resize(len(data))
        if data:
            self.emu.write(self._memory(), bytes(data))
        self.size = len(data)

    # Read and Write move only the bytes asked for: a program that writes a long stream a few bytes at a time would
    # otherwise have all of it copied at each write.

    def Read(self, emu, p_buf, count, p_read):
        count = max(0, min(count, self.size - self.pos))
        if count:
            emu.write(p_buf, emu.read(self._memory() + self.pos, count))
        self.pos += count
        if p_read:
            emu.put_u32(p_read, count)
        return S_OK

    def Write(self, emu, p_buf, count, p_written):
        if not self.writable:
            return STG_E_ACCESSDENIED
        chunk = emu.read(p_buf, count) if count else b""
        end = self.pos + count
        size = max(end, self.size)
        if not self._resize(size):
            return E_OUTOFMEMORY
        if size:
            memory = self._memory()
            if self.pos > self.size:
                emu.write(memory + self.size, bytes(self.pos - self.size))
            if count:
                emu.write(memory + self.pos, chunk)
        self.pos, self.size = end, size
        if p_written:
            emu.put_u32(p_written, count)
        return S_OK

    def Clone(self, emu, p_out):
        other = HGlobalStream.__new__(HGlobalStream)
        ByteStream.__init__(other, emu)
        other.hglobal, other.delete_on_release, other.size, other.shared = \
            self.hglobal, self.delete_on_release, self.size, self.shared
        other.pos = self.pos
        self.shared[0] += 1
        emu.put_ptr(p_out, other.address)
        return S_OK

    def Release(self, emu):
        self.refs -= 1
        if self.refs == 0:
            self.shared[0] -= 1
            if self.shared[0] == 0 and self.delete_on_release:
                HANDLERS["GlobalFree"][0](emu, self.hglobal)
        return max(self.refs, 0)


def _new_hglobal(emu, hglobal: int) -> int:
    return hglobal or HANDLERS["GlobalAlloc"][0](emu, GMEM_MOVEABLE | GMEM_NODISCARD, 0)


def CreateStreamOnHGlobal(emu, hglobal, delete_on_release, p_out):
    if not p_out:
        return E_INVALIDARG
    emu.put_ptr(p_out, HGlobalStream(emu, _new_hglobal(emu, hglobal), bool(delete_on_release)).address)
    return S_OK


def GetHGlobalFromStream(emu, p_stream, p_out):
    stream = objects(emu).get(p_stream)
    if not isinstance(stream, HGlobalStream):
        return E_INVALIDARG
    emu.put_ptr(p_out, stream.hglobal)
    return S_OK


# ----- lock bytes -----------------------------------------------------------------------------------------------


class HGlobalLockBytes(MapiObject):
    interface = "ILockBytes"

    def __init__(self, emu, hglobal: int, delete_on_release: bool):
        super().__init__(emu)
        self.stream = HGlobalStream.__new__(HGlobalStream)
        ByteStream.__init__(self.stream, emu)
        self.stream.hglobal, self.stream.delete_on_release = hglobal, False
        self.stream.size, self.stream.shared = HANDLERS["GlobalSize"][0](emu, hglobal), [1]
        self.hglobal, self.delete_on_release = hglobal, delete_on_release

    def read_all(self) -> bytes:
        return bytes(self.stream._get())

    def write_all(self, data: bytes) -> None:
        self.stream._set(bytearray(data))

    def ReadAt(self, emu, low, high, p_buf, count, p_read):
        data = self.stream._get()
        off = low | (high << 32)
        chunk = bytes(data[off:off + count])
        if chunk:
            emu.write(p_buf, chunk)
        if p_read:
            emu.put_u32(p_read, len(chunk))
        return S_OK

    def WriteAt(self, emu, low, high, p_buf, count, p_written):
        off = low | (high << 32)
        data = self.stream._get()
        if off + count > len(data):
            data += bytes(off + count - len(data))
        data[off:off + count] = emu.read(p_buf, count)
        self.stream._set(data)
        if p_written:
            emu.put_u32(p_written, count)
        return S_OK

    def Flush(self, emu):
        return S_OK

    def SetSize(self, emu, low, high):
        size = low | (high << 32)
        data = self.stream._get()
        self.stream._set(data[:size] if size < len(data) else data + bytes(size - len(data)))
        return S_OK

    def LockRegion(self, emu, *args):
        return STG_E_INVALIDFUNCTION

    def UnlockRegion(self, emu, *args):
        return STG_E_INVALIDFUNCTION

    def Stat(self, emu, p_stat, flags):
        write_statstg(emu, p_stat, None, 3, self.stream.size)  # STGTY_LOCKBYTES
        return S_OK

    def Release(self, emu):
        self.refs -= 1
        if self.refs == 0 and self.delete_on_release:
            HANDLERS["GlobalFree"][0](emu, self.hglobal)
        return max(self.refs, 0)


def CreateILockBytesOnHGlobal(emu, hglobal, delete_on_release, p_out):
    if not p_out:
        return E_INVALIDARG
    emu.put_ptr(p_out, HGlobalLockBytes(emu, _new_hglobal(emu, hglobal), bool(delete_on_release)).address)
    return S_OK


def GetHGlobalFromILockBytes(emu, p_lockbytes, p_out):
    lock = objects(emu).get(p_lockbytes)
    if not isinstance(lock, HGlobalLockBytes):
        return E_INVALIDARG
    emu.put_ptr(p_out, lock.hglobal)
    return S_OK


class FileBacking:
    def __init__(self, emu, path: str, delete_on_release: bool = False):
        self.emu, self.path, self.delete_on_release = emu, path, delete_on_release

    def read_all(self) -> bytes:
        return bytes(self.emu.files.get(self.path, b""))

    def write_all(self, data: bytes) -> None:
        self.emu.files[self.path] = bytearray(data)

    def released(self) -> None:
        if self.delete_on_release:
            self.emu.files.pop(self.path, None)


class GuestLockBytes:
    """An ILockBytes the program made itself, called through its vtable."""

    def __init__(self, emu, address: int):
        self.emu, self.address = emu, address
        emu.vcall(address, 1)  # AddRef

    def read_all(self) -> bytes:
        emu = self.emu
        stat = emu.alloc(emu.arch.layout(STATSTG).size)
        if emu.vcall(self.address, 9, stat, STATFLAG_NONAME) & 0x80000000:
            return b""
        size = emu.unpack(STATSTG, stat)[2]
        if not size:
            return b""
        buf, got = emu.alloc(size), emu.alloc(4)
        emu.vcall(self.address, 3, *emu.arch.quad(0), buf, size, got)  # ReadAt
        return bytes(emu.read(buf, emu.u32(got)))

    def write_all(self, data: bytes) -> None:
        emu = self.emu
        emu.vcall(self.address, 6, *emu.arch.quad(len(data)))  # SetSize
        buf, wrote = emu.alloc_bytes(data) if data else emu.alloc(1), emu.alloc(4)
        emu.vcall(self.address, 4, *emu.arch.quad(0), buf, len(data), wrote)  # WriteAt
        emu.vcall(self.address, 5)  # Flush

    def released(self) -> None:
        self.emu.vcall(self.address, 2)  # Release


def _backing_for(emu, p_lockbytes):
    lock = objects(emu).get(p_lockbytes)
    return lock if isinstance(lock, HGlobalLockBytes) else GuestLockBytes(emu, p_lockbytes)


# ----- storages ---------------------------------------------------------------------------------------------------


class Document:
    """One open compound file: its tree, where it lives, and whether changes wait for Commit."""

    def __init__(self, emu, backing, root: cfb.Entry, mode: int):
        self.emu, self.backing, self.root, self.mode = emu, backing, root, mode
        self.transacted = bool(mode & STGM_TRANSACTED)
        self.writable = bool(mode & (STGM_WRITE | STGM_READWRITE))
        self.open = 1

    def save(self) -> None:
        if self.writable:
            self.backing.write_all(cfb.write(self.root))

    def changed(self) -> None:
        if not self.transacted:
            self.save()

    def close(self) -> None:
        self.open -= 1
        if self.open == 0 and hasattr(self.backing, "released"):
            self.backing.released()


class StorageStream(ByteStream):
    def __init__(self, emu, doc: Document, entry: cfb.Entry, writable: bool):
        super().__init__(emu, writable)
        self.doc, self.entry, self.dirty = doc, entry, False
        doc.open += 1

    def _get(self) -> bytearray:
        return self.entry.data

    def _set(self, data: bytearray) -> None:
        self.entry.data[:] = data

    def _changed(self) -> None:
        self.dirty = True
        if not self.doc.transacted:
            self.doc.changed()
            self.dirty = False

    def Commit(self, emu, flags):
        if self.dirty:
            self.doc.changed()
            self.dirty = False
        return S_OK

    def Stat(self, emu, p_stat, flags):
        write_statstg(emu, p_stat, None if flags & STATFLAG_NONAME else self.entry.name, cfb.STGTY_STREAM,
                      len(self.entry.data), STGM_READWRITE if self.writable else 0)
        return S_OK

    def Clone(self, emu, p_out):
        other = StorageStream(emu, self.doc, self.entry, self.writable)
        other.pos = self.pos
        emu.put_ptr(p_out, other.address)
        return S_OK

    def Release(self, emu):
        self.refs -= 1
        if self.refs == 0:
            self.Commit(emu, 0)
            self.doc.close()
        return max(self.refs, 0)


class Storage(MapiObject):
    interface = "IStorage"

    def __init__(self, emu, doc: Document, entry: cfb.Entry, mode: int, is_root: bool = False):
        super().__init__(emu)
        self.doc, self.entry, self.mode, self.is_root = doc, entry, mode, is_root
        if not is_root:
            doc.open += 1

    def _writable(self) -> bool:
        return bool(self.mode & (STGM_WRITE | STGM_READWRITE))

    def _new(self, emu, p_name, mode, p_out, kind):
        name = _wide(emu, p_name)
        if not name or len(name) > 31 or any(c in name for c in "\\/:!"):
            return STG_E_INVALIDNAME
        if not self._writable():
            return STG_E_ACCESSDENIED
        existing = self.entry.child(name)
        if existing is not None and not mode & STGM_CREATE:
            emu.put_ptr(p_out, 0)
            return STG_E_FILEALREADYEXISTS
        now = _now(emu)
        entry = self.entry.add(cfb.Entry(name, kind, created=now, modified=now))
        self.entry.modified = now
        self.doc.changed()
        obj = StorageStream(emu, self.doc, entry, True) if kind == cfb.STGTY_STREAM else \
            Storage(emu, self.doc, entry, mode)
        emu.put_ptr(p_out, obj.address)
        return S_OK

    def CreateStream(self, emu, p_name, mode, r1, r2, p_out):
        return self._new(emu, p_name, mode, p_out, cfb.STGTY_STREAM)

    def CreateStorage(self, emu, p_name, mode, r1, r2, p_out):
        return self._new(emu, p_name, mode, p_out, cfb.STGTY_STORAGE)

    def OpenStream(self, emu, p_name, reserved, mode, r2, p_out):
        entry = self.entry.child(_wide(emu, p_name))
        if entry is None or entry.kind != cfb.STGTY_STREAM:
            emu.put_ptr(p_out, 0)
            return STG_E_FILENOTFOUND
        writable = bool(mode & (STGM_WRITE | STGM_READWRITE))
        if writable and not self._writable():
            return STG_E_ACCESSDENIED
        emu.put_ptr(p_out, StorageStream(emu, self.doc, entry, writable).address)
        return S_OK

    def OpenStorage(self, emu, p_name, priority, mode, exclude, reserved, p_out):
        entry = self.entry.child(_wide(emu, p_name))
        if entry is None or entry.kind != cfb.STGTY_STORAGE:
            emu.put_ptr(p_out, 0)
            return STG_E_FILENOTFOUND
        emu.put_ptr(p_out, Storage(emu, self.doc, entry, mode).address)
        return S_OK

    def CopyTo(self, emu, n_exclude, p_exclude, p_snb, p_dest):
        excluded = {bytes(emu.read(p_exclude + 16 * i, 16)) for i in range(n_exclude)}
        kinds = {cfb.STGTY_STORAGE, cfb.STGTY_STREAM}
        if IID_ISTORAGE in excluded:
            kinds.discard(cfb.STGTY_STORAGE)
        if IID_ISTREAM in excluded:
            kinds.discard(cfb.STGTY_STREAM)
        skip = set()
        if p_snb:
            i = 0
            while emu.ptr(p_snb + emu.pointer_size * i):
                skip.add(_wide(emu, emu.ptr(p_snb + emu.pointer_size * i)).upper())
                i += 1
        dest = objects(emu).get(p_dest)
        if not isinstance(dest, Storage):
            return STG_E_INVALIDFUNCTION  # copying into a program's own storage: not done here
        for key, child in self.entry.children.items():
            if key not in skip and child.kind in kinds:
                dest.entry.add(child.copy())
        dest.entry.clsid = self.entry.clsid
        dest.doc.changed()
        return S_OK

    def MoveElementTo(self, emu, p_name, p_dest, p_new_name, flags):
        name = _wide(emu, p_name)
        entry = self.entry.child(name)
        dest = objects(emu).get(p_dest)
        if entry is None:
            return STG_E_FILENOTFOUND
        if not isinstance(dest, Storage):
            return STG_E_INVALIDFUNCTION
        copy = entry.copy()
        copy.name = _wide(emu, p_new_name)
        dest.entry.add(copy)
        if flags == 0:  # STGMOVE_MOVE
            del self.entry.children[name.upper()]
        self.doc.changed()
        if dest.doc is not self.doc:
            dest.doc.changed()
        return S_OK

    def Commit(self, emu, flags):
        self.doc.save()
        return S_OK

    def Revert(self, emu):
        if self.is_root and self.doc.transacted:
            data = self.doc.backing.read_all()
            self.doc.root = cfb.read(data) if cfb.is_compound_file(data) else cfb.new_root()
            self.entry = self.doc.root
        return S_OK

    def EnumElements(self, emu, r1, r2, r3, p_out):
        emu.put_ptr(p_out, StatEnum(emu, sorted(self.entry.children.values(),
                                                key=lambda e: cfb.sort_key(e.name))).address)
        return S_OK

    def DestroyElement(self, emu, p_name):
        name = _wide(emu, p_name)
        if self.entry.children.pop(name.upper(), None) is None:
            return STG_E_FILENOTFOUND
        self.doc.changed()
        return S_OK

    def RenameElement(self, emu, p_old, p_new):
        old, new = _wide(emu, p_old), _wide(emu, p_new)
        entry = self.entry.child(old)
        if entry is None:
            return STG_E_FILENOTFOUND
        if self.entry.child(new) is not None:
            return STG_E_FILEALREADYEXISTS
        del self.entry.children[old.upper()]
        entry.name = new
        self.entry.add(entry)
        self.doc.changed()
        return S_OK

    def SetElementTimes(self, emu, p_name, p_created, p_accessed, p_modified):
        entry = self.entry.child(_wide(emu, p_name)) if p_name else self.entry
        if entry is None:
            return STG_E_FILENOTFOUND
        if p_created:
            entry.created = struct.unpack("<Q", emu.read(p_created, 8))[0]
        if p_modified:
            entry.modified = struct.unpack("<Q", emu.read(p_modified, 8))[0]
        self.doc.changed()
        return S_OK

    def SetClass(self, emu, p_clsid):
        self.entry.clsid = bytes(emu.read(p_clsid, 16))
        self.doc.changed()
        return S_OK

    def SetStateBits(self, emu, bits, mask):
        self.entry.state_bits = (self.entry.state_bits & ~mask) | (bits & mask)
        self.doc.changed()
        return S_OK

    def Stat(self, emu, p_stat, flags):
        name = None if flags & STATFLAG_NONAME else (
            getattr(self.doc.backing, "path", None) if self.is_root else self.entry.name)
        write_statstg(emu, p_stat, name, cfb.STGTY_STORAGE, 0, self.mode, self.entry.clsid,
                      self.entry.state_bits, self.entry.created, self.entry.modified)
        return S_OK

    def Release(self, emu):
        self.refs -= 1
        if self.refs == 0:
            if not self.doc.transacted:
                self.doc.save()
            self.doc.close()
        return max(self.refs, 0)


IID_ISTORAGE = bytes.fromhex("0b00000000000000c000000000000046")
IID_ISTREAM = bytes.fromhex("0c00000000000000c000000000000046")


class StatEnum(MapiObject):
    interface = "IEnumSTATSTG"

    def __init__(self, emu, entries: List[cfb.Entry]):
        super().__init__(emu)
        self.entries, self.pos = entries, 0

    def Next(self, emu, count, p_stats, p_fetched):
        got = 0
        while got < count and self.pos < len(self.entries):
            e = self.entries[self.pos]
            write_statstg(emu, p_stats + emu.arch.layout(STATSTG).size * got, e.name, e.kind, len(e.data), 0, e.clsid, e.state_bits,
                          e.created, e.modified)
            got += 1
            self.pos += 1
        if p_fetched:
            emu.put_u32(p_fetched, got)
        return S_OK if got == count else S_FALSE

    def Skip(self, emu, count):
        self.pos += count
        return S_OK if self.pos <= len(self.entries) else S_FALSE

    def Reset(self, emu):
        self.pos = 0
        return S_OK

    def Clone(self, emu, p_out):
        other = StatEnum(emu, self.entries)
        other.pos = self.pos
        emu.put_ptr(p_out, other.address)
        return S_OK


def _open_root(emu, backing, mode: int, create: bool, p_out: int) -> int:
    if create:
        root = cfb.new_root()
        root.created = root.modified = _now(emu)
    else:
        data = backing.read_all()
        if not cfb.is_compound_file(data):
            emu.put_ptr(p_out, 0)
            return STG_E_FILEALREADYEXISTS if data else STG_E_INVALIDHEADER
        try:
            root = cfb.read(data)
        except cfb.CorruptFile:
            emu.put_ptr(p_out, 0)
            return STG_E_DOCFILECORRUPT
    doc = Document(emu, backing, root, mode)
    if create:
        doc.save()
    emu.put_ptr(p_out, Storage(emu, doc, root, mode, is_root=True).address)
    return S_OK


def StgCreateDocfile(emu, p_name, mode, reserved, p_out):
    if not p_out:
        return STG_E_INVALIDPOINTER
    if p_name:
        path = filesystem.full_path(emu, _wide(emu, p_name))
    else:
        n = emu.state.get("docfile_counter", 0) + 1
        emu.state["docfile_counter"] = n
        path = filesystem.full_path(emu, f"{filesystem.temp_directory(emu).rstrip(chr(92))}\\~DF{n:04X}.TMP")
        mode |= STGM_DELETEONRELEASE | STGM_CREATE
    if not filesystem.is_dir(emu, filesystem.parent(path)):
        emu.put_ptr(p_out, 0)
        return STG_E_PATHNOTFOUND
    if path in emu.files and not mode & (STGM_CREATE | STGM_CONVERT):
        emu.put_ptr(p_out, 0)
        return STG_E_FILEALREADYEXISTS
    emu.files[path] = bytearray()
    return _open_root(emu, FileBacking(emu, path, bool(mode & STGM_DELETEONRELEASE)), mode, True, p_out)


def StgOpenStorage(emu, p_name, priority, mode, exclude, reserved, p_out):
    if not p_out:
        return STG_E_INVALIDPOINTER
    path = filesystem.full_path(emu, _wide(emu, p_name))
    if path not in emu.files:
        emu.put_ptr(p_out, 0)
        return STG_E_FILENOTFOUND
    return _open_root(emu, FileBacking(emu, path), mode, False, p_out)


def StgCreateDocfileOnILockBytes(emu, p_lockbytes, mode, reserved, p_out):
    return _open_root(emu, _backing_for(emu, p_lockbytes), mode, True, p_out)


def StgOpenStorageOnILockBytes(emu, p_lockbytes, priority, mode, exclude, reserved, p_out):
    return _open_root(emu, _backing_for(emu, p_lockbytes), mode, False, p_out)


def StgIsStorageFile(emu, p_name):
    path = filesystem.full_path(emu, _wide(emu, p_name))
    if path not in emu.files:
        return STG_E_FILENOTFOUND
    return S_OK if cfb.is_compound_file(bytes(emu.files[path][:512])) else S_FALSE


def StgIsStorageILockBytes(emu, p_lockbytes):
    return S_OK if cfb.is_compound_file(_backing_for(emu, p_lockbytes).read_all()[:512]) else S_FALSE


# ----- class IDs and user types --------------------------------------------------------------------------------------


def _storage(emu, p) -> Optional[Storage]:
    obj = objects(emu).get(p)
    return obj if isinstance(obj, Storage) else None


def ReadClassStg(emu, p_storage, p_clsid):
    stg = _storage(emu, p_storage)
    if stg is None:
        return E_INVALIDARG
    emu.write(p_clsid, stg.entry.clsid)
    return S_OK


def WriteClassStg(emu, p_storage, p_clsid):
    stg = _storage(emu, p_storage)
    if stg is None:
        return E_INVALIDARG
    return stg.SetClass(emu, p_clsid)


def _stream_call(emu, p_stream, slot: int, *args) -> int:
    return call_method(emu, p_stream, "IStream", {3: "Read", 4: "Write"}[slot], *args)


def ReadClassStm(emu, p_stream, p_clsid):
    buf, got = emu.alloc(16), emu.alloc(4)
    hr = _stream_call(emu, p_stream, 3, buf, 16, got)
    if hr & 0x80000000 or emu.u32(got) != 16:
        return STG_E_READFAULT
    emu.write(p_clsid, emu.read(buf, 16))
    return S_OK


def WriteClassStm(emu, p_stream, p_clsid):
    return _stream_call(emu, p_stream, 4, p_clsid, 16, 0)


def _clipformat(emu, cf: int) -> bytes:
    """CompObj's clipboard format field: a registered format by name, a standard one by number."""
    if not cf:
        return struct.pack("<I", 0)
    if cf >= 0xC000:
        for text, value in emu.state.get("atoms", {}).items():  # registered formats are atoms
            if value == cf:
                raw = bytes(text) + b"\0"
                return struct.pack("<I", len(raw)) + raw
    return struct.pack("<iI", -1, cf)


def WriteFmtUserTypeStg(emu, p_storage, cf, p_user_type):
    """The "\\1CompObj" stream: version header, the class, the user type and the clipboard format, in the layout
    [MS-OLEDS] 2.3.7 gives (CompObjStream)."""
    stg = _storage(emu, p_storage)
    if stg is None:
        return E_INVALIDARG
    user = _wide(emu, p_user_type).encode("cp1252", "replace") + b"\0" if p_user_type else b""
    raw = struct.pack("<HHI", 1, 0xFFFE, 0x0A03) + struct.pack("<i", -1) + stg.entry.clsid
    raw += struct.pack("<I", len(user)) + user + _clipformat(emu, cf) + struct.pack("<I", 0)
    raw += struct.pack("<I", 0x71B239F4)  # the marker before the Unicode copies
    raw += struct.pack("<I", 0) * 3
    entry = stg.entry.child("\x01CompObj") or stg.entry.add(cfb.Entry("\x01CompObj", cfb.STGTY_STREAM))
    entry.data[:] = raw
    stg.doc.changed()
    return S_OK


def ReadFmtUserTypeStg(emu, p_storage, p_cf, p_user_type):
    stg = _storage(emu, p_storage)
    entry = stg.entry.child("\x01CompObj") if stg else None
    if entry is None:
        return STG_E_FILENOTFOUND
    data = bytes(entry.data)
    try:
        off = 28
        n = struct.unpack_from("<I", data, off)[0]
        user = data[off + 4:off + 4 + n].split(b"\0", 1)[0].decode("cp1252")
        off += 4 + n
        marker = struct.unpack_from("<i", data, off)[0]
        if marker == -1 or marker == -2:
            cf = struct.unpack_from("<I", data, off + 4)[0]
        elif marker == 0:
            cf = 0
        else:
            name = data[off + 4:off + 4 + marker].split(b"\0", 1)[0].decode("cp1252")
            cf = HANDLERS["RegisterClipboardFormatA"][0](emu, emu.alloc_bytes(name.encode() + b"\0")) \
                if "RegisterClipboardFormatA" in HANDLERS else 0
    except struct.error:
        return STG_E_READFAULT
    if p_cf:
        emu.put_u32(p_cf, cf)
    if p_user_type:
        emu.put_ptr(p_user_type, _alloc_wide(emu, user) if user else 0)
    return S_OK


for _fn, _n in ((CreateStreamOnHGlobal, 3), (GetHGlobalFromStream, 2), (CreateILockBytesOnHGlobal, 3),
                (GetHGlobalFromILockBytes, 2), (StgCreateDocfile, 4), (StgOpenStorage, 6),
                (StgCreateDocfileOnILockBytes, 4), (StgOpenStorageOnILockBytes, 6), (StgIsStorageFile, 1),
                (StgIsStorageILockBytes, 1), (ReadClassStg, 2), (WriteClassStg, 2), (ReadClassStm, 2),
                (WriteClassStm, 2), (WriteFmtUserTypeStg, 3), (ReadFmtUserTypeStg, 3)):
    HANDLERS[_fn.__name__] = (_fn, _n)


# ----- marshalling (com.py) ---------------------------------------------------------------------------------------


def _result(emu, p_out: int, found) -> int:
    hr, obj = found
    if p_out:
        emu.put_ptr(p_out, obj)
    return hr


def CoMarshalInterface(emu, stream, p_iid, unknown, context, p_context, flags):
    from . import com

    return com.marshal_interface(emu, stream, emu.read(p_iid, 16), unknown, context, p_context, flags)


def CoUnmarshalInterface(emu, stream, p_iid, p_out):
    from . import com

    return _result(emu, p_out, com.unmarshal_interface(emu, stream, emu.read(p_iid, 16)))


def CoReleaseMarshalData(emu, stream):
    from . import com

    return com.release_marshal_data(emu, stream)


def CoMarshalInterThreadInterfaceInStream(emu, p_iid, unknown, p_stream):
    """A new stream with the interface marshalled into it for another thread of the process, at its start."""
    from . import com

    stream = HGlobalStream(emu, _new_hglobal(emu, 0), True)
    hr = com.marshal_interface(emu, stream.address, emu.read(p_iid, 16), unknown, com.MSHCTX_INPROC, 0, 0)
    stream.pos = 0
    if hr:
        stream.Release(emu)
    emu.put_ptr(p_stream, 0 if hr else stream.address)
    return hr


def CoGetInterfaceAndReleaseStream(emu, stream, p_iid, p_out):
    from . import com

    hr = _result(emu, p_out, com.unmarshal_interface(emu, stream, emu.read(p_iid, 16)))
    emu.vcall(stream, 2)
    return hr


for _fn, _n in ((CoMarshalInterface, 6), (CoUnmarshalInterface, 3), (CoReleaseMarshalData, 1),
                (CoMarshalInterThreadInterfaceInStream, 3), (CoGetInterfaceAndReleaseStream, 3)):
    HANDLERS[_fn.__name__] = (_fn, _n)


# ----- bind contexts and the running object table ---------------------------------------------------------------
# One running object table per process, as COM keeps one per machine and only this program is running. Monikers
# are compared with IMoniker::IsEqual when they are the program's own, and by address otherwise.

INTERFACES.setdefault("IBindCtx", _IUNKNOWN + [
    ("RegisterObjectBound", 2), ("RevokeObjectBound", 2), ("ReleaseBoundObjects", 1), ("SetBindOptions", 2),
    ("GetBindOptions", 2), ("GetRunningObjectTable", 2), ("RegisterObjectParam", 3), ("GetObjectParam", 3),
    ("EnumObjectParam", 2), ("RevokeObjectParam", 2),
])
INTERFACES.setdefault("IRunningObjectTable", _IUNKNOWN + [
    ("Register", 5), ("Revoke", 2), ("IsRunning", 2), ("GetObject", 3), ("NoteChangeTime", 3),
    ("GetTimeOfLastChange", 3), ("EnumRunning", 2),
])
INTERFACE_IIDS.setdefault("IBindCtx", (bytes.fromhex("0e00000000000000c000000000000046"), "IUnknown"))
INTERFACE_IIDS.setdefault("IRunningObjectTable", (bytes.fromhex("1000000000000000c000000000000046"), "IUnknown"))
MK_E_UNAVAILABLE, MK_E_NOTBOUND = 0x800401E3, 0x800401E9
ROTFLAGS_REGISTRATIONKEEPSALIVE = 1


def _addref(emu, p):
    from .mapi import call_method

    if p:
        call_method(emu, p, "IUnknown", "AddRef")


def _release(emu, p):
    from .mapi import call_method

    if p:
        call_method(emu, p, "IUnknown", "Release")


class BindCtx(MapiObject):
    interface = "IBindCtx"

    def __init__(self, emu):
        super().__init__(emu)
        self.bound: List[int] = []
        self.params: Dict[str, int] = {}
        self.options = struct.pack("<4I", 16, 0, 0x12, 0)  # cbStruct, grfFlags, grfMode STGM_READWRITE|SHARE_EXCLUSIVE, deadline

    def RegisterObjectBound(self, emu, punk):
        _addref(emu, punk)
        self.bound.append(punk)
        return S_OK

    def RevokeObjectBound(self, emu, punk):
        if punk not in self.bound:
            return MK_E_NOTBOUND
        self.bound.remove(punk)
        _release(emu, punk)
        return S_OK

    def ReleaseBoundObjects(self, emu):
        for punk in self.bound:
            _release(emu, punk)
        self.bound = []
        return S_OK

    def SetBindOptions(self, emu, p):
        size = emu.u32(p)
        self.options = bytes(emu.read(p, min(size, 16))).ljust(16, b"\0")
        return S_OK

    def GetBindOptions(self, emu, p):
        size = emu.u32(p)
        emu.write(p + 4, self.options[4:min(size, 16)])
        return S_OK

    def GetRunningObjectTable(self, emu, p_out):
        return GetRunningObjectTable(emu, 0, p_out)

    def RegisterObjectParam(self, emu, p_key, punk):
        _addref(emu, punk)
        self.params[_wide(emu, p_key)] = punk
        return S_OK

    def GetObjectParam(self, emu, p_key, p_out):
        punk = self.params.get(_wide(emu, p_key))
        emu.put_ptr(p_out, punk or 0)
        if not punk:
            return E_FAIL
        _addref(emu, punk)
        return S_OK

    def EnumObjectParam(self, emu, p_out):
        emu.put_ptr(p_out, 0)
        return E_NOTIMPL

    def RevokeObjectParam(self, emu, p_key):
        punk = self.params.pop(_wide(emu, p_key), None)
        if punk is None:
            return S_FALSE
        _release(emu, punk)
        return S_OK

    def Release(self, emu):
        self.refs -= 1
        if self.refs == 0:
            self.ReleaseBoundObjects(emu)
            for punk in self.params.values():
                _release(emu, punk)
            self.params = {}
        return max(self.refs, 0)


class RunningObjectTable(MapiObject):
    interface = "IRunningObjectTable"

    def __init__(self, emu):
        super().__init__(emu)
        self.entries: Dict[int, list] = {}  # cookie: [moniker, object, time]
        self.next = 1

    def _same(self, emu, a, b) -> bool:
        if a == b:
            return True
        from .mapi import call_method

        try:
            return call_method(emu, a, "IMoniker", "IsEqual", b) == S_OK
        except Exception:
            return False

    def _find(self, emu, pmk):
        return next((c for c, e in self.entries.items() if self._same(emu, e[0], pmk)), None)

    def Register(self, emu, flags, punk, pmk, p_cookie):
        _addref(emu, punk)
        _addref(emu, pmk)
        already = self._find(emu, pmk)
        cookie = self.next
        self.next += 1
        self.entries[cookie] = [pmk, punk, _now(emu)]
        emu.put_u32(p_cookie, cookie)
        return 0x000401E7 if already else S_OK  # MK_S_MONIKERALREADYREGISTERED

    def Revoke(self, emu, cookie):
        entry = self.entries.pop(cookie, None)
        if entry is None:
            return E_INVALIDARG
        _release(emu, entry[1])
        _release(emu, entry[0])
        return S_OK

    def IsRunning(self, emu, pmk):
        return S_OK if self._find(emu, pmk) is not None else S_FALSE

    def GetObject(self, emu, pmk, p_out):
        cookie = self._find(emu, pmk)
        if cookie is None:
            emu.put_ptr(p_out, 0)
            return MK_E_UNAVAILABLE
        _addref(emu, self.entries[cookie][1])
        emu.put_ptr(p_out, self.entries[cookie][1])
        return S_OK

    def NoteChangeTime(self, emu, cookie, p_time):
        if cookie not in self.entries:
            return E_INVALIDARG
        self.entries[cookie][2] = struct.unpack("<Q", emu.read(p_time, 8))[0]
        return S_OK

    def GetTimeOfLastChange(self, emu, pmk, p_time):
        cookie = self._find(emu, pmk)
        if cookie is None:
            return MK_E_UNAVAILABLE
        emu.write(p_time, struct.pack("<Q", self.entries[cookie][2]))
        return S_OK

    def EnumRunning(self, emu, p_out):
        emu.put_ptr(p_out, 0)
        return E_NOTIMPL


@api("CreateBindCtx", 2)
def CreateBindCtx(emu, reserved, p_out):
    emu.put_ptr(p_out, BindCtx(emu).address)
    return S_OK


@api("GetRunningObjectTable", 2)
def GetRunningObjectTable(emu, reserved, p_out):
    rot = emu.state.get("com_rot")
    if rot is None:
        rot = emu.state["com_rot"] = RunningObjectTable(emu)
    else:
        rot.refs += 1
    emu.put_ptr(p_out, rot.address)
    return S_OK


@api("CoBuildVersion", 0)
def CoBuildVersion(emu):
    """OLE's version: the major version (rmm) 23 in the high word, as every 32-bit OLE 2 gives, and Windows NT
    4.0's build in the low word."""
    return 23 << 16 | 1381


IID_IRUNNABLEOBJECT = bytes.fromhex("2601000000000000c000000000000046")  # {00000126-0000-0000-C000-000000000046}


@api("OleRun", 1)
def OleRun(emu, p_unknown):
    """Put an object in its running state: one with IRunnableObject is asked to Run (with no bind context); any other
    object is running already, and S_OK is the answer."""
    if not p_unknown:
        return E_INVALIDARG
    iid, out = emu.alloc_bytes(IID_IRUNNABLEOBJECT), emu.alloc(4)
    vtable = emu.u32(p_unknown)
    if emu.call(emu.u32(vtable), p_unknown, iid, out) != S_OK or not emu.u32(out):
        return S_OK
    runnable = emu.u32(out)
    result = emu.vcall(runnable, 4, 0)  # IRunnableObject::Run(NULL)
    emu.vcall(runnable, 2)  # Release
    return result


# ----- the clipboard as a data object (OleGetClipboard) -------------------------------------------------------------

INTERFACES.setdefault("IDataObject", _IUNKNOWN + [
    ("GetData", 3), ("GetDataHere", 3), ("QueryGetData", 2), ("GetCanonicalFormatEtc", 3), ("SetData", 4),
    ("EnumFormatEtc", 3), ("DAdvise", 5), ("DUnadvise", 2), ("EnumDAdvise", 2),
])
INTERFACES.setdefault("IEnumFORMATETC", _IUNKNOWN + [("Next", 4), ("Skip", 2), ("Reset", 1), ("Clone", 2)])
INTERFACE_IIDS.setdefault("IEnumFORMATETC", (struct.pack("<IHH", 0x103, 0, 0) + bytes.fromhex("c000000000000046"),
                                             "IUnknown"))
TYMED_HGLOBAL, DVASPECT_CONTENT, DATADIR_GET = 1, 1, 1
DV_E_FORMATETC, DV_E_TYMED, OLE_E_ADVISENOTSUPPORTED = 0x80040064, 0x80040069, 0x80040003


class ClipboardData(MapiObject):
    """What OleGetClipboard gives when no program put a data object there: each format on the Windows clipboard,
    as a global memory block (TYMED_HGLOBAL)."""

    interface = "IDataObject"

    def _formats(self, emu) -> List[int]:
        return list(emu.state.get("clipboard", {}))

    def _check(self, emu, p_fmt) -> int:
        fmt, _ptd, aspect, _index, tymed = emu.unpack(FORMATETC, p_fmt)
        if fmt not in self._formats(emu):
            return DV_E_FORMATETC
        if not tymed & TYMED_HGLOBAL:
            return DV_E_TYMED
        return S_OK

    def GetData(self, emu, p_fmt, p_medium):
        hr = self._check(emu, p_fmt)
        if hr != S_OK:
            return hr
        from .user32 import clipboard_data

        data = clipboard_data(emu, emu.u16(p_fmt))
        if not isinstance(data, bytes):
            return DV_E_TYMED
        handle = HANDLERS["GlobalAlloc"][0](emu, GMEM_MOVEABLE | 0x40, len(data))  # GMEM_ZEROINIT
        if data:  # an empty block is discarded, with nothing to lock
            emu.write(HANDLERS["GlobalLock"][0](emu, handle), data)
        HANDLERS["GlobalUnlock"][0](emu, handle)
        emu.put(STGMEDIUM, p_medium, TYMED_HGLOBAL, handle, 0)  # STGMEDIUM: the caller frees it
        return S_OK

    def GetDataHere(self, emu, p_fmt, p_medium):
        return E_NOTIMPL

    def QueryGetData(self, emu, p_fmt):
        return self._check(emu, p_fmt)

    def GetCanonicalFormatEtc(self, emu, p_in, p_out):
        if p_out:
            fmt, _ptd, aspect, index, tymed = emu.unpack(FORMATETC, p_in)
            emu.put(FORMATETC, p_out, fmt, 0, aspect, index, tymed)
        return 0x00040130  # DATA_S_SAMEFORMATETC

    def SetData(self, emu, p_fmt, p_medium, release):
        return E_NOTIMPL

    def EnumFormatEtc(self, emu, direction, p_out):
        if direction != DATADIR_GET:
            emu.put_ptr(p_out, 0)
            return E_NOTIMPL
        emu.put_ptr(p_out, FormatEnumerator(emu, self._formats(emu)).address)
        return S_OK

    def DAdvise(self, emu, p_fmt, flags, sink, p_conn):
        return OLE_E_ADVISENOTSUPPORTED

    def DUnadvise(self, emu, conn):
        return OLE_E_ADVISENOTSUPPORTED

    def EnumDAdvise(self, emu, p_out):
        return OLE_E_ADVISENOTSUPPORTED


class FormatEnumerator(MapiObject):
    """IEnumFORMATETC over clipboard formats, each as a global memory block for its content."""

    interface = "IEnumFORMATETC"

    def __init__(self, emu, formats: List[int], at: int = 0):
        super().__init__(emu)
        self.formats, self.at = formats, at

    def Next(self, emu, count, p_out, p_fetched):
        got = self.formats[self.at:self.at + count]
        for fmt in got:
            p_out += emu.put(FORMATETC, p_out, fmt, 0, DVASPECT_CONTENT, -1, TYMED_HGLOBAL)
        self.at += len(got)
        if p_fetched:
            emu.put_u32(p_fetched, len(got))
        return S_OK if len(got) == count else S_FALSE

    def Skip(self, emu, count):
        self.at += count
        return S_OK if self.at <= len(self.formats) else S_FALSE

    def Reset(self, emu):
        self.at = 0
        return S_OK

    def Clone(self, emu, p_out):
        emu.put_ptr(p_out, FormatEnumerator(emu, self.formats, self.at).address)
        return S_OK


def offer_clipboard_formats(emu, data_object: int) -> None:
    """What OleSetClipboard does with the Windows clipboard: empties it, then offers each format the data object's
    EnumFormatEtc gives (DATADIR_GET), for delayed rendering."""
    from .user32 import Delayed, _clipboard

    clipboard = _clipboard(emu)
    clipboard.clear()
    if not data_object:
        return
    p_enum = emu.alloc_bytes(bytes(8))
    if call_method(emu, data_object, "IDataObject", "EnumFormatEtc", 1, p_enum) != S_OK or not emu.u32(p_enum):
        return
    enum = emu.u32(p_enum)
    p_format, p_fetched = emu.alloc_bytes(bytes(32)), emu.alloc_bytes(bytes(4))
    while call_method(emu, enum, "IEnumFORMATETC", "Next", 1, p_format, p_fetched) == S_OK and emu.u32(p_fetched) == 1:
        fmt, _ptd, _aspect, _index, tymed = emu.unpack(FORMATETC, p_format)
        clipboard.setdefault(fmt, Delayed(tymed))
    call_method(emu, enum, "IUnknown", "Release")


def render_clipboard_format(emu, fmt: int, tymed: int):
    """A delayed format rendered by the data object on the clipboard (OleSetClipboard): a global block's bytes, or for
    TYMED_GDI and TYMED_ENHMF the object's handle. None when there is no object or it refuses."""
    obj = emu.state.get("ole_clipboard")
    if not obj:
        return None
    p_format = emu.alloc_bytes(emu.arch.layout(FORMATETC).pack(fmt, 0, 1, -1, tymed))  # DVASPECT_CONTENT
    p_medium = emu.alloc_bytes(bytes(24))
    if call_method(emu, obj, "IDataObject", "GetData", p_format, p_medium) != S_OK:
        return None
    kind, handle = emu.unpack(STGMEDIUM, p_medium)[:2]
    if kind in (0x10, 0x40):  # TYMED_GDI, TYMED_ENHMF: the clipboard owns the object
        return handle
    size = HANDLERS["GlobalSize"][0](emu, handle) if handle else 0
    data = emu.read(HANDLERS["GlobalLock"][0](emu, handle), size) if size else b""
    if size:
        HANDLERS["GlobalUnlock"][0](emu, handle)
    return data


@api("OleGetClipboard", 1)
def OleGetClipboard(emu, p_out):
    """The data object a program put there with OleSetClipboard (AddRef'd), or one over the Windows clipboard's
    formats."""
    obj = emu.state.get("ole_clipboard")
    if obj:
        call_method(emu, obj, "IUnknown", "AddRef")
    else:
        obj = ClipboardData(emu).address
    emu.put_ptr(p_out, obj)
    return S_OK


INTERFACES.setdefault("IRunnableObject", _IUNKNOWN + [
    ("GetRunningClass", 2), ("Run", 2), ("IsRunning", 1), ("LockRunning", 3), ("SetContainedObject", 2),
])
INTERFACE_IIDS.setdefault("IRunnableObject", (struct.pack("<IHH", 0x126, 0, 0) + bytes.fromhex("c000000000000046"),
                                              "IUnknown"))


@api("OleSetContainedObject", 2)
def OleSetContainedObject(emu, unknown, contained):
    """The object's IRunnableObject::SetContainedObject; an object without that interface gives E_NOINTERFACE."""
    out = emu.alloc(4)
    emu.put_ptr(out, 0)
    hr = call_method(emu, unknown, "IUnknown", "QueryInterface",
                     emu.alloc_bytes(INTERFACE_IIDS["IRunnableObject"][0]), out)
    runnable = emu.u32(out)
    if hr != S_OK or not runnable:
        return hr or 0x80004002
    hr = call_method(emu, runnable, "IRunnableObject", "SetContainedObject", contained)
    call_method(emu, runnable, "IUnknown", "Release")
    return hr


INTERFACES.setdefault("IViewObject", _IUNKNOWN + [
    ("Draw", 11), ("GetColorSet", 7), ("Freeze", 5), ("Unfreeze", 2), ("SetAdvise", 4), ("GetAdvise", 4),
])
INTERFACE_IIDS.setdefault("IViewObject", (struct.pack("<IHH", 0x10D, 0, 0) + bytes.fromhex("c000000000000046"),
                                          "IUnknown"))
DV_E_NOIVIEWOBJECT = 0x80040140


@api("OleDraw", 4)
def OleDraw(emu, unknown, aspect, hdc, p_rect):
    """The object's IViewObject::Draw, for the whole object (lindex -1) into the rectangle, given as a RECTL."""
    out = emu.alloc(4)
    emu.put_ptr(out, 0)
    hr = call_method(emu, unknown, "IUnknown", "QueryInterface",
                     emu.alloc_bytes(INTERFACE_IIDS["IViewObject"][0]), out)
    view = emu.u32(out)
    if hr != S_OK or not view:
        return DV_E_NOIVIEWOBJECT
    bounds = emu.alloc_bytes(emu.read(p_rect, 16)) if p_rect else 0
    hr = call_method(emu, view, "IViewObject", "Draw", aspect, 0xFFFFFFFF, 0, 0, 0, hdc, bounds, 0, 0, 0)
    call_method(emu, view, "IUnknown", "Release")
    return hr


MM_ANISOTROPIC = 8
ICON_SIZE = 32  # SM_CXICON and SM_CYICON


@api("OleRegGetUserType", 3)
def OleRegGetUserType(emu, p_clsid, form, p_out):
    """The class's user type name from the registry (Microsoft's OleRegGetUserType page), in a string the caller
    frees with the task allocator (IOleObject::GetUserType's page). The full name (USERCLASSTYPE_FULL, 1) is the
    default value of HKEY_CLASSES_ROOT\\CLSID\\{clsid}; the short name (2) and the application's name (3) are
    AuxUserType's values 2 and 3 (Microsoft's AuxUserType page). As the default handler does, a form that isn't
    registered gives the lowest-numbered one there is, usually the full name. A class that isn't registered gives
    REGDB_E_CLASSNOTREG."""
    from . import com, registry
    from .other import CoTaskMemAlloc, guid_text

    emu.put_ptr(p_out, 0)
    key = "CLSID\\" + guid_text(emu.read(p_clsid, 16))
    if registry._find(emu, (com.HKEY_CLASSES_ROOT, key)) is None:
        return com.REGDB_E_CLASSNOTREG
    names = {1: com._default_value(emu, key)}
    names.update({n: com._default_value(emu, key + "\\AuxUserType\\%d" % n) for n in (2, 3)})
    name = names.get(form) or next((names[n] for n in sorted(names) if names[n]), None)
    if name is None:
        # OLE_E_REGDB_KEY, which Microsoft's error-code lists (MS-ERREF, the COM error codes) don't give a value for
        raise NotImplementedError(f"OleRegGetUserType: {key} has no user type names")
    block = CoTaskMemAlloc(emu, 2 * len(name) + 2)
    emu.write(block, name.encode("utf-16-le") + b"\0\0")
    emu.put_ptr(p_out, block)
    return S_OK


MK_E_INVALIDEXTENSION, MK_E_CANTOPENFILE = 0x800401E6, 0x800401EA


def class_of_file(emu, path: str):
    """GetClassFile's search (Microsoft's GetClassFile page): (HRESULT, CLSID). A compound file gives the class
    written with IStorage::SetClass (its root entry's); any other file is matched against the patterns under
    HKEY_CLASSES_ROOT\\FileType\\{CLSID} (each value "offset, cb, mask, value": the bytes at the offset, from the
    end when it is negative, ANDed with the mask, all ones when it is left out, equal to the value; every value of a
    class's key must match); then the class of the file's extension (HKEY_CLASSES_ROOT\\.ext gives the ProgID,
    and the ProgID's CLSID key the class). A file that isn't there is MK_E_CANTOPENFILE; no class,
    MK_E_INVALIDEXTENSION."""
    from . import com, registry

    full = filesystem.full_path(emu, path)
    data = emu.files.get(full)
    if data is None:
        return MK_E_CANTOPENFILE, bytes(16)
    data = bytes(data)
    if cfb.is_compound_file(data[:512]):
        return S_OK, cfb.read(data).clsid
    root = (com.HKEY_CLASSES_ROOT, "FileType")
    for name in registry._subkeys(emu, root):
        clsid = com.guid_bytes(name)
        patterns = registry._values(emu, (com.HKEY_CLASSES_ROOT, "FileType\\" + name))
        if clsid is None or not patterns:
            continue
        if all(_pattern_matches(data, value[1].split(b"\0", 1)[0].decode("cp1252")) for value in patterns.values()):
            return S_OK, clsid
    leaf = full.rsplit("\\", 1)[-1]
    if "." in leaf:
        progid = com._default_value(emu, "." + leaf.rsplit(".", 1)[-1])
        clsid = com.clsid_from_progid(emu, progid) if progid else None
        if clsid is not None:
            return S_OK, clsid
    return MK_E_INVALIDEXTENSION, bytes(16)


def _pattern_matches(data: bytes, pattern: str) -> bool:
    """One FileType value, "offset, cb, mask, value" in hexadecimal bytes (Microsoft's GetClassFile page)."""
    parts = [p.strip() for p in pattern.split(",")]
    if len(parts) != 4:
        return False
    offset, cb = int(parts[0], 0), int(parts[1], 0)
    value = bytes.fromhex(parts[3])
    mask = bytes.fromhex(parts[2]) if parts[2] else b"\xff" * cb
    start = offset if offset >= 0 else len(data) + offset
    window = data[start:start + cb]
    if start < 0 or len(window) < cb or len(value) < cb or len(mask) < cb:
        return False
    return all(window[i] & mask[i] == value[i] for i in range(cb))


@api("GetClassFile", 2)
def GetClassFile(emu, p_name, p_clsid):
    hr, clsid = class_of_file(emu, _wstr(emu, p_name))
    emu.write(p_clsid, clsid)
    return hr


def class_icon(emu, clsid: bytes):
    """The icon a class gives for its iconic presentation: its DefaultIcon value, "path,index" (Microsoft's
    DefaultIcon page), extracted with ExtractIcon. (icon or 0, the path, the index)."""
    from . import com, shell32
    from .other import guid_text

    text = com._default_value(emu, "CLSID\\" + guid_text(clsid) + "\\DefaultIcon")
    if not text:
        return 0, "", 0
    path, _, index = text.rpartition(",")
    if not path:
        path, index = text, "0"
    try:
        number = int(index.strip())
    except ValueError:
        number = 0
    path = path.strip().strip('"')
    icon = shell32.extract_icon(emu, path, number & 0xFFFFFFFF)
    return (icon if icon >= 2 else 0), path, number


def user_type(emu, clsid: bytes) -> Optional[str]:
    """The class's full user type name (OleRegGetUserType with USERCLASSTYPE_FULL), or None when the class has
    none."""
    from . import com
    from .other import guid_text

    return com._default_value(emu, "CLSID\\" + guid_text(clsid)) or None


def _icon_picture(emu, icon: int, label: str, source: str, index: int) -> int:
    return OleMetafilePictFromIconAndLabel(emu, icon, emu.alloc_bytes(label.encode("utf-16-le") + b"\0\0"),
                                           emu.alloc_bytes(source.encode("utf-16-le") + b"\0\0"), index)


@api("OleGetIconOfClass", 3)
def OleGetIconOfClass(emu, p_clsid, p_label, use_type_as_label):
    """A METAFILEPICT of the class's icon (class_icon) and a label (Microsoft's OleGetIconOfClass page): the class's
    user type with use_type_as_label, else the label given. NULL when the class gives no icon."""
    clsid = emu.read(p_clsid, 16)
    icon, source, index = class_icon(emu, clsid)
    if not icon:
        return 0
    label = (user_type(emu, clsid) or "") if use_type_as_label else (_wstr(emu, p_label) if p_label else "")
    return _icon_picture(emu, icon, label, source, index)


@api("OleGetIconOfFile", 2)
def OleGetIconOfFile(emu, p_path, use_file_as_label):
    """A METAFILEPICT of the file's icon and a label (Microsoft's OleGetIconOfFile page). The icon is its class's
    (GetClassFile, then the class's DefaultIcon, class_icon); for a file with no class, or a class with no icon,
    the icon Windows associates with the file (ExtractAssociatedIcon's search, shell32.associated_icon). The label
    is the file's name with use_file_as_label, else its class's user type, and "Document" when the registry has no
    class for it. NULL for a NULL path, and when no icon is found."""
    from . import shell32

    if not p_path:
        return 0
    path = _wstr(emu, p_path)
    hr, clsid = class_of_file(emu, path)
    known = hr == S_OK and clsid != bytes(16)
    icon, source, index = class_icon(emu, clsid) if known else (0, "", 0)
    if not icon:
        icon, source, index = shell32.associated_icon(emu, filesystem.full_path(emu, path), 0)
    if not icon:
        return 0
    if use_file_as_label:
        label = path.replace("/", "\\").rsplit("\\", 1)[-1]
    else:
        label = (user_type(emu, clsid) if known else None) or "Document"
    return _icon_picture(emu, icon, label, source, index)


@api("OleMetafilePictFromIconAndLabel", 4)
def OleMetafilePictFromIconAndLabel(emu, icon, p_label, p_source, index):
    """A moveable HGLOBAL holding a METAFILEPICT (mm, xExt, yExt, hMF): a metafile that draws the icon with the
    label centred under it, as the Win32 documentation describes. NULL without an icon. The extents are the
    drawing's size in HIMETRIC at 96 dots per inch."""
    if not icon:
        return 0
    label = _wstr(emu, p_label) if p_label else ""
    hdc = HANDLERS["CreateMetaFileA"][0](emu, 0)
    size = emu.alloc(8)
    HANDLERS["GetTextExtentPoint32W"][0](emu, hdc, emu.alloc_bytes(label.encode("utf-16-le") + b"\0\0"), len(label),
                                        size)
    text_w, text_h = (emu.u32(size), emu.u32(size + 4)) if label else (0, 0)
    width = max(ICON_SIZE, text_w)
    HANDLERS["DrawIcon"][0](emu, hdc, (width - ICON_SIZE) // 2, 0, icon)
    if label:
        HANDLERS["TextOutW"][0](emu, hdc, (width - text_w) // 2, ICON_SIZE,
                                emu.alloc_bytes(label.encode("utf-16-le")), len(label))
    metafile = HANDLERS["CloseMetaFile"][0](emu, hdc)
    handle = HANDLERS["GlobalAlloc"][0](emu, 0x2, 16)  # GMEM_MOVEABLE
    ptr = HANDLERS["GlobalLock"][0](emu, handle)
    himetric = lambda pixels: pixels * 2540 // 96
    emu.write(ptr, struct.pack("<iiiI", MM_ANISOTROPIC, himetric(width), himetric(ICON_SIZE + text_h), metafile))
    HANDLERS["GlobalUnlock"][0](emu, handle)
    return handle


# ----- the data cache (CreateDataCache) -----------------------------------------------------------------------------
# A cache of an object's pictures by aspect and format. IPersistStorage keeps each one in the object's storage as
# an MS-OLEDS 2.3.4 OLEPresentationStream named "\2OlePres000" onwards.

def _ole(n: int) -> bytes:
    return struct.pack("<IHH", n, 0, 0) + bytes.fromhex("c000000000000046")


INTERFACES.setdefault("IOleCache", _IUNKNOWN + [
    ("Cache", 4), ("Uncache", 2), ("EnumCache", 2), ("InitCache", 2), ("SetData", 4),
])
INTERFACES.setdefault("IOleCache2", INTERFACES["IOleCache"] + [("UpdateCache", 4), ("DiscardCache", 2)])
INTERFACES.setdefault("IPersistStorage", _IUNKNOWN + [
    ("GetClassID", 2), ("IsDirty", 1), ("InitNew", 2), ("Load", 2), ("Save", 3), ("SaveCompleted", 2),
    ("HandsOffStorage", 1),
])
INTERFACES.setdefault("IViewObject2", INTERFACES["IViewObject"] + [("GetExtent", 5)])
INTERFACE_IIDS.setdefault("IOleCache", (_ole(0x11E), "IUnknown"))
INTERFACE_IIDS.setdefault("IOleCache2", (_ole(0x128), "IOleCache"))
INTERFACE_IIDS.setdefault("IViewObject2", (_ole(0x127), "IViewObject"))

CF_METAFILEPICT = 3
TYMED_MFPICT = 0x20
DVASPECT_ICON = 4
OLE_E_BLANK = 0x80040007
STGM_CREATE_EXCLUSIVE = 0x1012  # STGM_CREATE | STGM_SHARE_EXCLUSIVE | STGM_READWRITE
STGM_READ_EXCLUSIVE = 0x10  # STGM_SHARE_EXCLUSIVE | STGM_READ
PRESENTATION_RESERVED2 = 18


def _read_all(emu, stream: int) -> bytes:
    out, buf, got = bytearray(), emu.alloc(4096), emu.alloc(4)
    while True:
        emu.put_u32(got, 0)
        call_method(emu, stream, "IStream", "Read", buf, 4096, got)
        n = emu.u32(got)
        out += emu.read(buf, n)
        if n < 4096:
            return bytes(out)


class DataCache(MapiObject):
    """CreateDataCache's object. Its other interfaces are companion objects sharing its nodes and reference count:
    each node is {"fmt", "aspect", "lindex", "advf", "conn", and once set "width", "height", "bits"}."""

    interface = "IOleCache2"

    def __init__(self, emu, clsid: bytes):
        super().__init__(emu)
        self.clsid, self.nodes, self.storage, self.dirty = clsid, [], 0, False
        self.facets = {name: _CacheFacet(emu, self, name) for name in ("IPersistStorage", "IViewObject2",
                                                                         "IDataObject")}

    def find(self, wanted: bytes):
        if self.supports(wanted):
            return self
        return next((f for name, f in self.facets.items() if f.supports(wanted)), None)

    def QueryInterface(self, emu, iid, p_out):
        found = self.find(emu.read(iid, 16) if iid else b"")
        if found is None:
            return super().QueryInterface(emu, iid, p_out)
        self.refs += 1
        if p_out:
            emu.put_ptr(p_out, found.address)
        return S_OK

    # IOleCache
    def Cache(self, emu, p_fmt, advf, p_conn):
        fmt, _ptd, aspect, lindex, _tymed = emu.unpack(FORMATETC, p_fmt)
        node = next((n for n in self.nodes if n["aspect"] == aspect and n["fmt"] in (fmt, 0)), None)
        if node is None:
            node = {"fmt": fmt, "aspect": aspect, "lindex": lindex, "advf": advf, "conn": len(self.nodes) + 1}
            self.nodes.append(node)
        if p_conn:
            emu.put_u32(p_conn, node["conn"])
        return S_OK

    def Uncache(self, emu, conn):
        before = len(self.nodes)
        self.nodes = [n for n in self.nodes if n["conn"] != conn]
        return S_OK if len(self.nodes) < before else 0x80040069  # OLE_E_NOCONNECTION

    def EnumCache(self, emu, p_out):
        emu.events.append(("not implemented", "IOleCache::EnumCache"))
        return E_NOTIMPL

    def InitCache(self, emu, data_object):
        emu.events.append(("not implemented", "IOleCache::InitCache"))
        return E_NOTIMPL

    def SetData(self, emu, p_fmt, p_medium, release):
        """A metafile picture for a cached aspect: kept as its MS-WMF bytes and METAFILEPICT extents."""
        fmt, _ptd, aspect, _lindex, _tymed = emu.unpack(FORMATETC, p_fmt)
        tymed, handle = emu.unpack(STGMEDIUM, p_medium)[:2]
        node = next((n for n in self.nodes if n["aspect"] == aspect and n["fmt"] in (fmt, 0)), None)
        if node is None:
            return OLE_E_BLANK
        if fmt != CF_METAFILEPICT or tymed != TYMED_MFPICT:
            return DV_E_FORMATETC
        ptr = HANDLERS["GlobalLock"][0](emu, handle)
        _mm, width, height, metafile = struct.unpack("<iiiI", emu.read(ptr, 16))
        HANDLERS["GlobalUnlock"][0](emu, handle)
        size = HANDLERS["GetMetaFileBitsEx"][0](emu, metafile, 0, 0)
        buf = emu.alloc(max(size, 1))
        HANDLERS["GetMetaFileBitsEx"][0](emu, metafile, size, buf)
        node.update(fmt=CF_METAFILEPICT, width=width, height=height, bits=bytes(emu.read(buf, size)))
        self.dirty = True
        return S_OK

    def UpdateCache(self, emu, data_object, flags, reserved):
        emu.events.append(("not implemented", "IOleCache2::UpdateCache"))
        return E_NOTIMPL

    def DiscardCache(self, emu, options):
        return S_OK

    # IPersistStorage, through its facet
    def GetClassID(self, emu, p_clsid):
        emu.write(p_clsid, self.clsid)
        return S_OK

    def IsDirty(self, emu):
        return S_OK if self.dirty else S_FALSE

    def _hold(self, emu, storage: int) -> None:
        if self.storage:
            call_method(emu, self.storage, "IUnknown", "Release")
        self.storage = storage
        if storage:
            call_method(emu, storage, "IUnknown", "AddRef")

    def InitNew(self, emu, storage):
        self._hold(emu, storage)
        return S_OK

    def Load(self, emu, storage):
        """Read back each "\\2OlePres" stream that holds a metafile picture."""
        self._hold(emu, storage)
        out = emu.alloc(4)
        for i in range(999):
            name = emu.alloc_bytes(f"\x02OlePres{i:03d}".encode("utf-16-le") + b"\0\0")
            if call_method(emu, storage, "IStorage", "OpenStream", name, 0, STGM_READ_EXCLUSIVE, 0, out) != S_OK:
                break
            stream = emu.u32(out)
            data = _read_all(emu, stream)
            call_method(emu, stream, "IUnknown", "Release")
            marker, fmt, device = struct.unpack_from("<III", data)
            pos = 12 + (device - 4 if device > 4 else 0)
            aspect, lindex, advf, _r1, width, height, size = struct.unpack_from("<IiIIiiI", data, pos)
            if marker not in (0xFFFFFFFF, 0xFFFFFFFE) or fmt != CF_METAFILEPICT:
                continue
            bits = data[pos + 28:pos + 28 + size]
            self.nodes.append({"fmt": fmt, "aspect": aspect, "lindex": lindex, "advf": advf,
                               "conn": len(self.nodes) + 1, "width": width, "height": height, "bits": bits})
        self.dirty = False
        return S_OK

    def Save(self, emu, storage, same_as_load):
        """Each picture as an OLEPresentationStream: clipboard format, TargetDeviceSize 4 (no target device),
        Aspect, Lindex, Advf, Reserved1, Width, Height, Size, the MS-WMF bytes, and the 18-byte Reserved2 a
        metafile's stream carries."""
        out = emu.alloc(4)
        written = 0
        for node in self.nodes:
            if "bits" not in node:
                continue
            name = emu.alloc_bytes(f"\x02OlePres{written:03d}".encode("utf-16-le") + b"\0\0")
            hr = call_method(emu, storage, "IStorage", "CreateStream", name, STGM_CREATE_EXCLUSIVE, 0, 0, out)
            if hr != S_OK:
                return hr
            stream = emu.u32(out)
            data = struct.pack("<IIIIiIIiiI", 0xFFFFFFFF, node["fmt"], 4, node["aspect"], node["lindex"],
                               node["advf"], 0, node["width"], node["height"], len(node["bits"]))
            data += node["bits"] + bytes(PRESENTATION_RESERVED2)
            call_method(emu, stream, "IStream", "Write", emu.alloc_bytes(data), len(data), 0)
            call_method(emu, stream, "IUnknown", "Release")
            written += 1
        if same_as_load:
            self.dirty = False
        return S_OK

    def SaveCompleted(self, emu, storage):
        if storage:
            self._hold(emu, storage)
        return S_OK

    def HandsOffStorage(self, emu):
        self._hold(emu, 0)
        return S_OK

    # IViewObject2, through its facet
    def _node(self, aspect):
        return next((n for n in self.nodes if n["aspect"] == aspect and "bits" in n), None)

    def Draw(self, emu, aspect, lindex, p_aspect, ptd, hdc_target, hdc, p_bounds, p_wbounds, p_continue, cont):
        node = self._node(aspect)
        if node is None:
            return OLE_E_BLANK
        metafile = HANDLERS["SetMetaFileBitsEx"][0](emu, len(node["bits"]), emu.alloc_bytes(node["bits"]))
        HANDLERS["PlayMetaFile"][0](emu, hdc, metafile)
        return S_OK

    def GetExtent(self, emu, aspect, lindex, ptd, p_size):
        node = self._node(aspect)
        if node is None:
            return OLE_E_BLANK
        emu.write(p_size, struct.pack("<ii", node["width"], node["height"]))
        return S_OK

    # IDataObject, through its facet
    def GetData(self, emu, p_fmt, p_medium):
        fmt, _ptd, aspect, _lindex, tymed = emu.unpack(FORMATETC, p_fmt)
        node = self._node(aspect)
        if node is None:
            return OLE_E_BLANK
        if fmt != CF_METAFILEPICT or not tymed & TYMED_MFPICT:
            return DV_E_FORMATETC
        metafile = HANDLERS["SetMetaFileBitsEx"][0](emu, len(node["bits"]), emu.alloc_bytes(node["bits"]))
        handle = HANDLERS["GlobalAlloc"][0](emu, GMEM_MOVEABLE, 16)
        emu.write(HANDLERS["GlobalLock"][0](emu, handle),
                  struct.pack("<iiiI", MM_ANISOTROPIC, node["width"], node["height"], metafile))
        HANDLERS["GlobalUnlock"][0](emu, handle)
        emu.put(STGMEDIUM, p_medium, TYMED_MFPICT, handle, 0)
        return S_OK

    def QueryGetData(self, emu, p_fmt):
        fmt, _ptd, aspect, _lindex, tymed = emu.unpack(FORMATETC, p_fmt)
        if self._node(aspect) is None:
            return OLE_E_BLANK
        return S_OK if fmt == CF_METAFILEPICT and tymed & TYMED_MFPICT else DV_E_FORMATETC


class _CacheFacet(MapiObject):
    """One of a DataCache's other interfaces: its methods are the cache's, its references the cache's."""

    def __init__(self, emu, cache: DataCache, interface: str):
        self.interface = interface
        super().__init__(emu)
        self.cache = cache

    def QueryInterface(self, emu, iid, p_out):
        return self.cache.QueryInterface(emu, iid, p_out)

    def AddRef(self, emu):
        return self.cache.AddRef(emu)

    def Release(self, emu):
        return self.cache.Release(emu)

    def __getattr__(self, name):
        cache = self.__dict__.get("cache")
        if cache is None or not hasattr(cache, name):
            raise AttributeError(name)
        return getattr(cache, name)


@api("CreateDataCache", 4)
def CreateDataCache(emu, outer, p_clsid, iid, p_out):
    """A new data cache for the class, answering for the interface asked for. Aggregation isn't done here."""
    if outer:
        emu.events.append(("not implemented", "CreateDataCache aggregated"))
        return 0x80040110  # CLASS_E_NOAGGREGATION
    cache = DataCache(emu, bytes(emu.read(p_clsid, 16)) if p_clsid else bytes(16))
    hr = cache.QueryInterface(emu, iid, p_out)
    cache.Release(emu)
    return hr


# ----- the embedding helper (OleCreateEmbeddingHelper) --------------------------------------------------------------

INTERFACES.setdefault("IUnknown", list(_IUNKNOWN))
INTERFACES.setdefault("IOleCacheControl", _IUNKNOWN + [("OnRun", 2), ("OnStop", 1)])
INTERFACE_IIDS.setdefault("IOleCacheControl", (_ole(0x129), "IUnknown"))
INTERFACES.setdefault("IRunnableObject", _IUNKNOWN + [("GetRunningClass", 2), ("Run", 2), ("IsRunning", 1),
                                                      ("LockRunning", 3), ("SetContainedObject", 2)])
INTERFACE_IIDS.setdefault("IRunnableObject", (_ole(0x126), "IUnknown"))
EMBDHLP_INPROC_SERVER, EMBDHLP_DELAYCREATE = 0x1, 0x10000
IID_IUNKNOWN = _ole(0)


class EmbeddingHelper(MapiObject):
    """OLE's default handler aggregating an in-process server, as the Win32 documentation describes
    OleCreateEmbeddingHelper with EMBDHLP_INPROC_SERVER: the cache interfaces (IOleCache, IOleCache2,
    IOleCacheControl) are the helper's own, and every other interface is the server object's, which the class
    factory creates aggregated with the helper as its controlling unknown. The documentation gives the helper "the
    same interface implementations found in the default handler", which includes IRunnableObject (`_Runnable`)."""

    interface = "IUnknown"

    def __init__(self, emu, clsid: bytes, outer: int, factory: int = 0):
        super().__init__(emu)
        self.clsid, self.outer, self.inner, self.factory = clsid, outer, 0, factory
        self.cache = DataCache(emu, clsid)
        self.control = _CacheControl(emu, self)
        self.runnable = _Runnable(emu, self)

    def create(self, emu) -> int:
        """The server object, made through the class factory aggregated with the helper's controlling unknown."""
        out = emu.alloc(4)
        hr = call_method(emu, self.factory, "IClassFactory", "CreateInstance", self.controlling(),
                         emu.alloc_bytes(IID_IUNKNOWN), out)
        if hr == S_OK:
            self.inner = emu.u32(out)
        return hr

    def controlling(self) -> int:
        return self.outer or self.address

    def QueryInterface(self, emu, iid, p_out):
        wanted = emu.read(iid, 16) if iid else b""
        if wanted == IID_IUNKNOWN:
            self.refs += 1
            emu.put_ptr(p_out, self.address)
            return S_OK
        if wanted in (INTERFACE_IIDS["IOleCache"][0], INTERFACE_IIDS["IOleCache2"][0]):
            self.cache.refs += 1
            emu.put_ptr(p_out, self.cache.address)
            return S_OK
        if wanted == INTERFACE_IIDS["IOleCacheControl"][0]:
            self.refs += 1
            emu.put_ptr(p_out, self.control.address)
            return S_OK
        if wanted == INTERFACE_IIDS["IRunnableObject"][0]:
            self.refs += 1
            emu.put_ptr(p_out, self.runnable.address)
            return S_OK
        if self.inner:
            return call_method(emu, self.inner, "IUnknown", "QueryInterface", iid, p_out)
        emu.put_ptr(p_out, 0)
        return 0x80004002  # E_NOINTERFACE


class _CacheControl(MapiObject):
    interface = "IOleCacheControl"

    def __init__(self, emu, helper: EmbeddingHelper):
        super().__init__(emu)
        self.helper = helper

    def QueryInterface(self, emu, iid, p_out):
        return call_method(emu, self.helper.controlling(), "IUnknown", "QueryInterface", iid, p_out)

    def OnRun(self, emu, data_object):
        return S_OK

    def OnStop(self, emu):
        return S_OK


class _Runnable(MapiObject):
    """The helper's IRunnableObject. With EMBDHLP_INPROC_SERVER the server object is in this process, so it is
    running once it exists; EMBDHLP_DELAYCREATE puts off making it "until it is needed (when the helper is put into
    the running state)", which is Run. GetRunningClass gives the class the helper was made for, and LockRunning
    calls CoLockObjectExternal, as the documentation says most implementations do."""

    interface = "IRunnableObject"

    def __init__(self, emu, helper: EmbeddingHelper):
        super().__init__(emu)
        self.helper, self.contained = helper, False

    def QueryInterface(self, emu, iid, p_out):
        return call_method(emu, self.helper.controlling(), "IUnknown", "QueryInterface", iid, p_out)

    def GetRunningClass(self, emu, p_clsid):
        if not p_clsid:
            return E_INVALIDARG
        emu.write(p_clsid, self.helper.clsid)
        return S_OK

    def Run(self, emu, bind_context):
        if self.helper.inner:
            return S_OK
        if not self.helper.factory:
            return E_UNEXPECTED
        return self.helper.create(emu)

    def IsRunning(self, emu):
        return 1 if self.helper.inner else 0

    def LockRunning(self, emu, lock, last_unlock_closes):
        return HANDLERS["CoLockObjectExternal"][0](emu, self.helper.controlling(), lock, last_unlock_closes)

    def SetContainedObject(self, emu, contained):
        self.contained = bool(contained)
        return S_OK


@api("OleCreateEmbeddingHelper", 6)
def OleCreateEmbeddingHelper(emu, p_clsid, outer, flags, factory, iid, p_out):
    """The helper for the class; unless EMBDHLP_DELAYCREATE, the server object is made now through the factory.
    Only the in-process server role is done here."""
    if not flags & EMBDHLP_INPROC_SERVER:
        emu.events.append(("not implemented", "OleCreateEmbeddingHelper as an in-process handler"))
        return E_NOTIMPL
    helper = EmbeddingHelper(emu, bytes(emu.read(p_clsid, 16)), outer, factory)
    if factory and not flags & EMBDHLP_DELAYCREATE:
        hr = helper.create(emu)
        if hr != S_OK:
            emu.put_ptr(p_out, 0)
            return hr
    hr = helper.QueryInterface(emu, iid, p_out)
    helper.Release(emu)
    return hr


# ----- property values (PROPVARIANT, propidlbase.h): 8 bytes of type, then the value -----------------------------

STG_E_INVALIDPARAMETER = 0x80030057
_VT_VECTOR, _VT_BSTR, _VT_LPSTR, _VT_LPWSTR, _VT_CF, _VT_CLSID = 0x1000, 8, 30, 31, 71, 72
_VT_BLOBS = (65, 70)  # VT_BLOB, VT_BLOB_OBJECT: a size, then a pointer
_VT_OBJECTS = (9, 13, 66, 67, 68, 69, 73)  # VT_DISPATCH, VT_UNKNOWN, VT_STREAM to VT_STORED_OBJECT, VT_VERSIONED_STREAM
_VT_PLAIN = (0, 1, 2, 3, 4, 5, 6, 7, 10, 11, 14, 16, 17, 18, 19, 20, 21, 22, 23, 64)  # nothing to free
_VT_SIZES = {2: 2, 3: 4, 4: 4, 5: 8, 6: 8, 7: 8, 10: 4, 11: 2, 16: 1, 17: 1, 18: 2, 19: 4, 20: 8, 21: 8, 64: 8}


@api("PropVariantClear", 1)
def PropVariantClear(emu, p):
    """Free what the value owns and set it to VT_EMPTY, as Microsoft's page and Wine's PropVariantClear have it. A type
    that isn't valid in a PROPVARIANT gives STG_E_INVALIDPARAMETER, and the value is still emptied."""
    from .winapi import HANDLERS

    if not p:
        return 0
    free, size = HANDLERS["CoTaskMemFree"][0], emu.pointer_size
    kind = emu.u16(p)
    base, result = kind & ~_VT_VECTOR, 0

    def release(base: int, at: int) -> bool:
        if base in _VT_PLAIN:
            return True
        if base in (_VT_LPSTR, _VT_LPWSTR, _VT_CLSID):
            free(emu, emu.ptr(at))
        elif base == _VT_BSTR:
            HANDLERS["SysFreeString"][0](emu, emu.ptr(at))
        elif base in _VT_BLOBS:
            free(emu, emu.ptr(at + size))
        elif base == _VT_CF:
            clip = emu.ptr(at)
            if clip:
                free(emu, emu.ptr(clip + 8))
                free(emu, clip)
        elif base in _VT_OBJECTS:
            if emu.ptr(at):
                emu.vcall(emu.ptr(at), 2)
        else:
            return False
        return True

    if kind & _VT_VECTOR:
        count, items = emu.u32(p + 8), emu.ptr(p + 8 + size)
        if base in (_VT_LPSTR, _VT_LPWSTR, _VT_BSTR):
            for i in range(count):
                release(base, items + size * i)
        elif base == 12:  # VT_VARIANT
            for i in range(count):
                PropVariantClear(emu, items + (8 + 2 * size) * i)
        elif base not in _VT_SIZES and base != _VT_CLSID:
            result = STG_E_INVALIDPARAMETER
        if not result:
            free(emu, items)
    elif not release(base, p + 8):
        result = STG_E_INVALIDPARAMETER
    emu.write(p, bytes(8 + 2 * size))
    return result
