"""Programs' memory images, moved to where they are mapped, kept in files that every process maps.

A process that starts Outlook 2024 maps 340 MB of DLLs. Building each image in memory costs that twice, once for the
image that every emulator of the process starts from and once for the emulator's own memory, and each process pays it
again. An image kept in a file is mapped instead: the memory of a page is shared by every process that reads it, macOS
can drop it and read it again, and a process has a page of its own only once it writes to it.

The files are in `.cache/images` (or WINDOWSHARNESS_IMAGES), named after the file each was made from and its address. An
image is made in memory, as without this module, when it is small, when it doesn't come from a file, or when there is
too little room on the disk. The files used longest ago are deleted once they take more than LIMIT; a process that maps
one keeps it until it ends."""

from __future__ import annotations

import ctypes
import hashlib
import mmap
import os
import struct
import tempfile
import time
import weakref
from typing import Optional, Tuple

from .binary import CACHE_DIR

FOLDER = os.environ.get("WINDOWSHARNESS_IMAGES", os.path.join(CACHE_DIR, "images"))
FORMAT = 1  # part of each file's name: a change to what an image holds needs a new number
SMALLEST = 1 << 16  # smaller images aren't worth a file
LIMIT = 2 << 30  # what the files may take in all
SPARE = 4 << 30  # what the disk has to have free after a file is written
_END = struct.Struct("<8sQ")  # after the image, padded to whole pages of the host: MAGIC and the image's length
MAGIC = b"IMAGE\0\0\1"

_libc = ctypes.CDLL(None, use_errno=True)
_libc.mmap.restype = ctypes.c_void_p
_libc.mmap.argtypes = (ctypes.c_void_p, ctypes.c_size_t, ctypes.c_int, ctypes.c_int, ctypes.c_int, ctypes.c_longlong)
_libc.munmap.argtypes = (ctypes.c_void_p, ctypes.c_size_t)


def _pages(size: int) -> int:
    return -(-size // mmap.PAGESIZE) * mmap.PAGESIZE


class Mapping:
    """The first `size` bytes of a file, mapped privately: a write makes this process a copy of the page, and the file
    never changes. Python's own mmap objects keep a file descriptor each, of which macOS gives a process 256."""

    checkpoint_opaque = True

    def __init__(self, descriptor: int, size: int, writable: bool) -> None:
        protection = mmap.PROT_READ | (mmap.PROT_WRITE if writable else 0)
        address = _libc.mmap(None, size, protection, mmap.MAP_PRIVATE, descriptor, 0)
        if address == ctypes.c_void_p(-1).value:
            raise OSError(ctypes.get_errno(), "an image can't be mapped")
        self.address = address
        weakref.finalize(self, _libc.munmap, address, size).atexit = False


class _Image:
    """An image to read, as the bytes object that it stands in for is read: its length, its slices, and find()."""

    checkpoint_opaque = True  # it never changes

    def __getitem__(self, key):
        found = super().__getitem__(key)
        return found if isinstance(key, slice) else found[0]

    def find(self, piece: bytes, start: int = 0, end: Optional[int] = None) -> int:
        start, end, _ = slice(start, end).indices(len(self))
        overlap = max(len(piece) - 1, 0)
        for at in range(start, max(end, start + 1), 1 << 20):
            found = self[at:min(at + (1 << 20) + overlap, end)].find(piece)
            if found >= 0:
                return at + found
        return -1

    def private(self, size: int) -> Optional[Mapping]:
        """`size` bytes of the image for a program to run in and write to, or None if its file is gone or shorter."""
        try:
            descriptor = os.open(self.path, os.O_RDONLY)
        except OSError:
            return None
        try:
            return Mapping(descriptor, size, True) if _pages(size) <= self.room else None
        except OSError:
            return None
        finally:
            os.close(descriptor)


def _path(identity: Tuple[int, ...], base: Optional[int]) -> str:
    return os.path.join(FOLDER, hashlib.sha1(repr((FORMAT, identity, base)).encode()).hexdigest() + ".image")


def find(identity: Tuple[int, ...], base: Optional[int]) -> Optional[_Image]:
    """The image kept for the file with this identity (emu.host_file), at `base` or its own address, if there is one."""
    path = _path(identity, base)
    try:
        descriptor = os.open(path, os.O_RDONLY)
    except OSError:
        return None
    try:
        status = os.fstat(descriptor)
        room = status.st_size - _END.size
        if room <= 0 or room % mmap.PAGESIZE:
            return None
        magic, length = _END.unpack(os.pread(descriptor, _END.size, room))
        if magic != MAGIC or not 0 < length <= room:
            return None
        mapping = Mapping(descriptor, length, False)
        if time.time() - status.st_mtime > 3600:
            os.utime(path)  # used lately (_make_room)
    except OSError:
        return None
    finally:
        os.close(descriptor)
    image = type("Image", (_Image, ctypes.c_char * length), {}).from_address(mapping.address)
    image.mapping, image.path, image.room = mapping, path, room
    return image


def keep(identity: Tuple[int, ...], base: Optional[int], image: bytes, size: int) -> Optional[_Image]:
    """Write an image that takes `size` bytes of a program's memory to its file, and give it back mapped from there.
    None if it is too small, or there isn't room for it, or it can't be written."""
    if len(image) < SMALLEST:
        return None
    room = _pages(max(len(image), size))
    temporary = None
    try:
        os.makedirs(FOLDER, exist_ok=True)
        if not _make_room(room):
            return None
        descriptor, temporary = tempfile.mkstemp(dir=FOLDER, prefix="new-")
        with os.fdopen(descriptor, "wb") as f:
            f.write(image)
            f.write(bytes(room - len(image)) + _END.pack(MAGIC, len(image)))
            f.flush()
            os.fsync(f.fileno())
        os.replace(temporary, _path(identity, base))  # whole, even when another process writes it at the same time
        temporary = None
    except OSError:
        return None
    finally:
        if temporary is not None:
            os.unlink(temporary)
    return find(identity, base)


def _make_room(size: int) -> bool:
    """Delete the files used longest ago until `size` more bytes fit in LIMIT, and say whether the disk has the room."""
    kept = []
    with os.scandir(FOLDER) as entries:
        for entry in entries:
            try:
                status = entry.stat()
            except FileNotFoundError:  # another process has just deleted it
                continue
            if entry.name.startswith("new-") and time.time() - status.st_mtime < 3600:
                continue  # being written
            kept.append((status.st_mtime, status.st_size, entry.path))
    total = size + sum(length for _, length, _ in kept)
    for _, length, path in sorted(kept):
        if total <= LIMIT:
            break
        try:
            os.unlink(path)
        except FileNotFoundError:
            pass
        total -= length
    disk = os.statvfs(FOLDER)
    return total <= LIMIT and disk.f_bavail * disk.f_frsize >= size + SPARE
