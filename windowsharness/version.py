"""VERSION.DLL: a file's version resource (VS_VERSIONINFO), read from the file itself.

GetFileVersionInfoSize and GetFileVersionInfo find the file in emu.files, or a DLL the run lets the program load
(emu.libraries) by its name, and copy its RT_VERSION resource. VerQueryValue walks the resource's blocks: each is
wLength, wValueLength, wType, a key, then its value and its children, each DWORD-aligned. The 32-bit resource has
UTF-16 keys and values; VerQueryValueA gives its strings in the ANSI code page.
"""

from __future__ import annotations

import os
import struct
from typing import List, Optional, Tuple

from . import filesystem
from .winapi import HANDLERS, api

RT_VERSION = 16
ERROR_FILE_NOT_FOUND, ERROR_RESOURCE_TYPE_NOT_FOUND, ERROR_INSUFFICIENT_BUFFER = 2, 1813, 122


def _file_bytes(emu, path: str) -> Optional[bytes]:
    """The file at `path`, or a DLL of emu.libraries with its name, which GetModuleFileName may give in another
    folder."""
    full = filesystem.full_path(emu, path)
    if full in emu.files:
        return bytes(emu.files[full])
    name = full.rsplit("\\", 1)[-1]
    library = getattr(emu, "libraries", {}).get(name)
    if library is not None and os.path.exists(library):
        with open(library, "rb") as f:
            return f.read()
    return None


def version_resource(data: bytes) -> Optional[bytes]:
    """The first RT_VERSION resource in a PE file, or None."""
    import pefile

    try:
        pe = pefile.PE(data=data, fast_load=True)
        pe.parse_data_directories(directories=[pefile.DIRECTORY_ENTRY["IMAGE_DIRECTORY_ENTRY_RESOURCE"]])
    except pefile.PEFormatError:
        return None
    for kind in getattr(getattr(pe, "DIRECTORY_ENTRY_RESOURCE", None), "entries", []):
        if kind.id != RT_VERSION:
            continue
        for name in kind.directory.entries:
            for language in name.directory.entries:
                entry = language.data.struct
                return pe.get_data(entry.OffsetToData, entry.Size)
    return None


def _resource(emu, p, wide: bool) -> Optional[bytes]:
    from .kernel import _w

    path = (_w(emu, p) or "") if wide else emu.cstr(p).decode("cp1252")
    data = _file_bytes(emu, path)
    if data is None:
        emu.last_error = ERROR_FILE_NOT_FOUND
        return None
    resource = version_resource(data)
    if resource is None:
        emu.last_error = ERROR_RESOURCE_TYPE_NOT_FOUND
    return resource


def _get_size(wide: bool):
    def handler(emu, p_name, p_handle):
        """The size a caller gives GetFileVersionInfo: the resource's, doubled with four bytes more, as Windows
        leaves room after it for VerQueryValueA's ANSI strings. 0 when there's no file or no resource."""
        if p_handle:
            emu.put_u32(p_handle, 0)
        resource = _resource(emu, p_name, wide)
        return 0 if resource is None else len(resource) * 2 + 4
    return handler


def _get_info(wide: bool):
    def handler(emu, p_name, handle, size, p_data):
        resource = _resource(emu, p_name, wide)
        if resource is None:
            return 0
        emu.write(p_data, resource[:size])
        return 1
    return handler


HANDLERS["GetFileVersionInfoSizeA"] = (_get_size(False), 2)
HANDLERS["GetFileVersionInfoSizeW"] = (_get_size(True), 2)
HANDLERS["GetFileVersionInfoA"] = (_get_info(False), 4)
HANDLERS["GetFileVersionInfoW"] = (_get_info(True), 4)


@api("GetFileVersionInfoSizeExW", 3)
def GetFileVersionInfoSizeExW(emu, flags, p_name, p_handle):
    """GetFileVersionInfoSizeW, from Windows Vista on. Its flags choose between a file and its language's .mui file,
    and no file here has one."""
    return HANDLERS["GetFileVersionInfoSizeW"][0](emu, p_name, p_handle)


@api("GetFileVersionInfoExW", 5)
def GetFileVersionInfoExW(emu, flags, p_name, handle, size, p_data):
    """GetFileVersionInfoW, with the flags of GetFileVersionInfoSizeExW."""
    return HANDLERS["GetFileVersionInfoW"][0](emu, p_name, handle, size, p_data)


def _align(n: int) -> int:
    return (n + 3) & ~3


def _blocks(data: bytes, offset: int, end: int) -> List[Tuple[str, int, int, int, int]]:
    """The blocks from `offset` to `end`: (key, start, value offset, value length, wType) each."""
    out = []
    while offset + 6 <= end:
        length, value_length, kind = struct.unpack_from("<HHH", data, offset)
        if length == 0:
            break
        key_end = offset + 6
        while key_end + 1 < len(data) and data[key_end:key_end + 2] != b"\0\0":
            key_end += 2
        key = data[offset + 6:key_end].decode("utf-16-le", "replace")
        value = _align(key_end + 2)
        out.append((key, offset, value, value_length, kind))
        offset = _align(offset + length)
    return out


def find(data: bytes, sub_block: str) -> Optional[Tuple[int, int, int]]:
    """The value of the block `sub_block` names ("\\", "\\VarFileInfo\\Translation",
    "\\StringFileInfo\\040904B0\\FileVersion"): (offset, length, wType). The length is in bytes for binary values
    (wType 0) and in characters, counting the NUL, for text (wType 1)."""
    if len(data) < 6:
        return None
    length, value_length, kind = struct.unpack_from("<HHH", data, 0)
    parts = [part for part in sub_block.split("\\") if part]
    key_end = 6
    while data[key_end:key_end + 2] != b"\0\0":
        key_end += 2
    value = _align(key_end + 2)
    start, size, node_kind = 0, length, kind
    for part in parts:
        children = _align(value + (value_length * 2 if node_kind == 1 else value_length))
        match = next((b for b in _blocks(data, children, start + size) if b[0].upper() == part.upper()), None)
        if match is None:
            return None
        _, start, value, value_length, node_kind = match
        size = struct.unpack_from("<H", data, start)[0]
    return value, value_length, node_kind


def _query(wide: bool):
    def handler(emu, p_block, p_sub, p_out, p_len):
        """A pointer into the block at the value `sub_block` names, and its length (characters for text). For
        VerQueryValueA a text value is converted to the ANSI code page in memory of its own."""
        from .kernel import _w

        sub = (_w(emu, p_sub) or "") if wide else emu.cstr(p_sub).decode("cp1252")
        total = struct.unpack("<H", emu.read(p_block, 2))[0]
        data = bytes(emu.read(p_block, total))
        found = find(data, sub or "\\")
        if found is None:
            emu.put_ptr(p_out, 0)
            if p_len:
                emu.put_u32(p_len, 0)
            return 0
        offset, length, kind = found
        address = p_block + offset
        if kind == 1 and not wide:
            text = data[offset:offset + 2 * length].decode("utf-16-le", "replace").rstrip("\0")
            address = emu.alloc_bytes(text.encode("cp1252", "replace") + b"\0")
        emu.put_ptr(p_out, address)
        if p_len:
            emu.put_u32(p_len, length)
        return 1
    return handler


HANDLERS["VerQueryValueA"] = (_query(False), 4)
HANDLERS["VerQueryValueW"] = (_query(True), 4)
