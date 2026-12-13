"""MAPI32's utility calls that are not about profiles, sessions or stores: streams on files, and the
property-value helpers. Each is by ordinal, as MAPI32.DLL exports them."""

from __future__ import annotations

import struct

from . import filesystem, rtfcomp
from .mapi import MAPI_E_NOT_FOUND, S_OK, _mapi, call_method, read_prop
from .mapistore import MAPI_MODIFY, Stream
from .ole32 import ByteStream

STGM_WRITE, STGM_READWRITE, STGM_CREATE, STGM_DELETEONRELEASE = 0x1, 0x2, 0x1000, 0x04000000
SOF_UNIQUEFILENAME = 0x80000000
MAPI_E_NO_ACCESS = 0x80070005
MAPI_E_INVALID_PARAMETER = 0x80070057
MAPI_E_CORRUPT_DATA = 0x8004011B
STORE_UNCOMPRESSED_RTF = 0x8000


class FileStream(Stream):
    """IStream over an emulated file. It shares the file's bytes, so a write is seen by the file system at once,
    as Windows' file-backed streams are. STGM_DELETEONRELEASE removes the file on the last Release."""

    def __init__(self, emu, path: str, writable: bool, delete_on_release: bool):
        data = emu.files.get(path)
        if not isinstance(data, bytearray):
            data = emu.files[path] = bytearray(data or b"")
        super().__init__(emu, None, 0, b"", writable)
        self.data, self.path, self.delete_on_release = data, path, delete_on_release

    def Clone(self, emu, p_out):
        other = FileStream(emu, self.path, self.writable, False)
        other.pos = self.pos
        emu.put_u32(p_out, other.address)
        return S_OK

    def Release(self, emu):
        self.refs -= 1
        if self.refs <= 0 and self.delete_on_release:
            emu.files.pop(self.path, None)
            self.delete_on_release = False
        return max(self.refs, 0)


def _ansi(emu, p) -> str:
    return emu.cstr(p).decode("cp1252") if p else ""


def open_stream_on_file(emu, flags: int, name: str, prefix: str):
    """OpenStreamOnFile's work: (HRESULT, FileStream or None)."""
    if flags & SOF_UNIQUEFILENAME:
        folder = name or filesystem.temp_directory(emu)
        n = emu.state.get("sof_counter", 0)
        while True:
            n += 1
            path = filesystem.full_path(emu, f"{folder.rstrip(chr(92))}\\{prefix[:3] or 'SOF'}{n:X}.TMP")
            if path not in emu.files:
                break
        emu.state["sof_counter"] = n
        flags |= STGM_CREATE
    else:
        if not name:
            return MAPI_E_INVALID_PARAMETER, None
        path = filesystem.full_path(emu, name)
    if not filesystem.is_dir(emu, filesystem.parent(path)):
        return MAPI_E_NOT_FOUND, None
    if flags & STGM_CREATE:
        if filesystem.attributes(emu, path) & 1 and path in emu.files:  # FILE_ATTRIBUTE_READONLY
            return MAPI_E_NO_ACCESS, None
        emu.files[path] = bytearray()
    elif path not in emu.files:
        return MAPI_E_NOT_FOUND, None
    writable = bool(flags & (STGM_WRITE | STGM_READWRITE))
    return S_OK, FileStream(emu, path, writable, bool(flags & STGM_DELETEONRELEASE))


@_mapi(147, 6)
def OpenStreamOnFile(emu, alloc, free, flags, p_name, p_prefix, p_out):
    name, prefix = _ansi(emu, p_name), _ansi(emu, p_prefix)
    hr, stream = open_stream_on_file(emu, flags, name, prefix)
    emu.events.append(("OpenStreamOnFile", name, hex(flags), hex(hr)))
    emu.put_u32(p_out, stream.address if stream else 0)
    return hr


# ----- compressed RTF ---------------------------------------------------------------------------------------------


def _read_all(emu, p_stream) -> bytes:
    """Everything from the stream's position to its end, read as a program would, in blocks."""
    out, block, got = bytearray(), emu.alloc(4096), emu.alloc(4)
    while True:
        emu.put_u32(got, 0)
        call_method(emu, p_stream, "IStream", "Read", block, 4096, got)
        n = emu.u32(got)
        out += emu.read(block, n) if n else b""
        if n < 4096:
            return bytes(out)


class RtfStream(ByteStream):
    """WrapCompressedRTFStream's stream: the RTF itself, over a stream that holds it compressed. Read, it
    decompresses what the compressed stream holds from its position on. With MAPI_MODIFY, Commit (and the last
    Release, if nothing was committed since the last change) compresses what was written into the compressed
    stream at its position, as LZFu or, with STORE_UNCOMPRESSED_RTF, as "MELA". It holds the compressed stream
    until its last Release."""

    def __init__(self, emu, p_compressed: int, flags: int):
        super().__init__(emu, bool(flags & MAPI_MODIFY))
        self.p_compressed, self.flags = p_compressed, flags
        self.data = bytearray() if self.writable else None
        self.dirty = False
        call_method(emu, p_compressed, "IStream", "AddRef")

    def _get(self) -> bytearray:
        if self.data is None:
            raw = _read_all(self.emu, self.p_compressed)
            try:
                self.data = bytearray(rtfcomp.decompress(raw)) if raw else bytearray()
            except rtfcomp.RtfError:
                self.emu.events.append(("WrapCompressedRTFStream", "corrupt", len(raw)))
                self.data = bytearray()
        return self.data

    def _set(self, data: bytearray) -> None:
        self.data = data

    def _changed(self) -> None:
        self.dirty = True

    def Commit(self, emu, flags):
        if self.writable and self.dirty:
            rtf = bytes(self._get())
            packed = rtfcomp.store_uncompressed(rtf) if self.flags & STORE_UNCOMPRESSED_RTF else rtfcomp.compress(rtf)
            block, written = emu.alloc_bytes(packed), emu.alloc(4)
            hr = call_method(emu, self.p_compressed, "IStream", "Write", block, len(packed), written)
            if hr & 0x80000000:
                return hr
            self.dirty = False
            return call_method(emu, self.p_compressed, "IStream", "Commit", flags)
        return S_OK

    def Release(self, emu):
        self.refs -= 1
        if self.refs == 0:
            self.Commit(emu, 0)
            call_method(emu, self.p_compressed, "IStream", "Release")
        return max(self.refs, 0)


@_mapi(185, 3)
def WrapCompressedRTFStream(emu, p_compressed, flags, p_out):
    if not p_compressed or not p_out:
        return MAPI_E_INVALID_PARAMETER
    stream = RtfStream(emu, p_compressed, flags)
    emu.events.append(("WrapCompressedRTFStream", hex(flags)))
    emu.put_u32(p_out, stream.address)
    return S_OK


RTF_SYNC_RTF_CHANGED, RTF_SYNC_BODY_CHANGED = 0x1, 0x2
PR_BODY_A, PR_RTF_COMPRESSED, PR_RTF_IN_SYNC = 0x1000001E, 0x10090102, 0x0E1F000B


def _get_one(emu, obj, tag):
    from .mapi import HrGetOneProp

    out = emu.alloc(4)
    if HrGetOneProp(emu, obj, tag, out) != S_OK:
        return None
    return read_prop(emu, emu.u32(out))[1]


def _set(emu, obj, values) -> int:
    from .mapi import write_prop

    array = emu.alloc(16 * len(values))
    for i, (tag, value) in enumerate(values.items()):
        write_prop(emu, array + 16 * i, tag, value)
    return emu.call(emu.u32(emu.u32(obj) + 0x20), obj, len(values), array, 0)  # IMAPIProp::SetProps


@_mapi(183, 3)
def RTFSync(emu, p_message, flags, p_updated):
    """Bring a message's plain text and its RTF into step, through its own IMAPIProp methods, without saving it.
    RTF_SYNC_RTF_CHANGED: PR_BODY becomes the RTF's text. RTF_SYNC_BODY_CHANGED: PR_RTF_COMPRESSED becomes the
    text written as RTF. Either sets PR_RTF_IN_SYNC; *pfMessageUpdated says whether anything was set. [Inferred:
    the RTF MAPI writes from plain text is rtf.py's one-font form.]"""
    from . import rtf

    updated = False
    if flags & RTF_SYNC_RTF_CHANGED:
        packed = _get_one(emu, p_message, PR_RTF_COMPRESSED)
        if packed:
            try:
                text = rtf.to_text(rtfcomp.decompress(bytes(packed)))
            except rtfcomp.RtfError:
                return MAPI_E_CORRUPT_DATA
            body = text.replace(b"\r", b"\r\n").decode("cp1252")
            if _get_one(emu, p_message, PR_BODY_A) != body:
                _set(emu, p_message, {PR_BODY_A: body, PR_RTF_IN_SYNC: 1})
                updated = True
    elif flags & RTF_SYNC_BODY_CHANGED:
        body = _get_one(emu, p_message, PR_BODY_A)
        if body is not None:
            text = body.encode("cp1252", "replace").replace(b"\r\n", b"\r")
            _set(emu, p_message, {PR_RTF_COMPRESSED: rtfcomp.compress(rtf.from_text(text)), PR_RTF_IN_SYNC: 1})
            updated = True
    if p_updated:
        emu.put_u32(p_updated, int(updated))
    emu.events.append(("RTFSync", hex(flags), updated))
    return S_OK


# ----- property values --------------------------------------------------------------------------------------------


@_mapi(173, 3)
def LpValFindProp(emu, tag, count, p_props):
    """The first value in the array whose property ID is `tag`'s, whatever its type."""
    for i in range(count):
        if emu.u32(p_props + 16 * i) >> 16 == tag >> 16:
            return p_props + 16 * i
    return 0
