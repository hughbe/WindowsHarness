"""OLE's icon pictures, data cache and embedding helper, and the Windows metafiles GDI writes, as ole32.py and
gdi32.py stand in for them. Outlook 97 uses all of them to show an attachment."""

import struct

import pytest

from windowsharness import gdi32, mapi, ole32, user32
from windowsharness.emu import Emulator
from windowsharness.mapi import MapiObject, call_method, objects
from windowsharness.winapi import HANDLERS

IDI_APPLICATION = 32512
CF_METAFILEPICT, TYMED_MFPICT, DVASPECT_ICON = 3, 0x20, 4


@pytest.fixture
def emu():
    emu = Emulator()
    mapi.install(emu)
    return emu


def _call(emu, name, *args):
    return HANDLERS[name][0](emu, *args)


def _wide(emu, text):
    return emu.alloc_bytes(text.encode("utf-16-le") + b"\0\0")


def _iid(name):
    return mapi.INTERFACE_IIDS[name][0]


def _bits(emu, metafile):
    size = _call(emu, "GetMetaFileBitsEx", metafile, 0, 0)
    buf = emu.alloc(size)
    assert _call(emu, "GetMetaFileBitsEx", metafile, size, buf) == size
    return bytes(emu.read(buf, size))


def _picture(emu, handle):
    ptr = _call(emu, "GlobalLock", handle)
    picture = struct.unpack("<iiiI", emu.read(ptr, 16))
    _call(emu, "GlobalUnlock", handle)
    return picture


def test_a_metafile_dc_s_text_is_written_as_wmf_records(emu):
    """MS-WMF: a META_HEADER (memory metafile, 9 words, version 0x0300, the file's size in words, the largest
    record), a META_TEXTOUT with the string padded to a whole word and then YStart and XStart, and META_EOF."""
    hdc = _call(emu, "CreateMetaFileA", 0)
    _call(emu, "TextOutA", hdc, 4, 36, emu.alloc_bytes(b"Hello"), 5)
    bits = _bits(emu, _call(emu, "CloseMetaFile", hdc))
    textout = struct.pack("<IHh", 9, 0x0521, 5) + b"Hello\0" + struct.pack("<hh", 36, 4)
    eof = struct.pack("<IH", 3, 0)
    words = (18 + len(textout) + len(eof)) // 2
    assert bits == struct.pack("<HHHHHHIH", 1, 9, 0x0300, words, 0, 0, 9, 0) + textout + eof


def test_a_short_buffer_gets_no_metafile_bits(emu):
    hdc = _call(emu, "CreateMetaFileA", 0)
    metafile = _call(emu, "CloseMetaFile", hdc)
    assert _call(emu, "GetMetaFileBitsEx", metafile, 4, emu.alloc(4)) == 0


def test_an_icon_and_label_become_a_metafile_picture(emu):
    """OleMetafilePictFromIconAndLabel: a moveable METAFILEPICT in MM_ANISOTROPIC whose metafile has the label;
    none without an icon."""
    icon = _call(emu, "LoadIconA", 0, IDI_APPLICATION)
    handle = ole32.OleMetafilePictFromIconAndLabel(emu, icon, _wide(emu, "Hello"), 0, 0)
    mm, width, height, metafile = _picture(emu, handle)
    assert mm == 8 and width > 0 and height > 0
    assert b"Hello" in _bits(emu, metafile)
    assert ole32.OleMetafilePictFromIconAndLabel(emu, 0, _wide(emu, "Hello"), 0, 0) == 0


def _storage(emu):
    lock, root = emu.alloc(4), emu.alloc(4)
    assert ole32.CreateILockBytesOnHGlobal(emu, 0, 1, lock) == 0
    assert ole32.StgCreateDocfileOnILockBytes(emu, emu.u32(lock), 0x1012, 0, root) == 0
    return emu.u32(root)


def _cache_with_icon(emu):
    out = emu.alloc(4)
    assert ole32.CreateDataCache(emu, 0, 0, emu.alloc_bytes(_iid("IOleCache")), out) == 0
    cache = emu.u32(out)
    fmt = emu.alloc_bytes(struct.pack("<HxxIIiI", 0, 0, DVASPECT_ICON, -1, 0))
    assert call_method(emu, cache, "IOleCache", "Cache", fmt, 7, emu.alloc(4)) == 0
    icon = _call(emu, "LoadIconA", 0, IDI_APPLICATION)
    picture = ole32.OleMetafilePictFromIconAndLabel(emu, icon, _wide(emu, "Hello"), 0, 0)
    fmt = emu.alloc_bytes(struct.pack("<HxxIIiI", CF_METAFILEPICT, 0, DVASPECT_ICON, -1, TYMED_MFPICT))
    medium = emu.alloc_bytes(struct.pack("<III", TYMED_MFPICT, picture, 0))
    assert call_method(emu, cache, "IOleCache", "SetData", fmt, medium, 0) == 0
    return cache, _picture(emu, picture)


def test_the_data_cache_saves_its_picture_as_an_ole_presentation_stream(emu):
    """MS-OLEDS 2.3.4: "\\2OlePres000" holds the clipboard format (0xFFFFFFFF, CF_METAFILEPICT), TargetDeviceSize
    4, the aspect, lindex, advf, Reserved1, the picture's width and height, the metafile's size and MS-WMF bytes,
    and 18 bytes of Reserved2."""
    cache, (_mm, width, height, metafile) = _cache_with_icon(emu)
    out = emu.alloc(4)
    assert call_method(emu, cache, "IUnknown", "QueryInterface", emu.alloc_bytes(_iid("IPersistStorage")), out) == 0
    persist, storage = emu.u32(out), _storage(emu)
    assert call_method(emu, persist, "IPersistStorage", "InitNew", storage) == 0
    assert call_method(emu, persist, "IPersistStorage", "Save", storage, 1) == 0
    entry = objects(emu)[storage].entry.child("\x02OlePres000")
    bits = _bits(emu, metafile)
    assert bytes(entry.data) == struct.pack("<IIIIiIIiiI", 0xFFFFFFFF, CF_METAFILEPICT, 4, DVASPECT_ICON, -1, 7, 0,
                                            width, height, len(bits)) + bits + bytes(18)


def test_a_data_cache_loads_the_picture_another_saved(emu):
    cache, (_mm, width, height, _metafile) = _cache_with_icon(emu)
    out, storage = emu.alloc(4), _storage(emu)
    call_method(emu, cache, "IUnknown", "QueryInterface", emu.alloc_bytes(_iid("IPersistStorage")), out)
    call_method(emu, emu.u32(out), "IPersistStorage", "Save", storage, 0)
    assert ole32.CreateDataCache(emu, 0, 0, emu.alloc_bytes(_iid("IPersistStorage")), out) == 0
    assert call_method(emu, emu.u32(out), "IPersistStorage", "Load", storage) == 0
    assert call_method(emu, emu.u32(out), "IUnknown", "QueryInterface", emu.alloc_bytes(_iid("IViewObject2")),
                       out) == 0
    size = emu.alloc(8)
    assert call_method(emu, emu.u32(out), "IViewObject2", "GetExtent", DVASPECT_ICON, -1, 0, size) == 0
    assert struct.unpack("<ii", emu.read(size, 8)) == (width, height)


class _Server(MapiObject):
    interface = "IPersistStorage"


class _Factory(MapiObject):
    interface = "IClassFactory"

    def CreateInstance(self, emu, outer, iid, p_out):
        self.outer = outer
        emu.put_u32(p_out, _Server(emu).address)
        return 0


def test_the_embedding_helper_has_its_own_cache_and_the_server_s_other_interfaces(emu):
    """OleCreateEmbeddingHelper as an in-process server, created now: the factory makes the server with the
    helper as its controlling unknown; IOleCache is the helper's, IPersistStorage the server's."""
    factory, out = _Factory(emu), emu.alloc(4)
    assert ole32.OleCreateEmbeddingHelper(emu, emu.alloc_bytes(bytes(16)), 0, 1, factory.address,
                                          emu.alloc_bytes(_iid("IUnknown")), out) == 0
    helper = emu.u32(out)
    assert factory.outer == helper
    call_method(emu, helper, "IUnknown", "QueryInterface", emu.alloc_bytes(_iid("IOleCache")), out)
    assert isinstance(objects(emu)[emu.u32(out)], ole32.DataCache)
    call_method(emu, helper, "IUnknown", "QueryInterface", emu.alloc_bytes(_iid("IPersistStorage")), out)
    assert isinstance(objects(emu)[emu.u32(out)], _Server)


def test_the_embedding_helper_s_in_process_server_is_running_once_made(emu):
    """IRunnableObject on the helper: with EMBDHLP_DELAYCREATE the server object isn't made, so IsRunning is FALSE
    until Run makes it through the factory; GetRunningClass is the helper's class."""
    from windowsharness import mapi, ole32

    made = []

    class _Factory(mapi.MapiObject):
        interface = "IClassFactory"

        def CreateInstance(self, emu, outer, iid, p_out):
            server = _Server(emu, outer)
            made.append(server)
            emu.put_u32(p_out, server.address)
            return 0

        def LockServer(self, emu, lock):
            return 0

    class _Server(mapi.MapiObject):
        interface = "IPersistStorage"

        def __init__(self, emu, outer):
            super().__init__(emu)
            self.outer = outer

    clsid = bytes(range(16))
    p_clsid, out = emu.alloc_bytes(clsid), emu.alloc(4)
    factory = _Factory(emu)
    iid_runnable = emu.alloc_bytes(mapi.INTERFACE_IIDS["IRunnableObject"][0])
    hr = ole32.OleCreateEmbeddingHelper(emu, p_clsid, 0, ole32.EMBDHLP_INPROC_SERVER | ole32.EMBDHLP_DELAYCREATE,
                                        factory.address, iid_runnable, out)
    runnable = emu.u32(out)
    assert hr == 0 and runnable and not made
    assert mapi.call_method(emu, runnable, "IRunnableObject", "IsRunning") == 0
    assert mapi.call_method(emu, runnable, "IRunnableObject", "Run", 0) == 0 and len(made) == 1
    assert mapi.call_method(emu, runnable, "IRunnableObject", "IsRunning") == 1
    assert mapi.call_method(emu, runnable, "IRunnableObject", "GetRunningClass", out) == 0
    assert bytes(emu.read(out, 16)) == clsid


def test_a_class_s_user_type_comes_from_the_registry(emu):
    """OleRegGetUserType: the full name (1) is HKEY_CLASSES_ROOT\\CLSID\\{clsid}'s default value and the short name
    (2) AuxUserType\\2's. A form the class doesn't register gives the lowest-numbered one there is, the full name; a
    class that isn't registered gives REGDB_E_CLASSNOTREG and NULL."""
    from windowsharness import registry

    clsid = bytes.fromhex("f011060000000000c000000000000046")
    key = "CLSID\\{000611F0-0000-0000-C000-000000000046}"
    registry.table(emu)[(0x80000000, key)] = {"": (registry.REG_SZ, b"Recipient\0")}
    registry.table(emu)[(0x80000000, key + "\\AuxUserType\\2")] = {"": (registry.REG_SZ, b"Name\0")}
    p_clsid, p_out = emu.alloc_bytes(clsid), emu.alloc(4)

    def user_type(form, of=p_clsid):
        hr = _call(emu, "OleRegGetUserType", of, form, p_out)
        text = emu.read(emu.u32(p_out), 64).decode("utf-16-le").split("\0")[0] if emu.u32(p_out) else None
        return hr, text

    assert [user_type(form) for form in (1, 2, 3)] == [(0, "Recipient"), (0, "Name"), (0, "Recipient")]
    assert user_type(1, emu.alloc_bytes(bytes(16))) == (0x80040154, None)


def test_a_direct_mode_stream_s_writes_reach_the_backing_as_they_happen(emu):
    """STGM_DIRECT: "each change to a storage or stream element is written as it occurs". Bytes written to a stream
    of a direct-mode storage are in its ILockBytes before the stream is released or committed."""
    from windowsharness import cfb

    lock, root, stream = emu.alloc(4), emu.alloc(4), emu.alloc(4)
    assert ole32.CreateILockBytesOnHGlobal(emu, 0, 1, lock) == 0
    assert ole32.StgCreateDocfileOnILockBytes(emu, emu.u32(lock), 0x1012, 0, root) == 0  # direct, read/write
    assert call_method(emu, emu.u32(root), "IStorage", "CreateStream", _wide(emu, "Notes"), 0x1012, 0, 0,
                       stream) == 0
    text = emu.alloc_bytes(b"written now")
    assert call_method(emu, emu.u32(stream), "IStream", "Write", text, 11, 0) == 0
    tree = cfb.read(objects(emu)[emu.u32(lock)].read_all())
    assert bytes(tree.children["NOTES"].data) == b"written now"


class _Offer(ole32.ClipboardData):
    """A data object of a program's own: each format it offers, rendered from its own data when asked."""

    def __init__(self, emu, data):
        super().__init__(emu)
        self.data, self.asked = data, []

    def _formats(self, emu):
        return list(self.data)

    def GetData(self, emu, p_fmt, p_medium):
        fmt = emu.u16(p_fmt)
        self.asked.append(fmt)
        if fmt not in self.data:
            return ole32.DV_E_FORMATETC
        handle = HANDLERS["GlobalAlloc"][0](emu, 0x42, len(self.data[fmt]))
        emu.write(HANDLERS["GlobalLock"][0](emu, handle), self.data[fmt])
        HANDLERS["GlobalUnlock"][0](emu, handle)
        emu.write(p_medium, struct.pack("<III", ole32.TYMED_HGLOBAL, handle, 0))
        return 0


def test_a_data_object_on_the_clipboard_offers_its_formats_on_the_windows_clipboard(emu):
    """OleSetClipboard empties the Windows clipboard and offers each format the object's EnumFormatEtc gives, so a
    program's menu finds them with IsClipboardFormatAvailable; the data is rendered by GetData only when asked for."""
    _call(emu, "SetClipboardData", 1, 0)
    offer = _Offer(emu, {0xC001: b"\0\0", 0xC004: b"chart"})
    assert _call(emu, "OleSetClipboard", offer.address) == 0
    assert _call(emu, "IsClipboardFormatAvailable", 0xC001) and _call(emu, "IsClipboardFormatAvailable", 0xC004)
    assert not _call(emu, "IsClipboardFormatAvailable", 1) and offer.asked == []
    assert _call(emu, "EnumClipboardFormats", 0) == 0xC001 and _call(emu, "EnumClipboardFormats", 0xC001) == 0xC004
    assert _call(emu, "EnumClipboardFormats", 0xC004) == 0
    handle = _call(emu, "GetClipboardData", 0xC004)
    assert offer.asked == [0xC004]
    assert emu.read(_call(emu, "GlobalLock", handle), 5) == b"chart"


def test_emptying_the_clipboard_takes_a_data_object_off_it(emu):
    """EmptyClipboard ends a data object's ownership: OleGetClipboard then gives the Windows clipboard's formats."""
    offer = _Offer(emu, {0xC001: b"\0\0"})
    _call(emu, "OleSetClipboard", offer.address)
    _call(emu, "EmptyClipboard")
    assert emu.state.get("ole_clipboard") is None and not _call(emu, "IsClipboardFormatAvailable", 0xC001)
