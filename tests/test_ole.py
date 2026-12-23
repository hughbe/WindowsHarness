"""OLE's icon pictures, data cache and embedding helper, and the Windows metafiles GDI writes, as ole32.py and
gdi32.py stand in for them. Outlook 97 uses all of them to show an attachment."""

import struct
import uuid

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


def _program_with_icon() -> bytes:
    """A PE32 program whose only resource is one icon group (RT_GROUP_ICON 1), as ExtractIcon counts icons."""
    optional = bytearray(224)
    struct.pack_into("<H", optional, 0, 0x10B)
    struct.pack_into("<IIIHHHHHH", optional, 28, 0x400000, 0x1000, 0x200, 4, 0, 0, 0, 4, 0)
    struct.pack_into("<IIIH", optional, 56, 0x2000, 0x200, 0, 2)
    struct.pack_into("<I", optional, 92, 16)
    struct.pack_into("<II", optional, 96 + 2 * 8, 0x1000, 0x66)  # the resource directory
    section = b".rsrc\0\0\0" + struct.pack("<IIIIIIHHI", 0x200, 0x1000, 0x200, 0x200, 0, 0, 0, 0, 0x40000040)
    headers = bytearray(0x200)
    headers[:2] = b"MZ"
    struct.pack_into("<I", headers, 0x3C, 0x40)
    pe = b"PE\0\0" + struct.pack("<HHIIIHH", 0x14C, 1, 0, 0, 0, 224, 0x0102) + bytes(optional) + section
    headers[0x40:0x40 + len(pe)] = pe

    def directory(ident, target):
        return struct.pack("<IIHHHH", 0, 0, 0, 0, 0, 1) + struct.pack("<II", ident, target)
    rsrc = (directory(14, 0x80000018) + directory(1, 0x80000030) + directory(0x409, 0x48)
            + struct.pack("<IIII", 0x1060, 6, 0, 0) + bytes(8) + b"\0\0\1\0\1\0")
    return bytes(headers) + rsrc.ljust(0x200, b"\0")


def _label_in(emu, handle, text):
    metafile = _picture(emu, handle)[3]
    return text.encode("utf-16-le") in _bits(emu, metafile) or text.encode("cp1252") in _bits(emu, metafile)


def test_a_file_of_a_registered_class_gets_its_class_s_icon_and_user_type():
    """OleGetIconOfFile on a file whose extension names a class (GetClassFile): the class's DefaultIcon, labelled
    with its user type, or with the file's name when asked."""
    from windowsharness import registry

    emu = Emulator()
    mapi.install(emu)
    registry.import_registration(emu, "REGEDIT4\n"
                                 "[HKEY_CLASSES_ROOT\\.rpt]\n@=\"Example.Report\"\n"
                                 "[HKEY_CLASSES_ROOT\\Example.Report\\CLSID]\n"
                                 "@=\"{12345678-0000-0001-C000-000000000095}\"\n"
                                 "[HKEY_CLASSES_ROOT\\CLSID\\{12345678-0000-0001-C000-000000000095}]\n"
                                 "@=\"Example Report\"\n"
                                 "[HKEY_CLASSES_ROOT\\CLSID\\{12345678-0000-0001-C000-000000000095}\\DefaultIcon]\n"
                                 "@=\"C:\\\\PROGRAMS\\\\REPORT.EXE,0\"\n")
    emu.files["C:\\PROGRAMS\\REPORT.EXE"] = bytearray(_program_with_icon())
    emu.files["C:\\MAY.RPT"] = bytearray(b"numbers")
    clsid = emu.alloc(16)
    assert _call(emu, "GetClassFile", _wide(emu, "C:\\MAY.RPT"), clsid) == 0
    assert emu.read(clsid, 16) == uuid.UUID("12345678-0000-0001-C000-000000000095").bytes_le
    by_type = _call(emu, "OleGetIconOfFile", _wide(emu, "C:\\MAY.RPT"), 0)
    assert by_type and _label_in(emu, by_type, "Example Report")
    by_name = _call(emu, "OleGetIconOfFile", _wide(emu, "C:\\MAY.RPT"), 1)
    assert by_name and _label_in(emu, by_name, "MAY.RPT")
    assert _call(emu, "OleGetIconOfFile", 0, 0) == 0


def test_a_file_with_no_class_gets_the_icon_of_the_program_it_opens_with_and_document():
    """OleGetIconOfFile on a file whose type has no class: the icon of the program its extension opens with
    (ExtractAssociatedIcon's search) and the label "Document"; with no program, no picture."""
    from windowsharness import registry

    emu = Emulator()
    mapi.install(emu)
    registry.import_registration(emu, "REGEDIT4\n[HKEY_CLASSES_ROOT\\.txt]\n@=\"txtfile\"\n"
                                 "[HKEY_CLASSES_ROOT\\txtfile\\shell\\open\\command]\n"
                                 "@=\"C:\\\\WINDOWS\\\\NOTEPAD.EXE %1\"\n")
    emu.files["C:\\NOTES.TXT"] = bytearray(b"Some notes.")
    emu.files["C:\\NOTES.ZZZ"] = bytearray(b"Some notes.")
    clsid = emu.alloc(16)
    assert _call(emu, "GetClassFile", _wide(emu, "C:\\NOTES.TXT"), clsid) == ole32.MK_E_INVALIDEXTENSION
    assert _call(emu, "GetClassFile", _wide(emu, "C:\\GONE.TXT"), clsid) == ole32.MK_E_CANTOPENFILE
    assert _call(emu, "OleGetIconOfFile", _wide(emu, "C:\\NOTES.TXT"), 0) == 0  # NOTEPAD.EXE isn't there
    emu.files["C:\\WINDOWS\\NOTEPAD.EXE"] = bytearray(_program_with_icon())
    picture = _call(emu, "OleGetIconOfFile", _wide(emu, "C:\\NOTES.TXT"), 0)
    assert picture and _label_in(emu, picture, "Document")
    assert _call(emu, "OleGetIconOfFile", _wide(emu, "C:\\NOTES.ZZZ"), 0) == 0  # no program for .zzz


def test_a_storage_file_s_class_is_its_root_s():
    from windowsharness import cfb

    emu = Emulator()
    root = cfb.new_root()
    root.clsid = bytes(range(16))
    emu.files["C:\\DOC.STG"] = bytearray(cfb.write(root))
    clsid = emu.alloc(16)
    assert _call(emu, "GetClassFile", _wide(emu, "C:\\DOC.STG"), clsid) == 0
    assert emu.read(clsid, 16) == bytes(range(16))


def test_a_file_type_pattern_names_the_class():
    from windowsharness import registry

    emu = Emulator()
    mapi.install(emu)
    registry.import_registration(emu, "REGEDIT4\n[HKEY_CLASSES_ROOT\\FileType\\"
                                 "{12345678-0000-0001-C000-000000000095}]\n"
                                 "\"0\"=\"0, 4, FFFFFFFF, ABCD1234\"\n\"1\"=\"-4, 4, , FEFEFEFE\"\n")
    emu.files["C:\\A.BIN"] = bytearray(bytes.fromhex("ABCD1234") + b"middle" + bytes.fromhex("FEFEFEFE"))
    emu.files["C:\\B.BIN"] = bytearray(bytes.fromhex("ABCD1234") + b"middle" + bytes.fromhex("FEFEFE00"))
    clsid = emu.alloc(16)
    assert _call(emu, "GetClassFile", _wide(emu, "C:\\A.BIN"), clsid) == 0
    assert _call(emu, "GetClassFile", _wide(emu, "C:\\B.BIN"), clsid) == ole32.MK_E_INVALIDEXTENSION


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


def test_prop_variant_clear_frees_what_the_value_points_to(emu):
    text, clip = _call(emu, "CoTaskMemAlloc", 8), _call(emu, "CoTaskMemAlloc", 8)
    value = emu.alloc_bytes(struct.pack("<HHHHII", 30, 0, 0, 0, text, 0))  # VT_LPSTR
    assert _call(emu, "PropVariantClear", value) == 0 and emu.read(value, 16) == bytes(16)
    value = emu.alloc_bytes(struct.pack("<HHHHII", 65, 0, 0, 0, 8, clip))  # VT_BLOB
    assert _call(emu, "PropVariantClear", value) == 0 and emu.read(value, 16) == bytes(16)
    assert _call(emu, "PropVariantClear", 0) == 0
    value = emu.alloc_bytes(struct.pack("<HHHHII", 0x0FFF, 0, 0, 0, 1, 0))
    assert _call(emu, "PropVariantClear", value) == 0x80030057  # STG_E_INVALIDPARAMETER
