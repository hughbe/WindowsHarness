"""A stand-in for MLang (MLANG.DLL), the code page library that comes with Internet Explorer and Windows, for 64-bit
machines: Outlook 2016 creates its CMultiLanguage object to save a message as a .msg file, and no Outlook image has
the 64-bit DLL.

It has the IMultiLanguage2 methods Outlook calls there. The code page and charset tables are those of the 32-bit
MLANG.DLL that the older versions of Outlook run with (mlang_tables.py), and tests/test_mlang.py gives both the same
calls. Text is converted by MultiByteToWideChar and WideCharToMultiByte, as MLANG.DLL does it. UTF-8
that isn't valid, UTF-7 and the East Asian and Indic encodings (NOT_CONVERTED) aren't modelled, and stop the run.
"""

from __future__ import annotations

import struct

from .emu import EmuError
from .mlang_tables import CHARSETS, CODE_PAGES, LANGUAGES, MIMECONTF_MIME_REGISTRY
from .other import read_bstr
from .standin import INTERFACES, StandIn, iid
from .winapi import FAKE_MODULE_INSTALLED_WITH, FAKE_MODULES, HANDLERS

S_OK, S_FALSE, E_FAIL, E_INVALIDARG = 0, 1, 0x80004005, 0x80070057
CLASS_E_NOAGGREGATION, CLASS_E_CLASSNOTAVAILABLE = 0x80040110, 0x80040111

CLSID_CMULTILANGUAGE = iid("{275C23E2-3747-11D0-9FEA-00AA003F8646}")
COMPONENT = "MLang stand-in"  # what winapi.install_component calls it
UNICODE = 1200
MIMECONTF_MIME_IE4 = 0x10000000

INTERFACES.update({
    "IClassFactory": (iid("{00000001-0000-0000-C000-000000000046}"), "IUnknown", [
        ("CreateInstance", 4), ("LockServer", 2)]),
    "IMultiLanguage2": (iid("{DCCFC164-2B38-11D2-B7EC-00C04F8F5D9A}"), "IUnknown", [
        ("GetNumberOfCodePageInfo", 2), ("GetCodePageInfo", 4), ("GetFamilyCodePage", 3), ("EnumCodePages", 4),
        ("GetCharsetInfo", 3), ("IsConvertible", 3), ("ConvertString", 8), ("ConvertStringToUnicode", 7),
        ("ConvertStringFromUnicode", 7), ("ConvertStringReset", 1), ("GetRfc1766FromLcid", 3),
        ("GetLcidFromRfc1766", 3), ("EnumRfc1766", 3), ("GetRfc1766Info", 4), ("CreateConvertCharset", 5),
        ("ConvertStringInIStream", 8), ("ConvertStringToUnicodeEx", 9), ("ConvertStringFromUnicodeEx", 9),
        ("DetectCodepageInIStream", 6), ("DetectInputCodepage", 7), ("ValidateCodePage", 3),
        ("GetCodePageDescription", 5), ("IsCodePageInstallable", 2), ("SetMimeDBSource", 2),
        ("GetNumberOfScripts", 2), ("EnumScripts", 4), ("ValidateCodePageEx", 5),
    ]),
})

# The other interfaces MLang's object has. A program that asks for one is stopped rather than told there is none.
OTHER_INTERFACES = {
    iid("{275C23E1-3747-11D0-9FEA-00AA003F8646}"): "IMultiLanguage",
    iid("{4E5868AB-B157-4623-9ACC-6A1D9CAEBE04}"): "IMultiLanguage3",
    iid("{359F3443-BD4A-11D0-B188-00AA0038C969}"): "IMLangFontLink",
    iid("{DCCFC162-2B38-11D2-B7EC-00C04F8F5D9A}"): "IMLangFontLink2",
    iid("{359F3441-BD4A-11D0-B188-00AA0038C969}"): "IMLangCodePages",
}

# MIMECPINFO: flags, code page, family code page, description, web, header and body charsets, fixed-width and
# proportional fonts, GDI charset. MIMECSETINFO: code page, Internet encoding, charset.
CHARSET_LENGTH = 50
MIMECPINFO = (64, CHARSET_LENGTH, CHARSET_LENGTH, CHARSET_LENGTH, 32, 32)
MIMECPINFO_SIZE = 572


def _put_text(emu, p: int, text: str) -> None:
    """The text and its NUL. What follows them in the structure's array is left as it was. MLang clears the arrays of
    the charsets it reads from the registry; from its own tables it leaves stack contents there, which are zeros here."""
    emu.write(p, (text + "\0").encode("utf-16-le"))


# The code pages with more than one byte to a character, and Unicode itself. MLANG.DLL converts some of these by
# itself; the others need code page tables that the emulated Windows doesn't have.
NOT_CONVERTED = {932, 936, 949, 950, 1200, 1201, 1361, 10001, 10002, 10003, 10008, 20000, 20002, 51932, 51936, 51949,
                 52936, 65000, *range(50000, 51000), *range(57002, 57012)}
# ISO 8859-1 and 8859-9 text is read as the Windows code page that has their characters and more.
READ_AS = {28591: 1252, 28599: 1254}


def _check_convertible(cp: int) -> None:
    if cp not in CODE_PAGES[MIMECONTF_MIME_REGISTRY] or cp in NOT_CONVERTED:
        raise EmuError("unsupported", f"MLang's conversion of code page {cp} isn't modelled", 0)


def _to_unicode(emu, cp: int, data: bytes) -> bytes:
    _check_convertible(cp)
    if cp == 65001:
        try:
            return data.decode("utf-8").encode("utf-16-le")
        except UnicodeDecodeError:
            raise EmuError("unsupported", "MLang's conversion of UTF-8 that isn't valid isn't modelled", 0) from None
    return _convert(emu, "MultiByteToWideChar", READ_AS.get(cp, cp), data, len(data), 2)[0]


def _from_unicode(emu, cp: int, data: bytes):
    """(the text, whether a character the code page lacks was replaced)."""
    _check_convertible(cp)
    if cp == 65001:
        return data.decode("utf-16-le", "surrogatepass").encode("utf-8", "surrogatepass"), False
    used = emu.alloc(4)
    emu.put_u32(used, 0)
    text, _ = _convert(emu, "WideCharToMultiByte", cp, data, len(data) // 2, 1, 0, used)
    return text, bool(emu.u32(used))


def _convert(emu, function: str, cp: int, data: bytes, count: int, unit: int, *rest):
    if not count:
        return b"", 0
    source, convert = emu.alloc_bytes(data), HANDLERS[function][0]
    size = convert(emu, cp, 0, source, count, 0, 0, *rest)
    out = emu.alloc(unit * size)
    convert(emu, cp, 0, source, count, out, size, *rest)
    return bytes(emu.read(out, unit * size)), size


class MultiLanguage(StandIn):
    interface = "IMultiLanguage2"

    def QueryInterface(self, emu, p_iid, p_out):
        name = OTHER_INTERFACES.get(bytes(emu.read(p_iid, 16)))
        if name:
            raise EmuError("unsupported", f"MLang's {name} isn't modelled", 0)
        return super().QueryInterface(emu, p_iid, p_out)

    def _source(self, emu) -> int:
        """Where the tables come from: the registry unless SetMimeDBSource says otherwise. It is one setting for the
        whole process."""
        return emu.state.get("mime_source", MIMECONTF_MIME_REGISTRY)

    def SetMimeDBSource(self, emu, source):
        if source == MIMECONTF_MIME_IE4:
            raise EmuError("unsupported", "MLang's use of Internet Explorer 4's tables isn't modelled", 0)
        if source not in CODE_PAGES:
            return E_INVALIDARG
        emu.state["mime_source"] = source
        return S_OK

    def GetCodePageInfo(self, emu, cp, language, p_info):
        """The names are in English whichever language is asked for, as the DLL is the English one."""
        found = CODE_PAGES[self._source(emu)].get(cp)
        if found is None:
            return E_FAIL
        flags, family, *texts, gdi = found
        from_registry = self._source(emu) == MIMECONTF_MIME_REGISTRY
        if not from_registry:
            emu.write(p_info, bytes(MIMECPINFO_SIZE))
        emu.write(p_info, struct.pack("<3I", flags, cp, family))
        at = p_info + 12
        for text, room in zip(texts, MIMECPINFO):
            if room == CHARSET_LENGTH and from_registry:
                emu.write(at, bytes(2 * room))
            _put_text(emu, at, text)
            at += 2 * room
        emu.write(at, bytes([gdi]))
        return S_OK

    def GetCharsetInfo(self, emu, charset, p_info):
        found = CHARSETS[self._source(emu)].get(read_bstr(emu, charset).lower())
        if found is None:
            return E_FAIL
        cp, encoding, name = found
        emu.write(p_info, struct.pack("<2I", cp, encoding) + bytes(2 * CHARSET_LENGTH))
        _put_text(emu, p_info + 8, name)
        return S_OK

    def IsConvertible(self, emu, source, target):
        """Every code page converts to and from Unicode. MLANG.DLL's answer for two other code pages isn't modelled."""
        if UNICODE not in (source, target):
            raise EmuError("unsupported", f"MLang's IsConvertible from {source} to {target} isn't modelled", 0)
        return S_OK

    def ConvertStringToUnicode(self, emu, p_mode, cp, source, p_count, out, p_room):
        text = _to_unicode(emu, cp, bytes(emu.read(source, emu.u32(p_count))))
        return S_OK if self._give(emu, cp, text, 2, out, p_room) else E_FAIL

    def ConvertStringFromUnicode(self, emu, p_mode, cp, source, p_count, out, p_room):
        text, replaced = _from_unicode(emu, cp, bytes(emu.read(source, 2 * emu.u32(p_count))))
        if self._give(emu, cp, text, 1, out, p_room):
            return S_FALSE if replaced else S_OK
        emu.put_u32(p_count, 0)
        return E_FAIL

    @staticmethod
    def _give(emu, cp: int, text: bytes, unit: int, out: int, p_room: int) -> bool:
        """The text and its length, or the length alone with no buffer or a size of 0. When the buffer is too short,
        the part that fits, a length of 0, and False."""
        room = unit * emu.u32(p_room)
        fits = not out or not room or len(text) <= room
        if not fits and cp == 65001:
            raise EmuError("unsupported", "MLang's conversion of UTF-8 to a buffer that is too short isn't modelled", 0)
        if out:
            emu.write(out, text[:room])
        emu.put_u32(p_room, len(text) // unit if fits else 0)
        return fits

    def GetLcidFromRfc1766(self, emu, p_lcid, name):
        """S_FALSE when only the language, the name's first two letters, is known."""
        if not p_lcid or not name:
            return E_INVALIDARG
        text = read_bstr(emu, name).lower()
        found = LANGUAGES.get(text, LANGUAGES.get(text[:2]))
        if found is None:
            return E_FAIL
        emu.put_u32(p_lcid, found)
        return S_OK if text in LANGUAGES else S_FALSE

    def ConvertStringInIStream(self, emu, p_mode, flags, fallback, source, target, stream_in, stream_out):
        """The rest of one stream, converted and written to the other."""
        if flags or fallback or (source == UNICODE) == (target == UNICODE):
            raise EmuError("unsupported", f"MLang's ConvertStringInIStream from {source} to {target} with flags "
                                          f"{flags:#x} isn't modelled", 0)
        block, count, data = emu.alloc(0x1000), emu.alloc(4), b""
        while True:
            hr = emu.vcall(stream_in, 3, block, 0x1000, count) & 0xFFFFFFFF
            if hr & 0x80000000:
                return hr
            if not emu.u32(count):
                break
            data += bytes(emu.read(block, emu.u32(count)))
        hr = S_OK
        if source == UNICODE:
            text, replaced = _from_unicode(emu, target, data)
            hr = S_FALSE if replaced else S_OK
        else:
            text = _to_unicode(emu, source, data)
        if text:
            written = emu.vcall(stream_out, 4, emu.alloc_bytes(text), len(text), count) & 0xFFFFFFFF
            if written & 0x80000000:
                return written
        return hr


class ClassFactory(StandIn):
    interface = "IClassFactory"

    def CreateInstance(self, emu, outer, p_iid, p_out):
        if outer:
            return CLASS_E_NOAGGREGATION
        made = MultiLanguage(emu)
        hr = made.QueryInterface(emu, p_iid, p_out)
        made.Release(emu)
        return hr

    def LockServer(self, emu, lock):
        return S_OK


def DllGetClassObject(emu, p_clsid, p_iid, p_out):
    if emu.read(p_clsid, 16) != CLSID_CMULTILANGUAGE:
        emu.put_ptr(p_out, 0)
        return CLASS_E_CLASSNOTAVAILABLE
    factory = ClassFactory(emu)
    hr = factory.QueryInterface(emu, p_iid, p_out)
    factory.Release(emu)
    return hr


FAKE_MODULES["MLANG.DLL"] = {"DllGetClassObject": (DllGetClassObject, 3)}
FAKE_MODULE_INSTALLED_WITH["MLANG.DLL"] = COMPONENT


def install(emu) -> None:
    """MLang on this machine: its DLL, and its class in the registry."""
    from . import com, registry
    from .winapi import install_component

    install_component(emu, COMPONENT)
    key = "CLSID\\" + com.guid_text(CLSID_CMULTILANGUAGE)
    registry.import_registration(emu, f"""REGEDIT4

[HKEY_CLASSES_ROOT\\{key}]
@="Multi Language Support"

[HKEY_CLASSES_ROOT\\{key}\\InprocServer32]
@="MLANG.DLL"
"ThreadingModel"="Both"
""")
