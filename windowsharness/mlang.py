"""A stand-in for MLang (MLANG.DLL), the code page library that comes with Internet Explorer and Windows, for 64-bit
machines: Outlook 2016 creates its CMultiLanguage object to save a message as a .msg file, and no Outlook image has
the 64-bit DLL.

It has the IMultiLanguage2 methods Outlook calls there. The code page and charset tables are those of the 32-bit
MLANG.DLL that the older versions of Outlook run with (mlang_tables.py), and tests/test_mlang.py gives both the same
calls. Text is converted by MultiByteToWideChar and WideCharToMultiByte, as MLANG.DLL does it, except UTF-8, which
MLANG.DLL converts by itself. UTF-7 and the East Asian and Indic encodings (NOT_CONVERTED) aren't modelled, and stop
the run.
"""

from __future__ import annotations

import struct

from .emu import EmuError
from .mlang_tables import CHARSETS, CODE_PAGES, ENUMERATED, LANGUAGES, MIMECONTF_MIME_REGISTRY
from .standin import INTERFACES, StandIn, iid
from .winapi import FAKE_MODULE_INSTALLED_WITH, FAKE_MODULES, HANDLERS, lstrlenW

S_OK, S_FALSE, E_FAIL, E_INVALIDARG = 0, 1, 0x80004005, 0x80070057
CLASS_E_NOAGGREGATION, CLASS_E_CLASSNOTAVAILABLE = 0x80040110, 0x80040111

CLSID_CMULTILANGUAGE = iid("{275C23E2-3747-11D0-9FEA-00AA003F8646}")
COMPONENT = "MLang stand-in"  # what winapi.install_component calls it
UNICODE = 1200
MIMECONTF_MIME_IE4 = 0x10000000

INTERFACES.update({
    "IClassFactory": (iid("{00000001-0000-0000-C000-000000000046}"), "IUnknown", [
        ("CreateInstance", 4), ("LockServer", 2)]),
    "IEnumCodePage": (iid("{275C23E3-3747-11D0-9FEA-00AA003F8646}"), "IUnknown", [
        ("Clone", 2), ("Next", 4), ("Reset", 1), ("Skip", 2)]),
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


def _name(emu, p: int) -> str:
    """The name a BSTR argument gives. MLANG.DLL reads it to its NUL and never looks at the length before it, and
    Outlook 2021 passes a string on its stack that has none."""
    return emu.read(p, 2 * lstrlenW(emu, p)).decode("utf-16-le", "replace") if p else ""


def _put_text(emu, p: int, text: str) -> None:
    """The text and its NUL. What follows them in the structure's array is left as it was. MLang clears the arrays of
    the charsets it reads from the registry; from its own tables it leaves stack contents there, which are zeros here."""
    emu.write(p, (text + "\0").encode("utf-16-le"))


# The code pages with more than one byte to a character, those that detect a text's code page, and Unicode itself. MLANG.DLL converts some of these by
# itself; the others need code page tables that the emulated Windows doesn't have.
NOT_CONVERTED = {932, 936, 949, 950, 1200, 1201, 1361, 10001, 10002, 10003, 10008, 20000, 20002, 51251, 51253, 51256,
                 51932, 51936, 51949, 52936, 65000, *range(50000, 51000), *range(57002, 57012)}
# ISO 8859-1 and 8859-9 text is read as the Windows code page that has their characters and more.
READ_AS = {28591: 1252, 28599: 1254}


def _check_convertible(cp: int) -> None:
    if cp not in CODE_PAGES[MIMECONTF_MIME_REGISTRY] or cp in NOT_CONVERTED:
        raise EmuError("unsupported", f"MLang's conversion of code page {cp} isn't modelled", 0)


def decode_utf8(data: bytes) -> tuple[list[tuple[int, bool]], int]:
    """(the UTF-16 units MLANG.DLL gives for UTF-8, each with whether the length it gives counts the unit when it's the
    first that doesn't fit in the buffer, how many bytes it says it read). It accepts overlong forms,
    surrogates and lead bytes up to 0xFF, and keeps the low 16 bits of a value that isn't from four bytes. A
    continuation byte with no lead byte gives nothing. A lead byte in the middle of a sequence ends it and gives a
    space, and isn't itself read as a lead byte. An ASCII byte there is given, and the sequence goes on after it."""
    units, missing, value, pair, unread = [], 0, 0, False, 0
    for byte in data:
        if byte < 0x80:
            units.append((byte, True))
            unread = 0
        elif byte < 0xC0:
            if missing:
                value = value << 6 | byte & 0x3F
                missing -= 1
                unread += 1
                if not missing:
                    if pair:
                        units += [(0xD7C0 + (value >> 10) & 0xFFFF, True), (0xDC00 | value & 0x3FF, False)]
                    else:
                        units.append((value & 0xFFFF, False))
                    pair, unread = False, 0
        elif missing:
            units.append((0x20, True))
            missing = unread = 0
        else:
            length = next((n for n in range(2, 8) if not byte & 0x80 >> n), 8)
            missing = length - 1
            # After a four-byte sequence that ended early, the next sequence adds to its value and gives a pair too.
            if length == 4 or not pair:
                value = byte & 0x7F >> length
            pair, unread = pair or length == 4, int(length != 4)
    # The bytes of a sequence that isn't complete are left for the next call, up to three, less a four-byte lead.
    return units, len(data) - min(unread, 3)


def _utf8_stream(data: bytes) -> bytes:
    """A stream's UTF-8 as UTF-16. MLANG.DLL converts 2,048 bytes at a time, each time starting with the bytes the last
    time didn't read, which matters only for UTF-8 that isn't valid."""
    out, at, left = [], 0, b""
    while at < len(data):
        end = at + 2048 - len(left)
        part = left + data[at:end]
        units, read = decode_utf8(part)
        out += [unit for unit, _ in units]
        at, left = end, part[read:]
    return struct.pack(f"<{len(out)}H", *out)


def _utf8_length_past(text: str, room: int) -> int:
    """The length MLANG.DLL gives for text whose UTF-8 is longer than the buffer: up to the end of the first character
    that doesn't fit. A high surrogate without a low one is written with the character after it."""
    length = held = 0
    for index, character in enumerate(text):
        size = len(character.encode("utf-8", "surrogatepass"))
        high = 0xD800 <= ord(character) < 0xDC00 and index < len(text) - 1
        if high or size == 4:
            length, held = length + held, 0
            if length > room:
                break
        if high:
            held = size
            continue
        length, held = length + held + size, 0
        if length > room:
            break
    return length


def _to_unicode(emu, cp: int, data: bytes) -> bytes:
    _check_convertible(cp)
    if cp == 65001:
        units, _ = decode_utf8(data)
        return struct.pack(f"<{len(units)}H", *(unit for unit, _ in units))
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


def _put_code_page(emu, source: int, cp: int, p_info: int) -> None:
    """The MIMECPINFO of a code page that this source's table has."""
    flags, family, *texts, gdi = CODE_PAGES[source][cp]
    from_registry = source == MIMECONTF_MIME_REGISTRY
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


class CodePageEnumerator(StandIn):
    """Clone and Skip aren't modelled."""
    interface = "IEnumCodePage"

    def __init__(self, emu, code_pages):
        super().__init__(emu)
        self.code_pages, self.next = code_pages, 0

    def Next(self, emu, count, p_infos, p_fetched):
        """S_FALSE only when there are none left to give, so S_OK for fewer than were asked for."""
        given = self.code_pages[self.next:self.next + count]
        for index, cp in enumerate(given):
            _put_code_page(emu, MIMECONTF_MIME_REGISTRY, cp, p_infos + MIMECPINFO_SIZE * index)
        self.next += len(given)
        if p_fetched:
            emu.put_u32(p_fetched, len(given))
        return S_OK if given else S_FALSE

    def Reset(self, emu):
        self.next = 0
        return S_OK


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

    def GetNumberOfCodePageInfo(self, emu, p_count):
        emu.put_u32(p_count, len(CODE_PAGES[self._source(emu)]))
        return S_OK

    def GetCodePageInfo(self, emu, cp, language, p_info):
        """The names are in English whichever language is asked for, as the DLL is the English one."""
        if cp not in CODE_PAGES[self._source(emu)]:
            return E_FAIL
        _put_code_page(emu, self._source(emu), cp, p_info)
        return S_OK

    def EnumCodePages(self, emu, flags, language, p_out):
        """The code pages whose flags have every one of these. The language changes nothing, as in GetCodePageInfo."""
        if self._source(emu) != MIMECONTF_MIME_REGISTRY:
            raise EmuError("unsupported", "MLang's EnumCodePages from its own tables isn't modelled", 0)
        table = CODE_PAGES[MIMECONTF_MIME_REGISTRY]
        emu.put_ptr(p_out, CodePageEnumerator(emu, [cp for cp in ENUMERATED if table[cp][0] & flags == flags]).address)
        return S_OK

    def GetCharsetInfo(self, emu, charset, p_info):
        found = CHARSETS[self._source(emu)].get(_name(emu, charset).lower())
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
        if cp == 65001:
            units, read = decode_utf8(bytes(emu.read(source, emu.u32(p_count))))
            room = emu.u32(p_room) if out else 0
            text = struct.pack(f"<{len(units)}H", *(unit for unit, _ in units))
            if room:
                emu.write(out, text[:2 * room])
            if room and len(units) > room:
                emu.put_u32(p_room, room + units[room][1])
                return E_FAIL
            emu.put_u32(p_room, len(units))
            emu.put_u32(p_count, read)
            return S_OK
        text = _to_unicode(emu, cp, bytes(emu.read(source, emu.u32(p_count))))
        return S_OK if self._give(emu, text, 2, out, p_room) else E_FAIL

    def ConvertStringFromUnicode(self, emu, p_mode, cp, source, p_count, out, p_room):
        text, replaced = _from_unicode(emu, cp, bytes(emu.read(source, 2 * emu.u32(p_count))))
        room = emu.u32(p_room) if out else 0
        if self._give(emu, text, 1, out, p_room):
            return S_FALSE if replaced else S_OK
        if cp == 65001:
            emu.put_u32(p_room, _utf8_length_past(text.decode("utf-8", "surrogatepass"), room))
            return E_FAIL
        emu.put_u32(p_count, 0)
        return E_FAIL

    @staticmethod
    def _give(emu, text: bytes, unit: int, out: int, p_room: int) -> bool:
        """The text and its length, or the length alone with no buffer or a size of 0. When the buffer is too short,
        the part that fits, a length of 0, and False."""
        room = unit * emu.u32(p_room)
        fits = not out or not room or len(text) <= room
        if out:
            emu.write(out, text[:room])
        emu.put_u32(p_room, len(text) // unit if fits else 0)
        return fits

    def GetLcidFromRfc1766(self, emu, p_lcid, name):
        """S_FALSE when only the language, the name's first two letters, is known."""
        if not p_lcid or not name:
            return E_INVALIDARG
        text = _name(emu, name).lower()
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
        elif source == 65001:
            text = _utf8_stream(data)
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
