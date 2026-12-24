"""The MLang stand-in (mlang.py) against the real 32-bit MLANG.DLL: both get the same calls in the same emulator."""
import itertools
import random
import struct
from string import ascii_lowercase

import pytest

from windowsharness import com, mlang, ole32, other, seh64
from test_messaging import machine
from test_win64 import image
from windowsharness.emu import EmuError, Emulator
from windowsharness.mlang_tables import CHARSETS, CODE_PAGES, LANGUAGES, MIMECONTF_MIME_REGISTRY

NUMBER_OF_CODE_PAGES, GET_CODE_PAGE_INFO, ENUM_CODE_PAGES, GET_CHARSET_INFO, IS_CONVERTIBLE, TO_UNICODE, FROM_UNICODE, LCID_FROM_NAME, IN_STREAM, \
    SET_MIME_SOURCE = 3, 4, 6, 7, 8, 10, 11, 14, 18, 26
IID = mlang.INTERFACES["IMultiLanguage2"][0]


@pytest.fixture(scope="module")
def both():
    emu = machine("2013")
    hr, real = com.create_instance(emu, mlang.CLSID_CMULTILANGUAGE, 0, 1, IID)
    assert hr == 0
    assert emu.module(seh64.module_of(emu, emu.u32(emu.u32(real) + 12))[0]).file_name.upper() == "MLANG.DLL"
    return emu, real, mlang.MultiLanguage(emu).address


def same(both, call):
    """What the call gives, the same from the real DLL and from the stand-in."""
    emu, real, ours = both
    expected, actual = call(emu, real), call(emu, ours)
    assert actual == expected
    return actual


def info(slot, size, *args):
    def call(emu, ml):
        out = emu.alloc_bytes(b"\xCC" * size)
        return emu.vcall(ml, slot, *args, out) & 0xFFFFFFFF, bytes(emu.read(out, size))
    return call


def set_source(source):
    return lambda emu, ml: emu.vcall(ml, SET_MIME_SOURCE, source) & 0xFFFFFFFF


@pytest.fixture(params=sorted(CODE_PAGES), ids=["registry", "latest"])
def source(both, request):
    assert same(both, set_source(request.param)) == 0
    yield request.param
    same(both, set_source(MIMECONTF_MIME_REGISTRY))


def without_leftovers(data):
    """A MIMECPINFO's numbers and texts, and what follows it. From its own tables, and when it enumerates code pages,
    MLANG.DLL leaves whatever was there after a text's NUL, so those bytes aren't compared."""
    texts, at = [], 12
    for room in mlang.MIMECPINFO:
        texts.append(data[at:at + 2 * room].decode("utf-16-le", "replace").split("\0")[0])
        at += 2 * room
    return data[:12], texts, data[at], data[mlang.MIMECPINFO_SIZE:]


def code_page_info(cp):
    def call(emu, ml):
        hr, data = info(GET_CODE_PAGE_INFO, 600, cp, 0)(emu, ml)
        return hr, without_leftovers(data)
    return call


def test_code_page_info(both, source):
    for cp in list(CODE_PAGES[MIMECONTF_MIME_REGISTRY]) + [0, 1, 9999, 12000, 54936]:
        same(both, code_page_info(cp) if source != MIMECONTF_MIME_REGISTRY else info(GET_CODE_PAGE_INFO, 600, cp, 0))
    german = info(GET_CODE_PAGE_INFO, 600, 1252, 0x407)
    assert german(*both[:2])[0] == german(both[0], both[2])[0] == 0


def test_number_of_code_pages(both, source):
    same(both, info(NUMBER_OF_CODE_PAGES, 8))


def test_enumerated_code_pages(both):
    """Every code page for one flag at a time and several together, a few at a time, until none are left."""
    def call(flags, language, count):
        def give(emu, ml):
            p_enum, p_fetched = emu.alloc(4), emu.alloc(4)
            hr, given = emu.vcall(ml, ENUM_CODE_PAGES, flags, language, p_enum) & 0xFFFFFFFF, []
            enumerator = emu.u32(p_enum)
            for reset in (False, True):
                while not given or given[-1][0] == 0:
                    infos = emu.alloc_bytes(b"\0" * mlang.MIMECPINFO_SIZE * count)
                    result = emu.vcall(enumerator, 4, count, infos, p_fetched) & 0xFFFFFFFF
                    data, size = bytes(emu.read(infos, mlang.MIMECPINFO_SIZE * count)), mlang.MIMECPINFO_SIZE
                    given.append((result, emu.u32(p_fetched),
                                  [without_leftovers(data[at:at + size]) for at in range(0, len(data), size)]))
                if not reset:
                    given.append((emu.vcall(enumerator, 5) & 0xFFFFFFFF, None, None))
            return hr, given
        return give

    for flags in [0, 0x3, 0x20001, 0x20003, 0x10000001, 0x707, *(1 << bit for bit in range(32))]:
        same(both, call(flags, 0x400, 50))
    for count in (1, 13, 39, 40):
        same(both, call(0x20001, 0x409, count))


def test_charset_info(both, source):
    known = [name for table in CHARSETS.values() for name in table]
    for name in known + [n.upper() for n in known] + ["", "none-such", "windows-1252 "]:
        same(both, info(GET_CHARSET_INFO, 120, other.alloc_bstr(both[0], name)))


def test_language_names(both, source):
    """Every language of two letters, with and without a country, and names MLang knows only in part or not at all."""
    letters = ["".join(pair) for pair in itertools.product(ascii_lowercase, repeat=2)]
    odd = ["", "e", "-", "EN-US", "en-", "en-us ", "en_us", "enu", "english", "sr-Latn-CS", "i-default", "x-klingon"]

    def call(name):
        def give(emu, ml):
            p_lcid = emu.alloc_bytes(b"\xCC" * 4)
            return emu.vcall(ml, LCID_FROM_NAME, p_lcid, other.alloc_bstr(emu, name)) & 0xFFFFFFFF, emu.u32(p_lcid)
        return give

    for name in [*LANGUAGES, *letters, *(name + "-us" for name in letters), *odd]:
        same(both, call(name))
    for args in ((0, other.alloc_bstr(both[0], "en")), (both[0].alloc(4), 0)):
        assert same(both, lambda emu, ml: emu.vcall(ml, LCID_FROM_NAME, *args) & 0xFFFFFFFF) == mlang.E_INVALIDARG


def test_a_source_that_does_not_exist(both):
    for number in (0, 1, 0x30000000, 0x80000000):
        assert same(both, set_source(number)) == mlang.E_INVALIDARG


def test_every_code_page_converts_to_and_from_unicode(both):
    for cp in (437, 932, 1200, 1252, 50220, 65001, 9999):
        for pair in ((1200, cp), (cp, 1200)):
            assert same(both, lambda emu, ml: emu.vcall(ml, IS_CONVERTIBLE, *pair) & 0xFFFFFFFF) == 0


CONVERTED = [cp for cp in CODE_PAGES[MIMECONTF_MIME_REGISTRY] if cp not in mlang.NOT_CONVERTED]
ROOMS = (None, 0, 2, 3, 0x1000)  # the buffer sizes to convert into, None for no buffer


def convert(slot, cp, data, unit_in, unit_out, room):
    def call(emu, ml):
        mode, count, size = emu.alloc_bytes(bytes(8)), emu.alloc(8), emu.alloc(8)
        out = emu.alloc_bytes(b"\xEE" * 0x6000) if room is not None else 0
        emu.put_u32(count, len(data) // unit_in)
        emu.put_u32(size, room or 0)
        hr = emu.vcall(ml, slot, mode, cp, emu.alloc_bytes(data + b"\0\0"), count, out, size) & 0xFFFFFFFF
        return hr, emu.u32(count), emu.u32(size), bytes(emu.read(out, 0x6000)) if out else None, emu.u32(mode)
    return call


@pytest.mark.parametrize("cp", CONVERTED)
def test_from_unicode(both, cp):
    for text in ("", "abc", "abc é€Ω", "žāĀ—", "漢字 x", "\0a\0", "x😀y", "é" * 700):
        for room in ROOMS:
            same(both, convert(FROM_UNICODE, cp, text.encode("utf-16-le"), 2, 1, room))


@pytest.mark.parametrize("cp", CONVERTED)
def test_to_unicode(both, cp):
    for text in (b"", b"abc", bytes(range(128)) if cp == 65001 else bytes(range(256)), "é€漢".encode(),
                 b"q" * 1500):
        for room in ROOMS:
            same(both, convert(TO_UNICODE, cp, text, 1, 2, room))


def random_utf8(number):
    """Short texts, most of them not valid UTF-8: mostly lead bytes of every length, or mostly continuation bytes."""
    rnd = random.Random(number)
    common = b"Ab\0\x80\xbf\xa9\x82\xac\x9f\x98\xc0\xc2\xc3\xdf\xe0\xe2\xed\xef\xf0\xf4\xf7\xf8\xfb\xfc\xfd\xfe\xff"
    for index in range(1500):
        yield bytes(rnd.randrange(0x80, 0xC0) if index % 2 and rnd.random() < 0.6 else rnd.choice(common)
                    if rnd.random() < 0.8 else rnd.randrange(256) for _ in range(rnd.randrange(1, 14))), rnd.randrange(1, 9)


def test_utf8_that_is_not_valid(both):
    for data, room in random_utf8(1):
        for size in (None, room, 0x1000):
            same(both, convert(TO_UNICODE, 65001, data, 1, 2, size))


def test_unpaired_surrogates_to_utf8(both):
    rnd = random.Random(2)
    for _ in range(600):
        units = [rnd.choice((0x41, 0, 0xE9, 0x7FF, 0x800, 0x20AC, 0xD83D, 0xDBFF, 0xDC00, 0xDE00, 0xFFFF))
                 for _ in range(rnd.randrange(1, 7))]
        for size in (None, rnd.randrange(1, 12), 0x1000):
            same(both, convert(FROM_UNICODE, 65001, struct.pack(f"<{len(units)}H", *units), 2, 1, size))


@pytest.mark.parametrize("source, target, data", [
    (1200, 1252, "Héllo €".encode("utf-16-le")), (1200, 1252, "漢 x".encode("utf-16-le")),
    (1252, 1200, "Héllo €".encode("cp1252")), (1200, 1252, b""), (1252, 1200, b""),
    (1200, 1252, ("é漢" * 5000).encode("utf-16-le")), (1252, 1200, b"\xe9z" * 9000),
    (65001, 1200, b"a\xff\xe9b\xc3"), (65001, 1200, b"\xe2\x82" * 3000), (65001, 1200, b"\xf0\x9f\x98a\xc3\xa9" * 2000),
    (65001, 1200, b"".join(data for data, _ in random_utf8(3))), (65001, 1200, b"\xf0\x9f\x98" * 4000),
    (65001, 1200, "é€漢z".encode() * 1500), (1200, 65001, ("é€漢z" * 1500).encode("utf-16-le")),
])
def test_streams(both, source, target, data):
    def call(emu, ml):
        out = emu.alloc(8)
        streams = []
        for content in (data, b""):
            assert ole32.CreateStreamOnHGlobal(emu, 0, 1, out) == 0
            streams.append(emu.ptr(out))
            if content:
                assert emu.vcall(streams[-1], 4, emu.alloc_bytes(content), len(content), 0) == 0
            assert emu.vcall(streams[-1], 5, 0, 0, 0, 0) == 0
        hr = emu.vcall(ml, IN_STREAM, emu.alloc_bytes(bytes(8)), 0, 0, source, target, *streams) & 0xFFFFFFFF
        where = emu.alloc(8)
        assert emu.vcall(streams[1], 5, 0, 0, 1, where) == 0  # the position it leaves the output at
        end = struct.unpack("<Q", emu.read(where, 8))[0]
        assert emu.vcall(streams[1], 5, 0, 0, 0, 0) == 0
        buffer, count = emu.alloc(0x10000), emu.alloc(8)
        assert emu.vcall(streams[1], 3, buffer, 0x10000, count) in (0, 1)
        return hr, end, bytes(emu.read(buffer, emu.u32(count)))
    assert len(same(both, call)[2]) > 0 or not data


def test_what_is_not_modelled_stops_the_run(both):
    emu, _, ours = both
    out = emu.alloc(16)
    for slot, args in ((3, (out,)), (0, (emu.alloc_bytes(list(mlang.OTHER_INTERFACES)[0]), out)),
                       (IS_CONVERTIBLE, (1252, 1253)), (SET_MIME_SOURCE, (mlang.MIMECONTF_MIME_IE4,))):
        with pytest.raises(EmuError, match="isn't modelled"):
            emu.vcall(ours, slot, *args)
    for cp, data in ((65000, b"a"), (932, b"a"), (1200, b"a\0"), (50220, b"a"), (52936, b"a"), (9999, b"a")):
        with pytest.raises(EmuError, match="isn't modelled"):
            convert(TO_UNICODE, cp, data, 1, 2, 64)(emu, ours)


def test_an_x64_machine_creates_it():
    """CoCreateInstance finds the class through the registry and its DLL's DllGetClassObject."""
    emu = Emulator(data=image(0x140000000, dll=False))
    clsid, iid, out = emu.alloc_bytes(mlang.CLSID_CMULTILANGUAGE), emu.alloc_bytes(IID), emu.alloc(16)
    assert other.CoCreateInstance(emu, clsid, 0, 1, iid, out) == mlang.E_FAIL
    mlang.install(emu)
    assert other.CoCreateInstance(emu, clsid, 0, 1, iid, out) == 0
    assert info(GET_CODE_PAGE_INFO, 600, 1252, 0)(emu, emu.ptr(out))[0] == 0
    assert other.CoCreateInstance(emu, clsid, 1, 1, iid, out) == mlang.CLASS_E_NOAGGREGATION


@pytest.mark.parametrize("before", [bytes(4), b"\x04\0\0\0", b"\xEE" * 4], ids=["zero", "short", "junk"])
@pytest.mark.parametrize("slot, name", [(GET_CHARSET_INFO, "us-ascii"), (LCID_FROM_NAME, "en-gb")])
def test_a_name_ends_at_its_nul(both, slot, name, before):
    """The argument is a BSTR, but MLANG.DLL never reads its length, and Outlook 2021 passes a string on its stack."""
    def call(emu, ml):
        text = emu.alloc_bytes(before + name.encode("utf-16-le") + b"\0\0") + 4
        out = emu.alloc_bytes(b"\xCC" * 0x80)
        args = (out, text) if slot == LCID_FROM_NAME else (text, out)
        return emu.vcall(ml, slot, *args) & 0xFFFFFFFF, bytes(emu.read(out, 0x80))
    assert same(both, call)[0] == 0
