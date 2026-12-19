"""MAPI32's own calls and the session's address book, as mapi.py and mapiutil.py stand in for them."""

import os
import struct

import pytest

from windowsharness import mapi, mapiutil, ole32, rtfcomp
from windowsharness.emu import Emulator

PR_DISPLAY_NAME, PR_ADDRTYPE, PR_EMAIL_ADDRESS, PR_ENTRYID = 0x3001001E, 0x3002001E, 0x3003001E, 0x0FFF0102
PR_RECIPIENT_TYPE = 0x0C150003


@pytest.fixture
def emu():
    emu = Emulator()
    mapi.install(emu)
    return emu


def hglobal_stream(emu):
    out = emu.alloc(4)
    assert ole32.CreateStreamOnHGlobal(emu, 0, 1, out) == 0
    return mapi.objects(emu)[emu.u32(out)]


def wrap(emu, stream, flags):
    out = emu.alloc(4)
    assert mapiutil.WrapCompressedRTFStream(emu, stream.address, flags, out) == 0
    return mapi.objects(emu)[emu.u32(out)]


def test_rtf_written_through_the_wrapper_is_compressed_on_commit_and_read_back(emu):
    """With MAPI_MODIFY, what is written reaches the compressed stream as LZFu when the wrapper is committed (or
    "MELA" with STORE_UNCOMPRESSED_RTF); read through a new wrapper, it is the RTF again."""
    document = b"{\\rtf1\\ansi Hello hello hello}"
    for flags, kind in ((mapiutil.MAPI_MODIFY, b"LZFu"), (mapiutil.MAPI_MODIFY | mapiutil.STORE_UNCOMPRESSED_RTF,
                                                          b"MELA")):
        compressed = hglobal_stream(emu)
        writer = wrap(emu, compressed, flags)
        assert compressed.refs == 2  # the wrapper holds it
        writer.Write(emu, emu.alloc_bytes(document), len(document), 0)
        assert compressed._get() == b""  # nothing until Commit
        assert writer.Commit(emu, 0) == 0
        packed = bytes(compressed._get())
        assert packed[8:12] == kind and rtfcomp.decompress(packed) == document
        writer.Release(emu)
        assert compressed.refs == 1
        compressed.pos = 0
        reader = wrap(emu, compressed, 0)
        buf, got = emu.alloc(100), emu.alloc(4)
        reader.Read(emu, buf, 100, got)
        assert emu.read(buf, emu.u32(got)) == document
        assert reader.Write(emu, buf, 1, 0) != 0  # read-only


def address_list(emu, *names):
    """An ADRLIST of unresolved To recipients, as a client builds one from typed names."""
    return mapi.write_adrlist(emu, [{PR_DISPLAY_NAME: name, PR_RECIPIENT_TYPE: 1} for name in names])


@pytest.fixture
def book(emu):
    emu.state["address_entries"] = {
        b"EID:kim": {PR_DISPLAY_NAME: "Kim Ellis", PR_ADDRTYPE: "SMTP", PR_EMAIL_ADDRESS: "kim@example.com"},
        b"EID:kit": {PR_DISPLAY_NAME: "Kit Ellis", PR_ADDRTYPE: "SMTP", PR_EMAIL_ADDRESS: "kit@example.com"},
    }
    return mapi.AddrBook(emu)


def test_a_name_that_starts_one_entry_resolves_and_keeps_its_recipient_type(emu, book):
    adrlist = address_list(emu, "Kim", "kit@example.com")
    assert book.ResolveName(emu, 0, 0, 0, adrlist) == 0
    kim, kit = mapi.read_adrlist(emu, adrlist)
    assert (kim[PR_ENTRYID], kim[PR_DISPLAY_NAME], kim[PR_RECIPIENT_TYPE]) == (b"EID:kim", "Kim Ellis", 1)
    assert kim[0x300B0102] == b"SMTP:KIM@EXAMPLE.COM\0"  # PR_SEARCH_KEY
    # An Internet address isn't matched to the entry with it: it becomes an SMTP one-off, as on real MAPI32
    assert (kit[PR_ADDRTYPE], kit[PR_EMAIL_ADDRESS]) == ("SMTP", "kit@example.com")
    assert kit[PR_ENTRYID][4:20] == bytes.fromhex("812b1fa4bea310199d6e00dd010f5402")


def test_each_word_of_a_name_starts_a_different_word_of_the_display_name(emu, book):
    """The Personal Address Book's rule on real MAPI32: words are runs of letters and digits, any order, case
    ignored; a part of a word that doesn't start it, or one display word used twice, doesn't match."""
    for name, entry in (("ellis kim", b"EID:kim"), ("E Kim", b"EID:kim"), ("Kit-E", b"EID:kit")):
        adrlist = address_list(emu, name)
        assert book.ResolveName(emu, 0, 0, 0, adrlist) == 0
        assert mapi.read_adrlist(emu, adrlist)[0][PR_ENTRYID] == entry
    for name in ("llis", "Kim Kim", "Kim Ellis Kim"):
        assert book.ResolveName(emu, 0, 0, 0, address_list(emu, name)) == mapi.MAPI_E_NOT_FOUND


def test_the_one_off_form_makes_a_one_off(emu, book):
    adrlist = address_list(emu, "[SMTP:pat@example.com]")
    assert book.ResolveName(emu, 0, 0, 0, adrlist) == 0
    (pat,) = mapi.read_adrlist(emu, adrlist)
    assert (pat[PR_DISPLAY_NAME], pat[PR_ADDRTYPE], pat[PR_EMAIL_ADDRESS]) == ("pat@example.com", "SMTP",
                                                                              "pat@example.com")
    assert pat[PR_ENTRYID][4:20] == bytes.fromhex("812b1fa4bea310199d6e00dd010f5402")  # MAPI_ONE_OFF_UID


def test_ambiguous_and_unknown_names(emu, book):
    """Two matches leave a name ambiguous, none unresolved; with MAPI_DIALOG the user is asked (Check Names), and
    emu.state["check_names"] is their choice."""
    assert book.ResolveName(emu, 0, 0, 0, address_list(emu, "Ellis")) == mapi.MAPI_E_AMBIGUOUS_RECIP
    assert book.ResolveName(emu, 0, 0, 0, address_list(emu, "Nobody")) == mapi.MAPI_E_NOT_FOUND
    assert book.ResolveName(emu, 0, mapi.MAPI_DIALOG, 0, address_list(emu, "Ellis")) == mapi.MAPI_E_USER_CANCEL
    emu.state["check_names"] = {"Ellis": b"EID:kit"}
    adrlist = address_list(emu, "Ellis")
    assert book.ResolveName(emu, 0, mapi.MAPI_DIALOG, 0, adrlist) == 0
    assert mapi.read_adrlist(emu, adrlist)[0][PR_ENTRYID] == b"EID:kit"


def test_a_stream_on_an_hglobal_reads_short_with_s_ok(emu):
    """Reading past the end gives what there is and S_OK, as ole32's streams do; the count read says how much."""
    stream = hglobal_stream(emu)
    stream.Write(emu, emu.alloc_bytes(b"abc"), 3, 0)
    stream.pos = 0
    buf, got = emu.alloc(16), emu.alloc(4)
    assert stream.Read(emu, buf, 16, got) == 0 and emu.read(buf, emu.u32(got)) == b"abc"
    assert stream.Read(emu, buf, 16, got) == 0 and emu.u32(got) == 0


@pytest.mark.parametrize("a, relop, b, result", [
    (1, 0, 2, 1), (2, 0, 1, 0), (2, 1, 2, 1), (3, 2, 2, 1), (2, 3, 3, 0), (5, 4, 5, 1), (5, 5, 5, 0),
    (1, 6, 1, 0),  # RELOP_RE isn't supported
])
def test_fpropcompareprop_tests_each_relop(emu, a, relop, b, result):
    """RELOP_LT, _LE, _GT, _GE, _EQ, _NE (0 to 5) on two PT_LONG values."""
    pa, pb = emu.alloc(16), emu.alloc(16)
    mapi.write_prop(emu, pa, 0x00170003, a)
    mapi.write_prop(emu, pb, 0x00170003, b)
    assert mapi.FPropCompareProp(emu, pa, relop, pb) == result


def test_fpropcompareprop_never_relates_values_of_different_types(emu):
    pa, pb = emu.alloc(16), emu.alloc(16)
    mapi.write_prop(emu, pa, 0x00170003, 1)
    mapi.write_prop(emu, pb, 0x0037001E, "1")
    assert mapi.FPropCompareProp(emu, pa, 4, pb) == 0 and mapi.FPropCompareProp(emu, pa, 5, pb) == 0


def test_rtfsync_brings_the_plain_text_and_the_rtf_into_step(emu):
    """As MAPI32's RTFSync does on real MAPI: RTF_SYNC_RTF_CHANGED sets PR_BODY from the RTF and PR_RTF_IN_SYNC TRUE,
    and says the message was updated each time; RTF_SYNC_BODY_CHANGED deletes PR_RTF_COMPRESSED and sets
    PR_RTF_IN_SYNC FALSE."""
    from windowsharness import rtf

    message = mapi.Message(emu, {mapiutil.PR_RTF_COMPRESSED: rtfcomp.compress(rtf.from_text(b"One\rTwo"))})
    updated = emu.alloc(4)
    assert mapiutil.RTFSync(emu, message.address, mapiutil.RTF_SYNC_RTF_CHANGED, updated) == 0
    assert emu.u32(updated) == 1 and message.props[mapiutil.PR_BODY_A] == "One\r\nTwo\r\n"
    assert message.props[mapiutil.PR_RTF_IN_SYNC] == 1
    emu.put_u32(updated, 0)
    assert mapiutil.RTFSync(emu, message.address, mapiutil.RTF_SYNC_RTF_CHANGED, updated) == 0
    assert emu.u32(updated) == 1
    plain = mapi.Message(emu, {mapiutil.PR_BODY_A: "Hello\r\nWorld",
                               mapiutil.PR_RTF_COMPRESSED: rtfcomp.compress(rtf.from_text(b"Old"))})
    assert mapiutil.RTFSync(emu, plain.address, mapiutil.RTF_SYNC_BODY_CHANGED, updated) == 0
    assert emu.u32(updated) == 1 and mapiutil.PR_RTF_COMPRESSED not in plain.props
    assert plain.props[mapiutil.PR_RTF_IN_SYNC] == 0 and plain.props[mapiutil.PR_BODY_A] == "Hello\r\nWorld"


def open_ab_entry(emu, entry_id):
    """IAddrBook::OpenEntry: (result, object type, object)."""
    p_type, out = emu.alloc(4), emu.alloc(4)
    hr = mapi.AddrBook(emu).OpenEntry(emu, len(entry_id), emu.alloc_bytes(entry_id) if entry_id else 0, 0, 0x10,
                                      p_type, out)
    return hr, emu.u32(p_type), mapi.objects(emu).get(emu.u32(out))


def test_the_address_book_root_lists_the_providers_containers(emu):
    """No entry ID opens the root container (MAPI_ABCONT). Its hierarchy table lists the top containers, and with
    CONVENIENT_DEPTH those below them too, with PR_DEPTH; it has no contents table. A container opens by its entry
    ID and lists its entries."""
    pab = b"EID:pab"
    emu.state["address_entries"] = {b"EID:kim": {PR_DISPLAY_NAME: "Kim Ellis", PR_EMAIL_ADDRESS: "kim@example.com"}}
    emu.state["address_book_containers"] = [mapi.ContainerSpec(
        {PR_ENTRYID: pab, PR_DISPLAY_NAME: "Personal Address Book", mapi.PR_CONTAINER_FLAGS: mapi.AB_RECIPIENTS},
        children=[mapi.ContainerSpec({PR_ENTRYID: b"EID:sub", PR_DISPLAY_NAME: "Friends"})], entries=[b"EID:kim"])]
    hr, kind, root = open_ab_entry(emu, b"")
    assert (hr, kind) == (0, mapi.MAPI_ABCONT) and isinstance(root, mapi.ABContainer)
    out = emu.alloc(4)
    assert root.GetContentsTable(emu, 0, out) == mapi.MAPI_E_NO_SUPPORT
    for flags, expected in ((0, [("Personal Address Book", 0)]),
                            (mapi.CONVENIENT_DEPTH, [("Personal Address Book", 0), ("Friends", 1)])):
        assert root.GetHierarchyTable(emu, flags, out) == 0
        rows = mapi.objects(emu)[emu.u32(out)].rows()
        assert [(r[PR_DISPLAY_NAME], r[mapi.PR_DEPTH]) for r in rows] == expected
    hr, kind, container = open_ab_entry(emu, pab)
    assert (hr, kind) == (0, mapi.MAPI_ABCONT) and container.props[PR_DISPLAY_NAME] == "Personal Address Book"
    assert container.GetContentsTable(emu, 0, out) == 0
    assert [r[PR_DISPLAY_NAME] for r in mapi.objects(emu)[emu.u32(out)].rows()] == ["Kim Ellis"]


def test_the_root_of_a_profile_with_no_address_book_provider_has_no_containers(emu):
    hr, _, root = open_ab_entry(emu, b"")
    out = emu.alloc(4)
    assert hr == 0 and root.GetHierarchyTable(emu, mapi.CONVENIENT_DEPTH, out) == 0
    assert mapi.objects(emu)[emu.u32(out)].rows() == []


def test_the_address_book_opens_a_one_off_entry_id_as_a_mail_user(emu):
    from windowsharness import mapisys

    hr, kind, user = open_ab_entry(emu, mapisys.one_off_entry_id("Kim Ellis", "SMTP", "kim@example.com"))
    assert (hr, kind) == (0, 6) and user.props[PR_DISPLAY_NAME] == "Kim Ellis"
    assert user.props[PR_ADDRTYPE] == "SMTP" and user.props[PR_EMAIL_ADDRESS] == "kim@example.com"


# ----- the property helpers against Windows Messaging's own MAPI32.DLL --------------------------------------------
def _property_cases(emu):
    """One property of each kind, as (name, address of its SPropValue)."""
    def text(data):
        return emu.alloc_bytes(data)

    def prop(tag, low=0, high=0):
        p = emu.alloc(16)
        emu.write(p, struct.pack("<IIII", tag, 0, low, high))
        return p

    s8, su = text(b"hello\0"), text("hi".encode("utf-16-le") + b"\0\0")
    data, clsid = text(b"\x01\x02\x03"), text(bytes(range(16)))
    longs, i8s = text(struct.pack("<II", 7, 8)), text(struct.pack("<QQ", 7, 8))
    strings, binaries = text(struct.pack("<II", s8, s8)), text(struct.pack("<IIII", 3, data, 3, data))
    yield "PT_UNSPECIFIED", prop(0x00010000)
    yield "PT_NULL", prop(0x00010001)
    for kind in (0x2, 0x3, 0x4, 0x5, 0x6, 0x7, 0xA, 0xB, 0x14, 0x40):
        yield f"type {kind:#x}", prop(0x00010000 | kind, 5, 6)
    yield "PT_OBJECT", prop(0x0001000D, 0x1234)
    yield "PT_STRING8", prop(0x0001001E, s8)
    yield "PT_STRING8 NULL", prop(0x0001001E, 0)
    yield "PT_UNICODE", prop(0x0001001F, su)
    yield "PT_CLSID", prop(0x00010048, clsid)
    yield "PT_BINARY", prop(0x00010102, 3, data)
    yield "PT_BINARY of 0 bytes", prop(0x00010102, 0, data)
    for kind in (0x9, 0xC, 0xE, 0x15, 0x100, 0x7FFF, 0xFFFF, 0x0103, 0x00FF):
        yield f"unknown type {kind:#x}", prop(0x00010000 | kind, 5, 6)
    yield "PT_MV_LONG", prop(0x00011003, 2, longs)
    yield "PT_MV_I8", prop(0x00011014, 2, i8s)
    yield "PT_MV_STRING8", prop(0x0001101E, 2, strings)
    yield "PT_MV_BINARY", prop(0x00011102, 2, binaries)
    yield "PT_MV_UNSPECIFIED", prop(0x00011000, 2, longs)
    yield "multi-valued unknown type 0x1009", prop(0x00011009, 2, longs)
    yield "PT_MV_NULL", prop(0x00011001, 2, longs)


def _run_helpers(emu, p, real):
    """ScCountProps, ScCopyProps (its copy with pointers into it as offsets), ScDupPropset and ScRelocProps (to
    offsets from the property and back), from MAPI32.DLL (`real`: ordinal -> address) or from mapi.py (None)."""
    def call(ordinal, fn, *args):
        return emu.call(real[ordinal], *args) & 0xFFFFFFFF if real else fn(emu, *args) & 0xFFFFFFFF

    saved = emu.read(p, 16)
    p_size = emu.alloc(4)
    emu.put_u32(p_size, 0xDEAD)
    out = {"count": (call(170, mapi.ScCountProps, 1, p, p_size), emu.u32(p_size))}
    size = emu.u32(p_size)
    if out["count"][0] == 0:
        dst, p_copied = emu.alloc(size + 64), emu.alloc(4)
        hr = call(171, mapi.ScCopyProps, 1, p, dst, p_copied)
        copied = emu.read(dst, emu.u32(p_copied))
        words = struct.unpack(f"<{len(copied) // 4}I", copied[:len(copied) // 4 * 4])
        out["copy"] = (hr, [f"+{w - dst:x}" if dst <= w <= dst + len(copied) else w for w in words])
    allocate = next(a for a, (_, n) in emu.imports.items() if n == "MAPI32#13")  # MAPIAllocateBuffer
    out["dup"] = call(174, mapi.ScDupPropset, 1, p, allocate, emu.alloc(4))
    for name, (old, new) in (("reloc to offsets", (p, 0)), ("reloc back", (0, p))):
        emu.put_u32(p_size, 0xDEAD)
        out[name] = (call(172, mapi.ScRelocProps, 1, p, old, new, p_size), emu.read(p, 16), emu.u32(p_size))
    emu.write(p, saved)
    return out


def test_property_helpers_match_windows_messaging():
    """mapi.py's ScCountProps, ScCopyProps, ScDupPropset and ScRelocProps do what Windows Messaging's MAPI32.DLL does
    with a property of each type: the same result, size and copy, the same MAPI_E_INVALID_PARAMETER for a type MAPI
    doesn't take or a NULL pointer."""
    from windowsharness import binary
    from windowsharness.ruleswiz import RulesWizard

    if not os.path.exists(binary.RULESWIZ_INSTALLER):
        pytest.skip("needs Outlook 97's CD")
    emu = RulesWizard().emu  # MAPI32.DLL is loaded beside RULESWIZ.DLL (ruleswiz.REAL_MAPI32)
    module = emu.module_named("MAPI32.DLL")
    real = {n: module.exports[n] for n in (170, 171, 172, 174)}
    differences = []
    for name, p in _property_cases(emu):
        theirs, ours = _run_helpers(emu, p, real), _run_helpers(emu, p, None)
        differences += [(name, key, theirs[key], ours.get(key)) for key in theirs if theirs[key] != ours.get(key)]
    assert differences == []
