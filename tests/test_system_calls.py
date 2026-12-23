"""Windows calls as Windows NT 4.0 answers them: the security calls (security.py), OpenFile's search, the loader's
handling of a DLL's dependencies and of a DLL with no entry point, and the version and GUID calls."""

import struct

import pytest

from windowsharness import filesystem, other, ole32, security
from windowsharness.emu import Emulator


@pytest.fixture
def emu():
    return Emulator()


# ----- security -------------------------------------------------------------------------------------------------


def test_a_thread_has_no_token_of_its_own(emu):
    out = emu.alloc(4)
    assert security.OpenThreadToken(emu, 0xFFFFFFFE, 8, 0, out) == 0
    assert emu.last_error == security.ERROR_NO_TOKEN and emu.u32(out) == 0


def test_the_process_token_gives_the_user_and_says_how_much_room_it_needs(emu):
    out = emu.alloc(4)
    assert security.OpenProcessToken(emu, 0xFFFFFFFF, 8, out) == 1
    token, needed = emu.u32(out), emu.alloc(4)
    assert security.GetTokenInformation(emu, token, security.TOKEN_USER, 0, 0, needed) == 0
    assert emu.last_error == security.ERROR_INSUFFICIENT_BUFFER
    size = emu.u32(needed)
    buf = emu.alloc(size)
    assert security.GetTokenInformation(emu, token, security.TOKEN_USER, buf, size, needed) == 1
    sid = emu.u32(buf)  # TOKEN_USER.User.Sid points inside the buffer
    assert buf < sid < buf + size and security.read_sid(emu, sid) == security.USER_SID
    assert security.IsValidSid(emu, sid) and security.GetLengthSid(emu, sid) == 8 + 4 * 5


def test_token_groups_point_inside_the_buffer(emu):
    out, needed = emu.alloc(4), emu.alloc(4)
    security.OpenProcessToken(emu, 0xFFFFFFFF, 8, out)
    security.GetTokenInformation(emu, emu.u32(out), security.TOKEN_GROUPS, 0, 0, needed)
    buf = emu.alloc(emu.u32(needed))
    assert security.GetTokenInformation(emu, emu.u32(out), security.TOKEN_GROUPS, buf, emu.u32(needed), needed)
    count = emu.u32(buf)
    sids = [security.read_sid(emu, emu.u32(buf + 4 + 8 * i)) for i in range(count)]
    assert sids[:2] == [(1, (0,)), (5, (32, 544))]
    assert (5, (4,)) in sids  # INTERACTIVE: a desktop logon, not a service


def test_sids_are_made_compared_copied_and_named(emu):
    world = emu.alloc_bytes(b"\0\0\0\0\0\1")  # SECURITY_WORLD_SID_AUTHORITY
    out = emu.alloc(4)
    assert security.AllocateAndInitializeSid(emu, world, 1, 0, 0, 0, 0, 0, 0, 0, 0, out) == 1
    everyone = emu.u32(out)
    copy = emu.alloc(12)
    assert security.CopySid(emu, 4, copy, everyone) == 0 and emu.last_error == security.ERROR_INSUFFICIENT_BUFFER
    assert security.CopySid(emu, 12, copy, everyone) == 1 and security.EqualSid(emu, copy, everyone) == 1
    name, domain, n, d, use = emu.alloc(32), emu.alloc(32), emu.alloc(4), emu.alloc(4), emu.alloc(4)
    emu.put_u32(n, 1)
    emu.put_u32(d, 32)
    assert security.LookupAccountSidA(emu, 0, everyone, name, n, domain, d, use) == 0 and emu.u32(n) == 9
    emu.put_u32(n, 32)
    emu.put_u32(d, 32)  # each call sets both sizes
    assert security.LookupAccountSidA(emu, 0, everyone, name, n, domain, d, use) == 1
    assert (emu.cstr(name), emu.u32(n), emu.u32(use)) == (b"Everyone", 8, 5)  # SidTypeWellKnownGroup


def test_get_user_name_counts_the_nul(emu):
    buf, size = emu.alloc(32), emu.alloc(4)
    emu.put_u32(size, 2)
    assert security.GetUserNameA(emu, buf, size) == 0 and emu.u32(size) == len(security.USER_NAME) + 1
    assert security.GetUserNameA(emu, buf, size) == 1 and emu.cstr(buf) == security.USER_NAME.encode()


def test_a_security_descriptor_with_an_acl_that_lets_everyone_in(emu):
    sd, acl = emu.alloc(20), emu.alloc(64)
    assert security.InitializeSecurityDescriptor(emu, sd, 1) == 1
    assert security.InitializeAcl(emu, acl, 64, security.ACL_REVISION) == 1
    everyone = emu.alloc_bytes(security.sid_bytes(1, (0,)))
    assert security.AddAccessAllowedAce(emu, acl, 2, 0x1F0FFF, everyone) == 1
    assert struct.unpack("<BBHHH", emu.read(acl, 8)) == (2, 0, 64, 1, 0)
    assert struct.unpack("<BBHI", emu.read(acl + 8, 8)) == (0, 0, 8 + 12, 0x1F0FFF)
    assert security.AddAccessAllowedAce(emu, acl, 2, 1, everyone) == 1
    assert security.AddAccessAllowedAce(emu, acl, 2, 1, everyone) == 0  # 8 + 3 * 20 > 64
    assert security.SetSecurityDescriptorDacl(emu, sd, 1, acl, 0) == 1
    assert struct.unpack("<BBHIIII", emu.read(sd, 20)) == (1, 0, security.SE_DACL_PRESENT, 0, 0, 0, acl)


# ----- files ----------------------------------------------------------------------------------------------------


def test_open_file_looks_for_a_bare_name_as_search_path_does(emu):
    system = filesystem.system_directory(emu).upper()
    emu.files[system + "\\FOUND.DLL"] = bytearray(b"MZ")
    of = emu.alloc(136)
    assert filesystem.OpenFile(emu, emu.alloc_bytes(b"found.dll\0"), of, 0x4000) == 1  # OF_EXIST
    assert emu.cstr(of + 8).upper() == (system + "\\FOUND.DLL").encode()
    assert filesystem.OpenFile(emu, emu.alloc_bytes(b"missing.dll\0"), of, 0x4000) == 0xFFFFFFFF


# ----- versions and GUIDs ---------------------------------------------------------------------------------------


def test_ole_build_version_is_ole_2(emu):
    assert ole32.CoBuildVersion(emu) >> 16 == 23


def test_uuid_create_gives_the_same_series_as_co_create_guid(emu):
    a, b = emu.alloc(16), emu.alloc(16)
    assert other.UuidCreate(emu, a) == 0 and other.CoCreateGuid(emu, b) == 0
    assert struct.unpack_from("<I", emu.read(a, 4))[0] + 1 == struct.unpack_from("<I", emu.read(b, 4))[0]
    assert emu.read(a, 16)[4:] == emu.read(b, 16)[4:]


def test_set_end_of_file_cuts_or_grows_the_file(emu):
    from windowsharness import winapi

    emu.files["C:\\F.DAT"] = bytearray(b"abcdef")
    handle = winapi._open(emu, "C:\\F.DAT")
    winapi._seek(emu, handle, 3, 0)
    assert winapi.SetEndOfFile(emu, handle) == 1 and bytes(emu.files["C:\\F.DAT"]) == b"abc"
    winapi._seek(emu, handle, 8, 0)
    assert winapi.SetEndOfFile(emu, handle) == 1 and bytes(emu.files["C:\\F.DAT"]) == b"abc" + bytes(5)


def test_setlocale_starts_at_c_and_gives_the_user_s_locale_for_empty(emu):
    from windowsharness import msvcrt

    assert emu.cstr(msvcrt.setlocale(emu, 0, 0)) == b"C"
    assert emu.cstr(msvcrt.setlocale(emu, 0, emu.alloc_bytes(b"\0"))) == b"English_United States.1252"
    assert emu.cstr(msvcrt.setlocale(emu, 2, emu.alloc_bytes(b"C\0"))) == b"C"  # LC_CTYPE alone
    assert emu.cstr(msvcrt.setlocale(emu, 0, 0)).startswith(b"LC_COLLATE=English_United States.1252;LC_CTYPE=C")


def test_c_runtime_copies_fills_and_joins(emu):
    from windowsharness import msvcrt

    a = emu.alloc_bytes(b"abc\0" + bytes(12))
    b = emu.alloc(16)
    assert msvcrt.memset(emu, b, 0x41, 3) == b and emu.read(b, 3) == b"AAA"
    assert msvcrt.memmove(emu, b, a, 4) == b and emu.cstr(b) == b"abc"
    assert msvcrt.strcat(emu, a, emu.alloc_bytes(b"de\0")) == a and emu.cstr(a) == b"abcde"
    assert msvcrt.strcpy(emu, b, a) == b and emu.cstr(b) == b"abcde"


def test_pointer_checks_look_at_memory(emu):
    from windowsharness import winapi

    bad_read, bad_string = winapi.HANDLERS["IsBadReadPtr"][0], winapi.HANDLERS["IsBadStringPtrA"][0]
    good = emu.alloc_bytes(b"text\0")
    assert bad_read(emu, good, 5) == 0 and bad_read(emu, 0, 4) == 1 and bad_read(emu, 0x60, 4) == 1
    assert bad_read(emu, 0, 0) == 0  # an empty block is good, wherever it is
    assert bad_string(emu, good, 100) == 0 and bad_string(emu, 0x60, 100) == 1


def test_files_tokens_and_events_never_share_a_handle_number(emu):
    """Windows has one handle table per process for every kind of kernel object, so however many tokens and files a
    program opens and closes, none gets an open event's number, and closing them leaves the event alone."""
    from windowsharness import system, winapi

    event = system.CreateEventA(emu, 0, 1, 0, 0)
    close, out = winapi.HANDLERS["CloseHandle"][0], emu.alloc(4)
    emu.files["C:\\F.DAT"] = bytearray(b"x")
    for _ in range(0x1400):  # MAPI opens the process token each time it looks up its instance
        security.OpenProcessToken(emu, 0xFFFFFFFF, 8, out)
        file = winapi._open(emu, "C:\\F.DAT")
        assert event not in (emu.u32(out), file)
        assert close(emu, emu.u32(out)) == 1 and close(emu, file) == 1
    assert winapi.HANDLERS["SetEvent"][0](emu, event) == 1


def test_code_page_conversions_use_the_code_page_asked_for(emu):
    """MultiByteToWideChar and WideCharToMultiByte convert with the code page they are given: CP_ACP is 1252,
    CP_OEMCP 437, CP_MACCP 10000 (Mac Roman), and another single-byte code page is itself."""
    from windowsharness import winapi

    src, wide, out = emu.alloc(8), emu.alloc(16), emu.alloc(8)
    for cp, encoded in ((0, b"\xe9"), (1252, b"\xe9"), (1, b"\x82"), (437, b"\x82"), (2, b"\x8e"), (10000, b"\x8e"),
                        (1251, b"?")):
        emu.write(wide, "é".encode("utf-16-le"))
        assert winapi.WideCharToMultiByte(emu, cp, 0, wide, 1, out, 8, 0, 0) == 1 and emu.read(out, 1) == encoded
        if encoded != b"?":
            emu.write(src, encoded)
            assert winapi.MultiByteToWideChar(emu, cp, 0, src, 1, wide, 8) == 1
            assert emu.read(wide, 2) == "é".encode("utf-16-le")


def test_a_conversion_into_too_small_a_buffer_fails(emu):
    """Microsoft's MultiByteToWideChar and WideCharToMultiByte pages: a buffer too small for the converted text makes
    the call fail with ERROR_INSUFFICIENT_BUFFER and return 0. The buffer holds as much as fits, as Wine fills it
    (RICHED20's WM_SETTEXT converts into a 520-character buffer first and takes a larger one when that fails)."""
    from windowsharness import winapi

    src, wide, out = emu.alloc_bytes(b"abcdef\0"), emu.alloc(16), emu.alloc(8)
    emu.last_error = 0
    assert winapi.MultiByteToWideChar(emu, 0, 0, src, -1 & 0xFFFFFFFF, wide, 3) == 0
    assert emu.last_error == 122 and emu.read(wide, 6) == "abc".encode("utf-16-le")
    assert winapi.MultiByteToWideChar(emu, 0, 0, src, -1 & 0xFFFFFFFF, wide, 7) == 7
    emu.last_error = 0
    assert winapi.WideCharToMultiByte(emu, 0, 0, wide, 6, out, 4, 0, 0) == 0
    assert emu.last_error == 122 and emu.read(out, 4) == b"abcd"
    assert winapi.WideCharToMultiByte(emu, 0, 0, wide, 6, out, 6, 0, 0) == 6


def test_a_character_the_code_page_lacks_takes_its_best_fit(emu):
    """codepages: Windows encodes a character 1252 or 437 lacks as a similar one, unless asked not to
    (WC_NO_BEST_FIT_CHARS), and only then as the default character, saying so. OemToCharA and CharToOemA convert the
    same way, and 1252's bytes 0x81, 0x8D, 0x8F, 0x90 and 0x9D decode as control characters."""
    from windowsharness import user32, winapi

    wide, out, used = emu.alloc(16), emu.alloc(8), emu.alloc(4)
    emu.write(wide, "\u2500\u0100\u4e00".encode("utf-16-le"))  # a box-drawing line, A with macron, a Han character
    assert winapi.WideCharToMultiByte(emu, 0, 0, wide, 3, out, 8, 0, used) == 3
    assert emu.read(out, 3) == b"-A?" and emu.u32(used) == 1
    emu.write(wide, "\u2500".encode("utf-16-le"))
    assert winapi.WideCharToMultiByte(emu, 0, 0x400, wide, 1, out, 8, 0, used) == 1
    assert emu.read(out, 1) == b"?" and emu.u32(used) == 1
    emu.write(wide, "\u0100".encode("utf-16-le"))
    assert winapi.WideCharToMultiByte(emu, 437, 0, wide, 1, out, 8, 0, used) == 1
    assert emu.read(out, 1) == b"A" and emu.u32(used) == 0

    src = emu.alloc(8)
    emu.write(src, b"\x81")
    assert winapi.MultiByteToWideChar(emu, 1252, 0, src, 1, wide, 8) == 1 and emu.read(wide, 2) == b"\x81\0"

    emu.write(src, b"\xb3\xc4\xc9\x82\0")  # OEM: a vertical line, a horizontal line, a corner and e acute
    user32.OemToCharA(emu, src, out)
    assert emu.cstr(out) == b"\xa6-+\xe9"
    emu.write(src, "\u0160\u00e9".encode("cp1252") + b"\0")  # S with caron, e acute
    user32.CharToOemA(emu, src, out)
    assert emu.cstr(out) == b"S\x82"


# ----- clipboard ------------------------------------------------------------------------------------------------


def test_count_clipboard_formats_counts_what_the_clipboard_holds(emu):
    from windowsharness import user32

    assert user32.CountClipboardFormats(emu) == 0
    user32._clipboard(emu).update({1: b"text\0", user32.CF_DIB: b"\0" * 40})
    assert user32.CountClipboardFormats(emu) == 2
    assert user32.EmptyClipboard(emu) == 1 and user32.CountClipboardFormats(emu) == 0


# ----- CryptoAPI ----------------------------------------------------------------------------------------------------


def test_an_md5_hash_in_a_verify_context(emu):
    from windowsharness import crypt

    out = emu.alloc(4)
    assert crypt.CryptAcquireContextA(emu, out, 0, 0, crypt.PROV_RSA_FULL, 0) == 0
    assert emu.last_error == crypt.NTE_BAD_KEYSET
    assert crypt.CryptAcquireContextA(emu, out, 0, 0, crypt.PROV_RSA_FULL, crypt.CRYPT_VERIFYCONTEXT) == 1
    prov = emu.u32(out)
    assert crypt.CryptCreateHash(emu, prov, 0x1234, 0, 0, out) == 0 and emu.last_error == crypt.NTE_BAD_ALGID
    assert crypt.CryptCreateHash(emu, prov, crypt.CALG_MD5, 0, 0, out) == 1
    hash_ = emu.u32(out)
    data = emu.alloc_bytes(b"abc")
    assert crypt.CryptHashData(emu, hash_, data, 3, 0) == 1
    size, value = emu.alloc(4), emu.alloc(16)
    emu.put_u32(size, 8)
    assert crypt.CryptGetHashParam(emu, hash_, crypt.HP_HASHVAL, value, size, 0) == 0
    assert emu.last_error == crypt.ERROR_MORE_DATA and emu.u32(size) == 16
    assert crypt.CryptGetHashParam(emu, hash_, crypt.HP_HASHVAL, value, size, 0) == 1
    assert bytes(emu.read(value, 16)).hex() == "900150983cd24fb0d6963f7d28e17f72"
    assert crypt.CryptHashData(emu, hash_, data, 3, 0) == 0 and emu.last_error == crypt.NTE_BAD_HASH_STATE
    assert crypt.CryptDestroyHash(emu, hash_) == 1 and crypt.CryptReleaseContext(emu, prov, 0) == 1
    assert crypt.CryptReleaseContext(emu, prov, 0) == 0 and emu.last_error == crypt.ERROR_INVALID_HANDLE


def test_sha_256_needs_the_aes_provider(emu):
    from windowsharness import crypt

    out, size, value = emu.alloc(8), emu.alloc(4), emu.alloc(32)
    silent = crypt.CRYPT_VERIFYCONTEXT | crypt.CRYPT_SILENT
    assert crypt.CryptAcquireContextW(emu, out, 0, 0, crypt.PROV_RSA_FULL, silent) == 1
    assert crypt.CryptCreateHash(emu, emu.ptr(out), crypt.CALG_SHA_256, 0, 0, out) == 0
    assert emu.last_error == crypt.NTE_BAD_ALGID
    assert crypt.CryptAcquireContextW(emu, out, 0, 0, crypt.PROV_RSA_AES, silent) == 1
    assert crypt.CryptCreateHash(emu, emu.ptr(out), crypt.CALG_SHA_256, 0, 0, out) == 1
    hash_ = emu.ptr(out)
    assert crypt.CryptHashData(emu, hash_, emu.alloc_bytes(b"abc"), 3, 0) == 1
    emu.put_u32(size, 32)
    assert crypt.CryptGetHashParam(emu, hash_, crypt.HP_HASHVAL, value, size, 0) == 1
    assert bytes(emu.read(value, 32)).hex() == "ba7816bf8f01cfea414140de5dae2223b00361a396177a9cb410ff61f20015ad"


@pytest.mark.parametrize("flags, text", [
    (0x40000004, " ".join(["ab"] * 18)),
    (0x00000004, "ab ab ab ab ab ab ab ab  ab ab ab ab ab ab ab ab\r\nab ab\r\n"),
    (0x4000000C, "ab" * 18), (0x8000000C, "ab" * 18 + "\n")])
def test_bytes_as_hexadecimal_text(emu, flags, text):
    from windowsharness import crypt

    data, count = emu.alloc_bytes(b"\xab" * 18), emu.alloc(4)
    assert crypt.CryptBinaryToStringW(emu, data, 18, flags, 0, count) == 1 and emu.u32(count) == len(text) + 1
    out = emu.alloc(2 * len(text) + 2)
    assert crypt.CryptBinaryToStringW(emu, data, 18, flags, out, count) == 1 and emu.u32(count) == len(text)
    assert bytes(emu.read(out, 2 * len(text) + 2)).decode("utf-16-le") == text + "\0"
    assert crypt.CryptBinaryToStringW(emu, data, 18, flags, out, count) == 0
    assert emu.last_error == crypt.ERROR_MORE_DATA


# ----- dates and the time zone ----------------------------------------------------------------------------------------


def _systemtime(emu, year, month, day, hour=0):
    return emu.alloc_bytes(struct.pack("<8H", year, month, 0, day, hour, 0, 0, 0))


def test_a_date_after_9999_is_a_date():
    """SYSTEMTIME's years run to 30827, and GetDateFormat formats any date SystemTimeToFileTime takes (Wine's
    get_date_format): 'yyyy' gives every digit, and the weekday is the Gregorian calendar's."""
    from windowsharness import winapi

    emu = Emulator()
    out = emu.alloc(64)
    picture = emu.alloc_bytes(b"dddd d MMMM yyyy\0")
    assert winapi.GetDateFormatA(emu, 0, 0, _systemtime(emu, 10000, 2, 29), picture, out, 64)
    assert emu.cstr(out) == b"Tuesday 29 February 10000"  # 400 years on from 2000-02-29, a Tuesday
    assert winapi.GetDateFormatA(emu, 0, 0, _systemtime(emu, 30827, 12, 31), 0, out, 64)
    assert emu.cstr(out) == b"12/31/27"
    assert not winapi.GetDateFormatA(emu, 0, 0, _systemtime(emu, 30828, 1, 1), 0, out, 64) and emu.last_error == 87
    assert not winapi.GetDateFormatA(emu, 0, 0, _systemtime(emu, 10001, 2, 29), 0, out, 64)  # not a leap year
    ft = emu.alloc(8)
    assert winapi.SystemTimeToFileTime(emu, _systemtime(emu, 30827, 12, 31, 23), ft)
    st = emu.alloc(16)
    winapi.FileTimeToSystemTime(emu, ft, st)
    assert struct.unpack("<8H", emu.read(st, 16)) == (30827, 12, 5, 31, 23, 0, 0, 0)  # a Friday
    assert not winapi.SystemTimeToFileTime(emu, _systemtime(emu, 30828, 1, 1), ft)


def test_get_date_format_w_takes_the_same_years():
    """GetDateFormatW checks and fills its picture as GetDateFormatA does (winapi.date_to_format): a year after 9999
    is formatted with all its digits, and a year past 30827 or a day that isn't a date fails with
    ERROR_INVALID_PARAMETER."""
    from windowsharness import kernel

    emu = Emulator()
    out = emu.alloc(128)
    picture = emu.alloc_bytes("dddd d MMMM yyyy\0".encode("utf-16-le"))
    assert kernel.GetDateFormatW(emu, 0, 0, _systemtime(emu, 10000, 2, 29), picture, out, 64) == 26
    assert emu.read(out, 52).decode("utf-16-le") == "Tuesday 29 February 10000\0"
    assert kernel.GetDateFormatW(emu, 0, 0, _systemtime(emu, 30827, 12, 31), 0, out, 64)
    assert emu.read(out, 18).decode("utf-16-le") == "12/31/27\0"
    emu.last_error = 0
    assert kernel.GetDateFormatW(emu, 0, 0, _systemtime(emu, 30828, 1, 1), 0, out, 64) == 0 and emu.last_error == 87
    emu.last_error = 0
    assert kernel.GetDateFormatW(emu, 0, 0, _systemtime(emu, 10001, 2, 29), 0, out, 64) == 0
    assert emu.last_error == 87


def test_the_utc_zone_has_tzres_names():
    """Std and Dlt are both "Coordinated Universal Time" (Windows' tzres.dll strings, Wine's tzres.rc 22000-22002)."""
    from windowsharness import registry, winapi

    emu = Emulator()
    winapi.install_time_zones(emu)
    values = registry.table(emu)[(0x80000002, winapi.TIME_ZONES + "\\UTC")]
    assert values["Display"][1] == b"(UTC) Coordinated Universal Time\0"
    assert values["Std"][1] == values["Dlt"][1] == b"Coordinated Universal Time\0"


# ----- a process's own atoms, its locale, hot keys and module handles -----------------------------------------------


def test_a_local_atom_goes_with_its_last_delete(emu):
    """Microsoft's "About Atom Tables": names are compared without case and counted, and an integer atom isn't kept."""
    from windowsharness import winapi

    name, other_case, buf = emu.alloc_bytes(b"Hello\0"), emu.alloc_bytes(b"HELLO\0"), emu.alloc(16)
    assert winapi.FindAtomA(emu, name) == 0 and emu.last_error == 2  # ERROR_FILE_NOT_FOUND
    atom = winapi.AddAtomA(emu, name)
    assert atom >= 0xC000 and winapi.AddAtomA(emu, other_case) == atom
    assert winapi.GetAtomNameA(emu, atom, buf, 16) == 5 and emu.cstr(buf) == b"Hello"
    assert winapi.DeleteAtom(emu, atom) == 0 and winapi.FindAtomA(emu, name) == atom
    wide = emu.alloc_bytes("hello\0".encode("utf-16-le"))
    assert winapi.FindAtomW(emu, wide) == atom == winapi.AddAtomW(emu, wide)
    assert winapi.DeleteAtom(emu, atom) == 0
    assert winapi.DeleteAtom(emu, atom) == 0 and winapi.FindAtomA(emu, name) == 0
    assert winapi.DeleteAtom(emu, atom) == atom and emu.last_error == 6  # ERROR_INVALID_HANDLE
    assert winapi.AddAtomA(emu, emu.alloc_bytes(b"#1234\0")) == 1234 == winapi.FindAtomA(emu, 1234)


def test_a_thread_s_locale_is_set_only_to_one_the_machine_has(emu):
    from windowsharness import winapi

    assert winapi.SetThreadLocale(emu, 0x400) == 1 and winapi.SetThreadLocale(emu, 0x9) == 1
    assert winapi.GetThreadLocale(emu) == 0x409
    assert winapi.SetThreadLocale(emu, 0x7F7F) == 0 and emu.last_error == 87  # ERROR_INVALID_PARAMETER


def test_a_hot_key_is_registered_once(emu):
    from windowsharness import user32

    assert user32.RegisterHotKey(emu, 0, 1, 2, 0x41) == 1
    assert user32.RegisterHotKey(emu, 0, 2, 2, 0x41) == 0 and emu.last_error == 1409
    assert user32.UnregisterHotKey(emu, 0, 1) == 1
    assert user32.UnregisterHotKey(emu, 0, 1) == 0 and emu.last_error == 1419


def test_threads_are_attached_and_detached_as_a_pair(emu):
    from windowsharness import user32
    from windowsharness.emu import MAIN_THREAD_ID

    assert user32.AttachThreadInput(emu, MAIN_THREAD_ID, MAIN_THREAD_ID, 1) == 0
    assert user32.AttachThreadInput(emu, MAIN_THREAD_ID, 0x9999, 1) == 0 and emu.last_error == 87


def test_each_module_modelled_in_python_has_a_handle_of_its_own():
    """Also those after the 16th, whose handles must not meet KERNEL32's and the other system modules'."""
    from windowsharness import winapi

    names = list(winapi.FAKE_MODULES)
    source = [winapi._fake_module_handle(name) for name in names]
    assert len(set(source)) == len(names) and max(source) < winapi.SYSTEM_MODULE_BASE


def test_no_screen_saver_runs_and_a_window_keeps_how_see_through_it_is(emu):
    from windowsharness import user32

    out = emu.alloc_bytes(b"\xCC" * 4)
    assert user32.SystemParametersInfoA(emu, 0x72, 0, out, 0) == 1 and emu.u32(out) == 0  # SPI_GETSCREENSAVERRUNNING
    assert user32.SetLayeredWindowAttributes(emu, 0x9999, 0, 128, 2) == 0 and emu.last_error == 1400
