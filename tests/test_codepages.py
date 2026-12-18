"""The machine's ANSI code page (codepages.py): 1252 by default, or 932 as on Japanese Windows NT 4.0, and the calls
that follow it: GetACP, GetOEMCP, GetCPInfo, IsDBCSLeadByte(Ex), CharNextA, CharPrevA, MultiByteToWideChar,
WideCharToMultiByte, and typing a double-byte character (Microsoft's CPINFO and WM_IME_CHAR pages; Wine's
kernelbase locale.c and string.c, user32 defwnd.c and message.c)."""

import struct

import pytest

from windowsharness import codepages, user32
from windowsharness.emu import Emulator
from windowsharness.winapi import HANDLERS

JAPANESE = "件名"  # "subject": 8C 8F 96 BC in 932


@pytest.fixture
def us():
    return Emulator()


@pytest.fixture
def japanese():
    emu = Emulator()
    codepages.set_ansi_code_page(emu, 932)
    return emu


def call(emu, name, *args):
    return HANDLERS[name][0](emu, *args)


def cp_info(emu, cp):
    p = emu.alloc(20)
    assert call(emu, "GetCPInfo", cp, p) == 1
    size, = struct.unpack("<I", emu.read(p, 4))
    return size, emu.read(p + 4, 2), emu.read(p + 6, 12)


def to_wide(emu, cp, data: bytes) -> str:
    src = emu.alloc_bytes(data)
    n = call(emu, "MultiByteToWideChar", cp, 0, src, len(data), 0, 0)
    dst = emu.alloc(2 * n)
    assert call(emu, "MultiByteToWideChar", cp, 0, src, len(data), dst, n) == n
    return emu.read(dst, 2 * n).decode("utf-16-le")


def to_ansi(emu, cp, text: str) -> bytes:
    src = emu.alloc_bytes(text.encode("utf-16-le"))
    n = call(emu, "WideCharToMultiByte", cp, 0, src, len(text), 0, 0, 0, 0)
    dst = emu.alloc(n)
    assert call(emu, "WideCharToMultiByte", cp, 0, src, len(text), dst, n, 0, 0) == n
    return emu.read(dst, n)


def test_a_us_machine_has_1252_and_437_and_no_lead_bytes(us):
    assert call(us, "GetACP") == 1252 and call(us, "GetOEMCP") == 437
    assert cp_info(us, 0) == (1, b"?\0", bytes(12))
    assert not call(us, "IsDBCSLeadByte", 0x82)
    # no East Asian code page is installed: 932 has no lead bytes there, and its text is taken as 1252
    assert not call(us, "IsDBCSLeadByteEx", 932, 0x82)
    assert cp_info(us, 932)[2] == bytes(12)
    assert to_wide(us, 932, b"\xe9") == "é"


def test_a_japanese_machine_has_932_with_its_lead_byte_ranges(japanese):
    assert call(japanese, "GetACP") == 932 and call(japanese, "GetOEMCP") == 932
    # MaxCharSize 2, '?', the ranges 0x81-0x9F and 0xE0-0xFC, then two zero bytes
    assert cp_info(japanese, 0) == (2, b"?\0", bytes([0x81, 0x9F, 0xE0, 0xFC]) + bytes(8))
    assert cp_info(japanese, 1252) == (1, b"?\0", bytes(12))
    lead = [b for b in range(256) if call(japanese, "IsDBCSLeadByte", b)]
    assert lead == list(range(0x81, 0xA0)) + list(range(0xE0, 0xFD))
    assert call(japanese, "IsDBCSLeadByteEx", 932, 0xE0) and not call(japanese, "IsDBCSLeadByteEx", 1252, 0xE0)


def test_932_text_converts_a_character_per_lead_and_trail_byte(japanese):
    data = JAPANESE.encode("cp932")
    assert data == bytes([0x8C, 0x8F, 0x96, 0xBC])
    assert to_wide(japanese, 0, b"a" + data) == "a" + JAPANESE
    assert to_ansi(japanese, 0, "a" + JAPANESE) == b"a" + data
    # a lead byte with nothing after it gives the code page's Unicode default character, KATAKANA MIDDLE DOT
    assert to_wide(japanese, 0, b"a\x8c") == "a\u30fb"
    # a character 932 lacks takes the default character, '?'
    assert to_ansi(japanese, 0, "\u00e9") == b"?"


def test_char_next_and_prev_step_over_double_byte_characters(us, japanese):
    # "日" is 93 FA: its trail byte has a lead byte's value, so CharPrevA steps from the start of the text
    data = "日".encode("cp932") + b"A"
    p = japanese.alloc_bytes(data + b"\0")
    assert user32.CharNextA(japanese, p) == p + 2
    assert user32.CharNextA(japanese, p + 2) == p + 3
    assert user32.CharNextA(japanese, p + 3) == p + 3  # the terminating zero
    assert user32.CharPrevA(japanese, p, p + 3) == p + 2
    assert user32.CharPrevA(japanese, p, p + 2) == p
    assert user32.CharPrevA(japanese, p, p) == p
    lone = japanese.alloc_bytes(b"\x93\0")  # a lead byte whose trail byte is the terminating zero
    assert user32.CharNextA(japanese, lone) == lone + 1
    q = us.alloc_bytes(data + b"\0")
    assert user32.CharNextA(us, q) == q + 1 and user32.CharPrevA(us, q, q + 3) == q + 2


def _run_input(emu):
    p = emu.alloc(28)
    while user32._take_message(emu, p):
        user32.TranslateMessage(emu, p)
        user32.DispatchMessageA(emu, p)


def test_a_typed_double_byte_character_reaches_an_edit_control_as_two_wm_chars(japanese):
    """Typing Japanese, the input method gives the focus window WM_IME_CHAR; DefWindowProc makes it two WM_CHARs, the
    lead byte first, and the edit control keeps the lead byte until its trail byte comes. Backspace removes the whole
    character."""
    top = user32.create_window(japanese, 0, japanese.alloc_bytes(b"#32770\0"), 0, 0x80000000 | 0x10000000, 0, 0, 200,
                               50, 0, 0, 0, 0)
    edit = user32.create_window(japanese, 0, japanese.alloc_bytes(b"EDIT\0"), 0, 0x40000000 | 0x10000000, 0, 0, 100,
                                20, top, 5, 0, 0)
    user32.SetFocus(japanese, edit)
    user32.type_text(japanese, "a" + JAPANESE)
    _run_input(japanese)
    assert user32.windows(japanese)[edit].text == b"a" + JAPANESE.encode("cp932")
    user32.press(japanese, 0x08)
    _run_input(japanese)
    assert user32.windows(japanese)[edit].text == b"a" + "件".encode("cp932")


def test_a_file_name_with_a_trail_byte_like_a_backslash_names_one_file(us, japanese):
    """NT keeps file names in Unicode and converts an A call's name in the ANSI code page: on a 932 machine 予
    (97 5C) is one character, not "—" and a backslash, and FindFirstFileA gives its 932 bytes back."""
    name = b"C:\\" + "予.txt".encode("cp932") + b"\0"
    h = call(japanese, "CreateFileA", japanese.alloc_bytes(name), 0x40000000, 0, 0, 2, 0x80, 0)
    assert h != 0xFFFFFFFF and "C:\\予.TXT" in japanese.files
    found = japanese.alloc(320)
    assert call(japanese, "FindFirstFileA", japanese.alloc_bytes(b"C:\\*.txt\0"), found) != 0xFFFFFFFF
    assert japanese.cstr(found + 44) == "予.txt".encode("cp932")
    # on a US machine the same bytes are two characters, the second a backslash: a folder that doesn't exist
    assert call(us, "CreateFileA", us.alloc_bytes(name), 0x40000000, 0, 0, 2, 0x80, 0) == 0xFFFFFFFF
