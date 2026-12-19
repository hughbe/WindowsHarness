"""Compressed RTF ([MS-OXRTFCP]) and the plain RTF a text control writes and reads."""

import pytest

from windowsharness import rtf, rtfcomp

# [MS-OXRTFCP] 3.1.1 and 3.1.2: the compressed forms of two RTF documents.
EXAMPLE_1 = b"{\\rtf1\\ansi\\ansicpg1252\\pard hello world}\r\n"
COMPRESSED_1 = bytes.fromhex("2d0000002b0000004c5a4675f1c5c7a703000a007263706731323542320af32068656c09002062770"
                             "5b06c647d0a800fa0")
EXAMPLE_2 = b"{\\rtf1 WXYZWXYZWXYZWXYZWXYZ}"
COMPRESSED_2 = bytes.fromhex("1a0000001c0000004c5a4675e2d44b51410004205758595a0d6e7d010eb0")


@pytest.mark.parametrize("plain, packed", [(EXAMPLE_1, COMPRESSED_1), (EXAMPLE_2, COMPRESSED_2)])
def test_the_specifications_examples(plain, packed):
    assert rtfcomp.compress(plain) == packed
    assert rtfcomp.decompress(packed) == plain


def test_long_text_that_wraps_the_dictionary_comes_back():
    plain = bytes(range(256)) * 20 + b"{\\rtf1 " + b"abcabcabd" * 900 + b"}"
    assert rtfcomp.decompress(rtfcomp.compress(plain)) == plain


def test_uncompressed_form_and_a_bad_crc():
    assert rtfcomp.decompress(rtfcomp.store_uncompressed(EXAMPLE_1)) == EXAMPLE_1
    broken = bytearray(COMPRESSED_1)
    broken[-1] ^= 1
    with pytest.raises(rtfcomp.RtfError):
        rtfcomp.decompress(bytes(broken))


def test_text_written_as_rtf_reads_back():
    """rtf.from_text runs the CD's RICHED20.DLL: these are the bytes its EM_STREAMOUT writes for a multi-line
    control holding the text in 10-point Arial, braces and the backslash escaped, the tab as \\tab and \xe9 as \\'e9,
    each paragraph ending in \\par and CR LF, the last paragraph's mark included, and a NUL after the closing brace."""
    text = b"Caf\xe9 {1}\tback\\slash\rsecond"
    written = rtf.from_text(text, rtf.charformat("Arial", 20))
    assert written == (b"{\\rtf1\\ansi\\ansicpg1252\\deff0\\deflang1033{\\fonttbl {\\f0\\fnil\\fcharset0 Arial;}}\r\n"
                       b"\\uc1\\pard\\f0\\fs20 Caf\\'e9 \\{1\\}\\tab back\\\\slash\\par\r\nsecond\\par\r\n}\r\n\0")
    assert rtf.to_text(written) == text + b"\r"  # the last paragraph's mark


def test_rich_edit_writes_its_own_font_without_one_given():
    """With no CHARFORMAT, the control keeps the font it starts with, and RICHED20 writes that one; a CR LF in the
    text is one paragraph mark, and a text ending in one has an empty last paragraph."""
    written = rtf.from_text(b"One\r\nTwo\r\n")
    assert written.endswith(b"\\pard\\f0\\fs20 One\\par\r\nTwo\\par\r\n\\par\r\n}\r\n\0")
    assert rtf.to_text(written) == b"One\rTwo\r\r"


def test_reading_rtf_skips_destinations_and_keeps_special_characters():
    source = (b"{\\rtf1{\\fonttbl{\\f0 Arial;}}{\\*\\generator Riched20;}{\\info{\\title T}}"
              b"\\uc1 A\\'e9\\u8364?\\~B\\tab C\\line D\\emdash}")
    assert rtf.to_text(source) == b"A\xe9\x80\xa0B\tC\rD\x97"
