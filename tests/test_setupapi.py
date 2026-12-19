"""SETUPAPI.DLL's INF reading (setupapi.py), as Wine's dlls/setupapi/parser.c reads INF files."""

import struct

import pytest

from windowsharness import setupapi, winapi
from windowsharness.emu import Emulator

INF = b"""; a comment
[Version]
Signature="$CHICAGO$"

[Groups]
AddGroup=First, "Sec""ond" ,%NAME%   ; trailing comment
Lone
Shortcut=1,0x1F
Octal=010
Bad=12abc
Percent=%%,%UNKNOWN%

[Strings]
NAME="Outlook Shortcuts"
"""


@pytest.fixture
def emu():
    emu = Emulator()
    emu.files["C:\\OFFICE\\TEST.INF"] = bytearray(INF)
    emu.files["C:\\WINDOWS\\INF\\FOUND.INF"] = bytearray(INF)
    emu.files["C:\\OFFICE\\OLD.INF"] = bytearray(b"[Version]\nSignature=\"$Windows 3.1$\"\n")
    return emu


def call(emu, name, *args):
    handler, _ = setupapi.FAKE_MODULES["SETUPAPI.DLL"][name]
    return handler(emu, *args)


def text(emu, s):
    return emu.alloc_bytes(s + b"\0")


def open_inf(emu, name=b"C:\\OFFICE\\TEST.INF"):
    return call(emu, "SetupOpenInfFileA", text(emu, name), 0, 2, 0)


def field(emu, context, index):
    buf, need = emu.alloc(128), emu.alloc(4)
    assert call(emu, "SetupGetStringFieldA", context, index, buf, 128, need)
    assert emu.u32(need) == len(emu.cstr(buf)) + 1
    return emu.cstr(buf)


def test_a_bare_name_is_found_in_the_inf_folder_and_a_wrong_signature_is_refused(emu):
    assert open_inf(emu, b"FOUND.INF") != setupapi.INVALID_HANDLE_VALUE
    assert open_inf(emu, b"TEST.INF") == setupapi.INVALID_HANDLE_VALUE
    assert emu.last_error == setupapi.ERROR_FILE_NOT_FOUND
    assert open_inf(emu, b"C:\\OFFICE\\OLD.INF") == setupapi.INVALID_HANDLE_VALUE
    assert emu.last_error == setupapi.ERROR_WRONG_INF_STYLE


def test_fields_are_unquoted_trimmed_and_substituted(emu):
    inf, context = open_inf(emu), emu.alloc(16)
    assert call(emu, "SetupFindFirstLineA", inf, text(emu, b"groups"), text(emu, b"ADDGROUP"), context)
    assert call(emu, "SetupGetFieldCount", context) == 3
    assert [field(emu, context, i) for i in range(4)] == [b"AddGroup", b"First", b'Sec"ond', b"Outlook Shortcuts"]


def test_a_line_of_one_field_has_it_as_its_key(emu):
    inf, context = open_inf(emu), emu.alloc(16)
    assert call(emu, "SetupFindFirstLineA", inf, text(emu, b"Groups"), text(emu, b"lone"), context)
    assert call(emu, "SetupGetFieldCount", context) == 1
    assert field(emu, context, 0) == field(emu, context, 1) == b"Lone"


def test_lines_follow_in_order_to_the_end_of_the_section(emu):
    inf, context = open_inf(emu), emu.alloc(16)
    assert call(emu, "SetupFindFirstLineA", inf, text(emu, b"Groups"), 0, context)
    keys = [field(emu, context, 0)]
    while call(emu, "SetupFindNextLine", context, context):
        keys.append(field(emu, context, 0))
    assert keys == [b"AddGroup", b"Lone", b"Shortcut", b"Octal", b"Bad", b"Percent"]
    assert emu.last_error == setupapi.ERROR_LINE_NOT_FOUND


@pytest.mark.parametrize("key, index, value", [(b"Shortcut", 1, 1), (b"Shortcut", 2, 0x1F), (b"Octal", 1, 8)])
def test_int_fields_read_as_strtol_with_base_0(emu, key, index, value):
    inf, context, out = open_inf(emu), emu.alloc(16), emu.alloc(4)
    call(emu, "SetupFindFirstLineA", inf, text(emu, b"Groups"), text(emu, key), context)
    assert call(emu, "SetupGetIntField", context, index, out) and emu.u32(out) == value


def test_an_int_field_with_other_text_is_invalid_data(emu):
    inf, context, out = open_inf(emu), emu.alloc(16), emu.alloc(4)
    call(emu, "SetupFindFirstLineA", inf, text(emu, b"Groups"), text(emu, b"Bad"), context)
    assert not call(emu, "SetupGetIntField", context, 1, out) and emu.last_error == setupapi.ERROR_INVALID_DATA


def test_double_percent_is_one_and_an_unknown_string_stays(emu):
    inf, context = open_inf(emu), emu.alloc(16)
    call(emu, "SetupFindFirstLineA", inf, text(emu, b"Groups"), text(emu, b"Percent"), context)
    assert (field(emu, context, 1), field(emu, context, 2)) == (b"%", b"%UNKNOWN%")


def test_a_small_buffer_gives_the_size_needed(emu):
    inf, context, need = open_inf(emu), emu.alloc(16), emu.alloc(4)
    call(emu, "SetupFindFirstLineA", inf, text(emu, b"Groups"), text(emu, b"AddGroup"), context)
    assert not call(emu, "SetupGetStringFieldA", context, 3, emu.alloc(4), 4, need)
    assert emu.last_error == setupapi.ERROR_INSUFFICIENT_BUFFER and emu.u32(need) == 18
