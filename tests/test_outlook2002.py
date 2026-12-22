"""Outlook 2002 (outlook2002.py) installed as its Windows Installer packages say, without a product key: it asks for the
key as it starts, before it logs on to MAPI, and ends itself when it gets none."""

import hashlib
import struct

import pytest

from windowsharness import binary, msi, outlook97, outlook2002, registry
from windowsharness.emu import Emulator
from windowsharness.outlook2002_files import OUTLOOK2002_FILES

PRODUCT = "{901A0409-6000-11D3-8CFE-0050048383C9}"


def test_the_package_puts_outlook_s_files_where_setup_does():
    p = outlook2002.package()
    assert p.path("OUTLLIB.DLL").upper() == (outlook2002.OFFICE + "\\OUTLLIB.DLL").upper()
    assert p.path("OUTLLIBR.DLL").upper() == (outlook2002.OFFICE + "\\1033\\OUTLLIBR.DLL").upper()
    installed, advertised = outlook2002.features()
    assert set(outlook2002.USER_FEATURES) <= set(installed)
    assert not set(installed) & set(advertised)
    with open(binary.path("OL2002/OUTLLIB.DLL"), "rb") as f:
        assert hashlib.sha256(f.read()).hexdigest() == OUTLOOK2002_FILES["OUTLLIB.DLL"]


def test_the_package_accepts_windows_nt_4_with_service_pack_6():
    properties = outlook2002.package().properties
    assert (str(properties["MINNTVERSION"]), str(properties["MINSPVERSION"])) == ("4", "6")


def test_install_writes_what_the_packages_say_and_registers_no_user():
    emu = Emulator()
    outlook2002.install(emu)
    files = {f.upper() for f in emu.files}
    assert (outlook2002.OFFICE + "\\OUTLOOK.EXE").upper() in files
    assert (outlook2002.SYSTEM + "\\MAPI32.DLL").upper() in files
    values = {k[1].upper(): v for k, v in registry.table(emu).items()}
    assert any("Microsoft Outlook" in str(v) for v in values["SOFTWARE\\CLIENTS\\MAIL"].values())
    assert not emu.state.get("product_users", {}).get(PRODUCT)
    names = {str(n).upper() for v in values.values() for n in v}
    assert not names & {"DIGITALPRODUCTID", "PRODUCTID"}  # setup makes both from the key


def test_the_first_run_dialog_without_a_product_key():
    """MsiCollectUserInfo shows the package's dialog and fails as the user's Cancel does, and registers nobody."""
    emu = Emulator()
    outlook2002.install(emu)
    ask, _ = emu.handlers["MsiCollectUserInfoW"]
    assert ask(emu, emu.alloc_bytes((PRODUCT + "\0").encode("utf-16-le"))) == msi.ERROR_INSTALL_USEREXIT
    name, product, title, texts, pressed = emu.events[-1]
    assert (name, product, title, pressed) == ("MsiCollectUserInfo", PRODUCT, "Microsoft Outlook 2002 Setup", "Cancel")
    assert any("25-character Product Key" in text for text in texts)
    assert not emu.state.get("product_users", {}).get(PRODUCT)
    other = "{00000000-0000-0000-0000-000000000001}\0".encode("utf-16-le")
    assert ask(emu, emu.alloc_bytes(other)) == msi.ERROR_UNKNOWN_PRODUCT


@pytest.mark.parametrize("profile", ["Outlook", None])
def test_outlook_ends_itself_when_it_gets_no_product_key(profile):
    emu = outlook2002.emulator(profile=profile)
    stopped = outlook97.start(emu)
    assert outlook2002.ended_without_product_key(stopped), stopped
    assert [e[-1] for e in emu.events if e[0] == "MsiCollectUserInfo"] == ["Cancel"]
    assert emu.messages == []


def test_wide_string_copies():
    emu = Emulator()
    copy, join = emu.handlers["lstrcpyW"][0], emu.handlers["lstrcatW"][0]
    to = emu.alloc(64)
    assert copy(emu, to, emu.alloc_bytes("Rules\0".encode("utf-16-le"))) == to
    assert join(emu, to, emu.alloc_bytes(" Wizard\0".encode("utf-16-le"))) == to
    assert emu.read(to, 26).decode("utf-16-le") == "Rules Wizard\0"


def test_font_data_is_the_selected_font_s_file():
    from windowsharness import fonts, gdi32

    emu = Emulator()
    hdc = emu.handlers["CreateCompatibleDC"][0](emu, 0)
    emu.handlers["SelectObject"][0](emu, hdc, gdi32.new_font(emu, -13, b"Tahoma"))
    get, _ = emu.handlers["GetFontData"]
    head = struct.unpack("<I", b"head")[0]
    size = get(emu, hdc, head, 0, 0, 0)
    assert size == 54
    buffer = emu.alloc(size)
    assert get(emu, hdc, head, 12, buffer, 4) == 4
    assert emu.read(buffer, 4) == bytes.fromhex("5f0f3cf5")  # the head table's magic number
    assert get(emu, hdc, 0, 0, 0, 0) == len(fonts.data("Tahoma", False, False))
    assert get(emu, hdc, struct.unpack("<I", b"none")[0], 0, 0, 0) == 0xFFFFFFFF
