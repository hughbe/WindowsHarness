"""SHELL32's item ID lists and system image list (shell32.py), laid out as Wine's shell lays out its own."""

import struct

from windowsharness import filesystem, shell32
from windowsharness.emu import Emulator


def test_a_path_s_items_are_wine_s_drive_and_file_structures():
    """A drive item is PT_DRIVE1 and a 20-byte szDriveName; a folder or file item is its type, a 0 byte, the size,
    an MS-DOS date and time, the attributes, then the long name and an empty 8.3 name (Wine's pidl.h)."""
    emu = Emulator()
    filesystem.create_directory(emu, "C:\\WORK")
    emu.files["C:\\WORK\\NOTES.TXT"] = b"hello"
    items = shell32.read_pidl(emu, shell32.pidl_for_path(emu, "C:\\WORK\\NOTES.TXT"))
    root, drive, folder, file = items
    assert root[0] == 0x1F and drive == b"\x2FC:\\" + bytes(17) + b"\0\0"
    assert folder[:2] == b"\x31\0" and struct.unpack_from("<IHHH", folder, 2)[0::3] == (0, 0x10)
    assert folder[12:] == b"WORK\0\0"
    size, date, _time, _attributes = struct.unpack_from("<IHHH", file, 2)
    assert file[0] == 0x32 and size == 5 and date and file[12:] == b"NOTES.TXT\0\0"
    assert shell32.path_of(items) == "C:\\WORK\\NOTES.TXT"
    missing = shell32.file_item(emu, "GONE", "C:\\WORK\\GONE", False)  # a special folder not made yet
    assert struct.unpack_from("<IHHH", missing, 2)[3] == 0


def test_the_system_image_list_starts_with_the_file_icon_and_adds_others_when_asked():
    """Wine's system image list holds the generic file icon at 0 (SIC_Initialize); a file with no icon of its own
    gets 0, and a folder's or a drive's icon is appended the first time one is asked for."""
    emu = Emulator()
    filesystem.create_directory(emu, "C:\\WORK")
    assert shell32.icon_index(emu, "C:\\WORK\\NOTES.TXT", False) == 0
    assert shell32.icon_index(emu, "D:\\", True) == 1
    assert shell32.icon_index(emu, "C:\\WORK", True) == 2
    assert shell32.icon_index(emu, "C:\\", True) == 1


def test_shell_execute_starts_the_command_wine_finds_for_the_file():
    """Wine's SHELL_execute: a program is started itself (33); a document with no class command is SE_ERR_NOASSOC;
    a folder is "explorer" with the folder, which fails as CreateProcess does when explorer.exe isn't there; a URL
    with no protocol command is SE_ERR_NOASSOC; a missing file is SE_ERR_FNF."""
    emu = Emulator()
    emu.files["C:\\TOOLS\\RUN.EXE"] = b"MZ"
    emu.files["C:\\TOOLS\\NOTES.XYZ"] = b"text"
    filesystem.create_directory(emu, "C:\\WORK")
    assert shell32.shell_execute(emu, "open", "C:\\TOOLS\\RUN.EXE", "-x", "", 1) == 33
    assert ("StartProgram", '"C:\\TOOLS\\RUN.EXE" -x', "C:\\TOOLS\\RUN.EXE") in emu.events
    assert shell32.shell_execute(emu, "open", "C:\\TOOLS\\NOTES.XYZ", "", "", 1) == shell32.SE_ERR_NOASSOC
    assert shell32.shell_execute(emu, "open", "C:\\WORK", "", "", 1) == shell32.SE_ERR_FNF
    assert shell32.shell_execute(emu, "open", "http://example.com/", "", "", 1) == shell32.SE_ERR_NOASSOC
    assert shell32.shell_execute(emu, "open", "C:\\NOPE.DOC", "", "", 1) == shell32.SE_ERR_FNF


def test_extract_icon_tells_a_file_with_no_icons_from_one_that_is_not_there():
    """ExtractIcon (Microsoft's page): 1 for a file that isn't a program, library or icon file, NULL for a missing
    file or an index past its icons, the count for index -1; an icon file counts the images its header lists."""
    emu = Emulator()
    emu.files["C:\\NOTES.TXT"] = bytearray(b"Some notes.")
    emu.files["C:\\TWO.ICO"] = bytearray(b"\0\0\1\0\2\0" + bytes(32))
    assert shell32.extract_icon(emu, "C:\\NOTES.TXT", 0) == 1
    assert shell32.extract_icon(emu, "C:\\GONE.EXE", 0) == 0
    assert shell32.extract_icon(emu, "C:\\TWO.ICO", 0xFFFFFFFF) == 2
    assert shell32.extract_icon(emu, "C:\\TWO.ICO", 1) >= 2
    assert shell32.extract_icon(emu, "C:\\TWO.ICO", 2) == 0
    # ExtractAssociatedIcon's search: a text file with no program for its type has no icon
    assert shell32.associated_icon(emu, "C:\\NOTES.TXT")[0] == 0


def test_programs_may_show_notifications():
    emu = Emulator()
    state = emu.alloc(4)
    assert shell32.SHQueryUserNotificationState(emu, state) == 0 and emu.u32(state) == 5  # QUNS_ACCEPTS_NOTIFICATIONS
