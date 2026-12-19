"""The Open and Save As dialogs' helpers (comdlg32.py), checked against Wine's COMDLG32 (dlls/comdlg32/filedlg.c)."""

import struct

import pytest

from windowsharness import comdlg32, filesystem, shell32, user32
from windowsharness.emu import Emulator

WS_CHILD, WS_VISIBLE, WS_POPUP = 0x40000000, 0x10000000, 0x80000000


@pytest.fixture
def emu():
    emu = Emulator()
    user32._state(emu)["classes"]["PLAIN"] = user32.WindowClass(
        "PLAIN", 0, 0, python_proc=lambda emu, win, msg, wparam, lparam: user32.default_proc(
            emu, win.hwnd, msg, wparam, lparam))
    return emu


def window(emu, x, y, w, h, parent=0, ident=0):
    style = WS_VISIBLE | (WS_CHILD if parent else WS_POPUP)
    return user32.create_window(emu, 0, emu.alloc_bytes(b"PLAIN\0"), emu.alloc_bytes(b"\0"), style, x, y, w, h,
                                parent, ident, 0, 0)


def test_a_drive_and_a_relative_name_starts_from_the_current_directory_on_that_drive(emu):
    """Wine keeps a typed name with a drive letter as it is (COMDLG32_GetCanonicalPath), and the file system
    resolves "C:name" from the current directory when it is on drive C, else from the drive's root
    (RtlGetFullPathName). Other names are taken from the open folder."""
    filesystem.create_directory(emu, "C:\\WORK")
    filesystem.set_cwd(emu, "C:\\WORK")
    assert comdlg32._resolve(emu, "C:\\OTHER", "C:notes.txt") == "C:\\WORK\\notes.txt"
    assert comdlg32._resolve(emu, "C:\\OTHER", "D:notes.txt") == "D:\\notes.txt"
    assert comdlg32._resolve(emu, "C:\\OTHER", "notes.txt") == "C:\\OTHER\\notes.txt"
    assert comdlg32._resolve(emu, "C:\\OTHER", "\\top.txt") == "C:\\top.txt"


def test_the_child_dialog_s_controls_are_placed_around_stc32(emu):
    """Wine's ArrangeCtrlPositions: stc32 (10, 5, 100 by 50) is sized to the dialog's client area (300 by 200); a
    child control right of stc32 moves right by 300 - 110, one at or below its bottom moves down by 200 - 50; the
    dialog's own controls move by stc32's corner; and the dialog grows by the child's size beyond stc32's."""
    dialog = window(emu, 0, 0, 300, 200)
    own = window(emu, 10, 10, 40, 14, dialog, comdlg32.IDOK)
    child = window(emu, 0, 0, 150, 80, dialog)
    stc32 = window(emu, 10, 5, 100, 50, child, comdlg32.STC32)
    right = window(emu, 120, 10, 20, 10, child, 0x500)
    below = window(emu, 5, 60, 20, 10, child, 0x501)
    comdlg32._arrange(emu, child, dialog, False)
    ws = user32.windows(emu)
    assert ws[stc32].rect == [10, 5, 300, 200]
    assert ws[right].rect[:2] == [310, 10] and ws[below].rect[:2] == [5, 210]
    assert ws[own].rect[:2] == [20, 15]
    assert ws[dialog].rect[2:] == [350, 230]


def test_without_stc32_the_child_s_controls_go_below_the_dialog_s_own(emu):
    """With no stc32, every child control moves down by the dialog's client height, and the dialog grows by the
    child's height."""
    dialog = window(emu, 0, 0, 300, 200)
    child = window(emu, 0, 0, 300, 40, dialog)
    control = window(emu, 8, 6, 20, 10, child, 0x500)
    comdlg32._arrange(emu, child, dialog, False)
    ws = user32.windows(emu)
    assert ws[control].rect[:2] == [8, 206] and ws[dialog].rect[2:] == [300, 240]


def test_cdm_getfolderidlist_copies_the_open_folder_s_item_id_list_if_it_fits(emu):
    """Wine answers CDM_GETFOLDERIDLIST with the list's size (ILGetSize) and copies the list only when wParam has
    room for it."""
    filesystem.create_directory(emu, "C:\\WORK")
    dialog = window(emu, 0, 0, 300, 200)
    win = user32.windows(emu)[dialog]
    win.extra = bytearray(4)  # DWL_MSGRESULT
    win.__dict__["file_dialog"] = {"folder": "C:\\WORK", "flags": comdlg32.OFN_EXPLORER, "hook": 0}
    buffer = emu.alloc(256)
    comdlg32._proc(emu, dialog, comdlg32.CDM_GETFOLDERIDLIST, 4, buffer)
    size = struct.unpack_from("<I", user32.windows(emu)[dialog].extra, 0)[0]
    assert size > 4 and emu.read(buffer, 4) == bytes(4)
    comdlg32._proc(emu, dialog, comdlg32.CDM_GETFOLDERIDLIST, 256, buffer)
    items = shell32.read_pidl(emu, buffer)
    assert shell32.path_of(items) == "C:\\WORK" and sum(len(i) + 2 for i in items) + 2 == size


def test_get_file_title_keeps_the_extension_and_refuses_folders_and_wildcards(emu):
    """Wine's GetFileTitleW: the name after the last \\, / or :, extension kept; the size it needs when the buffer is
    too small; -1 for an empty name, a wildcard or a name ending in a separator."""
    from windowsharness import other

    buffer = emu.alloc(32)

    def title(path, size=32):
        return other.GetFileTitleA(emu, emu.alloc_bytes(path + b"\0"), buffer, size)

    assert title(b"C:\\RULES\\Office.rwz") == 0 and emu.cstr(buffer) == b"Office.rwz"
    assert title(b"A:Office.rwz") == 0 and emu.cstr(buffer) == b"Office.rwz"
    assert title(b"C:\\RULES\\Office.rwz", 5) == 11
    assert [title(p) for p in (b"", b"C:\\RULES\\", b"C:", b"C:\\*.rwz")] == [0xFFFFFFFF] * 4


def test_choose_font_clears_the_no_selection_flags_for_what_the_script_picks():
    """CF_NOFACESEL (0x80000), CF_NOSTYLESEL (0x100000) and CF_NOSIZESEL (0x200000) stay set for a part of the font
    the script doesn't name, and are cleared for one it does."""
    from windowsharness import other

    emu = Emulator()
    logfont = emu.alloc_bytes(bytes(60))
    flags = 0x80000 | 0x100000 | 0x200000

    def choose(choice):
        cf = emu.alloc_bytes(struct.pack("<3I2iI", 0x3C, 0, 0, logfont, 120, flags) + bytes(0x3C - 24))
        emu.state.setdefault("dialog_scripts", {})["CHOOSEFONT"] = lambda current: dict(choice)
        assert other.ChooseFontA(emu, cf) == 1
        return emu.u32(cf + 20)

    assert choose({"face": "Arial"}) == 0x100000 | 0x200000
    assert choose({"points": 10}) == 0x80000 | 0x100000
    assert choose({"bold": True}) == 0x80000 | 0x200000
    assert choose({"face": "Arial", "points": 10, "italic": False}) == 0


def test_choose_font_keeps_what_the_script_doesn_t_name():
    """A script that names only the size leaves the face, weight and italic the dialog opened with."""
    from windowsharness import other

    emu = Emulator()
    logfont = emu.alloc_bytes(struct.pack("<5i8B", -19, 0, 0, 0, 700, 1, 0, 0, 0, 3, 2, 1, 0x22) + b"Times New Roman" + bytes(17))
    cf = emu.alloc_bytes(struct.pack("<3I2iI", 0x3C, 0, 0, logfont, 140, 0) + bytes(0x3C - 24))
    emu.state.setdefault("dialog_scripts", {})["CHOOSEFONT"] = lambda current: {"points": 20}
    assert other.ChooseFontA(emu, cf) == 1
    chosen = emu.read(logfont, 60)
    assert struct.unpack_from("<i", chosen, 16)[0] == 700 and chosen[20] == 1
    assert chosen[28:].split(b"\0")[0] == b"Times New Roman"
    assert emu.u32(cf + 16) == 200
