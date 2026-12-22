"""Property sheets' and wizards' layout (propsheet._layout), as Wine's COMCTL32 lays them out."""

import struct

import pytest

from windowsharness import propsheet, user32
from windowsharness.emu import Emulator

WS_CHILD, WS_VISIBLE, WS_POPUP = 0x40000000, 0x10000000, 0x80000000


@pytest.fixture
def emu():
    emu = Emulator()
    user32._state(emu)["classes"]["PLAIN"] = user32.WindowClass(
        "PLAIN", 0, 0, python_proc=lambda emu, win, msg, wparam, lparam: user32.default_proc(
            emu, win.hwnd, msg, wparam, lparam))
    return emu


def sheet_with(emu, idents):
    frame = user32.create_window(emu, 0, emu.alloc_bytes(b"PLAIN\0"), emu.alloc_bytes(b"\0"), WS_POPUP, 0, 0, 10,
                                 10, 0, 0, 0, 0)
    for ident in idents:
        user32.create_window(emu, 0, emu.alloc_bytes(b"PLAIN\0"), emu.alloc_bytes(b"\0"), WS_CHILD | WS_VISIBLE,
                             0, 0, 1, 1, frame, ident, 0, 0)
    sheet = propsheet.Sheet(emu, frame, 0, [])
    return sheet, {ident: propsheet._button(emu, sheet, ident) for ident in idents}


def test_a_property_sheet_s_tabs_and_buttons_are_placed_as_wine_places_them(emu):
    """With no pages and base units 6 by 13 (MulDiv rounds): the padding is 4 dialog units (6 by 7 pixels); the tab
    control, at the padding, is one tab row (13 + 2 + 3) and 4 pixels each side; the buttons (75 by 23) end a padding
    from the right and the bottom, each followed by a padding."""
    sheet, buttons = sheet_with(emu, (1, 2, propsheet.IDC_APPLY, propsheet.IDC_TABCONTROL))
    propsheet._layout(emu, sheet, False)
    ws = user32.windows(emu)
    assert ws[buttons[propsheet.IDC_TABCONTROL]].rect == [6, 7, 8, 26]
    assert sheet.page_origin == (10, 29)
    assert [ws[buttons[i]].rect for i in (1, 2, propsheet.IDC_APPLY)] == [
        [-223, 40, 75, 23], [-142, 40, 75, 23], [-61, 40, 75, 23]]
    assert ws[sheet.hwnd].client_size == (20, 70)


def test_a_wizard_s_back_and_next_touch_and_cancel_ends_a_padding_from_the_right(emu):
    """The wizard's buttons are 55 by 14 dialog units (83 by 23 pixels); the padding is 8 dialog units (13 pixels)
    across and down; the client area is the page and 29 dialog units (47 pixels) below it."""
    sheet, buttons = sheet_with(emu, (propsheet.IDC_BACK, propsheet.IDC_NEXT, 2))
    propsheet._layout(emu, sheet, True)
    ws = user32.windows(emu)
    assert [ws[buttons[i]].rect for i in (propsheet.IDC_BACK, propsheet.IDC_NEXT, 2)] == [
        [-275, 11, 83, 23], [-192, 11, 83, 23], [-96, 11, 83, 23]]
    assert ws[sheet.hwnd].client_size == (0, 47)


def test_a_page_s_template_may_end_where_the_program_s_memory_does(emu):
    """A dialog template has no length, so dialogs.template_at reads up to the end of the memory it is in: a template whose last
    byte is the last one mapped is read whole."""
    from windowsharness import dialogs

    text = "Other".encode("utf-16-le") + b"\0\0"
    data = struct.pack("<IIHhhhh", 0x40000000, 0, 0, 1, 2, 30, 40) + b"\0\0\0\0" + text
    page = 0x7E000000
    emu.uc.mem_map(page, 0x1000)
    emu.uc.mem_write(page + 0x1000 - len(data), data)
    template = dialogs.template_at(emu, page + 0x1000 - len(data))
    assert (template.title, template.rect, template.controls) == ("Other", (1, 2, 30, 40), [])


def test_a_page_that_answers_minus_1_as_it_is_shown_is_passed_over(emu, monkeypatch):
    """PSN_SETACTIVE's -1 shows the next page, or the one before when the user goes back; a resource ID shows that
    page (Microsoft's PSN_SETACTIVE, Wine's PROPSHEET_SetCurSel)."""
    sheet, _buttons = sheet_with(emu, (1,))
    sheet.pages, answers = [0, 1, 2, 3], {1: -1}
    monkeypatch.setattr(sheet, "_create", lambda i: sheet.page_windows.setdefault(i, sheet.hwnd), raising=False)
    monkeypatch.setattr(sheet, "notify", lambda code, index=None: answers.get(sheet.current, 0))
    monkeypatch.setattr(sheet, "template_id", lambda i: 100 + i)
    sheet.show(0)
    sheet.show(1)
    assert sheet.current == 2
    sheet.show(1, -1)
    assert sheet.current == 0
    answers[1] = 103
    sheet.show(1)
    assert sheet.current == 3
