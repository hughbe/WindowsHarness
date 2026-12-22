"""A corpus of Outlook 98 rules files, each made by Outlook 98's own Rules Wizard (in OUTLLIB.DLL 8.5, which
rwiz1.ecf names) and saved by its own code: Export Rules writes the export, and OK writes Outlook's own copy.

The runner is o97corpus's (Case, RuleSpec, the steps, build, the parallel runner, the manifest, coverage); this
module gives it what differs for Outlook 98 (o97corpus.Corpus): the world, the rules file, how the Rules Wizard
opens, what its pages offer, and the cases (o98corpus_r1 and later rounds).

    python -m windowsharness.o98corpus --out DIR [--only NAME...] [--coverage FILE] [--jobs N]

writes DIR/<section>/Outlook98_<name>.rwz (the export), Outlook98_<name>_Own.rwz (Outlook's own copy),
DIR/Outlook98Corpus.json and DIR/Outlook98Corpus.md.
"""

from __future__ import annotations

import os
import struct
import sys
from dataclasses import dataclass
from typing import Callable, List, Optional, Sequence, Tuple

from . import exchange, o97corpus as c, user32
from .binary import CACHE_DIR

# ----- the world: real Outlook 98 on its own MAPI ------------------------------------------------------------------
# Outlook 98 (OUTLOOK.EXE, OUTLLIB.DLL) runs on the MAPI its setup installs (MAPI32, MSPST32, CONTAB32) and the Exchange
# 5.5 client from the same setup (EMSMDB32, EMSABP32, EMSUI32) against the Exchange server model. The profile is
# Outlook 97's corpus's: Kim's mailbox (the default store), a Personal Folders file and the Outlook Address Book.
#
# Outlook 98 keeps its own copy of the rules in %APPDATA%\Microsoft\Outlook\<profile name>.RWZ: OUTLLIB reads the
# profile's PR_PROFILE_NAME and adds ".RWZ" to it in the user's Outlook folder (0x6E4546C7). The profile here is
# named "Outlook".
RULES_FILE = "C:\\WINDOWS\\APPLICATION DATA\\MICROSOFT\\OUTLOOK\\OUTLOOK.RWZ"


def new_world(server: Optional[exchange.ExchangeServer] = None, mailbox: bool = True, windows95: bool = False,
              ansi_code_page: Optional[int] = None):
    """Outlook 98 as a user's machine has it, up to the profile, as Outlook 97's corpus makes it
    (o97corpus._new_world); returns the emulator and the server. Outlook 98's Rules Wizard is part of OUTLLIB.DLL,
    so nothing more is installed for it."""
    from . import outlook98

    return c._new_world(server, mailbox, windows95, ansi_code_page, release=outlook98.OUTLOOK98)


# ----- the Rules Wizard --------------------------------------------------------------------------------------------

def _click_drawn(emu, hwnd: int, text: bytes) -> bool:
    """Click the item of an Office command bar (a menu or a bar) whose drawn text is `text`; False if it has none.
    The bar is drawn again and its text's place read from the drawing."""
    user32.invalidate(emu, hwnd)
    start = len(emu.gdi_log)
    user32.send(emu, hwnd, 0x000F)  # WM_PAINT
    drawn = [args for name, _hdc, args, _t in emu.gdi_log[start:] if name == "Text" and args[1] == text]
    if drawn:
        x, y = drawn[0][0]
        user32.click(emu, hwnd, x + 4, y + 4)
    return bool(drawn)


def menu_item(text: bytes):
    """A step: click the item of the open command bar menu whose drawn text is `text`."""
    def step(emu):
        popups = [h for h, w in user32.windows(emu).items() if w.cls.name == "MSOCOMMANDBARPOPUP" and w.visible]
        if not popups:
            raise LookupError("no menu is open")
        if not _click_drawn(emu, popups[-1], text):
            raise LookupError(f"no {text!r} in the menu")
    return step


def menu_texts(emu) -> List[str]:
    """The texts drawn in the open command bar menu, in the order drawn."""
    popup = [h for h, w in user32.windows(emu).items() if w.cls.name == "MSOCOMMANDBARPOPUP" and w.visible][-1]
    user32.invalidate(emu, popup)
    start = len(emu.gdi_log)
    user32.send(emu, popup, 0x000F)  # WM_PAINT
    return [args[1].decode("cp1252", "replace") for name, _hdc, args, _t in emu.gdi_log[start:] if name == "Text"]


def open_menu(text: bytes):
    """A step: click the menu `text` in the active window's menu bar."""
    def step(emu):
        windows = user32.windows(emu)
        active = user32.GetActiveWindow(emu)
        for hwnd, w in list(windows.items()):
            if w.cls.name != "MSOCOMMANDBAR" or w.text != b"Menu Bar" or not w.visible:
                continue
            top = hwnd
            while windows[top].parent:
                top = windows[top].parent
            if top == active and _click_drawn(emu, hwnd, text):
                return
        raise LookupError(f"the active window's menu bar has no {text!r}")
    return step


def to_front(emu) -> None:
    """A step: when none of Outlook's windows is active, a click in its explorer, as a user brings Outlook back
    before using its menus. Outlook loses the activation when it shows a message box with the explorer disabled
    (it disables the explorer itself, so when the box closes Windows has no window of Outlook's to activate, as
    user32.modal_box_closed says)."""
    from .o97corpus_run import click_main_window

    if not user32._state(emu)["active"]:
        emu.events.append(("ClickedToFront",))
        click_main_window(emu)


# Tools (Alt, T), then a click on Rules Wizard... in the menu Office draws; first Outlook is brought to the front if
# it isn't there.
RULES_WIZARD = [to_front, c.keys(c.ALT), c.keys(ord("T")), menu_item(b"Rules Wizard...")]


# OUTLLIB's element definition tables (40-byte records: ID, group, kind, order, string ID, masks and flags, then the
# ID of the text the wizard shows), in the order the wizard lists them: conditions, actions and exceptions.
@dataclass(frozen=True)
class Definitions:
    """Where one release's OUTLLIB.DLL has its definition tables, (address, count) each, for the base the file asks for,
    and the module that holds the texts."""
    base: int
    tables: Tuple[Tuple[int, int], ...]
    strings: str = "OUTLLIB.DLL"


DEFINITIONS = Definitions(0x6E3F0000, ((0x6E4553C8, 27), (0x6E455800, 21), (0x6E455B48, 23)))


def definitions(emu, table: int, layout: Definitions = DEFINITIONS) -> List[tuple]:
    """(element ID, wizard text) of each definition in one of OUTLLIB's tables, read from the loaded DLL."""
    module, strings = emu.module_named("OUTLLIB.DLL"), emu.module_named(layout.strings).strings
    address, count = layout.tables[table]
    out = []
    for i in range(count):
        record = emu.read(address - layout.base + module.base + 40 * i, 40)
        ident, text_id = struct.unpack_from("<I", record, 0)[0], struct.unpack_from("<I", record, 36)[0]
        out.append((ident, strings.get(text_id, "")))
    return out


def row_runs(emu, hwnd: int) -> List[tuple]:
    """For each item of an owner-drawn list box, the text it draws in a plain font and the text it draws underlined
    (a value's placeholder), each joined in the order drawn: each item drawn as the list draws it (WM_DRAWITEM to its
    owner, as o97corpus.line_texts does), with the font of each run read from GDI."""
    from . import dialogs
    from .winapi import HANDLERS

    win = user32.windows(emu)[hwnd]
    st = win.control
    hdc = HANDLERS["GetDC"][0](emu, hwnd)
    line = max(1, st.get("height", 13))
    rows = []
    for i in range(len(st["items"])):
        start = len(emu.gdi_log)
        rect = (0, i * line, win.client_size[0], (i + 1) * line)
        dialogs._draw_item(emu, win, st, dialogs.ODT_LISTBOX, i, 0, hdc, rect, st["items"][i][1])
        runs = [(args[1].decode("cp1252"), bool(args[2].get("underline")))
                for name, _h, args, _t in emu.gdi_log[start:] if name == "Text"]
        rows.append(("".join(t for t, u in runs if not u).strip(), "".join(t for t, u in runs if u)))
    HANDLERS["ReleaseDC"][0](emu, hwnd, hdc)
    return rows


def _outllib_value_point(emu, hwnd: int, line: int, text: Optional[bytes] = None):
    """The middle of a description line's underlined value (the one that is `text`, if given), in the list's client
    area. OUTLLIB fills a value's rectangle (FillRect) just before it draws the value's underlined text, so the list
    is drawn and the rectangle taken whose middle is in the line's own rectangle (LB_GETITEMRECT)."""
    item = emu.alloc(16)
    user32.send(emu, hwnd, 0x0198, line, item)  # LB_GETITEMRECT
    _left, top, _right, bottom = struct.unpack("<4i", emu.read(item, 16))
    user32.invalidate(emu, hwnd)
    start = len(emu.gdi_log)
    user32.send(emu, hwnd, 0x000F)  # WM_PAINT
    log = emu.gdi_log[start:]
    for i, (name, _hdc, args, _t) in enumerate(log[:-1]):
        after = log[i + 1]
        if (name == "FillRect" and after[0] == "Text" and after[2][2].get("underline")
                and (text is None or after[2][1] == text)):
            left, rect_top, right, rect_bottom = args[0]
            if top <= (rect_top + rect_bottom) // 2 < bottom:
                return (left + right) // 2, (rect_top + rect_bottom) // 2
    raise LookupError(f"line {line} of the description has no underlined value{'' if text is None else f' {text!r}'}")


def _matches(template: str, row: tuple) -> bool:
    """Whether a row's runs (row_runs) are a definition's text: its plain runs are the text without %s, and it has
    an underlined placeholder where the text has %s."""
    plain, underlined = row
    return plain == template.replace("%s", "").strip() and bool(underlined) == ("%s" in template)


def _outllib_offered(emu, layout: Definitions = DEFINITIONS) -> list:
    """The element IDs the wizard page's check list offers. OUTLLIB keeps no element in the list's items (their data
    is 0), so each row's drawn runs are matched with the next definition, in the table's order, whose text they
    are (_matches). Modify lists the rule's own elements first, and Create Rule the conditions it has a value of the
    message's for, so a page in neither table's order is matched by _in_any_order."""
    rows = row_runs(emu, c._control(emu, c.CHOICES))
    for table in range(len(layout.tables)):
        defs, found, at = definitions(emu, table, layout), [], 0
        for row in rows:
            while at < len(defs) and not _matches(defs[at][1], row):
                at += 1
            if at == len(defs):
                break
            found.append(defs[at][0])
            at += 1
        if len(found) == len(rows):
            return found
    for table in range(len(layout.tables)):
        found = _in_any_order(definitions(emu, table, layout), rows)
        if found is not None:
            return found
    raise LookupError(f"the check list's rows match no definition table: {rows}")


def _in_any_order(defs: Sequence[tuple], rows: Sequence[tuple]) -> Optional[list]:
    """The element IDs of a page's rows, each row's definition wherever it is in the table, or None if a row has
    none. Two definitions of a table can have one text ("marked as %s": importance, then sensitivity); of those, the
    first is the row whose value ends with "importance"."""
    found = []
    for row in rows:
        ids = [ident for ident, text in defs if ident not in found and _matches(text, row)]
        if not ids:
            return None
        found.append(ids[-1] if len(ids) > 1 and not row[1].endswith("importance") else ids[0])
    return found


# The first page's list of rule types: its first two are the blank rules for received and for sent messages.
CHECK_ARRIVING, CHECK_SENT = 0, 1


def _first_page(spec: c.RuleSpec) -> List[Callable]:
    """Outlook 98's first page: "Check messages when they arrive", or "Check messages after sending" for a rule for
    sent messages. The page has no event of its own: the rule type sets it."""
    index = CHECK_SENT if spec.event == "sent" else CHECK_ARRIVING
    return [c.click(c.TEMPLATES), c.keys(c.HOME)] + [c.keys(c.DOWN)] * index


FILE_NAME = 39  # the File name box of MSO97's Office file dialog (a RICHEDIT20W)


def file_name_box(emu) -> int:
    """The ID of the File name box in the Office file dialog in front, or 0 when none is: the dialog's only
    RICHEDIT20W, which is 39 in MSO97's dialog (FILE_NAME) and 48 in MSO9's."""
    ws = user32.windows(emu)
    active = ws.get(user32.GetActiveWindow(emu))
    if active is None or active.cls.name.upper() != "BOSA_SDM_MSO96":
        return 0
    return next((ws[h].menu for h in active.children if ws[h].cls.name.upper() == "RICHEDIT20W" and ws[h].visible), 0)


def office_file_dialog(path: str, button: int) -> List[Callable]:
    """Steps: the button that opens Office's own file dialog (MSO97's "Save Exported Rules as" or "Import Rules
    from"), then `path` typed over what its File name box holds, and Enter. When Outlook shows a message instead of
    the dialog ("There are no rules defined for export."), nothing is typed."""
    def give_path(emu):
        if file_name_box(emu):
            emu.on_idle.steps[0:0] = c.replace_text(file_name_box, path) + [c.keys(c.ENTER)]
    return [c.click(button), give_path]


def office_file(path: str) -> c.Value:
    """A file picked in Office's own file dialog, which Outlook 98 opens for a reply template and a sound: the file
    is put on the disk first, then its path typed into File name, and Enter."""
    def ready(emu):
        emu.files[path.upper()] = bytearray(b"x")
    return c.Value(c.replace_text(file_name_box, path) + [c.keys(c.ENTER)], {"path": path}, [ready])


# Outlook 98's own Choose Form dialog: its list of libraries and the forms of the one shown (a list view)
FORM_LIBRARIES, FORM_LIST = 4480, 4660
# The library that lists the forms installed on the machine (o97corpus.install_forms)
STANDARD_FORMS = b"Standard Forms Library"


def click_form(name: str):
    """A step: click the row of the Choose Form dialog's list of forms that shows `name`."""
    def step(emu):
        from . import listview

        hwnd = c._control(emu, FORM_LIST)
        win = user32.windows(emu)[hwnd]
        index = [row[0] for row in listview.rows(emu, win)].index(name.encode("cp1252"))
        left, top, _right, bottom = listview.item_rect(emu, win, index)
        user32.click(emu, hwnd, left + 10, (top + bottom) // 2)
    return step


def form(spec: c.FormSpec) -> c.Value:
    """Outlook 98's Choose Form dialog: the Standard Forms Library picked, the form's row clicked; then OK."""
    return c.Value([c.pick_library(FORM_LIBRARIES, STANDARD_FORMS), click_form(spec.name), c.click(c.IDOK)],
                   {"name": spec.name, "messageClass": spec.message_class})


def deferred_done(emu) -> bool:
    """Whether Outlook 98 has nothing in hand from the Deferred Action Folder. OUTLLIB handles the folder itself
    (in Outlook 98, Exchange's Inbox Assistant extension makes no DAFPROCESSORCLASS window): the advise sink on the
    folder's contents table (0x6E774C4B) handles each row a TABLE_ROW_ADDED or TABLE_ROW_MODIFIED notification
    brings, and reads the folder again on TABLE_CHANGED and TABLE_RELOAD, as the notification comes, with no timer
    of its own. So once the server's notifications are fetched and Outlook waits for input, it is done."""
    return True


def wizard_range(module):
    """OUTLLIB.DLL's code that is the Rules Wizard's: not separable by section, so the whole .text."""
    return c.text_section(module)


def cases() -> List[c.Case]:
    from . import o98corpus_r1

    return o98corpus_r1.cases()


INTRO = ["Rules files made by Outlook 98's own Rules Wizard (in `OUTLLIB.DLL` 8.5), run in the emulator harness "
         "(`windowsharness/o98corpus.py`). Each case is a user's steps in the wizard and its window. "
         "`Outlook98_<section>_<case>.rwz` is what Export Rules wrote, and `_Own.rwz` is Outlook 98's own copy, "
         "which OK writes, in `%APPDATA%\\Microsoft\\Outlook\\<profile name>.RWZ`. Outlook 98's own copy starts "
         "with a rule of its own, `#NET FOLDERS#` (`0x00E7` and `0x0141`, turned off), which Export Rules leaves out. "
         "`Outlook98Corpus.json` says what was typed in for each case; its `rules` are the export's.", "",
         "Outlook 98 ran on the MAPI its setup installs: MAPI32, Personal Folders, the Outlook Address Book and the "
         "Exchange 5.5 client, and `AdContac.dll` as the custom action. Only the Exchange server is the harness's "
         "model, built from the Exchange protocol documents.", ""]

SECTIONS = {
    "Conditions": "Every condition the new-rule wizard offers, alone. `_Sent` cases are in a rule for sent messages.",
    "Actions": "Every action the new-rule wizard offers, alone. `_Sent` cases are in a rule for sent messages.",
    "Exceptions": "Every exception the new-rule wizard offers, alone. `_Sent` cases are in a rule for sent messages.",
    "Rules": "A rule with no conditions, and \"stop processing more rules\".",
    "Options": "Export then Import, the rules file Outlook keeps itself, and an Outlook 97 file imported.",
}

OUTLOOK98 = c.Corpus(
    prefix="Outlook98", module="windowsharness.o98corpus", new_world=new_world, rules_file=RULES_FILE,
    rules_wizard=RULES_WIZARD, wizard_module="OUTLLIB.DLL", wizard_range=wizard_range, offered=_outllib_offered,
    value_point=_outllib_value_point, file_dialog=office_file_dialog, first_page=_first_page, cases=cases,
    timings=os.path.join(CACHE_DIR, "o98corpus-timings.json"), intro=INTRO,
    sections=SECTIONS, deferred_done=deferred_done, case_seconds=600.0)
CORPUS = OUTLOOK98


if __name__ == "__main__":
    from windowsharness import o98corpus  # the package's module, whose functions --jobs's workers find

    sys.exit(c.main(corpus=o98corpus.OUTLOOK98))
