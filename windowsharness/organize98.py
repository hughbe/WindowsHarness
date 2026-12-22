"""The Junk E-Mail part of Outlook 98's Organize pane (Tools > Organize), without Internet Explorer.

The pane is a web page, ORG.HTM in OUTLWVW.DLL's resources, which Outlook shows with Internet Explorer 4's MSHTML.DLL.
The harness doesn't have Internet Explorer, so the pane itself can't be shown: Outlook 98 fails to load WININET.DLL
when it opens it. What the page does when its buttons are clicked is little: each button sends Outlook a command as a
link, outlcmd://changejunkemail/turnon/ and so on, and Outlook reads the page's lists and shows or hides its parts.

`command` gives such a command to OUTLLIB.DLL's own handler of the page's links, in the running Outlook. The object the
handler belongs to is made with its own constructor and given what Outlook gives it (the explorer, the view and the
window). `Page` holds the parts of the page the handler reads and changes, as ORG.HTM's script sets them up, and
answers OUTLLIB's functions that would ask MSHTML's document for them. Everything else that runs is Outlook's code.

ORG.HTM's lists, the same for Junk and Adult Content messages: "move" or "color" (color picked), the folder (Junk E-Mail,
Deleted Items or Other Folder...) and the color (one of 16)."""

from __future__ import annotations

import struct
from dataclasses import dataclass, field
from typing import Callable, Dict, List

from . import user32

BASE = 0x6E3F0000  # OUTLLIB.DLL 8.5's preferred base, which the addresses here are for
CONSTRUCTOR, HANDLER = 0x6E459A85, 0x6E451783  # of the object behind the page; HANDLER(command, without outlcmd://)
OBJECT_SIZE = 0x58
EXPLORER = 0x6E866038  # OUTLLIB's pointer to the active explorer
EXPLORER_VIEW = 0x284  # the explorer's view, which 0x6E459ADD keeps in the object
MOVE, COLOR = 0, 1  # junk_action_sel's choices
JUNK_FOLDER, DELETED_ITEMS, OTHER_FOLDER = 0, 1, 2  # junk_action_folder's


@dataclass
class Page:
    """The parts of ORG.HTM the handler uses, by ID: each list's choices and the one picked, and which divisions are
    shown."""
    lists: Dict[str, List[str]] = field(default_factory=lambda: {
        f"{kind}_action_{name}": list(items) for kind in ("junk", "adult")
        for name, items in (("sel", ("move", "color")), ("folder", ("Junk E-Mail", "Deleted Items", "Other Folder...")),
                            ("color", ("color",) * 16))})
    picked: Dict[str, int] = field(default_factory=lambda: {
        "junk_action_sel": COLOR, "adult_action_sel": COLOR, "junk_action_folder": 0, "adult_action_folder": 0,
        "junk_action_color": 8, "adult_action_color": 8})
    shown: Dict[str, bool] = field(default_factory=lambda: {
        "spam1offdiv": True, "spam1ondiv": False, "spam2offdiv": True, "spam2ondiv": False,
        "spamtiptext1": True, "spamtiptext2": False})


def _answers(emu, page: Page) -> Dict[int, tuple]:
    """{OUTLLIB's function that asks the page's document: (what it returns, its number of arguments)}. Each takes an
    element's ID first, and returns S_OK."""
    def name(address: int) -> str:
        return emu.cstr(address).decode("ascii")

    def is_shown(emu, ident, out):
        emu.put_u32(out, int(page.shown[name(ident)]))
        return 0

    def picked(emu, ident, out):
        emu.put_u32(out, page.picked[name(ident)])
        return 0

    def length(emu, ident, out):
        emu.put_u32(out, len(page.lists[name(ident)]))
        return 0

    def pick(emu, ident, index):
        page.picked[name(ident)] = index
        return 0

    def remove(emu, ident, index):
        del page.lists[name(ident)][index]
        return 0

    def text(emu, ident, out, index):
        data = page.lists[name(ident)][index].encode("cp1252") + b"\0"
        from .other import CoTaskMemAlloc

        address = CoTaskMemAlloc(emu, len(data))
        emu.write(address, data)
        emu.put_u32(out, address)
        return 0

    def insert(emu, ident, _value, label, index):
        page.lists[name(ident)].insert(index, emu.cstr(label).decode("cp1252"))
        return 0

    def show(emu, ident, on):
        page.shown[name(ident)] = bool(on)
        return 0

    return {0x6E7D0416: (is_shown, 2), 0x6E7D01AA: (picked, 2), 0x6E457BFC: (length, 2), 0x6E45770A: (pick, 2),
            0x6E7D0210: (remove, 2), 0x6E7D02F0: (text, 3), 0x6E457524: (insert, 4), 0x6E40249A: (show, 2)}


def _at(emu, address: int) -> int:
    return address - BASE + emu.module_named("OUTLLIB.DLL").base


def _pane(emu, page: Page) -> int:
    """The object behind the page, as Outlook makes it when it opens the pane (0x6E41F0F7 for ORG.HTM): its own
    constructor, then its explorer, its parent window and the explorer's view (0x6E459ADD and 0x6E4593CE set them). The
    page's document is any value but 0, as only `_answers`'s functions use it. OUTLLIB's functions that ask the document
    are led to `_answers`'s."""
    pane = emu.alloc(OBJECT_SIZE)
    emu.write(pane, bytes(OBJECT_SIZE))
    emu.call(_at(emu, CONSTRUCTOR), this=pane)
    explorer = emu.u32(_at(emu, EXPLORER))
    view = emu.u32(explorer + EXPLORER_VIEW)
    emu.call(emu.u32(emu.u32(view) + 4), view)  # AddRef
    window = next(h for h, w in user32.windows(emu).items()
                  if not w.parent and w.visible and w.cls.name == "RCTRL_RENWND32")
    for offset, value in ((0x04, pane), (0x08, explorer), (0x14, window), (0x48, view)):
        emu.put_u32(pane + offset, value)
    for address, (fn, nargs) in _answers(emu, page).items():
        stub = emu.add_stub("ORG.HTM", f"{fn.__name__}@{address:08X}", fn, nargs)
        at = _at(emu, address)
        emu.write(at, b"\xe9" + struct.pack("<I", (stub - at - 5) & 0xFFFFFFFF))  # jmp stub
    return pane


def run(emu, text: str, page: Page) -> int:
    """Follow the page's link outlcmd://<text>; returns the handler's HRESULT."""
    command = text.encode("utf-16-le") + b"\0\0"
    address = emu.alloc(len(command))
    emu.write(address, command)
    return emu.call(_at(emu, HANDLER), address, this=_pane(emu, page))


def command(text: str, page: Page) -> Callable:
    """A step: the page's link outlcmd://<text> followed, with the page as `page` has it."""
    def step(emu):
        result = run(emu, text, page)
        if result & 0x80000000:
            raise RuntimeError(f"outlcmd://{text} failed: 0x{result:08X}")
    return step
