"""The page of Outlook 98's Organize pane as organize98 stands in for it: what its functions answer Outlook."""

from windowsharness import organize98


def test_the_page_s_lists_answer_and_change_as_outlook_asks(emulator):
    """The starting page is ORG.HTM's: "move" and "color" with color picked, the folder list with "Junk E-Mail" first and
    16 colors, and the turn-on division shown. Each answer returns S_OK and gives its value through a pointer."""
    emu, page = emulator, organize98.Page()
    answers = {fn.__name__: fn for fn, _ in organize98._answers(emu, page).values()}
    out, label = emu.alloc(4), emu.alloc(32)

    def ident(name):
        address = emu.alloc(len(name) + 1)
        emu.write(address, name.encode() + b"\0")
        return address
    action, folder = ident("junk_action_sel"), ident("junk_action_folder")
    assert answers["picked"](emu, action, out) == 0 and emu.u32(out) == organize98.COLOR
    assert answers["length"](emu, folder, out) == 0 and emu.u32(out) == 3
    assert answers["text"](emu, folder, out, organize98.JUNK_FOLDER) == 0
    assert emu.cstr(emu.u32(out)) == b"Junk E-Mail"
    emu.write(label, b"Projects\0")
    assert answers["insert"](emu, folder, 0, label, 1) == 0 and answers["pick"](emu, folder, 1) == 0
    assert answers["remove"](emu, folder, 0) == 0
    assert page.lists["junk_action_folder"] == ["Projects", "Deleted Items", "Other Folder..."]
    assert page.picked["junk_action_folder"] == 1 and page.lists["adult_action_folder"][0] == "Junk E-Mail"
    on = ident("spam1ondiv")
    assert answers["show"](emu, on, 1) == 0 and answers["is_shown"](emu, on, out) == 0 and emu.u32(out) == 1
