"""Outlook 98 (outlook98.py) installed from its CD and run with its own MAPI: it starts, the name a user picks for
an ambiguous name typed in To is kept in its nickname cache, the profile's .NICK file, and a new message closed
without saving leaves Outlook running, also when Outlook is started again on the same machine."""

import struct

from windowsharness import outlook97, outlook98, user32
from windowsharness.o98corpus import to_front
from windowsharness.emu import Emulator

CTRL, ALT, TAB, ESC = 0x11, 0x12, 0x09, 0x1B
NICK = 0x6001001E  # the nickname, each row's first property


def test_right_click_queues_the_right_button_at_the_point():
    emu = Emulator()
    user32._state(emu)["classes"]["PLAIN"] = user32.WindowClass("PLAIN", 0, 0, python_proc=lambda *a: 0)
    hwnd = user32.create_window(emu, 0, emu.alloc_bytes(b"PLAIN\0"), 0, 0x80000000, 10, 20, 100, 100, 0, 0, 0, 0)
    user32.right_click(emu, hwnd, 8, 6)
    assert user32._state(emu)["queue"][-3:] == [(hwnd, 0x0200, 0, 6 << 16 | 8), (hwnd, 0x0204, 2, 6 << 16 | 8),
                                                (hwnd, 0x0205, 0, 6 << 16 | 8)]


def test_outlook_98_files_are_its_own():
    emu = Emulator()
    emu.outlook_release = outlook98.OUTLOOK98
    assert outlook97.installed_copy(emu, "OUTLLIB.DLL") == "OL98/OUTLLIB.DLL"
    assert outlook97.installed_copy(emu, "MAPI32.DLL") == "OL98/MAPI32.DLL"
    assert outlook97.installed_copy(emu, "OLEAUT32.DLL") == "OLEAUT32.DLL"  # not in Outlook 98's packages
    assert outlook97.cd_libraries(emu)["EXSEC32.DLL"] is None


def _rows(data: bytes):
    """The nickname cache's rows as [(nickname, PR_EMAIL_ADDRESS)]: a count of rows, then each row's count of
    properties and its properties, each a 16-byte SPropValue followed by a string's or binary's count and bytes."""
    rows, at = [], 4
    for _ in range(struct.unpack_from("<I", data)[0]):
        count, at = struct.unpack_from("<I", data, at)[0], at + 4
        values = {}
        for _ in range(count):
            tag, at = struct.unpack_from("<I", data, at)[0], at + 16
            if tag & 0xFFFF in (0x001E, 0x0102):
                size = struct.unpack_from("<I", data, at)[0]
                values[tag], at = data[at + 4:at + 4 + size], at + 4 + size
            elif tag & 0xFFFF == 0x0048:
                at += 16
        rows.append((values[NICK].rstrip(b"\0"), values[0x3003001E].rstrip(b"\0")))
    return rows


def _to_box(emu):
    ws = user32.windows(emu)
    for w in ws.values():
        if w.cls.name == "#DIALOG" and w.visible:
            for i, k in enumerate(w.children[:-1]):
                if ws[k].cls.name == "STATIC" and ws[k].text == b"To":
                    return w.children[i + 1]
    return None


def test_a_name_picked_for_an_ambiguous_name_is_kept_in_the_nickname_file():
    """Two contacts are named Alice. "Alice" typed in a new message's To box is checked when the cursor leaves it
    and is ambiguous; a right click on it offers both, and Alice Smith is picked. Outlook keeps "Alice" with Alice
    Smith's address in its nickname cache and writes the cache to the profile's .NICK file when it ends: its path
    in AutoNameCheck's NicknamePath value, in Outlook's folder under Application Data. The message is closed
    without saving; Outlook disables its windows around "Do you want to save changes?", so none of them is active
    when the box closes, and Outlook is clicked before File > Exit, as a user would (o98corpus.to_front)."""
    from windowsharness import realmapi as rm
    from windowsharness.o97corpus import keys, typed

    emu = outlook98.emulator()
    rm.initialize(emu)
    rm.add_service(emu, "Outlook", "CONTAB", "Outlook Address Book", {})
    rm.uninitialize(emu)
    menu = []

    def contacts(emu):
        store = rm.default_store(emu, rm.shared_session(emu))
        folder = rm.folders_by_name(emu, store)["Contacts"]
        rm.create_contact(emu, folder, "Alice Example", "alice@example.com")
        rm.create_contact(emu, folder, "Alice Smith", "asmith@example.com")

    def underlined(emu):  # the name check has looked the typed name up in the nickname cache
        return emu.state.get("checked", False)

    def pick(emu):
        def choose(items):
            menu.extend((i["text"] or b"").replace(b"&", b"") for i in items)
            return next(i["id"] for i in items if (i["text"] or b"").startswith(b"Alice Smith"))
        emu.state["popup_menu_choice"] = choose
        user32.right_click(emu, _to_box(emu), 8, 6)

    from unicorn import UC_HOOK_CODE

    FIND = 0x6E7666D6  # OUTLLIB 8.5's lookup of a typed name in the cache, which the name check calls
    emu.uc.hook_add(UC_HOOK_CODE, lambda uc, a, s, u: emu.state.__setitem__("checked", True), None, FIND, FIND)
    steps = outlook97.drive(emu, [ESC, contacts, keys(CTRL, ord("N")), typed("Alice"), keys(TAB), keys(TAB),
                                  typed("Hello"), outlook97.until(underlined, "the name check"), pick,
                                  ESC, keys(ord("N")), to_front, keys(ALT), keys(ord("F")), keys(ord("X"))])
    stopped = outlook97.start(emu)
    assert stopped.kind == "exit" and not steps, (stopped, emu.messages)
    assert menu[:2] == [b"Alice Example (E-mail)", b"Alice Smith (E-mail)"]
    assert outlook98.nickname_path(emu) == "C:\\WINDOWS\\APPLICATION DATA\\Microsoft\\Outlook\\Outlook.NICK"
    assert _rows(outlook98.nickname_cache(emu)) == [(b"Alice", b"asmith@example.com")]


def test_a_new_message_closed_without_saving_in_outlook_started_again():
    """Outlook started, ended and started again on the same machine (outlook97.start_on). In each session a new
    message is typed in, closed with Esc, and "Do you want to save changes?" answered No. The subject box losing
    the focus as Outlook disables its windows posts a message to the form; Windows' MessageBox, a modal dialog,
    handles it before the user answers, while the message's item is still there. Outlook disables its windows
    around the box, so none of them is active when it closes; Outlook is clicked (o98corpus.to_front), and each
    session then ends with File > Exit."""
    from windowsharness.o97corpus import keys, typed

    kept = None
    for _ in range(2):
        emu = outlook98.emulator()
        if kept is not None:
            outlook97.start_on(emu, kept)
        emu.message_answers = {"Do you want to save changes?": 7}  # IDNO
        steps = outlook97.drive(emu, [ESC, keys(CTRL, ord("N")), typed("Bob"), keys(TAB), keys(TAB), typed("Hello"),
                                      ESC, to_front, keys(ALT), keys(ord("F")), keys(ord("X"))])
        stopped = outlook97.start(emu)
        assert (stopped.kind, str(stopped), steps) == ("exit", "exit at 0x00000000: ExitProcess(0)", []), emu.messages
        assert emu.messages == ["Do you want to save changes?"]
        kept = outlook97.machine(emu)


def test_setup_s_forms_and_junk_filter_are_installed():
    """MPINT.STF line 778 registers Outlook 98's 32 forms in the local forms registry, through EMSUIX32.DLL's own code,
    and 787 removes the files that "Visuals for Forms Design" would keep. CORE.STF lines 55 and 78 copy the junk
    e-mail filter, OUTLAS.DLL, and FILTERS.TXT to the Office folder."""
    from windowsharness import outlook97, outlook98

    emu = outlook98.emulator(profile=None)
    results = next(e for e in emu.events if e[0] == "register_forms")[1]
    assert [name for name, _ in results] == list(outlook98.REGISTERED_FORMS)
    assert [r for _, r in results] == [0] * 32
    kept = {p.rsplit("\\", 1)[1] for p in emu.files if p.startswith(outlook97.FORMS.upper() + "\\")}
    assert "SCHDREQ.CFG" in kept and "SCDREQL.ICO" in kept and "NOTE.CFG" not in kept
    assert outlook98.OFFICE + "\\FILTERS.TXT" in emu.files and outlook98.OFFICE + "\\OUTLAS.DLL" in emu.files
