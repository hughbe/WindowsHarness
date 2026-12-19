"""Outlook 97 run from its own start-up and worked from the keyboard, as a user would: Windows' messages reach
Outlook's own windows, the Rules Wizard's dialog and its wizard, and what Outlook saves is read back."""

import os

import pytest

from windowsharness import binary

pytestmark = pytest.mark.skipif(
    not os.path.exists(os.path.join(binary.CACHE_DIR, "OUTLOOK.EXE")) and not os.path.exists(binary.OUTLOOK97_ISO),
    reason="needs the Outlook 97 CD image (OUTLOOK97_ISO)")

TAB, ESC, ENTER, ALT, SPACE, HOME, DOWN = 0x09, 0x1B, 0x0D, 0x12, 0x20, 0x24, 0x28
EVERY_MESSAGE = "This rule will be applied to every message you receive. Is this correct?"
RULES = "C:\\WINDOWS\\OUTLOOK.RWZ"


def run(steps):
    """Start Outlook 97 with the Rules Wizard installed and act as the user (outlook97.drive): each time it waits
    for input, press the next step's keys (a tuple is pressed together, as Alt+T), or call it with the emulator if
    it is callable. Returns the emulator and the EmuError that stopped it."""
    from windowsharness import outlook97

    emu = outlook97.emulator()
    outlook97.install_rules_wizard(emu)
    outlook97.drive(emu, steps)
    return emu, outlook97.start(emu)


def active_title(emu):
    from windowsharness import user32

    return user32.windows(emu)[user32.GetActiveWindow(emu)].text


def test_outlook_starts_and_waits_for_the_user():
    """The Office Assistant's welcome closed with its OK, Outlook waits with its Inbox active. On the way it opened
    the address book's root container and searched its top containers (for the Outlook Address Book's), which this
    profile, with Personal Folders only, has none of."""
    emu, stopped = run([])
    assert stopped.kind == "idle" and active_title(emu) == b"Inbox - Microsoft Outlook"
    assert ("IAddrBook::OpenEntry", b"", 0x10) in emu.events  # MAPI_BEST_ACCESS
    assert ("IABContainer::GetHierarchyTable", b"", 0) in emu.events


# Tools, Rules Wizard; New; the type "Build as I go"; Next; Next; tick "delete it" (the third action); Next; Next;
# Enter for Finish; Enter for OK.
MAKE_DELETE_RULE = [ALT, ord("T"), ord("Z"), (ALT, ord("N")), (ALT, ord("T")), HOME, DOWN, (ALT, ord("N")),
                    (ALT, ord("N")), DOWN, DOWN, SPACE, (ALT, ord("N")), (ALT, ord("N")), ENTER, ENTER]


def test_a_rule_made_from_the_keyboard_is_saved():
    """Tools, Rules Wizard; New; the type "Build as I go"; Next; Next; tick "delete it" (the third action); Next;
    Next; Enter for Finish; Enter for OK. Outlook asks about a rule for every message and saves the rule."""
    from windowsharness.ruleswiz import RulesWizard

    emu, stopped = run(MAKE_DELETE_RULE)
    assert stopped.kind == "idle" and emu.messages == [EVERY_MESSAGE]
    assert active_title(emu) == b"Inbox - Microsoft Outlook"  # the window that opened the dialog is active again
    data = bytes(emu.files[RULES])
    assert b"\x17delete it\tBuild as I go" in data
    wizard = RulesWizard()  # RULESWIZ.DLL reads it back as it was written
    assert wizard.load(data).messages == [] and wizard.save() == data
    wizard.open_dialog()
    assert wizard.window_description(0) == ["Apply this rule after the message arrives", "delete it"]


def test_outlook_runs_the_rule_on_a_message_that_arrives():
    """With "delete it" made from the keyboard, a message delivered to the Inbox (the store's fnevObjectCreated and
    fnevNewMail, heard when Outlook next pumps messages) is moved to Deleted Items by the Rules Wizard in Outlook."""
    from windowsharness import mapistore

    arrived = []
    emu, stopped = run(MAKE_DELETE_RULE + [lambda emu: arrived.append(mapistore.receive_message(
        emu, {mapistore.PR_SUBJECT: "Hello", mapistore.PR_MESSAGE_CLASS: "IPM.Note"}))])
    assert stopped.kind == "idle" and arrived and not mapistore.pending(emu)
    data = mapistore.default_store(emu)
    folders = {mapistore.get(n.props, mapistore.PR_DISPLAY_NAME): n for n in data.nodes.values() if n.kind == "folder"}
    assert folders["Inbox"].contents == [] and folders["Deleted Items"].contents == [arrived[0].nid]
    assert mapistore.get(arrived[0].props, mapistore.PR_SUBJECT) == "Hello"


def add_folder(emu, name):
    """A folder made at the top of the default store, as another client would make it; Outlook hears of it."""
    from windowsharness import mapistore

    data = mapistore.default_store(emu)
    top = next(n for n in data.nodes.values() if n.props.get(mapistore.PR_DISPLAY_NAME) == "Top of Personal Folders")
    node = data.new_node("folder", top.nid, {mapistore.PR_DISPLAY_NAME: name, mapistore.PR_CONTAINER_CLASS: "IPF.Note"})
    top.folders.append(node.nid)
    mapistore.notify(emu, data, mapistore.fnevObjectCreated, node)
    return node


def test_a_rule_that_moves_to_a_folder_chosen_in_outlooks_folder_chooser():
    """"Move it to the specified folder" ticked (the first action); Tab to the description and Enter opens the
    folder link: Outlook's own Choose Folder dialog, with its folder tree focused and the Inbox selected. "P" finds
    Projects and Enter is OK. A message that then arrives is moved there by Outlook, with the sender filled in."""
    from windowsharness import mapistore, treeview, user32

    seen, made, arrived = {}, [], []

    def chooser(emu):
        dialog = user32.windows(emu)[user32.GetActiveWindow(emu)]
        focus = user32.windows(emu)[user32.GetFocus(emu)]
        tree = treeview._tree(emu, focus)
        seen["title"], seen["focus"] = dialog.text, focus.cls.name
        seen["folders"] = [treeview.text_of(emu, focus, h) for h in treeview._visible(tree)]
        seen["selected"] = treeview.text_of(emu, focus, tree["caret"])
        user32.press(emu, ord("P"))

    emu, stopped = run([lambda emu: made.append(add_folder(emu, "Projects")),
                        ALT, ord("T"), ord("Z"), (ALT, ord("N")), (ALT, ord("T")), HOME, DOWN, (ALT, ord("N")),
                        (ALT, ord("N")), HOME, SPACE, TAB, ENTER, chooser, ENTER, (ALT, ord("N")), (ALT, ord("N")),
                        ENTER, ENTER,
                        lambda emu: arrived.append(mapistore.receive_message(
                            emu, {mapistore.PR_SUBJECT: "Hello", mapistore.PR_MESSAGE_CLASS: "IPM.Note"}))])
    assert stopped.kind == "idle" and emu.messages == [EVERY_MESSAGE]
    assert seen == {"title": b"Rules Wizard", "focus": treeview.CLASS, "selected": b"Inbox",
                    "folders": [b"Personal Folders", b"Calendar", b"Contacts", b"Deleted Items", b"Inbox", b"Journal",
                                b"Notes", b"Outbox", b"Projects", b"Sent Items", b"Tasks"]}
    assert b"\x16Projects\tBuild as I go" in bytes(emu.files[RULES])
    data = mapistore.default_store(emu)
    inbox = next(n for n in data.nodes.values() if n.props.get(mapistore.PR_DISPLAY_NAME) == "Inbox")
    assert inbox.contents == [] and arrived[0].nid not in data.nodes  # a copy was made, and the original deleted
    (copy,) = [data.nodes[nid] for nid in made[0].contents]
    assert mapistore.get(copy.props, mapistore.PR_SUBJECT) == "Hello"
    assert mapistore.get(copy.props, 0x0C1A001E) == "Outlook"  # PR_SENDER_NAME: the profile's identity


def test_a_folder_made_from_the_folder_chooser_is_chosen():
    """In Outlook's folder chooser, New... (Alt+N) opens Create New Folder; the name is typed into its Rich Edit box
    and Enter makes the folder, under the selected folder (the Inbox), for mail items. Outlook asks whether to add a
    shortcut to the Outlook Bar (Enter is No), and the chooser selects the new folder (on a timer), so Enter
    chooses it."""
    from windowsharness import mapistore, outlook97, treeview, user32

    asked, selected = [], []

    def shortcut_question(emu):
        from windowsharness import outlook97

        # The Office Assistant's balloon, its heading the question
        asked.append(outlook97.balloon_text(emu, user32.GetActiveWindow(emu))[0].encode("cp1252"))
        user32.press(emu, ENTER)

    def chooser(emu):
        tree = user32.windows(emu)[user32.GetFocus(emu)]
        selected.append(treeview.text_of(emu, tree, treeview._tree(emu, tree)["caret"]))
        user32.press(emu, ENTER)

    emu, stopped = run([ALT, ord("T"), ord("Z"), (ALT, ord("N")), (ALT, ord("T")), HOME, DOWN, (ALT, ord("N")),
                        (ALT, ord("N")), HOME, SPACE, TAB, ENTER, (ALT, ord("N")),
                        lambda emu: user32.type_text(emu, "Budget"), ENTER, shortcut_question, outlook97.selected_in_tree(b'Budget'), chooser,
                        (ALT, ord("N")), (ALT, ord("N")), ENTER, ENTER])
    assert stopped.kind == "idle" and emu.messages == [EVERY_MESSAGE]
    assert asked == [b"Add shortcut to Outlook Bar?"] and selected == [b"Budget"]
    data = mapistore.default_store(emu)
    (budget,) = [n for n in data.nodes.values() if n.props.get(mapistore.PR_DISPLAY_NAME) == "Budget"]
    assert data.nodes[budget.parent].props[mapistore.PR_DISPLAY_NAME] == "Inbox"
    assert budget.props[mapistore.PR_CONTAINER_CLASS] == "IPF.Note"
    assert b"\x14Budget\tBuild as I go" in bytes(emu.files[RULES])


CTRL = 0x11
EVERY_SENT = "This rule will be applied to every message you send. Is this correct?"


def test_a_rule_for_sent_mail_runs_on_a_message_sent_from_a_new_message_form():
    """"When I send a message" (Alt+S; Outlook warns that changing the event clears the rule) with "move a copy to the
    specified folder", the first action offered for sent mail, and Projects chosen. Then Ctrl+N opens a new message:
    "Kim" in To, a subject, a body, and Alt+S sends it. Outlook checks the name in the address book (MAPI_DIALOG),
    writes the message with its body as compressed RTF, the Rules Wizard copies it to Projects, and Outlook submits
    it. Personal Folders keeps the body as it was written: compressed RTF, with no PR_BODY made from it (as real
    MSPST32 does)."""
    from windowsharness import mapistore as ms, rtf, rtfcomp, user32

    def typed(text):
        return lambda emu: user32.type_text(emu, text)

    def address_book(emu):
        emu.state["address_entries"] = {b"EID:kim": {0x3001001E: "Kim Ellis", 0x3002001E: "SMTP",
                                                     0x3003001E: "kim@example.com"}}

    made, forms = [], []
    emu, stopped = run([address_book, lambda emu: made.append(add_folder(emu, "Projects")),
                        ALT, ord("T"), ord("Z"), (ALT, ord("N")), (ALT, ord("T")), HOME, DOWN, (ALT, ord("S")),
                        (ALT, ord("N")), (ALT, ord("N")), HOME, SPACE, TAB, ENTER, ord("P"), ENTER, (ALT, ord("N")),
                        (ALT, ord("N")), ENTER, ENTER,
                        (CTRL, ord("N")), lambda emu: forms.append(active_title(emu)), typed("Kim"), TAB, TAB,
                        typed("Hello"), TAB, typed("Hi there"), lambda emu: forms.append(active_title(emu)),
                        (ALT, ord("S"))])
    assert stopped.kind == "idle" and active_title(emu) == b"Inbox - Microsoft Outlook"
    assert forms == [b"Untitled - Message  ", b"Hello - Message  "]
    assert emu.messages[:2] == ["Changing the event type will remove all conditions, actions and exceptions. Are you "
                                "sure you wish this to happen?", EVERY_SENT]
    assert ("IAddrBook::ResolveName", "0x8", ["Kim"], False, False) in emu.events
    data = ms.default_store(emu)
    (sent,) = [data.nodes[nid] for nid in data.outgoing]
    assert data.nodes[sent.parent].props[ms.PR_DISPLAY_NAME] == "Outbox"
    (copy,) = [data.nodes[nid] for nid in made[0].contents]
    for message in (sent, copy):
        assert ms.get(message.props, ms.PR_SUBJECT) == "Hello"
        assert ms.get(message.props, ms.PR_BODY) is None
        assert rtf.to_text(rtfcomp.decompress(ms.get(message.props, ms.PR_RTF_COMPRESSED))) == b"Hi there\r"
        assert [(r[0x3001001E], r[0x0C150003], r[0x0FFF0102]) for r in message.recipients] == \
            [("Kim Ellis", 1, b"EID:kim")]  # PR_DISPLAY_NAME, PR_RECIPIENT_TYPE MAPI_TO, PR_ENTRYID
    assert ms.get(sent.props, ms.PR_MESSAGE_FLAGS) & 0x4  # MSGFLAG_SUBMIT
    assert ms.get(copy.props, 0x0C1A001E) == "Outlook"  # PR_SENDER_NAME: the profile's identity


def test_create_rule_on_a_message_opened_from_the_inbox():
    """A message from an SMTP sender (one-off entry IDs), with high importance, is delivered and opened from the Inbox
    (Home, Enter). The read note shows the To line the store made from the recipients and the body from the RTF the
    store made from PR_BODY. Tools, Create Rule (Alt, T, C) opens the wizard at the conditions page, with "from",
    "sent to", the two subject conditions and importance first. "from" and "delete it" ticked, Next twice and Finish
    save a rule named after the sender with no template, which RULESWIZ.DLL describes as "from Kim Ellis"."""
    from windowsharness import mapistore as ms, mapisys, user32
    from windowsharness.ruleswiz import RulesWizard

    sender = mapisys.one_off_entry_id("Kim Ellis", "SMTP", "kim@example.com")
    me = mapisys.one_off_entry_id("Outlook", "SMTP", "outlook@example.com")
    seen = {}

    def deliver(emu):
        ms.receive_message(emu, {
            ms.PR_SUBJECT: "Quarterly report", ms.PR_BODY: "Numbers attached", 0x00170003: 2,  # PR_IMPORTANCE high
            0x0C1A001E: "Kim Ellis", 0x0C1E001E: "SMTP", 0x0C1F001E: "kim@example.com", 0x0C190102: sender,
            0x0C1D0102: b"SMTP:KIM@EXAMPLE.COM\0"},  # PR_SENDER_NAME, _ADDRTYPE, _EMAIL_ADDRESS, _ENTRYID, _SEARCH_KEY
            recipients=[{0x3001001E: "Outlook", 0x3002001E: "SMTP", 0x3003001E: "outlook@example.com",
                         0x0FFF0102: me, 0x0C150003: 1}])  # PR_RECIPIENT_TYPE MAPI_TO

    def note(emu):
        ws = user32.windows(emu)
        seen["note"] = [user32.window_text(emu, w.hwnd) for w in list(ws.values()) if w.cls.name == "RICHEDIT20A"]

    def conditions(emu):
        ws = user32.windows(emu)
        items = ws[user32.GetFocus(emu)].control["items"]
        seen["conditions"] = [emu.u32(emu.u32(emu.u32(data + 8) + 12) + 4) for _, data in items]

    emu, stopped = run([deliver, HOME, ENTER, note, ALT, ord("T"), ord("C"), conditions, HOME, SPACE,
                        (ALT, ord("N")), DOWN, DOWN, SPACE, (ALT, ord("N")), (ALT, ord("N")), ENTER])
    assert stopped.kind == "idle" and emu.messages == []
    assert active_title(emu) == b"Quarterly report - Message  "
    assert seen["note"] == [b"Kim Ellis [kim@example.com]", seen["note"][1], b"Outlook", b"", b"Quarterly report",
                            b"Numbers attached"]  # From, Sent, To, Cc, Subject, the body
    assert seen["conditions"][:5] == [0xCB, 0xCC, 0xCD, 0xCF, 0xD2]
    assert seen["conditions"][5:].count(0xCB) == 1 and 0xD3 not in seen["conditions"][:5]
    data = bytes(emu.files[RULES])
    assert b"\x0aKim Ellis\t\x01" in data and sender in data  # the name, an empty template name, the sender
    wizard = RulesWizard()
    assert wizard.load(data).messages == [] and wizard.save() == data
    wizard.open_dialog()
    assert wizard.window_description(0) == ["Apply this rule after the message arrives", "from ", "Kim Ellis",
                                            "delete it"]


def test_create_rule_on_a_flagged_message_with_categories():
    """A delivered message with a flag (PR_FLAG_STATUS 2 and PidLidFlagRequest) and categories (Keywords), opened
    from the Inbox: Create Rule lists "flagged for action" and "assigned to category" first, with the message's
    flag text and its categories joined with "; ". Ticking both and "delete it" saves a client-only rule named
    after the flag."""
    from windowsharness import mapistore as ms, mapisys, user32
    from windowsharness.mapi import PS_PUBLIC_STRINGS

    sender = mapisys.one_off_entry_id("Kim Ellis", "SMTP", "kim@example.com")
    seen = {}

    def deliver(emu):
        names = emu.__dict__.setdefault("_named_props", {})
        request = names.setdefault((bytes.fromhex("0820060000000000c000000000000046"), 0, 0x8530), 0x8000 + len(names))
        keywords = names.setdefault((PS_PUBLIC_STRINGS, 1, "Keywords"), 0x8000 + len(names))
        ms.receive_message(emu, {
            ms.PR_SUBJECT: "Budget", ms.PR_BODY: "See the figures",
            0x10900003: 2, request << 16 | 0x001E: "Follow up", keywords << 16 | 0x101E: ["Work", "Home"],
            0x0C1A001E: "Kim Ellis", 0x0C1E001E: "SMTP", 0x0C1F001E: "kim@example.com", 0x0C190102: sender,
            0x0C1D0102: b"SMTP:KIM@EXAMPLE.COM\0"})

    def conditions(emu):
        ws = user32.windows(emu)
        focus = ws[user32.GetFocus(emu)]
        items = focus.control["items"]
        seen["conditions"] = [emu.u32(emu.u32(emu.u32(data + 8) + 12) + 4) for _, data in items]
        seen["texts"] = [t for t, _ in items][:8]

    emu, stopped = run([deliver, HOME, ENTER, ALT, ord("T"), ord("C"), conditions, HOME, DOWN, DOWN, DOWN, SPACE,
                        DOWN, SPACE, (ALT, ord("N")), DOWN, DOWN, SPACE, (ALT, ord("N")), (ALT, ord("N")), ENTER])
    assert stopped.kind == "idle" and emu.messages == [
        'This rule, "Follow up," is a client-only rule, and will process only when Outlook is running. There may be '
        'rules on the server that will run before it.']  # categories have no server form
    assert seen["conditions"][:5] == [0xCB, 0xCD, 0xCF, 0xD0, 0xD7]  # no recipients, importance or sensitivity
    data = bytes(emu.files[RULES])
    assert b"\x0aFollow up\t\x01" in data and b"Work; Home" in data  # named after the flag, no template
    from windowsharness.ruleswiz import RulesWizard

    wizard = RulesWizard()
    assert wizard.load(data).messages == []
    wizard.open_dialog()
    assert wizard.window_description(0) == ["Apply this rule after the message arrives", "flagged for ", "Follow up",
                                            "and ", "assigned to ", "Work and  Home", "delete it"]


def test_outlook_s_own_callback_version():
    """Outlook 97's own IExchExtCallback (vtable 0x6E0F18C0), as the Rules Wizard's Install is given it, on Windows
    NT 4.0: GetVersion gives 0x000D0000 for flag 1 (the build), 0x01010400 for flags 2 and 4 (where the Rules
    Wizard's own callback for custom actions gives 0x01030400), and E_INVALIDARG for others."""
    from unicorn import UC_HOOK_CODE

    from windowsharness import outlook97

    install = 0x1000B6F7 - 0x10000000  # IExchExt::Install's offset in RULESWIZ.DLL, wherever it is put
    callbacks, answers = [], {}

    def ask(emu):
        out = emu.alloc(4)
        for flags in (1, 2, 4, 3, 8):
            emu.put_u32(out, 0xDEADBEEF)
            hr = emu.call(emu.u32(emu.u32(callbacks[0]) + 0xC), callbacks[0], out, flags)
            answers[flags] = (hr & 0xFFFFFFFF, emu.u32(out))

    emu = outlook97.emulator()
    outlook97.install_rules_wizard(emu)
    outlook97.drive(emu, [ask])
    dll_main = emu.dll_main

    def hook_install(reason, base):  # once RULESWIZ.DLL is mapped, note the callback each Install is given
        module = emu.module_named("RULESWIZ.DLL")
        if module and module.base == base and reason == 1:
            emu.uc.hook_add(UC_HOOK_CODE, lambda uc, a, size, u: callbacks.append(emu.u32(emu.reg("esp") + 8)),
                            begin=base + install, end=base + install)
        return dll_main(reason, base)

    emu.dll_main = hook_install
    stopped = outlook97.start(emu)
    assert stopped.kind == "idle" and callbacks and emu.u32(callbacks[0]) == 0x6E0F18C0
    assert answers == {1: (0, 0x000D0000), 2: (0, 0x01010400), 4: (0, 0x01010400),
                       3: (0x80070057, 0xDEADBEEF), 8: (0x80070057, 0xDEADBEEF)}  # E_INVALIDARG


# ----- an Exchange mailbox: converting the Inbox Assistant's rules ---------------------------------------------------
PR_RULE_ID, PR_RULE_SEQUENCE, PR_RULE_STATE = 0x66740014, 0x66760003, 0x66770003
PR_RULE_CONDITION, PR_RULE_ACTIONS, PR_RULE_PROVIDER = 0x667900FD, 0x668000FE, 0x6681001E
PR_RULE_NAME, PR_RULE_PROVIDER_DATA, PR_SUBJECT = 0x6682001E, 0x66840102, 0x0037001E
NO_RULES_PROMPT_ON = (b"v\xcd\x0e\x00" + bytes(20) + b"\x02\x00\x00\x00\x01\x00\x00\x00\x01\x00\x00\x00"
                      + b"\x00\x00" + bytes(4) + b"\x02\x00\x00\x00" + bytes(12))  # 970102, no rules, "prompt" on
CONVERT_PROMPT = (b"Rules Wizard has detected active Inbox Assistant rules located on the Microsoft Exchange Server.  "
                  b"Would you like to convert these to Rules Wizard rules?")


def _assistant_rule(rule_id, name, word, action, state=1):
    """A rule as the Exchange client's Inbox Assistant keeps it in the Inbox's PR_RULES_TABLE."""
    return {PR_RULE_ID: rule_id, PR_RULE_PROVIDER: "MSFT:TDX Rules", PR_RULE_NAME: name, PR_RULE_STATE: state,
            PR_RULE_SEQUENCE: rule_id, PR_RULE_CONDITION: ("CONTENT", 0x10001, PR_SUBJECT, word),
            PR_RULE_ACTIONS: (1, [action]), PR_RULE_PROVIDER_DATA: bytes(8)}


def _start_on_exchange(rules):
    """Outlook 97 with the Exchange extension and a profile holding only an Exchange mailbox, whose Inbox has
    `rules` (a function of the mailbox and its Archive folder giving the rows) as server rules. OUTLOOK.RWZ has no
    rules and the "prompt to convert" flag set. Escape, Tools, Rules Wizard; the user's view of the window that
    asks is recorded; Enter answers Yes. Returns (emulator, mailbox, what stopped it, the window seen)."""
    from windowsharness import mapisys, mapistore, outlook97, user32
    from windowsharness.ruleswiz import RULES_SECTION

    emu = outlook97.emulator(profile=None)
    mapisys.create_profile(emu, "Outlook", True)
    mailbox = mapisys.add_exchange_service(emu, "Outlook", "Kim Example")
    subtree = mailbox.node_of(mailbox.props[mapistore.PR_IPM_SUBTREE_ENTRYID])
    archive = mailbox.new_node("folder", subtree.nid, {mapistore.PR_DISPLAY_NAME: "Archive",
                                                       mapistore.PR_FOLDER_TYPE: mapistore.FOLDER_GENERIC})
    subtree.folders.append(archive.nid)
    mailbox.server_rules[:] = rules(mailbox, mailbox.entry_id(archive.nid))
    emu.files[RULES] = bytearray(NO_RULES_PROMPT_ON)
    mapisys.set_section(emu, "Outlook", RULES_SECTION, {})
    outlook97.install_rules_wizard(emu)
    seen = []

    def look(emu):
        windows = user32.windows(emu)
        active = windows[user32.GetActiveWindow(emu)]
        seen.append((active.text, [windows[c].text for c in active.children]))

    outlook97.drive(emu, [ALT, ord("T"), ord("Z"), look, ENTER])
    return emu, mailbox, outlook97.start(emu), seen


def test_converting_an_assistant_rule_with_no_rules_wizard_form_ends_outlook():
    """An Inbox Assistant rule whose action ("return to sender", OP_BOUNCE) has no Rules Wizard element: Outlook 97
    asks to convert the server's rules; on Yes the access violation in RULESWIZ.DLL passes every exception handler
    in Outlook's message loop and reaches OUTLOOK.EXE's start-up code, which calls UnhandledExceptionFilter and
    ends the process with the exception code. Nothing is saved; the rule converted before the failing one has
    already been turned off on the server. The next start asks again and fails on the same rule."""
    from windowsharness import mapi

    def rules(mailbox, archive):
        move = {"type": "OP_MOVE", "store": mailbox.store_entry_id(), "folder": archive}
        return [_assistant_rule(1, "first", "alpha", move),
                _assistant_rule(2, "bounce", "beta", {"type": "OP_BOUNCE", "code": 0x3F}),
                _assistant_rule(3, "third", "gamma", move)]

    emu, mailbox, stopped, seen = _start_on_exchange(rules)
    assert seen == [(b"Rules Wizard", [CONVERT_PROMPT, b"&Yes", b"&No", b"&Do not prompt me again", b"OK"])]
    assert stopped.kind == "exit" and emu.exit_code == 0xC0000005
    fault = emu.module_named("RULESWIZ.DLL").base + 0x3B7CB  # 0x1003B7CB at the DLL's own base; here it is moved
    assert [e for e in emu.events if e[0] in ("AccessViolation", "UnhandledExceptionFilter", "ApplicationErrorBox")] == [
        ("AccessViolation", fault, 0x10, 0), ("UnhandledExceptionFilter", 0xC0000005, fault),
        ("ApplicationErrorBox", 0xC0000005, fault)]  # no top-level filter, and Windows' error box left on
    assert all(not mode & 0x2 for _, mode in (e for e in emu.events if e[0] == "SetErrorMode"))
    assert bytes(emu.files[RULES]) == NO_RULES_PROMPT_ON  # OUTLOOK.RWZ is as it was
    changes = [(kind, props[PR_RULE_ID], props[PR_RULE_STATE]) for _, rows in mapi.server_rule_changes(emu)
               for kind, props in rows]
    assert changes == [("modify", 1, 0)]
    assert [r[PR_RULE_STATE] for r in mailbox.server_rules] == [0, 1, 1]

    left = [dict(r) for r in mailbox.server_rules]
    emu, mailbox, stopped, seen = _start_on_exchange(lambda mailbox, archive: [
        {**r, PR_RULE_ACTIONS: (1, [{**r[PR_RULE_ACTIONS][1][0], "store": mailbox.store_entry_id(), "folder": archive}])}
        if r[PR_RULE_ACTIONS][1][0]["type"] == "OP_MOVE" else r for r in left])
    assert seen[0][1][0] == CONVERT_PROMPT
    assert stopped.kind == "exit" and emu.exit_code == 0xC0000005
    assert mapi.server_rule_changes(emu) == []  # the second rule fails first now: nothing more is turned off


def test_the_rules_wizard_s_ecf_files_are_written_as_its_installer_writes_them():
    """RWCOPY.EXE fills in its FORMAT resources with the folder and its strings 1-5 (RULESWIZ.ECF) and 7 and 8
    (RULESWZ2.ECF), in that order, and stops at the "[EOF]" line, which it doesn't write."""
    from windowsharness import outlook97

    ecf = outlook97.rules_wizard_ecf(outlook97.RULESWIZ_ECF, "C:\\ADDINS").decode("cp1252")
    assert 'Path="C:\\ADDINS\\RULESWIZ.DLL"' in ecf and "[EOF]" not in ecf
    assert ecf.endswith("[Strings]\r\nDisplayName=Rules Wizard Processing (Build 8.00.0430)\r\n"
                        "Description=Rules Wizard Processing\r\nRulesWizard=Rules Wi&zard...\r\n"
                        "RunRulesNow=Run Rules &Now...\r\nCreateRule=&Create Rule...\r\n")
    ecf = outlook97.rules_wizard_ecf(outlook97.RULESWZ2_ECF).decode("cp1252")
    assert ecf.endswith("DisplayName=Rules Wizard Delivery (Build 8.00.0430)\r\nDescription=Rules Wizard Delivery\r\n")
