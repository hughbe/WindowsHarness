"""Windows Messaging's own MAPI (MAPI32.DLL, GAPI32.DLL and MSPST32.DLL from the Outlook 97 CD) run in the
emulator: a profile made as the profile wizard makes one, a logon, and the Personal Folders file MSPST32 makes. Then
Outlook 97 on it, with MAPI's spooler (MAPISP32.EXE) as a second process."""

import os
import struct
import uuid

import pytest

from windowsharness import binary

pytestmark = pytest.mark.skipif(
    not os.path.exists(os.path.join(binary.CACHE_DIR, "MAPI32.DLL")) and not os.path.exists(binary.OUTLOOK97_ISO),
    reason="needs the Outlook 97 CD image (OUTLOOK97_ISO)")

PST = "C:\\WINDOWS\\OUTLOOK.PST"


@pytest.fixture(scope="module")
def mapi():
    from windowsharness import outlook97, realmapi

    emu = outlook97.emulator()
    outlook97.install_mapi(emu)
    realmapi.initialize(emu)
    uid = realmapi.create_profile(emu, "Real", PST)
    session = realmapi.logon(emu, "Real")
    return emu, uid, session


def test_mapi32_loads_gapi32_first(mapi):
    emu, _, _ = mapi
    loads = [e[1] for e in emu.events if e[0] == "LoadLibrary"]
    assert loads.index("GAPI32.DLL") < loads.index("MAPI32.DLL")


def test_the_personal_folders_file_is_mspst32_s_own(mapi):
    """MSPST32 makes the file: a PST header ("!BDN", client "SM"), its size set with SetEndOfFile first."""
    emu, _, _ = mapi
    data = bytes(emu.files[PST])
    assert data[:4] == b"!BDN" and data[8:10] == b"SM" and len(data) >= 0x8000


def test_the_store_opens_with_its_default_folders(mapi):
    from windowsharness import realmapi

    emu, _, session = mapi
    (store_row,) = realmapi.stores(emu, session)
    assert store_row[realmapi.PR_DISPLAY_NAME] == "Personal Folders"
    store = realmapi.open_store(emu, session, store_row[realmapi.PR_ENTRYID])
    subtree = realmapi.open_entry(emu, store, realmapi.get_prop(emu, store, realmapi.PR_IPM_SUBTREE_ENTRYID))
    names = sorted(r[realmapi.PR_DISPLAY_NAME] for r in realmapi.subfolders(emu, subtree))
    assert names == ["Deleted Items", "Inbox", "Outbox", "Sent Items"]


def test_outlook_starts_on_it_with_mapi_s_spooler():
    """Outlook 97 logs on with MAPI_LOGON_UI | MAPI_ALLOW_OTHERS | MAPI_EXTENDED | MAPI_USE_DEFAULT |
    MAPI_FORCE_DOWNLOAD and no profile name. MAPI starts its spooler, MAPISP32.EXE, as a second process, and Outlook
    comes up at the Inbox once the Welcome dialog is closed."""
    from windowsharness import outlook97, processes, user32

    emu = outlook97.emulator(real_mapi=True)
    outlook97.drive(emu, [0x1B])  # Esc: the Welcome dialog
    assert outlook97.start(emu).kind == "idle"
    assert user32.windows(emu)[user32.GetActiveWindow(emu)].text == b"Inbox - Microsoft Outlook"
    started = [e for e in emu.events if e[0] == "CreateProcess"]
    assert [e[1:4] for e in started] == [("C:\\WINDOWS\\SYSTEM32\\MAPISP32.EXE", "MAPISP32.EXE -000000100010120", 2)]
    assert processes.processes(emu)[2].module_names == ("MAPISP32",)  # still running


def test_create_rule_in_outlook_on_a_message_in_the_personal_folders_file():
    """A message from an SMTP sender (one-off entry IDs), with high importance, written to the Inbox of MSPST32's
    file by another client, opened from the Inbox (Home, Enter): the read note shows the sender, the To line and
    the body. Tools, Create Rule lists "from", "sent to", the two subject conditions and importance first. "from" and
    "delete it" ticked, Next twice and Finish save a rule named after the sender, with no template."""
    from windowsharness import mapisys, outlook97, realmapi as rm, user32

    sender = mapisys.one_off_entry_id("Kim Ellis", "SMTP", "kim@example.com")
    me = mapisys.one_off_entry_id("Outlook", "SMTP", "outlook@example.com")
    seen = {}

    def deliver(emu):
        store = rm.default_store(emu, rm.shared_session(emu))
        rm.create_message(emu, rm.receive_folder(emu, store), {
            0x001A001E: "IPM.Note", 0x0037001E: "Quarterly report", 0x1000001E: "Numbers attached",
            0x00170003: 2, 0x0E070003: 0,  # PR_IMPORTANCE high; PR_MESSAGE_FLAGS: sent, unread
            0x0C1A001E: "Kim Ellis", 0x0C1E001E: "SMTP", 0x0C1F001E: "kim@example.com", 0x0C190102: sender,
            0x0C1D0102: b"SMTP:KIM@EXAMPLE.COM\0"},
            recipients=[{0x3001001E: "Outlook", 0x3002001E: "SMTP", 0x3003001E: "outlook@example.com",
                         0x0FFF0102: me, 0x0C150003: 1}])  # PR_RECIPIENT_TYPE MAPI_TO

    def note(emu):
        seen["note"] = [user32.window_text(emu, w.hwnd) for w in list(user32.windows(emu).values()) if w.cls.name == "RICHEDIT20A"]

    def conditions(emu):
        items = user32.windows(emu)[user32.GetFocus(emu)].control["items"]
        seen["conditions"] = [emu.u32(emu.u32(emu.u32(data + 8) + 12) + 4) for _, data in items]

    ESC, ENTER, ALT, SPACE, HOME, DOWN = 0x1B, 0x0D, 0x12, 0x20, 0x24, 0x28
    emu = outlook97.emulator(real_mapi=True)
    outlook97.install_rules_wizard(emu)
    steps = outlook97.drive(emu, [deliver, HOME, ENTER, note, ALT, ord("T"), ord("C"), conditions, HOME, SPACE,
                                  (ALT, ord("N")), DOWN, DOWN, SPACE, (ALT, ord("N")), (ALT, ord("N")), ENTER])
    assert outlook97.start(emu).kind == "idle" and emu.messages == [] and not steps
    assert seen["note"] == [b"Kim Ellis [kim@example.com]", seen["note"][1], b"Outlook", b"", b"Quarterly report",
                            b"Numbers attached"]  # From, Sent, To, Cc, Subject, the body
    assert seen["conditions"][:5] == [0xCB, 0xCC, 0xCD, 0xCF, 0xD2]
    data = bytes(emu.files["C:\\WINDOWS\\OUTLOOK.RWZ"])
    assert b"\x0aKim Ellis\t\x01" in data and sender in data


# ----- Internet Mail --------------------------------------------------------------------------------------------

ESC, TAB, ENTER, ALT, SPACE, HOME, DOWN, CTRL = 0x1B, 0x09, 0x0D, 0x12, 0x20, 0x24, 0x28, 0x11
PGUP, PGDN = 0x21, 0x22
EVERY_MESSAGE = "This rule will be applied to every message you receive. Is this correct?"


def _with_internet_mail():
    """_new_with_internet_mail()'s Outlook and server, made once per test process and put back as made for each
    later test (checkpoint.reuse; outlook97.start then starts from a checkpoint when nothing else has changed)."""
    from windowsharness import checkpoint

    return checkpoint.reuse(("internet mail",), _new_with_internet_mail)


def _new_with_internet_mail():
    """Outlook 97 on real MAPI with the Rules Wizard, and Internet Mail (MINET32.DLL) in its profile, set up as its
    General page sets it up, for a mailbox on a POP3 and SMTP server on the machine's network."""
    from windowsharness import mailserver, outlook97, realmapi as rm

    emu = outlook97.emulator(real_mapi=True)
    rm.initialize(emu)
    rm.add_internet_mail(emu, "Outlook", "mail.example.com", "outlook", "secret", "outlook@example.com", "Pat Doe")
    rm.uninitialize(emu)
    outlook97.install_rules_wizard(emu)
    server = mailserver.install(emu, mailserver.MailServer())
    server.add_mailbox("outlook", "secret", "outlook@example.com")
    return emu, server


def _messages(emu, folder):
    from windowsharness import realmapi as rm

    return [(r[0x0037001E], r[0x001A001E]) for r in rm.contents(emu, folder)]  # PR_SUBJECT, PR_MESSAGE_CLASS


def _collected(server, sent=False):
    """What a step that delivers mail returns: wait until Internet Mail next collects it (a POP3 session ends), and
    with `sent` until it has then sent what the rules made (an SMTP session ends after that)."""
    from windowsharness import outlook97

    start = len(server.log)

    def done(emu):
        log = server.log[start:]
        collected = next((k for k, (p, text) in enumerate(log) if p == "POP3" and text == "QUIT"), None)
        return collected is not None and (not sent or ("SMTP", "QUIT") in log[collected:])
    return outlook97.until(done, "Internet Mail collecting the mail" + (" and sending" if sent else ""))


def _checked(server):
    """A step: wait until Internet Mail has made a check (a POP3 session has ended), as it does as Outlook starts.
    Mail that comes before then is collected while Outlook is still starting, not as new mail."""
    from windowsharness import outlook97

    return outlook97.until(lambda emu: ("POP3", "QUIT") in server.log, "Internet Mail's first check")


def _left(steps):
    """The steps a run left that aren't waits: a program that ended leaves the wait it was in."""
    return [step for step in steps if getattr(step, "until", None) is None]


def _sent(server, sessions: int = 1):
    """A step after Send: wait until Internet Mail has sent it, that is until `sessions` SMTP sessions have ended
    since the steps were made (Internet Mail may send at once, inside the Send step)."""
    from windowsharness import outlook97

    start = len(server.log)
    def ended(emu) -> bool:
        return [text for p, text in server.log[start:] if p == "SMTP"].count("QUIT") >= sessions

    return outlook97.until(ended, f"{sessions} SMTP session(s) to end")


def _typed(text):
    from windowsharness import user32

    return lambda emu: user32.type_text(emu, text)


def test_a_rule_moves_internet_mail_to_a_folder_made_in_the_chooser():
    """A rule for received mail with "move it to the specified folder". In the folder chooser, New... makes Projects
    under the Inbox, and once the shortcut question is answered Outlook selects it (on a 250 ms timer), so Enter
    chooses it. Mail waiting on the POP3 server is collected by MAPI's spooler on Internet Mail's next check, 15
    minutes on. It arrives as IPM.Note.RFC822, and the rule moves it to Projects."""
    from windowsharness import mailserver, outlook97, realmapi as rm, treeview, user32

    emu, server = _with_internet_mail()
    seen = {}

    def answer(emu):
        from windowsharness import outlook97

        # The Office Assistant's balloon, its heading the question
        seen["asked"] = outlook97.balloon_text(emu, user32.GetActiveWindow(emu))[0].encode("cp1252")
        user32.press(emu, ENTER)

    def chooser(emu):
        tree = user32.windows(emu)[user32.GetFocus(emu)]
        seen["chosen"] = treeview.text_of(emu, tree, treeview._tree(emu, tree)["caret"])
        user32.press(emu, ENTER)

    def mail(emu):
        server.deliver("outlook", mailserver.message("Kim Ellis <kim@example.com>", ["Pat Doe <outlook@example.com>"],
                                                     "Hello", "Hi there"))
        return _collected(server)

    steps = outlook97.drive(emu, [ALT, ord("T"), ord("Z"), (ALT, ord("N")), (ALT, ord("T")), HOME, DOWN,
                                  (ALT, ord("N")), (ALT, ord("N")), HOME, SPACE, TAB, ENTER, (ALT, ord("N")),
                                  _typed("Projects"), ENTER, answer, outlook97.selected_in_tree(b'Projects'), chooser, (ALT, ord("N")), (ALT, ord("N")), ENTER,
                                  ENTER, _checked(server), mail])
    assert outlook97.start(emu).kind == "idle" and not steps
    assert emu.messages == [EVERY_MESSAGE]
    assert seen == {"asked": b"Add shortcut to Outlook Bar?", "chosen": b"Projects"}
    assert [text for protocol, text in server.log if protocol == "POP3"][-8:] == [
        "USER outlook", "PASS secret", "STAT", "LIST 1", "RETR 1", "NOOP", "DELE 1", "QUIT"]
    assert server.mailboxes["outlook"].messages == []
    assert b"\x16Projects\tBuild as I go" in bytes(emu.files["C:\\WINDOWS\\OUTLOOK.RWZ"])
    store = rm.default_store(emu, rm.shared_session(emu))
    folders = rm.folders_by_name(emu, store)
    (projects,) = [r for r in rm.subfolders(emu, folders["Inbox"]) if r[rm.PR_DISPLAY_NAME] == "Projects"]
    assert _messages(emu, rm.open_entry(emu, store, projects[rm.PR_ENTRYID])) == [("Hello", "IPM.Note.RFC822")]
    assert _messages(emu, folders["Inbox"]) == []


def test_a_sent_mail_rule_copies_a_message_sent_by_internet_mail():
    """"When I send a message" with "move a copy to the specified folder" and Projects. A message to
    kim@example.com from Outlook's form goes out through MAPI's spooler by SMTP, from the profile's name and
    address. The Rules Wizard's copy is in Projects, and the message in Sent Items."""
    from windowsharness import outlook97, realmapi as rm

    emu, server = _with_internet_mail()

    def projects(emu):
        rm.create_folder(emu, rm.ipm_subtree(emu, rm.default_store(emu, rm.shared_session(emu))), "Projects")

    steps = outlook97.drive(emu, [projects, ALT, ord("T"), ord("Z"), (ALT, ord("N")), (ALT, ord("T")), HOME,
                                  DOWN, (ALT, ord("S")), (ALT, ord("N")), (ALT, ord("N")), HOME, SPACE, TAB, ENTER,
                                  ord("P"), ENTER, (ALT, ord("N")), (ALT, ord("N")), ENTER, ENTER, (CTRL, ord("N")),
                                  _typed("kim@example.com"), TAB, TAB, _typed("Hello"), TAB, _typed("Hi there"),
                                  (ALT, ord("S")), _sent(server)])
    assert outlook97.start(emu).kind == "idle" and not steps
    assert emu.messages == [
        "Changing the event type will remove all conditions, actions and exceptions. Are you sure you wish this to "
        "happen?", "This rule will be applied to every message you send. Is this correct?",
        'This rule, "Projects," is a client-only rule, and will process only when Outlook is running. There may be '
        'rules on the server that will run before it.']
    assert [text for protocol, text in server.log if protocol == "SMTP"] == [
        "HELO workstation", "MAIL FROM:<outlook@example.com>", "RCPT TO:<kim@example.com>", "DATA",
        f"<{len(server.sent[0][2])} bytes of message>", "QUIT"]
    ((sender, recipients, text),) = server.sent
    assert (sender, recipients) == ("outlook@example.com", ["kim@example.com"])
    head, _, body = text.partition(b"\r\n\r\n")
    assert b"\r\nFrom: Pat Doe <outlook@example.com>\r\n" in head and b"\r\nSubject: Hello\r\n" in head
    assert body.startswith(b"Hi there")
    folders = rm.folders_by_name(emu, rm.default_store(emu, rm.shared_session(emu)))
    assert _messages(emu, folders["Projects"]) == [("Hello", "IPM.Note")]
    assert _messages(emu, folders["Sent Items"]) == [("Hello", "IPM.Note")]
    assert _messages(emu, folders["Outbox"]) == []


# ----- the folder chooser ---------------------------------------------------------------------------------------

RIGHT = 0x27


@pytest.mark.parametrize("flag", [True, False], ids=["OutlookChooseFolder", "without"])
def test_the_folder_chooser_follows_the_ecf_flag(flag):
    """RULESWIZ.ECF's "Misc Flags" has OutlookChooseFolder, and the folder link opens Outlook's own chooser, with
    the Inbox selected. Without the flag Outlook loads Windows Messaging's WMSUI32.DLL and shows its chooser
    instead: Help and New Folder... buttons, and a tree whose top is "Microsoft Exchange", with the stores under it.
    Either way the Inbox chosen there is the rule's folder. (WMSUI32.DLL is loaded either way, by Exchange's
    extension, so the dialogs are told apart by their controls.)"""
    from windowsharness import outlook97, treeview, user32

    emu = outlook97.emulator(real_mapi=True)
    outlook97.install_rules_wizard(emu)
    emu.files[outlook97.SYSTEM + "\\WMSUI32.DLL"] = bytearray(outlook97._read("WMSUI32.DLL"))
    emu.__dict__.setdefault("libraries", {})["WMSUI32.DLL"] = binary.path("WMSUI32.DLL")
    ecf = outlook97.ADDINS + "\\RULESWIZ.ECF"
    assert b"Misc Flags=OutlookChooseFolder;" in bytes(emu.files[ecf])
    if not flag:
        emu.files[ecf] = bytearray(bytes(emu.files[ecf]).replace(b"OutlookChooseFolder;", b""))
    seen = {}

    def chooser(emu):
        dialog = user32.windows(emu)[user32.GetActiveWindow(emu)]
        seen["controls"] = [(w.cls.name, w.text) for w in user32.windows(emu).values() if w.parent == dialog.hwnd]

    def chosen(emu):
        tree = user32.windows(emu)[user32.GetFocus(emu)]
        state = treeview._tree(emu, tree)
        seen["folders"] = [treeview.text_of(emu, tree, h) for h in treeview._visible(state)]
        seen["chosen"] = treeview.text_of(emu, tree, state["caret"])
        user32.press(emu, ENTER)

    pick = [] if flag else [RIGHT, DOWN, RIGHT, DOWN, DOWN, DOWN, DOWN]  # open the top and the store; the Inbox
    steps = outlook97.drive(emu, [ALT, ord("T"), ord("Z"), (ALT, ord("N")), (ALT, ord("T")), HOME, DOWN,
                                  (ALT, ord("N")), (ALT, ord("N")), HOME, SPACE, TAB, ENTER, chooser, *pick, chosen,
                                  (ALT, ord("N")), (ALT, ord("N")), ENTER, ENTER])
    assert outlook97.start(emu).kind == "idle" and emu.messages == [EVERY_MESSAGE] and not steps
    tree = ("SYSTREEVIEW32", b"")
    folders = [b"Calendar", b"Contacts", b"Deleted Items", b"Inbox", b"Journal", b"Notes", b"Outbox", b"Sent Items",
               b"Tasks"]
    if flag:
        assert seen["controls"] == [("STATIC", b"&Choose a folder:"), ("BUTTON", b"OK"), ("BUTTON", b"Cancel"),
                                    ("BUTTON", b"&New..."), tree]
        assert seen["folders"] == [b"Personal Folders", *folders]
    else:
        assert seen["controls"] == [("STATIC", b"&Choose a folder:"), tree, ("BUTTON", b"OK"), ("BUTTON", b"Cancel"),
                                    ("BUTTON", b"&Help"), ("BUTTON", b"&New Folder...")]
        assert seen["folders"] == [b"Microsoft Exchange", b"Personal Folders", *folders]
    assert seen["chosen"] == b"Inbox"
    assert b"\x13Inbox\tBuild as I go" in bytes(emu.files["C:\\WINDOWS\\OUTLOOK.RWZ"])


# ----- actions on real MAPI --------------------------------------------------------------------------------------

RULES_SECTION = bytes.fromhex("f86ed2903a4a11cfb57e524153480001")  # the rules' profile section (RULESWIZ.DLL)
MAPI_MODIFY = 1
PR_IMPORTANCE, PR_SENSITIVITY, PR_AUTO_FORWARDED = 0x00170003, 0x00360003, 0x0005000B
PR_RESPONSE_REQUESTED, PR_REPLY_REQUESTED, PR_FLAG_STATUS = 0x0063000B, 0x0C17000B, 0x10900003
PR_SUBJECT = 0x0037001E


def _with_rules(name, section=True, g0=None):
    """Outlook 97 with Internet Mail and OUTLOOK.RWZ holding one sample's rules (or the G0 stream `g0`). Outlook keeps
    a profile section for its rules and makes it (opening it with MAPI_MODIFY) the first time it saves them; with
    `section`, it exists, as it does once Outlook has saved rules in this profile."""
    from windowsharness import realmapi as rm
    from windowsharness.ruleswiz import profile_stream
    from test_ruleswiz import sample

    emu, server = _with_internet_mail()
    emu.files["C:\\WINDOWS\\OUTLOOK.RWZ"] = bytearray(profile_stream(g0 if g0 is not None else sample(name)))
    if section:
        rm.initialize(emu)
        session = rm.logon(emu, "Outlook")
        out = emu.alloc(4)
        rm.check("OpenProfileSection", rm.vcall(emu, session, 7, emu.alloc_bytes(RULES_SECTION), 0, MAPI_MODIFY, out))
        rm.vcall(emu, emu.u32(out), 2)
        rm.logoff(emu, session)
        rm.uninitialize(emu)
    return emu, server


def _arrives(emu, server, *before, messages=None, sent=False, then=()):
    """Outlook starts, runs `before`, and once Internet Mail has made its first check, mail from Kim Ellis (or
    `messages`, RFC 822 texts) arrives by POP3 on its next one (and with `sent`, what the rules made is sent); then
    the steps `then`."""
    from windowsharness import mailserver, outlook97

    def mail(emu):
        for text in messages or [mailserver.message("Kim Ellis <kim@example.com>", ["Pat Doe <outlook@example.com>"],
                                                    "Hello", "Hi there")]:
            server.deliver("outlook", text)
        return _collected(server, sent)

    steps = outlook97.drive(emu, [*before, _checked(server), mail, *then])
    assert outlook97.start(emu).kind == "idle" and not steps


def _all_props(emu, folder):
    """Every message in the folder, with all its properties."""
    from windowsharness import realmapi as rm

    store = rm.default_store(emu, rm.shared_session(emu))
    found = []
    for row in rm.contents(emu, rm.folders_by_name(emu, store)[folder]):
        message = rm.open_entry(emu, store, row[rm.PR_ENTRYID])
        count, out = emu.alloc(4), emu.alloc(4)
        rm.vcall(emu, message, 5, 0, 0, count, out)  # IMAPIProp::GetProps(NULL): all of them
        found.append(rm.props(emu, emu.u32(out), emu.u32(count)))
    return found


@pytest.mark.timeout(600)
@pytest.mark.parametrize("section", [False, True], ids=["fresh profile", "rules saved before"])
def test_outlook_97_reads_its_rules_file_only_once_its_profile_section_exists(section):
    """Outlook 97 opens its rules' profile section, without MAPI_MODIFY, before it reads OUTLOOK.RWZ. On a profile
    that has never saved rules there is no such section (MAPI_E_NOT_FOUND), and it carries on with no rules: the
    file is never opened, and the delete rule doesn't run. Once the section exists the same file loads."""
    emu, server = _with_rules("Delete", section)
    opened = []
    create, nargs = emu.handlers["CreateFileA"]

    def logged(e, name, *rest):
        opened.append(e.cstr(name).decode("cp1252").upper())
        return create(e, name, *rest)

    emu.handlers["CreateFileA"] = (logged, nargs)
    _arrives(emu, server)
    inbox, deleted = [[m[PR_SUBJECT] for m in _all_props(emu, f)] for f in ("Inbox", "Deleted Items")]
    assert ("C:\\WINDOWS\\OUTLOOK.RWZ" in opened) == section
    assert (inbox, deleted) == (([], ["Hello"]) if section else (["Hello"], []))


@pytest.mark.timeout(600)
@pytest.mark.parametrize("name, prop, value", [
    ("MarkAsImportance", PR_IMPORTANCE, 2), ("MarkAsSensitivity", PR_SENSITIVITY, 2),
    ("FlagForFollowUp", PR_FLAG_STATUS, 2), ("FlagForFollowUp", PR_REPLY_REQUESTED, True),
    ("FlagForFollowUp", PR_RESPONSE_REQUESTED, True)])
def test_an_action_sets_a_property_of_arriving_mail(name, prop, value):
    emu, server = _with_rules(name)
    _arrives(emu, server)
    (message,) = _all_props(emu, "Inbox")
    assert message[prop] == value


ME, KIM, LEE, WORDS = ("Pat Doe <outlook@example.com>", "Kim Ellis <kim@example.com>", "Lee Park <lee@example.com>",
                       "Words <words@example.com>")


def _mail(subject, body="Hi there", sender=KIM, to=(ME,), cc=(), headers=()):
    from windowsharness import mailserver

    return mailserver.message(sender, list(to), subject, body, cc=list(cc), headers=list(headers))


def _with_attachment(subject):
    """MIME mail with a text part and an attached file."""
    return "\r\n".join([
        "From: " + KIM, "To: " + ME, f"Subject: {subject}", "Date: Thu, 2 Jan 1997 09:00:00 +0000", "MIME-Version: 1.0",
        'Content-Type: multipart/mixed; boundary="XX"', "", "--XX", "Content-Type: text/plain", "", "See attached.",
        "--XX", 'Content-Type: text/plain; name="notes.txt"', 'Content-Disposition: attachment; filename="notes.txt"',
        "", "Some notes.", "--XX--", ""]).encode()


def _with_delete(g0):
    """A one-rule G0 stream with "delete it" (0x012D, which has no parameter) added."""
    at = 3 + g0[2] + 12
    count = struct.unpack_from("<H", g0, at)[0]
    return g0[:at] + struct.pack("<H", count + 1) + g0[at + 2:] + struct.pack("<HII", 0x8001, 0x012D, 0)


CONDITION_MAIL = [
    ("SubjectContains", [_mail("HELLO WORD"), _mail("swordfish"), _mail("world"), _mail("plain", body="word")],
     ["HELLO WORD", "swordfish"]),
    ("BodyContains", [_mail("one", body="a WORD"), _mail("word"), _mail("two", body="nothing")], ["one"]),
    ("SubjectOrBodyContains", [_mail("one", body="sword"), _mail("wordy"), _mail("two")], ["one", "wordy"]),
    ("HasAttachment", [_with_attachment("attached"), _mail("plain")], ["attached"]),
    ("SizeInSpecificRange", [_mail("5 KB", body="x" * 5000), _mail("15 KB", body="x" * 15000),
                             _mail("25 KB", body="x" * 25000)], ["15 KB"]),
    ("SentDirectlyToMe", [_mail("to me"), _mail("to me and Lee", to=(ME, LEE)), _mail("cc me", to=(LEE,), cc=(ME,)),
                          _mail("bcc me", to=(LEE,))], ["to me", "to me and Lee"]),
    ("NameNotInToBox", [_mail("to me"), _mail("cc me", to=(LEE,), cc=(ME,)), _mail("bcc me", to=(LEE,))],
     ["cc me", "bcc me"]),
    ("NameInCcBox", [_mail("to me"), _mail("cc me", to=(LEE,), cc=(ME,)), _mail("to and cc me", cc=(ME,)),
                     _mail("bcc me", to=(LEE,))], ["cc me", "to and cc me"]),
    ("NameInToOrCcBox", [_mail("to me"), _mail("cc me", to=(LEE,), cc=(ME,)), _mail("bcc me", to=(LEE,))],
     ["to me", "cc me"]),
    ("SentOnlyToMe", [_mail("to me"), _mail("to me and Lee", to=(ME, LEE)), _mail("to me, cc Lee", cc=(LEE,)),
                      _mail("bcc me", to=(LEE,))], ["to me"]),
    ("SenderAddressContains", [_mail("wordsmith", sender="Kim Ellis <wordsmith@example.com>"),
                               _mail("named Word", sender="Word Ellis <kim@example.com>"), _mail("plain")],
     ["wordsmith"]),
    ("RecipientAddressContains", [_mail("to Words", to=(ME, WORDS)), _mail("cc Words", cc=(WORDS,)), _mail("plain")],
     ["to Words", "cc Words"]),
    ("Importance", [_mail("Importance: High", headers=[("Importance", "High")]),
                    _mail("X-Priority: 1", headers=[("X-Priority", "1")]), _mail("plain")], []),
    ("Sensitivity", [_mail("Sensitivity: Personal", headers=[("Sensitivity", "Personal")]), _mail("plain")], []),
    ("AssignedToCategory", [_mail("Keywords: category", headers=[("Keywords", "category")]), _mail("plain")], []),
]


@pytest.mark.timeout(600)
@pytest.mark.parametrize("name, mail, deleted", CONDITION_MAIL)
def test_a_condition_tests_mail_collected_by_internet_mail(name, mail, deleted):
    """Each sample's condition, with "delete it" added, on mail Internet Mail collects by POP3: the messages that
    match go to Deleted Items. The sample's words are "word", its sizes 10 to 20 KB, its importance high, its
    sensitivity personal and its category "category"; "me" is Pat Doe, the profile's Internet Mail identity. Internet
    Mail sets none of PR_MESSAGE_TO_ME, PR_MESSAGE_CC_ME and PR_MESSAGE_RECIP_ME, so the recipient rows decide the
    "me" conditions. It keeps no Importance, X-Priority, Sensitivity or Keywords header: every message has
    PR_IMPORTANCE 1 and PR_SENSITIVITY 0, and none has PR_KEYWORDS, so those conditions match nothing it collects."""
    from test_ruleswiz import sample

    emu, server = _with_rules(name, g0=_with_delete(sample(name)))
    _arrives(emu, server, messages=mail)
    assert emu.messages == []
    inbox, gone = _all_props(emu, "Inbox"), _all_props(emu, "Deleted Items")
    assert [m[PR_SUBJECT] for m in gone] == deleted
    for message in inbox + gone:
        assert not {0x0057000B, 0x0058000B, 0x0059000B} & set(message)  # PR_MESSAGE_TO_ME, _CC_ME, _RECIP_ME
        assert (message[0x00170003], message[0x00360003]) == (1, 0)  # PR_IMPORTANCE, PR_SENSITIVITY
        assert not any(tag >> 16 >= 0x8000 for tag in message)  # no named property, PR_KEYWORDS among them


def _sends(emu, server, *before, sessions: int = 1):
    """Outlook starts, runs `before`, and a message to kim@example.com is written in Outlook's form and sent, in
    `sessions` SMTP sessions."""
    from windowsharness import outlook97

    steps = outlook97.drive(emu, [*before, (CTRL, ord("N")), _typed("kim@example.com"), TAB, TAB,
                                  _typed("Hello"), TAB, _typed("Hi there"), (ALT, ord("S")),
                                  _sent(server, sessions)])
    assert outlook97.start(emu).kind == "idle" and not steps


def _filetime(value):
    import datetime

    return datetime.datetime(1601, 1, 1) + datetime.timedelta(microseconds=value // 10)


@pytest.mark.timeout(600)
@pytest.mark.parametrize("name", ["FlagForAction", "Cc", "NotifyRead", "NotifyDelivered", "DeferDelivery"])
def test_a_send_rule_acts_on_a_message_sent_by_internet_mail(name):
    """These samples are rules for sent mail (0x0190's flags are 4, "after I send the message"); on arriving mail
    they do nothing. A message sent from Outlook's form, whose Date line gives the time it was sent:
    * "flag message" ("Forward", 20 days) flags the copy in Sent Items, due 20 days on; nothing of it goes by SMTP;
    * "Cc" adds the sample's 'Display' <display@gmail.com>. The address asks for rich text (PR_SEND_RICH_INFO), so
      Internet Mail sends it a second message of its own, with the message as an application/ms-tnef part; both
      messages carry the Cc line;
    * the read receipt and the delivery receipt each set their property, and Internet Mail writes either as
      Return-Receipt-To with the sender's address;
    * "defer delivery" (1 minute) sets PR_DEFERRED_DELIVERY_TIME a minute on, but Internet Mail sends the message
      at once."""
    import datetime
    import email
    import email.utils

    emu, server = _with_rules(name)
    _sends(emu, server, sessions=2 if name == "Cc" else 1)  # the Cc gets a message of its own
    assert emu.messages == []
    (sent,) = _all_props(emu, "Sent Items")
    heads = [text.partition(b"\r\n\r\n")[0] for _, _, text in server.sent]
    times = [line for protocol, line in server.log if protocol == "SMTP"]
    dates = {line for head in heads for line in head.split(b"\r\n") if line.startswith(b"Date: ")}
    assert len(dates) == 1  # every message sent carries the same Date line
    when = email.utils.parsedate_to_datetime(dates.pop()[6:].decode()).replace(tzinfo=None)
    receipt = b"\r\nReturn-Receipt-To: <outlook@example.com>\r\n"
    if name == "FlagForAction":
        assert (sent[0x10900003], sent[0x0063000B], sent[0x0C17000B]) == (2, True, True)  # PR_FLAG_STATUS, ...
        assert "Forward" in sent.values()  # the flag text, a named property
        due = _filetime(sent[0x00300040]) - datetime.timedelta(days=20)  # PR_REPLY_TIME, set as the rule ran
        assert datetime.timedelta(0) <= when - due < datetime.timedelta(seconds=5)  # before Internet Mail sent it
        assert [r for _, r, _ in server.sent] == [["kim@example.com"]]
    elif name == "Cc":
        assert sent[0x0E03001E] == "'Display'"  # PR_DISPLAY_CC
        assert [r for _, r, _ in server.sent] == [["kim@example.com"], ["display@gmail.com"]]
        assert all(b"\r\nCc: 'Display' <display@gmail.com>\r\n" in head for head in heads)
        assert b"text/plain" in heads[0] and b"multipart/mixed" in heads[1]
        assert b"Content-Type: application/ms-tnef" in server.sent[1][2]
    else:
        flags = (sent[0x0029000B], sent[0x0023000B])  # PR_READ_RECEIPT_REQUESTED, ..._DELIVERY_REPORT_REQUESTED
        assert flags == {"NotifyRead": (True, False), "NotifyDelivered": (False, True),
                         "DeferDelivery": (False, False)}[name]
        assert (receipt in heads[0]) == (name != "DeferDelivery")
    if name == "DeferDelivery":
        deferred = _filetime(sent[0x000F0040]) - datetime.timedelta(minutes=1)  # PR_DEFERRED_DELIVERY_TIME
        assert datetime.timedelta(0) <= when - deferred < datetime.timedelta(seconds=5)
        received = email.message_from_bytes(heads[0] + b"\r\n\r\n")["Received"]  # a header folded over lines
        at = email.utils.parsedate_to_datetime(" ".join(received.rsplit(";", 1)[1].split())).replace(tzinfo=None)
        assert datetime.timedelta(0) <= at - when < datetime.timedelta(seconds=5) and len(server.sent) == 1  # at once
    assert times.count("QUIT") == len(server.sent)


ARRIVES = struct.pack("<IIII", 0x0190, 1, 0, 1)  # 0x0190 with one EventParameter: flags 1, "after it arrives"


def _sent_rule(g0, action=0x013A):
    """A one-rule G0 stream made a rule for sent mail (0x0190's flags 4), with a parameterless action added
    ("notify me when it is read" by default)."""
    assert g0.count(ARRIVES) == 1
    g0 = g0.replace(ARRIVES, struct.pack("<IIII", 0x0190, 1, 0, 4))
    at = 3 + g0[2] + 12
    count = struct.unpack_from("<H", g0, at)[0]
    return g0[:at] + struct.pack("<H", count + 1) + g0[at + 2:] + struct.pack("<HII", 0x8001, action, 0)


def _click_control(ident):
    from windowsharness import user32

    def step(emu):
        (hwnd,) = [h for h, w in user32.windows(emu).items() if w.menu == ident and w.visible]
        user32.click(emu, hwnd, 5, 5)
    return step


@pytest.mark.timeout(600)
@pytest.mark.parametrize("marked", [True, False], ids=["marked", "not marked"])
@pytest.mark.parametrize("name, keys, prop, value", [
    ("Importance", [(ALT, ord("P")), DOWN], 0x00170003, 2),  # PR_IMPORTANCE: Normal -> High
    ("Sensitivity", [(ALT, ord("Y")), DOWN], 0x00360003, 1),  # PR_SENSITIVITY: Normal -> Personal
    ("AssignedToCategory", [_click_control(4104), _typed("category")], None, ["category"]),  # Keywords
])
def test_a_send_rule_tests_what_outlook_s_form_marks(name, keys, prop, value, marked):
    """Internet Mail drops importance, sensitivity and categories from mail it collects, so these conditions are run
    on sent mail: the sample made a rule for sent mail, with "notify me when it is read". The message form's Options
    tab (Ctrl+PgDn from the To box; in the body, Rich Edit takes the key) has Importance (Alt+P), Sensitivity (Alt+Y)
    and Categories. A marked message matches and goes with Return-Receipt-To; an unmarked one doesn't. Internet Mail
    writes no header for the importance, sensitivity or categories."""
    from windowsharness import outlook97
    from test_ruleswiz import sample

    emu, server = _with_rules(name, g0=_sent_rule(sample(name)))
    steps = outlook97.drive(emu, [(CTRL, ord("N")), (CTRL, PGDN), *(keys if marked else []), (CTRL, PGUP),
                                  _typed("kim@example.com"), TAB, TAB, _typed("Hello"), TAB, _typed("Hi there"),
                                  (ALT, ord("S")), _sent(server)])
    assert outlook97.start(emu).kind == "idle" and not steps and emu.messages == []
    (sent,) = _all_props(emu, "Sent Items")
    if prop is not None:
        assert sent[prop] == (value if marked else {0x00170003: 1, 0x00360003: 0}[prop])
    else:
        assert (value in sent.values()) == marked
    assert sent[0x0029000B] == marked  # PR_READ_RECEIPT_REQUESTED
    ((_, _, text),) = server.sent
    head = text.partition(b"\r\n\r\n")[0]
    assert (b"\r\nReturn-Receipt-To: <outlook@example.com>\r\n" in head) == marked
    assert not any(word in head.lower() for word in (b"importance", b"priority", b"sensitivity", b"keywords"))


def _subject(text):
    return text.split(b"\r\nSubject: ", 1)[1].split(b"\r\n", 1)[0].decode()


@pytest.mark.timeout(600)
@pytest.mark.parametrize("name, mail, deleted", CONDITION_MAIL)
def test_an_exception_tests_mail_collected_by_internet_mail(name, mail, deleted):
    """The same samples and mail, with the condition made its exception (its ID plus 0x12C, the same parameter):
    "delete it" then deletes exactly the messages the condition kept."""
    from test_ruleswiz import sample

    g0 = sample(name)
    condition = struct.unpack_from("<I", g0, g0.index(b"\x01\x80", g0.index(struct.pack("<HI", 0x8001, 0x64)) + 2) + 2)[0]
    g0 = g0.replace(struct.pack("<HI", 0x8001, condition), struct.pack("<HI", 0x8001, condition + 0x12C))
    emu, server = _with_rules(name, g0=_with_delete(g0))
    _arrives(emu, server, messages=mail)
    assert emu.messages == []
    assert [m[PR_SUBJECT] for m in _all_props(emu, "Deleted Items")] == [
        _subject(text) for text in mail if _subject(text) not in deleted]


def _ole_date(year, month, day):
    import datetime

    return (datetime.date(year, month, day) - datetime.date(1899, 12, 30)).days


@pytest.mark.timeout(600)
@pytest.mark.parametrize("bias, after, before, matches", [
    (0, (1995, 12, 31), (1996, 1, 2), True), (0, (1996, 1, 1), None, False), (0, None, (1996, 1, 1), False),
    (0, None, (1996, 1, 2), True), (0, (1995, 12, 31), None, True),
    (300, (1995, 12, 30), (1996, 1, 1), True), (300, (1995, 12, 31), None, False)])
def test_a_date_span_tests_when_internet_mail_collected_the_message(bias, after, before, matches):
    """"received in a specific date span" with "delete it", on mail collected on 1 January 1996 soon after midnight
    UTC. "After" a day starts once that day is over, and "before" a day ends as it starts, so after 1 January and
    before 1 January both miss it. With the machine on UTC-5 (bias 300) the message came on 31 December, local time:
    after 30 December and before 1 January takes it, and after 31 December misses it."""
    from windowsharness import winapi
    from test_ruleswiz import sample

    g0 = sample("ReceivedInSpecificDateSpan")
    at = g0.index(struct.pack("<HII", 0x8001, 0x00E1, 1)) + 10
    bound = (lambda day: struct.pack("<II", 1, 0) + struct.pack("<d", _ole_date(*day)) if day else bytes(16))
    g0 = g0[:at] + struct.pack("<I", 0) + bound(after) + bound(before) + g0[at + 36:]
    emu, server = _with_rules("ReceivedInSpecificDateSpan", g0=_with_delete(g0))
    if bias:
        winapi.set_time_zone(emu, bias, "Eastern Standard Time")
    _arrives(emu, server)
    assert emu.messages == []
    assert [m[PR_SUBJECT] for m in _all_props(emu, "Deleted Items")] == (["Hello"] if matches else [])


@pytest.mark.timeout(600)
def test_several_rules_run_in_order_and_delete_ends_the_run():
    """Four rules on one arriving message: "category" assigned, a disabled rule (Enabled 0) that would delete it,
    "other" assigned, "delete it", then "flag message". The disabled rule is skipped; both categories are written
    together; the message goes to Deleted Items with them; the rule after "delete it" doesn't run, so it has no
    flag."""
    from test_ruleswiz import one_rule, rule_set

    category, delete, flag = one_rule("AssignToCategory"), one_rule("Delete"), one_rule("FlagForFollowUp")
    other = category.replace(b"\x08category", b"\x05other")
    disabled = delete[:1 + delete[0]] + struct.pack("<I", 0) + delete[1 + delete[0] + 4:]
    g0 = rule_set(category, disabled, other, delete, flag)
    emu, server = _with_rules("Delete", g0=g0)
    _arrives(emu, server)
    assert emu.messages == [] and _all_props(emu, "Inbox") == []
    (message,) = _all_props(emu, "Deleted Items")
    assert sorted(next(v for v in message.values() if isinstance(v, list))) == ["category", "other"]
    assert 0x10900003 not in message  # PR_FLAG_STATUS


@pytest.mark.timeout(900)
def test_a_failing_action_puts_the_rule_in_rules_in_error_and_turns_it_off():
    """The "move it to" sample's folder is the root of another Personal Folders file, not in this profile. The first
    message stays in the Inbox, and the hidden Rules in Error window opens with the rule's name and "Cannot move to the
    'Personal Folders' folder.". Close empties its list. A second message doesn't run the rule: no row, and the window
    stays hidden. The Rules Wizard empties the folder it can't find, so its OK says a value isn't set; Escape cancels it.
    Outlook keeps the rule's state in memory only: on exit OUTLOOK.RWZ still has Enabled 1 and RunError 0."""
    from windowsharness import listview, mailserver, outlook97, user32

    emu, server = _with_rules("MoveToFolder")
    seen = []

    def errors(emu):
        ws = user32.windows(emu)
        # the Rules Wizard's window: Exchange's extension has its own, for the Inbox Assistant (RULESERRORDLGCLASS)
        ((window, rows),) = [(w, ws[c]) for w in ws.values() if w.text == b"Rules in Error" for c in w.children
                             if ws[c].cls.name.upper() == "SYSLISTVIEW32"]
        seen.append((window.visible, listview.rows(emu, rows), [m[PR_SUBJECT] for m in _all_props(emu, "Inbox")]))

    def mail(subject):
        def arrives(emu):
            server.deliver("outlook", mailserver.message(KIM, [ME], subject, "Hi there"))
            return _collected(server)
        return arrives

    steps = outlook97.drive(emu, [_checked(server), errors, mail("One"), errors, (ALT, ord("C")), errors, mail("Two"),
                                  errors, ALT, ord("T"), ord("Z"), ENTER, ESC, (ALT, ord("F")), ord("X")])
    assert outlook97.start(emu).kind == "exit" and not steps
    assert emu.messages == ["A value in the Rule Description box has not been set. To set a value, click underlined "
                            "words at the bottom of the Rules Wizard."]
    error = [b"Personal Folders", b"Cannot move to the 'Personal Folders' folder."]
    assert seen == [(False, [], []), (True, [error], ["One"]), (False, [], ["One"]), (False, [], ["One", "Two"])]
    data = bytes(emu.files["C:\\WINDOWS\\OUTLOOK.RWZ"])
    at = data.index(b"\tBuild as I go") + len(b"\tBuild as I go")
    assert struct.unpack_from("<II", data, at) == (1, 0)  # Enabled, RunError


@pytest.mark.timeout(600)
def test_forward_sends_the_message_on_by_internet_mail():
    """"forward it to people": the sample's recipient gets "FW: Hello" by SMTP; the copy in Sent Items is marked
    PR_AUTO_FORWARDED; the message stays in the Inbox."""
    emu, server = _with_rules("Forward")
    _arrives(emu, server, sent=True)
    ((sender, recipients, text),) = server.sent
    assert (sender, recipients) == ("outlook@example.com", ["email@gmail.com"])
    assert b"\r\nSubject: FW: Hello\r\n" in text.partition(b"\r\n\r\n")[0]
    (sent,) = _all_props(emu, "Sent Items")
    assert (sent[PR_SUBJECT], sent[PR_AUTO_FORWARDED]) == ("FW: Hello", True)
    assert [m[PR_SUBJECT] for m in _all_props(emu, "Inbox")] == ["Hello"]


@pytest.mark.timeout(600)
@pytest.mark.parametrize("wave", [False, True], ids=["missing", "present"])
def test_play_a_sound_plays_the_file_only_if_it_is_there(wave):
    """The sample's sound is C:\\WINDOWS\\MEDIA\\CHIMES.WAV. Outlook 97 checks it with OpenFile(OF_EXIST) and plays
    it with PlaySound(SND_FILENAME), beside its own new-mail sound."""
    from windowsharness import outlook97

    emu, server = _with_rules("PlaySound")
    if wave:
        emu.files["C:\\WINDOWS\\MEDIA\\CHIMES.WAV"] = bytearray(b"RIFF\x24\0\0\0WAVEfmt ")
    beep = outlook97.until(lambda emu: ("MailBeep", 0) in emu.state.get("sounds_played", []), "the new-mail sound")
    _arrives(emu, server, then=[beep])
    sounds = emu.state.get("sounds_played", [])
    assert ("MailBeep", 0) in sounds
    # From files: not Outlook's new-mail sound (an alias), nor the Office Assistant's own (played from memory)
    assert [s for s in sounds if isinstance(s[0], str) and s[0] != "MailBeep"] == ([("C:\\WINDOWS\\Media\\chimes.wav", 0x20000)] if wave else [])


TEMPLATE = "C:\\Documents and Settings\\Administrator\\Desktop\\Appointment.oft"


@pytest.mark.timeout(600)
@pytest.mark.parametrize("subject, reply", [("", "RE: Hello"), ("Fixed subject", "Fixed subject")],
                         ids=["template without a subject", "template with one"])
def test_reply_using_a_template_runs_through_outlook_s_object_model(subject, reply):
    """"reply using a specific template", with an .oft that Outlook's own object model saved (CreateItem, then
    SaveAs olTemplate). RULESWIZ creates Outlook.Application: COM starts OUTLOOK.EXE -Embedding, which finds the
    running Outlook, hands it its command line with WM_COPYDATA and exits; the running Outlook registers its class
    objects, and RULESWIZ gets its own Outlook's object model. The reply goes to the sender by SMTP, with "RE: " and
    the message's subject when the template's subject is empty, and the template's body; no copy is kept."""
    from windowsharness import com, filesystem

    emu, server = _with_rules("ReplyUsingTemplate")

    def template(emu):
        folder = ""
        for part in TEMPLATE.split("\\")[1:-1]:
            folder += "\\" + part
            filesystem.create_directory(emu, "C:" + folder)
        item = com.create_object(emu, "Outlook.Application").call("CreateItem", 0)  # olMailItem
        item.put("Subject", subject)
        item.put("Body", "Template body")
        item.call("SaveAs", TEMPLATE, 2)  # olTemplate
        item.call("Close", 1)  # olDiscard

    _arrives(emu, server, template, sent=True)
    assert bytes(emu.files[TEMPLATE.upper()][:8]) == bytes.fromhex("d0cf11e0a1b11ae1")  # a compound file
    started = [e for e in emu.events if e[0] == "CreateProcess" and "OUTLOOK.EXE" in e[1]]
    assert [e[2] for e in started] == ["C:\\OFFICE\\OUTLOOK.EXE -Embedding"]
    assert ("ProcessExit", started[0][3], 0xFFFFFFFF, None) in emu.events
    ((sender, recipients, text),) = server.sent
    head, _, body = text.partition(b"\r\n\r\n")
    assert (sender, recipients) == ("outlook@example.com", ["kim@example.com"])
    assert f"\r\nSubject: {reply}\r\n".encode() in head and body.startswith(b"Template body")
    assert _all_props(emu, "Sent Items") == [] and [m[PR_SUBJECT] for m in _all_props(emu, "Inbox")] == ["Hello"]


# ----- the address book on real MAPI -----------------------------------------------------------------------------

def _address_book_dialog(seen):
    """A step: record the active dialog's title and its controls (class, ID, text)."""
    from windowsharness import user32

    def step(emu):
        ws = user32.windows(emu)
        dialog = ws[user32.GetActiveWindow(emu)]
        seen["dialog"] = (dialog.text, [(ws[c].cls.name, ws[c].menu, ws[c].text) for c in dialog.children])
        seen["containers"] = len(ws[next(c for c in dialog.children if ws[c].menu == 116)].control["items"])
    return step


@pytest.mark.timeout(600)
def test_from_people_picked_in_mapi_s_address_book_runs_on_arriving_mail():
    """With the Outlook Address Book (CONTAB32) in the profile and a contact with one e-mail address in Contacts:
    a new rule, "from people or distribution list" ticked and its value clicked opens MAPI's own address book
    (WMSUI32), titled "Rule Address", with one "From" box. "Bob" typed, From -> and OK, then "delete it". Outlook
    keeps the recipient as the address book gives it: eight properties, in this order, with the Outlook Address
    Book's entry ID. Mail from Bob is deleted when it arrives; mail from Kim stays."""
    from windowsharness import mailserver, outlook97, realmapi as rm, user32

    emu, server = _with_internet_mail()
    rm.initialize(emu)
    rm.add_service(emu, "Outlook", "CONTAB", "Outlook Address Book", {})
    rm.uninitialize(emu)
    seen = {}

    def contact(emu):
        store = rm.default_store(emu, rm.shared_session(emu))
        rm.create_contact(emu, rm.folders_by_name(emu, store)["Contacts"], "Bob Example", "bob@example.com")

    def mail(emu):
        for sender in ("Bob Example <bob@example.com>", "Kim Ellis <kim@example.com>"):
            server.deliver("outlook", mailserver.message(sender, ["Pat Doe <outlook@example.com>"], "Hello", "Hi"))
        return _collected(server)

    steps = outlook97.drive(emu, [
        contact, ALT, ord("T"), ord("Z"), (ALT, ord("N")), (ALT, ord("T")), HOME, DOWN, (ALT, ord("N")),
        outlook97.tick(0xCB), outlook97.click_value(1), _address_book_dialog(seen), _typed("Bob"), (ALT, ord("F")),
        ENTER, (ALT, ord("N")), outlook97.tick(0x12D), (ALT, ord("N")), (ALT, ord("N")), ENTER, ENTER,
        _checked(server), mail])
    assert outlook97.start(emu).kind == "idle" and not steps and emu.messages == []
    title, controls = seen["dialog"]
    assert title == b"Rule Address" and seen["containers"] == 2
    assert [(c, i, t) for c, i, t in controls if t] == [
        ("STATIC", 106, b"&Show Names from the:"), ("STATIC", 131, b"T&ype Name or Select from List:"),
        ("BUTTON", 109, b"&From ->"), ("STATIC", 132, b"Specify the address of the sender:"),
        ("BUTTON", 102, b"&New..."), ("BUTTON", 107, b"P&roperties"), ("BUTTON", 103, b"Fin&d..."),
        ("BUTTON", 104, b"Send O&ptions..."), ("BUTTON", 100, b"OK"), ("BUTTON", 2, b"Cancel"), ("BUTTON", 9, b"&Help")]
    assert ("WMSUIVLB", 105) in [(c, i) for c, i, _ in controls]  # the list of names: WMSUI32's own list box

    data = bytes(emu.files["C:\\WINDOWS\\OUTLOOK.RWZ"])
    assert b"\x22Bob Example (E-mail)\tBuild as I go" in data  # the rule is named after the person
    at = data.index(b"\x01\x80\xcb\x00") + 2 + 4 + 4 + 4  # the class tag, 0x00CB, 1, Reserved: then the list
    count, _, values, size = struct.unpack_from("<IIII", data, at)
    props = [struct.unpack_from("<I", data, at + 16 + 16 * k)[0] for k in range(values)]
    assert (count, values, size) == (1, 8, 0xFE)
    assert props == [0x0C150003, 0x3001001E, 0x0FFF0102, 0x3002001E, 0x300B0102, 0x3003001E, 0x0FFE0003, 0x39000003]
    block = data[at + 16: at + 16 + size]
    entry_size, entry_at = struct.unpack_from("<II", block, 16 * 2 + 8)
    entry_id = block[entry_at:entry_at + entry_size]
    assert entry_size == 63 and entry_id[4:20] == bytes.fromhex("fe42aa0a18c71a10e8850b651c240000")  # CONTAB32's UID
    assert b"SMTP:BOB@EXAMPLE.COM\0bob@example.com\0" in block

    assert [r[PR_SUBJECT] for r in _all_props(emu, "Deleted Items")] == ["Hello"]
    inbox = _all_props(emu, "Inbox")
    assert [r.get(0x0C1A001E) for r in inbox] == ["Kim Ellis"]  # PR_SENDER_NAME


# ----- the form chooser on real MAPI -----------------------------------------------------------------------------

def _form_chooser(seen, key):
    """A step: record the active dialog's title, the texts of its controls by ID and the texts drawn since the
    last such step."""
    from windowsharness import user32

    def step(emu):
        ws = user32.windows(emu)
        dialog = ws[user32.GetActiveWindow(emu)]
        seen[key] = (dialog.text, {ws[c].menu: ws[c].text for c in dialog.children},
                     [e[2][1] for e in emu.gdi_log if e[0] == "Text"])
        emu.gdi_log = []
    return step


@pytest.mark.timeout(600)
def test_uses_the_form_picked_in_mapi_s_form_chooser_needs_the_same_class():
    """Setup registers Outlook's forms in the local forms registry, whose provider is EMSUIX32. A new rule's "uses
    the form" value clicked opens that provider's own form chooser, titled "Rules Wizard": it shows the
    "Application Forms" library, with the forms that aren't hidden in alphabetical order, and the selected form's
    description. Down three times picks Message. The rule is named after the form and keeps its name and class.
    Mail from Internet Mail arrives as IPM.Note.RFC822, which isn't IPM.Note, so "delete it" leaves it alone."""
    from windowsharness import mailserver, outlook97

    emu, server = _with_internet_mail()
    assert [r for _, r in next(e for e in emu.events if e[0] == "register_forms")[1]] == [0] * 30
    seen = {}

    def mail(emu):
        server.deliver("outlook", mailserver.message("Bob Example <bob@example.com>",
                                                     ["Pat Doe <outlook@example.com>"], "Hello", "Hi"))
        return _collected(server)

    steps = outlook97.drive(emu, [
        ALT, ord("T"), ord("Z"), (ALT, ord("N")), (ALT, ord("T")), HOME, DOWN, (ALT, ord("N")),
        outlook97.tick(0xE4), _form_chooser(seen, "before"), outlook97.click_value(1), _form_chooser(seen, "opened"),
        DOWN, DOWN, DOWN, _form_chooser(seen, "picked"), ENTER, (ALT, ord("N")), outlook97.tick(0x12D),
        (ALT, ord("N")), (ALT, ord("N")), ENTER, ENTER, _checked(server), mail])
    assert outlook97.start(emu).kind == "idle" and not steps and emu.messages == []
    title, texts, drawn = seen["opened"]
    assert title == b"Rules Wizard" and texts[6134] == b"Application Forms"
    forms = [b"Appointment", b"Contact", b"Journal Entry", b"Message", b"Note", b"Post", b"Standard Default", b"Task"]
    at = drawn.index(forms[0])
    assert drawn[at:at + len(forms)] == forms and not any(drawn[at + len(forms):])
    assert (texts[6120], texts[6122]) == (b"This form is used to create appointments.\r\n\r\n", b"Microsoft")
    assert seen["picked"][1][6120] == b"This form is used to create email messages.\r\n\r\n"

    data = bytes(emu.files["C:\\WINDOWS\\OUTLOOK.RWZ"])
    assert b"\x15Message\tBuild as I go" in data  # the rule is named after the form
    assert b"\x01\x80\xe4\x00\x00\x00\x01\x00\x00\x00\x00\x00\x00\x00\x07Message\x08IPM.Note\x01\x80\x2d\x01" in data
    assert [(r[PR_SUBJECT], r[0x001A001E]) for r in _all_props(emu, "Inbox")] == [("Hello", "IPM.Note.RFC822")]
    assert _all_props(emu, "Deleted Items") == []


# A form of the user's own: Outlook's .cfg format, with one field of its own (Days, a PT_LONG named property in
# PS_PUBLIC_STRINGS), as a form designer's setup installs it.
VACATION_CFG = """[Description]
MessageClass=IPM.Note.Vacation
DesignerRuntimeGuid={0006F020-0000-0000-C000-000000000046}
CLSID={00061033-0000-0000-C000-000000000046}
DisplayName=Vacation Request
Category=Standard
Subcategory=Form
Comment=This form asks for days off.
LargeIcon=ipml.ico
SmallIcon=ipms.ico
VersionMajor=1
VersionMinor=0
Locale=enu
Hidden=0
Owner=Example
ComposeInFolder=0

[Platforms]
Platform2=NTx86
Platform9=Chicago

[Platform.NTx86]
CPU=ix86
OSVersion=WinNT3.5

[Platform.Chicago]
CPU=ix86
OSVersion=Win95

[Properties]
Property1=Days

[Property.Days]
Type=3
NmidPropset={00020329-0000-0000-C000-000000000046}
NmidString=Days
DisplayName=Days
SpecialType=0

[Verbs]
Verb1=1

[Verb.1]
DisplayName=&Open
Code=0
Flags=0
Attribs=2
""".replace("\n", "\r\n").encode()


def _field(path, menus):
    """A step: click the Document or Form Properties dialog's Field button and pick `path` ("menu/item") from its
    menu, recording each menu shown: [(text, [sub-item texts] or None)]."""
    from windowsharness import user32

    def step(emu):
        ws = user32.windows(emu)
        dialog = user32.GetActiveWindow(emu)
        button = next(c for c in ws[dialog].children if ws[c].menu == 2104)

        def pick(items, parts=path.split("/")):
            menus.append([(i["text"], [j["text"] for j in user32.menus(emu)[i["sub"]]] if i.get("sub") else None)
                          for i in items])
            for part in parts[:-1]:
                items = user32.menus(emu)[next(i["sub"] for i in items if i["text"].decode() == part)]
            return next(i["id"] for i in items if i["text"].decode() == parts[-1])

        emu.state["popup_menu_choice"] = pick
        user32.click(emu, button, 5, 5)
    return step


def _click(ident):
    """A step: click the active dialog's control `ident`."""
    from windowsharness import user32

    def step(emu):
        ws = user32.windows(emu)
        dialog = user32.GetActiveWindow(emu)
        user32.click(emu, next(c for c in ws[dialog].children if ws[c].menu == ident), 5, 5)
    return step


def _form_cache_description(data: bytes, message_class: str) -> dict:
    """A form's description as the local forms registry (EMSUIX32.DLL) keeps it in FRMCACHE.DAT: after the form's
    message class, a count and that many 16-byte entries laid out as SPropValues (the tag, 4 bytes, then the
    value, or for a string or GUID an offset from the end of the entries). Returns {tag: value} for the form's
    integers, booleans, strings and GUIDs. A boolean is the value's first 2 bytes, as in MAPI's SPropValue (its
    union's unsigned short b); the rest of the 4 are whatever was in memory."""
    at = data.index(message_class.encode() + b"\0") + len(message_class) + 1
    at = (at + 3) & ~3
    count = struct.unpack_from("<I", data, at)[0]
    base = at + 4 + 16 * count
    found = {}
    for n in range(count):
        tag, _, value = struct.unpack_from("<III", data, at + 4 + 16 * n)
        kind = tag & 0xFFFF
        if kind == 0x0003:
            found[tag] = value
        elif kind == 0x000B:
            found[tag] = bool(value & 0xFFFF)
        elif kind == 0x001E:
            found[tag] = data[base + value:data.index(b"\0", base + value)].decode("cp1252")
        elif kind == 0x0048:
            found[tag] = str(uuid.UUID(bytes_le=data[base + value:base + value + 16])).upper()
    return found


@pytest.mark.timeout(600)
def test_installing_a_form_keeps_its_description_keys():
    """Vacation Request installed from its .cfg (IMAPIFormContainer::InstallForm) with every [Description] key the
    installer reads: Number, ComposeCommand, ComposeInFolder=1, DesignerTool, DesignerToolGuid and
    DesignerRuntimeGuid. The local forms registry's description keeps them as the form's number (0x682B001E),
    compose command (0x682F001E), message behavior (0x68070003, 1), designer's name (0x682D001E) and GUID
    (0x682E0048) and runtime GUID (0x68090048). The flags (0x68060003) are 0, Hidden=0 is false (0x6803000B), and
    with no conflict property among the form's properties the conflict flag (0x6808000B) is false."""
    from windowsharness import outlook97, realmapi as rm

    cfg = VACATION_CFG.replace(b"ComposeInFolder=0", b"ComposeInFolder=1\r\nNumber=EX-42\r\n"
                               b"ComposeCommand=&Vacation Request\r\nDesignerTool=Example Designer\r\n"
                               b"DesignerToolGuid={11111111-2222-3333-4444-555555555555}")
    emu = outlook97.emulator(real_mapi=True)
    folder = "C:\\FORMS\\VACATION\\"
    for name in ("ipml.ico", "ipms.ico"):
        emu.files[(folder + name).upper()] = bytearray(open(binary.path(name), "rb").read())
    emu.files[folder + "VACATION.CFG"] = bytearray(cfg)
    rm.initialize(emu)
    assert outlook97.install_forms(emu, [folder + "VACATION.CFG"]) == [("VACATION.CFG", 0)]
    rm.uninitialize(emu)
    found = _form_cache_description(bytes(emu.files["C:\\WINDOWS\\FORMS\\FRMCACHE.DAT"]), "IPM.Note.Vacation")
    assert {t: found[t] for t in (0x682B001E, 0x682F001E, 0x68070003, 0x682D001E, 0x682E0048, 0x68090048,
                                  0x68060003, 0x6803000B, 0x6808000B, 0x6800001E)} == {
        0x682B001E: "EX-42", 0x682F001E: "&Vacation Request", 0x68070003: 1, 0x682D001E: "Example Designer",
        0x682E0048: "11111111-2222-3333-4444-555555555555", 0x68090048: "0006F020-0000-0000-C000-000000000046",
        0x68060003: 0, 0x6803000B: False, 0x6808000B: False, 0x6800001E: "IPM.Note.Vacation"}


@pytest.mark.timeout(600)
@pytest.mark.parametrize("value, flag", [("1", True), ("0", False)])
def test_a_form_s_conflict_extension_sets_its_conflict_flag(value, flag):
    """Vacation Request installed with an [Extensions] entry (MAPI's form configuration file format) for the named
    property {77F69534-6B7D-101B-9F0D-00AA003BA905}, ID 0, a PT_LONG. The installer looks it up among the form's
    extensions: with Value=1 the description's conflict flag (0x6808000B) is true, with Value=0 false."""
    from windowsharness import outlook97, realmapi as rm

    cfg = VACATION_CFG.replace(b"[Verbs]", b"[Extensions]\r\nExtension.A=Conflict\r\n\r\n[Extension.Conflict]\r\n"
                               b"Type=3\r\nNmidPropset={77F69534-6B7D-101B-9F0D-00AA003BA905}\r\nNmidInteger=0\r\n"
                               b"Value=" + value.encode() + b"\r\n\r\n[Verbs]")
    emu = outlook97.emulator(real_mapi=True)
    folder = "C:\\FORMS\\VACATION\\"
    for name in ("ipml.ico", "ipms.ico"):
        emu.files[(folder + name).upper()] = bytearray(open(binary.path(name), "rb").read())
    emu.files[folder + "VACATION.CFG"] = bytearray(cfg)
    rm.initialize(emu)
    assert outlook97.install_forms(emu, [folder + "VACATION.CFG"]) == [("VACATION.CFG", 0)]
    rm.uninitialize(emu)
    found = _form_cache_description(bytes(emu.files["C:\\WINDOWS\\FORMS\\FRMCACHE.DAT"]), "IPM.Note.Vacation")
    assert found[0x6808000B] == flag and found[0x68060003] == 0


@pytest.mark.timeout(600)
def test_form_fields_come_from_mapi_s_select_forms_dialog():
    """A form the user installed (Vacation Request, with a Days field) is picked in the forms registry's own Select
    Forms dialog, which "Forms..." in the Document or Form Properties dialog's Field menu opens. The dialog starts
    on the Inbox's library; its libraries are Inbox, Personal Forms and Application Forms, and Application Forms
    lists hidden forms too. Add -> moves the form to Selected Forms, and Close returns it. The Field menu then has
    a Vacation Request submenu with Days, which offers the number conditions. The rule, named "selected properties",
    keeps the field as a named property of its type, and the form's name and class."""
    from windowsharness import outlook97, realmapi as rm

    emu = outlook97.emulator(real_mapi=True)
    folder = "C:\\FORMS\\VACATION\\"
    for name in ("ipml.ico", "ipms.ico"):
        emu.files[(folder + name).upper()] = bytearray(open(binary.path(name), "rb").read())
    emu.files[folder + "VACATION.CFG"] = bytearray(VACATION_CFG)
    rm.initialize(emu)
    assert outlook97.install_forms(emu, [folder + "VACATION.CFG"]) == [("VACATION.CFG", 0)]
    rm.uninitialize(emu)
    outlook97.install_rules_wizard(emu)
    seen, menus, END = {}, [], 0x23
    steps = outlook97.drive(emu, [
        ALT, ord("T"), ord("Z"), (ALT, ord("N")), (ALT, ord("T")), HOME, DOWN, (ALT, ord("N")),
        outlook97.tick(0xDF), outlook97.click_value(1), _field("Forms...", menus), _form_chooser(seen, "opened"),
        DOWN, DOWN, _form_chooser(seen, "library"), TAB, END, _form_chooser(seen, "end"), (ALT, ord("A")),
        _form_chooser(seen, "added"), ENTER, _field("Vacation Request/Days", menus), _form_chooser(seen, "field"),
        (ALT, ord("C")), DOWN, DOWN, DOWN, (ALT, ord("V")), ord("5"), (ALT, ord("D")), _form_chooser(seen, "listed"),
        _click(1), (ALT, ord("N")), outlook97.tick(0x12D), (ALT, ord("N")), (ALT, ord("N")), ENTER, ENTER])
    stopped = outlook97.start(emu)
    assert stopped.kind == "idle" and not steps
    assert emu.messages == ['This rule, "selected properties," is a client-only rule, and will process only when '
                            'Outlook is running. There may be rules on the server that will run before it.']

    title, texts, _ = seen["opened"]
    assert title == b"Select Forms" and texts[6091] == b"Inbox" and texts[1] == b"Close"
    assert seen["library"][1][6091] == b"Application Forms"
    drawn = seen["library"][2] + seen["end"][2]
    assert b"Accept Meeting Response" in drawn and b"Task Request" in drawn  # hidden forms are listed too
    assert seen["end"][1][6081] == b"This form asks for days off.\r\n\r\n" and seen["end"][1][6082] == b"Example"
    assert menus[0] == [(b"Document fields", menus[0][0][1]), (b"", None), (b"Forms...", None)]
    assert menus[1][2:] == [(b"Vacation Request", [b"Days"]), (b"Forms...", None)]
    assert seen["field"][1][2105] == b"Days"

    data = bytes(emu.files["C:\\WINDOWS\\OUTLOOK.RWZ"])
    assert b"\x10Vacation Request" in data and b"\x11IPM.Note.Vacation" in data
    at = data.index(b"\x04Days") + 5
    tag, string_match = struct.unpack_from("<Ii", data, at)
    assert tag & 0xFFFF == 0x0003 and tag >> 16 >= 0x8000  # a named property, PT_LONG
    value_length = data[at + 8]
    assert struct.unpack_from("<3i", data, at + 9 + value_length) == (3, 0, 5)  # "is at least", in NumberValue2


# ----- a custom action: Microsoft's AdContac.dll sample ------------------------------------------------------------

def _controls(seen, key):
    """A step: record the active dialog's title and, for each control by ID, its text, enabled state, list items and
    selection."""
    from windowsharness import user32

    def step(emu):
        ws = user32.windows(emu)
        dialog = ws[user32.GetActiveWindow(emu)]
        seen[key] = (dialog.text, {ws[c].menu: (ws[c].text, ws[c].enabled,
                                                [i[0] for i in ws[c].__dict__.get("control", {}).get("items", [])],
                                                ws[c].__dict__.get("control", {}).get("cursel"))
                                   for c in dialog.children})
    return step


@pytest.mark.timeout(900)
def test_microsoft_s_add_sender_to_contacts_custom_action_ends_outlook_97():
    """Exchange 5.5's sample custom action, AdContac.dll, installed as its read-me says, with the Outlook Address Book
    in the profile. "perform a custom action" opens Select Custom Action, whose list holds the action's registry
    name. Change... opens the DLL's own dialog, which lists the Outlook Address Book's contact folders; its OK is off
    until one is picked. The action value is then "Add Sender to Contacts". The rule keeps the registry value with
    its first ";" turned into a NUL, then the action's name, the folder and the value.

    When mail from Bob arrives, the action makes a contact for him through Outlook's object model and saves it, which
    puts it in the default Contacts folder. It then moves it to the folder picked, which is the same folder. Outlook 97
    moves nothing when an item is already in the folder, so Move raises "Can't move the items." (DISP_E_EXCEPTION).
    The sample catches nothing, and Outlook ends with the C++ run-time's "abnormal program termination"."""
    from windowsharness import mailserver, outlook97, realmapi as rm

    emu, server = _with_internet_mail()
    rm.initialize(emu)
    rm.add_service(emu, "Outlook", "CONTAB", "Outlook Address Book", {})
    rm.uninitialize(emu)
    dll = outlook97.install_custom_action(emu, "AdContac.DLL", "ADCONTAC.REG", "D:\\WINNT\\SYSTEM32")

    def mail(emu):
        server.deliver("outlook", mailserver.message("Bob Example <bob@example.com>", ["Pat Doe <outlook@example.com>"],
                                                     "Hello", "Hi"))
        return _collected(server)

    thrown = []

    def watch(name, args, caller, esp):
        if name == "RaiseException" and args[0] == 0xE06D7363 and args[3]:  # a C++ throw: the object is the second
            thrown_object = emu.u32(emu.u32(args[3] + 4))
            words = [emu.u32(thrown_object + 4 * i) for i in range(8)]
            thrown.append(({w for w in words} & {0x80020009}, {emu.cstr(w) for w in words[3:7] if w} - {b""}))

    emu.call_observers.append(watch)
    seen = {}
    steps = outlook97.drive(emu, [
        ALT, ord("T"), ord("Z"), (ALT, ord("N")), (ALT, ord("T")), HOME, DOWN, (ALT, ord("N")), (ALT, ord("N")),
        outlook97.tick(0x13F), outlook97.click_value(1), _controls(seen, "select"), DOWN, (ALT, ord("C")),
        _controls(seen, "adcontac"), DOWN, _controls(seen, "picked"), ENTER, _controls(seen, "value"), ENTER,
        (ALT, ord("N")), (ALT, ord("N")), ENTER, ENTER, _checked(server), mail])
    stopped = outlook97.start(emu)
    assert stopped.kind == "exit" and not _left(steps)
    assert emu.messages == [
        EVERY_MESSAGE,
        'This rule, "AddSenderToContacts," is a client-only rule, and will process only when Outlook is running. '
        'There may be rules on the server that will run before it.',
        "Runtime Error!\n\nProgram: C:\\OFFICE\\OUTLOOK.EXE\n\n\r\nabnormal program termination\r\n"]

    title, controls = seen["select"]
    assert title == b"Select Custom Action" and controls[1901][2] == [b"AddSenderToContacts"]
    assert controls[1902][0] == b"Action value:" and controls[1904][0] == b"&Change..."
    title, controls = seen["adcontac"]
    assert title == b"AddSender - Select a Contact Folder"
    assert controls[1000][2] == [b"Contacts - Contacts / Personal Folders"] and not controls[1][1]  # OK is off
    assert seen["picked"][1][1][1]  # until a folder is picked
    assert seen["value"][1][1903][0] == b"Add Sender to Contacts"

    data = bytes(emu.files["C:\\WINDOWS\\OUTLOOK.RWZ"])
    value = ("4.0;" + dll + ";1").replace(";1", "\x001").encode()
    assert bytes([len(value)]) + value + b"\x13AddSenderToContacts\x08Contacts\x16Add Sender to Contacts" in data

    assert thrown[-1] == ({0x80020009}, {b"Can't move the items.", b"OutlLib.dll"})  # COleDispatchException
    contacts = _all_props(emu, "Contacts")
    assert [(c[0x3001001E], c[0x0037001E]) for c in contacts] == [("Bob Example", "Bob Example")]  # PR_DISPLAY_NAME
    assert "bob@example.com" in contacts[0].values()  # Email1Address, a named property


@pytest.mark.timeout(900)
@pytest.mark.parametrize("separator, asked", [(b";", 2), (b"\0", 1)], ids=["as chosen", "as saved"])
def test_the_custom_action_s_export_number_after_the_nul_is_not_read(separator, asked):
    """Outlook97_PerformCustomAction.rwz ("for every message", "perform a custom action") with its action made
    AdContac.dll's, and the registry value it was chosen from naming export 2: Location is `4.0;`path`;2`, as Select
    Custom Action copies it, or `4.0;`path NUL `2`, as Outlook 97 saves it once it has loaded the action (it writes
    the NUL over the ";" in Location itself). Mail arrives. With the ";", Outlook asks AdContac for export 2, which
    it doesn't have, and the action is skipped without a message. With the NUL, Outlook reads Location only as far
    as the NUL, so it asks for export 1, and AdContac's action runs (and ends Outlook, as in
    test_microsoft_s_add_sender_to_contacts_custom_action_ends_outlook_97)."""
    from windowsharness import mailserver, outlook97, realmapi as rm
    from windowsharness.o97corpus import RULES_FILE
    from windowsharness.ruleswiz import profile_stream
    from test_ruleswiz import sample

    emu, server = _with_rules("PerformCustomAction")
    rm.initialize(emu)
    rm.add_service(emu, "Outlook", "CONTAB", "Outlook Address Book", {})
    rm.uninitialize(emu)
    dll = outlook97.install_custom_action(emu, "AdContac.DLL", "ADCONTAC.REG", "D:\\WINNT\\SYSTEM32")
    g0 = sample("PerformCustomAction")
    at = g0.index(b"4.0;") - 1
    end = g0.index(b"\x08AutoRead", g0.index(b"b: 7|")) + 9
    location = b"4.0;" + dll.encode() + separator + b"2"
    action = (bytes([len(location)]) + location + b"\x13AddSenderToContacts\x08Contacts"
              b"\x16Add Sender to Contacts")
    emu.files[RULES_FILE.upper()] = bytearray(profile_stream(g0[:at] + action + g0[end:]))

    def mail(emu):
        server.deliver("outlook", mailserver.message("Bob Example <bob@example.com>", ["Pat Doe <outlook@example.com>"],
                                                     "Hello", "Hi"))
        return _collected(server)

    exports = []

    def watch(name, args, caller, esp):
        module = emu.module(args[0]) if name == "GetProcAddress" else None
        if module is not None and "ADCONTAC" in module.names:
            exports.append(args[1])

    emu.call_observers.append(watch)
    steps = outlook97.drive(emu, [_checked(server), mail])
    stopped = outlook97.start(emu)
    assert not _left(steps) and exports == [asked]
    if asked == 2:
        assert stopped.kind == "idle" and emu.messages == []
    else:
        assert stopped.kind == "exit" and emu.messages[-1].endswith("abnormal program termination\r\n")


# ----- the New Item Alert window on real MAPI -----------------------------------------------------------------------

@pytest.mark.timeout(600)
def test_the_alert_s_open_shows_the_message_in_outlook_s_own_window():
    """"notify me using": mail from Kim arrives, and the New Item Alert window, "New Messages of Interest", comes up
    with the rule's text and one row, selected: From and Subject. Open calls WMSUI32's ordinal 15, which looks up the
    message's form in the forms registry and asks COM for Outlook's form class object. COM starts OUTLOOK.EXE
    -Embedding, which hands over to the running Outlook; that registers its class objects, and Outlook shows the
    message in its own Message window."""
    from windowsharness import listview, mailserver, outlook97, user32

    emu, server = _with_rules("NotifyMe")
    seen = {}

    def alert(emu):
        return next(w for w in user32.windows(emu).values() if w.text == b"New Messages of Interest")

    def look(emu):
        ws, window = user32.windows(emu), alert(emu)
        controls = {ws[c].menu: ws[c] for c in window.children}
        seen["alert"] = (user32.windows(emu)[user32.GetActiveWindow(emu)].text, controls[3100].text,
                         listview.rows(emu, controls[3101]), listview.selected(emu, controls[3101]),
                         [(c.text, c.width) for c in listview._list(emu, controls[3101])["columns"]],
                         controls[1].text, controls[3102].text)
        user32.click(emu, controls[1].hwnd, 5, 5)  # Open

    def mail(emu):
        server.deliver("outlook", mailserver.message("Kim Ellis <kim@example.com>", ["Pat Doe <outlook@example.com>"],
                                                     "Hello", "Hi there"))
        return _collected(server)

    steps = outlook97.drive(emu, [_checked(server), mail, look])
    assert outlook97.start(emu).kind == "idle" and not steps
    assert seen["alert"] == (b"New Messages of Interest", b"Message", [[b"Kim Ellis", b"Hello"]], [0],
                             [(b"From", 130), (b"Subject", 216)], b"&Open", b"&Close")
    assert emu.messages == []
    assert ("CreateProcess", "C:\\OFFICE\\OUTLOOK.EXE", "C:\\OFFICE\\OUTLOOK.EXE -Embedding") in [e[:3] for e in emu.events]
    assert ("CoGetClassObject", "{0006F020-0000-0000-C000-000000000046}") in emu.events
    ws = user32.windows(emu)
    (note,) = [w for w in ws.values() if w.text.startswith(b"Hello - Message")]
    texts = []

    def walk(h):
        for c in ws[h].children:
            texts.append((ws[c].menu, user32.window_text(emu, c)))
            walk(c)
    walk(note.hwnd)
    shown = dict(t for t in texts if t[0] in (4097, 4099, 4101, 2748))
    assert shown == {4097: b"Kim Ellis [kim@example.com]", 4099: b"Pat Doe", 4101: b"Hello", 2748: b"Hi there\r\n"}


@pytest.mark.timeout(600)
def test_mapi_s_spooler_reports_a_message_no_transport_takes():
    """A message sent from Outlook's form to [FAX:123], with Internet Mail the profile's only transport. MAPI's
    spooler writes a non-delivery report into the Inbox:
    * REPORT.IPM.Note.NDR, subject "Undeliverable: Hello" (PR_SUBJECT_PREFIX "Undeliverable: ", MAPI32's string
      35), PidTagOriginalSubject, PidTagOriginalSubmitTime, PidTagOriginalDisplayTo and PidTagParentKey (the
      message's PR_SEARCH_KEY);
    * from "System Administrator" (string 36): sender and sent representing a one-off of type SYSTEM; received
      representing the message's sender; PidTagOriginatorNonDeliveryReportRequested false;
    * one recipient row, FAX:123, with PR_REPORT_TEXT string 37, PR_NDR_REASON_CODE 0, PR_NDR_DIAG_CODE -1 and
      PR_REPORT_TIME;
    * the message as an embedded attachment (ATTACH_EMBEDDED_MSG)."""
    from windowsharness import exchange, outlook97, realmapi as rm

    emu, _server = _with_internet_mail()
    steps = outlook97.drive(emu, [(CTRL, ord("N")), _typed("[FAX:123]"), TAB, TAB, _typed("Hello"), TAB,
                                  _typed("Hi there"), (ALT, ord("S")),
                                  outlook97.until(lambda emu: _all_props(emu, "Inbox"), "the non-delivery report")])
    assert outlook97.start(emu).kind == "idle" and not steps and emu.messages == []
    (sent,) = _all_props(emu, "Sent Items")
    (report,) = _all_props(emu, "Inbox")
    assert report[0x001A001E] == "REPORT.IPM.Note.NDR"
    assert (report[0x0037001E], report[0x003D001E], report[0x0049001E]) == ("Undeliverable: Hello",
                                                                            "Undeliverable: ", "Hello")
    assert report[0x004E0040] == sent[0x00390040] and report[0x0074001E] == "'123'"
    assert report[0x00250102] == sent[0x300B0102]  # PidTagParentKey: the message's search key
    administrator = exchange.one_off_entry_id("System Administrator", "SYSTEM", "System Administrator")
    assert (report[0x0C190102], report[0x0C1A001E]) == (administrator, "System Administrator")
    assert (report[0x00410102], report[0x0042001E]) == (administrator, "System Administrator")
    assert (report[0x00430102], report[0x0044001E]) == (sent[0x0C190102], sent[0x0C1A001E])
    assert report[0x0C08000B] is False

    store = rm.default_store(emu, rm.shared_session(emu))
    (row,) = rm.contents(emu, rm.folders_by_name(emu, store)["Inbox"])
    message, out = rm.open_entry(emu, store, row[rm.PR_ENTRYID]), emu.alloc(4)
    rm.check("GetRecipientTable", rm.vcall(emu, message, 18, 0, out))
    (recipient,) = rm.all_rows(emu, emu.u32(out))
    assert (recipient[0x3002001E], recipient[0x3003001E]) == ("FAX", "123")
    assert recipient[0x1001001E] == "No transport provider was available for delivery to this recipient."
    assert (recipient[0x0C040003], recipient[0x0C050003]) == (0, 0xFFFFFFFF)
    assert 0x00320040 in recipient
    rm.check("GetAttachmentTable", rm.vcall(emu, message, 14, 0, out))
    (attachment,) = rm.all_rows(emu, emu.u32(out))
    assert (attachment[0x37050003], attachment[0x3704001E]) == (5, "Hello")  # ATTACH_EMBEDDED_MSG
