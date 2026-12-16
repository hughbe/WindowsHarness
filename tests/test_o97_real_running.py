"""Outlook 97's Rules Wizard running rules inside Outlook 97 on Windows Messaging's own MAPI and the CD's Exchange
client (EMSMDB32), against exchange.py's server: the deferred action messages it handles, which provider names it
takes, rescans of the Deferred Action Folder, new mail in a folder other than the Inbox, and the conditions Internet
Mail can't give a message (a flag, a message class, categories, importance, sensitivity and recipient rows).
What the client does is its own; what the server answers is the model's."""

import struct

import pytest

from test_exchange import ALT, DOWN, ENTER, ESC, HOME, MAIL, SPACE, _exchange, _uploaded_forward_and_category

DAY = 864000000000  # 100-ns units
RULES_SECTION_KEY = "f86ed2903a4a11cfb57e524153480001"
PROFILES = "Software\\Microsoft\\Windows NT\\CurrentVersion\\Windows Messaging Subsystem\\Profiles\\Outlook\\"
PS_PUBLIC_STRINGS = struct.pack("<IHH", 0x00020329, 0, 0) + bytes.fromhex("c000000000000046")
PSETID_COMMON = struct.pack("<IHH", 0x00062008, 0, 0) + bytes.fromhex("c000000000000046")
DEFERRED_ACTION = "IPC.Microsoft Exchange 4.0.Deferred Action"
DEFERRED_ERROR = "IPC.Microsoft Exchange 4.0.Deferred Error"


def _category_rule():
    """The server rule Outlook 97 uploads for Outlook97_AssignToCategory.rwz: RES_EXIST on PR_MESSAGE_CLASS, and
    OP_DEFER_ACTION "1" (client-only), provider RuleOrganizer."""
    from windowsharness import exstore

    uploaded, _ = _uploaded_forward_and_category()
    rule = {k: v for k, v in uploaded[1].items() if k != exstore.PR_RULE_ID}
    assert [a["type"] for a in rule[exstore.PR_RULE_ACTIONS].decoded] == [exstore.OP_DEFER_ACTION]
    return rule


def _rules(*bodies):
    from windowsharness.ruleswiz import profile_stream
    from test_ruleswiz import rule_set

    return profile_stream(rule_set(*bodies))


def _category2():
    from test_ruleswiz import one_rule

    return one_rule("AssignToCategory").replace(b"\x08category", b"\x09category2")


def _subject_word_then_category():
    """One rule: "with word in the subject" (Outlook97_SubjectContains.rwz) and "assign it to the category category"."""
    from test_ruleswiz import one_rule

    subject, action = one_rule("SubjectContains"), one_rule("AssignToCategory")
    action = action[action.index(b"\x01\x803\x01\x00\x00"):]
    at = 1 + subject[0] + 12
    return subject[:at] + struct.pack("<H", struct.unpack_from("<H", subject, at)[0] + 1) + subject[at + 2:] + action


def _store(server):
    return server.store(server.mailboxes[0])


def _folder(server, name):
    from windowsharness import exstore

    return _store(server).special[exstore.SPECIAL.index(name)]


def _categories(message):
    return [v for v in message.props.values() if isinstance(v, list) and all(isinstance(s, str) for s in v)]


def _handled(server):
    """What a step that delivers mail returns: wait until Outlook has fetched the server's notification since, and
    the extension has handled every deferred action message."""
    from windowsharness import outlook97

    return outlook97.until(lambda emu: server.notifications_fetched()
                           and not _folder(server, "Deferred Action").messages, "the new mail handled")


def _start(emu, *steps):
    from windowsharness import outlook97

    left = outlook97.drive(emu, [*steps])
    assert outlook97.start(emu).kind == "idle" and not left


def _set_profile_guid(emu, guid):
    """The rules' profile section with "show rules for all profiles" (0x6001000B) 1 and the profile GUID
    (0x60020048) `guid`, as Outlook 97 writes them the first time it needs them (it makes the GUID itself)."""
    from windowsharness import registry

    table = registry.table(emu)
    key = next((k for k in table if isinstance(k, tuple) and k[-1].lower().endswith(RULES_SECTION_KEY)),
               (0x80000001, PROFILES + RULES_SECTION_KEY))
    values = table.setdefault(key, {})
    values["000b6001"] = (3, b"\x01\x00")
    values["00486002"] = (3, guid)


# ----- deferred action messages waiting when Outlook starts ---------------------------------------------------------

@pytest.mark.timeout(900)
def test_a_deferred_action_message_waiting_at_start_runs_every_rule():
    """The server has Outlook 97's upload of the category rule. Mail delivered while Outlook isn't running leaves a
    deferred action message for that rule. The rules file has the category rule and a second one, "category2",
    neither marked as uploaded. When Outlook starts it runs both rules on the message, not only the one the deferred
    action message is for, and deletes the deferred action message."""
    from test_ruleswiz import one_rule

    emu, server = _exchange(rules=_rules(one_rule("AssignToCategory"), _category2()))
    _store(server).add_rules(_folder(server, "Inbox"), [_category_rule()])
    message = server.deliver("kim", MAIL)
    assert [m.props[0x001A001E] for m in _folder(server, "Deferred Action").messages] == [DEFERRED_ACTION]
    _start(emu)
    assert emu.messages == []
    assert _categories(message) == [["category", "category2"]]
    assert _folder(server, "Deferred Action").messages == []


@pytest.mark.timeout(900)
def test_a_deferred_action_message_s_rules_test_their_conditions_again():
    """The server's rule is the category rule as uploaded, which every message passes; the rules file's rule
    has "with word in the subject" before the category. Two messages delivered while Outlook isn't running each
    leave a deferred action message. Outlook runs the rule on both originals, testing the subject: only "a word"
    gets the category. Both deferred action messages are deleted."""
    emu, server = _exchange(rules=_rules(_subject_word_then_category()))
    _store(server).add_rules(_folder(server, "Inbox"), [_category_rule()])
    miss = server.deliver("kim", {**MAIL, 0x0037001E: "hello"})
    hit = server.deliver("kim", {**MAIL, 0x0037001E: "a word"})
    assert len(_folder(server, "Deferred Action").messages) == 2
    _start(emu)
    assert _categories(miss) == [] and _categories(hit) == [["category"]]
    assert _folder(server, "Deferred Action").messages == []


GUID = bytes.fromhex("0123456789abcdef0011223344556677")


@pytest.mark.timeout(900)
@pytest.mark.parametrize("provider, handled", [
    ("RuleOrganizer", True),
    ("RuleOrganizer" + GUID.hex().upper(), True),  # this profile's GUID, its bytes in order
    ("RuleOrganizer" + GUID.hex(), False),  # the same in lower case
    ("RuleOrganizer" + "AB" * 16, False),  # another profile's
    ("ruleorganizer", False),
    ("MSFT:TDX Rules", False),
])
def test_which_deferred_action_messages_outlook_97_handles(provider, handled):
    """The category rule as uploaded, with the server rule's provider changed, so the deferred action message the
    server leaves has that PR_RULE_PROVIDER. The rules file has the category rule, not marked as uploaded, and the
    rules' profile section has the GUID 0123456789ABCDEF0011223344556677. When Outlook starts, it runs its rules on
    the message and deletes the deferred action message only for RuleOrganizer and RuleOrganizer followed by the
    GUID's 16 bytes in upper-case hex; others stay, and the message gets no category."""
    from windowsharness import exstore
    from test_ruleswiz import one_rule

    emu, server = _exchange(rules=_rules(one_rule("AssignToCategory")))
    _set_profile_guid(emu, GUID)
    _store(server).add_rules(_folder(server, "Inbox"), [{**_category_rule(), exstore.PR_RULE_PROVIDER: provider}])
    message = server.deliver("kim", MAIL)
    (dam,) = _folder(server, "Deferred Action").messages
    assert dam.props[exstore.PR_RULE_PROVIDER] == provider
    _start(emu)
    assert emu.messages == []
    assert (_categories(message) == [["category"]]) == handled and (_categories(message) == []) == (not handled)
    assert _folder(server, "Deferred Action").messages == ([] if handled else [dam])


@pytest.mark.timeout(900)
def test_a_profile_that_downloads_handles_a_deferred_action_message_only_once_back_patched():
    """A profile whose default store is Personal Folders, so EMSMDB32's transport downloads new mail. Mail
    delivered while Outlook isn't running leaves a deferred action message, not back-patched. When Outlook starts it
    doesn't handle it: it never sets the category on the server's copy of the message. The transport then downloads
    the message to Personal Folders and back-patches the deferred action message; Outlook runs the rule on the copy
    in Personal Folders, as new mail, and deletes the deferred action message."""
    from windowsharness import exstore, realmapi as rm
    from test_ruleswiz import one_rule

    emu, server = _exchange(pst=True, rules=_rules(one_rule("AssignToCategory")))
    _store(server).add_rules(_folder(server, "Inbox"), [_category_rule()])
    message = server.deliver("kim", MAIL)
    (dam,) = _folder(server, "Deferred Action").messages
    assert dam.props[exstore.PR_DAM_BACK_PATCHED] is False
    seen = {}

    def wait(emu):
        from windowsharness import outlook97

        return outlook97.until(lambda emu: not _folder(server, "Deferred Action").messages,
                               "the deferred action message handled")

    def look(emu):
        store = rm.default_store(emu, rm.shared_session(emu))
        inbox = rm.folders_by_name(emu, store)["Inbox"]
        seen["pst"] = []
        for row in rm.contents(emu, inbox):
            opened = rm.open_entry(emu, store, row[rm.PR_ENTRYID])
            count, out = emu.alloc(4), emu.alloc(4)
            rm.vcall(emu, opened, 5, 0, 0, count, out)
            props = rm.props(emu, emu.u32(out), emu.u32(count))
            seen["pst"].append((props.get(0x0037001E), [v for v in props.values() if v == ["category"]]))

    _start(emu, wait, look)
    assert dam.props[exstore.PR_DAM_BACK_PATCHED] is True
    assert _categories(message) == []  # the server's copy was never given it
    assert seen["pst"] == [("Hello", [["category"]])]
    assert _folder(server, "Deferred Action").messages == []


# ----- rescans and other table notifications on the Deferred Action Folder -------------------------------------------

def _dam(server, provider, age_days, message_class=DEFERRED_ACTION, subject="hello"):
    """A deferred action (or error) message put straight into the Deferred Action Folder, with no notification,
    as the server model makes one, for a new original message in the Inbox (also put there without one). Its
    PR_CREATION_TIME is `age_days` days before the emulator's clock."""
    from windowsharness import exstore, winapi

    store = _store(server)
    inbox = _folder(server, "Inbox")
    now = winapi.now_filetime(server.emu)
    original = store.add_message(inbox, {**MAIL, 0x0037001E: subject, exstore.PR_CREATION_TIME: now})
    props = {exstore.PR_MESSAGE_CLASS: message_class, exstore.PR_DAM_BACK_PATCHED: False,
             exstore.PR_DAM_ORIGINAL_ENTRYID: store.message_entry_id(original), exstore.PR_RULE_PROVIDER: provider,
             exstore.PR_RULE_FOLDER_ENTRYID: store.folder_entry_id(inbox), exstore.PR_RULE_FOLDER_FID: inbox.fid,
             exstore.PR_CLIENT_ACTIONS: struct.pack("<HHBII", 1, 10, exstore.OP_DEFER_ACTION, 0, 0) + b"1",
             exstore.PR_RULE_IDS: struct.pack("<Q", 1), exstore.PR_CREATION_TIME: now - int(age_days * DAY)}
    dam = store.add_message(_folder(server, "Deferred Action"), props)
    dam.props[exstore.PR_DAM_ORIGINAL_SERVER_ID] = exstore.server_id(inbox.fid, original.mid)
    original.props[exstore.PR_HAS_DAMS] = True
    return original, dam


def _rescan(rows, event):
    """Outlook started with the category rule, not uploaded; then deferred action messages for `rows`
    (provider, age in days, class) put in the folder unannounced, and each contents table open on the folder
    sent `event`: "changed" is MS-OXCNOTIF's basic TableChanged; "modified" a TableRowModified for each new row.
    Returns the rows' originals, the messages and what stays in the folder."""
    from windowsharness import outlook97
    from test_ruleswiz import one_rule

    emu, server = _exchange(rules=_rules(one_rule("AssignToCategory")))
    made = []

    def put(emu):
        daf = _folder(server, "Deferred Action")
        made.extend(_dam(server, *row) for row in rows)
        for session in server.sessions(server.mailboxes[0]):
            if event == "changed":
                for handle, table in session.contents_tables(daf):
                    session.notify(table.logon_id, handle, struct.pack("<HH", 0x0100, 0x0001))
            else:
                for _, dam in made:
                    session.row_added(dam, 0x0005)
            server.wake(session)
        return outlook97.until(lambda emu: server.notifications_fetched() and outlook97.deferred_actions_handled(emu),
                               "the Deferred Action Folder read again")

    # The Inbox Assistant's start-up read over first, so the messages come after it
    _start(emu, outlook97.until(outlook97.deferred_actions_handled, "the start-up read"), put)
    assert emu.messages == []
    return made, list(_folder(server, "Deferred Action").messages)


@pytest.mark.timeout(900)
def test_a_rescan_deletes_its_own_messages_and_other_profiles_old_ones_without_running_rules():
    """After the start, six messages come into the Deferred Action Folder unannounced, then the folder's table
    reports TableChanged. Outlook reads the folder again and deletes, without running its rules: its own deferred
    action message (RuleOrganizer), another profile's (RuleOrganizer and another GUID) 61 days old, and a
    deferred error from RuleOrganizerXYZ 61 days old. Another profile's 59 days old, ruleorganizer's and Test's
    stay, old as they are. MSFT:TDX Rules' goes too, but that is the Inbox Assistant (EMSUIX32, also in this
    profile), whose own provider it is (Exchange assistants §8)."""
    other = "RuleOrganizer" + "AB" * 16
    rows = [("RuleOrganizer", 0), (other, 61), (other, 59), ("RuleOrganizerXYZ", 61, DEFERRED_ERROR),
            ("MSFT:TDX Rules", 61), ("ruleorganizer", 61), ("Test", 61)]
    made, left = _rescan(rows, "changed")
    assert [_categories(original) for original, _ in made] == [[]] * 7
    assert left == [made[2][1], made[5][1], made[6][1]]


@pytest.mark.timeout(900)
def test_a_changed_row_does_nothing_in_a_profile_that_doesn_t_download():
    """As above, but each new row is reported as TableRowModified, in a profile whose default store is the mailbox:
    nothing is deleted and no rule runs."""
    made, left = _rescan([("RuleOrganizer", 0), ("RuleOrganizer" + "AB" * 16, 61)], "modified")
    assert [_categories(original) for original, _ in made] == [[], []]
    assert left == [dam for _, dam in made]


# ----- new mail ---------------------------------------------------------------------------------------------------

def _move_rule(folder):
    """A server rule of another provider that moves every message to `folder` (MS-OXORULE 2.2.5.1.2.1: a
    ServerEid for a folder in this store)."""
    from windowsharness import exstore

    data = struct.pack("<BH", 1, 0) + struct.pack("<H", 21) + b"\x01" + struct.pack("<QQI", folder.fid, 0, 0)
    raw = struct.pack("<HHBII", 1, 9 + len(data), exstore.OP_MOVE, 0, 0) + data
    return {exstore.PR_RULE_SEQUENCE: 10, exstore.PR_RULE_STATE: 1, exstore.PR_RULE_LEVEL: 0,
            exstore.PR_RULE_PROVIDER: "Test", exstore.PR_RULE_NAME: "move",
            exstore.PR_RULE_ACTIONS: exstore.Encoded(raw, exstore.read_actions(exstore.In(raw)))}


@pytest.mark.timeout(900)
@pytest.mark.parametrize("name, moved, ran", [
    ("AssignToCategory", True, True),  # the new-mail notification names another folder
    ("NotifyRead", False, False),  # no rule for received messages
])
def test_new_mail_runs_the_rules_wherever_it_is(name, moved, ran):
    """Mail delivered while Outlook runs, moved by a server rule to "Elsewhere" (a folder under the Inbox) or left
    in the Inbox. EMSMDB32 reports the new mail in that folder, and Outlook runs its rules on it: the category is
    set. With only a rule for sent messages, Outlook doesn't open the message at all."""
    from test_exchange import _rop_buffers
    from test_ruleswiz import one_rule

    emu, server = _exchange(rules=_rules(one_rule(name)))
    store = _store(server)
    inbox = _folder(server, "Inbox")
    elsewhere = store.folder("Elsewhere", inbox)
    if moved:
        store.add_rules(inbox, [_move_rule(elsewhere)])
    seen = {}

    def deliver(emu):
        seen["start"] = len(server.log)
        seen["message"] = server.deliver("kim", MAIL)
        return _handled(server)

    _start(emu, deliver)
    message = seen["message"]
    assert message.folder is (elsewhere if moved else inbox)
    if name == "AssignToCategory":
        assert _categories(message) == ([["category"]] if ran else [])
    opened = [request for request, _ in _rop_buffers(server, seen["start"])
              if struct.pack("<Q", message.folder.fid) + b"\x03" + struct.pack("<Q", message.mid) in request]
    assert bool(opened) == ran


@pytest.mark.timeout(900)
def test_a_rule_for_received_mail_leaves_a_sent_message_alone():
    """The category rule (for received messages) and a message written in Outlook's form and sent: the copy in
    Sent Items and what goes to the server have no category."""
    from windowsharness import user32
    from test_exchange import TAB
    from test_ruleswiz import one_rule

    emu, server = _exchange(rules=_rules(one_rule("AssignToCategory")))
    _start(emu, (0x11, ord("N")), lambda emu: user32.type_text(emu, "lee@example.org"), TAB, TAB,
           lambda emu: user32.type_text(emu, "Hello"), TAB, lambda emu: user32.type_text(emu, "Hi there"),
           (ALT, ord("S")))
    ((sent, _, _),) = server.connectors["SMTP"]
    (copy,) = _folder(server, "Sent Items").messages
    assert not [v for v in sent.values() if v == ["category"]] and _categories(copy) == []


@pytest.mark.timeout(900)
def test_the_client_only_warning_without_an_exchange_mailbox():
    """In a profile with Personal Folders and Internet Mail, and no Exchange mailbox: New, "Build as I go", no
    condition, "delete it" and "clear the Message flag", Finish, OK. Outlook 97 still gives the client-only
    warning."""
    from test_realmapi import _with_internet_mail

    emu, _ = _with_internet_mail()
    N = ord("N")
    _start(emu, ALT, ord("T"), ord("Z"), (ALT, N), (ALT, ord("T")), HOME, DOWN, (ALT, N), (ALT, N), DOWN, DOWN, SPACE,
           DOWN, DOWN, DOWN, DOWN, DOWN, SPACE, (ALT, N), (ALT, N), ENTER, ENTER)
    assert ('This rule, "clear the Message Flag," is a client-only rule, and will process only when Outlook is '
            'running. There may be rules on the server that will run before it.') in emu.messages


# ----- conditions on mail delivered by Exchange -------------------------------------------------------------------

def _named(server, guid, kind, name, prop_type):
    from windowsharness import exstore

    return exstore.named_id(_store(server).names, (guid, kind, name)) << 16 | prop_type


def _one_off(name):
    """The sample's first address: (display name, "TYPE:ADDRESS" search key)."""
    from windowsharness.mapisys import MAPI_ONE_OFF_UID, parse_one_off
    from test_ruleswiz import sample

    g0 = sample(name)
    display, addrtype, address, _ = parse_one_off(g0[g0.find(MAPI_ONE_OFF_UID) - 4:])
    return display, addrtype, address, f"{addrtype}:{address}".upper().encode() + b"\0"


def _mails(server, name):
    """(subject, properties, recipients) for each message of the condition's test, and the subjects that match."""
    keywords = _named(server, PS_PUBLIC_STRINGS, 1, "Keywords", 0x101E)
    flag_text = _named(server, PSETID_COMMON, 0, 0x8530, 0x001E)  # PidLidFlagRequest
    if name == "Flagged":
        flagged = lambda text, status=2: {0x10900003: status, **({flag_text: text} if text is not None else {})}
        return [("exact", flagged("Do not Forward"), None), ("case", flagged("DO NOT FORWARD"), None),
                ("longer", flagged("Do not Forward it"), None), ("no text", flagged(None), None),
                ("completed", flagged("Do not Forward", 1), None), ("plain", {}, None)], ["exact", "case"]
    if name == "OutOfOffice":
        oof = lambda cls: {0x001A001E: cls}
        return [("oof", oof("IPM.Note.Rules.OofTemplate.Microsoft"), None),
                ("oof case", oof("ipm.note.rules.ooftemplate.microsoft"), None),
                ("oof subclass", oof("IPM.Note.Rules.OofTemplate.Microsoft.X"), None),
                ("plain", oof("IPM.Note"), None)], ["oof", "oof case"]
    if name == "AssignedToCategory":
        tagged = lambda *words: {keywords: list(words)}
        return [("both", tagged("Work", "Home"), None), ("case", tagged("home", "WORK", "Other"), None),
                ("one", tagged("Home"), None), ("contains", tagged("Workplace", "Home"), None),
                ("none", {}, None)], ["both", "case"]
    if name in ("Importance", "Sensitivity"):
        tag = 0x00170003 if name == "Importance" else 0x00360003
        return [("high", {tag: 2}, None), ("personal", {tag: 1}, None), ("normal", {tag: 0}, None)], (
            ["high"] if name == "Importance" else ["personal"])
    display, addrtype, address, key = _one_off(name)
    if name == "From":
        sender = lambda key: {0x0C1D0102: key}
        return [("from it", sender(key), None), ("lower case", sender(key.lower()), None),
                ("no NUL", sender(key[:-1]), None), ("other", sender(b"SMTP:LEE@EXAMPLE.COM\0"), None)], ["from it"]
    row = lambda kind, key: {0x3001001E: display, 0x3002001E: addrtype, 0x3003001E: address, 0x0C150003: kind,
                             0x300B0102: key}
    kim = {0x3001001E: "Kim Ellis", 0x3002001E: "SMTP", 0x3003001E: "kim@example.com", 0x0C150003: 1,
           0x300B0102: b"SMTP:KIM@EXAMPLE.COM\0"}
    return [("to it", {}, [kim, row(1, key)]), ("cc it", {}, [kim, row(2, key)]), ("bcc it", {}, [kim, row(3, key)]),
            ("other", {}, [kim])], ["to it", "cc it"]


@pytest.mark.timeout(900)
@pytest.mark.parametrize("name", ["Flagged", "OutOfOffice", "AssignedToCategory", "Importance", "Sensitivity",
                                  "From", "SentTo"])
def test_a_condition_tests_mail_delivered_by_exchange(name):
    """Each sample's condition, with "delete it" added and the category list "Work;Home" for "assigned to
    category", on mail delivered by the Exchange server while Outlook runs, with the properties set as the
    condition needs: the flag status and PidLidFlagRequest ("Do not Forward"), the message class, the Keywords,
    PR_IMPORTANCE (high) and PR_SENSITIVITY (personal), PR_SENDER_SEARCH_KEY, and recipient rows with
    PR_RECIPIENT_TYPE and PR_SEARCH_KEY (the sample's one-off address). The messages that match go to Deleted
    Items."""
    from test_realmapi import _with_delete
    from test_ruleswiz import sample

    g0 = sample(name)
    if name == "AssignedToCategory":
        g0 = g0.replace(b"\x00\x08category", b"\x00\x09Work;Home", 1)
    emu, server = _exchange(rules=_rules(_with_delete(g0)[2:]))
    mails, deleted = _mails(server, name)

    def deliver(emu):
        for subject, props, recipients in mails:
            server.deliver("kim", {**MAIL, 0x0037001E: subject, **props}, recipients or ())
        return _handled(server)

    _start(emu, deliver)
    assert emu.messages == []
    assert sorted(m.props[0x0037001E] for m in _folder(server, "Deleted Items").messages) == sorted(deleted)


# ----- Create Rule ------------------------------------------------------------------------------------------------

@pytest.mark.timeout(900)
def test_create_rule_on_a_flagged_message_with_categories_delivered_by_exchange():
    """A message delivered by the Exchange server with a flag (PR_FLAG_STATUS 2 and PidLidFlagRequest "Follow
    up") and categories (Keywords "Work" and "Home"), opened from the Inbox: Create Rule lists "from", the two
    subject conditions, "flagged for action" and "assigned to category" first, with the flag text and the
    categories joined with "; ". Ticking the flag and the categories and "delete it" saves a client-only rule named
    after the flag, with no template."""
    from windowsharness import user32

    emu, server = _exchange()
    keywords = _named(server, PS_PUBLIC_STRINGS, 1, "Keywords", 0x101E)
    flag_text = _named(server, PSETID_COMMON, 0, 0x8530, 0x001E)
    server.deliver("kim", {**MAIL, 0x0037001E: "Budget", 0x10900003: 2, flag_text: "Follow up",
                           keywords: ["Work", "Home"]})
    seen = {}

    def conditions(emu):
        items = user32.windows(emu)[user32.GetFocus(emu)].control["items"]
        seen["conditions"] = [emu.u32(emu.u32(emu.u32(data + 8) + 12) + 4) for _, data in items]

    _start(emu, HOME, ENTER, ALT, ord("T"), ord("C"), conditions, HOME, DOWN, DOWN, DOWN, SPACE, DOWN, SPACE,
           (ALT, ord("N")), DOWN, DOWN, SPACE, (ALT, ord("N")), (ALT, ord("N")), ENTER)
    assert emu.messages[:1] == [
        'This rule, "Follow up," is a client-only rule, and will process only when Outlook is running. There may be '
        'rules on the server that will run before it.']
    assert seen["conditions"][:5] == [0xCB, 0xCD, 0xCF, 0xD0, 0xD7]
    data = bytes(emu.files["C:\\WINDOWS\\OUTLOOK.RWZ"])
    assert b"\x0aFollow up\t\x01" in data and b"Work; Home" in data
