"""The Exchange client on the Outlook 97 CD (EMSUI32.DLL, EMSABP32.DLL and EMSMDB32.DLL, the Microsoft Exchange
Server service) run in the emulator against exchange.py's server, over the RPC model (rpcrt4.py, ndr.py): the
service configured as its General page configures it, Outlook 97 started on the mailbox, and the Rules Wizard
uploading a rule. What the client sends is its own; what the server answers is the model's."""

import os
import struct
import uuid

import pytest

from windowsharness import binary

pytestmark = pytest.mark.skipif(
    not os.path.exists(os.path.join(binary.CACHE_DIR, "EMSMDB32.DLL")) and not os.path.exists(binary.OUTLOOK97_ISO),
    reason="needs the Outlook 97 CD image (OUTLOOK97_ISO)")

ESC, ENTER, ALT, SPACE, HOME, DOWN = 0x1B, 0x0D, 0x12, 0x20, 0x24, 0x28
PROFILES = "Software\\Microsoft\\Windows NT\\CurrentVersion\\Windows Messaging Subsystem\\Profiles\\Outlook\\"
EMSMDB_SECTION = "13dbb0c8aa05101a9bb000aa002fc45a"  # the service's global profile section (EMSUI32)


def _exchange(pst=False, rules=None, rules_wizard=True, others=()):
    """_new_exchange()'s Outlook and server, made once per test process for each set of arguments and put back as
    made for each later test (checkpoint.reuse). Started with nothing changed but drive()'s steps, Outlook starts
    from a checkpoint of its first idle (outlook97.start)."""
    from windowsharness import checkpoint

    def make():
        emu, server = _new_exchange(pst, rules, rules_wizard, others)
        server.store(server.mailboxes[0])  # made now, as Outlook's logon would: a test that only reads it changes nothing
        return emu, server

    return checkpoint.reuse(("exchange", pst, rules, rules_wizard, tuple(map(tuple, others))), make)


def _new_exchange(pst=False, rules=None, rules_wizard=True, others=()):
    """Outlook 97 on real MAPI with a profile whose only service is Microsoft Exchange Server, for mailbox "kim" on
    server EXCHANGE1, with the Rules Wizard installed unless `rules_wizard` is false. The server has an SMTP
    connector. With `pst`, the profile
    starts with Personal Folders, its default store, so new mail is delivered there. With `rules`, OUTLOOK.RWZ
    holds them, and the profile has the rules' profile section, as once Outlook has saved rules in it. `others` are
    more mailboxes on the server, as (alias, display name, SMTP address)."""
    from windowsharness import exchange, outlook97, realmapi as rm

    emu = outlook97.emulator(profile=None, real_mapi=True)
    outlook97.install_exchange_client(emu)
    mailboxes = [exchange.Mailbox("kim", "Kim Ellis", "kim@example.com")] + [exchange.Mailbox(*m) for m in others]
    server = exchange.install(emu, exchange.ExchangeServer(mailboxes=mailboxes, connectors={"SMTP": []}))
    rm.initialize(emu)
    if pst:
        rm.create_profile(emu, "Outlook", "C:\\WINDOWS\\outlook.pst")
    else:
        rm.create_empty_profile(emu, "Outlook")
    rm.add_exchange(emu, "Outlook", "EXCHANGE1", "kim")
    if rules is not None:
        from test_realmapi import MAPI_MODIFY, RULES_SECTION

        session = rm.logon(emu, "Outlook")
        out = emu.alloc(4)
        rm.check("OpenProfileSection", rm.vcall(emu, session, 7, emu.alloc_bytes(RULES_SECTION), 0, MAPI_MODIFY, out))
        rm.vcall(emu, emu.u32(out), 2)
        rm.logoff(emu, session)
        emu.files["C:\\WINDOWS\\OUTLOOK.RWZ"] = bytearray(rules)
    rm.uninitialize(emu)
    if rules_wizard:
        outlook97.install_rules_wizard(emu)
    return emu, server


def _section(emu, uid):
    from windowsharness import registry

    for key, values in registry.table(emu).items():
        if isinstance(key, tuple) and key[-1].endswith(PROFILES + uid):
            return {int(name, 16): data for name, (kind, data) in values.items()}
    return {}


def test_configuring_the_service_resolves_the_mailbox_in_the_directory():
    """Configuring the service binds to the directory (NSPI) on EXCHANGE1, reads the address book hierarchy, resolves
    "kim" by ambiguous name resolution (PR_ANR), reads the entry's DN and home store, finds the home server's
    Minimal Entry ID from its DN and reads its network addresses, then unbinds. The profile then has the home server,
    the user's DN, the server's DN and addresses, and the mailbox store "Mailbox - kim"."""
    from windowsharness import registry

    emu, server = _exchange()
    assert [(name, op) for name, op, *_ in server.log] == [("NSPI", op) for op in (0, 12, 5, 3, 7, 9, 1)]
    section = _section(emu, EMSMDB_SECTION)
    assert section[0x001E6602] == b"EXCHANGE1\0"  # PR_PROFILE_HOME_SERVER
    assert section[0x001E6603] == b"/o=Example/ou=Site/cn=Recipients/cn=kim\0"  # PR_PROFILE_USER
    assert section[0x001E6612] == b"/o=Example/ou=Site/cn=Configuration/cn=Servers/cn=EXCHANGE1\0"
    assert b"ncacn_ip_tcp:EXCHANGE1\0" in section[0x101E6613]  # PR_PROFILE_HOME_SERVER_ADDRS
    sections = [_section(emu, key[-1][-32:]) for key in registry.table(emu)
                if isinstance(key, tuple) and PROFILES in key[-1]]
    assert any(s.get(0x001E3001) == b"Mailbox - kim\0" for s in sections)


def test_outlook_97_starts_at_the_mailbox_s_inbox():
    """EMSMDB32 tries a server on this machine first (ncalrpc), then TCP with the server's name, authenticated as
    "Exchange" (RPC_C_AUTHN_LEVEL_CONNECT, RPC_C_AUTHN_WINNT). It connects (EcDoConnect, client version 5.1457.3)
    and sends its operations (EcDoRpc) XORed with 0xA5. Outlook comes up at the mailbox's Inbox."""
    from windowsharness import outlook97, user32

    emu, server = _exchange()
    steps = outlook97.drive(emu, [])
    assert outlook97.start(emu).kind == "idle" and not steps and emu.messages == []
    assert user32.windows(emu)[user32.GetActiveWindow(emu)].text == b"Inbox - Microsoft Outlook"
    bindings = [e[1:] for e in emu.events if e[0] in ("RpcBinding", "RpcBindingSetAuthInfo")]
    assert ("ncalrpc", "EXCHANGE1", "") in bindings
    assert ("Exchange", 2, 10) in bindings
    connect = next(request for name, op, request, _ in server.log if (name, op) == ("EMSMDB", 0))
    assert connect.endswith(struct.pack("<HHHI", 5, 1457, 3, 0))
    rops = next(request for name, op, request, _ in server.log if (name, op) == ("EMSMDB", 2))
    assert bytes(b ^ 0xA5 for b in rops[32:35]) == b"\x38\x00\xfe"  # RopSize, then RopLogon


def test_a_rule_made_in_the_rules_wizard_is_uploaded_as_a_server_rule():
    """New, "Build as I go", no condition, "delete it", Finish and OK: Outlook 97 asks about a rule for every
    message, reads the Inbox's rules table (RopGetRulesTable) restricted to provider "MSFT:TDX Rules" and to
    "RuleOrganizer", and adds one rule (RopModifyRules). Its condition is "PR_MESSAGE_CLASS exists", its action a
    move to Deleted Items, with a ServerEid for the folder. The provider data is version 1 with the time of the save,
    the same OLE date as the rules file's footer Timestamp."""
    from windowsharness import exstore, outlook97

    emu, server = _exchange()
    N = ord("N")
    steps = outlook97.drive(emu, [ALT, ord("T"), ord("Z"), (ALT, N), (ALT, ord("T")), HOME, DOWN, (ALT, N),
                                  (ALT, N), DOWN, DOWN, SPACE, (ALT, N), (ALT, N), ENTER, ENTER])
    assert outlook97.start(emu).kind == "idle" and not steps
    assert emu.messages == ["This rule will be applied to every message you receive. Is this correct?"]
    store = server.stores["kim"]
    inbox, deleted = (store.special[exstore.SPECIAL.index(n)] for n in ("Inbox", "Deleted Items"))
    (rule,) = inbox.rules
    assert rule[exstore.PR_RULE_PROVIDER] == "RuleOrganizer" and rule[exstore.PR_RULE_NAME] == "delete it"
    assert (rule[exstore.PR_RULE_SEQUENCE], rule[exstore.PR_RULE_STATE], rule[exstore.PR_RULE_LEVEL]) == (0, 0x11, 0)
    assert rule[exstore.PR_RULE_CONDITION].decoded == {"rt": exstore.RES_EXIST, "tag": 0x001A001E}
    (action,) = rule[exstore.PR_RULE_ACTIONS].decoded
    assert (action["type"], action["flavor"], action["flags"], action["in_this_store"]) == (exstore.OP_MOVE, 0, 0, 1)
    assert action["folder_eid"] == b"\x01" + struct.pack("<QQI", deleted.fid, 0, 0)
    assert b"EMSMDB.DLL\0" in action["store_eid"] and action["store_eid"].endswith(
        b"EXCHANGE1\0/o=Example/ou=Site/cn=Recipients/cn=kim\0")
    data = rule[exstore.PR_RULE_PROVIDER_DATA]
    version, zero, stamp = struct.unpack_from("<IId", data)
    assert (len(data), version, zero, data[16:]) == (0x18, 1, 0, bytes(8))
    rwz = bytes(emu.files["C:\\WINDOWS\\OUTLOOK.RWZ"])
    assert data[8:16] in rwz and stamp > 35000  # 1996, the emulator's clock


KIM_DN = "/o=Example/ou=Site/cn=Recipients/cn=kim"
MAIL = {0x0037001E: "Hello", 0x1000001E: "Hi there", 0x0042001E: "Lee Park", 0x0C1A001E: "Lee Park",
        0x0C1E001E: "SMTP", 0x0C1F001E: "lee@example.com"}  # PR_SUBJECT, PR_BODY, sent representing, sender
RECIPIENTS = [{0x3001001E: "Kim Ellis", 0x3002001E: "EX", 0x3003001E: KIM_DN, 0x0C150003: 1},  # MAPI_TO
              {0x3001001E: "Pat Doe", 0x3002001E: "SMTP", 0x3003001E: "pat@example.com", 0x0C150003: 2}]  # MAPI_CC


def _note(emu):
    from windowsharness import user32

    return [user32.window_text(emu, w.hwnd) for w in list(user32.windows(emu).values()) if w.cls.name == "RICHEDIT20A"]


def _rop_buffers(server, start=0):
    """Each EcDoRpc after `start` in the server's log: the client's ROP buffer and the reply's, un-XORed."""
    from windowsharness import exstore

    for name, op, request, reply in server.log[start:]:
        if (name, op) == ("EMSMDB", 2):
            yield tuple(exstore.xor(blob[32:32 + struct.unpack_from("<I", blob, 28)[0]]) for blob in (request, reply))


def _notified(server):
    """What a step that changes a mailbox returns: wait until Outlook has fetched the server's notifications
    (after the server's push to its UDP socket)."""
    from windowsharness import outlook97

    return outlook97.until(lambda emu: server.notifications_fetched(), "Outlook fetching the server's notifications")


def test_a_fast_transfer_upload_takes_back_what_a_download_gives():
    """A message's messageContent stream (MS-OXCFXICS 2.2.4.2), as RopFastTransferSourceCopyTo gives it, fed in
    7-byte pieces to an upload context (RopFastTransferDestinationConfigure, CopyTo) on a new message in another
    store: it gets the same properties, a named one given the target store's ID for the name, the recipients and
    an attachment holding an embedded message."""
    from windowsharness import exstore

    source, target = exstore.MailboxStore("kim"), exstore.MailboxStore("lee")
    name = (b"\x29\x03\x02\x00\x00\x00\x00\x00\xc0\x00\x00\x00\x00\x00\x00\x46", 1, "Days")
    target.names[(b"\x01" * 16, 0, 1)] = 0x8001  # so the name's ID differs between the stores
    days = exstore.named_id(source.names, name)
    inbox = source.special[exstore.SPECIAL.index("Inbox")]
    message = source.add_message(inbox, {0x0037001F: "Hello", 0x0E070003: 1, days << 16 | 3: 4,
                                         0x10000102: b"\x00\x01", 0x0E1F000B: True},
                                 [{0x3001001F: "Lee Park", 0x0C150003: 1}])
    inner = exstore.Message(source.next_id(), inbox, {0x0037001F: "Inner"})
    attachment = exstore.new_attachment(message, 0, {0x37050003: 5})
    attachment.embedded = inner
    message.attachments.append(attachment)
    stream = exstore.FastTransferStream(source.names, 0x01)
    stream.message_content(message)
    data = b"".join(atom for atom, _ in stream.atoms)

    copy = target.add_message(target.special[exstore.SPECIAL.index("Inbox")], {})
    upload = exstore.FastTransferUpload(copy, 1, target.names, target.next_id, lambda: 0)
    for at in range(0, len(data), 7):
        upload.put(data[at:at + 7])
    assert not upload.pending and upload.stack == [copy]
    target_days = target.names[name]
    assert target_days != days
    assert {t: copy.props[t] for t in (0x0037001F, 0x0E070003, target_days << 16 | 3, 0x10000102, 0x0E1F000B)} == {
        0x0037001F: "Hello", 0x0E070003: 1, target_days << 16 | 3: 4, 0x10000102: b"\x00\x01", 0x0E1F000B: True}
    assert [(r[0x3001001F], r[0x0C150003]) for r in copy.recipients] == [("Lee Park", 1)]
    (taken,) = copy.attachments
    assert taken.props[0x37050003] == 5 and taken.embedded.props[0x0037001F] == "Inner"
    assert taken.embedded.container is taken


def test_a_saved_server_restores_with_its_mail_and_serves_a_new_emulator():
    """exchange.snapshot keeps the server's mailboxes, stores and logs, without the emulator it was installed in or
    its open sessions; exchange.restore gives it back, ready to install in a new emulator. The original keeps
    running: its emulator and sessions are still there."""
    from windowsharness import exchange, exstore, outlook97

    emu, server = _exchange(rules_wizard=False, others=[LEE])
    message = server.deliver("lee", MAIL, RECIPIENTS)
    sessions = dict(server.handles)
    data = exchange.snapshot(server)
    assert server.emu is emu and server.handles == sessions

    copy = exchange.restore(data)
    assert copy.handles == {} and "emu" not in copy.__dict__
    inbox = copy.store(copy.mailboxes[1]).special[exstore.SPECIAL.index("Inbox")]
    assert [m.props[exstore.PR_SUBJECT] for m in inbox.messages] == ["Hello"]
    assert inbox.messages[0].props == message.props and inbox.messages[0] is not message
    assert copy.directory.server_dn == server.directory.server_dn and len(copy.log) == len(server.log)
    other = outlook97.emulator(profile=None, real_mapi=True)
    assert exchange.install(other, copy) is copy and copy.emu is other


def test_a_message_in_the_inbox_opens_in_a_read_note():
    """A message in the Inbox, with a To recipient by X500 DN and a Cc recipient by SMTP address, opened (Home,
    Enter). EMSMDB32 builds the subject from RopOpenMessage's SubjectPrefix and NormalizedSubject, which it always
    reads as Unicode, and the recipients from its RecipientRows. Outlook asks for PR_RTF_COMPRESSED, not PR_BODY,
    and marks the message read (RopSetMessageReadFlag)."""
    from windowsharness import exstore, outlook97

    emu, server = _exchange()
    message = server.deliver("kim", MAIL, RECIPIENTS)
    seen = {}
    steps = outlook97.drive(emu, [HOME, ENTER, lambda emu: seen.update(note=_note(emu))])
    assert outlook97.start(emu).kind == "idle" and not steps and emu.messages == []
    assert seen["note"] == [b"Lee Park", seen["note"][1], b"Kim Ellis", b"Pat Doe", b"Hello", b"Hi there"]
    assert seen["note"][1].endswith(b"/96 12:00 AM")  # PR_CLIENT_SUBMIT_TIME, the emulator's clock
    assert message.props[exstore.PR_MESSAGE_FLAGS] & 0x01  # MSGFLAG_READ


def test_mail_delivered_while_outlook_runs_reaches_it_by_push_notification():
    """At start-up EMSMDB32 binds a UDP socket and registers it (EcRRegisterPushNotification) with an 8-byte
    context. Mail delivered while Outlook runs: the server sends the context to that socket, the client sends an
    empty ROP buffer, and the reply carries RopNotify: NewMail first. The message then opens from the Inbox."""
    from windowsharness import outlook97

    emu, server = _exchange()
    seen = {}

    def deliver(emu):
        seen["start"] = len(server.log)
        server.deliver("kim", MAIL)
        return _notified(server)

    steps = outlook97.drive(emu, [outlook97.started_up(), deliver, HOME, ENTER,
                                  lambda emu: seen.update(note=_note(emu))])
    assert outlook97.start(emu).kind == "idle" and not steps and emu.messages == []
    register = next(request for name, op, request, _ in server.log if (name, op) == ("EMSMDB", 4))
    assert struct.pack("<I", 8) in register  # cbContext
    request, reply = next((q, p) for q, p in _rop_buffers(server, seen["start"]) if p[2:3] == b"\x2a")
    assert request == b"\x02\x00"  # RopSize only
    assert reply[2] == 0x2A and struct.unpack_from("<H", reply, 8)[0] == 0x8002  # RopNotify, fnevNewMail
    assert seen["note"][4:] == [b"Hello", b"Hi there"]


def test_a_client_only_rule_runs_on_mail_delivered_while_outlook_runs():
    """New, "Build as I go", no condition, "delete it" and "clear the Message flag" (client-only), Finish and OK:
    the server rule's one action is OP_DEFER_ACTION, with provider data version 2. Mail delivered while Outlook
    runs matches it, and the server leaves a deferred action message. Outlook runs the rule on the new message
    itself: it opens it, sets PidLidReminderSet false, removes PR_FLAG_STATUS (RopDeletePropertiesNoReplicate),
    saves it and moves it to Deleted Items (RopMoveCopyMessages). Then it opens the deferred action message and its
    PR_CLIENT_ACTIONS, opens the original by PR_DAM_ORIGINAL_ENTRYID (its Inbox entry ID), and deletes the deferred
    action message without running the rule again."""
    from windowsharness import exstore, outlook97

    emu, server = _exchange()
    store = server.store(server.mailboxes[0])
    inbox, deleted, deferred = (store.special[exstore.SPECIAL.index(n)]
                                for n in ("Inbox", "Deleted Items", "Deferred Action"))
    seen = {}

    def deliver(emu):
        seen["start"] = len(server.log)
        seen["message"] = server.deliver("kim", MAIL)
        (seen["dam"],) = deferred.messages

    N = ord("N")
    steps = outlook97.drive(emu, [ALT, ord("T"), ord("Z"), (ALT, N), (ALT, ord("T")), HOME, DOWN, (ALT, N),
                                  (ALT, N), DOWN, DOWN, SPACE, DOWN, DOWN, DOWN, DOWN, DOWN, SPACE, (ALT, N),
                                  (ALT, N), ENTER, ENTER, deliver])
    assert outlook97.start(emu).kind == "idle" and not steps
    assert emu.messages[1] == ('This rule, "clear the Message Flag," is a client-only rule, and will process only '
                               'when Outlook is running. There may be rules on the server that will run before it.')
    (rule,) = inbox.rules
    assert [a["type"] for a in rule[exstore.PR_RULE_ACTIONS].decoded] == [exstore.OP_DEFER_ACTION]
    assert struct.unpack_from("<I", rule[exstore.PR_RULE_PROVIDER_DATA])[0] == 2
    assert inbox.messages == [] and deleted.messages == [seen["message"]] and deferred.messages == []
    common = struct.pack("<IHH", 0x00062008, 0, 0) + bytes.fromhex("c000000000000046")  # PSETID_Common
    reminder_set = server.store(server.mailboxes[0]).names[(common, 0, 0x8503)]  # PidLidReminderSet
    assert seen["message"].props[reminder_set << 16 | 0x000B] is False
    requests = [request for request, _ in _rop_buffers(server, seen["start"])]
    dam = struct.pack("<Q", seen["dam"].mid)
    message = struct.pack("<Q", seen["message"].mid)
    first = next(i for i, request in enumerate(requests) if message in request)
    opened, delete = [i for i, request in enumerate(requests) if dam in request]
    assert first < opened < delete
    assert requests[opened].find(dam) < requests[opened].find(struct.pack("<I", exstore.PR_CLIENT_ACTIONS))
    original = struct.pack("<Q", inbox.fid) + b"\x03" + message  # RopOpenMessage: FolderId, OpenModeFlags, MessageId
    assert requests[delete].find(original) < requests[delete].find(b"\x1e") and dam in requests[delete]


def test_mail_delivered_to_personal_folders_back_patches_the_deferred_action_message():
    """The client-only rule of the test above, in a profile whose default store is Personal Folders. The server
    leaves a deferred action message, and EMSMDB32's transport (in the spooler) downloads the new message to the
    Personal Folders Inbox (RopFastTransferSourceCopyTo). The message has PidTagHasDeferredActionMessages, so instead
    of RopDeleteMessages the transport sends RopUpdateDeferredActionMessages: ServerEntryId is the message's
    ServerId (Ours, Inbox FolderId, MessageId, instance 0), and ClientEntryId is a 0 byte and the new message's
    entry ID (24 bytes for Personal Folders). Outlook runs the rule on the new message in Personal Folders and moves
    it to Deleted Items there. The Rules Wizard handles the deferred action message only once the server has marked
    it back-patched, and deletes it."""
    from windowsharness import exstore, outlook97, realmapi as rm

    emu, server = _exchange(pst=True)
    store = server.store(server.mailboxes[0])
    inbox, deferred = (store.special[exstore.SPECIAL.index(n)] for n in ("Inbox", "Deferred Action"))
    seen = {}

    def deliver(emu):
        seen["start"] = len(server.log)
        seen["message"] = server.deliver("kim", MAIL)
        (seen["dam"],) = deferred.messages
        return outlook97.until(lambda emu: not deferred.messages, "the deferred action message handled")

    def look(emu):
        folders = rm.folders_by_name(emu, rm.default_store(emu, rm.shared_session(emu)))
        seen["pst"] = {name: [row.get(0x0037001E) for row in rm.contents(emu, folders[name])]
                       for name in ("Inbox", "Deleted Items")}

    N = ord("N")
    steps = outlook97.drive(emu, [ALT, ord("T"), ord("Z"), (ALT, N), (ALT, ord("T")), HOME, DOWN, (ALT, N),
                                  (ALT, N), DOWN, DOWN, SPACE, DOWN, DOWN, DOWN, DOWN, DOWN, SPACE, (ALT, N),
                                  (ALT, N), ENTER, ENTER, deliver, look])
    assert outlook97.start(emu).kind == "idle" and not steps
    assert seen["pst"] == {"Inbox": [], "Deleted Items": ["Hello"]}
    assert inbox.messages == [] and deferred.messages == []
    assert seen["dam"].props[exstore.PR_DAM_BACK_PATCHED] is True
    server_id = exstore.server_id(inbox.fid, seen["message"].mid)
    requests = [request for request, _ in _rop_buffers(server, seen["start"])]
    (update,) = [request for request in requests if struct.pack("<H", 21) + server_id in request]
    at = update.index(server_id)
    assert update[at - 5] == 0x57 and struct.unpack_from("<H", update, at + 21)[0] == 25 and update[at + 23] == 0
    assert seen["dam"].props[exstore.PR_DAM_ORIGINAL_SERVER_ID] == update[at + 23:at + 48]
    message = struct.pack("<Q", seen["message"].mid)
    assert not [request for request in requests if struct.pack("<H", 1) + message in request]  # RopDeleteMessages


def _forward_and_category(rules):
    """Mail delivered while Outlook isn't running, to a mailbox whose server rules are those Outlook 97 uploaded
    for Outlook97_Forward.rwz and Outlook97_AssignToCategory.rwz, then Outlook started with `rules` as its rules
    file. Returns the server, the message and the IDs of the ROPs Outlook sent after the delivery."""
    from windowsharness import outlook97

    uploaded = _uploaded_forward_and_category()[0]
    emu, server = _exchange(rules=rules)
    store = server.store(server.mailboxes[0])
    store.add_rules(store.special[SPECIAL_INBOX], uploaded)
    message = server.deliver("kim", MAIL)
    start = len(server.rops)
    steps = outlook97.drive(emu, [])
    assert outlook97.start(emu).kind == "idle" and not steps
    return server, message, [rop for _, rop in server.rops[start:]]


SPECIAL_INBOX = 4
_UPLOADED = []


def _uploaded_forward_and_category():
    """Outlook 97 with Outlook97_Forward.rwz's and Outlook97_AssignToCategory.rwz's rules in its rules file; the
    Rules Wizard opened, the first rule moved down and up again, and OK, which uploads both. Returns the server's
    rules and the rules file Outlook then wrote (made once)."""
    from windowsharness import exstore, outlook97
    from windowsharness.ruleswiz import profile_stream
    from test_ruleswiz import one_rule, rule_set

    if not _UPLOADED:
        emu, server = _exchange(rules=profile_stream(rule_set(one_rule("Forward"), one_rule("AssignToCategory"))))
        steps = outlook97.drive(emu, [ALT, ord("T"), ord("Z"), HOME, (ALT, ord("W")), (ALT, ord("U")), ENTER])
        assert outlook97.start(emu).kind == "idle" and not steps and emu.messages == []
        inbox = server.store(server.mailboxes[0]).special[exstore.SPECIAL.index("Inbox")]
        assert exstore.SPECIAL.index("Inbox") == SPECIAL_INBOX
        _UPLOADED.append(([dict(rule) for rule in inbox.rules], bytes(emu.files["C:\\WINDOWS\\OUTLOOK.RWZ"])))
    return _UPLOADED[0]


@pytest.mark.timeout(900)
def test_an_uploaded_forward_rule_isn_t_run_again_for_a_deferred_action_message():
    """Outlook97_Forward.rwz's rule and Outlook97_AssignToCategory.rwz's, uploaded: the forward as OP_FORWARD and
    the category rule as OP_DEFER_ACTION, and both rules' ServerRule set in the rules file. Mail delivered while
    Outlook isn't running is forwarded by the server, which also leaves a deferred action message. When Outlook
    starts it runs its rules on the message for it, but not the forward rule: the message's store is an Exchange
    mailbox (PR_MDB_PROVIDER) and the rule has been uploaded and needs nothing from the client. The category is set,
    the deferred action message deleted, and no message submitted (RopSubmitMessage): one forward went out."""
    from windowsharness import exstore

    rules, rwz = _uploaded_forward_and_category()
    assert [[a["type"] for a in rule[exstore.PR_RULE_ACTIONS].decoded] for rule in rules] == [
        [exstore.OP_FORWARD], [exstore.OP_DEFER_ACTION]]
    server, message, rops = _forward_and_category(rwz)
    assert ["category"] in message.props.values()
    store = server.store(server.mailboxes[0])
    assert store.special[exstore.SPECIAL.index("Deferred Action")].messages == []
    (forward,) = server.connectors["SMTP"]
    assert [r[exstore.PR_EMAIL_ADDRESS] for r in forward[2]] == ["email@gmail.com"]
    assert 0x32 not in rops


@pytest.mark.timeout(1500)
@pytest.mark.parametrize("uploaded_file", [True, False], ids=["rules file from the upload", "samples' rules file"])
def test_mail_arriving_while_outlook_97_runs_is_forwarded_again_unless_the_rule_is_marked_as_uploaded(uploaded_file):
    """As the two tests here, but the mail arrives while Outlook 97 runs. The server forwards it, sets nothing else,
    and leaves a deferred action message for the category rule. Outlook runs its rules on the message for it: the
    category is set and the deferred action message deleted. With the rules file the upload left (ServerRule 1)
    that is all, one forward; with the samples' own (ServerRule 0) Outlook forwards it too, from Kim Ellis."""
    from windowsharness import exstore, outlook97
    from windowsharness.ruleswiz import profile_stream
    from test_ruleswiz import one_rule, rule_set

    uploaded, rwz = _uploaded_forward_and_category()
    samples = profile_stream(rule_set(one_rule("Forward"), one_rule("AssignToCategory")))
    emu, server = _exchange(rules=rwz if uploaded_file else samples)
    store = server.store(server.mailboxes[0])
    store.add_rules(store.special[SPECIAL_INBOX], uploaded)
    daf = store.special[exstore.SPECIAL.index("Deferred Action")]
    seen = {}

    def deliver(emu):
        seen["message"] = server.deliver("kim", MAIL)
        seen["deferred"] = len(daf.messages)
        return outlook97.until(lambda emu: not daf.messages, "the deferred action message handled")

    steps = outlook97.drive(emu, [outlook97.started_up(), deliver])
    assert outlook97.start(emu).kind == "idle" and not steps
    assert seen["deferred"] == 1 and daf.messages == []
    assert ["category"] in seen["message"].props.values()
    forwards = server.connectors["SMTP"]
    assert [[r[exstore.PR_EMAIL_ADDRESS] for r in f[2]] for f in forwards] == [["email@gmail.com"]] * (
        1 if uploaded_file else 2)
    if not uploaded_file:  # Outlook's own forward, after the server's, submitted from Kim (MS-OXOMSG 3.3.5.1.3.2)
        assert forwards[-1][0][exstore.SENDER["NAME"]] == "Kim Ellis"


@pytest.mark.timeout(900)
def test_a_forward_rule_not_marked_as_uploaded_forwards_the_message_again():
    """As above, but Outlook's rules file is the samples' own, with ServerRule 0. Outlook then runs the forward
    rule too: it creates a message in the Outbox (RopCreateMessage), copies the original into it (RopCopyTo),
    writes its PR_RTF_COMPRESSED through a stream (RopOpenStream), sets the recipients (RopRemoveAllRecipients,
    RopModifyRecipients) and submits it (RopSubmitMessage), with PidTagSentMailSvrEID naming Sent Items. So the
    message is forwarded twice: by the server, and by Outlook, from Kim Ellis."""
    from windowsharness import exstore
    from windowsharness.ruleswiz import profile_stream
    from test_ruleswiz import one_rule, rule_set

    server, message, rops = _forward_and_category(profile_stream(rule_set(one_rule("Forward"),
                                                                          one_rule("AssignToCategory"))))
    sending = [rop for rop in rops if rop in (0x06, 0x39, 0x2B, 0x2D, 0x0D, 0x0E, 0x32)]
    assert [rop for i, rop in enumerate(sending) if sending.index(rop) == i] == [0x06, 0x39, 0x2B, 0x2D, 0x0D, 0x0E,
                                                                                0x32]
    assert sending.count(0x32) == 1
    first, second = server.connectors["SMTP"]
    assert [[r[exstore.PR_EMAIL_ADDRESS] for r in sent[2]] for sent in (first, second)] == [["email@gmail.com"]] * 2
    # The second is Outlook's, submitted from Kim (MS-OXOMSG 3.3.5.1.3.2). What sender the server's forward (flavor
    # 0) has, no document says.
    assert second[0][exstore.SENDER["NAME"]] == "Kim Ellis"
    store = server.store(server.mailboxes[0])
    (copy,) = store.special[exstore.SPECIAL.index("Sent Items")].messages
    assert copy.props[exstore.PR_SENTMAIL_SVREID] == exstore.server_id(store.special[exstore.SPECIAL.index(
        "Sent Items")].fid)



# ----- the Inbox Assistant's rules, and the Rules Wizard converting them -------------------------------------------
INBOX_ASSISTANT_KEYS = [ALT, ord("T")] + [DOWN] * 6 + [ENTER]  # Tools, the seventh item: "Inbox Assistant..."
_ASSISTANT = []


def _click_ok(title):
    """A step: click the OK button of the window titled `title` (the Inbox Assistant's OK has no key)."""
    from windowsharness import user32

    def step(emu):
        windows = user32.windows(emu)
        window = max(h for h, w in windows.items() if w.text == title)
        user32.click(emu, next(h for h, w in windows.items() if w.parent == window and w.text == b"OK"), 2, 2)
    return step


def _assistant_rules():
    """Outlook 97 without the Rules Wizard, so its Tools menu has Exchange's Inbox Assistant: Tools, Inbox
    Assistant, Add Rule, "Hello" in Subject, Delete, OK, and the Inbox Assistant's OK. Returns the Inbox's server
    rules and the IDs of the ROPs Outlook sent (made once)."""
    from windowsharness import exstore, outlook97, user32

    if not _ASSISTANT:
        emu, server = _exchange(rules_wizard=False)
        steps = outlook97.drive(emu, INBOX_ASSISTANT_KEYS + [
            (ALT, ord("A")), (ALT, ord("J")), lambda emu: user32.type_text(emu, "Hello"), (ALT, ord("D")), ENTER,
            _click_ok(b"Inbox Assistant")])
        assert outlook97.start(emu).kind == "idle" and not steps and emu.messages == []
        inbox = server.store(server.mailboxes[0]).special[exstore.SPECIAL.index("Inbox")]
        _ASSISTANT.append(([dict(rule) for rule in inbox.rules], [rop for _, rop in server.rops]))
    return _ASSISTANT[0]


@pytest.mark.timeout(900)
def test_the_inbox_assistant_saves_its_rule_through_the_exchange_client():
    """Setup registers Exchange's extension (EMSUIX32.DLL) for Outlook 97, which puts the Inbox Assistant on its
    Tools menu when the Rules Wizard isn't installed. A rule made there reaches the server with one
    RopModifyRules: provider "MSFT:TDX Rules", the subject test, and Delete as a move to Deleted Items with the
    action's flags 1. Ticking Delete also ticks "Do not process subsequent rules", so the state is ST_ENABLED |
    ST_EXIT_LEVEL. The rule has no PR_RULE_NAME and no PR_RULE_PROVIDER_DATA."""
    from windowsharness import exstore

    (rule,), rops = _assistant_rules()
    assert rops.count(0x41) == 1
    assert rule[exstore.PR_RULE_PROVIDER] == "MSFT:TDX Rules" and rule[exstore.PR_RULE_STATE] == 0x11
    condition = rule[exstore.PR_RULE_CONDITION].decoded
    assert condition["rt"] == 3 and condition["tag"] == 0x0037001E and condition["prop"][1] == "Hello"
    (action,) = rule[exstore.PR_RULE_ACTIONS].decoded
    assert action["type"] == exstore.OP_MOVE and action["flags"] == 1
    assert exstore.PR_RULE_NAME not in rule and exstore.PR_RULE_PROVIDER_DATA not in rule


def _convert(rules, missing_rule_name="", steps=None):
    """Outlook 97 with the Rules Wizard, an empty rules file with "Prompt to convert Inbox Assistant rules" set,
    and `rules` as the Inbox's server rules: Tools, Rules Wizard, then Yes to the prompt, and OK. The server gives
    `missing_rule_name` for a rule with no PR_RULE_NAME (None: an error). `steps` replace the keys after Escape,
    with "look" for a look at the active window. Returns the emulator, the server, what stopped Outlook, the windows
    seen, and the IDs of the ROPs sent."""
    from windowsharness import exstore, outlook97, user32
    from test_outlook97 import NO_RULES_PROMPT_ON

    emu, server = _exchange(rules=NO_RULES_PROMPT_ON)
    server.missing_rule_name = missing_rule_name
    store = server.store(server.mailboxes[0])
    store.add_rules(store.special[exstore.SPECIAL.index("Inbox")], rules)
    seen = []

    def look(emu):
        windows = user32.windows(emu)
        active = windows[user32.GetActiveWindow(emu)]
        seen.append((active.text, [windows[c].text for c in active.children]))

    steps = steps or [ALT, ord("T"), ord("Z"), "look", ENTER, "look", ENTER]
    outlook97.drive(emu, [look if step == "look" else step for step in steps])
    stopped = outlook97.start(emu)
    return emu, server, stopped, seen, [rop for _, rop in server.rops]


@pytest.mark.timeout(900)
def test_the_rules_wizard_converts_none_of_the_inbox_assistant_s_own_rules():
    """The Inbox Assistant's rule, as it saved it: the Rules Wizard asks to convert it, and on Yes reads the rule's
    PR_RULE_PROVIDER_DATA first. The server has none (MS-OXORULE keeps it only when the client sets it), and gives
    an error for it (MS-OXORULE 3.1.4.1 lets a server give a default value or an error), so the column is PT_ERROR
    and its value, MAPI_E_NOT_FOUND, is taken as the data's size: MAPIAllocateBuffer fails, and the conversion stops
    without a message. No rule is converted or turned off, and the rules file stays empty."""
    from windowsharness import exstore
    from test_outlook97 import CONVERT_PROMPT, NO_RULES_PROMPT_ON

    rules, _ = _assistant_rules()
    emu, server, stopped, seen, rops = _convert([dict(rule) for rule in rules])
    assert stopped.kind == "idle" and emu.messages == []
    assert seen[0] == (b"Rules Wizard", [CONVERT_PROMPT, b"&Yes", b"&No", b"&Do not prompt me again", b"OK"])
    assert seen[1][0] == b"Rules Wizard" and seen[1][1][0] == b"&Apply rules in the following order:"
    inbox = server.store(server.mailboxes[0]).special[exstore.SPECIAL.index("Inbox")]
    assert [rule[exstore.PR_RULE_STATE] for rule in inbox.rules] == [0x11] and 0x41 not in rops
    assert bytes(emu.files["C:\\WINDOWS\\OUTLOOK.RWZ"]) == NO_RULES_PROMPT_ON


@pytest.mark.timeout(900)
def test_a_server_that_gives_an_empty_value_for_the_missing_provider_data_lets_the_inbox_assistant_s_rule_convert():
    """The other answer MS-OXORULE 3.1.4.1 allows for the Inbox Assistant's missing PR_RULE_PROVIDER_DATA: a default
    value, here an empty binary (and "" for its missing PR_RULE_NAME). Yes to the prompt converts the rule: it is
    added as RuleOrganizer's "Inbox Assistant rule #1", and the Inbox Assistant's own rule is turned off (ST_ERROR
    0x10 left, ST_ENABLED cleared), with two RopModifyRules and no message."""
    from windowsharness import exstore
    from test_outlook97 import CONVERT_PROMPT

    rules, _ = _assistant_rules()
    emu, server, stopped, seen, rops = _convert([{**rule, exstore.PR_RULE_PROVIDER_DATA: b""} for rule in rules])
    assert stopped.kind == "idle" and emu.messages == []
    assert seen[0] == (b"Rules Wizard", [CONVERT_PROMPT, b"&Yes", b"&No", b"&Do not prompt me again", b"OK"])
    assert not [e for e in emu.events if e[0] == "AccessViolation"]
    inbox = server.store(server.mailboxes[0]).special[exstore.SPECIAL.index("Inbox")]
    assert sorted((r[exstore.PR_RULE_PROVIDER], r.get(exstore.PR_RULE_NAME), r[exstore.PR_RULE_STATE])
                  for r in inbox.rules) == [("MSFT:TDX Rules", "", 0x10), ("RuleOrganizer", "Inbox Assistant rule #1", 1)]
    assert rops.count(0x41) == 2


@pytest.mark.timeout(900)
def test_the_rules_wizard_asks_again_to_convert_the_inbox_assistant_s_rule():
    """The conversion of the Inbox Assistant's own rule stops with nothing saved and the rule still on, so when the
    Rules Wizard is opened again (after Cancel) it asks again, and stops again."""
    from windowsharness import exstore
    from test_outlook97 import CONVERT_PROMPT, NO_RULES_PROMPT_ON

    rules, _ = _assistant_rules()
    tools = [ALT, ord("T"), ord("Z"), "look", ENTER, "look", ESC]
    emu, server, stopped, seen, rops = _convert([dict(rule) for rule in rules], steps=tools * 2)
    prompt = (b"Rules Wizard", [CONVERT_PROMPT, b"&Yes", b"&No", b"&Do not prompt me again", b"OK"])
    window = b"&Apply rules in the following order:"
    assert stopped.kind == "idle" and emu.messages == []
    assert [s if s == prompt else s[1][0] for s in seen] == [prompt, window, prompt, window]
    inbox = server.store(server.mailboxes[0]).special[exstore.SPECIAL.index("Inbox")]
    assert [rule[exstore.PR_RULE_STATE] for rule in inbox.rules] == [0x11] and 0x41 not in rops
    assert bytes(emu.files["C:\\WINDOWS\\OUTLOOK.RWZ"]) == NO_RULES_PROMPT_ON


@pytest.mark.timeout(900)
def test_converting_an_inbox_assistant_rule_with_no_name_ends_outlook_if_the_server_gives_an_error():
    """The same rule given provider data: the Rules Wizard reads it, then reads the rule's other properties and
    takes PR_RULE_NAME as a string. The Inbox Assistant never writes one. On a server that gives an error for it,
    the column is PT_ERROR and Outlook reads its value, MAPI_E_NOT_FOUND, as a pointer: an access violation in
    RULESWIZ.DLL ends Outlook."""
    from windowsharness import exstore

    rules, _ = _assistant_rules()
    emu, server, stopped, seen, rops = _convert([{**rule, exstore.PR_RULE_PROVIDER_DATA: bytes(8)} for rule in rules],
                                                missing_rule_name=None)
    assert stopped.kind == "exit" and emu.exit_code == 0xC0000005
    fault = emu.module_named("RULESWIZ.DLL").base + 0x360A4  # 0x100360A4 at the DLL's own base
    assert [e for e in emu.events if e[0] == "AccessViolation"] == [("AccessViolation", fault, 0x8004010F, 0)]
    assert 0x41 not in rops


@pytest.mark.timeout(900)
def test_converting_an_inbox_assistant_rule_with_provider_data_and_an_empty_name():
    """The same rule on a server that gives "" for the missing PR_RULE_NAME (MS-OXORULE 3.1.4.1 lets a server give a
    default value or an error): the Rules Wizard
    converts it, under a name of its own, "Inbox Assistant rule #1", uploads it as a RuleOrganizer rule, and turns
    the Inbox Assistant's rule off (ST_ENABLED cleared)."""
    from windowsharness import exstore

    rules, _ = _assistant_rules()
    emu, server, stopped, seen, rops = _convert([{**rule, exstore.PR_RULE_PROVIDER_DATA: bytes(8)} for rule in rules])
    assert stopped.kind == "idle" and emu.messages == []
    assert not [e for e in emu.events if e[0] == "AccessViolation"]
    inbox = server.store(server.mailboxes[0]).special[exstore.SPECIAL.index("Inbox")]
    assert sorted((r[exstore.PR_RULE_PROVIDER], r.get(exstore.PR_RULE_NAME), r[exstore.PR_RULE_STATE])
                  for r in inbox.rules) == [("MSFT:TDX Rules", "", 0x10),
                                            ("RuleOrganizer", "Inbox Assistant rule #1", 1)]


# ----- rules for sent mail -------------------------------------------------------------------------------------------
TAB, CTRL = 0x09, 0x11


@pytest.mark.timeout(900)
@pytest.mark.parametrize("name", ["FlagForAction", "Cc", "NotifyRead", "NotifyDelivered", "DeferDelivery"])
def test_a_send_rule_acts_on_a_message_sent_through_exchange(name):
    """The samples that are rules for sent mail (0x0190's flags 4), with a message to lee@example.org written in
    Outlook's form and sent (Alt+S): the rule runs before Outlook submits the message (RopSubmitMessage), so what it
    sets goes to the server with it, and to the copy in Sent Items (PidTagSentMailSvrEID).
    * "flag message" ("Forward", 20 days): PR_FLAG_STATUS 2, the flag text, and PR_REPLY_TIME 20 days on;
    * "Cc": 'Display' <display@gmail.com> as a Cc recipient (MAPI_CC), and PR_DISPLAY_CC;
    * the read and delivery receipts: PR_READ_RECEIPT_REQUESTED, PR_ORIGINATOR_DELIVERY_REPORT_REQUESTED;
    * "defer delivery" (1 minute): PR_DEFERRED_DELIVERY_TIME a minute after the rule ran, and none of
      PidTagDeferredSendTime, PidTagDeferredSendNumber and PidTagDeferredSendUnits, by which MS-OXOMSG's server
      defers a message, so the server sends it at once."""
    from windowsharness import exstore, outlook97, user32
    from windowsharness.ruleswiz import profile_stream
    from test_ruleswiz import one_rule, rule_set

    emu, server = _exchange(rules=profile_stream(rule_set(one_rule(name))))
    start = len(server.rops)

    def typed(text):
        return lambda emu: user32.type_text(emu, text)

    steps = outlook97.drive(emu, [(CTRL, ord("N")), typed("lee@example.org"), TAB, TAB, typed("Hello"), TAB,
                                  typed("Hi there"), (ALT, ord("S"))])
    assert outlook97.start(emu).kind == "idle" and not steps and emu.messages == []
    assert [rop for _, rop in server.rops[start:]].count(0x32) == 1
    ((sent, _, recipients),) = server.connectors["SMTP"]
    store = server.store(server.mailboxes[0])
    (copy,) = store.special[exstore.SPECIAL.index("Sent Items")].messages
    for props in (sent, copy.props):
        assert props[exstore.SENDER["NAME"]] == "Kim Ellis"
        if name == "FlagForAction":
            assert props[0x10900003] == 2 and "Forward" in props.values()  # PR_FLAG_STATUS, the flag text
            # PR_REPLY_TIME: 20 days from the second the rule ran, a moment before the message was submitted
            assert 0 <= props[exstore.PR_CLIENT_SUBMIT_TIME] - (props[0x00300040] - 20 * 86400 * 10**7) < 5 * 10**7
        elif name == "Cc":
            assert props[0x0E03001E] == "'Display'"  # PR_DISPLAY_CC
        elif name in ("NotifyRead", "NotifyDelivered"):
            # PR_READ_RECEIPT_REQUESTED, PR_ORIGINATOR_DELIVERY_REPORT_REQUESTED
            assert (props[0x0029000B], props[0x0023000B]) == ((True, False) if name == "NotifyRead" else (False, True))
        else:
            # PR_DEFERRED_DELIVERY_TIME: a minute from the second the rule ran
            assert 0 <= props[exstore.PR_CLIENT_SUBMIT_TIME] - (props[0x000F0040] - 60 * 10**7) < 5 * 10**7
            assert not {0x3FEF0040, 0x3FEB0003, 0x3FEC0003} & set(props)
    addresses = [(r[exstore.PR_EMAIL_ADDRESS], r[exstore.PR_RECIPIENT_TYPE]) for r in recipients]
    assert addresses == ([("lee@example.org", 1), ("display@gmail.com", 2)] if name == "Cc" else
                         [("lee@example.org", 1)])


# ----- the client/server conflict, and reading the server's rules back ---------------------------------------------
CONFLICT = (b"Rules created in this profile conflict with rules on the Microsoft Exchange Server. Only one set of rules "
            b"can be saved.  Which rules do you want to save?")


def _conflict(rwz, server_rules, keys, keep_rows=False):
    """Outlook 97 with `rwz` as its rules file and `server_rules` added to the Inbox's server rules (new rule
    IDs), the Rules Wizard opened, then `keys`; with `keep_rows`, a rules table keeps its rows while it is open. Returns the server's rules, the rules file, Outlook's messages and,
    for each step that is the string "look", the text of the active window's controls."""
    from windowsharness import exstore, outlook97, user32

    emu, server = _exchange(rules=rwz)
    server.rules_tables_keep_rows = keep_rows
    store = server.store(server.mailboxes[0])
    inbox = store.special[exstore.SPECIAL.index("Inbox")]
    store.add_rules(inbox, server_rules)
    seen = []

    def look(emu):
        windows = user32.windows(emu)
        seen.append([windows[c].text for c in windows[user32.GetActiveWindow(emu)].children])
    steps = outlook97.drive(emu, [ALT, ord("T"), ord("Z")] + [look if k == "look" else k for k in keys])
    assert outlook97.start(emu).kind == "idle" and not steps
    return inbox.rules, bytes(emu.files["C:\\WINDOWS\\OUTLOOK.RWZ"]), emu.messages, seen


def _names(rwz):
    """The rules' "name\ttemplate" strings in a rules file, in order."""
    import re

    return [m.group(2) for m in re.finditer(rb"([\x01-\x40])((?:Display|category)\t[^\x00\x01]*)\x01", rwz)
            if ord(m.group(1)) == len(m.group(2))]


def _samples():
    from windowsharness.ruleswiz import profile_stream
    from test_ruleswiz import one_rule, rule_set

    return profile_stream(rule_set(one_rule("Forward"), one_rule("AssignToCategory")))


@pytest.mark.timeout(900)
def test_picking_server_reads_the_server_s_rules_back_through_the_exchange_client():
    """The server has the two rules Outlook uploaded (Outlook97_Forward.rwz's and Outlook97_AssignToCategory.rwz's);
    the rules file has the same two rules, never uploaded (ServerRule 0). When the Rules Wizard opens, Outlook asks
    which set to keep (dialog 234). Server keeps the local rules, which weren't uploaded, and reads the server's back:
    the forward rule, whose provider data doesn't hold the rule, is rebuilt with no template name; the category
    rule comes back whole from its provider data. The list now has four rules, and the window's OK uploads them
    all. Removing the old server rules, Outlook seeks row 0, then row 1, of the table it opened before; the model's
    table drops each removed row at once (MS-OXCTABL 3.1.1: tables are dynamic), so the second old rule is now row
    0 and stays. The Rules Wizard opened again doesn't ask."""
    from windowsharness import exstore

    uploaded, _ = _uploaded_forward_and_category()
    rules, rwz, messages, seen = _conflict(_samples(), uploaded, ["look", (ALT, ord("S")), ENTER, ALT, ord("T"),
                                                                 ord("Z"), "look"])
    assert messages == []
    assert _names(rwz) == [b"Display\tBuild as I go", b"category\tBuild as I go", b"Display\t",
                           b"category\tBuild as I go"]
    assert [rule[exstore.PR_RULE_NAME] for rule in rules] == ["category", "Display", "category", "Display",
                                                              "category"]
    assert rules[0][exstore.PR_RULE_PROVIDER_DATA] == uploaded[1][exstore.PR_RULE_PROVIDER_DATA]  # the old one
    assert CONFLICT in seen[0] and CONFLICT not in seen[1]


@pytest.mark.timeout(900)
def test_picking_client_uploads_the_local_rules_but_asks_again_until_the_file_is_saved():
    """As above, but Client: the local rules haven't been uploaded, so Outlook first asks "There are no rules in
    your current selection. Do you wish to proceed?" (Yes). It uploads the two local rules at once, again leaving
    every other old rule. OK with nothing changed doesn't write the rules file, so its rules still have ServerRule
    0, and the Rules Wizard opened again asks again."""
    from windowsharness import exstore

    uploaded, _ = _uploaded_forward_and_category()
    rules, rwz, messages, seen = _conflict(_samples(), uploaded, ["look", (ALT, ord("C")), ENTER, ALT, ord("T"),
                                                                 ord("Z"), "look"])
    # The Office Assistant's balloon doesn't draw the message's closing line break
    assert messages == ["There are no rules in your current selection. Do you wish to proceed?"]
    assert rwz == _samples()
    assert [rule[exstore.PR_RULE_NAME] for rule in rules] == ["category", "Display", "category"]
    assert CONFLICT in seen[0] and CONFLICT in seen[1]


@pytest.mark.timeout(900)
def test_rules_uploaded_with_the_file_s_timestamp_don_t_conflict():
    """The server and the rules file as Outlook left them after uploading: Outlook doesn't ask. Saving again (the
    first rule moved down and up, OK) removes the first old rule and leaves the second, as above."""
    from windowsharness import exstore

    uploaded, rwz = _uploaded_forward_and_category()
    rules, _, messages, seen = _conflict(rwz, uploaded, ["look", HOME, (ALT, ord("W")), (ALT, ord("U")), ENTER])
    assert messages == [] and CONFLICT not in seen[0]
    assert [rule[exstore.PR_RULE_NAME] for rule in rules] == ["category", "Display", "category"]


@pytest.mark.timeout(1800)
def test_against_a_table_that_keeps_its_rows_outlook_97_removes_every_old_rule():
    """The two uploads above on a server whose rules table keeps the rows it had when it was opened (ExchangeServer.
    rules_tables_keep_rows): seeking row 0, then row 1, Outlook removes both old rules, and the server ends with Outlook's
    rules alone: the four in the list after Server, and the two of the file saved again."""
    from windowsharness import exstore

    uploaded, saved = _uploaded_forward_and_category()
    rules, rwz, messages, _ = _conflict(_samples(), uploaded, ["look", (ALT, ord("S")), ENTER], keep_rows=True)
    assert messages == []
    assert [rule[exstore.PR_RULE_NAME] for rule in rules] == ["Display", "category", "Display", "category"]
    rules, _, messages, seen = _conflict(saved, uploaded, ["look", HOME, (ALT, ord("W")), (ALT, ord("U")), ENTER],
                                         keep_rows=True)
    assert messages == [] and CONFLICT not in seen[0]
    assert [rule[exstore.PR_RULE_NAME] for rule in rules] == ["Display", "category"]


CTRL, TAB, END, RIGHT, UP = 0x11, 0x09, 0x23, 0x27, 0x26
# Go to Folder (Ctrl+Y): to the tree, the last top item (Public Folders), open it, All Public Folders, open it,
# Projects; then File, Folder, Properties for "Projects" (the menu's last item).
PROJECTS_PROPERTIES = [(CTRL, ord("Y")), TAB, TAB, END, RIGHT, DOWN, DOWN, RIGHT, DOWN, ENTER,
                       ALT, ord("F"), ord("F"), UP, ENTER]
FOLDER_ASSISTANT = 3999  # the Administration page's Folder Assistant... button


def _public(rights, keys, rules_wizard=False, messages=(), folder=None, others=()):
    """Outlook 97 with a public folder, Projects, in All Public Folders, whose PidTagMemberRights for Kim are
    `rights` (MS-OXCPERM), with its directory object. Drives `keys` and returns the folder, the server and what
    the steps saw."""
    from windowsharness import exstore, outlook97

    emu, server = _exchange(rules_wizard=rules_wizard, others=others)
    public = server.public_store()
    projects = public.folder("Projects", public.special[1])
    projects.permissions = {"kim": rights, "": exstore.RIGHTS_FOLDER_VISIBLE | exstore.RIGHTS_READ_ANY}
    server.directory.add_public_folder(projects, "Projects")
    if folder is not None:
        folder.append(projects)
    seen = {"server": server}
    steps = outlook97.drive(emu, [step(seen) if getattr(step, "wants_seen", False) else step for step in keys])
    assert outlook97.start(emu).kind == "idle" and not steps and emu.messages == list(messages)
    return projects, server, seen


def _second_page(emu):
    """A step: the Properties sheet's second page (Administration for an owner), as PSM_SETCURSEL picks it."""
    from windowsharness import propsheet, user32

    user32.send(emu, propsheet.sheets(emu)[-1].hwnd, 0x465, 1, 0)


def _buttons(name):
    """A step that records the active window's buttons as {text: enabled} in seen[name]."""
    def make(seen):
        from windowsharness import user32

        def step(emu):
            windows = user32.windows(emu)
            active = windows[user32.GetActiveWindow(emu)]
            seen[name] = {windows[c].text: bool(user32.IsWindowEnabled(emu, c)) for c in active.children
                          if windows[c].cls.name.upper() == "BUTTON"}
        return step
    make.wants_seen = True
    return make


def _page_button(ident):
    """A step that clicks the current property sheet page's control `ident`."""
    from windowsharness import propsheet, user32

    def step(emu):
        windows, page = user32.windows(emu), propsheet.sheets(emu)[-1].page_window()
        user32.click(emu, next(c for c in windows[page].children if windows[c].menu == ident), 2, 2)
    return step


def _page_enabled(name, ident):
    def make(seen):
        from windowsharness import propsheet, user32

        def step(emu):
            windows, page = user32.windows(emu), propsheet.sheets(emu)[-1].page_window()
            seen[name] = bool(user32.IsWindowEnabled(emu, next(c for c in windows[page].children
                                                                 if windows[c].menu == ident)))
        return step
    make.wants_seen = True
    return make


@pytest.mark.timeout(900)
def test_the_folder_assistant_saves_a_public_folder_s_rule_through_the_exchange_client():
    """A public folder's owner opens its Properties, the Administration tab and Folder Assistant..., and adds a
    rule: "Hello" in Subject, Delete. The page loads the folder's PidTagAddressBookEntryId (its directory object)
    and PR_RIGHTS; with ecRightsOwner it turns Folder Assistant... on. Its Edit Rule dialog offers Return to
    Sender, Delete, Reply with and Forward. Ticking Delete ticks "Do not process subsequent rules" and greys it
    and Return to Sender out. The rule reaches the folder's rules table with provider "MSFT:TDX Rules", state
    ST_ENABLED | ST_EXIT_LEVEL, and OP_DELETE, not the Inbox Assistant's move to Deleted Items."""
    from windowsharness import exstore, user32

    projects, server, seen = _public(exstore.RIGHTS_OWNER, PROJECTS_PROPERTIES + [
        _second_page, _page_enabled("button", FOLDER_ASSISTANT), _page_button(FOLDER_ASSISTANT),
        (ALT, ord("A")), _buttons("new"), (ALT, ord("J")), lambda emu: user32.type_text(emu, "Hello"),
        (ALT, ord("D")), _buttons("delete"), ENTER, _click_ok(b"Folder Assistant")])
    assert seen["button"]
    actions = [b"R&eturn to Sender", b"&Delete", b"Re&ply with", b"For&ward"]
    assert [text for text in seen["new"] if text in actions + [b"&Move to...", b"Alert &with..."]] == actions
    assert not seen["delete"][b"Do not process &subsequent rules"] and not seen["delete"][b"R&eturn to Sender"]
    (rule,) = projects.rules
    assert rule[exstore.PR_RULE_PROVIDER] == "MSFT:TDX Rules" and rule[exstore.PR_RULE_STATE] == 0x11
    condition = rule[exstore.PR_RULE_CONDITION].decoded
    assert condition["rt"] == 3 and condition["tag"] == 0x0037001E and condition["prop"][1] == "Hello"
    assert [action["type"] for action in rule[exstore.PR_RULE_ACTIONS].decoded] == [exstore.OP_DELETE]
    assert exstore.PR_RULE_NAME not in rule and exstore.PR_RULE_PROVIDER_DATA not in rule


def _page_titles(seen):
    from windowsharness import dialogs, propsheet
    from windowsharness.winapi import find_resource

    def step(emu):
        sheet, titles = propsheet.sheets(emu)[-1], []
        for page in sheet.pages:
            _, flags, instance, template = struct.unpack("<4I", emu.read(page, 16))
            found = find_resource(emu, 5, template, instance)
            titles.append(dialogs.parse(emu.read(found[0], found[1])).title)
        seen["pages"] = titles
    return step


_page_titles.wants_seen = True


@pytest.mark.timeout(900)
def test_a_public_folder_s_properties_have_no_administration_tab_for_a_user_who_isn_t_an_owner():
    """With only ecRightsReadAny and ecRightsFolderVisible in PR_RIGHTS, the Exchange extension's pages are
    Summary and Internet News: no Administration tab, so no Folder Assistant. Summary reads the permissions
    table (RopGetPermissionsTable) and names the user's role, Reviewer. An owner gets Administration, Form,
    Permissions and Internet News."""
    from windowsharness import exstore

    rights = exstore.RIGHTS_FOLDER_VISIBLE | exstore.RIGHTS_READ_ANY
    _, server, seen = _public(rights, PROJECTS_PROPERTIES + [_page_titles, _second_page, _texts("summary")])
    assert seen["pages"] == ["", "Summary", "Internet News"]
    assert b"Reviewer" in seen["summary"] and 0x3E in [rop for _, rop in server.rops]
    _, _, seen = _public(exstore.RIGHTS_OWNER, PROJECTS_PROPERTIES + [_page_titles])
    assert seen["pages"] == ["", "Administration", "Form", "Permissions", "Internet News"]


def _texts(name):
    """A step that records the current property sheet page's controls' texts in seen[name]."""
    def make(seen):
        from windowsharness import propsheet, user32

        def step(emu):
            windows, page = user32.windows(emu), propsheet.sheets(emu)[-1].page_window()
            seen[name] = [windows[c].text for c in windows[page].children]
        return step
    make.wants_seen = True
    return make


@pytest.mark.timeout(900)
def test_a_rules_wizard_move_to_a_public_folder_is_uploaded_with_the_public_store_s_entry_id():
    """A Rules Wizard rule, on all messages, "move it to" Projects: the server rule's OP_MOVE has
    FolderInThisStore 0, the public store's entry ID (EMSMDB.DLL's wrapped store entry ID) and the folder's
    long-term entry ID (eitLTPublicFolder, 3). Saving it sends RopIdFromLongTermId."""
    from windowsharness import exstore

    keys = [ALT, ord("T"), ord("Z"), (ALT, ord("N")), (ALT, ord("T")), HOME, DOWN, (ALT, ord("N")),
            (ALT, ord("N")), HOME, SPACE, TAB, ENTER, END, RIGHT, DOWN, DOWN, RIGHT, DOWN, ENTER,
            (ALT, ord("N")), (ALT, ord("N")), ENTER, ENTER]
    projects, server, _ = _public(exstore.RIGHTS_OWNER, keys, rules_wizard=True,
                                  messages=["This rule will be applied to every message you receive. Is this correct?"])
    inbox = server.store(server.mailboxes[0]).special[exstore.SPECIAL.index("Inbox")]
    (rule,) = inbox.rules
    (action,) = rule[exstore.PR_RULE_ACTIONS].decoded
    assert action["type"] == exstore.OP_MOVE and action["in_this_store"] == 0
    assert b"EMSMDB.DLL\0" in action["store_eid"]
    folder = action["folder_eid"]
    assert struct.unpack_from("<H", folder, 20)[0] == 3
    assert folder[22:38] == server.public_store().repl_guid
    assert 0x44 in [rop for _, rop in server.rops]


MODERATED_FOLDER = 4000  # the Administration page's Moderated Folder... button


def _pick(title, name="Kim"):
    """Steps that pick `name` in the address book dialog titled `title`: type the name, Add, OK."""
    from windowsharness import user32

    return [lambda emu: user32.type_text(emu, name), (ALT, ord("A")), _click_ok(title)]


def _counts(name):
    def make(seen):
        def step(emu):
            seen[name] = seen["folder"]()
        return step
    make.wants_seen = True
    return make


@pytest.mark.timeout(900)
def test_a_moderated_public_folder_gets_two_rules_and_a_reply_template():
    """Moderated Folder..., on the Administration tab of a public folder Kim owns: "Set folder up as a moderated
    folder", Kim (from the address book, To...) to forward new items to, "Reply to new items with" (Standard
    Response), and Kim as a moderator. OK writes two rules with provider MSFT:MR and an associated reply
    template message (IPM.Note.Rules.ReplyTemplate.Microsoft):

    * sequence 1: unless PR_ACTIVE_USER_ENTRYID (0x66520102) is a moderator's entry ID, OP_FORWARD to Kim with flavor PR | NC (3), OP_REPLY
      with flavor ST (2, the server's own text) naming the template, and OP_DELETE;
    * sequence 2: if PR_ACTIVE_USER_ENTRYID is a moderator's entry ID, OP_TAG PR_INTERNET_APPROVED with the forward address's
      SMTP address (here Kim's, who is the moderator too).

    Turning the option off again removes both rules and the template."""
    from windowsharness import exstore

    keys = PROJECTS_PROPERTIES + [
        _second_page, _page_button(MODERATED_FOLDER), (ALT, ord("S")), (ALT, ord("O")),
        *_pick(b"Forward new items to"), (ALT, ord("N")), (ALT, ord("D")), *_pick(b"Select additional moderators"),
        _click_ok(b"Moderated Folder"), _counts("on"),
        _page_button(MODERATED_FOLDER), (ALT, ord("S")), _click_ok(b"Moderated Folder"), _counts("off")]
    folder = []

    def snapshot():
        (projects,) = folder
        return ([{k: (v.decoded if hasattr(v, "decoded") else v) for k, v in rule.items()} for rule in projects.rules],
                [dict(m.props) for m in projects.messages], [m.mid for m in projects.messages])

    def remember(seen):
        seen["folder"] = snapshot
        return lambda emu: None
    remember.wants_seen = True
    projects, server, seen = _public(exstore.RIGHTS_OWNER, [remember] + keys, folder=folder)
    rules, messages, mids = seen["on"]
    rules = sorted(rules, key=lambda rule: rule[exstore.PR_RULE_SEQUENCE])
    assert [(r[exstore.PR_RULE_SEQUENCE], r[exstore.PR_RULE_PROVIDER], r[exstore.PR_RULE_STATE]) for r in rules] == [
        (1, "MSFT:MR", 1), (2, "MSFT:MR", 1)]  # ST_ENABLED
    kim = server.directory.entries[0].props[0x0FFF0102]
    # RES_OR of RES_PROPERTY RELOP_EQ on PR_ACTIVE_USER_ENTRYID (0x66520102, an Exchange store property MS-OXPROPS doesn't list), with a
    # PR_ENTRYID value, one for each moderator
    sender_is_kim = {"rt": 1, "list": [{"rt": 4, "op": 4, "tag": 0x66520102, "prop": (0x0FFF0102, kim)}]}
    assert rules[0][exstore.PR_RULE_CONDITION] == {"rt": 2, "res": sender_is_kim}  # RES_NOT
    forward, reply, delete = rules[0][exstore.PR_RULE_ACTIONS]
    assert (forward["type"], forward["flavor"]) == (exstore.OP_FORWARD, 3) and kim in forward["data"]
    assert (reply["type"], reply["flavor"]) == (exstore.OP_REPLY, 2) and delete["type"] == exstore.OP_DELETE
    (template,) = messages
    assert template[0x001A001E] == "IPM.Note.Rules.ReplyTemplate.Microsoft" and template[0x67AA000B]
    assert reply["data"][8:16] == struct.pack("<Q", mids[0])
    assert rules[1][exstore.PR_RULE_CONDITION] == sender_is_kim
    (tag,) = rules[1][exstore.PR_RULE_ACTIONS]
    assert tag["type"] == exstore.OP_TAG and tag["data"] == struct.pack("<I", 0x1030001E) + b"kim@example.com\0"
    assert seen["off"] == ([], [], [])


@pytest.mark.timeout(900)
def test_check_names_in_the_moderated_folder_dialog_resolves_the_forward_recipient():
    """"Kim" typed into the Moderated Folder dialog's "Forward new items to" box and Check Names (Alt+K): EMSABP32
    sends NspiResolveNames (opnum 19) and, for the MID_RESOLVED it gets back, puts Kim's row into the box as an
    embedded object. OK then saves the same OP_FORWARD to Kim as picking Kim from the address book does."""
    from windowsharness import exstore, user32

    def forward_box(emu):
        ws = user32.windows(emu)
        dialog = ws[user32.GetActiveWindow(emu)]
        box = next(c for c in dialog.children if ws[c].cls.name.upper() == "RICHEDIT")
        user32.click(emu, box, 2, 2)

    keys = PROJECTS_PROPERTIES + [
        _second_page, _page_button(MODERATED_FOLDER), (ALT, ord("S")), forward_box,
        lambda emu: user32.type_text(emu, "Kim"), (ALT, ord("K")), (ALT, ord("N")), (ALT, ord("D")),
        *_pick(b"Select additional moderators"), _click_ok(b"Moderated Folder")]
    projects, server, _ = _public(exstore.RIGHTS_OWNER, keys)
    assert 19 in [op for name, op, *_ in server.log if name == "NSPI"]
    kim = server.directory.entries[0].props[0x0FFF0102]
    rules = sorted(projects.rules, key=lambda rule: rule[exstore.PR_RULE_SEQUENCE])
    assert [rule[exstore.PR_RULE_PROVIDER] for rule in rules] == ["MSFT:MR", "MSFT:MR"]
    forward = rules[0][exstore.PR_RULE_ACTIONS].decoded[0]
    assert (forward["type"], forward["flavor"]) == (exstore.OP_FORWARD, 3) and kim in forward["data"]


@pytest.mark.timeout(900)
def test_a_moderated_folder_s_custom_response_is_a_template_written_in_an_outlook_97_message_window():
    """Custom Response, Template...: the extension makes the reply template in the folder
    (IPM.Note.Rules.ReplyTemplate.Microsoft), marks it read (RopSetMessageReadFlag with the public logon's
    ClientData) and opens it in Outlook 97's "Untitled - Message" window. Closing it and saving keeps the subject
    and body. The rule is the Standard Response one except that OP_REPLY has flavor 0, so the server sends the
    template's own text; its data still names the template by folder and message ID."""
    from windowsharness import exstore, user32

    titles = []

    def title(emu):
        titles.append(user32.windows(emu)[user32.GetActiveWindow(emu)].text)

    keys = [lambda emu: setattr(emu, "message_answers", {"save changes": 6})] + PROJECTS_PROPERTIES + [
        _second_page, _page_button(MODERATED_FOLDER), (ALT, ord("S")), (ALT, ord("O")),
        *_pick(b"Forward new items to"), (ALT, ord("N")), (ALT, ord("C")), (ALT, ord("T")), title,
        (ALT, ord("J")), lambda emu: user32.type_text(emu, "Held"), 0x09,
        lambda emu: user32.type_text(emu, "Waiting for review"), ESC,
        (ALT, ord("D")), *_pick(b"Select additional moderators"), _click_ok(b"Moderated Folder")]
    projects, server, _ = _public(exstore.RIGHTS_OWNER, keys, messages=["Do you want to save changes?"])
    assert titles == [b"Untitled - Message  "]
    (template,) = projects.messages
    assert template.props[0x001A001E] == "IPM.Note.Rules.ReplyTemplate.Microsoft" and template.props[0x67AA000B]
    assert template.props[0x0E1D001E] == "Held" and template.props[0x1000001E] == "Waiting for review\r\n"
    assert template.props[exstore.PR_MESSAGE_FLAGS] & 0x01  # MSGFLAG_READ
    rules = sorted(projects.rules, key=lambda rule: rule[exstore.PR_RULE_SEQUENCE])
    forward, reply, delete = rules[0][exstore.PR_RULE_ACTIONS].decoded
    assert (reply["type"], reply["flavor"]) == (exstore.OP_REPLY, 0)
    assert reply["data"] == struct.pack("<QQ", projects.fid, template.mid) + bytes(16)
    assert forward["type"] == exstore.OP_FORWARD and delete["type"] == exstore.OP_DELETE


@pytest.mark.timeout(900)
def test_the_inbox_assistant_hides_other_profiles_rules_when_show_rules_for_all_profiles_is_off():
    """The Inbox holds two Inbox Assistant rules: this profile's (provider "MSFT:TDX Rules") and another
    profile's (the provider followed by another GUID). The window starts with "Show rules for all profiles"
    on, because the profile's GUID is made then, and lists both. Turning it off lists only this profile's.
    After OK, the window opens with it off, and the other profile's rule is still on the server."""
    from windowsharness import exstore, outlook97, user32

    (rule,), _ = _assistant_rules()
    emu, server = _exchange(rules_wizard=False)
    store = server.store(server.mailboxes[0])
    inbox = store.special[exstore.SPECIAL.index("Inbox")]
    mine = {k: v for k, v in rule.items() if k != exstore.PR_RULE_ID}
    other = {**mine, exstore.PR_RULE_PROVIDER: "MSFT:TDX Rules0123456789ABCDEF0123456789ABCDEF"}
    store.add_rules(inbox, [mine, other])
    seen = []

    def listed(emu):
        windows = user32.windows(emu)
        window = windows[user32.GetActiveWindow(emu)]
        (rules,) = [len(windows[c].control["items"]) for c in window.children if windows[c].cls.name == "LISTBOX"]
        (option,) = [windows[c].control["check"] for c in window.children if b"profiles" in windows[c].text]
        seen.append((rules, option))

    steps = outlook97.drive(emu, INBOX_ASSISTANT_KEYS + [listed, (ALT, ord("P")), listed, _click_ok(b"Inbox Assistant"),
                                                         *INBOX_ASSISTANT_KEYS, listed])
    assert outlook97.start(emu).kind == "idle" and not steps and emu.messages == []
    assert seen == [(2, 1), (1, 0), (1, 0)]
    assert [r[exstore.PR_RULE_PROVIDER] for r in inbox.rules] == ["MSFT:TDX Rules", other[exstore.PR_RULE_PROVIDER]]


OUT_OF_OFFICE_KEYS = [ALT, ord("T")] + [DOWN] * 7 + [ENTER]  # Tools, Out of Office Assistant...


@pytest.mark.timeout(900)
def test_the_out_of_office_assistant_in_outlook_97_saves_the_oof_state_the_autoreply_and_a_rule():
    """Tools, Out of Office Assistant..., in Outlook 97 with the CD's Exchange client: "I am currently Out of the
    Office", the AutoReply text "I am away", and Add Rule... with Subject "Hello" and Delete. The Edit Rule dialog
    is template 201, the Inbox Assistant's, so it has no Return to Sender. OK:

    * sets PR_OOF_STATE on the mailbox (RopSetProperties on the logon);
    * saves the AutoReply text as an associated message in the Inbox, IPM.Note.Rules.OofTemplate.Microsoft, with
      the text in PR_BODY;
    * uploads two rules with provider MSFT:TDX OOF Rules: the AutoReply rule (sequence 50, state ST_ENABLED |
      ST_ONLY_WHEN_OOF | ST_KEEP_OOF_HIST, no condition, OP_OOF_REPLY naming the template) and the new rule
      (sequence 100, state ST_ENABLED | ST_ONLY_WHEN_OOF | ST_EXIT_LEVEL, RES_CONTENT on PR_SUBJECT, and Delete as
      OP_MOVE to Deleted Items with flags 1).

    The window then opens on Out of the Office with the text. "In the Office" and OK clear PR_OOF_STATE and leave
    the rules and the template."""
    from windowsharness import exstore, outlook97, user32

    emu, server = _exchange(rules_wizard=False)
    store = server.store(server.mailboxes[0])
    inbox = store.special[exstore.SPECIAL.index("Inbox")]
    deleted = store.special[exstore.SPECIAL.index("Deleted Items")]
    seen, templates = [], []

    def window(emu):
        windows = user32.windows(emu)
        controls = {windows[c].menu: windows[c] for c in windows[user32.GetActiveWindow(emu)].children}
        seen.append((controls[2101].control["check"], controls[2103].text, store.props.get(0x661D000B)))  # PR_OOF_STATE

    def edit_rule_template(emu):
        def observe(name, args, caller, esp):
            if name == "FindResourceA" and args[2] == 5 and args[1] < 0x10000:  # RT_DIALOG
                templates.append(args[1])
        emu.call_observers.append(observe)

    keys = OUT_OF_OFFICE_KEYS + [
        (ALT, ord("O")), (ALT, ord("R")), lambda emu: user32.type_text(emu, "I am away"), edit_rule_template,
        (ALT, ord("A")), (ALT, ord("J")), lambda emu: user32.type_text(emu, "Hello"), (ALT, ord("D")),
        _click_ok(b"Edit Rule"), _click_ok(b"Out of Office Assistant"), *OUT_OF_OFFICE_KEYS, window,
        (ALT, ord("I")), _click_ok(b"Out of Office Assistant"), *OUT_OF_OFFICE_KEYS, window]
    steps = outlook97.drive(emu, keys)
    assert outlook97.start(emu).kind == "idle" and not steps and emu.messages == []
    assert templates[:1] == [201]
    assert seen == [(1, b"I am away", True), (0, b"I am away", False)]
    (template,) = [m for m in inbox.messages if m.props.get(0x67AA000B)]  # PR_ASSOCIATED
    assert template.props[0x001A001E] == "IPM.Note.Rules.OofTemplate.Microsoft"
    assert template.props[0x1000001E] == "I am away"  # PR_BODY
    autoreply, rule = sorted(inbox.rules, key=lambda rule: rule[exstore.PR_RULE_SEQUENCE])
    assert {autoreply[exstore.PR_RULE_PROVIDER], rule[exstore.PR_RULE_PROVIDER]} == {"MSFT:TDX OOF Rules"}
    assert (autoreply[exstore.PR_RULE_SEQUENCE], autoreply[exstore.PR_RULE_STATE]) == (50, 0x1 | 0x4 | 0x8)
    assert autoreply[exstore.PR_RULE_CONDITION].decoded == {"rt": exstore.RES_NONE}
    (reply,) = autoreply[exstore.PR_RULE_ACTIONS].decoded
    assert reply["type"] == exstore.OP_OOF_REPLY
    assert reply["data"] == struct.pack("<QQ", inbox.fid, template.mid) + bytes(16)  # FID, MID, a zero GUID
    assert (rule[exstore.PR_RULE_SEQUENCE], rule[exstore.PR_RULE_STATE]) == (100, 0x1 | 0x4 | 0x10)
    assert rule[exstore.PR_RULE_CONDITION].decoded == {"rt": exstore.RES_CONTENT, "fuzzy": 0x50001,
                                                       "tag": 0x0037001E, "prop": (0x0001001E, "Hello")}
    (delete,) = rule[exstore.PR_RULE_ACTIONS].decoded
    assert (delete["type"], delete["flags"], delete["folder"]) == (exstore.OP_MOVE, 1, deleted.fid)


def _deferred_action_folder(server):
    from windowsharness import exstore

    return server.store(server.mailboxes[0]).special[exstore.SPECIAL.index("Deferred Action")]


@pytest.mark.timeout(900)
def test_an_inbox_assistant_alert_reaches_new_items_of_interest_through_a_deferred_action_message():
    """Outlook 97 without the Rules Wizard: an Inbox Assistant rule, "Hello" in Subject, Alert with "Notify with
    the text" "Look". An alert needs the client, so the rule's provider is MSFT:TDX Rules followed by the
    profile's GUID, and its one action is OP_DEFER_ACTION "nT=     0;Look". Mail that matches leaves a deferred
    action message in the Deferred Action Folder; the extension takes it at once, shows New Items of Interest
    with the text, and deletes the message."""
    from windowsharness import exstore, outlook97, user32

    emu, server = _exchange(rules_wizard=False)
    inbox = server.store(server.mailboxes[0]).special[exstore.SPECIAL.index("Inbox")]
    seen = []

    def deliver(emu):
        server.deliver("kim", MAIL)
        return outlook97.until(lambda emu: outlook97.deferred_actions_handled(emu)
                               and user32.windows(emu)[user32.GetActiveWindow(emu)].text == b"New Items of Interest",
                               "New Items of Interest, with the deferred action message handled")

    def window(emu):
        windows = user32.windows(emu)
        active = windows[user32.GetActiveWindow(emu)]
        controls = {windows[c].menu: windows[c] for c in active.children}
        seen.append((active.text, controls[1004].text, len(controls[1003].control["items"]),
                     list(_deferred_action_folder(server).messages)))

    steps = outlook97.drive(emu, INBOX_ASSISTANT_KEYS + [
        (ALT, ord("A")), (ALT, ord("J")), lambda emu: user32.type_text(emu, "Hello"), (ALT, ord("L")),
        (ALT, ord("N")), lambda emu: user32.type_text(emu, "Look"), _click_ok(b"Alert Actions"),
        _click_ok(b"Edit Rule"), _click_ok(b"Inbox Assistant"), deliver, window])
    assert outlook97.start(emu).kind == "idle" and not steps and emu.messages == []
    (rule,) = inbox.rules
    provider = rule[exstore.PR_RULE_PROVIDER]
    assert provider.startswith("MSFT:TDX Rules") and len(provider) == len("MSFT:TDX Rules") + 32
    assert int(provider[len("MSFT:TDX Rules"):], 16) and provider[len("MSFT:TDX Rules"):].isupper()
    (alert,) = rule[exstore.PR_RULE_ACTIONS].decoded
    assert (alert["type"], alert["data"]) == (exstore.OP_DEFER_ACTION, b"nT=     0;Look\0")
    assert seen == [(b"New Items of Interest", b"Look", 1, [])]


@pytest.mark.timeout(900)
def test_rules_in_error_lists_a_failed_client_action_and_the_server_s_deferred_error():
    """Two Inbox Assistant rules on the server, both "Hello" in Subject: the first a custom action ("Print it")
    that isn't registered, the second a move to a folder of the mailbox that doesn't exist. Mail that matches
    leaves a deferred action message for the first and a deferred error message (PR_RULE_ERROR 6) for the
    second. The extension fails the custom action, sets ST_ERROR on the first rule, and lists it in Rules in
    Error with "Failed to perform client side action"; then it lists the second with "Folder to move/copy to does
    not exist", selected as the newer. Both messages are deleted."""
    from windowsharness import exstore, outlook97, user32

    (rule,), _ = _assistant_rules()
    emu, server = _exchange(rules_wizard=False)
    store = server.store(server.mailboxes[0])
    inbox = store.special[exstore.SPECIAL.index("Inbox")]
    deleted = store.special[exstore.SPECIAL.index("Deleted Items")]

    def actions(raw):
        return exstore.Encoded(raw, exstore.read_actions(exstore.In(raw)))
    custom = b"p=       8Print it;/copies=2\0"
    move = rule[exstore.PR_RULE_ACTIONS].raw.replace(struct.pack("<Q", deleted.fid), struct.pack("<Q", exstore.fid(1, 0x7F)))
    base = {k: v for k, v in rule.items() if k != exstore.PR_RULE_ID}
    store.add_rules(inbox, [
        {**base, exstore.PR_RULE_SEQUENCE: 100, exstore.PR_RULE_STATE: 1,
         exstore.PR_RULE_ACTIONS: actions(struct.pack("<HHBII", 1, 9 + len(custom), exstore.OP_DEFER_ACTION, 0, 0) + custom)},
        {**base, exstore.PR_RULE_SEQUENCE: 101, exstore.PR_RULE_STATE: 1, exstore.PR_RULE_ACTIONS: actions(move)}])
    seen, texts = [], []

    def deliver(emu):
        server.deliver("kim", MAIL)

    def window(emu):
        windows = user32.windows(emu)
        active = windows[user32.GetActiveWindow(emu)]
        controls = {windows[c].menu: windows[c] for c in active.children}
        seen.append((active.text, [text for text, _ in controls[1008].control["items"]],
                     controls[1008].control["cursel"], controls[1011].text))

    def first(emu):
        windows = user32.windows(emu)
        listbox = next(c for c in windows[user32.GetActiveWindow(emu)].children if windows[c].menu == 1008)
        user32.click(emu, listbox, 4, 4)

    def error_text(emu):
        windows = user32.windows(emu)
        texts.append(next(windows[c].text for c in windows[user32.GetActiveWindow(emu)].children if windows[c].menu == 1011))

    steps = outlook97.drive(emu, [outlook97.started_up(), deliver, window, first, error_text])
    assert outlook97.start(emu).kind == "idle" and not steps and emu.messages == []
    assert seen == [(b"Rules in Error", [b"SUBJECT:Hello", b"SUBJECT:Hello"], 1, b"Folder to move/copy to does not exist")]
    assert texts == [b"Failed to perform client side action"]
    assert [r[exstore.PR_RULE_STATE] for r in inbox.rules] == [0x1 | 0x2, 0x1 | 0x2]  # ST_ENABLED | ST_ERROR
    assert _deferred_action_folder(server).messages == []


@pytest.mark.timeout(900)
@pytest.mark.parametrize("bias, start, end", [
    (None, (1996, 1, 1, 0, 0), (1996, 1, 1, 23, 59, 30)),
    (300, (1995, 12, 31, 5, 0), (1996, 1, 1, 4, 59, 30)),  # UTC-5: it is still 31 December there
    (-600, (1995, 12, 31, 14, 0), (1996, 1, 1, 13, 59, 30)),  # UTC+10
])
def test_the_inbox_assistant_s_received_dates_are_local_days_saved_in_utc(bias, start, end):
    """The Advanced dialog's Received From and To, ticked, start on today's date, and the rule tests
    PR_MESSAGE_DELIVERY_TIME RELOP_GE the start of that day and RELOP_LT 23:59:30 on it. The day is the local one,
    and both times are local times turned into UTC (LocalFileTimeToFileTime). The clock is at 1996-01-01 00:00
    UTC."""
    import datetime
    from windowsharness import exstore, outlook97, winapi

    emu, server = _exchange(rules_wizard=False)
    if bias is not None:
        winapi.set_time_zone(emu, bias)
    steps = outlook97.drive(emu, INBOX_ASSISTANT_KEYS + [
        (ALT, ord("A")), (ALT, ord("A")), (ALT, ord("R")), (ALT, ord("O")), _click_ok(b"Advanced"), (ALT, ord("D")),
        _click_ok(b"Edit Rule"), _click_ok(b"Inbox Assistant")])
    assert outlook97.start(emu).kind == "idle" and not steps and emu.messages == []
    (rule,) = server.store(server.mailboxes[0]).special[exstore.SPECIAL.index("Inbox")].rules

    def filetime(*date):
        return (datetime.datetime(*date) - datetime.datetime(1601, 1, 1)) // datetime.timedelta(microseconds=1) * 10

    condition = rule[exstore.PR_RULE_CONDITION].decoded
    assert condition["rt"] == exstore.RES_COMMENT
    received = [(test["op"], test["tag"], test["prop"][1]) for test in condition["res"]["list"]]
    assert received == [(3, 0x0E060040, filetime(*start)), (0, 0x0E060040, filetime(*end))]  # RELOP_GE, RELOP_LT


@pytest.mark.timeout(900)
def test_an_inbox_assistant_reply_template_is_written_in_an_outlook_97_message_window():
    """Reply with, Template...: the extension makes an associated message in the Inbox of class
    IPM.Note.Rules.ReplyTemplate.Microsoft, opens its attachment table (RopGetAttachmentTable) and shows it in
    Outlook 97's own message window, "Untitled - Message". Closing it asks "Do you want to save changes?"; Yes
    saves the subject and body, with Outlook's PidLidCurrentVersion and PidLidCurrentVersionName. The rule's
    OP_REPLY names the template by its folder and message IDs."""
    from windowsharness import exstore, outlook97, user32

    emu, server = _exchange(rules_wizard=False)
    emu.message_answers = {"save changes": 6}  # IDYES
    inbox = server.store(server.mailboxes[0]).special[exstore.SPECIAL.index("Inbox")]
    titles = []

    def title(emu):
        titles.append(user32.windows(emu)[user32.GetActiveWindow(emu)].text)

    steps = outlook97.drive(emu, INBOX_ASSISTANT_KEYS + [
        (ALT, ord("A")), (ALT, ord("J")), lambda emu: user32.type_text(emu, "Hello"), (ALT, ord("P")),
        (ALT, ord("M")), title, (ALT, ord("J")), lambda emu: user32.type_text(emu, "Away"), 0x09,
        lambda emu: user32.type_text(emu, "Back soon"), ESC, _click_ok(b"Edit Rule"), _click_ok(b"Inbox Assistant")])
    assert outlook97.start(emu).kind == "idle" and not steps
    assert emu.messages == ["Do you want to save changes?"] and titles == [b"Untitled - Message  "]
    (template,) = [m for m in inbox.messages if m.props.get(0x67AA000B)]
    assert template.props[0x001A001E] == "IPM.Note.Rules.ReplyTemplate.Microsoft"
    assert template.props[0x0E1D001E] == "Away" and template.props[0x1000001E] == "Back soon\r\n"
    (rule,) = inbox.rules
    (reply,) = [a for a in rule[exstore.PR_RULE_ACTIONS].decoded if a["type"] == exstore.OP_REPLY]
    assert reply["data"][:16] == struct.pack("<QQ", inbox.fid, template.mid)


PS_PUBLIC_STRINGS = -3  # a form property record's GUID: -2 PS_MAPI, -3 PS_PUBLIC_STRINGS, else an offset into 0x6837


def _form_description(message_class, name, comment, properties=()):
    """A form's description in a forms library, as EMSUIX32NT's forms library reads and writes it: an associated
    message of class IPM.Microsoft.FolderDesign.FormsDescription with the form's message class (0x6800001E), its
    name, version (0x6822001E), contact (0x6821001E) and comment (0x6820001E), the host map (0x68051003) holding
    0x00010005 and no flags (0x68060003), as the Select Forms dialog's restriction asks, a class ID (0x68040048),
    0x68070003 as 1 and 0x6803000B and 0x6808000B false, as every installed form has, and the
    PR_LAST_MODIFICATION_TIME the server gave it when it was saved (1 January
    1997). `properties` are text
    properties (PS_PUBLIC_STRINGS name, display name), kept as SMAPIFormProp records (0x68340102) whose display
    names are offsets into 0x68370102 and names offsets into 0x68360102, each ended by a newline."""
    records, names, shown = b"", "", b""
    for prop_name, display in properties:
        records += struct.pack("<IIiIIIIIIIII", 0, 0x1E, PS_PUBLIC_STRINGS, 1, len(names), len(shown), 0, 0, 0, 0,
                               0, 0)  # PT_STRING8, MNID_STRING, FPST_VANILLA
        names += prop_name + "\n"
        shown += display.encode() + b"\n"
    return {0x67AA000B: True, 0x001A001E: "IPM.Microsoft.FolderDesign.FormsDescription", 0x6800001E: message_class,
            0x3001001E: name, 0x6822001E: "1.0", 0x6821001E: "Kim Ellis", 0x6820001E: comment,
            0x68051003: [0x00010005], 0x68060003: 0, 0x68070003: 1, 0x6803000B: False, 0x6808000B: False,
            0x68340102: records, 0x6835001E: "",
            0x68040048: uuid.uuid5(uuid.NAMESPACE_OID, message_class).bytes_le, 0x30080040: 0x01BBF776BB190000,
            0x68360102: names.encode("utf-16-le"), 0x68370102: shown}


def _in_active(cls, click=True):
    """A step: click (or focus) the active window's first control of class `cls`."""
    from windowsharness import user32

    def step(emu):
        windows = user32.windows(emu)
        dialog = windows[user32.GetActiveWindow(emu)]
        control = next(c for c in dialog.children if windows[c].cls.name.upper() == cls)
        user32.click(emu, control, 2, 2) if click else user32.set_focus(emu, control)
    return step


def _in_form_properties(cls):
    """A step: click the Advanced dialog's form property row's control of class `cls` (its check box or its box)."""
    from windowsharness import user32

    def step(emu):
        windows = user32.windows(emu)
        dialog = windows[user32.GetActiveWindow(emu)]
        grid = next(c for c in dialog.children if windows[c].cls.name == "AFXWND")
        user32.click(emu, next(c for c in windows[grid].children if windows[c].cls.name.upper() == cls), 2, 2)
    return step


def _forms_rule(keys, properties=()):
    """Outlook 97 with Expense Report (IPM.Note.Expense) in the Inbox's forms library and Leave Request
    (IPM.Note.Leave) in the organization's, the EForms Registry for the user's locale on the public store. Drives
    the Inbox Assistant's Add Rule and Advanced dialog with `keys`, then Delete, OK and OK. Returns the rule's
    condition, the server and what the steps saw."""
    from windowsharness import exstore, outlook97, user32

    emu, server = _exchange(rules_wizard=False)
    store = server.store(server.mailboxes[0])
    inbox = store.special[exstore.SPECIAL.index("Inbox")]
    store.add_message(inbox, _form_description("IPM.Note.Expense", "Expense Report", "Claim travel expenses",
                                               properties))
    public = server.public_store()
    public.add_message(public.special[6], _form_description("IPM.Note.Leave", "Leave Request", "Ask for leave"))
    seen = {}

    def libraries(emu):
        windows = user32.windows(emu)
        dialog = windows[user32.GetActiveWindow(emu)]
        combo = next(c for c in dialog.children if windows[c].cls.name == "COMBOBOX")
        seen["libraries"] = [item[0] for item in windows[combo].control["items"]]

    def texts(emu):
        windows = user32.windows(emu)
        dialog = windows[user32.GetActiveWindow(emu)]
        seen["select forms"] = [windows[c].text for c in dialog.children if windows[c].cls.name == "STATIC"]

    def forms_text(emu):
        windows = user32.windows(emu)
        seen["advanced"] = {windows[c].menu: windows[c].text for c in windows[user32.GetActiveWindow(emu)].children}

    steps = outlook97.drive(emu, INBOX_ASSISTANT_KEYS + [(ALT, ord("A")), (ALT, ord("A")), (ALT, ord("F")),
                                                         libraries, _in_active("WMSUIVLB"), texts] + keys + [
        forms_text, _click_ok(b"Advanced"), (ALT, ord("D")), _click_ok(b"Edit Rule"), _click_ok(b"Inbox Assistant")])
    assert outlook97.start(emu).kind == "idle" and not steps and not emu.messages
    (rule,) = inbox.rules
    return rule[exstore.PR_RULE_CONDITION].decoded, server, seen


def _close(emu):
    """A step: the Select Forms dialog's Close button."""
    from windowsharness import user32

    windows = user32.windows(emu)
    dialog = user32.GetActiveWindow(emu)
    user32.click(emu, next(h for h, w in windows.items() if w.parent == dialog and w.text == b"Close"), 2, 2)


SELECTED_FORMS, FOLDER, DOCUMENT = 1, 2, 3  # "Show properties of" (0x68010003)
FL_PREFIX_LOOSE = 0x00040002


def _message_classes(*classes):
    tests = [{"rt": 3, "fuzzy": FL_PREFIX_LOOSE, "tag": 0x001A001E, "prop": (0x0001001E, c)} for c in classes]
    return tests[0] if len(tests) == 1 else {"rt": 1, "list": tests}


@pytest.mark.timeout(900)
def test_the_advanced_dialog_s_selected_forms_come_from_the_folder_s_and_the_organization_s_forms_libraries():
    """Advanced, Forms...: Select Forms lists the forms libraries (the Inbox's, the organization's, Personal Forms,
    Application Forms). Each list is the library's associated messages of class
    IPM.Microsoft.FolderDesign.FormsDescription whose host map holds 0x00010005 and whose flags lack 0x4; a row is
    selectable because the table gives PR_ROW_TYPE TBL_LEAF_ROW. Picking a form shows its comment, version and
    contact. Expense Report from the Inbox and Leave Request from the organization's library give the selected
    forms' comment (kind 3) with their names, around a prefix test of each form's message class; "Show properties
    of" is 1, Selected forms."""
    condition, _, seen = _forms_rule([
        (ALT, ord("A")), _in_active("COMBOBOX", click=False), DOWN, _in_active("WMSUIVLB"), (ALT, ord("A")), _close])
    assert seen["libraries"] == [b"Inbox", b"EForms Registry for the user's locale", b"Personal Forms",
                                 b"Application Forms"]
    assert {b"Claim travel expenses", b"1.0", b"Kim Ellis"} <= set(seen["select forms"])
    assert seen["advanced"][2085] == b"Leave Request;Expense Report"
    assert condition == {"rt": 10, "values": [(0x60000003, 2), (0x68010003, SELECTED_FORMS)], "res": {
        "rt": 10, "values": [(0x60000003, 3), (0x0001001E, "Leave Request;Expense Report")],
        "res": _message_classes("IPM.Note.Leave", "IPM.Note.Expense")}}


@pytest.mark.timeout(900)
def test_the_advanced_dialog_s_document_choice_is_wmsui32_s_document_and_post_forms():
    """"Show properties of" Document (3) puts the extension's own list, IPM.Document and IPM.Post, in place of the
    selected forms; the forms manager names them Document and Post."""
    condition, _, seen = _forms_rule([(ALT, ord("A")), _close, (ALT, ord("D"))])
    assert seen["advanced"][2085] == b"Expense Report"  # the dialog's box still names the form picked
    assert condition == {"rt": 10, "values": [(0x60000003, 2), (0x68010003, DOCUMENT)], "res": {
        "rt": 10, "values": [(0x60000003, 3), (0x0001001E, "Document;Post")],
        "res": _message_classes("IPM.Document", "IPM.POST")}}


@pytest.mark.timeout(900)
def test_a_form_s_property_from_its_library_description_gives_a_form_property_test():
    """Expense Report's description defines a text property, PS_PUBLIC_STRINGS "Project", shown as Project. After
    Select Forms, the Advanced dialog's Properties list has a row for it: ticking it and typing "Apollo" adds the
    form properties' comment (kind 4, one property) with RES_EXIST and RES_CONTENT (0x50001) on the ID the server
    gave the name, after the selected forms."""
    from windowsharness import user32

    condition, server, _ = _forms_rule([(ALT, ord("A")), _close, _in_form_properties("BUTTON"),
                                        _in_form_properties("RICHEDIT"), lambda emu: user32.type_text(emu, "Apollo")],
                                       properties=[("Project", "Project")])
    names = {ident: name for name, ident in server.store(server.mailboxes[0]).names.items()}
    project = next(ident for ident, name in names.items() if name[1:] == (1, "Project"))
    tag = project << 16 | 0x001E
    assert condition == {"rt": 10, "values": [(0x60000003, 2), (0x68010003, SELECTED_FORMS)], "res": {"rt": 0, "list": [
        {"rt": 10, "values": [(0x60000003, 3), (0x0001001E, "Expense Report")],
         "res": _message_classes("IPM.Note.Expense")},
        {"rt": 10, "values": [(0x60000003, 4), (0x6001000B, False)], "res": {"rt": 0, "list": [
            {"rt": 8, "tag": tag}, {"rt": 3, "fuzzy": 0x50001, "tag": tag, "prop": (0x0001001E, "Apollo")}]}}]}}


def _forms_manager_list(n):
    """A step: click the first row of the Forms Manager's list `n` (0 the library on the left, 1 the one on the
    right)."""
    from windowsharness import user32

    def step(emu):
        windows = user32.windows(emu)
        dialog = windows[user32.GetActiveWindow(emu)]
        user32.click(emu, [c for c in dialog.children if windows[c].cls.name == "WMSUIVLB"][n], 4, 4)
    return step


@pytest.mark.timeout(900)
def test_the_forms_manager_copies_a_form_with_flags_2_and_installs_one_hidden():
    """Tools, Options, the Exchange Server page's Manage Forms...: the Forms Manager has the organization's library
    (the EForms Registry for the user's locale) on the left and Personal Forms on the right. Copy puts Leave
    Request's description in Personal Forms, an associated message of Kim's Common Views folder, with its
    properties and the flags (0x68060003) 2. Install... with Vacation Request's .cfg, Hidden ticked in the Form
    Properties dialog, puts its description there with Hidden (0x6803000B) true, the flags 0 and the conflict flag
    (0x6808000B) false."""
    from windowsharness import outlook97
    from test_realmapi import VACATION_CFG

    emu, server = _exchange(rules_wizard=False)
    public = server.public_store()
    leave = public.add_message(public.special[6], _form_description("IPM.Note.Leave", "Leave Request",
                                                                     "Ask for leave"))
    folder = "C:\\FORMS\\VACATION\\"
    for name in ("ipml.ico", "ipms.ico"):
        emu.files[(folder + name).upper()] = bytearray(open(binary.path(name), "rb").read())
    emu.files[folder + "VACATION.CFG"] = bytearray(VACATION_CFG)
    keys = [ALT, ord("T"), ord("O")] + [(CTRL, TAB)] * 10 + [
        _click_id(4056), _forms_manager_list(0), _click_id(6030),
        _click_id(6014), _typed(folder + "VACATION.CFG"), ENTER, _click_id(6046), ENTER, _click_id(2), ESC]
    steps = outlook97.drive(emu, keys)
    assert outlook97.start(emu).kind == "idle" and not steps
    assert [m for m in emu.messages if "etexch32" not in m] == []
    kim = server.store(server.mailboxes[0])
    views = next(f for f in kim.folders.values() if f.props.get(0x3001001E) == "Common Views")
    forms = {m.props[0x6800001E]: m.props for m in views.messages
             if m.props.get(0x001A001E) == "IPM.Microsoft.FolderDesign.FormsDescription"}
    assert set(forms) == {"IPM.Note.Leave", "IPM.Note.Vacation"}
    copied = forms["IPM.Note.Leave"]
    assert {t: copied[t] for t in (0x3001001E, 0x6820001E, 0x6821001E, 0x6822001E, 0x68051003, 0x68060003)} == {
        0x3001001E: "Leave Request", 0x6820001E: "Ask for leave", 0x6821001E: "Kim Ellis", 0x6822001E: "1.0",
        0x68051003: [0x00010005], 0x68060003: 2}
    assert leave.props[0x68060003] == 0
    installed = forms["IPM.Note.Vacation"]
    assert (installed[0x6803000B], installed[0x68060003], installed[0x6808000B]) == (True, 0, False)


def _personal_forms(server):
    """The forms descriptions in Kim's Personal Forms (Kim's Common Views folder), by class."""
    kim = server.store(server.mailboxes[0])
    views = next(f for f in kim.folders.values() if f.props.get(0x3001001E) == "Common Views")
    return {m.props[0x6800001E]: m for m in views.messages
            if m.props.get(0x001A001E) == "IPM.Microsoft.FolderDesign.FormsDescription"}


@pytest.mark.timeout(900)
def test_the_forms_manager_s_update_copies_again_and_with_flag_1_keeps_one_host():
    """The Forms Manager: Copy puts Leave Request in Personal Forms, which the right-hand list shows at once (the
    server's TableRowAdded), with 0x68280102 naming the original: its store's entry ID and its own, each after its
    size. Update is enabled only for forms whose flags have 0x2. On the copy it opens the original by that entry
    ID, reads its PR_LAST_MODIFICATION_TIME and copies it over again: the flags 0x2. With the copy's flags made
    0x3 and the Forms Manager opened again, Update copies all but 0x68280102 and the attachments, leaves the form
    host map (0x68051003) with this computer's host only, and gives the flags the original's with 0x1 and without
    0x2: 0x1. Delete asks "Do you want to delete the selected form(s)?" and, with Yes, deletes the description."""
    from windowsharness import outlook97, user32

    emu, server = _exchange(rules_wizard=False)
    emu.message_answers = {"delete the selected": 6}
    public = server.public_store()
    leave = public.add_message(public.special[6], _form_description("IPM.Note.Leave", "Leave Request",
                                                                     "Ask for leave"))
    seen = {}

    def note(name):
        def step(emu):
            windows = user32.windows(emu)
            button = next(c for c in windows[user32.GetActiveWindow(emu)].children if windows[c].menu == 6035)
            seen[name] = (dict(_personal_forms(server)["IPM.Note.Leave"].props), user32.IsWindowEnabled(emu, button))
        return step

    def flags_3(emu):
        _personal_forms(server)["IPM.Note.Leave"].props[0x68060003] = 3

    keys = [ALT, ord("T"), ord("O")] + [(CTRL, TAB)] * 10 + [
        _click_id(4056), _forms_manager_list(0), _click_id(6030), _forms_manager_list(1), note("copied"),
        _click_id(6035), note("updated"), _click_id(2), flags_3, _click_id(4056), _forms_manager_list(1),
        _click_id(6035), note("updated with 0x1"), _forms_manager_list(1), _click_id(6033), _click_id(2), ESC]
    steps = outlook97.drive(emu, keys)
    assert outlook97.start(emu).kind == "idle" and not steps
    assert [m for m in emu.messages if "etexch32" not in m] == ["Do you want to delete the selected form(s)?"]
    copied, enabled = seen["copied"]
    assert enabled and copied[0x68060003] == 2
    source = copied[0x68280102]
    store_size = struct.unpack_from("<I", source)[0]
    assert struct.unpack_from("<I", source, 4 + store_size)[0] == len(source) - 8 - store_size
    assert source[8 + store_size:] == public.message_entry_id(leave)
    updated, _ = seen["updated"]
    assert updated[0x68060003] == 2 and updated[0x68280102] == source
    one_host, _ = seen["updated with 0x1"]
    assert (one_host[0x68060003], one_host[0x68051003], one_host[0x68280102]) == (1, [0x00010005], source)
    assert leave.props[0x68060003] == 0 and _personal_forms(server) == {}


@pytest.mark.timeout(900)
def test_opening_an_item_caches_its_form_with_flags_4():
    """Vacation Request, with Hidden=1 and the conflict extension (the named property
    {77F69534-6B7D-101B-9F0D-00AA003BA905}, ID 0, Value=1), installed in Personal Forms with the Forms Manager, then
    an item of its class, IPM.Note.Vacation, delivered to the Inbox and opened: Outlook keeps the form's
    description in the local forms cache (FRMCACHE.DAT) with the flags (0x68060003) 0x4, which Select Forms leaves
    out, and the hidden (0x6803000B) and conflict (0x6808000B) flags as Personal Forms has them, both true. The
    description in Personal Forms keeps flags 0."""
    from windowsharness import outlook97
    from test_realmapi import VACATION_CFG, _form_cache_description

    emu, server = _exchange(rules_wizard=False)
    folder = "C:\\FORMS\\VACATION\\"
    for name in ("ipml.ico", "ipms.ico"):
        emu.files[(folder + name).upper()] = bytearray(open(binary.path(name), "rb").read())
    emu.files[folder + "VACATION.CFG"] = bytearray(VACATION_CFG.replace(b"Hidden=0", b"Hidden=1").replace(
        b"[Verbs]", b"[Extensions]\r\nExtension.A=Conflict\r\n\r\n[Extension.Conflict]\r\nType=3\r\n"
        b"NmidPropset={77F69534-6B7D-101B-9F0D-00AA003BA905}\r\nNmidInteger=0\r\nValue=1\r\n\r\n[Verbs]"))

    def deliver(emu):
        server.deliver("kim", {0x001A001E: "IPM.Note.Vacation", 0x0037001E: "Days off"})

    keys = [ALT, ord("T"), ord("O")] + [(CTRL, TAB)] * 10 + [
        _click_id(4056), _click_id(6014), _typed(folder + "VACATION.CFG"), ENTER, ENTER, _click_id(2), ESC,
        deliver, HOME, ENTER]
    steps = outlook97.drive(emu, keys)
    assert outlook97.start(emu).kind == "idle" and not steps
    assert [m for m in emu.messages if "etexch32" not in m] == []
    cached = _form_cache_description(bytes(emu.files["C:\\WINDOWS\\FORMS\\FRMCACHE.DAT"]), "IPM.Note.Vacation")
    assert cached[0x68060003] == 4 and cached[0x3001001E] == "Vacation Request"
    assert (cached[0x6803000B], cached[0x6808000B]) == (True, True)
    personal = _personal_forms(server)["IPM.Note.Vacation"].props
    assert (personal[0x68060003], personal[0x6803000B], personal[0x6808000B]) == (0, True, True)


def _typed(text):
    """A step: type `text` into the control with the focus."""
    from windowsharness import user32

    return lambda emu: user32.type_text(emu, text)


LEE = ("lee", "Lee Park", "lee@example.com")
# File, Open (the third item: its submenu), Exchange Server Folder (the first), "Lee", OK
OPEN_LEES_INBOX = [ALT, ord("F"), DOWN, DOWN, ENTER, ENTER, _typed("Lee"), _click_ok(b"Open Exchange Server Folder")]


def _lees_inbox(server):
    """Lee's mailbox and Inbox, which Lee shares with Kim (reviewer: read and see the folder)."""
    from windowsharness import exstore

    lee = server.store(server.mailboxes[1])
    inbox = lee.special[exstore.SPECIAL.index("Inbox")]
    inbox.permissions = {"kim": exstore.RIGHTS_READ_ANY | exstore.RIGHTS_FOLDER_VISIBLE, "": 0}
    return lee, inbox


@pytest.mark.timeout(900)
def test_another_user_s_inbox_opens_but_the_assistants_keep_to_kim_s_own_mailbox():
    """Lee's mailbox is in the same private database as Kim's. File, Open, Exchange Server Folder, "Lee" logs on to
    it (RopLogon with Lee's DN; the reply's ResponseFlags without OwnerRight) and opens "Lee Park - Inbox". An
    Inbox Assistant alert rule, made by Kim and moved to Lee's Inbox, leaves a deferred action message in Lee's
    Deferred Action Folder when mail reaches Lee: Kim's Outlook opens only Lee's root and Inbox, so the message
    stays there and New Items of Interest doesn't appear. From Lee's window, Tools has the Inbox Assistant as its
    fifth item, and it lists Kim's own Inbox rules, now none."""
    from windowsharness import exstore, outlook97, user32

    emu, server = _exchange(rules_wizard=False, others=[LEE])
    kim = server.store(server.mailboxes[0])
    kims_inbox = kim.special[exstore.SPECIAL.index("Inbox")]
    lee, lees_inbox = _lees_inbox(server)
    seen = {}

    def move_rule(emu):
        lee.add_rules(lees_inbox, [{k: v for k, v in rule.items() if k != exstore.PR_RULE_ID}
                                   for rule in kims_inbox.rules])
        kims_inbox.rules.clear()

    def deliver(emu):
        seen["message"] = server.deliver("lee", MAIL)

    def after(emu):
        windows = user32.windows(emu)
        seen["titles"] = [w.text for h, w in windows.items() if w.parent in (0, None)
                          and user32.IsWindowVisible(emu, h)]

    def assistant(emu):
        windows = user32.windows(emu)
        dialog = windows[user32.GetActiveWindow(emu)]
        rules = next(c for c in dialog.children if windows[c].menu == 2108)
        seen["assistant"] = (dialog.text, len(windows[rules].control["items"]))

    steps = outlook97.drive(emu, INBOX_ASSISTANT_KEYS + [
        (ALT, ord("A")), (ALT, ord("J")), lambda emu: user32.type_text(emu, "Hello"), (ALT, ord("L")),
        (ALT, ord("N")), lambda emu: user32.type_text(emu, "Look"), _click_ok(b"Alert Actions"),
        _click_ok(b"Edit Rule"), _click_ok(b"Inbox Assistant"), move_rule] + OPEN_LEES_INBOX + [
        deliver, after, ALT, ord("T"), DOWN, DOWN, DOWN, DOWN, ENTER, assistant, ESC])
    assert outlook97.start(emu).kind == "idle" and not steps and emu.messages == []
    assert b"Lee Park - Inbox - Microsoft Outlook" in seen["titles"]
    assert b"New Items of Interest" not in seen["titles"]
    daf = lee.special[exstore.SPECIAL.index("Deferred Action")]
    assert [m.props[exstore.PR_MESSAGE_CLASS] for m in daf.messages] == ["IPC.Microsoft Exchange 4.0.Deferred Action"]
    assert seen["message"] in lees_inbox.messages
    assert seen["assistant"] == (b"Inbox Assistant", 0)


@pytest.mark.timeout(900)
def test_the_rules_wizard_leaves_another_user_s_deferred_action_messages_alone():
    """Outlook97_Forward.rwz's and Outlook97_AssignToCategory.rwz's rules, as Outlook 97 uploads them, are on Lee's
    Inbox, and Kim's rules file has both. Mail reaching Lee while Kim has Lee's Inbox open is forwarded by the
    server and leaves a deferred action message for the category rule in Lee's Deferred Action Folder. Kim's
    Outlook doesn't run its rules on it: the message stays, and Lee's mail gets no category."""
    from windowsharness import exstore, outlook97

    uploaded, rwz = _uploaded_forward_and_category()
    emu, server = _exchange(rules=rwz, others=[LEE])
    lee, lees_inbox = _lees_inbox(server)
    lee.add_rules(lees_inbox, [{k: v for k, v in rule.items() if k != exstore.PR_RULE_ID} for rule in uploaded])
    seen = {}

    def deliver(emu):
        seen["message"] = server.deliver("lee", MAIL)

    steps = outlook97.drive(emu, OPEN_LEES_INBOX + [deliver, ESC])
    assert outlook97.start(emu).kind == "idle" and not steps and emu.messages == []
    daf = lee.special[exstore.SPECIAL.index("Deferred Action")]
    assert [m.props[exstore.PR_MESSAGE_CLASS] for m in daf.messages] == ["IPC.Microsoft Exchange 4.0.Deferred Action"]
    assert len(server.connectors["SMTP"]) == 1  # the server's forward
    assert ["category"] not in seen["message"].props.values()


def _missing_folder_move():
    """An OP_MOVE to a folder of the mailbox that doesn't exist: the Inbox Assistant's Delete, with its target
    changed. Mail it matches makes the server write a deferred error message (PR_RULE_ERROR 6)."""
    from windowsharness import exstore

    (rule,), _ = _assistant_rules()
    (move,) = rule[exstore.PR_RULE_ACTIONS].decoded
    deleted = move["folder"]
    raw = rule[exstore.PR_RULE_ACTIONS].raw.replace(struct.pack("<Q", deleted), struct.pack("<Q", exstore.fid(1, 0x7F)))
    assert raw != rule[exstore.PR_RULE_ACTIONS].raw
    return exstore.Encoded(raw, exstore.read_actions(exstore.In(raw)))


@pytest.mark.timeout(900)
def test_outlook_97_deletes_a_deferred_error_for_its_own_rule_and_shows_nothing():
    """Outlook97_Forward.rwz's and Outlook97_AssignToCategory.rwz's rules, uploaded (provider RuleOrganizer), but on
    the server the first moves mail to a folder that doesn't exist. Mail arriving while Outlook runs makes a
    deferred error message for it and a deferred action message for the second. Outlook 97 deletes both. For
    the error it shows nothing: no Rules in Error, no message, and its rules file is unchanged. The server marked
    the rule ST_ERROR."""
    from windowsharness import exstore, outlook97, user32

    uploaded, rwz = _uploaded_forward_and_category()
    emu, server = _exchange(rules=rwz)
    store = server.store(server.mailboxes[0])
    inbox = store.special[exstore.SPECIAL.index("Inbox")]
    rules = [{k: v for k, v in rule.items() if k != exstore.PR_RULE_ID} for rule in uploaded]
    rules[0][exstore.PR_RULE_ACTIONS] = _missing_folder_move()
    store.add_rules(inbox, rules)
    seen = []

    def deliver(emu):
        server.deliver("kim", MAIL)
        seen.append(sorted(m.props[exstore.PR_MESSAGE_CLASS] for m in _deferred_action_folder(server).messages))

    def look(emu):
        windows = user32.windows(emu)
        seen.append([w.text for h, w in windows.items() if w.parent in (0, None) and user32.IsWindowVisible(emu, h)])
        seen.append(list(_deferred_action_folder(server).messages))

    steps = outlook97.drive(emu, [outlook97.started_up(), deliver, look])
    assert outlook97.start(emu).kind == "idle" and not steps and emu.messages == []
    assert seen == [["IPC.Microsoft Exchange 4.0.Deferred Action", "IPC.Microsoft Exchange 4.0.Deferred Error"],
                    [b"Inbox - Microsoft Outlook"], []]
    assert [(r[exstore.PR_RULE_PROVIDER], r[exstore.PR_RULE_STATE]) for r in inbox.rules] == [
        ("RuleOrganizer", 0x1 | 0x2), ("RuleOrganizer", 0x1)]
    assert bytes(emu.files["C:\\WINDOWS\\OUTLOOK.RWZ"]) == rwz


@pytest.mark.timeout(900)
@pytest.mark.parametrize("rules_wizard_first", [False, True])
def test_the_out_of_office_assistant_and_the_rules_wizard_leave_each_other_s_rules(rules_wizard_first):
    """Outlook 97 with the Rules Wizard installed still has Tools, Out of Office Assistant... With Out of the
    Office and an AutoReply text it saves its rule (MSFT:TDX OOF Rules, sequence 50). A Rules Wizard upload of
    Outlook97_Forward.rwz's and Outlook97_AssignToCategory.rwz's rules adds two RuleOrganizer rules and leaves it;
    the assistant, saving before or after the upload, leaves the RuleOrganizer rules."""
    from windowsharness import exstore, outlook97, user32
    from windowsharness.ruleswiz import profile_stream
    from test_ruleswiz import one_rule, rule_set

    emu, server = _exchange(rules=profile_stream(rule_set(one_rule("Forward"), one_rule("AssignToCategory"))))
    inbox = server.store(server.mailboxes[0]).special[exstore.SPECIAL.index("Inbox")]
    upload = [ALT, ord("T"), ord("Z"), HOME, (ALT, ord("W")), (ALT, ord("U")), ENTER]
    out_of_office = OUT_OF_OFFICE_KEYS + [(ALT, ord("O")), (ALT, ord("R")),
                                              lambda emu: user32.type_text(emu, "I am away"),
                                              _click_ok(b"Out of Office Assistant")]
    in_office = OUT_OF_OFFICE_KEYS + [(ALT, ord("I")), _click_ok(b"Out of Office Assistant")]
    seen = []

    def providers(emu):
        seen.append(sorted((r[exstore.PR_RULE_PROVIDER], r[exstore.PR_RULE_SEQUENCE]) for r in inbox.rules))

    keys = (upload + out_of_office) if rules_wizard_first else (out_of_office + upload)
    steps = outlook97.drive(emu, keys + [providers] + in_office + [providers])
    assert outlook97.start(emu).kind == "idle" and not steps and emu.messages == []
    both = [("MSFT:TDX OOF Rules", 50), ("RuleOrganizer", 0), ("RuleOrganizer", 1)]
    assert seen == [both, both]



# ----- Outlook 97's Delegates page (dlgsetp.dll, the Delegate Access extension) --------------------------------------
SAM = ("sam", "Sam Hill", "sam@example.com")
PR_SENSITIVITY, PR_DELEGATED_BY_RULE, PR_EMS_AB_PUBLIC_DELEGATES = 0x00360003, 0x3FE3000B, 0x8015000D
FL_PREFIX, RELOP_NE = 0x0002, 0x05
# Tools, Options, and Ctrl+Tab to the tenth page, Delegates
DELEGATES = [ALT, ord("T"), ord("O")] + [(CTRL, TAB)] * 9
# The delegate rule's condition: meeting messages not already delegated by a rule and not Private
DELEGATE_CONDITION = {"rt": 0, "list": [
    {"rt": 3, "fuzzy": FL_PREFIX, "tag": 0x001A001E, "prop": (0x001A001E, "IPM.Schedule.Meeting")},
    {"rt": 2, "res": {"rt": 8, "tag": PR_DELEGATED_BY_RULE}},
    {"rt": 1, "list": [{"rt": 2, "res": {"rt": 8, "tag": PR_SENSITIVITY}},
                       {"rt": 4, "op": RELOP_NE, "tag": PR_SENSITIVITY, "prop": (PR_SENSITIVITY, 2)}]}]}


def _click_id(control_id):
    """A step: click the active window's control (at any depth) whose ID is `control_id`."""
    from windowsharness import user32

    def step(emu):
        windows = user32.windows(emu)
        todo = list(windows[user32.GetActiveWindow(emu)].children)
        while todo:
            window = todo.pop()
            if windows[window].menu == control_id:
                user32.click(emu, window, 2, 2)
                return
            todo += windows[window].children
        raise AssertionError(f"no control {control_id}")
    return step


def _ok_active(emu):
    """A step: click the active window's OK."""
    from windowsharness import user32

    windows = user32.windows(emu)
    dialog = windows[user32.GetActiveWindow(emu)]
    user32.click(emu, next(c for c in dialog.children if windows[c].text == b"OK"), 2, 2)


def _add_delegate(name, *permissions):
    """Steps on the Delegates page: Add, `name` in Add Delegates, its Add and OK, then `permissions` in Delegate
    Permissions and its OK."""
    return [(ALT, ord("D")), _typed(name), (ALT, ord("A")), _ok_active, *permissions, _ok_active]


def _delegates_listbox(emu):
    from windowsharness import propsheet, user32

    windows = user32.windows(emu)
    page = propsheet.sheets(emu)[-1].page_window()
    return page, next(c for c in windows[page].children if windows[c].menu == 1102)


def _delegates_list(seen, key):
    """A step: the names in the Delegates page's list, as seen[key]."""
    from windowsharness import user32

    def step(emu):
        seen[key] = [text for text, _ in user32.windows(emu)[_delegates_listbox(emu)[1]].control["items"]]
    return step


def _select_first(emu):
    """A step: click the Delegates page's first delegate."""
    from windowsharness import user32

    user32.click(emu, _delegates_listbox(emu)[1], 4, 4)


def _remove(emu):
    """A step: click the Delegates page's Remove."""
    from windowsharness import user32

    page = _delegates_listbox(emu)[0]
    windows = user32.windows(emu)
    user32.click(emu, next(c for c in windows[page].children if windows[c].menu == 1106), 2, 2)


def _delegates(keys, others=(LEE,)):
    """Outlook 97 without the Rules Wizard, with `others` as more mailboxes, then the steps `keys(server)`.
    Returns Kim's store, the rules of Kim's Inbox, and Kim's directory entry's PR_EMS_AB_PUBLIC_DELEGATES."""
    from windowsharness import exstore, outlook97

    emu, server = _exchange(rules_wizard=False, others=others)
    kim = server.store(server.mailboxes[0])
    steps = outlook97.drive(emu, keys(server))
    assert outlook97.start(emu).kind == "idle" and not steps
    assert [m for m in emu.messages if "etexch32" not in m] == []
    inbox = kim.special[exstore.SPECIAL.index("Inbox")]
    entry = next(e for e in server.directory.entries if e.props.get(0x3001001E) == "Kim Ellis")
    return kim, inbox.rules, entry.props.get(PR_EMS_AB_PUBLIC_DELEGATES, [])


def _rights(kim):
    """Each of Kim's folders with permissions: its name and the rights each user has."""
    return {f.props.get(0x3001001E): dict(f.permissions) for f in kim.folders.values() if f.permissions}


def _delegated_to(rule):
    """The names an OP_DELEGATE rule delegates to, and its other actions."""
    from windowsharness import exstore

    (action, *rest) = rule[exstore.PR_RULE_ACTIONS].decoded
    assert action["type"] == exstore.OP_DELEGATE
    return [r.get(exstore.PR_DISPLAY_NAME) for r in exstore.forward_recipients(action["data"])], rest


@pytest.mark.timeout(900)
def test_a_delegate_gets_editor_on_the_calendar_and_tasks_and_a_rule_for_meeting_messages():
    """Tools, Options, Delegates, Add "Lee" with Delegate Permissions as they open (Calendar and Tasks Editor, the
    rest None, "Delegate receives copies of meeting-related messages sent to me" ticked) and OK. Kim's Calendar,
    Tasks and Freebusy Data give Lee 0x7B (ReadAny, Create, EditOwned, DeleteOwned, EditAny, DeleteAny); Inbox,
    Contacts, Notes and Journal give Lee 0; Default stays 0. Kim's PR_EMS_AB_PUBLIC_DELEGATES names Lee. The
    Inbox gets one rule, provider "Schedule+ EMS Interface", sequence 0, ST_ENABLED: meeting messages
    (PR_MESSAGE_CLASS with the prefix IPM.Schedule.Meeting) without PidTagDelegatedByRule, unless
    PR_SENSITIVITY is 2 (Private), are delegated (OP_DELEGATE) to Lee. Opened again, the page lists Lee."""
    from windowsharness import exstore

    seen = {}
    kim, rules, delegates = _delegates(lambda server: DELEGATES + _add_delegate("Lee") + [_ok_active] + DELEGATES + [
        _delegates_list(seen, "list"), _ok_active])
    assert delegates == ["/o=Example/ou=Site/cn=Recipients/cn=lee"]
    editor, none = {"lee": 0x7B, "": 0}, {"lee": 0, "": 0}
    assert _rights(kim) == {"Calendar": editor, "Tasks": editor, "Freebusy Data": editor, "Inbox": none,
                            "Contacts": none, "Notes": none, "Journal": none}
    (rule,) = rules
    assert {k: v for k, v in rule.items() if k not in (exstore.PR_RULE_ID, exstore.PR_RULE_CONDITION,
                                                     exstore.PR_RULE_ACTIONS)} == {
        exstore.PR_RULE_SEQUENCE: 0, exstore.PR_RULE_STATE: 1, exstore.PR_RULE_USER_FLAGS: 0,
        exstore.PR_RULE_PROVIDER: "Schedule+ EMS Interface", 0x66830003: 0}
    assert rule[exstore.PR_RULE_CONDITION].decoded == DELEGATE_CONDITION
    assert _delegated_to(rule) == (["Lee Park"], [])
    (recipient,) = exstore.forward_recipients(rule[exstore.PR_RULE_ACTIONS].decoded[0]["data"])
    # What IAddrBook::PrepareRecips gave for the seven properties it asks for: PR_SEARCH_KEY, PR_EMAIL_ADDRESS,
    # PR_ENTRYID, PR_RECIPIENT_TYPE, PR_OBJECT_TYPE, PR_DISPLAY_NAME and PR_ADDRTYPE, with more from the directory
    lee = "/o=Example/ou=Site/cn=Recipients/cn=lee"
    assert recipient == {
        0x0FFF0102: bytes(4) + bytes.fromhex("dca740c8c042101ab4b908002b2fe182") + struct.pack("<II", 1, 0) +
        lee.encode() + b"\0", 0x3001001E: "Lee Park", 0x0FFE0003: 6, 0x39000003: 0, 0x3A20001E: "Lee Park",
        0x3003001E: lee, 0x3002001E: "EX", 0x39FE001E: "lee@example.com", 0x3A710003: 0,
        0x300B0102: b"EX:" + lee.upper().encode() + b"\0", 0x0C150003: 1}
    assert seen["list"] == [b"Lee Park"]


@pytest.mark.timeout(900)
@pytest.mark.parametrize("control", [1110, 1230])
def test_the_delegates_page_s_meeting_options_change_the_rule(control):
    """"Send meeting requests and responses only to my delegates, not to me" (1110) adds OP_DELETE after the
    OP_DELEGATE. Unticking "Delegate receives copies of meeting-related messages sent to me" (1230) in Delegate
    Permissions leaves the Inbox without a delegate rule, though Lee is still a delegate."""
    from windowsharness import exstore

    if control == 1110:
        keys = DELEGATES + _add_delegate("Lee") + [_click_id(1110), _ok_active]
    else:
        keys = DELEGATES + _add_delegate("Lee", _click_id(1230)) + [_ok_active]
    kim, rules, delegates = _delegates(lambda server: keys)
    assert delegates == ["/o=Example/ou=Site/cn=Recipients/cn=lee"]
    if control == 1230:
        assert rules == []
        return
    (rule,) = rules
    names, rest = _delegated_to(rule)
    assert names == ["Lee Park"] and [a["type"] for a in rest] == [exstore.OP_DELETE]


@pytest.mark.timeout(900)
def test_two_delegates_share_one_rule_and_removing_one_rewrites_every_rule():
    """Two delegates, Lee and Sam, are one OP_DELEGATE with both, and both are in PR_EMS_AB_PUBLIC_DELEGATES.
    With an Inbox Assistant rule added on the server, opening the page again, selecting the first delegate,
    Remove and OK: the address book loses that delegate (IABContainer::DeleteEntries), the folders' permissions
    lose them, and the rules are written again with ROWLIST_REPLACE: the delegate rule names only the delegate
    left, and the Inbox Assistant's rule is written back as it was (with a new PR_RULE_ID). The page finds its
    rule by PR_RULE_PROVIDER and an empty PR_RULE_NAME, which the server returns for a rule saved without one."""
    from windowsharness import exstore

    seen = {}

    def keys(server):
        kim = server.store(server.mailboxes[0])
        inbox = kim.special[exstore.SPECIAL.index("Inbox")]

        def two(emu):
            (rule,) = inbox.rules
            seen["two"] = sorted(_delegated_to(rule)[0])
            seen["entry"] = server.directory.entries[0].props.get(PR_EMS_AB_PUBLIC_DELEGATES)
            kim.add_rules(inbox, [{**{k: v for k, v in rule.items() if k != exstore.PR_RULE_ID},
                                   exstore.PR_RULE_PROVIDER: "MSFT:TDX Rules", exstore.PR_RULE_SEQUENCE: 5}])
            seen["ids"] = [r[exstore.PR_RULE_ID] for r in inbox.rules]

        return (DELEGATES + _add_delegate("Lee") + _add_delegate("Sam") + [_ok_active, two] + DELEGATES + [
            _delegates_list(seen, "before"), _select_first, _remove, _delegates_list(seen, "after"), _ok_active])

    kim, rules, delegates = _delegates(keys, others=(LEE, SAM))
    assert seen["two"] == ["Lee Park", "Sam Hill"]
    assert sorted(seen["entry"]) == ["/o=Example/ou=Site/cn=Recipients/cn=lee",
                                     "/o=Example/ou=Site/cn=Recipients/cn=sam"]
    kept = seen["before"][1]
    assert sorted(seen["before"]) == [b"Lee Park", b"Sam Hill"] and seen["after"] == [kept]
    alias = {b"Lee Park": "lee", b"Sam Hill": "sam"}[kept]
    assert delegates == [f"/o=Example/ou=Site/cn=Recipients/cn={alias}"]
    assert _rights(kim)["Calendar"] == {alias: 0x7B, "": 0}
    assert sorted((r[exstore.PR_RULE_PROVIDER], r[exstore.PR_RULE_SEQUENCE]) for r in rules) == [
        ("MSFT:TDX Rules", 5), ("Schedule+ EMS Interface", 0)]
    assert not set(r[exstore.PR_RULE_ID] for r in rules) & set(seen["ids"])
    delegate_rule = next(r for r in rules if r[exstore.PR_RULE_PROVIDER] == "Schedule+ EMS Interface")
    assert _delegated_to(delegate_rule) == ([kept.decode()], [])


def _sheet_page(index):
    """A step: the Properties sheet's page `index`, as PSM_SETCURSEL picks it."""
    from windowsharness import propsheet, user32

    return lambda emu: user32.send(emu, propsheet.sheets(emu)[-1].hwnd, 0x465, index, 0)


@pytest.mark.timeout(900)
@pytest.mark.parametrize("role, rights", [("Reviewer", 0x401), ("Editor", 0x47B), ("Owner", 0x7FB)])
def test_the_properties_of_another_user_s_inbox_follow_the_user_s_role(role, rights):
    """Kim opens Lee's Inbox (File, Open, Exchange Server Folder) and its Properties (File, Folder, Properties).
    As Reviewer or Editor of it, the Exchange extension's only page is Summary, which names the role. As Owner its
    pages are Administration, Form and Permissions, with no Internet News; on Administration only "Initial view
    on folder" is on, so Folder Assistant... stays off for a mailbox folder whoever owns it."""
    seen = {}

    def keys(server):
        lee, inbox = _lees_inbox(server)
        inbox.permissions = {"kim": rights, "": 0}
        steps = OPEN_LEES_INBOX + [ALT, ord("F"), ord("F"), UP, ENTER, _page_titles(seen), _sheet_page(2)]
        if role == "Owner":
            return steps + [_page_enabled("folder assistant", FOLDER_ASSISTANT)(seen),
                            _page_enabled("initial view", 3991)(seen), ESC]
        return steps + [_texts("summary")(seen), ESC]

    _delegates(keys)
    if role == "Owner":
        assert seen["pages"] == ["", "", "Administration", "Form", "Permissions"]
        assert seen["initial view"] and not seen["folder assistant"]
    else:
        assert seen["pages"] == ["", "", "Summary"]
        assert role.encode() in seen["summary"]


def _controls(seen, key, page=False):
    """A step: the active dialog's (or, with `page`, the Properties sheet's page's) title and its controls, as
    seen[key]: {control ID: (text, enabled, visible, check, selection, style)}."""
    from windowsharness import propsheet, user32

    def step(emu):
        windows = user32.windows(emu)
        window = windows[propsheet.sheets(emu)[-1].page_window() if page else user32.GetActiveWindow(emu)]
        seen[key] = (window.text, {
            windows[c].menu: (windows[c].text, bool(user32.IsWindowEnabled(emu, c)),
                              bool(user32.IsWindowVisible(emu, c)), (getattr(windows[c], "control", None) or {}).get("check"),
                              (getattr(windows[c], "control", None) or {}).get("cursel"), windows[c].style)
            for c in window.children})
    return step


@pytest.mark.timeout(900)
def test_the_delegate_summary_message_reaches_the_delegate_and_stays_in_the_outbox():
    """Delegate Permissions' "Automatically send a message to delegate summarizing these permissions" (1231)
    ticked: dlgsetp writes a message to Lee in Kim's Outbox, with PrepareRecips' properties for Lee, and submits
    it. EMSMDB sends Lee's DN in the RecipientRow as AddressPrefixUsed and the rest: it upper-cases the DN's
    letters as it compares them with the server's szDNPrefix and stops at the first that differs, so with
    "/o=Example/…" both ways only "/" is shared and the rest starts "O=Example". The server builds
    "/O=Example/ou=Site/cn=Recipients/cn=lee" back and delivers to Lee. The message has no
    PidTagDeleteAfterSubmit, so it stays in the Outbox, with its copy in Sent Items (PidTagSentMailSvrEID)."""
    from windowsharness import exstore

    seen = {}

    def keys(server):
        def mail(emu):
            for i, alias in enumerate(("kim", "lee")):
                store = server.store(server.mailboxes[i])
                for folder in store.folders.values():
                    for message in folder.messages:
                        if exstore.PR_NORMALIZED_SUBJECT in message.props and "delegate" in str(
                                message.props[exstore.PR_NORMALIZED_SUBJECT]):
                            seen.setdefault((alias, folder.props.get(0x3001001E)), []).append(message)
        return DELEGATES + _add_delegate("Lee", _click_id(1231)) + [_ok_active, mail]

    _delegates(keys)
    assert sorted(seen) == [("kim", "Outbox"), ("kim", "Sent Items"), ("lee", "Inbox")]
    (delivered,) = seen[("lee", "Inbox")]
    assert delivered.props[exstore.PR_NORMALIZED_SUBJECT] == "You have been designated as a delegate for Kim Ellis"
    assert delivered.props[exstore.SENDER["NAME"]] == "Kim Ellis"
    body = delivered.props[0x1000001E]  # PR_BODY
    assert body.startswith("This message was sent automatically by Microsoft Outlook to inform you that you have "
                           "been designated as a delegate. You can now send messages on my behalf.\r\r")
    assert ("\tCalendar:   \tEditor (can read, create, and modify items)\r\tTasks:      \tEditor (can read, create, "
            "and modify items)\r\tInbox:      \tNone\r\tContacts:   \tNone\r\tNotes:      \tNone\r\tJournal:    "
            "\tNone\r") in body
    assert body.endswith("You will also be receiving copies of meeting requests sent to me and will be able to "
                         "respond to them on my behalf.\r\r")
    (recipient,) = delivered.recipients
    assert recipient[exstore.PR_EMAIL_ADDRESS] == "/O=Example/ou=Site/cn=Recipients/cn=lee"
    (outbox,) = seen[("kim", "Outbox")]
    assert outbox.props[0x0E070003] == 8 and 0x0E01000B not in outbox.props  # MSGFLAG_UNSENT, no DeleteAfterSubmit


@pytest.mark.timeout(900)
def test_delegate_permissions_from_the_delegates_page_change_a_folder_s_rights():
    """With Lee a delegate, the page opened again, Lee selected and Permissions...: "Delegate Permissions: Lee
    Park" shows Lee's roles as saved (Calendar and Tasks Editor, the rest None, 1230 ticked, 1231 not). Inbox
    changed to Reviewer and OK twice: Kim's Inbox gives Lee 1 (ReadAny)."""
    seen = {}
    kim, rules, delegates = _delegates(lambda server: DELEGATES + _add_delegate("Lee") + [_ok_active] + DELEGATES + [
        _select_first, (ALT, ord("P")), _controls(seen, "permissions"), (ALT, ord("I")), DOWN, _ok_active,
        _ok_active])
    title, controls = seen["permissions"]
    assert title == b"Delegate Permissions: Lee Park"
    editor, none = b"Editor (can read, create, and modify items)", b"None"
    assert {i: controls[i][0] for i in range(1210, 1216)} == {1210: editor, 1211: editor, 1212: none, 1213: none,
                                                             1214: none, 1215: none}
    assert (controls[1230][3], controls[1231][3]) == (1, 0)
    assert _rights(kim)["Inbox"] == {"lee": 1, "": 0}


@pytest.mark.timeout(900)
def test_a_delegate_s_properties_are_the_address_book_s_details_from_the_server_s_template():
    """Properties... on a delegate is the Exchange address book's details for Lee (IAddrBook::Details): EMSABP
    asks the server for the mail user display template (NspiGetTemplateInfo: TI_TEMPLATE with the help-file flags,
    display type DT_MAILUSER, code page 1252, locale 0x409), and WMSUI32 builds a property sheet from its
    TRowSet, one page per tabbed page control: the template MS-OXOABKT 4.2 gives, General, Organization,
    Phone/Notes, Member Of and E-mail Addresses."""
    seen = {}

    def keys(server):
        def tabs(emu):
            from windowsharness import propsheet

            sheet = propsheet.sheets(emu)[-1]
            seen["tabs"] = [sheet.title(i) for i in range(len(sheet.pages))]
        return DELEGATES + _add_delegate("Lee") + [_ok_active] + DELEGATES + [
            _select_first, (ALT, ord("I")), _controls(seen, "sheet"), tabs, _controls(seen, "general", True), ESC,
            _ok_active]

    _delegates(keys)
    assert seen["sheet"][0] == b"Lee Park"
    assert seen["tabs"] == [b"General", b"Organization", b"Phone/Notes", b"Member Of", b"E-mail Addresses"]
    # Each TRow is a control, numbered from 2000 in the template's order; the edits show Lee's properties from
    # the directory, read-only (ControlFlags without 0x2): Display (PR_DISPLAY_NAME) and Alias (PR_ACCOUNT)
    general = seen["general"][1]
    assert {i: general[i][0] for i in (2000, 2001, 2007, 2008, 2009, 2010)} == {
        2000: b"Name", 2001: b"&First:", 2007: b"Display&:", 2008: b"Lee Park", 2009: b"Al&ias:", 2010: b"lee"}
    assert len(general) == 33 and general[2008][5] & 0x0800  # ES_READONLY


def test_the_mail_user_template_is_encoded_as_ms_oxoabkt_s_example():
    """The server's TRowSet for MS-OXOABKT 4.2's template: Type 1, 0x41 rows, and each control's string after the
    rows, at the offsets the example gives (Row0 "General" at 0x92C, Row1 "Name" at 0x934, Row2 "&First:" at
    0x939)."""
    from windowsharness import exchange

    data = exchange.template_data(exchange.MAIL_USER_TEMPLATE, 1252)
    assert struct.unpack_from("<II", data) == (1, 0x41)
    offsets = [struct.unpack_from("<I", data, 8 + 36 * i + 32)[0] for i in range(3)]
    assert offsets == [0x92C, 0x934, 0x939]
    assert data[0x92C:0x934] == b"General\0" and data[0x939:0x941] == b"&First:\0"


# ----- the server running the rules Outlook 97's components save ---------------------------------------------------
MEETING = {0x001A001E: "IPM.Schedule.Meeting.Request", 0x0037001E: "Planning", 0x1000001E: "Shall we meet?",
           0x0042001E: "Pat Doe", 0x0C1A001E: "Pat Doe", 0x0C1E001E: "SMTP", 0x0C1F001E: "pat@example.com"}
TO_KIM = [{0x3001001E: "Kim Ellis", 0x3002001E: "EX", 0x3003001E: KIM_DN, 0x0C150003: 1}]


def _subjects(server, alias, folder="Inbox"):
    from windowsharness import exstore

    store = server.store(next(m for m in server.mailboxes if m.alias == alias))
    return {m.props.get(exstore.PR_NORMALIZED_SUBJECT, m.props.get(exstore.PR_SUBJECT)): m
            for m in store.special[exstore.SPECIAL.index(folder)].messages}


@pytest.mark.timeout(900)
@pytest.mark.parametrize("only_delegates", [False, True])
def test_the_server_runs_the_delegate_rule(only_delegates):
    """Lee made Kim's delegate on the Delegates page, then mail delivered to Kim while Outlook runs. The server runs
    the delegate rule (MS-OXORULE 3.2.5.1): a meeting request goes to Lee again (OP_DELEGATE) with Kim's
    received-representing properties from the address book and PidTagDelegatedByRule. A Private one, one already
    delegated by a rule and a plain message aren't delegated. With "Send meeting requests and responses only to
    my delegates, not to me", OP_DELETE deletes Kim's copy of the meeting request."""
    from windowsharness import exchange, exstore

    def keys(server):
        def deliver(emu):
            server.deliver("kim", MEETING, TO_KIM)
            server.deliver("kim", {**MEETING, 0x0037001E: "Private", 0x00360003: 2}, TO_KIM)
            server.deliver("kim", {**MEETING, 0x0037001E: "Delegated", exstore.PR_DELEGATED_BY_RULE: True}, TO_KIM)
            server.deliver("kim", {**MEETING, 0x001A001E: "IPM.Note", 0x0037001E: "Note"}, TO_KIM)
            seen.update(kim=_subjects(server, "kim"), lee=_subjects(server, "lee"))
        return DELEGATES + _add_delegate("Lee") + ([_click_id(1110)] if only_delegates else []) + [_ok_active, deliver]

    seen = {}
    _delegates(keys)
    assert sorted(seen["lee"]) == ["Planning"]
    assert sorted(seen["kim"]) == (["Delegated", "Note", "Private"] if only_delegates else
                                   ["Delegated", "Note", "Planning", "Private"])
    copy = seen["lee"]["Planning"].props
    kim = "/o=Example/ou=Site/cn=Recipients/cn=kim"
    assert {t: copy[t] for t in (exchange.PR_RCVD_REPRESENTING_NAME, exchange.PR_RCVD_REPRESENTING_ADDRTYPE,
                                 exchange.PR_RCVD_REPRESENTING_EMAIL_ADDRESS, exchange.PR_RCVD_REPRESENTING_SEARCH_KEY,
                                 exstore.PR_DELEGATED_BY_RULE)} == {
        exchange.PR_RCVD_REPRESENTING_NAME: "Kim Ellis", exchange.PR_RCVD_REPRESENTING_ADDRTYPE: "EX",
        exchange.PR_RCVD_REPRESENTING_EMAIL_ADDRESS: kim,
        exchange.PR_RCVD_REPRESENTING_SEARCH_KEY: b"EX:" + kim.upper().encode() + b"\0",
        exstore.PR_DELEGATED_BY_RULE: True}
    assert copy[exchange.PR_RCVD_REPRESENTING_ENTRYID].endswith(kim.encode() + b"\0")
    assert copy[0x0C1A001E] == "Pat Doe"  # still from Pat
    assert [r[exstore.PR_DISPLAY_NAME] for r in seen["lee"]["Planning"].recipients] == ["Kim Ellis"]


FROM_SAM = {0x0037001E: "Hello", 0x1000001E: "Hi there", 0x0C1A001E: "Sam Hill", 0x0C1E001E: "SMTP",
            0x0C1F001E: "sam@example.com"}  # PR_SUBJECT, PR_BODY and the sender: PR_SENDER_NAME, ADDRTYPE, EMAIL
PR_AUTO_RESPONSE_SUPPRESS = 0x3FDF0003


def _replies(server, alias):
    from windowsharness import exstore

    store = server.store(next(m for m in server.mailboxes if m.alias == alias))
    return [m for m in store.special[exstore.SPECIAL.index("Inbox")].messages
            if m.props.get(0x001A001E, "").startswith("IPM.Note.Rules.")]


@pytest.mark.timeout(900)
def test_the_server_sends_the_out_of_office_assistant_s_autoreply_once_to_each_sender():
    """Out of Office Assistant: "I am currently Out of the Office" and the AutoReply text "I am away", then mail to
    Kim. The server runs the AutoReply rule (OP_OOF_REPLY with ST_KEEP_OOF_HIST, MS-OXORULE 3.2.5.1.1): Lee's
    first message gets a reply, of the template's class IPM.Note.Rules.OofTemplate.Microsoft with its body, from
    Kim; Lee's second gets none. Sam's first has PidTagAutoResponseSuppress 0x10, so no reply is sent, but the
    rule's condition held, so Sam is on the list and Sam's second gets none either. "In the Office", OK, "Out of
    the Office", OK sets PidTagOutOfOfficeState twice, which clears the lists (MS-OXCSTOR 2.2.2.1.2.4): Lee and Sam
    each get a reply."""
    from windowsharness import outlook97

    emu, server = _exchange(rules_wizard=False, others=(LEE, SAM))

    def deliver(emu):
        server.deliver("kim", MAIL)
        server.deliver("kim", {**MAIL, 0x0037001E: "Again"})
        server.deliver("kim", {**FROM_SAM, PR_AUTO_RESPONSE_SUPPRESS: 0x10})
        server.deliver("kim", {**FROM_SAM, 0x0037001E: "Second"})
        seen.append((len(_replies(server, "lee")), len(_replies(server, "sam"))))

    def after(emu):
        server.deliver("kim", {**MAIL, 0x0037001E: "Out"})
        server.deliver("kim", {**FROM_SAM, 0x0037001E: "Out"})

    seen = []
    steps = outlook97.drive(emu, OUT_OF_OFFICE_KEYS + [
        (ALT, ord("O")), (ALT, ord("R")), _typed("I am away"), _click_ok(b"Out of Office Assistant"), deliver,
        *OUT_OF_OFFICE_KEYS, (ALT, ord("I")), _click_ok(b"Out of Office Assistant"),
        *OUT_OF_OFFICE_KEYS, (ALT, ord("O")), _click_ok(b"Out of Office Assistant"), after])
    assert outlook97.start(emu).kind == "idle" and not steps
    assert seen == [(1, 0)]
    lee, sam = _replies(server, "lee"), _replies(server, "sam")
    assert (len(lee), len(sam)) == (2, 1)
    reply = lee[0]
    assert reply.props[0x001A001E] == "IPM.Note.Rules.OofTemplate.Microsoft"
    assert reply.props[0x1000001E] == "I am away" and not reply.props.get(0x67AA000B)  # PR_BODY, PR_ASSOCIATED
    assert (reply.props[0x0C1A001E], reply.props[0x0042001E]) == ("Kim Ellis", "Kim Ellis")  # sender, representing
    assert [(r[0x3001001E], r[0x3003001E], r[0x0C150003]) for r in reply.recipients] == [
        ("Lee Park", "lee@example.com", 1)]


@pytest.mark.timeout(900)
def test_the_server_sends_the_inbox_assistant_s_reply_with_template():
    """Inbox Assistant: "Hello" in Subject, Reply with a template whose subject is "Away" and body "Back soon".
    The server runs OP_REPLY (MS-OXORULE 3.2.5.1): Sam's "Hello" gets a reply from Kim made from the template, of
    the template's class IPM.Note.Rules.ReplyTemplate.Microsoft; a "Hello" with PidTagAutoResponseSuppress 0x20
    gets none, nor does mail with another subject. A rule whose template has gone makes a deferred error message
    with "Error retrieving the reply template" (0x0A) and gets ST_ERROR."""
    from windowsharness import exstore, outlook97

    emu, server = _exchange(rules_wizard=False, others=(SAM,))
    emu.message_answers = {"save changes": 6}  # IDYES
    kim = server.store(server.mailboxes[0])
    inbox = kim.special[exstore.SPECIAL.index("Inbox")]

    def deliver(emu):
        server.deliver("kim", FROM_SAM)
        server.deliver("kim", {**FROM_SAM, PR_AUTO_RESPONSE_SUPPRESS: 0x20})
        server.deliver("kim", {**FROM_SAM, 0x0037001E: "Other"})

    steps = outlook97.drive(emu, INBOX_ASSISTANT_KEYS + [
        (ALT, ord("A")), (ALT, ord("J")), _typed("Hello"), (ALT, ord("P")), (ALT, ord("M")), (ALT, ord("J")),
        _typed("Away"), 0x09, _typed("Back soon"), ESC, _click_ok(b"Edit Rule"), _click_ok(b"Inbox Assistant"),
        deliver])
    assert outlook97.start(emu).kind == "idle" and not steps
    (reply,) = _replies(server, "sam")
    assert reply.props[0x001A001E] == "IPM.Note.Rules.ReplyTemplate.Microsoft"
    assert (reply.props[0x0E1D001E], reply.props[0x1000001E]) == ("Away", "Back soon\r\n")  # PR_NORMALIZED_SUBJECT
    assert reply.props[0x0C1A001E] == "Kim Ellis"
    assert [r[0x3003001E] for r in reply.recipients] == ["sam@example.com"]

    (template,) = [m for m in inbox.messages if m.props.get(0x67AA000B)]
    inbox.messages.remove(template)
    server.deliver("kim", FROM_SAM)
    assert len(_replies(server, "sam")) == 1
    (error,) = [m for m in _deferred_action_folder(server).messages
                if m.props[0x001A001E] == "IPC.Microsoft Exchange 4.0.Deferred Error"]
    assert (error.props[exstore.PR_RULE_ERROR], error.props[exstore.PR_RULE_ACTION_TYPE]) == (0x0A, exstore.OP_REPLY)
    (rule,) = inbox.rules
    assert rule[exstore.PR_RULE_STATE] & exstore.ST_ERROR


def _as_active_user(server, alias, props):
    """`props` with PR_ACTIVE_USER_ENTRYID (`0x66520102`), the property the moderated folder's rules test, set to
    mailbox `alias`'s entry ID. The tests set it: Outlook 97 doesn't send it when it posts in a folder, and no document
    says the server sets it. Without it, what the rules do is undefined (MS-OXCDATA 2.12.9.1)."""
    mailbox = next(m for m in server.mailboxes if m.alias == alias)
    return {**props, 0x66520102: server.sender(mailbox)["ENTRYID"]}


def _post_to_projects(server, alias, props):
    """`alias` sends `props` to the Projects public folder, from the mailbox (its PidTagSender* as the server's
    transport sets them)."""
    from windowsharness import exstore

    mailbox = next(m for m in server.mailboxes if m.alias == alias)
    sender = server.sender(mailbox)
    props = {**props, **{exstore.SENDER[k]: v for k, v in sender.items()}}
    dn = server.directory.recipients + "/cn=Projects"
    return server.send(mailbox, props, [{0x3001001E: "Projects", 0x3002001E: "EX", 0x3003001E: dn, 0x0C150003: 1}])


@pytest.mark.timeout(900)
def test_the_server_runs_the_folder_assistant_s_return_to_sender_rule():
    """Folder Assistant on the Projects public folder: "Hello" in Subject, Return to Sender. The rule is OP_BOUNCE
    with BounceCode 0x26 ("The message delivery was denied for other reasons", MS-OXORULE 2.2.5.1.2.5). Mail from
    Sam to the folder: "Hello" doesn't stay in the folder, and Sam gets a non-delivery report in the form MAPI32's
    own have (REPORT.IPM.Note.NDR, "Undeliverable: Hello", from System Administrator) whose one recipient row is
    the folder, with the bounce code's meaning as PR_REPORT_TEXT, and the message embedded as an attachment.
    "Other" stays."""
    from windowsharness import exchange, exstore

    def post(seen):
        def step(emu):
            _post_to_projects(seen["server"], "sam", {0x0037001E: "Hello"})
            _post_to_projects(seen["server"], "sam", {0x0037001E: "Other"})
        return step
    post.wants_seen = True
    projects, server, seen = _public(exstore.RIGHTS_OWNER, PROJECTS_PROPERTIES + [
        _second_page, _page_button(FOLDER_ASSISTANT), (ALT, ord("A")), (ALT, ord("J")), _typed("Hello"),
        (ALT, ord("E")), ENTER, _click_ok(b"Folder Assistant"), post], others=(SAM,))
    (rule,) = projects.rules
    (bounce,) = [a for a in rule[exstore.PR_RULE_ACTIONS].decoded if a["type"] == exstore.OP_BOUNCE]
    assert bounce["data"] == struct.pack("<I", 0x26)
    assert [m.props.get(0x0037001E) for m in projects.messages] == ["Other"]
    (report,) = [m for m in server.store(server.mailboxes[1]).special[exstore.SPECIAL.index("Inbox")].messages]
    assert report.props[0x001A001E] == "REPORT.IPM.Note.NDR"
    assert (report.props[0x0037001E], report.props[exchange.PR_ORIGINAL_SUBJECT]) == ("Undeliverable: Hello", "Hello")
    assert (report.props[0x0C1A001E], report.props[0x0042001E]) == ("System Administrator",) * 2
    assert report.props[0x0C190102] == exchange.one_off_entry_id("System Administrator", "SYSTEM",
                                                                  "System Administrator")
    assert report.props[exchange.PR_RCVD_REPRESENTING_NAME] == "Sam Hill"
    (row,) = report.recipients
    assert (row[0x3001001E], row[exchange.PR_REPORT_TEXT]) == (
        "Projects", "The message delivery was denied for other reasons.")
    assert (row[exchange.PR_NDR_REASON_CODE], row[exchange.PR_NDR_DIAG_CODE]) == (0, -1)
    (attachment,) = report.attachments  # the message, embedded (afEmbeddedMessage)
    assert (attachment.props[0x37050003], attachment.props[0x3704001E]) == (5, "Hello")
    assert attachment.embedded.props[0x0037001E] == "Hello"


@pytest.mark.timeout(900)
def test_outlook_opens_the_server_s_non_delivery_report():
    """Kim sends Sam "Hello" and the server returns it (OP_BOUNCE's report, ExchangeServer.bounce). Kim opens the
    report (Home, Enter): Outlook's report form, "Undeliverable: Hello - Report", from System Administrator, with
    the text Outlook writes for a non-delivery report: the original subject and Sam as the recipient not reached.
    The message as sent has PidTagSubjectPrefix and PidTagNormalizedSubject, not PidTagSubject; the server joins
    them (MS-OXCMSG 2.2.1.46). Opening the report reads its attachment table, whose rows need PidTagMid, and shows
    the embedded message's icon through OLE's data cache and embedding helper."""
    from windowsharness import exstore, outlook97, user32

    emu, server = _exchange(rules_wizard=False, others=(SAM,))
    kim, sam = server.mailboxes
    seen = {}

    def bounce(emu):
        (message,) = server.store(sam).special[exstore.SPECIAL.index("Inbox")].messages
        seen["sent"] = dict(message.props)
        server.bounce(server.sender(sam), message, 0x26)
        return _notified(server)

    def look(emu):
        windows, active = user32.windows(emu), user32.GetActiveWindow(emu)
        seen["title"] = windows[active].text
        texts = []

        def walk(h):
            for child in windows[h].children:
                texts.append(user32.window_text(emu, child))
                walk(child)
        walk(active)
        seen["texts"] = texts

    steps = outlook97.drive(emu, [(CTRL, ord("N")), _typed("sam"), TAB, TAB, _typed("Hello"), TAB,
                                  _typed("Hi there"), (ALT, ord("S")), bounce, HOME, ENTER, look])
    assert outlook97.start(emu).kind == "idle" and not steps and not emu.messages
    assert 0x0037001E not in seen["sent"] and seen["sent"][0x0E1D001E] == "Hello"
    assert seen["title"].startswith(b"Undeliverable: Hello - Report")
    assert b"System Administrator" in seen["texts"]
    (body,) = [t for t in seen["texts"] if t.startswith(b"Your message did not reach")]
    assert b"Subject:\tHello\r\n" in body
    assert b"The following recipient(s) could not be reached:\r\n\r\n      Sam Hill on " in body


@pytest.mark.timeout(900)
def test_outlook_opens_a_message_with_an_embedded_message():
    """Mail for Kim holding one of Kim's sent messages as an attachment (PidTagAttachMethod 5, afEmbeddedMessage).
    Opening it reads the attachment table, whose rows need PidTagMid, then opens the attachment (RopOpenAttachment)
    and the message in it (RopOpenEmbeddedMessage) to show its icon. That goes through OLE: the icon and label as a
    metafile picture, a data cache saved to the attachment's storage, and an embedding helper, which Outlook asks
    for IRunnableObject. The note opens with no error."""
    from windowsharness import exstore, outlook97, user32

    emu, server = _exchange(rules_wizard=False, others=(SAM,))
    kim = server.mailboxes[0]
    seen = {}

    def deliver(emu):
        store = server.store(kim)
        me = server.sender(kim)
        props = {0x001A001E: "IPM.Note", 0x0037001E: "Hello", 0x1000001E: "Hi there"}
        for key, value in me.items():
            props[exstore.SENDER[key]] = props[exstore.SENT_REPRESENTING[key]] = value
        sent = store.add_message(store.special[exstore.SPECIAL.index("Sent Items")], props)
        attachment = exstore.Attachment(0, sent, {exstore.PR_ATTACH_METHOD: exstore.ATTACH_EMBEDDED_MSG,
                                                  0x3704001E: "Hello", exstore.PR_RENDERING_POSITION: 0},
                                        embedded=sent)
        server.deliver("kim", {**props, 0x0037001E: "With attachment"}, [], [attachment])

    def look(emu):
        seen["title"] = user32.windows(emu)[user32.GetActiveWindow(emu)].text

    steps = outlook97.drive(emu, [outlook97.started_up(), deliver, HOME, ENTER, look])
    assert outlook97.start(emu).kind == "idle" and not steps and not emu.messages
    assert seen["title"].startswith(b"With attachment - Message")
    rops = [rop for alias, rop in server.rops if alias == "kim"]
    assert 0x22 in rops and 0x46 in rops


@pytest.mark.timeout(900)
def test_the_server_runs_the_moderated_folder_s_rules():
    """Moderated Folder... on Projects: forward new items to Kim, Standard Response, Kim as moderator. Mail to the
    folder from Sam fails "Sent by a moderator": the server forwards it to Kim (OP_FORWARD), replies to Sam with
    the reply template (OP_REPLY), on behalf of the folder and with no actual sender, and deletes it (OP_DELETE).
    Mail from Kim passes, so it stays in the folder with PR_INTERNET_APPROVED (`0x1030001E`) set to the forward
    address's SMTP address, Kim's (OP_TAG). Each post carries the sender's PR_ACTIVE_USER_ENTRYID, set by the test
    (`_as_active_user`); with it, what the rules do is MS-OXORULE 3.2.5.1's for each action."""
    from windowsharness import exstore

    def post(seen):
        def step(emu):
            server = seen["server"]
            _post_to_projects(server, "sam", _as_active_user(server, "sam", {0x0037001E: "From Sam"}))
            _post_to_projects(server, "kim", _as_active_user(server, "kim", {0x0037001E: "From Kim"}))
        return step
    post.wants_seen = True
    projects, server, seen = _public(exstore.RIGHTS_OWNER, PROJECTS_PROPERTIES + [
        _second_page, _page_button(MODERATED_FOLDER), (ALT, ord("S")), (ALT, ord("O")),
        *_pick(b"Forward new items to"), (ALT, ord("N")), (ALT, ord("D")), *_pick(b"Select additional moderators"),
        _click_ok(b"Moderated Folder"), post], others=(SAM,))
    posts = [m for m in projects.messages if not m.props.get(0x67AA000B)]
    assert [(m.props[0x0037001E], m.props.get(0x1030001E)) for m in posts] == [("From Kim", "kim@example.com")]
    assert "From Sam" in _subjects(server, "kim")
    (reply,) = _replies(server, "sam")
    assert reply.props[0x001A001E] == "IPM.Note.Rules.ReplyTemplate.Microsoft"
    # From a public folder: the folder as represented sender, and no actual sender (MS-OXOMSG 3.3.5.1.3.2)
    assert reply.props[0x0042001E] == "Projects" and 0x0C1A001E not in reply.props


@pytest.mark.timeout(900)
def test_a_distribution_list_moderates_a_folder_by_its_membership():
    """Moderated Folder... on Projects: forward new items to Sam, and the distribution list Moderators, whose one
    member is Lee, as the moderator. EMSUIX32 tests "Sent by a moderator" with RELOP_MEMBER_OF_DL (`0x64`)
    against the list's entry ID, as it does for a moderator whose PR_OBJECT_TYPE is MAPI_DISTLIST (8). The server
    answers it from the list's PidTagAddressBookMember (MS-OXCDATA 2.12.5.1): Lee's post stays, and Sam's is
    forwarded to Sam and deleted. OP_TAG sets PR_INTERNET_APPROVED to the forward address's SMTP address
    (sam@example.com), not a moderator's. Each post carries the sender's PR_ACTIVE_USER_ENTRYID, set by the test
    (`_as_active_user`)."""
    from windowsharness import exchange, exstore

    def moderators(seen):
        def step(emu):
            server = seen["server"]
            lee = next(m for m in server.mailboxes if m.alias == "lee")
            seen["list"] = server.directory.add_distribution_list("moderators", "Moderators", [lee])
        return step
    moderators.wants_seen = True

    def post(seen):
        def step(emu):
            server = seen["server"]
            _post_to_projects(server, "sam", _as_active_user(server, "sam", {0x0037001E: "From Sam"}))
            _post_to_projects(server, "lee", _as_active_user(server, "lee", {0x0037001E: "From Lee"}))
        return step
    post.wants_seen = True
    projects, server, seen = _public(exstore.RIGHTS_OWNER, [moderators] + PROJECTS_PROPERTIES + [
        _second_page, _page_button(MODERATED_FOLDER), (ALT, ord("S")), (ALT, ord("O")),
        *_pick(b"Forward new items to", "Sam"), (ALT, ord("N")), (ALT, ord("D")),
        *_pick(b"Select additional moderators", "Moderators"), _click_ok(b"Moderated Folder"), post],
        others=(SAM, LEE))
    entry_id = seen["list"].props[exchange.PR_ENTRYID]
    (approve,) = [r for r in projects.rules if r[exstore.PR_RULE_SEQUENCE] == 2]
    # "Sent by a moderator": RES_OR of one RES_PROPERTY on PR_ACTIVE_USER_ENTRYID (0x66520102) per moderator
    assert approve[exstore.PR_RULE_CONDITION].decoded == {"rt": exstore.RES_OR, "list": [
        {"rt": exstore.RES_PROPERTY, "op": exstore.RELOP_MEMBER_OF_DL, "tag": 0x66520102,
         "prop": (0x0FFF0102, entry_id)}]}
    posts = [m for m in projects.messages if not m.props.get(0x67AA000B)]
    assert [(m.props[0x0037001E], m.props.get(0x1030001E)) for m in posts] == [("From Lee", "sam@example.com")]
    assert "From Sam" in _subjects(server, "sam")


def _outlook_as(server, alias, minutes=0):
    """Another Outlook 97 process on the same server: a new emulator whose profile's Exchange service is for
    mailbox `alias`, on a machine whose clock is `minutes` past the time every machine starts at."""
    from windowsharness import clock, exchange, outlook97, realmapi

    emu = outlook97.emulator(profile=None, real_mapi=True)
    clock.advance_to(emu, clock.now(emu) + minutes * 60 * 1_000_000)
    outlook97.install_exchange_client(emu)
    exchange.install(emu, server)
    realmapi.initialize(emu)
    realmapi.create_empty_profile(emu, "Outlook")
    realmapi.add_exchange(emu, "Outlook", "EXCHANGE1", alias)
    realmapi.uninitialize(emu)
    return emu


def _active_form(seen, key):
    """A step: the active window's title and its controls' texts, as seen[key]."""
    from windowsharness import user32

    def step(emu):
        windows, active = user32.windows(emu), user32.GetActiveWindow(emu)
        texts = []

        def walk(h):
            for child in windows[h].children:
                texts.append(user32.window_text(emu, child))
                walk(child)
        walk(active)
        seen[key] = (windows[active].text, texts)
    return step


@pytest.mark.timeout(2400)
def test_outlook_sends_a_meeting_request_that_the_delegate_rule_copies_and_both_open():
    """Kim adds Lee on the Delegates page. Sam's Outlook sends Kim a meeting request (Ctrl+Shift+Q, "kim",
    "Planning", Alt+S). Building it, Outlook reads Windows' time zones from the registry, makes the meeting's
    PidLidGlobalObjectId from the appointment's PidTagSearchKey (which the server gives every message, MS-OXCMSG
    2.2.1.1) and asks for properties as PtypUnspecified, answered with FlaggedPropertyValueWithType (MS-OXCDATA
    2.11.6). Kim gets it; the delegate rule sends Lee a copy with Kim as received representing. The copies carry
    named properties, with the IDs of the server's private database, which all three mailboxes are in. Kim and Lee
    each open theirs (Home, Enter): Outlook's meeting form, "Planning - Meeting", organizer Sam Hill."""
    from windowsharness import exchange, outlook97

    emu, server = _exchange(rules_wizard=False, others=(LEE, SAM))
    steps = outlook97.drive(emu, DELEGATES + _add_delegate("Lee") + [_ok_active])
    assert outlook97.start(emu).kind == "idle" and not steps

    sam = _outlook_as(server, "sam")
    steps = outlook97.drive(sam, [(CTRL, 0x10, ord("Q")), _typed("kim"), TAB, _typed("Planning"),
                                  (ALT, ord("S"))])
    assert outlook97.start(sam).kind == "idle" and not steps and not sam.messages
    kim_copy, lee_copy = _subjects(server, "kim")["Planning"], _subjects(server, "lee")["Planning"]
    assert kim_copy.props[0x001A001E] == lee_copy.props[0x001A001E] == "IPM.Schedule.Meeting.Request"
    assert lee_copy.props[exchange.PR_RCVD_REPRESENTING_NAME] == "Kim Ellis"
    assert [r[0x3001001E] for r in lee_copy.recipients] == ["Kim Ellis"]

    seen = {}
    for alias in ("kim", "lee"):
        reader = _outlook_as(server, alias)
        steps = outlook97.drive(reader, [HOME, ENTER, _active_form(seen, alias)])
        assert outlook97.start(reader).kind == "idle" and not steps and not reader.messages
        title, texts = seen[alias]
        assert title.startswith(b"Planning - Meeting")
        assert texts[texts.index(b"Organizer:") + 1] == b"Sam Hill"


def test_set_receive_folder_follows_ms_oxcstor():
    """RopSetReceiveFolder (MS-OXCSTOR 3.2.5.3) on a session's mailbox logon: a class gets a receive folder, which
    RopGetReceiveFolder then gives for it and its subclasses; FolderId 0 removes the row. "IPM" and "Report.IPM"
    are refused (0x80070005), as is a class with adjacent periods (0x80070057), the empty class with FolderId 0
    (0x80004005), and any class on a public folders logon (0x80040102)."""
    import struct

    from windowsharness import exstore

    _emu, server = _exchange(rules_wizard=False)
    session = exstore.Session(server, server.mailboxes[0])
    store = server.store(server.mailboxes[0])
    session.logons[0] = exstore.Logon(store, 0)
    session.logons[1] = exstore.Logon(server.public_store(), 1)
    outbox = store.special[exstore.SPECIAL.index("Outbox")].fid

    def call(rop, body):
        buffer = bytes([rop]) + body
        reply = session.execute(struct.pack("<H", len(buffer) + 2) + buffer + struct.pack("<I", 0))
        return reply[2:]

    def set_class(logon, fid, name):
        return struct.unpack_from("<I", call(0x26, bytes([logon, 0]) + struct.pack("<Q", fid) + name + b"\0"), 2)[0]

    def get_class(name):
        reply = call(0x27, bytes([0, 0]) + name + b"\0")
        return struct.unpack_from("<IQ", reply, 2) + (reply[14:].split(b"\0")[0],)

    assert set_class(0, outbox, b"IPM.Schedule.Meeting") == 0
    inbox = store.receive["ipm"]
    assert get_class(b"IPM.Schedule.Meeting.Request") == (0, outbox, b"ipm.schedule.meeting")
    assert set_class(0, 0, b"IPM.Schedule.Meeting") == 0
    assert get_class(b"IPM.Schedule.Meeting.Request") == (0, inbox, b"ipm")
    assert [set_class(0, outbox, c) for c in (b"IPM", b"report.ipm", b"IPM..Note", b"")] == [
        0x80070005, 0x80070005, 0x80070057, 0]
    assert set_class(0, 0, b"") == 0x80004005
    assert set_class(1, outbox, b"IPM.Note") == 0x80040102


def test_an_id_becomes_its_long_term_id_and_back():
    """RopLongTermIdFromId gives an ID's LongTermID, the store's REPLGUID, the ID's 48-bit counter and 2 bytes of padding,
    whether or not there is such an object, and 0x8004010F for a replica ID the store doesn't know (MS-OXCSTOR 3.2.5.8);
    RopIdFromLongTermId gives the ID back."""
    import struct

    from windowsharness import exstore

    _emu, server = _exchange(rules_wizard=False)
    session = exstore.Session(server, server.mailboxes[0])
    store = server.store(server.mailboxes[0])
    logon = session.objects[1] = exstore.Logon(store, 0)
    session.logons[0] = logon

    def call(rop, body):
        buffer = bytes([rop, 0, 0]) + body
        return session.execute(struct.pack("<H", len(buffer) + 2) + buffer + struct.pack("<I", 1))[2:-4]
    for ident in (store.folders[store.receive["ipm"]].fid, 0x0000123456780001):
        reply = call(0x43, struct.pack("<Q", ident))
        assert reply == b"\x43\0" + bytes(4) + store.repl_guid + struct.pack("<Q", ident)[2:] + b"\0\0"
        assert call(0x44, reply[6:]) == b"\x44\0" + bytes(4) + struct.pack("<Q", ident)
    assert call(0x43, struct.pack("<Q", 0x4001)) == b"\x43\0" + struct.pack("<I", 0x8004010F)


def test_a_rules_table_can_keep_the_rows_it_had_when_it_was_opened():
    """ExchangeServer.rules_tables_keep_rows, which no document decides for Exchange 5.5. By default a rule removed with
    RopModifyRules leaves an open rules table at once (MS-OXCTABL 3.1.1), so a client that seeks to row 0, 1, 2... from the
    beginning, and removes each rule it read, passes over every other one, as Outlook 98 does. With the option the table has the rows of its opening until it is closed, for RopQueryRows, RopSeekRow and
    RopQueryPosition, and a table opened after the removal hasn't the removed rows."""
    import struct

    from windowsharness import exstore

    def names_read(keep):
        _emu, server = _exchange(rules_wizard=False)
        server.rules_tables_keep_rows = keep
        session = exstore.Session(server, server.mailboxes[0])
        store = server.store(server.mailboxes[0])
        session.logons[0] = exstore.Logon(store, 0)
        inbox = store.special[exstore.SPECIAL.index("Inbox")]
        store.add_rules(inbox, [{exstore.PR_RULE_NAME: f"r{i}"} for i in range(4)])
        ids = {rule[exstore.PR_RULE_NAME]: rule[exstore.PR_RULE_ID] for rule in inbox.rules}
        folder, session.next_handle = session.next_handle, session.next_handle + 1
        session.objects[folder] = inbox

        def call(buffer, *handles):
            reply = session.execute(struct.pack("<H", len(buffer) + 2) + buffer + struct.pack(f"<{len(handles)}I", *handles))
            return reply[2:]

        def opened():  # RopGetRulesTable, RopSetColumns PR_RULE_NAME
            reply = call(b"\x3f\0\0\x01\0", folder, 0xFFFFFFFF)
            table = struct.unpack("<I", reply[-4:])[0]
            call(b"\x12\0\0\0" + struct.pack("<HI", 1, exstore.PR_RULE_NAME), table)
            return table

        def read(table, index):  # RopSeekRow from the beginning, and RopQueryRows, one row
            call(b"\x18\0\0\0" + struct.pack("<i", index) + b"\0", table)
            reply = call(b"\x15\0\0\0\x01\x01\0", table)
            return reply[10:-4].split(b"\0")[0].decode() if struct.unpack_from("<H", reply, 7)[0] else None

        def position(table):  # RopQueryPosition: the cursor's row, and the number of rows
            return struct.unpack_from("<II", call(b"\x17\0\0", table), 6)
        table, seen = opened(), []
        while (name := read(table, len(seen))) is not None:
            seen.append(name)
            removal = struct.pack("<BHI", 4, 1, exstore.PR_RULE_ID) + struct.pack("<Q", ids[name])
            assert struct.unpack_from("<I", call(b"\x41\0\0\0\x01\0" + removal, folder), 2)[0] == 0
        at_end = position(table)
        after = opened()
        return seen, at_end, read(table, 1), position(after)[1], [rule[exstore.PR_RULE_NAME] for rule in inbox.rules]

    assert names_read(False) == (["r0", "r2"], (2, 2), "r3", 2, ["r1", "r3"])
    assert names_read(True) == (["r0", "r1", "r2", "r3"], (4, 4), "r1", 0, [])


def test_table_bookmarks_follow_ms_oxctabl():
    """RopCreateBookmark marks the row at the cursor (MS-OXCTABL 3.2.5.12); RopSeekRowBookmark moves from it as
    RopSeekRow moves from an origin (3.2.5.10), saying when it sought less than asked; RopFreeBookmark frees it, and
    using it again is ecInvalidBookmark (3.2.5.15), as is a bookmark a restriction freed (3.2.5.12). When the marked
    row is deleted, RowNoLongerVisible is TRUE and the seek starts from the next row."""
    import struct

    from windowsharness import exstore

    _emu, server = _exchange(rules_wizard=False)
    session = exstore.Session(server, server.mailboxes[0])
    store = server.store(server.mailboxes[0])
    session.logons[0] = exstore.Logon(store, 0)
    inbox = store.special[exstore.SPECIAL.index("Inbox")]
    messages = [store.add_message(inbox, {exstore.PR_SUBJECT: f"m{i}"}) for i in range(4)]
    handle = session.next_handle
    session.objects[handle] = exstore.Table("contents", inbox)
    session.next_handle += 1

    def call(rop, body=b""):
        buffer = bytes([rop, 0, 0]) + body
        reply = session.execute(struct.pack("<H", len(buffer) + 2) + buffer + struct.pack("<I", handle))
        return reply[2:]

    def status(reply):
        return struct.unpack_from("<I", reply, 2)[0]

    def seek(rop, count):  # RopSeekRow from the beginning
        return call(0x18, bytes([0]) + struct.pack("<i", count) + b"\1")

    def from_bookmark(mark, count):
        reply = call(0x19, struct.pack("<H", len(mark)) + mark + struct.pack("<i", count) + b"\1")
        return status(reply), reply[6:8], struct.unpack_from("<i", reply, 8)[0] if not status(reply) else None

    def position():
        return struct.unpack_from("<I", call(0x17), 6)[0]

    seek(0x18, 2)
    reply = call(0x1B)
    assert status(reply) == 0
    mark = reply[8:8 + struct.unpack_from("<H", reply, 6)[0]]
    seek(0x18, 0)
    assert from_bookmark(mark, 1) == (0, b"\0\0", 1) and position() == 3
    assert from_bookmark(mark, 5) == (0, b"\0\1", 2) and position() == 4
    assert from_bookmark(mark, -1) == (0, b"\0\0", -1) and position() == 1
    inbox.messages.remove(messages[2])
    assert from_bookmark(mark, 0) == (0, b"\1\0", 0) and position() == 2  # the row after the deleted one
    assert status(call(0x89, struct.pack("<H", len(mark)) + mark)) == 0
    assert status(call(0x89, struct.pack("<H", len(mark)) + mark)) == exstore.ecInvalidBookmark
    assert from_bookmark(mark, 0)[0] == exstore.ecInvalidBookmark
    mark = call(0x1B)[8:12]
    call(0x14, bytes([0]) + struct.pack("<H", 0))  # RopRestrict, no restriction: the bookmarks go
    assert from_bookmark(mark, 0)[0] == exstore.ecInvalidBookmark


def test_a_multivalue_instance_column_gives_a_row_per_value():
    """A column whose tag has the MultivalueInstance bit (0x2000) expands each row into one row per value of that
    multivalued property, holding the single value as the single-valued type, with the other columns repeated
    (MS-OXCTABL 3.2.5.1, MS-OXCDATA 2.11.1.3). Each instance has the same PidTagInstID and its own
    PidTagInstanceNum (MS-OXCTABL 2.2.1.1-2). A row without the property stays one row, without it."""
    import struct

    from windowsharness import exstore

    _emu, server = _exchange(rules_wizard=False)
    session = exstore.Session(server, server.mailboxes[0])
    store = server.store(server.mailboxes[0])
    session.logons[0] = exstore.Logon(store, 0)
    contacts = store.special[exstore.SPECIAL.index("Inbox")]
    first = store.add_message(contacts, {exstore.PR_SUBJECT: "two", 0x80081003: [0, 2]})
    store.add_message(contacts, {exstore.PR_SUBJECT: "none"})
    table = exstore.Table("contents", contacts, columns=[exstore.PR_INST_ID, exstore.PR_INSTANCE_NUM, 0x80083003])
    rows = session.table_rows(table)
    assert [(r.get(exstore.PR_INST_ID), r[exstore.PR_INSTANCE_NUM], r.get(0x80083003)) for r in rows] == [
        (first.mid, 0, 0), (first.mid, 1, 2), (rows[2][exstore.PR_INST_ID], 0, None)]
    out = exstore.Out()
    exstore.write_row(out, rows[1], [0x80083003])
    assert bytes(out.data) == b"\0" + struct.pack("<i", 2)  # a StandardPropertyRow holding one PtypInteger32


def _publish_delegates(server, alias, delegates, dont_mail):
    """The mailbox's free/busy message in the public folders, as MS-OXOPFFB 2.2.1 describes it: class "IPM.Post", in
    the site's folder under SCHEDULE+ FREE BUSY, subject "USER-" and the address from "/cn" in upper case, with the
    delegate information properties of 2.2.1.3 (MS-OXODLGT 2.2.2.2): the delegates' names and Permanent Entry
    IDs, PidTagScheduleInfoDelegatorWantsCopy TRUE and PidTagScheduleInfoDontMailDelegates `dont_mail`."""
    from windowsharness import exchange, exstore

    mailbox = next(m for m in server.mailboxes if m.alias == alias)
    dn = server.dn(mailbox)
    public = server.public_store()
    people = [next(m for m in server.mailboxes if m.alias == d) for d in delegates]
    props = {exstore.PR_MESSAGE_CLASS: "IPM.Post", exstore.PR_SUBJECT_PREFIX: "",
             exstore.PR_NORMALIZED_SUBJECT: "USER-" + dn[dn.lower().index("/cn"):].upper(),
             0x68410003: 0, 0x6842000B: True, 0x6843000B: dont_mail,
             0x6844101E: [m.display_name for m in people],
             0x68451102: [exchange.permanent_entry_id(0, server.dn(m)) for m in people]}
    public.add_message(public.special[7], props)


@pytest.mark.timeout(1500)
@pytest.mark.parametrize("dont_mail", [True, False])
def test_outlook_mails_the_delegates_in_the_recipient_s_free_busy_unless_told_not_to(dont_mail):
    """Sending a meeting request, Outlook 97 checks the address type it holds for the sender (OUTLLIB
    0x6E073C23). With "EX" it leaves delegates to the recipient's server; the run makes the check fail as it
    would for another address type. Outlook then reads each recipient's free/busy message in the public folders
    (MS-OXOPFFB 3.1.4.1.2: SCHEDULE+ FREE BUSY, the site's folder, the subject "USER-/CN=RECIPIENTS/CN=KIM") for
    its delegate information (MS-OXODLGT 2.2.2.2). Kim's lists Lee. With PidTagScheduleInfoDontMailDelegates
    TRUE, which MS-OXODLGT has every client set, Outlook sends nothing more. With FALSE it sends Lee a copy of the
    request itself: to Lee, with Kim as received representing (PR_RCVD_REPRESENTING_NAME, _ENTRYID, _SEARCH_KEY;
    Outlook sets _ADDRTYPE and _EMAIL_ADDRESS too, but EMSMDB32 doesn't send those to the server) and
    PR_DELETE_AFTER_SUBMIT. EMSMDB32 adds PidTagSentMailSvrEID, so the copy also lands in Sam's Sent Items before
    the Outbox one is deleted (MS-OXOMSG 3.3.5.1.3). Kim has no delegate rule here, so Lee gets only Outlook's
    copy."""
    from unicorn import UC_HOOK_CODE
    from unicorn.x86_const import UC_X86_REG_ECX

    from windowsharness import exchange, outlook97

    _emu, server = _exchange(rules_wizard=False, others=(LEE, SAM))
    _publish_delegates(server, "kim", ["lee"], dont_mail)
    sam = _outlook_as(server, "sam")
    checked = []

    def not_ex(uc, address, size, data):  # [ebp-0x30] = (the sender's address type == "EX"), from ECX
        checked.append(uc.reg_read(UC_X86_REG_ECX))
        uc.reg_write(UC_X86_REG_ECX, 0)
    sam.uc.hook_add(UC_HOOK_CODE, not_ex, None, 0x6E073D3A, 0x6E073D3A)
    steps = outlook97.drive(sam, [(CTRL, 0x10, ord("Q")), _typed("kim"), TAB, _typed("Planning"),
                                  (ALT, ord("S"))])
    assert outlook97.start(sam).kind == "idle" and not steps and not sam.messages
    assert checked == [1]  # Sam is EX
    assert [m.props[0x001A001E] for m in _subjects_all(server, "kim")] == ["IPM.Schedule.Meeting.Request"]
    lee, sent = _subjects_all(server, "lee"), _subjects_all(server, "sam", "Sent Items")
    if dont_mail:
        assert lee == [] and len(sent) == 1
        return
    (copy,) = lee
    assert copy.props[0x001A001E] == "IPM.Schedule.Meeting.Request"
    assert [r[0x3001001E] for r in copy.recipients] == ["Lee Park"]
    assert (copy.props[0x0042001E], copy.props[exchange.PR_RCVD_REPRESENTING_NAME]) == ("Sam Hill", "Kim Ellis")
    kim_dn = server.dn(server.mailboxes[0])
    assert copy.props[0x00430102] == exchange.permanent_entry_id(0, kim_dn)
    assert copy.props[0x00520102] == b"EX:" + kim_dn.upper().encode() + b"\0"
    # Outlook also sets PR_RCVD_REPRESENTING_ADDRTYPE and _EMAIL_ADDRESS ("EX" and Kim's DN); EMSMDB32 doesn't
    # send them to the server
    assert {t >> 16 for t in copy.props if t >> 16 in (0x0043, 0x0044, 0x0052, 0x0077, 0x0078)} == {0x43, 0x44, 0x52}
    assert sorted(m.props[0x0E04001E] for m in sent) == ["Kim Ellis", "Lee Park"]


@pytest.fixture(scope="module")
def delegated_meeting():
    """The server once Kim has added Lee on the Delegates page, with Editor on Inbox too (Alt+I, the role list's
    fourth entry), and Sam's Outlook has sent Kim "Planning": the request in Kim's Inbox and the delegate rule's copy
    in Lee's (exchange.snapshot)."""
    from windowsharness import exchange, outlook97

    emu, server = _exchange(rules_wizard=False, others=(LEE, SAM))
    inbox_editor = [(ALT, ord("I")), DOWN, DOWN, DOWN]
    steps = outlook97.drive(emu, DELEGATES + _add_delegate("Lee", *inbox_editor) + [_ok_active])
    assert outlook97.start(emu).kind == "idle" and not steps
    sam = _outlook_as(server, "sam")
    steps = outlook97.drive(sam, [(CTRL, 0x10, ord("Q")), _typed("kim"), TAB, _typed("Planning"),
                                  (ALT, ord("S"))])
    assert outlook97.start(sam).kind == "idle" and not steps and not sam.messages
    assert _rights(server.store(server.mailboxes[0]))["Inbox"] == {"lee": 0x7B, "": 0}
    return exchange.snapshot(server)


def _meeting_status(server, alias, folder):
    """(message class, PidLidBusyStatus, PidLidResponseStatus) of each item in the mailbox's folder."""
    import uuid

    from windowsharness import exstore

    store = server.store(next(m for m in server.mailboxes if m.alias == alias))
    appointment = uuid.UUID("00062002-0000-0000-C000-000000000046").bytes_le  # PSETID_Appointment
    busy, response = (store.names.get((appointment, 0, lid)) for lid in (0x8205, 0x8218))
    found = store.special[exstore.SPECIAL.index(folder)] if folder in exstore.SPECIAL else next(
        f for f in store.folders.values() if f.name == folder)
    return [(m.props[exstore.PR_MESSAGE_CLASS], m.props.get(busy << 16 | 3), m.props.get(response << 16 | 3))
            for m in found.messages]


@pytest.mark.timeout(1200)
def test_a_delegate_answers_the_delegate_rule_s_copy_as_themself(delegated_meeting):
    """Lee opens the delegate rule's copy in Lee's own Inbox and accepts it (Alt+C, then "Send the
    response now"). Outlook 97 doesn't read the copy's received representing properties: the acceptance goes to
    Sam from Lee alone (PR_SENT_REPRESENTING_NAME "Lee Park"), the appointment goes in Lee's own Calendar, and Kim's
    Calendar gets nothing."""
    from windowsharness import exchange, outlook97

    server = exchange.restore(delegated_meeting)
    lee = _outlook_as(server, "lee")
    seen = {}
    steps = outlook97.drive(lee, [HOME, ENTER, (ALT, ord("C")), _send_response(seen)])
    assert outlook97.start(lee).kind == "idle" and not steps and not lee.messages
    assert seen["ask"] == SEND_RESPONSE
    (answer,) = [m for m in _subjects_all(server, "sam") if m.props[0x001A001E] == "IPM.Schedule.Meeting.Resp.Pos"]
    assert (answer.props[0x0042001E], answer.props[0x0C1A001E]) == ("Lee Park", "Lee Park")
    assert _meeting_status(server, "lee", "Calendar") == [("IPM.Appointment", 2, 3)]  # busy, accepted
    assert _meeting_status(server, "kim", "Calendar") == []


def _choose(seen, key, text, index):
    """A step: click a choice of the question that has `text`, keeping the question as seen[key]. Outlook 97 asks in the
    Office Assistant's balloon when the Assistant is shown and the active window is its own process's, where Enter is
    Cancel."""
    from windowsharness import o97corpus_r5a

    def step(emu):
        (seen[key],) = [body for _, _, body in o97corpus_r5a.balloons(emu) if text in body]
        o97corpus_r5a.label(text, index)(emu)
    return step


SEND_RESPONSE = ("This meeting has been accepted and will be moved to your Calendar. Do you want to include comments "
                 "with your response? Edit the response before sending. Send the response now. Don't send a response.")


def _send_response(seen):
    """A step: "Send the response now.", the second choice of the question a meeting request's Accept asks."""
    return _choose(seen, "ask", "Send the response now.", 1)


def _recipient_objects(emu, control_id):
    """The control `control_id` in the active window, a RichEdit, as its text and, for each embedded object (through
    EM_GETOLEINTERFACE's IRichEditOle), the object's full user type and the text it draws (IViewObject::Draw into
    the control's DC). RichEdit 2.0's REOBJECT is 0x38 bytes: GetObject refuses a cbStruct of 0x3C."""
    from windowsharness import user32
    from windowsharness.winapi import HANDLERS

    def method(obj, slot, *args):
        return emu.call(emu.u32(emu.u32(obj) + 4 * slot), obj, *args) & 0xFFFFFFFF

    windows = user32.windows(emu)

    def descendants(h):
        for child in windows[h].children:
            yield child
            yield from descendants(child)
    control = next(c for c in descendants(user32.GetActiveWindow(emu)) if windows[c].menu == control_id)
    out = emu.alloc(4)
    user32.SendMessageA(emu, control, 0x43C, 0, out)  # EM_GETOLEINTERFACE
    rich, objects = emu.u32(out), []
    for index in range(method(rich, 4)):  # IRichEditOle::GetObjectCount
        reobject = emu.alloc(0x38)
        emu.put_u32(reobject, 0x38)
        assert method(rich, 6, index, reobject, 1) == 0  # GetObject, REO_GETOBJ_POLEOBJ
        ole = emu.u32(reobject + 24)
        assert method(ole, 16, 1, out) == 0  # IOleObject::GetUserType(USERCLASSTYPE_FULL)
        user_type = emu.read(emu.u32(out), 128).decode("utf-16-le").split("\0")[0]
        iid_view = emu.alloc_bytes(bytes.fromhex("0d01000000000000c000000000000046"))  # IID_IViewObject
        assert method(ole, 0, iid_view, out) == 0
        drawn = []

        def observe(name, args, caller, esp):
            if name == "ExtTextOutA":
                drawn.append(emu.read(args[5], args[6]).decode("cp1252"))
            elif name == "TextOutA":
                drawn.append(emu.read(args[3], args[4]).decode("cp1252"))
        emu.call_observers.append(observe)
        try:
            rect = emu.alloc_bytes(struct.pack("<iiii", 0, 0, 300, 20))
            hdc = HANDLERS["GetDC"][0](emu, control)
            assert method(emu.u32(out), 3, 1, 0xFFFFFFFF, 0, 0, 0, hdc, rect, 0, 0, 0) == 0  # Draw, DVASPECT_CONTENT
        finally:
            emu.call_observers.remove(observe)
        objects.append((user_type, "".join(drawn)))
    return user32.window_text(emu, control), objects


@pytest.mark.timeout(1200)
def test_the_meeting_form_s_to_box_holds_the_recipient_as_an_object(delegated_meeting):
    """Lee opens the delegate rule's copy of "Planning". The form's To box (4106) reads as one space: it holds one
    embedded object, an "Outlook Recipient" (class {000611F0-0000-0000-C000-000000000046}, whose GetUserType goes
    to OleRegGetUserType), which draws "Kim Ellis"."""
    from windowsharness import exchange, outlook97

    server = exchange.restore(delegated_meeting)
    lee = _outlook_as(server, "lee")
    seen = {}
    steps = outlook97.drive(lee, [HOME, ENTER, lambda e: seen.update(to=_recipient_objects(e, 4106))])
    assert outlook97.start(lee).kind == "idle" and not steps and not lee.messages
    assert seen["to"] == (b" ", [("Outlook Recipient", "Kim Ellis")])


@pytest.mark.timeout(1200)
def test_a_delegate_answers_in_kim_s_inbox_on_kim_s_behalf(delegated_meeting):
    """Lee opens Kim's Inbox (File, Open, Exchange Server Folder, "Kim"), with the Delegates page's Editor role
    (0x7B: no FolderVisible, which MS-OXCPERM 2.2.7 has a client set with ReadAny; Outlook doesn't stop for it, and
    the server lets ReadAny read the folder's messages). Outlook asks for named property IDs only
    on Lee's own logon and uses them on Kim's, so the server keeps one map for its private database. Lee opens the
    request there and accepts it: "This meeting has been accepted and will be moved to your Calendar", then Send
    the response now. The acceptance goes to Sam from Lee on behalf of Kim (PR_SENDER_NAME "Lee Park",
    PR_SENT_REPRESENTING_NAME "Kim Ellis"), through Lee's own Outbox, with a copy in Lee's Sent Items. The
    appointment goes in Kim's Calendar as busy and accepted, and the request leaves Kim's Inbox. Lee's Outlook,
    idle, puts the delegate rule's copy in Lee's own Calendar as tentative and not responded, as with any request
    it gets."""
    from windowsharness import exchange, outlook97

    server = exchange.restore(delegated_meeting)
    lee = _outlook_as(server, "lee")
    seen = {}
    filed = outlook97.until(lambda e: _meeting_status(server, "lee", "Calendar"), "the copy in Lee's own Calendar")
    steps = outlook97.drive(lee, OPEN_KIMS_INBOX + [HOME, ENTER, (ALT, ord("C")), _send_response(seen), filed])
    assert outlook97.start(lee).kind == "idle" and not steps and not lee.messages
    assert seen["ask"] == SEND_RESPONSE
    (answer,) = [m for m in _subjects_all(server, "sam") if m.props[0x001A001E] == "IPM.Schedule.Meeting.Resp.Pos"]
    assert (answer.props[0x0042001E], answer.props[0x0C1A001E]) == ("Kim Ellis", "Lee Park")
    assert [m.props[0x001A001E] for m in _subjects_all(server, "lee", "Sent Items")] == [
        "IPM.Schedule.Meeting.Resp.Pos"]
    assert _meeting_status(server, "kim", "Calendar") == [("IPM.Appointment", 2, 3)]  # busy, accepted
    assert _meeting_status(server, "kim", "Inbox") == []
    assert _meeting_status(server, "lee", "Calendar") == [("IPM.Appointment", 1, 5)]  # tentative, not responded


@pytest.mark.timeout(1800)
def test_the_delegate_rule_copies_a_response_that_the_delegate_opens(delegated_meeting):
    """Kim sends Sam a meeting request, "Review"; Sam accepts it (Alt+C, "Send the response now"). The acceptance
    (IPM.Schedule.Meeting.Resp.Pos) reaches Kim, and the delegate rule copies it to Lee with Kim as received
    representing. Kim keeps hers. Each opens theirs: "Accepted: Review - Meeting Response", from Sam Hill to Kim
    Ellis. Kim's shows who has answered ("No attendees have declined."); Lee's, with no such meeting in Lee's
    Calendar, shows "Unknown"."""
    from windowsharness import exchange, outlook97

    server = exchange.restore(delegated_meeting)
    kim = _outlook_as(server, "kim")
    steps = outlook97.drive(kim, [(CTRL, 0x10, ord("Q")), _typed("sam"), TAB, _typed("Review"),
                                  (ALT, ord("S"))])
    assert outlook97.start(kim).kind == "idle" and not steps and not kim.messages
    sam = _outlook_as(server, "sam", minutes=1)
    steps = outlook97.drive(sam, [HOME, ENTER, (ALT, ord("C")), _send_response({})])
    assert outlook97.start(sam).kind == "idle" and not steps and not sam.messages

    answers = {alias: [m for m in _subjects_all(server, alias, "Inbox")
                       if m.props[0x001A001E] == "IPM.Schedule.Meeting.Resp.Pos"] for alias in ("kim", "lee")}
    assert [m.props.get(exchange.PR_RCVD_REPRESENTING_NAME) for m in answers["kim"]] == [None]
    assert [m.props.get(exchange.PR_RCVD_REPRESENTING_NAME) for m in answers["lee"]] == ["Kim Ellis"]
    seen = {}
    for alias in ("kim", "lee"):
        reader = _outlook_as(server, alias, minutes=2)
        steps = outlook97.drive(reader, [HOME, ENTER, _active_form(seen, alias)])  # the newest message is at the top
        assert outlook97.start(reader).kind == "idle" and not steps and not reader.messages
        title, texts = seen[alias]
        assert title.startswith(b"Accepted: Review - Meeting Response")
        assert texts[texts.index(b"From:") + 1] == b"Sam Hill" and texts[texts.index(b"To:") + 1] == b"Kim Ellis"
    assert seen["kim"][1][seen["kim"][1].index(b"Declined:") + 1] == b"No attendees have declined."
    assert seen["lee"][1][seen["lee"][1].index(b"Declined:") + 1] == b"Unknown"


@pytest.mark.timeout(1800)
def test_the_delegate_rule_copies_a_cancellation_that_the_delegate_opens(delegated_meeting):
    """Sam cancels "Planning": Go to Folder (Ctrl+Y), Calendar, the meeting (Tab, Esc) and Delete, which asks "The
    attendees have not been notified that this meeting "Planning" has been canceled"; "Send cancellation and delete
    meeting" opens the cancellation, sent with Alt+S. The appointment goes to Sam's Deleted Items. The
    cancellation (IPM.Schedule.Meeting.Canceled) reaches Kim, and the delegate rule copies it to Lee with Kim as
    received representing. Lee opens it: "Canceled: Planning - Meeting", Show time as Free."""
    from windowsharness import exchange, outlook97

    server = exchange.restore(delegated_meeting)
    sam = _outlook_as(server, "sam", minutes=1)
    seen = {}
    steps = outlook97.drive(sam, [(CTRL, ord("Y")), TAB, TAB, _typed("Cal"), ENTER, TAB, ESC, DELETE,
                                  _choose(seen, "ask", "Send cancellation and delete meeting", 0), (ALT, ord("S"))])
    assert outlook97.start(sam).kind == "idle" and not steps and not sam.messages
    assert seen["ask"].startswith('The attendees have not been notified that this meeting "Planning" has')
    assert [m.props[0x001A001E] for m in _subjects_all(server, "sam", "Deleted Items")] == ["IPM.Appointment"]
    cancellations = {alias: [m for m in _subjects_all(server, alias, "Inbox")
                             if m.props[0x001A001E] == "IPM.Schedule.Meeting.Canceled"] for alias in ("kim", "lee")}
    assert [m.props.get(exchange.PR_RCVD_REPRESENTING_NAME) for m in cancellations["kim"]] == [None]
    assert [m.props.get(exchange.PR_RCVD_REPRESENTING_NAME) for m in cancellations["lee"]] == ["Kim Ellis"]

    lee = _outlook_as(server, "lee", minutes=2)
    steps = outlook97.drive(lee, [HOME, ENTER, _active_form(seen, "lee")])  # the newest message is at the top
    assert outlook97.start(lee).kind == "idle" and not steps and not lee.messages
    title, texts = seen["lee"]
    assert title.startswith(b"Canceled: Planning - Meeting")
    assert texts[texts.index(b"Sho&w time as:") + 1] == b"Free"


DELETE = 0x2E
OPEN_KIMS_INBOX = [ALT, ord("F"), DOWN, DOWN, ENTER, ENTER, _typed("Kim"), _click_ok(b"Open Exchange Server Folder")]


def _subjects_all(server, alias, folder=None):
    """Every message in the mailbox, or in its folder named `folder`."""
    store = server.store(next(m for m in server.mailboxes if m.alias == alias))
    return [m for f in store.folders.values() if folder in (None, f.name) for m in f.messages]


@pytest.mark.timeout(1200)
@pytest.mark.parametrize("kind", ["autoreply", "reply with"])
def test_outlook_opens_the_server_s_replies(kind):
    """The server's AutoReply (Out of Office Assistant, "I am away", mail from Lee) and its Reply with reply (Inbox
    Assistant, "Hello" in Subject, a template "Away" with "Back soon", mail from Sam), each opened by the person it
    went to (Home, Enter). Both classes, IPM.Note.Rules.OofTemplate.Microsoft and
    IPM.Note.Rules.ReplyTemplate.Microsoft, open in Outlook's message form, from Kim Ellis, with the template's
    text. The AutoReply template has no subject, so the window is "Untitled - Message"."""
    from windowsharness import outlook97

    emu, server = _exchange(rules_wizard=False, others=(LEE, SAM))
    emu.message_answers = {"save changes": 6}  # IDYES
    if kind == "autoreply":
        keys = OUT_OF_OFFICE_KEYS + [(ALT, ord("O")), (ALT, ord("R")), _typed("I am away"),
                                     _click_ok(b"Out of Office Assistant"), lambda e: server.deliver("kim", MAIL)]
        reader, title, text = "lee", b"Untitled - Message", b"I am away"
    else:
        keys = INBOX_ASSISTANT_KEYS + [
            (ALT, ord("A")), (ALT, ord("J")), _typed("Hello"), (ALT, ord("P")), (ALT, ord("M")), (ALT, ord("J")),
            _typed("Away"), TAB, _typed("Back soon"), ESC, _click_ok(b"Edit Rule"), _click_ok(b"Inbox Assistant"),
            lambda e: server.deliver("kim", FROM_SAM)]
        reader, title, text = "sam", b"Away - Message", b"Back soon"
    steps = outlook97.drive(emu, keys)
    assert outlook97.start(emu).kind == "idle" and not steps
    assert len(_replies(server, reader)) == 1

    seen = {}
    opener = _outlook_as(server, reader)
    steps = outlook97.drive(opener, [HOME, ENTER, _active_form(seen, "reply")])
    assert outlook97.start(opener).kind == "idle" and not steps and not opener.messages
    shown, texts = seen["reply"]
    assert shown.startswith(title)
    assert texts[texts.index(b"From:") + 1] == b"Kim Ellis" and text in texts


PR_SCHEDULE_INFO_RESOURCE_TYPE = 0x68410003  # PidTagScheduleInfoResourceType


@pytest.mark.timeout(1200)
@pytest.mark.parametrize("click", [False, True])
def test_the_hidden_resource_box_shows_the_free_busy_message_s_resource_type(click):
    """Kim adds Lee on the Delegates page, which makes the free/busy message (IPM.Microsoft.ScheduleData.FreeBusy
    in Freebusy Data) with PidTagScheduleInfoResourceType 0. With it set to 1 before Outlook starts again, the
    Delegates page's box 1109, "This account represents a conference room or other resource (hidden because direct
    scheduling with Outlook isn't supported)", is ticked and still hidden. OK keeps 1; a click sent to the box
    clears it, and OK then writes 0."""
    from windowsharness import outlook97

    emu, server = _exchange(rules_wizard=False, others=(LEE,))
    steps = outlook97.drive(emu, DELEGATES + _add_delegate("Lee") + [_ok_active])
    assert outlook97.start(emu).kind == "idle" and not steps
    kim = server.store(server.mailboxes[0])
    (free_busy,) = [m for f in kim.folders.values() for m in f.messages
                    if m.props.get(0x001A001E) == "IPM.Microsoft.ScheduleData.FreeBusy"]
    assert free_busy.folder.name == "Freebusy Data" and free_busy.props[PR_SCHEDULE_INFO_RESOURCE_TYPE] == 0
    free_busy.props[PR_SCHEDULE_INFO_RESOURCE_TYPE] = 1

    seen = {}
    again = _outlook_as(server, "kim")
    steps = outlook97.drive(again, DELEGATES + [_controls(seen, "page", page=True)]
                            + ([_click_id(1109), _controls(seen, "clicked", page=True)] if click else []) + [_ok_active])
    assert outlook97.start(again).kind == "idle" and not steps
    text, enabled, visible, check, _, _ = seen["page"][1][1109]
    assert text.startswith(b"This a&ccount represents a conference room or other resource\n(hidden")
    assert (enabled, visible, check) == (True, False, 1)
    if click:
        assert seen["clicked"][1][1109][3] == 0
    assert free_busy.props[PR_SCHEDULE_INFO_RESOURCE_TYPE] == (0 if click else 1)


def test_large_values_follow_ms_oxcprpt_and_ms_oxctabl():
    """RopGetPropertiesSpecific gives a string or binary value larger than the room left in the client's buffer, or
    than a nonzero PropertySizeLimit, as PtypErrorCode NotEnoughMemory (MS-OXCPRPT 3.2.5.1, note <4>); RopQueryRows
    cuts a row's values to 510 bytes (MS-OXCTABL's RopQueryRows ROP Response Buffer); RopCopyToStream copies bytes
    from one stream's seek pointer to another's and moves both (MS-OXCPRPT 3.2.5.19)."""
    import struct

    from windowsharness import exstore

    _emu, server = _exchange(rules_wizard=False)
    session = exstore.Session(server, server.mailboxes[0])
    store = server.store(server.mailboxes[0])
    session.logons[0] = exstore.Logon(store, 0)
    inbox = store.special[exstore.SPECIAL.index("Inbox")]
    message = store.add_message(inbox, {exstore.PR_SUBJECT: "Hi", 0x1000001E: "x" * 3000, 0x10090102: b"r" * 600})
    handles = []
    for obj in (message, exstore.Table("contents", inbox)):
        handles.append(session.next_handle)
        session.objects[session.next_handle] = obj
        session.next_handle += 1

    def call(buffer, room=0x8000):
        session.room = room
        reply = session.execute(struct.pack("<H", len(buffer) + 2) + buffer + struct.pack(f"<{len(handles)}I", *handles))
        return reply[2:struct.unpack_from("<H", reply)[0]]  # the ROPs' replies, without the handle table

    def get(room, limit=0):
        tags = (0x0037001E, 0x1000001E, 0x10090102)
        reply = call(bytes([0x07, 0, 0]) + struct.pack("<HHH", limit, 0, 3) + struct.pack("<3I", *tags), room)
        assert struct.unpack_from("<I", reply, 2)[0] == 0
        return reply[6:]

    assert get(0x8000)[:1] == b"\0"  # all of them fit
    flagged = get(1000)  # the body doesn't fit; the subject and the RTF do
    assert flagged[:6] == b"\1\0Hi\0\x0a" and flagged[6:10] == struct.pack("<I", 0x8007000E)
    assert flagged[10:13] == b"\0" + struct.pack("<H", 600)
    limited = get(0x8000, limit=500)  # both are over the limit
    assert limited[1:5] == b"\0Hi\0" and limited[5:] == (b"\x0a" + struct.pack("<I", 0x8007000E)) * 2

    columns = (0x1000001E,)
    call(bytes([0x12, 0, 1, 0]) + struct.pack("<H", len(columns)) + struct.pack("<I", *columns))
    reply = call(bytes([0x15, 0, 1, 0, 1]) + struct.pack("<H", 10))
    assert reply[7:9] == b"\1\0" and reply[9:] == b"\0" + b"x" * 510 + b"\0"

    session.objects[session.next_handle] = source = exstore.Stream(message, 0x10090102, bytearray(b"abcdef"), 2)
    session.objects[session.next_handle + 1] = dest = exstore.Stream(message, 0x0E030102, bytearray(b"12"), 1)
    handles += [session.next_handle, session.next_handle + 1]
    session.next_handle += 2
    reply = call(bytes([0x3A, 0, 2, 3]) + struct.pack("<Q", 3))
    assert reply == bytes([0x3A, 2]) + struct.pack("<IQQ", 0, 3, 3)
    assert (bytes(dest.data), source.position, dest.position) == (b"1cde", 5, 4)
    assert message.props[0x0E030102] == b"1cde"
    reply = call(bytes([0x3A, 0, 2, 9]) + struct.pack("<Q", 3))
    assert reply == bytes([0x3A, 2]) + struct.pack("<IIQQ", 0x503, 9, 0, 0)


def test_query_rows_sends_as_many_whole_rows_as_fit():
    """MS-OXCTABL 3.2.5.5: RopQueryRows sends as many whole rows as fit in the ROP response buffer, up to RowCount,
    and moves the cursor past only those; when not even one fits, it fails with ecBufferTooSmall."""
    import struct

    from windowsharness import exstore

    _emu, server = _exchange(rules_wizard=False)
    session = exstore.Session(server, server.mailboxes[0])
    store = server.store(server.mailboxes[0])
    session.logons[0] = exstore.Logon(store, 0)
    inbox = store.special[exstore.SPECIAL.index("Inbox")]
    for i in range(5):
        store.add_message(inbox, {exstore.PR_SUBJECT: f"{i}" * 100})
    handles = [session.next_handle]
    session.objects[session.next_handle] = exstore.Table("contents", inbox)
    session.next_handle += 1

    def call(buffer, room=0x8000):
        session.room = room
        reply = session.execute(struct.pack("<H", len(buffer) + 2) + buffer + struct.pack("<I", *handles))
        return reply[2:struct.unpack_from("<H", reply)[0]]

    call(bytes([0x12, 0, 0, 0]) + struct.pack("<HI", 1, exstore.PR_SUBJECT))
    row = 1 + 100 + 1  # the row's flag, then the subject and its NUL
    overhead = 2 + 4 + 1 + 2 + 4 + 2  # RopId and index, ReturnValue, Origin, RowCount; the handle table, RopSize
    reply = call(bytes([0x15, 0, 0, 0, 1]) + struct.pack("<H", 10), overhead + 2 * row + row // 2)
    assert struct.unpack_from("<IBH", reply, 2) == (0, 1, 2) and len(reply) == 9 + 2 * row
    assert reply[10:13] == b"000" and reply[9 + row + 1:9 + row + 4] == b"111"
    reply = call(bytes([0x15, 0, 0, 0, 1]) + struct.pack("<H", 10))  # the rest, from the third
    assert struct.unpack_from("<IBH", reply, 2) == (0, 2, 3) and reply[10:13] == b"222"
    call(bytes([0x18, 0, 0, 0]) + struct.pack("<iB", 0, 0))  # RopSeekRow to the beginning
    assert call(bytes([0x15, 0, 0, 0, 1]) + struct.pack("<H", 10), overhead + row - 1) == (
        bytes([0x15, 0]) + struct.pack("<I", exstore.ecBufferTooSmall))


def test_the_server_packs_one_provider_s_deferred_actions_for_a_message_into_one_deferred_action_message():
    """MS-OXORULE 3.2.5.1.2: the server SHOULD pack the OP_DEFER_ACTION actions of rules of the same provider for one
    message into one DAM, and MUST make separate DAMs for separate providers. The packed DAM's PidTagClientActions is
    still one RuleAction (2.2.6.6): both rules' action blocks, NoOfActions 2. Its PidTagRuleIds is the first
    contributing rule's PidTagRuleId once for each rule (2.2.6.7). No Outlook: the server model alone."""
    import struct

    from windowsharness import exchange, exstore
    from windowsharness.emu import Emulator

    emu = Emulator()
    server = exchange.install(emu, exchange.ExchangeServer(
        mailboxes=[exchange.Mailbox("kim", "Kim Ellis", "kim@example.com")], connectors={"SMTP": []}))
    store = server.store(server.mailboxes[0])
    inbox = store.special[exstore.SPECIAL.index("Inbox")]

    def defer(data: bytes) -> exstore.Encoded:
        raw = struct.pack("<HHBII", 1, 9 + len(data), exstore.OP_DEFER_ACTION, 0, 0) + data
        return exstore.Encoded(raw, exstore.read_actions(exstore.In(raw)))

    for rule_id, provider, data in ((11, "RuleOrganizer", b"one"), (12, "RuleOrganizer", b"two"),
                                    (13, "MSFT:TDX Rules", b"three")):
        inbox.rules.append({exstore.PR_RULE_ID: rule_id, exstore.PR_RULE_SEQUENCE: rule_id, exstore.PR_RULE_STATE: 1,
                            exstore.PR_RULE_PROVIDER: provider, exstore.PR_RULE_ACTIONS: defer(data)})
    server.deliver("kim", {exstore.PR_SUBJECT: "x"})
    dams = store.special[exstore.SPECIAL.index("Deferred Action")].messages
    assert sorted(d.props[exstore.PR_RULE_PROVIDER] for d in dams) == ["MSFT:TDX Rules", "RuleOrganizer"]
    packed = next(d for d in dams if d.props[exstore.PR_RULE_PROVIDER] == "RuleOrganizer")
    assert packed.props[exstore.PR_CLIENT_ACTIONS] == b"\x02\x00" + defer(b"one").raw[2:] + defer(b"two").raw[2:]
    assert packed.props[exstore.PR_RULE_IDS] == struct.pack("<QQ", 11, 11)


def test_a_deferred_action_message_s_rule_ids_have_one_entry_for_each_action():
    """A rule whose two actions the server can't take (an OP_DEFER_ACTION and an OP_MOVE to a folder outside the
    mailbox, MS-OXORULE 2.2.5.1.2.1) leaves one DAM with both. Its PidTagRuleIds is the rule's PidTagRuleId (2.2.6.7)
    once for each action, as EMSMDB32's IExchangeRuleAction reads it: 8 bytes for each action of PidTagClientActions,
    or opening it fails (0x6C0F257A-0x6C0F2589). A second rule of the same provider adds its actions' entries."""
    import struct

    from windowsharness import exchange, exstore
    from windowsharness.emu import Emulator

    emu = Emulator()
    server = exchange.install(emu, exchange.ExchangeServer(
        mailboxes=[exchange.Mailbox("kim", "Kim Ellis", "kim@example.com")], connectors={"SMTP": []}))
    store = server.store(server.mailboxes[0])
    inbox = store.special[exstore.SPECIAL.index("Inbox")]

    def block(kind: int, data: bytes) -> bytes:
        return struct.pack("<HBII", 9 + len(data), kind, 0, 0) + data

    def actions(*blocks: bytes) -> exstore.Encoded:
        raw = struct.pack("<H", len(blocks)) + b"".join(blocks)
        return exstore.Encoded(raw, exstore.read_actions(exstore.In(raw)))

    outside = struct.pack("<BH", 0, 4) + b"pst!" + struct.pack("<H", 3) + b"fld"  # FolderInThisStore 0
    inbox.rules.append({exstore.PR_RULE_ID: 21, exstore.PR_RULE_SEQUENCE: 1, exstore.PR_RULE_STATE: 1,
                        exstore.PR_RULE_PROVIDER: "RuleOrganizer",
                        exstore.PR_RULE_ACTIONS: actions(block(exstore.OP_DEFER_ACTION, b"1"),
                                                         block(exstore.OP_MOVE, outside))})
    inbox.rules.append({exstore.PR_RULE_ID: 22, exstore.PR_RULE_SEQUENCE: 2, exstore.PR_RULE_STATE: 1,
                        exstore.PR_RULE_PROVIDER: "RuleOrganizer",
                        exstore.PR_RULE_ACTIONS: actions(block(exstore.OP_DEFER_ACTION, b"2"))})
    server.deliver("kim", {exstore.PR_SUBJECT: "x"})
    dam, = store.special[exstore.SPECIAL.index("Deferred Action")].messages
    assert struct.unpack_from("<H", dam.props[exstore.PR_CLIENT_ACTIONS])[0] == 3
    assert dam.props[exstore.PR_RULE_IDS] == struct.pack("<QQQ", 21, 21, 21)


@pytest.mark.parametrize("flavor", [0, 1, 2, 3])
def test_a_forward_with_the_pr_flavor_is_marked_as_automatically_forwarded(flavor):
    """An OP_FORWARD rule to an SMTP address. The flavor's PR (0x1) "preserves the sender information and indicates
    that the message was autoforwarded" (MS-OXORULE 2.2.5.1.1): the forward has PidTagAutoForwarded true (MS-OXCMSG
    2.2.1.20) and the message's sender. Without PR it doesn't have PidTagAutoForwarded. With NC (0x2) the message is
    forwarded "without making any changes", so it has the sender too. No Outlook: the server model alone."""
    import struct

    from windowsharness import exchange, exstore
    from windowsharness.emu import Emulator

    server = exchange.install(Emulator(), exchange.ExchangeServer(
        mailboxes=[exchange.Mailbox("kim", "Kim Ellis", "kim@example.com")], connectors={"SMTP": []}))
    inbox = server.store(server.mailboxes[0]).special[exstore.SPECIAL.index("Inbox")]
    w = exstore.Out()
    w.u16(1)  # RecipientCount, then one RecipientBlockData (2.2.5.1.2.4)
    w.u8(0)
    w.u16(3)
    for tag, value in ((0x3002001E, "SMTP"), (0x3003001E, "lee@gmail.com"), (0x0C150003, 1)):
        w.u32(tag)
        w.value(tag & 0xFFFF, value)
    data = bytes(w.data)
    raw = struct.pack("<HHBII", 1, 9 + len(data), exstore.OP_FORWARD, flavor, 0) + data
    inbox.rules.append({exstore.PR_RULE_ID: 1, exstore.PR_RULE_SEQUENCE: 1, exstore.PR_RULE_STATE: 1,
                        exstore.PR_RULE_ACTIONS: exstore.Encoded(raw, exstore.read_actions(exstore.In(raw)))})
    server.deliver("kim", {exstore.PR_SUBJECT: "x", exstore.SENDER["NAME"]: "Sam Hill"})
    (forward,) = server.connectors["SMTP"]
    assert forward[0].get(exchange.PR_AUTO_FORWARDED) is (True if flavor & 0x1 else None)
    if flavor:
        assert forward[0][exstore.SENDER["NAME"]] == "Sam Hill"


def test_a_forward_with_the_at_flavor_sends_the_message_as_an_attachment():
    """MS-OXORULE 2.2.5.1.1: AT (0x4) "forwards the message as an attachment". Bob gets a message from Kim, the
    rule's owner, whose one attachment is the message Sam sent. No Outlook: the server model alone."""
    import struct

    from windowsharness import exchange, exstore
    from windowsharness.emu import Emulator

    server = exchange.install(Emulator(), exchange.ExchangeServer(
        mailboxes=[exchange.Mailbox("kim", "Kim Ellis", "kim@example.com"),
                   exchange.Mailbox("bob", "Bob Jones", "bob@example.com")], connectors={"SMTP": []}))
    kim, bob = (server.store(m).special[exstore.SPECIAL.index("Inbox")] for m in server.mailboxes)
    w = exstore.Out()
    w.u16(1)  # RecipientCount, then one RecipientBlockData (2.2.5.1.2.4)
    w.u8(0)
    w.u16(3)
    for tag, value in ((0x3002001E, "SMTP"), (0x3003001E, "bob@example.com"), (0x0C150003, 1)):
        w.u32(tag)
        w.value(tag & 0xFFFF, value)
    data = bytes(w.data)
    raw = struct.pack("<HHBII", 1, 9 + len(data), exstore.OP_FORWARD, 0x4, 0) + data
    kim.rules.append({exstore.PR_RULE_ID: 1, exstore.PR_RULE_SEQUENCE: 1, exstore.PR_RULE_STATE: 1,
                      exstore.PR_RULE_ACTIONS: exstore.Encoded(raw, exstore.read_actions(exstore.In(raw)))})
    server.deliver("kim", {exstore.PR_SUBJECT: "x", exstore.SENDER["NAME"]: "Sam Hill"})
    (forward,) = bob.messages
    (attachment,) = forward.attachments
    assert forward.props[exstore.SENDER["NAME"]] == "Kim Ellis" and exstore.PR_SUBJECT not in forward.props
    assert attachment.embedded.props[exstore.PR_SUBJECT] == "x"
    assert attachment.embedded.props[exstore.SENDER["NAME"]] == "Sam Hill"
    assert [m.props[exstore.PR_SUBJECT] for m in kim.messages] == ["x"]


def _bare_session():
    """A server with Kim's mailbox in a bare emulator (no Outlook), and a session logged on to it as LogonId 0."""
    from windowsharness import exchange, exstore
    from windowsharness.emu import Emulator

    server = exchange.install(Emulator(), exchange.ExchangeServer(
        mailboxes=[exchange.Mailbox("kim", "Kim Ellis", "kim@example.com")], connectors={"SMTP": []}))
    store = server.store(server.mailboxes[0])
    session = exstore.Session(server, server.mailboxes[0])
    session.logons[0] = exstore.Logon(store, 0)
    server.new_handle({"mailbox": server.mailboxes[0], "session": session})
    return server, store, session


def _notes(session):
    """The RopNotify replies queued for the session, taken: (NotificationHandle, NotificationData) each."""
    import struct

    notes = [(struct.unpack_from("<I", n, 1)[0], n[6:]) for n in session.pending]
    session.pending.clear()
    return notes


def test_table_notifications_follow_ms_oxcnotif():
    """MS-OXCNOTIF 3.1.4.3 and 2.2.1.4.1.2: every contents and hierarchy table a client opens gets TableModified
    notifications, no RopRegisterNotification needed (Exchange 2003 and 2007, its notes 12 and 17), except one
    opened with NoNotifications (0x10, MS-OXCFOLD 2.2.1.14.1). They are informative where the server can make them:
    TableRowAdded after the row before it, with the row's values in the table's columns; TableRowModified when a
    row's values change; TableRowDeleted, also when a change takes a row out of the table's restriction. A
    hierarchy table's name the folder alone (bit 0x8000 clear). A table with no columns, and a row whose RopNotify
    wouldn't fit in the client's reply buffer, get the basic TableChanged."""
    import struct

    from windowsharness import exstore

    server, store, session = _bare_session()
    inbox = store.special[exstore.SPECIAL.index("Inbox")]
    first = store.add_message(inbox, {exstore.PR_SUBJECT: "first"})
    handles = [session.add(inbox), 0, 0, 0, 0]

    def call(*rops):  # the handle table comes back with the objects the ROPs made
        buffer = b"".join(rops)
        reply = session.execute(struct.pack("<H", len(buffer) + 2) + buffer + struct.pack(f"<{len(handles)}I", *handles))
        handles[:] = struct.unpack_from(f"<{len(handles)}I", reply, struct.unpack_from("<H", reply)[0])

    def columns(index, *tags):
        return bytes([0x12, 0, index, 0]) + struct.pack(f"<H{len(tags)}I", len(tags), *tags)

    # contents tables: 1 with Subject, 2 with NoNotifications, 3 with no columns; 4 the Top's hierarchy table
    call(bytes([0x05, 0, 0, 1, 0]), bytes([0x05, 0, 0, 2, 0x10]), bytes([0x05, 0, 0, 3, 0]),
         columns(1, exstore.PR_SUBJECT), columns(2, exstore.PR_SUBJECT))
    contents, quiet, bare = handles[1], handles[2], handles[3]
    session.pending.clear()

    def row(subject):
        return b"\0" + subject.encode() + b"\0"

    second = store.add_message(inbox, {exstore.PR_SUBJECT: "second"})
    session.tables_changed(inbox)
    added = struct.pack("<HHQQIQQIH", 0x8100, 0x0003, inbox.fid, second.mid, 0, inbox.fid, first.mid, 0, 8)
    assert _notes(session) == [(contents, added + row("second")), (bare, struct.pack("<HH", 0x0100, 0x0001))]
    second.props[exstore.PR_SUBJECT] = "again"
    session.tables_changed(inbox)
    modified = struct.pack("<HHQQIQQIH", 0x8100, 0x0005, inbox.fid, second.mid, 0, inbox.fid, first.mid, 0, 7)
    assert _notes(session) == [(contents, modified + row("again"))]
    session.tables_changed(inbox)  # nothing changed since
    assert _notes(session) == []

    # a restriction on the subject: the row whose subject changes leaves the table
    restriction = struct.pack("<BBII", 0x04, 0x04, exstore.PR_SUBJECT, exstore.PR_SUBJECT) + b"again\0"  # RELOP_EQ
    call(bytes([0x14, 0, 1, 0]) + struct.pack("<H", len(restriction)) + restriction)
    session.pending.clear()
    second.props[exstore.PR_SUBJECT] = "other"
    session.tables_changed(inbox)
    assert _notes(session) == [(contents, struct.pack("<HHQQI", 0x8100, 0x0004, inbox.fid, second.mid, 0))]

    # a row whose RopNotify can't fit in the client's buffer: TableChanged
    call(bytes([0x14, 0, 1, 0]) + struct.pack("<H", 0))
    session.pending.clear()
    session.room = 64
    first.props[exstore.PR_SUBJECT] = "x" * 40
    session.tables_changed(inbox)
    assert _notes(session) == [(contents, struct.pack("<HH", 0x0100, 0x0001))]
    session.room = 0x8000

    # the hierarchy table of the Top of Information Store: a folder made under it
    top = store.special[exstore.SPECIAL.index("Top of Information Store")]
    handles[0] = session.add(top)
    call(bytes([0x04, 0, 0, 4, 0]), columns(4, exstore.PR_DISPLAY_NAME))
    session.pending.clear()
    other = exstore.Session(server, server.mailboxes[0])  # another client of the mailbox makes a folder
    other.logons[0] = exstore.Logon(store, 0)
    server.new_handle({"mailbox": server.mailboxes[0], "session": other})
    buffer = bytes([0x1C, 0, 0, 0, 1, 0, 0, 0]) + b"Reports\0\0"
    other.execute(struct.pack("<H", len(buffer) + 2) + buffer + struct.pack("<I", other.add(top)))
    made = next(f for f in top.children if f.name == "Reports")
    last = top.children[-2]
    assert _notes(session) == [(handles[4], struct.pack("<HHQQH", 0x0100, 0x0003, made.fid, last.fid, 9)
                                + row("Reports"))]
    assert quiet not in [h for h, _ in session.pending]


def test_a_restarted_information_store_forgets_its_sessions():
    """MS-OXCRPC 3.1.1.1: when the information store restarts, every session context and what it holds is
    destroyed; the mailbox's contents stay. A call on an old session context handle then fails, as on any handle
    the server doesn't know (RPC_X_SS_CONTEXT_DAMAGED here), and the client connects again (3.2.4.5)."""
    import pytest

    from windowsharness import exchange, exstore, rpcrt4

    server, store, session = _bare_session()
    inbox = store.special[exstore.SPECIAL.index("Inbox")]
    store.add_message(inbox, {exstore.PR_SUBJECT: "kept"})
    nspi = server.new_handle({"nspi": True})
    wire = next(w for w, s in server.handles.items() if isinstance(s, dict) and "session" in s)
    server.restart()
    assert server.all_sessions() == [] and nspi in server.handles
    with pytest.raises(rpcrt4.RpcFault) as fault:
        exchange.Emsmdb(server).call(2, wire, None)
    assert fault.value.status == rpcrt4.RPC_X_SS_CONTEXT_DAMAGED
    assert [m.props[exstore.PR_SUBJECT] for m in inbox.messages] == ["kept"]


def test_a_stopped_information_store_answers_nothing_until_it_starts():
    """A stopped information store destroys its sessions as a restart does, and its host then has no RPC server:
    a client's call fails with RPC_S_SERVER_UNAVAILABLE. Started again, the server answers with its stores as they
    were."""
    from windowsharness import exstore, rpcrt4

    server, store, _session = _bare_session()
    inbox = store.special[exstore.SPECIAL.index("Inbox")]
    store.add_message(inbox, {exstore.PR_SUBJECT: "kept"})
    binding = rpcrt4.Binding("ncacn_ip_tcp", server.name, "", "")
    assert rpcrt4._server_for(server.emu, binding) is server
    server.stop()
    assert server.all_sessions() == []
    assert rpcrt4._server_for(server.emu, binding) is None
    server.start()
    assert rpcrt4._server_for(server.emu, binding) is server
    assert [m.props[exstore.PR_SUBJECT] for m in inbox.messages] == ["kept"]


def test_a_deferred_action_message_is_made_when_the_mail_is_delivered():
    """A message the server's rules make, here a deferred action message (OP_DEFER_ACTION), is a new object: its
    PidTagCreationTime and PidTagLastModificationTime are the delivery time on the server's clock, which only the
    server sets (MS-OXCPRPT 2.2.1.4, 2.2.1.6). Outlook 97's Rules Wizard deletes another RuleOrganizer provider's
    deferred action message by its age."""
    import struct

    from windowsharness import clock, exstore, winapi

    server, store, _session = _bare_session()
    clock.advance(server.emu, 3 * 24 * 60 * 60 * 1000 * 1000)
    raw = struct.pack("<H", 1) + struct.pack("<HBII", 9 + 4, exstore.OP_DEFER_ACTION, 0, 0) + b"data"
    store.add_rules(store.special[exstore.SPECIAL.index("Inbox")], [
        {exstore.PR_RULE_STATE: 1, exstore.PR_RULE_SEQUENCE: 10, exstore.PR_RULE_PROVIDER: "RuleOrganizer",
         exstore.PR_RULE_ACTIONS: exstore.Encoded(raw, exstore.read_actions(exstore.In(raw)))}])
    message = server.deliver("kim", {exstore.PR_SUBJECT: "Hello"})
    (dam,) = store.special[exstore.SPECIAL.index("Deferred Action")].messages
    now = winapi.now_filetime(server.emu)
    assert message.props[exstore.PR_CREATION_TIME] == now
    assert dam.props[exstore.PR_CREATION_TIME] == dam.props[exstore.PR_LAST_MODIFICATION_TIME] == now


def test_a_read_flag_and_a_folder_rename_change_the_rows_of_open_tables():
    """Another client's RopSetMessageReadFlag changes the message's PidTagMessageFlags in a contents table row,
    and its RopSetProperties on a folder changes the folder's row in its parent's hierarchy table: each table
    with that column gets TableRowModified (MS-OXCNOTIF 2.2.1.4.1.2, 3.1.4.3), after the row before it."""
    import struct

    from windowsharness import exstore

    server, store, session = _bare_session()
    inbox = store.special[exstore.SPECIAL.index("Inbox")]
    top = store.special[exstore.SPECIAL.index("Top of Information Store")]
    mail = store.add_message(inbox, {exstore.PR_SUBJECT: "mail", exstore.PR_MESSAGE_FLAGS: 0})
    handles = [session.add(inbox), session.add(top), 0, 0]
    buffer = (bytes([0x05, 0, 0, 2, 0]) + bytes([0x12, 0, 2, 0]) + struct.pack("<HI", 1, exstore.PR_MESSAGE_FLAGS)
              + bytes([0x04, 0, 1, 3, 0]) + bytes([0x12, 0, 3, 0]) + struct.pack("<HI", 1, exstore.PR_DISPLAY_NAME))
    reply = session.execute(struct.pack("<H", len(buffer) + 2) + buffer + struct.pack("<4I", *handles))
    handles = list(struct.unpack_from("<4I", reply, struct.unpack_from("<H", reply)[0]))
    session.pending.clear()

    other = exstore.Session(server, server.mailboxes[0])
    other.logons[0] = exstore.Logon(store, 0)
    server.new_handle({"mailbox": server.mailboxes[0], "session": other})
    renamed = top.children[-1]
    name = struct.pack("<HI", 1, exstore.PR_DISPLAY_NAME) + b"Renamed\0"
    buffer = (bytes([0x11, 0, 0, 0, 0]) + bytes([0x0A, 0, 1]) + struct.pack("<H", len(name)) + name)
    other.execute(struct.pack("<H", len(buffer) + 2) + buffer + struct.pack("<2I", other.add(mail), other.add(renamed)))
    before = top.children[-2]
    assert _notes(session) == [
        (handles[2], struct.pack("<HHQQIQQIH", 0x8100, 0x0005, inbox.fid, mail.mid, 0, 0, 0, 0, 5)
         + b"\0" + struct.pack("<I", 1)),
        (handles[3], struct.pack("<HHQQH", 0x0100, 0x0005, renamed.fid, before.fid, 9) + b"\0Renamed\0")]


def test_a_message_submitted_for_a_client_spooler_waits_in_the_spooler_queue():
    """RopSubmitMessage with NeedsSpooler (0x02) puts the message in the spooler queue folder (MS-OXOMSG
    3.3.5.1.2), for a client spooler to lock and send (3.2.4.8): the server doesn't send it, and makes no
    PidTagSentMailSvrEID copy, until then. EMSMDB32 submits so when the mailbox isn't the profile's default store,
    as with Outlook 97 handling a deferred action message's forward in the mailbox while Personal Folders is
    the default store."""
    import struct

    from windowsharness import exstore

    server, store, session = _bare_session()
    outbox = store.special[exstore.SPECIAL.index("Outbox")]
    sent_items = store.special[exstore.SPECIAL.index("Sent Items")]
    queue = store.special[exstore.SPECIAL.index("Spooler Queue")]
    message = store.add_message(outbox, {exstore.PR_SUBJECT: "FW: Hello",
                                         exstore.PR_SENTMAIL_SVREID: exstore.server_id(sent_items.fid)})
    buffer = bytes([0x32, 0, 0, 0x02])
    reply = session.execute(struct.pack("<H", len(buffer) + 2) + buffer + struct.pack("<I", session.add(message)))
    assert reply[2:8] == bytes([0x32, 0]) + struct.pack("<I", 0)
    assert queue.messages == [message] and message in outbox.messages
    assert sent_items.messages == []
    assert exstore.PR_CLIENT_SUBMIT_TIME in message.props


def test_a_session_s_string8_values_are_in_the_code_page_its_client_connected_with():
    """EcDoConnect's ulCpid is "the code page in which text data is sent" (MS-OXCRPC 3.1.4.1): a PtypString8 value
    a client on code page 932 sets is Shift-JIS, kept as text, and given back in 932 to it (MS-OXCDATA 2.11.1.2,
    MS-OXCPRPT 3.2.5.1), and in 1252 to a client on 1252, where a character 1252 lacks is '?'. A rule's
    restriction made in 932 matches the text of mail delivered to the mailbox."""
    import struct

    from windowsharness import exstore

    server, store, session = _bare_session()
    session.code_page = 932
    inbox = store.special[exstore.SPECIAL.index("Inbox")]
    message = store.add_message(inbox, {})
    subject = "予算報告".encode("cp932")
    assert set(subject) & {0x81, 0x8D, 0x8F, 0x90, 0x9D}  # bytes 1252 leaves undefined
    values = struct.pack("<HI", 1, exstore.PR_SUBJECT) + subject + b"\0"
    buffer = bytes([0x0A, 0, 0]) + struct.pack("<H", len(values)) + values
    handle = session.add(message)
    session.execute(struct.pack("<H", len(buffer) + 2) + buffer + struct.pack("<I", handle))
    assert message.props[exstore.PR_SUBJECT] == "予算報告"

    def subject_seen(session):
        buffer = bytes([0x07, 0, 0]) + struct.pack("<HHHI", 0, 0, 1, exstore.PR_SUBJECT)
        reply = session.execute(struct.pack("<H", len(buffer) + 2) + buffer + struct.pack("<I", handle))
        return reply[2 + 6 + 1:reply.index(b"\0", 9)]  # RopId, index, ReturnValue, the row's flag, the string

    assert subject_seen(session) == subject
    other = exstore.Session(server, server.mailboxes[0])
    other.logons[0] = exstore.Logon(store, 0)
    handle = other.add(message)
    assert subject_seen(other) == b"????"

    restriction = (bytes([0x03]) + struct.pack("<II", 0x00010001, exstore.PR_SUBJECT)  # RES_CONTENT, FL_SUBSTRING
                   + struct.pack("<I", exstore.PR_SUBJECT) + "報告".encode("cp932") + b"\0")
    decoded = exstore.read_restriction(exstore.In(restriction, code_page=932))
    mail = store.add_message(inbox, {exstore.PR_SUBJECT: "予算報告について"})
    assert exstore.matches(decoded, mail.props)


def _forward_rule(address_type, address, rule_id=1):
    """A rule with no condition whose one action is OP_FORWARD to one recipient (MS-OXORULE 2.2.5.1.2.4)."""
    import struct

    from windowsharness import exstore

    w = exstore.Out()
    w.u16(1), w.u8(0), w.u16(3)
    for tag, value in ((0x3002001E, address_type), (0x3003001E, address), (0x0C150003, 1)):
        w.tagged(tag, value)
    data = bytes(w.data)
    raw = struct.pack("<HHBII", 1, 9 + len(data), exstore.OP_FORWARD, 0, 0) + data
    return {exstore.PR_RULE_ID: rule_id, exstore.PR_RULE_SEQUENCE: rule_id, exstore.PR_RULE_STATE: 1,
            exstore.PR_RULE_ACTIONS: exstore.Encoded(raw, exstore.read_actions(exstore.In(raw)))}


def test_a_message_a_client_saves_in_a_public_folder_runs_the_folder_s_rules():
    """MS-OXORULE 3.2.5.1: the server evaluates a folder's rules when a message is "posted to a public folder", and
    a client posts by making a message in the folder and saving it (RopCreateMessage, RopSaveChangesMessage). The
    folder's forward rule sends the new message on; saving it again, and saving a folder associated information
    message, run nothing."""
    import struct

    from windowsharness import exstore

    server, _store, session = _bare_session()
    public = server.public_store()
    session.logons[1] = exstore.Logon(public, 1)
    forum = public.folder("Forum", public.special[1])
    forum.rules.append(_forward_rule("SMTP", "lee@gmail.com"))

    def save(associated):
        create = bytes([0x06, 1, 0, 1]) + struct.pack("<HQB", 0xFFF, forum.fid, associated)
        subject = struct.pack("<HI", 1, exstore.PR_SUBJECT) + b"Posted\0"
        set_props = bytes([0x0A, 1, 1]) + struct.pack("<H", len(subject)) + subject
        save = bytes([0x0C, 1, 1, 1, 0])
        buffer = create + set_props + save
        session.execute(struct.pack("<H", len(buffer) + 2) + buffer + struct.pack("<II", 0, 0xFFFFFFFF))
        return forum.messages[-1]

    posted = save(0)
    assert [m.props[exstore.PR_SUBJECT] for m in forum.messages] == ["Posted"]
    ((props, _all, (to,)),) = server.connectors["SMTP"]
    assert props[exstore.PR_SUBJECT] == "Posted" and to[0x3003001E] == "lee@gmail.com"
    handle = session.add(posted)
    buffer = bytes([0x0C, 0, 0, 0, 0])
    session.execute(struct.pack("<H", len(buffer) + 2) + buffer + struct.pack("<I", handle))
    save(1)
    assert len(server.connectors["SMTP"]) == 1


def _ndr(server, alias="kim"):
    from windowsharness import exstore

    inbox = server.store(next(m for m in server.mailboxes if m.alias == alias)).special[exstore.SPECIAL.index("Inbox")]
    return [m for m in inbox.messages if m.props[exstore.PR_MESSAGE_CLASS].endswith(".NDR")]


def test_the_server_sends_a_non_delivery_report_for_recipients_it_can_t_reach():
    """MS-OXOMSG 1.3.2.4: a non-delivery report is sent to the sender when a message "could not reach an intended
    recipient". Kim's message to Lee (delivered), to an "EX" address the directory doesn't have, and to a FAX
    address the server has no connector for gives Kim one report, REPORT.IPM.Note.NDR, whose recipients are the
    two it couldn't reach with MS-OXCMAIL 2.2.3.7.1.3's codes for RFC 3463's 5.1.1 and 5.4.4, and the message
    embedded. With PidTagOriginatorNonDeliveryReportRequested false (MS-OXOMSG 2.2.1.21) there is none."""
    from windowsharness import exchange, exstore
    from windowsharness.emu import Emulator

    server = exchange.install(Emulator(), exchange.ExchangeServer(
        mailboxes=[exchange.Mailbox("kim", "Kim Ellis"), exchange.Mailbox("lee", "Lee Park")]))
    kim, lee = server.mailboxes
    props = {exstore.PR_SUBJECT: "Plans", exstore.PR_MESSAGE_CLASS: "IPM.Note",
             **{exstore.SENDER[k]: v for k, v in server.sender(kim).items()}}
    recipients = [{exstore.PR_ADDRTYPE: "EX", exstore.PR_EMAIL_ADDRESS: server.dn(lee), exchange.PR_DISPLAY_NAME: "Lee",
                   exchange.PR_RECIPIENT_TYPE: 1},
                  {exstore.PR_ADDRTYPE: "EX", exstore.PR_EMAIL_ADDRESS: "/o=Example/ou=Site/cn=Recipients/cn=gone",
                   exchange.PR_DISPLAY_NAME: "Gone", exchange.PR_RECIPIENT_TYPE: 1},
                  {exstore.PR_ADDRTYPE: "FAX", exstore.PR_EMAIL_ADDRESS: "555-0100", exchange.PR_DISPLAY_NAME: "Fax",
                   exchange.PR_RECIPIENT_TYPE: 2}]
    sent = server.send(kim, props, recipients)
    assert sent == recipients[:1] and _ndr(server, "lee") == []
    (report,) = _ndr(server)
    assert report.props[exstore.PR_MESSAGE_CLASS] == "REPORT.IPM.Note.NDR"
    assert report.props[exstore.PR_SUBJECT] == "Undeliverable: Plans"
    assert report.props[exstore.SENDER["NAME"]] == "System Administrator"
    codes = [(r[exchange.PR_DISPLAY_NAME], r[exchange.PR_NDR_STATUS_CODE], r[exchange.PR_NDR_DIAG_CODE],
              r[exchange.PR_NDR_REASON_CODE]) for r in report.recipients]
    assert codes == [("Gone", 511, 35, 1), ("Fax", 544, -1, 0)]
    (attached,) = report.attachments
    assert attached.embedded.props[exstore.PR_SUBJECT] == "Plans" and len(attached.embedded.recipients) == 3

    props[exchange.PR_ORIGINATOR_NON_DELIVERY_REPORT_REQUESTED] = False
    server.send(kim, props, recipients[2:])
    assert len(_ndr(server)) == 1 and len(server.undeliverable) == 2


def _nspi_call(server, op, build):
    """An NSPI method run on the server's NSPI interface: `build(w)` writes the request after the context handle."""
    from windowsharness import exchange, ndr

    nspi = server.interfaces[exchange.NSPI]
    request = ndr.Writer()
    request.context(server.new_handle({"stat": [0] * 9, "flags": 0}))
    build(request)
    reply = ndr.Writer()
    getattr(nspi, f"op{op}")(ndr.Reader(bytes(request.data)), reply)
    return bytes(reply.data)


def test_nspi_strings_are_in_the_code_page_of_the_call_s_stat():
    """MS-OXNSPI 3.1.4.3.3: a string property asked for as PtypString8 is converted "to an 8-bit character
    representation in the code page specified by the CodePage field of the pStat parameter". Kim's display name
    is Shift-JIS for a call on 932 and '?'s for one on 1252, and NspiResolveNames reads its 8-bit names in the
    STAT's code page (3.1.4.3.4). NspiBind refuses a code page the server won't serve with InvalidCodepage (3.1.4.1.1
    rule 5)."""
    import struct

    from windowsharness import exchange
    from windowsharness.emu import Emulator

    server = exchange.install(Emulator(), exchange.ExchangeServer(mailboxes=[exchange.Mailbox("kim", "金子 Kim")]))
    entry = server.directory.entries[0]

    def display_name(code_page):
        def build(w):
            w.u32(0)  # dwFlags
            for value in (0, 0, entry.mid, 0, 0, 0, code_page, 0x409, 0x409):
                w.u32(value)
            w.pointer(True), w.u32(2), w.u32(1), w.u32(0), w.u32(1), w.u32(exchange.PR_DISPLAY_NAME)
        return _nspi_call(server, 9, build)

    assert "金子".encode("cp932") in display_name(932)
    assert b"?? Kim\0" in display_name(1252)

    def resolve(code_page, name):
        def build(w):
            w.u32(0)
            for value in (0, 0, 0, 0, 0, 0, code_page, 0x409, 0x409):
                w.u32(value)
            w.pointer(False), w.u32(1), w.u32(1), w.pointer(True), w.cstring(name)  # pPropTags, then paStr
        reply = _nspi_call(server, 19, build)
        return struct.unpack_from("<I", reply, 20)[0]  # ppMIds' first MId, after its pointer and array header

    assert resolve(932, "金子".encode("cp932")) == exchange.MID_RESOLVED

    def bind(code_page):
        from windowsharness import ndr

        request = ndr.Writer()
        request.u32(0)
        for value in (0, 0, 0, 0, 0, 0, code_page, 0x409, 0x409):
            request.u32(value)
        request.pointer(False)
        reply = ndr.Writer()
        server.interfaces[exchange.NSPI].op0(ndr.Reader(bytes(request.data)), reply)
        return struct.unpack_from("<I", reply.data, len(reply.data) - 4)[0]

    assert bind(1252) == 0 and bind(932) == 0 and bind(1253) == exchange.MAPI_E_UNKNOWN_CPID


def test_nspi_resolve_names_resolves_a_mailbox_s_dn_whole():
    """NspiResolveNames on a recipient's DN, as Outlook 98 sends it for the sender of a message from an Exchange
    mailbox when a rule replies with a template: ANR matches the legacyExchangeDN exactly and without regard to case
    (MS-ADTS, Ambiguous Name Resolution; MS-ADA1, legacyExchangeDN, fANR), so the DN is MID_RESOLVED. Only the whole
    DN matches: a leading part of it is MID_UNRESOLVED."""
    import struct

    from windowsharness import exchange
    from windowsharness.emu import Emulator

    server = exchange.install(Emulator(), exchange.ExchangeServer(mailboxes=[exchange.Mailbox("kim", "Kim Ellis"),
                                                                             exchange.Mailbox("bob", "Bob Jones")]))
    bob = server.directory.entries[1]

    def resolve(name):
        def build(w):
            w.u32(0)
            for value in (0, 0, 0, 0, 0, 0, 1252, 0x409, 0x409):
                w.u32(value)
            w.pointer(False), w.u32(1), w.u32(1), w.pointer(True), w.cstring(name)  # pPropTags, then paStr
        reply = _nspi_call(server, 19, build)
        return struct.unpack_from("<I", reply, 20)[0]

    assert resolve(bob.dn.encode("cp1252")) == exchange.MID_RESOLVED
    assert resolve(bob.dn.upper().encode("cp1252")) == exchange.MID_RESOLVED
    assert resolve(bob.dn.rsplit("/", 1)[0].encode("cp1252")) == exchange.MID_UNRESOLVED


def test_a_rule_s_strings_are_read_back_in_the_reader_s_code_page():
    """A rule isn't owned by a message, so its PtypString8 values travel in the code page of the Logon object
    (MS-OXCPRPT 3.2.5.1, MS-OXCROPS 3.1.5.4), the session's. A condition and actions uploaded on 932 are given
    back as sent to a 932 session, and converted for a 1252 one: the restriction's string, the forward recipient's
    display name and the OP_TAG value, with '?' for what 1252 lacks. A move's entry IDs are not text and are
    kept."""
    import struct

    from windowsharness import exstore

    condition = (bytes([exstore.RES_CONTENT]) + struct.pack("<II", 0x00010001, exstore.PR_SUBJECT)
                 + struct.pack("<I", exstore.PR_SUBJECT) + "報告".encode("cp932") + b"\0")
    w = exstore.Out(932)
    w.u16(1), w.u8(1), w.u16(2)
    w.tagged(0x3001001E, "金子"), w.tagged(0x3002001E, "SMTP")
    forward = bytes(w.data)
    w = exstore.Out(932)
    w.tagged(0x0037001E, "件名")
    tag = bytes(w.data)
    move = struct.pack("<BH", 1, 0) + struct.pack("<H", 21) + exstore.server_id(0x1234)
    actions = struct.pack("<H", 3) + b"".join(struct.pack("<HBII", 9 + len(d), kind, 0, 0) + d for kind, d in (
        (exstore.OP_FORWARD, forward), (exstore.OP_TAG, tag), (exstore.OP_MOVE, move)))
    stored = [exstore.In(raw, code_page=932).value(kind) for raw, kind in ((condition, exstore.PT_SRESTRICTION),
                                                                           (actions, exstore.PT_ACTIONS))]

    def given(code_page, value, kind):
        out = exstore.Out(code_page)
        out.value(kind, value)
        return bytes(out.data)

    assert given(932, stored[0], exstore.PT_SRESTRICTION) == condition
    assert given(932, stored[1], exstore.PT_ACTIONS) == actions
    read = exstore.read_restriction(exstore.In(given(1252, stored[0], exstore.PT_SRESTRICTION)))
    assert read["prop"] == (exstore.PR_SUBJECT, "??")
    (fwd, tagged, moved) = exstore.read_actions(exstore.In(given(1252, stored[1], exstore.PT_ACTIONS)))
    assert exstore.forward_recipients(fwd["data"])[0][0x3001001E] == "??"
    assert exstore.In(tagged["data"]).tagged() == (0x0037001E, "??")
    assert moved["data"] == move and moved["folder"] == 0x1234


def test_a_static_search_is_filled_once_and_a_dynamic_one_follows_its_folders():
    """MS-OXCFOLD 3.2.5.4: a static search (STATIC_SEARCH) is populated once, when it is started, and is not updated
    when new messages that match arrive; a dynamic one is. STOP_SEARCH has no effect on a search that has finished
    its first population. RopGetSearchCriteria says SEARCH_COMPLETE, with SEARCH_RECURSIVE and SEARCH_STATIC as the
    criteria were set (2.2.1.5.2)."""
    import struct

    from windowsharness import exstore

    server, store, session = _bare_session()
    inbox = store.special[exstore.SPECIAL.index("Inbox")]
    store.add_message(inbox, {exstore.PR_SUBJECT: "Budget"})
    restriction = exstore.Out()
    exstore.write_restriction(restriction, {"rt": exstore.RES_EXIST, "tag": exstore.PR_SUBJECT})
    raw = bytes(restriction.data)
    folders = {flags: store.folder(f"Search {flags:x}", store.special[0], exstore.FOLDER_SEARCH)
               for flags in (0x2, 0x40002)}

    def run(buffer, handle):
        session.execute(struct.pack("<H", len(buffer) + 2) + buffer + struct.pack("<I", handle))

    def set_criteria(folder, flags, rest=raw):
        run(bytes([0x30, 0, 0]) + struct.pack("<H", len(rest)) + rest + struct.pack("<HQI", 1, inbox.fid, flags),
            session.add(folder))

    def subjects(folder):
        return [r[exstore.PR_SUBJECT] for r in session.table_rows(exstore.Table("contents", folder))]

    for flags, folder in folders.items():
        set_criteria(folder, flags)
    store.add_message(inbox, {exstore.PR_SUBJECT: "Lunch"})
    assert subjects(folders[0x2]) == ["Budget", "Lunch"] and subjects(folders[0x40002]) == ["Budget"]
    set_criteria(folders[0x2], 0x1, b"")  # STOP_SEARCH
    assert folders[0x2].search[2] == 0x2
    set_criteria(folders[0x40002], 0x40002)  # restarted
    assert subjects(folders[0x40002]) == ["Budget", "Lunch"]

    states = []
    for folder in folders.values():
        run(bytes([0x31, 0, 0, 0, 0, 0]), session.add(folder))
        states.append(struct.unpack_from("<I", session.log[-1][1], len(session.log[-1][1]) - 4)[0])
    assert states == [0x1000, 0x11000]
