"""A Microsoft Exchange Server for the Exchange client providers on the Outlook 97 CD (EMSABP32.DLL, the address
book, and EMSMDB32.DLL, the information store), in Python.

It is not Exchange: the server isn't on the CD. It answers their RPC calls (rpcrt4.serve) as Exchange 5.x answers
them, from Microsoft's published protocols: the directory's Name Service Provider Interface (NSPI, interface
f5cc5a18-4264-101a-8c59-08002b2f8426 version 56.0) and the information store's EMSMDB interface
(a4f1db00-ca47-1067-b31f-00dd010662da version 0.81). The requests' layout is the client's own: the NDR its stubs
marshal. What the server does with a request is this model's, so behaviour observed only on the server side is not
evidence of what Exchange does."""

from __future__ import annotations

import struct
import uuid
from dataclasses import dataclass, field
from typing import Dict, List, Optional

from . import codepages, rpcrt4
from .ndr import Reader, Writer

NSPI = ("f5cc5a18-4264-101a-8c59-08002b2f8426", (56, 0))
EMSMDB = ("a4f1db00-ca47-1067-b31f-00dd010662da", (0, 81))

MAPI_E_CALL_FAILED = 0x80004005
MAPI_E_NO_SUPPORT = 0x80040102
MAPI_E_NOT_FOUND = 0x8004010F
MAPI_E_LOGON_FAILED = 0x80040111


@dataclass
class Mailbox:
    """A user: their directory entry and mailbox."""
    alias: str
    display_name: str
    smtp: str = ""


@dataclass
class ExchangeServer:
    """One server, `name` on the network, in organization `organization` and site `site`."""
    name: str = "EXCHANGE1"
    organization: str = "Example"
    site: str = "Site"
    mailboxes: List[Mailbox] = field(default_factory=list)
    guid: bytes = field(default_factory=lambda: uuid.UUID("0b4c1ef5-3a1c-11d0-8c4f-00a0c90ffb6f").bytes_le)
    log: List[tuple] = field(default_factory=list)
    rops: List[tuple] = field(default_factory=list)  # each ROP handled: (the session's mailbox alias, RopId)
    # The connectors to other mail systems, by the address type each routes (none: the server only delivers to its
    # own mailboxes). Each is the list of messages sent through it: (properties, all recipients, its recipients).
    connectors: Dict[str, list] = field(default_factory=dict)
    # Messages with recipients the server couldn't route: (properties, those recipients).
    undeliverable: List[tuple] = field(default_factory=list)
    replies: List[tuple] = field(default_factory=list)  # the replies rules sent: (mailbox alias, props, recipients)
    # What the rules table gives for a rule saved without PR_RULE_NAME: MS-OXORULE 3.1.4.1 lets the server return "a
    # default value or an error". The client written for Exchange 5.0 reads "": Outlook 97's Delegate Access
    # extension (DLGSETP.DLL) saves its rule without a name and finds it again by PR_RULE_PROVIDER and PR_RULE_NAME
    # "" (its match at 0x6E474B8D compares PR_RULE_NAME by its exact tag with RELOP_EQ, so an error never matches;
    # OutlookRulesReader spec/Decompilation.md section 17). None gives the error.
    missing_rule_name: Optional[str] = ""
    # The aggregate size of a folder's rules the server allows (exstore.rules_size); None: no limit. MS-OXORULE
    # 3.2.5.2 lets a server limit it, and its note 20 gives 32 KB to 256 KB for Exchange 2003-2019.
    rules_size_limit: Optional[int] = None
    # Whether an open rules table keeps the rows it had when it was opened until it is closed, whatever ModifyRules does
    # meanwhile. Without it a deleted row leaves the table at once and an added one shows in it, as MS-OXCTABL 1.3.1 and 3.1.1
    # have tables ("Tables are dynamic"). They cover Exchange 2003 and later, and no document found says which of the two
    # Exchange 5.5's rules table does, so this is the other possible behavior, for seeing what a client does with it.
    rules_tables_keep_rows: bool = False
    # The server's template objects (MS-OXOABKT 3.2.1.1), by (display type, LCID). The choice of template is "local
    # policy"; the one the docs give is MS-OXOABKT 4.2's, for a mail user.
    templates: Dict[tuple, tuple] = field(default_factory=lambda: {(DT_MAILUSER, 0x409): MAIL_USER_TEMPLATE})

    def __post_init__(self):
        self.interfaces = {NSPI: Nspi(self), EMSMDB: Emsmdb(self)}
        self.handles: Dict[bytes, object] = {}
        self.stores: Dict[str, object] = {}  # each mailbox's private store, by alias (exstore.MailboxStore)
        # Per-user read data for public folders: {(alias, database GUID): {folder long-term ID: data}}.
        self.per_user: Dict[tuple, Dict[bytes, bytes]] = {}
        self.directory = Directory(self)

    def store(self, mailbox: Mailbox):
        """The mailbox's private store, made when it is first logged on to, in the server's one private database."""
        from . import exstore

        if mailbox.alias not in self.stores:
            if not hasattr(self, "private_database"):  # one private information store for all its mailboxes
                self.private_database = exstore.Database(
                    uuid.uuid5(uuid.NAMESPACE_DNS, "private-replica." + self.directory.server_dn).bytes_le)
            self.stores[mailbox.alias] = exstore.MailboxStore(self.dn(mailbox), self.private_database)
        return self.stores[mailbox.alias]

    def address_types(self) -> List[str]:
        """The address types this server's transport routes (RopGetAddressTypes): "EX" for the recipients in its
        directory, and the type of each of its connectors."""
        return ["EX", *self.connectors]

    def store_holding(self, folder):
        """The store `folder` is in."""
        return next((store for store in self.stores.values() if store.folders.get(folder.fid) is folder), None)

    def public_store(self):
        """The server's public folders store (exstore.PublicStore), made when it is first logged on to."""
        from . import exstore

        if None not in self.stores:
            self.stores[None] = exstore.PublicStore(self.directory.server_dn)
        return self.stores[None]

    def sessions(self, mailbox: Mailbox) -> list:
        """The EcDoConnect sessions open on the mailbox (exstore.Session)."""
        return [state["session"] for state in self.handles.values()
                if isinstance(state, dict) and "session" in state and state["session"].mailbox is mailbox]

    def all_sessions(self) -> list:
        """Every EcDoConnect session open on the server, whatever its mailbox: any of them may have a table open
        on a folder (another user's shared folder, or a public folder)."""
        return [state["session"] for state in self.handles.values() if isinstance(state, dict) and "session" in state]

    def deliver(self, alias: str, props: dict, recipients=(), attachments=()) -> object:
        """Mail for mailbox `alias` arriving at the server: a message in its Inbox with `props` and `recipients`.
        Unless `props` says otherwise it is unread (mfRead clear, MS-OXCMSG 2.2.1.6), PidTagMessageDeliveryTime is
        now, "when it receives a message" (MS-OXOMSG 2.2.3.9), and PidTagClientSubmitTime, set "when the e-mail
        message is submitted" (2.2.3.11), is now too. The Inbox's rules run on it (MS-OXORULE 3.2.5.1,
        exstore.MailboxStore.run_rules), and each session is told: its notifications queued (a NewMail event,
        MS-OXCNOTIF 2.2.1.4.1.2), and its UDP datagram sent when it has registered for push notifications
        (EcRRegisterPushNotification, MS-OXCNOTIF 2.2.1.3.3)."""
        from . import exstore, winapi

        mailbox = next(m for m in self.mailboxes if m.alias == alias)
        store = self.store(mailbox)
        inbox = store.special[exstore.SPECIAL.index("Inbox")]
        now = winapi.now_filetime(self.emu)
        values = {exstore.PR_MESSAGE_CLASS: "IPM.Note", exstore.PR_MESSAGE_FLAGS: 0,
                  exstore.PR_MESSAGE_DELIVERY_TIME: now, exstore.PR_CLIENT_SUBMIT_TIME: now}
        values.update(props)
        # A new Message object: created, and so last modified, now (MS-OXCMSG 3.2.5.2's table)
        values[exstore.PR_CREATION_TIME] = values[exstore.PR_LAST_MODIFICATION_TIME] = now
        message = store.add_message(inbox, values, recipients, attachments)
        done = store.run_rules(message, self.member_of)
        made_now(done, message, now)
        self.send_for_rules(self.sender(mailbox), mailbox, store, message, done)
        kept = message in message.folder.messages
        # every session is told, not only the mailbox's: another user's may have a table open on its folders
        for session in self.all_sessions():
            created = [m for _, _, m in done if m is not None and m is not message and hasattr(m, "mid")]
            for made in ([message] if kept else []) + created:
                session.message_created(store, made, made is message)
            self.wake(session)
        self.log.append(["deliver", alias, message, done])
        return message

    def post(self, folder, props: dict, recipients=(), attachments=()) -> object:
        """Mail for a public folder arriving at the server, sent to the folder's directory object (its
        PidTagAddressBookEntryId, MS-OXCFOLD 2.2.2.2.1.4): a message in the folder, as `deliver` makes one, and
        the folder's rules run on it (MS-OXORULE 3.2.5.1: "delivered to a private mailbox folder or posted to a
        public folder"). What the rules send goes as the folder (`send_for_rules`).

        The server sets nothing else on the message. The moderated folder's rules test PR_ACTIVE_USER_ENTRYID
        (`0x66520102`), but no document says the server sets it, and Outlook 97 doesn't send it when it posts in a
        folder (RopSetProperties then RopSaveChangesMessage, with the sender and represented sender only). A rule
        on a property the message doesn't have has an undefined result (MS-OXCDATA 2.12.9.1)."""
        from . import exstore, winapi

        store = self.public_store()
        now = winapi.now_filetime(self.emu)
        values = {exstore.PR_MESSAGE_CLASS: "IPM.Note", exstore.PR_MESSAGE_FLAGS: 0,
                  exstore.PR_MESSAGE_DELIVERY_TIME: now, exstore.PR_CLIENT_SUBMIT_TIME: now}
        values.update(props)
        # A new Message object: created, and so last modified, now (MS-OXCMSG 3.2.5.2's table)
        values[exstore.PR_CREATION_TIME] = values[exstore.PR_LAST_MODIFICATION_TIME] = now
        message = store.add_message(folder, values, recipients, attachments)
        self.posted(message, now)
        return message

    def posted(self, message, now: int) -> list:
        """A message that has arrived in a public folder, by mail (`post`) or saved there by a client
        (RopSaveChangesMessage): the folder's rules run on it (MS-OXORULE 3.2.5.1: "posted to a public folder"),
        and what they send goes as the folder (`send_for_rules`), the folder's directory object as the owner.
        A folder with no directory object (one that isn't mail-enabled, MS-OXCFOLD 2.2.2.2.1.4) has no address
        for a reply or a non-delivery report to come from, so only its forwarding actions send. Returns what the
        rules did."""
        store = self.store_holding(message.folder)
        done = store.run_rules(message, self.member_of)
        made_now(done, message, now)
        folder = message.folder
        address = folder.props.get(PR_ADDRESS_BOOK_ENTRYID)
        entry = next((e for e in self.directory.objects if address and e.props.get(PR_ENTRYID) == address), None)
        owner = None if entry is None else {
            "ADDRTYPE": "EX", "EMAIL": entry.dn, "ENTRYID": entry.props[PR_ENTRYID],
            "NAME": entry.props[PR_DISPLAY_NAME], "SEARCH_KEY": entry.props[PR_SEARCH_KEY]}
        self.send_for_rules(owner, None, store, message, done)
        self.log.append(["post", folder.name, message, done])
        return done

    def send_for_rules(self, owner: Optional[dict], mailbox: Optional[Mailbox], store, message, done: list) -> None:
        """What the rules that ran on `message` send: OP_FORWARD, OP_DELEGATE (a mailbox's rules only), OP_REPLY
        and OP_OOF_REPLY, and OP_BOUNCE. `owner` is the rules' mailbox owner or public folder (as `sender` gives
        one), None for a public folder with no directory object; `mailbox` is None for a public folder's rules."""
        from . import exstore

        for rule, action, _made in done:
            kind = action["type"] if isinstance(action, dict) else None
            if kind in (exstore.OP_FORWARD, exstore.OP_DELEGATE):
                recipients = exstore.forward_recipients(action["data"], action.get("code_page", 1252))
            if kind == exstore.OP_FORWARD:
                # MS-OXORULE 3.2.5.1: the server forwards the message to the action's recipients, whatever the
                # flavor. NC (0x2) forwards it "without making any changes", and PR (0x1) keeps the sender and marks
                # it as automatically forwarded (2.2.5.1.1), which is PidTagAutoForwarded (MS-OXCMSG 2.2.1.20). No
                # section names a change for a flavor without NC, so the model makes none: the copy is the message
                # as delivered. Tests and cases check only that a forward without NC arrives, and who it goes to.
                # AT (0x4) "forwards the message as an attachment" (2.2.5.1.1): a new message from the rules' owner with
                # the message embedded in it (afEmbeddedMessage, MS-OXCMSG 2.2.2.9). No section gives the new message
                # a subject or a body, so it has none here.
                if action["flavor"] & 0x4:
                    outer = {exstore.PR_MESSAGE_CLASS: "IPM.Note"}
                    for names in (exstore.SENDER, exstore.SENT_REPRESENTING) if owner is not None else ():
                        outer.update({names[k]: v for k, v in owner.items() if k in names})
                    name = exstore.with_subject(message.props).get(exstore.PR_SUBJECT, "")
                    embedded = exstore.Attachment(0, message, {
                        exstore.PR_ATTACH_METHOD: exstore.ATTACH_EMBEDDED_MSG, PR_ATTACH_FILENAME: name,
                        exstore.PR_RENDERING_POSITION: 0}, embedded=message)
                    self.send(mailbox, outer, recipients, attachments=[embedded], source=store)
                    continue
                props = dict(message.props)
                if action["flavor"] & 0x1:
                    props[PR_AUTO_FORWARDED] = True
                self.send(mailbox, props, recipients,
                          attachments=message.attachments, source=store)
            elif kind == exstore.OP_DELEGATE and mailbox is not None:
                self.delegate(mailbox, message, recipients)
            elif owner is None:
                continue
            elif kind in (exstore.OP_REPLY, exstore.OP_OOF_REPLY):
                template = store.reply_template(action)
                if template is not None:
                    self.reply(owner, mailbox is None, message, action, template)
            elif kind == exstore.OP_BOUNCE:
                self.bounce(owner, message, struct.unpack_from("<I", action["data"])[0])

    def bounce(self, owner: dict, message, code: int) -> list:
        """OP_BOUNCE (MS-OXORULE 3.2.5.1): a reply to the sender saying why the message wasn't delivered. None
        when the message's PidTagOriginatorNonDeliveryReportRequested is false (MS-OXOMSG 2.2.1.21) or its
        PidTagAutoResponseSuppress has 0x2, "Suppress non-delivery reports" (2.2.1.77).

        It is a non-delivery report as MAPI32's own are made (run in tests/test_realmapi.py, a message to an
        address no transport takes), with `owner` as the recipient it couldn't reach:
        * class "REPORT." + the message's class + ".NDR" (MS-OXOMSG 2.2.2.1);
        * subject "Undeliverable: " (PR_SUBJECT_PREFIX) and the message's normalized subject;
        * PidTagOriginalSubject, PidTagOriginalSubmitTime and PidTagOriginalDisplayTo, Cc and Bcc from the
          message, PidTagParentKey its PR_SEARCH_KEY, its conversation topic, and its PidTagReportTag (MS-OXOMSG
          2.2.2.22), which MAPI32 copies when the message has one;
        * sender and sent representing "System Administrator", a one-off of type SYSTEM; received representing
          the message's sender;
        * PidTagOriginatorNonDeliveryReportRequested false;
        * one recipient row: `owner`, with PR_REPORT_TEXT the bounce code's meaning (MS-OXORULE 2.2.5.1.2.5),
          PR_NDR_REASON_CODE 0 and PR_NDR_DIAG_CODE -1 as MAPI's report had them, and PR_REPORT_TIME.
        * the message as an embedded attachment (afEmbeddedMessage, MS-OXCMSG 2.2.2.9) named by its subject
          (PR_ATTACH_FILENAME), at rendering position 0.
        MAPI's report also has a conversation index, which this model doesn't make."""
        from . import winapi

        row = {PR_DISPLAY_NAME: owner["NAME"], PR_ADDRTYPE: owner["ADDRTYPE"], PR_EMAIL_ADDRESS: owner["EMAIL"],
               PR_ENTRYID: owner["ENTRYID"], PR_SEARCH_KEY: owner["SEARCH_KEY"], PR_RECIPIENT_TYPE: 1,
               PR_REPORT_TEXT: BOUNCE_CODES.get(code, ""), PR_NDR_REASON_CODE: 0, PR_NDR_DIAG_CODE: -1,
               PR_REPORT_TIME: winapi.now_filetime(self.emu)}
        return self.non_delivery_report(message, [row], owner["EMAIL"], self.store_holding(message.folder))

    def non_delivery_report(self, message, rows: list, about: str, source) -> list:
        """A non-delivery report on `message` sent to its sender, with `rows` (the recipients it couldn't reach,
        with their report properties) as its recipient table; `about` names it in `replies`. None when the
        message's PidTagOriginatorNonDeliveryReportRequested is false (MS-OXOMSG 2.2.1.21) or its
        PidTagAutoResponseSuppress has 0x2, "Suppress non-delivery reports" (2.2.1.77). The report is as `bounce`
        describes."""
        from . import exstore, winapi

        props = exstore.with_subject(message.props)
        if props.get(PR_ORIGINATOR_NON_DELIVERY_REPORT_REQUESTED) is False:
            return []
        if props.get(PR_AUTO_RESPONSE_SUPPRESS, 0) & 0x2:
            return []
        now = winapi.now_filetime(self.emu)
        subject = props.get(PR_NORMALIZED_SUBJECT, props.get(exstore.PR_SUBJECT, ""))
        report = {exstore.PR_MESSAGE_CLASS: f"REPORT.{props.get(exstore.PR_MESSAGE_CLASS, 'IPM.Note')}.NDR",
                  PR_SUBJECT_PREFIX: NDR_PREFIX, PR_NORMALIZED_SUBJECT: subject,
                  exstore.PR_SUBJECT: NDR_PREFIX + subject, PR_ORIGINAL_SUBJECT: props.get(exstore.PR_SUBJECT, ""),
                  PR_ORIGINATOR_NON_DELIVERY_REPORT_REQUESTED: False, exstore.PR_CLIENT_SUBMIT_TIME: now}
        for original, tag in ((exstore.PR_CLIENT_SUBMIT_TIME, PR_ORIGINAL_SUBMIT_TIME),
                              (PR_DISPLAY_TO, PR_ORIGINAL_DISPLAY_TO), (PR_DISPLAY_CC, PR_ORIGINAL_DISPLAY_CC),
                              (PR_DISPLAY_BCC, PR_ORIGINAL_DISPLAY_BCC), (PR_SEARCH_KEY, PR_PARENT_KEY),
                              (PR_CONVERSATION_TOPIC, PR_CONVERSATION_TOPIC), (PR_REPORT_TAG, PR_REPORT_TAG),
                              (exstore.SENDER["ENTRYID"], PR_RCVD_REPRESENTING_ENTRYID),
                              (exstore.SENDER["NAME"], PR_RCVD_REPRESENTING_NAME)):
            if original in props:
                report[tag] = props[original]
        administrator = one_off_entry_id(NDR_SENDER, "SYSTEM", NDR_SENDER)
        for names in (exstore.SENDER, exstore.SENT_REPRESENTING):
            report[names["ENTRYID"]], report[names["NAME"]] = administrator, NDR_SENDER
        embedded = exstore.Attachment(0, message, {exstore.PR_ATTACH_METHOD: exstore.ATTACH_EMBEDDED_MSG,
                                                   PR_ATTACH_FILENAME: props.get(exstore.PR_SUBJECT, ""),
                                                   exstore.PR_RENDERING_POSITION: 0}, embedded=message)
        recipients = self.to_sender(message)
        self.replies.append((about, report, recipients))
        return self.send(None, report, recipients, table=rows, attachments=[embedded], source=source)

    def to_sender(self, message) -> list:
        """The message's sender (PidTagSender*) as a MAPI_TO recipient, or none."""
        from . import exstore

        address = message.props.get(exstore.SENDER["EMAIL"])
        if not address:
            return []
        recipient = {PR_DISPLAY_NAME: message.props.get(exstore.SENDER["NAME"], address),
                     PR_ADDRTYPE: message.props.get(exstore.SENDER["ADDRTYPE"], ""), PR_EMAIL_ADDRESS: address,
                     PR_RECIPIENT_TYPE: 1}  # MAPI_TO
        for key, tag in ((exstore.SENDER["ENTRYID"], PR_ENTRYID), (exstore.SENDER["SEARCH_KEY"], PR_SEARCH_KEY)):
            if key in message.props:
                recipient[tag] = message.props[key]
        return [recipient]

    def delegate(self, mailbox: Mailbox, message, delegates: list) -> list:
        """OP_DELEGATE (MS-OXORULE 3.2.5.1): the message sent again to `delegates`, with the received-representing
        properties set to the mailbox user's in the address book (PidTagEntryId, PidTagAddressType,
        PidTagEmailAddress, PidTagDisplayName, PidTagSearchKey) and PidTagDelegatedByRule true. It is the message
        that is sent again, so the copies keep its recipient table; the delegates are only who it goes to."""
        from . import exstore

        user = next(e for e in self.directory.entries if e.dn.lower() == self.dn(mailbox).lower()).props
        props = dict(message.props)
        props.update({PR_RCVD_REPRESENTING_ENTRYID: user[PR_ENTRYID], PR_RCVD_REPRESENTING_ADDRTYPE: user[PR_ADDRTYPE],
                      PR_RCVD_REPRESENTING_EMAIL_ADDRESS: user[PR_EMAIL_ADDRESS],
                      PR_RCVD_REPRESENTING_NAME: user[PR_DISPLAY_NAME],
                      PR_RCVD_REPRESENTING_SEARCH_KEY: user[PR_SEARCH_KEY], exstore.PR_DELEGATED_BY_RULE: True})
        return self.send(mailbox, props, delegates, table=message.recipients, attachments=message.attachments)

    def sender(self, mailbox: Mailbox) -> dict:
        """The mailbox user as a message's sender: PidTagSenderAddressType "EX", the user's DN, a permanent entry
        ID, display name and search key "EX:" and the DN in capitals."""
        owner = self.dn(mailbox)
        return {"ADDRTYPE": "EX", "EMAIL": owner, "ENTRYID": permanent_entry_id(DT_MAILUSER, owner),
                "NAME": mailbox.display_name, "SEARCH_KEY": f"EX:{owner.upper()}".encode("ascii") + b"\0"}

    def reply(self, owner: dict, public: bool, message, action: dict, template) -> list:
        """OP_REPLY and OP_OOF_REPLY (MS-OXORULE 3.2.5.1): a reply made from the reply template's properties and
        sent to the message's sender. None when the message's PidTagAutoResponseSuppress has 0x20 (OP_REPLY) or
        0x10 (OP_OOF_REPLY).

        * Its properties are the template's (2.2.5.1.2.2 names it by folder and message), its class among them:
          for OP_OOF_REPLY the template's class is the "IPM.Note.rules.OOFTemplate." and client suffix the
          section asks for. PidTagAssociated, which keeps the template among the folder's associated messages, is
          left out.
        * Its recipients are the message's sender (PidTagSender*, MAPI_TO), unless the flavor has NS (0x1,
          2.2.5.1.1), and the template's recipients.
        * It is sent as the server sends a submitted message (MS-OXOMSG 3.3.5.1.3): PidTagClientSubmitTime now,
          and the represented and actual sender the mailbox owner (`owner`). From a public folder, the
          represented sender is the folder and there is no actual sender.

        The flavor's ST (0x2) asks for the server's own text, which MS-OXORULE calls "an implementation detail";
        this model keeps the template's."""
        from . import exstore, winapi

        suppress = 0x10 if action["type"] == exstore.OP_OOF_REPLY else 0x20
        if message.props.get(PR_AUTO_RESPONSE_SUPPRESS, 0) & suppress:
            return []
        recipients = [] if action["flavor"] & 0x1 else self.to_sender(message)
        recipients += [dict(r) for r in template.recipients]
        props = {tag: value for tag, value in template.props.items() if tag != exstore.PR_ASSOCIATED}
        for key in owner:
            props[exstore.SENT_REPRESENTING[key]] = owner[key]
            if not public:
                props[exstore.SENDER[key]] = owner[key]
        props[exstore.PR_CLIENT_SUBMIT_TIME] = winapi.now_filetime(self.emu)
        self.replies.append((owner["EMAIL"], props, recipients))
        return self.send(None, props, recipients, attachments=template.attachments,
                         source=self.store_holding(template.folder))

    def send(self, sender: Optional[Mailbox], props: dict, recipients: list, table: Optional[list] = None,
             attachments=(), source=None) -> list:
        """The server's transport: it tries to send the message to each recipient (MS-OXOMSG 3.3.5.1.2) and returns
        those it could send to, which RopSubmitMessage marks with the R flag.
        * A recipient whose address is a mailbox's goes to that mailbox (`deliver`): type EX and the mailbox user's
          PidTagEmailAddress, the DN (MS-OXOABK 2.2.3.14), or type SMTP and its PidTagSmtpAddress (2.2.3.21).
        * Type EX and the DN of a public folder's directory object, the object its PidTagAddressBookEntryId names
          (MS-OXCFOLD 2.2.2.2.1.4), goes to that folder (`post`).
        * Another address type goes to the server's connector for it, if the server has one (`connectors`, where
          the tests read what left the server).
        * The rest can't be sent to, and are listed in `undeliverable`. The server sends the sender a non-delivery
          report on them (MS-OXOMSG 1.3.2.4, `unreachable`).
        The copies leave out what is
        about the sender's copy: its flags, PidTagHasDeferredActionMessages, the Sent Items folder, delete after
        submit. The copies' recipient table is `table`, else `recipients`; each copy has copies of `attachments`.
        `source` is the store whose named property IDs the message has (by default `sender`'s); each copy has its
        own store's (exstore.renamed). Returns the recipients it sent to."""
        from . import exstore

        own = {exstore.PR_MESSAGE_FLAGS, exstore.PR_HAS_DAMS, exstore.PR_SENTMAIL_SVREID,
               exstore.PR_DELETE_AFTER_SUBMIT}
        copy = {tag: value for tag, value in props.items() if tag not in own}
        table = recipients if table is None else table
        sent, routed, unrouted = [], {}, []
        for recipient in recipients:
            kind = recipient.get(exstore.PR_ADDRTYPE, "")
            address = (recipient.get(exstore.PR_EMAIL_ADDRESS) or "").lower()
            local = next((m for m in self.mailboxes if (kind == "EX" and self.dn(m).lower() == address)
                          or (kind == "SMTP" and m.smtp and m.smtp.lower() == address)), None)
            forum = None if local is not None or kind != "EX" else self.public_folder(address)
            if source is None and sender is not None:
                source = self.store(sender)
            target = self.store(local) if local is not None else self.public_store() if forum is not None else None
            if local is not None or forum is not None:
                theirs = exstore.renamed(copy, source, target)
                rows = [exstore.renamed(r, source, target) for r in table]
                attached = exstore.renamed_attachments(attachments, source, target)
            if local is not None:
                self.deliver(local.alias, theirs, rows, attached)
            elif forum is not None:
                self.post(forum, theirs, rows, attached)
            elif kind in self.connectors:
                routed.setdefault(kind, []).append(recipient)
            else:
                unrouted.append(recipient)
                continue
            sent.append(recipient)
        for kind, theirs in routed.items():
            self.connectors[kind].append((copy, [dict(r) for r in table], [dict(r) for r in theirs]))
        if unrouted:
            self.undeliverable.append((copy, [dict(r) for r in unrouted]))
            self.unreachable(sender, copy, table, attachments, unrouted, source)
        return sent

    def unreachable(self, sender: Optional[Mailbox], props: dict, table: list, attachments, recipients: list,
                    source) -> list:
        """The non-delivery report on a message the transport couldn't send to `recipients` (MS-OXOMSG 1.3.2.4),
        made as `non_delivery_report` makes one, to the message's sender (PidTagSender*). Each recipient's row has
        its PidTagNonDeliveryReportStatusCode, ReasonCode and DiagCode (MS-OXOMSG 2.2.2.30-2.2.2.32) as MS-OXCMAIL
        2.2.3.7.1.3 derives them from an RFC 3463 status: an "EX" address that names nothing in the directory is
        5.1.1, "Bad destination mailbox address" (status 511, diagnostic 35, reason 1); an address type the server
        has no connector for is 5.4.4, "Unable to route" (status 544, diagnostic -1, reason 0). PR_REPORT_TIME is
        now. The original message goes in it as an embedded message with `table` as its recipients."""
        from . import exstore, winapi

        now = winapi.now_filetime(self.emu)
        rows = []
        for recipient in recipients:
            row = {tag: value for tag, value in recipient.items()
                   if tag in (PR_DISPLAY_NAME, PR_ADDRTYPE, PR_EMAIL_ADDRESS, PR_ENTRYID, PR_SEARCH_KEY,
                              PR_RECIPIENT_TYPE)}
            if recipient.get(exstore.PR_ADDRTYPE, "") == "EX":
                status, diagnostic, reason = 511, 35, 1
            else:
                status, diagnostic, reason = 544, -1, 0
            row.update({PR_NDR_STATUS_CODE: status, PR_NDR_DIAG_CODE: diagnostic, PR_NDR_REASON_CODE: reason,
                        PR_REPORT_TIME: now})
            rows.append(row)
        original = exstore.Message(0, None, dict(props), [dict(r) for r in table])
        original.attachments = list(attachments)
        if source is None and sender is not None:
            source = self.store(sender)
        about = ", ".join(str(r.get(exstore.PR_EMAIL_ADDRESS, "")) for r in recipients)
        return self.non_delivery_report(original, rows, about, source)

    def member_of(self, entry_id: bytes, list_entry_id: bytes) -> bool:
        """RELOP_MEMBER_OF_DL (MS-OXCDATA 2.12.5.1): whether the directory object `entry_id` names is in the
        membership (PidTagAddressBookMember, MS-OXOABK 2.2.6.1) of the distribution list `list_entry_id` names. Both
        are Permanent Entry IDs, which name an object by its DN (MS-OXNSPI 2.2.9.3). The membership is the
        list's own members; whether a member of a list in it counts MS-OXCDATA doesn't say, and this model doesn't
        look."""
        def dn(value: bytes) -> Optional[str]:
            if value[:4] != bytes(4) or len(value) <= 28:
                return None
            return value[28:].split(b"\0", 1)[0].decode("cp1252").lower()

        member, group = dn(entry_id), dn(list_entry_id)
        dl = next((e for e in self.directory.objects if e.dn.lower() == group
                   and e.props.get(PR_DISPLAY_TYPE) == DT_DISTLIST), None)
        return dl is not None and member in (m.lower() for m in dl.props.get(PR_EMS_AB_MEMBER, []))

    def public_folder(self, dn: str):
        """The public folder whose directory object has DN `dn` (its PidTagAddressBookEntryId), or None."""
        entry = next((e for e in self.directory.objects if e.dn.lower() == dn.lower()
                      and e.props.get(PR_DISPLAY_TYPE) == DT_FORUM), None)
        if entry is None or None not in self.stores:
            return None
        return next((f for f in self.stores[None].folders.values()
                     if f.props.get(PR_ADDRESS_BOOK_ENTRYID) == entry.props[PR_ENTRYID]), None)

    def notifications_fetched(self) -> bool:
        """Whether a client has registered for push notifications (EcRRegisterPushNotification), and every session
        that has has fetched what was queued for it (an EcDoRpc reply carried its RopNotify replies, MS-OXCNOTIF
        3.1.5.4): what a client has to know of a change has reached it."""
        pushed = [session for session in self.all_sessions() if session.push]
        return bool(pushed) and not any(session.pending for session in pushed)

    def wake(self, session) -> None:
        """Push notification (MS-OXCNOTIF 3.1.5.4): a session with notifications queued since it was last told,
        and registered with EcRRegisterPushNotification, gets a UDP datagram carrying its context."""
        from . import network

        if session.unsignalled and session.push:
            address, port, context, _bits = session.push
            network.send_datagram(self.emu, address, port, context, (self.address, 0))
            session.unsignalled = False

    def restart(self) -> None:
        """The information store restarts (EMSMDB): every session context is destroyed, and with it everything held
        on it, its Server objects (folders, messages, tables), logons, notification subscriptions, push
        registration and queued notifications (MS-OXCRPC 3.1.1.1: "When the session context handle is destroyed
        or the client connection is lost, the session context and all session context information is destroyed,
        all open resources are closed"). The stores' contents are kept. A client's next call on an old session
        context handle fails, as any call on a handle the server doesn't know (op2); MS-OXCRPC 3.2.4.5 has the
        client then connect again with EcDoConnect and open its Server objects again. The address book (NSPI)
        is another service and keeps its sessions."""
        for wire in [wire for wire, state in self.handles.items() if isinstance(state, dict) and "session" in state]:
            del self.handles[wire]

    def stop(self) -> None:
        """The server's information store stops: every session context is destroyed, as in `restart`, and until
        `start` the server answers nothing. A client's binds and calls fail with RPC_S_SERVER_UNAVAILABLE, as
        Windows' RPC runtime reports a server whose endpoint has no listener."""
        from . import rpcrt4

        self.restart()
        rpcrt4.stop_serving(self.emu, self.name)

    def start(self) -> None:
        """The stopped information store starts again, with the stores as they were."""
        from . import rpcrt4

        rpcrt4.serve(self.emu, self.name, self)

    def new_handle(self, state) -> bytes:
        wire = struct.pack("<I", 0) + uuid.uuid4().bytes_le
        self.handles[wire] = state
        return wire

    def dn(self, mailbox: Mailbox) -> str:
        return f"/o={self.organization}/ou={self.site}/cn=Recipients/cn={mailbox.alias}"


class Directory:
    """The address book: the Global Address List, the site's Recipients container, the server, its private
    information store and an entry for each mailbox, with Minimal Entry IDs from 0x10 in the order they are made."""

    def __init__(self, server: ExchangeServer):
        self.server = server
        self.entries: List[Entry] = []  # the recipients, which the containers list
        self.objects: List[Entry] = []  # every object, recipients included
        self.gal = "/"
        self.recipients = f"/o={server.organization}/ou={server.site}/cn=Recipients"
        self.server_dn = f"/o={server.organization}/ou={server.site}/cn=Configuration/cn=Servers/cn={server.name}"
        self.home_mdb = self.server_dn + "/cn=Microsoft Private MDB"
        self.object(self.server_dn, {
            PR_DISPLAY_NAME: server.name, PR_EMS_AB_NETWORK_ADDRESS: [f"ncacn_ip_tcp:{server.name}",
                                                                      f"ncacn_np:{server.name}"]})
        self.object(self.home_mdb, {PR_DISPLAY_NAME: "Private Information Store"})
        for mailbox in server.mailboxes:
            self.add(mailbox)

    def object(self, dn: str, props: dict) -> Entry:
        entry = Entry(0x10 + len(self.objects), dn, dict(props))
        self.objects.append(entry)
        return entry

    def add(self, mailbox: Mailbox) -> Entry:
        server = self.server
        dn = server.dn(mailbox)
        smtp = mailbox.smtp or f"{mailbox.alias}@example.com"
        entry = self.object(dn, {
            PR_ENTRYID: permanent_entry_id(DT_MAILUSER, dn), PR_DISPLAY_NAME: mailbox.display_name,
            PR_DISPLAY_TYPE: DT_MAILUSER, PR_OBJECT_TYPE: MAPI_MAILUSER, PR_ADDRTYPE: "EX", PR_EMAIL_ADDRESS: dn,
            PR_ACCOUNT: mailbox.alias, PR_SMTP_ADDRESS: smtp, PR_TRANSMITABLE_DISPLAY_NAME: mailbox.display_name,
            PR_SEARCH_KEY: ("EX:" + dn.upper()).encode("cp1252") + b"\0",
            PR_EMS_AB_HOME_MDB: self.home_mdb,
            PR_EMS_AB_PROXY_ADDRESSES: ["SMTP:" + smtp]})
        self.entries.append(entry)
        return entry

    def add_distribution_list(self, alias: str, name: str, members=()) -> Entry:
        """A distribution list (display type DT_DISTLIST, object type MAPI_DISTLIST) in the Recipients container,
        whose PidTagAddressBookMember holds its members' DNs (MS-OXOABK 2.2.6.1), as NspiModLinkAtt keeps them."""
        dn = f"{self.recipients}/cn={alias}"
        entry = self.object(dn, {
            PR_ENTRYID: permanent_entry_id(DT_DISTLIST, dn), PR_DISPLAY_NAME: name, PR_DISPLAY_TYPE: DT_DISTLIST,
            PR_OBJECT_TYPE: MAPI_DISTLIST, PR_ADDRTYPE: "EX", PR_EMAIL_ADDRESS: dn, PR_ACCOUNT: alias,
            PR_TRANSMITABLE_DISPLAY_NAME: name, PR_SEARCH_KEY: ("EX:" + dn.upper()).encode("cp1252") + b"\0",
            PR_SMTP_ADDRESS: f"{alias}@example.com", PR_EMS_AB_PROXY_ADDRESSES: [f"SMTP:{alias}@example.com"],
            PR_EMS_AB_MEMBER: [self.server.dn(m) for m in members]})
        self.entries.append(entry)
        return entry

    def add_public_folder(self, folder, alias: str) -> Entry:
        """A directory object for a public folder (display type DT_FORUM), in the Recipients container's naming;
        the folder's PidTagAddressBookEntryId is its entry ID (MS-OXCFOLD 2.2.2.2.1.4)."""
        dn = f"{self.recipients}/cn={alias}"
        entry_id = permanent_entry_id(DT_FORUM, dn)
        entry = self.object(dn, {
            PR_ENTRYID: entry_id, PR_DISPLAY_NAME: folder.name, PR_DISPLAY_TYPE: DT_FORUM,
            PR_OBJECT_TYPE: MAPI_MAILUSER, PR_ADDRTYPE: "EX", PR_EMAIL_ADDRESS: dn, PR_ACCOUNT: alias,
            PR_TRANSMITABLE_DISPLAY_NAME: folder.name, PR_SEARCH_KEY: ("EX:" + dn.upper()).encode("cp1252") + b"\0"})
        folder.props[PR_ADDRESS_BOOK_ENTRYID] = entry_id
        return entry

    def hierarchy(self, unicode: bool) -> List[List[tuple]]:
        """The address book hierarchy table's rows, with MS-OXNSPI's columns in its order: the Global Address List
        (container ID 0) and the site's Recipients container."""
        rows = []
        for dn, name, flags, ident in ((self.gal, "Global Address List", AB_RECIPIENTS | AB_UNMODIFIABLE, 0),
                                       (self.recipients, "Recipients", AB_RECIPIENTS | AB_UNMODIFIABLE, 1)):
            rows.append([(PR_ENTRYID, permanent_entry_id(DT_CONTAINER, dn)), (PR_CONTAINER_FLAGS, flags),
                         (PR_DEPTH, 0), (PR_EMS_AB_CONTAINERID, ident),
                         (string_tag(PR_DISPLAY_NAME, unicode), name), (PR_EMS_AB_IS_MASTER, False)])
        return rows


def install(emu, server: ExchangeServer, address: str = "10.0.0.2") -> ExchangeServer:
    from . import network

    network.add_host(emu, server.name, address)
    rpcrt4.serve(emu, server.name, server)
    server.emu, server.address = emu, address
    return server


def made_now(done: list, message, now: int) -> None:
    """The messages the server's rules made for `message` (deferred action and deferred error messages, copies),
    as run_rules lists them in `done`, made at `now`: their PidTagCreationTime and PidTagLastModificationTime, which
    the server sets and clients only read (MS-OXCPRPT 2.2.1.4 and 2.2.1.6)."""
    from . import exstore

    for _rule, _action, made in done:
        if isinstance(made, exstore.Message) and made is not message:
            made.props[exstore.PR_CREATION_TIME] = made.props[exstore.PR_LAST_MODIFICATION_TIME] = now


def snapshot(server: ExchangeServer) -> bytes:
    """The server's state as bytes: its directory, mailboxes, stores, logs and connectors, as they are once every
    client has disconnected. The emulator it was installed in and the sessions open on it are left out; restore()
    gives a server to install() in a new emulator. For running one setup once and several clients after it."""
    import pickle

    state = dict(server.__dict__)
    emu, handles = state.pop("emu", None), state.pop("handles", None)
    server.__dict__.pop("emu", None), server.__dict__.pop("handles", None)
    try:
        return pickle.dumps(server)
    finally:
        if emu is not None:
            server.emu = emu
        server.handles = handles


def restore(data: bytes) -> ExchangeServer:
    """A server from snapshot(): no client connected, not yet installed in an emulator."""
    import pickle

    server = pickle.loads(data)
    server.handles = {}
    return server



# NspiGetTemplateInfo (MS-OXNSPI 3.1.4.1.18, MS-OXOABKT 2.2.2).
TI_TEMPLATE, TI_SCRIPT = 0x00000001, 0x00000004
PR_TEMPLATE_DATA = 0x00010102  # PidTagTemplateData
MAPI_E_UNKNOWN_CPID, MAPI_E_UNKNOWN_LCID = 0x8004011E, 0x8004011F  # InvalidCodepage, InvalidLocale
# The display template for a mail user, as MS-OXOABKT 4.2 gives it: one TRow per control (XPos, DeltaX, YPos, DeltaY,
# ControlType, ControlFlags, then the CNTRL's dwType and ulSize, then the string ulString points at).
MAIL_USER_TEMPLATE = (
    (0, 0, 0, 0, 8, 0xce4, 0, 0, 'General'),
    (6, 359, 3, 41, 6, 0, 0, 0, 'Name'),
    (12, 70, 15, 8, 0, 0, 0, 0, '&First:'),
    (83, 37, 13, 12, 1, 0, 0x3a06001e, 64, '*'),
    (123, 44, 15, 8, 0, 0, 0, 0, 'Ini&tials:'),
    (168, 15, 13, 12, 1, 0, 0x3a0a001e, 6, '*'),
    (189, 70, 15, 8, 0, 0, 0, 0, '&Last:'),
    (259, 100, 13, 12, 1, 0, 0x3a11001e, 64, '*'),
    (12, 70, 30, 8, 0, 0, 0, 0, 'Display&:'),
    (83, 100, 28, 12, 1, 0, 0x3001001e, 256, '*'),
    (189, 70, 30, 8, 0, 0, 0, 0, 'Al&ias:'),
    (259, 100, 28, 12, 1, 0, 0x3a00001e, 64, '*'),
    (12, 70, 50, 8, 0, 0, 0, 0, 'Add&ress:'),
    (83, 100, 48, 27, 1, 0x1, 0x3a29001e, 1024, '*'),
    (12, 70, 80, 8, 0, 0, 0, 0, 'Cit&y:'),
    (83, 100, 78, 12, 1, 0, 0x3a27001e, 128, '*'),
    (12, 70, 95, 8, 0, 0, 0, 0, '&State:'),
    (83, 100, 93, 12, 1, 0, 0x3a28001e, 128, '*'),
    (12, 70, 110, 8, 0, 0, 0, 0, '&Zip code:'),
    (83, 100, 108, 12, 1, 0, 0x3a2a001e, 40, '*'),
    (12, 70, 125, 8, 0, 0, 0, 0, 'Co&untry/Region:'),
    (83, 100, 123, 12, 1, 0, 0x3a26001e, 3, '*'),
    (189, 70, 50, 8, 0, 0, 0, 0, 'Titl&e:'),
    (259, 100, 48, 12, 1, 0, 0x3a17001e, 64, '*'),
    (189, 70, 65, 8, 0, 0, 0, 0, 'Co&mpany:'),
    (259, 100, 63, 12, 1, 0, 0x3a16001e, 64, '*'),
    (189, 70, 80, 8, 0, 0, 0, 0, '&Department:'),
    (259, 100, 78, 12, 1, 0, 0x3a18001e, 64, '*'),
    (189, 70, 95, 8, 0, 0, 0, 0, '&Office:'),
    (259, 100, 93, 12, 1, 0, 0x3a19001e, 128, '*'),
    (189, 70, 110, 8, 0, 0, 0, 0, 'Assista&nt:'),
    (259, 100, 108, 12, 1, 0, 0x3a30001e, 256, '*'),
    (189, 70, 125, 8, 0, 0, 0, 0, 'P&hone:'),
    (259, 100, 123, 12, 1, 0, 0x3a08001e, 64, '*'),
    (0, 0, 0, 0, 8, 0xce5, 0, 0, 'Organization'),
    (6, 359, 4, 8, 0, 0, 0, 0, '&Manager:'),
    (6, 359, 15, 20, 2, 0x2, 0x8005000d, 0, '*'),
    (6, 359, 37, 8, 0, 0, 0, 0, '&Direct reports:'),
    (6, 359, 48, 96, 2, 0, 0x800e000d, 0, '*'),
    (0, 0, 0, 0, 8, 0xce6, 0, 0, 'Phone/Notes'),
    (6, 359, 3, 80, 6, 0, 0, 0, 'Phone numbers'),
    (12, 70, 18, 8, 0, 0, 0, 0, 'Bu&siness:'),
    (83, 100, 16, 12, 1, 0, 0x3a08001e, 64, '*'),
    (189, 70, 18, 8, 0, 0, 0, 0, '&Home:'),
    (259, 100, 16, 12, 1, 0, 0x3a09001e, 64, '*'),
    (12, 70, 34, 8, 0, 0, 0, 0, 'Busi&ness 2:'),
    (83, 100, 32, 96, 12, 0x1, 0x3a1b101e, 64, '*'),
    (189, 70, 34, 8, 0, 0, 0, 0, 'H&ome 2:'),
    (259, 100, 32, 96, 12, 0x1, 0x3a2f101e, 64, '*'),
    (12, 70, 50, 8, 0, 0, 0, 0, '&Fax:'),
    (83, 100, 48, 12, 1, 0, 0x3a23001e, 64, '*'),
    (189, 70, 50, 8, 0, 0, 0, 0, '&Mobile:'),
    (259, 100, 48, 12, 1, 0, 0x3a1c001e, 64, '*'),
    (12, 70, 66, 8, 0, 0, 0, 0, 'Ass&istant:'),
    (83, 100, 64, 12, 1, 0, 0x3a2e001e, 64, '*'),
    (189, 70, 66, 8, 0, 0, 0, 0, 'Pa&ger:'),
    (259, 100, 64, 12, 1, 0, 0x3a21001e, 64, '*'),
    (6, 359, 90, 8, 0, 0, 0, 0, 'No&tes:'),
    (6, 359, 100, 43, 1, 0x1, 0x3004001e, 1024, '*'),
    (0, 0, 0, 0, 8, 0xce7, 0, 0, 'Member Of'),
    (6, 359, 4, 8, 0, 0, 0, 0, '&Group membership:'),
    (6, 359, 14, 132, 2, 0, 0x8008000d, 0, '*'),
    (0, 0, 0, 0, 8, 0xce8, 0, 0, 'E-mail Addresses'),
    (6, 359, 4, 8, 0, 0, 0, 0, '&E-mail addresses:'),
    (6, 359, 14, 132, 11, 0, 0x800f101e, 0, '*'),
)


def template_data(rows, code_page: int) -> bytes:
    """A TRowSet (MS-OXOABKT 2.2.2.1.1): Type 1, cRows, the TRows, then each control's string in the code page, which
    the TRow's ulString gives as an offset from the start of the TRowSet."""
    strings = [codepages.encode(text, code_page)[0] + bytes(1) for *_, text in rows]
    at, out = 8 + 36 * len(rows), [struct.pack("<II", 1, len(rows))]
    for (*fields, _), text in zip(rows, strings):
        out.append(struct.pack("<9I", *fields, at))
        at += len(text)
    return b"".join(out + strings)


class Interface:
    name = "?"

    def __init__(self, server: ExchangeServer):
        self.server = server

    def call(self, opnum: int, request: bytes, handles) -> bytes:
        """The reply to call `opnum`. The server's log gets (interface, opnum, request, reply)."""
        method = getattr(self, f"op{opnum}", None)
        entry = [self.name, opnum, request, None]
        self.server.log.append(entry)
        if method is None:
            raise NotImplementedError(f"{self.name} opnum {opnum}: request {request.hex()}")
        w = Writer()
        method(Reader(request), w)
        entry[3] = bytes(w.data)
        return entry[3]


# ----- the directory -------------------------------------------------------------------------------------------

PT_SHORT, PT_LONG, PT_ERROR, PT_BOOLEAN, PT_OBJECT, PT_STRING8, PT_UNICODE, PT_SYSTIME, PT_CLSID, PT_BINARY = (
    0x0002, 0x0003, 0x000A, 0x000B, 0x000D, 0x001E, 0x001F, 0x0040, 0x0048, 0x0102)
MV_FLAG = 0x1000
# The Retrieve Property Flags of NspiGetProps, NspiGetPropList and NspiQueryRows (MS-OXNSPI 2.2.1.11).
FSKIPOBJECTS, FEPHID = 0x00000001, 0x00000002
PR_ENTRYID, PR_DISPLAY_NAME, PR_DISPLAY_TYPE, PR_OBJECT_TYPE = 0x0FFF0102, 0x3001001E, 0x39000003, 0x0FFE0003
PR_CONTAINER_FLAGS, PR_DEPTH, PR_ADDRTYPE, PR_EMAIL_ADDRESS = 0x36000003, 0x30050003, 0x3002001E, 0x3003001E
PR_EMS_AB_CONTAINERID, PR_EMS_AB_IS_MASTER, PR_EMS_AB_PARENT_ENTRYID = 0xFFFD0003, 0xFFFB000B, 0xFFFC0102
PR_ACCOUNT, PR_SMTP_ADDRESS, PR_INSTANCE_KEY, PR_RECORD_KEY = 0x3A00001E, 0x39FE001E, 0x0FF60102, 0x0FF90102
PR_SEARCH_KEY, PR_TRANSMITABLE_DISPLAY_NAME = 0x300B0102, 0x3A20001E
PR_RECIPIENT_TYPE, PR_AUTO_RESPONSE_SUPPRESS = 0x0C150003, 0x3FDF0003
PR_ORIGINAL_SUBJECT, PR_REPORT_TEXT, PR_ORIGINATOR_NON_DELIVERY_REPORT_REQUESTED = 0x0049001E, 0x1001001E, 0x0C08000B
PR_ORIGINAL_SUBMIT_TIME, PR_PARENT_KEY, PR_SUBJECT_PREFIX = 0x004E0040, 0x00250102, 0x003D001E
PR_ORIGINAL_DISPLAY_TO, PR_ORIGINAL_DISPLAY_CC, PR_ORIGINAL_DISPLAY_BCC = 0x0074001E, 0x0073001E, 0x0072001E
PR_DISPLAY_TO, PR_DISPLAY_CC, PR_DISPLAY_BCC = 0x0E04001E, 0x0E03001E, 0x0E02001E
PR_NORMALIZED_SUBJECT, PR_CONVERSATION_TOPIC = 0x0E1D001E, 0x0070001E
PR_REPORT_TAG = 0x00310102
PR_NDR_REASON_CODE, PR_NDR_DIAG_CODE, PR_REPORT_TIME = 0x0C040003, 0x0C050003, 0x00320040
PR_NDR_STATUS_CODE = 0x0C200003  # PidTagNonDeliveryReportStatusCode (MS-OXPROPS 2.812)
# A non-delivery report's subject prefix and sender, as MAPI32 writes them (its strings 35 and 36); MS-OXOMSG 2.2.1.60
# gives the same prefix
NDR_PREFIX, NDR_SENDER = "Undeliverable: ", "System Administrator"
PR_ATTACH_FILENAME = 0x3704001E
PR_AUTO_FORWARDED = 0x0005000B  # PidTagAutoForwarded (MS-OXCMSG 2.2.1.20)
MAPI_ONE_OFF_UID = bytes.fromhex("812b1fa4bea310199d6e00dd010f5402")
# OP_BOUNCE's BounceCode values and their meanings (MS-OXORULE 2.2.5.1.2.5)
BOUNCE_CODES = {0x0D: "The message was rejected because it was too large.",
                0x1F: "The message was rejected because it cannot be displayed to the user.",
                0x26: "The message delivery was denied for other reasons."}
PR_EMS_AB_HOME_MDB, PR_EMS_AB_HOME_MTA = 0x8006001E, 0x8007001E
# The received-representing properties (MS-OXOMSG 2.2.1.23–2.2.1.27), which OP_DELEGATE sets
PR_RCVD_REPRESENTING_ENTRYID, PR_RCVD_REPRESENTING_NAME = 0x00430102, 0x0044001E
PR_RCVD_REPRESENTING_ADDRTYPE, PR_RCVD_REPRESENTING_EMAIL_ADDRESS = 0x0077001E, 0x0078001E
PR_RCVD_REPRESENTING_SEARCH_KEY = 0x00520102
PR_EMS_AB_PROXY_ADDRESSES, PR_EMS_AB_NETWORK_ADDRESS = 0x800F101E, 0x8170101E
AB_RECIPIENTS, AB_SUBCONTAINERS, AB_UNMODIFIABLE = 0x1, 0x2, 0x8
DT_MAILUSER, DT_FORUM, DT_CONTAINER = 0x0, 0x2, 0x100  # MS-OXNSPI 2.2.1.3: DT_FORUM is a public folder
DT_DISTLIST = 0x1
# Link properties (MS-OXPROPS): PidTagAddressBookMember and PidTagAddressBookPublicDelegates, PtypEmbeddedTable
PR_EMS_AB_MEMBER, PR_EMS_AB_PUBLIC_DELEGATES = 0x8009000D, 0x8015000D
NSPI_DELETE = 0x1  # NspiModLinkAtt's fDelete (MS-OXNSPI 2.2.1.15)
E_INVALIDARG, E_ACCESSDENIED = 0x80070057, 0x80070005
PR_ADDRESS_BOOK_ENTRYID = 0x663B0102
MAPI_MAILUSER, MAPI_ABCONT, MAPI_DISTLIST = 6, 4, 8
GUID_NSPI = bytes([0xDC, 0xA7, 0x40, 0xC8, 0xC0, 0x42, 0x10, 0x1A, 0xB4, 0xB9, 0x08, 0x00, 0x2B, 0x2F, 0xE1, 0x82])
MID_BEGINNING_OF_TABLE, MID_CURRENT, MID_END_OF_TABLE = 0, 1, 2
MID_UNRESOLVED, MID_AMBIGUOUS, MID_RESOLVED = 0, 1, 2
CP_WINUNICODE = 0x4B0
# The code pages whose 8-bit strings the server converts to and from Unicode (codepages.py's tables, and Python's
# for the double-byte ones), so the code pages it serves NSPI connections in (MS-OXNSPI 3.1.4.1.1 rule 5).
SERVED_CODE_PAGES = frozenset(codepages.DECODE) | frozenset(codepages.LEAD_BYTES)
NSPI_UNICODE_STRINGS, NSPI_ADDRESS_CREATION_TEMPLATES = 0x4, 0x2
MAPI_E_OUT_OF_RESOURCES, MAPI_E_INVALID_BOOKMARK = 0x8007000E, 0x80040405


def one_off_entry_id(name: str, address_type: str, address: str) -> bytes:
    """A one-off entry ID (MS-OXCDATA 2.2.5.1): flags, MAPI's one-off provider UID, version 0 and flags 0 (8-bit
    strings), then the display name, address type and address, each ended by a NUL."""
    return (bytes(4) + MAPI_ONE_OFF_UID + bytes(4)
            + b"".join(text.encode("cp1252") + b"\0" for text in (name, address_type, address)))


def permanent_entry_id(display_type: int, dn: str) -> bytes:
    """MS-OXNSPI's PermanentEntryID: type 0, GUID_NSPI, version 1, the display type and the DN."""
    return b"\0\0\0\0" + GUID_NSPI + struct.pack("<II", 1, display_type) + dn.encode("cp1252") + b"\0"


@dataclass
class Entry:
    """An object in the directory: its Minimal Entry ID, DN and properties ({tag: value})."""
    mid: int
    dn: str
    props: Dict[int, object]


def string_tag(tag: int, unicode: bool) -> int:
    """A string property's tag as the client asked for it: PT_UNICODE or PT_STRING8."""
    if tag & 0xFFFF in (PT_STRING8, PT_UNICODE):
        return (tag & 0xFFFF0000) | (PT_UNICODE if unicode else PT_STRING8)
    if tag & 0xFFFF in (PT_STRING8 | MV_FLAG, PT_UNICODE | MV_FLAG):
        return (tag & 0xFFFF0000) | MV_FLAG | (PT_UNICODE if unicode else PT_STRING8)
    return tag


# ----- NSPI's types in NDR --------------------------------------------------------------------------------------


def put_value(w: Writer, tag: int, value, deferred: list) -> None:
    """A PropertyValue_r: its tag, ulReserved, the union's discriminant (the tag's type) and its arm. What the arm
    points to is added to `deferred`, (kind, value), for after the array the value is in."""
    kind = tag & 0xFFFF
    w.u32(tag), w.u32(0), w.u32(kind)
    if kind == PT_SHORT:
        w.put(0x06, value)
    elif kind in (PT_LONG, PT_ERROR, PT_OBJECT, 0x0001):
        w.u32(value)
    elif kind == PT_BOOLEAN:
        w.u16(1 if value else 0)
    elif kind in (PT_STRING8, PT_UNICODE, PT_CLSID):
        w.pointer(True)
        deferred.append((kind, value))
    elif kind == PT_BINARY:
        w.u32(len(value))
        w.pointer(True)
        deferred.append((kind, value))
    elif kind == PT_SYSTIME:
        w.u32(value & 0xFFFFFFFF), w.u32(value >> 32)
    elif kind & MV_FLAG:
        w.u32(len(value))
        w.pointer(True)
        deferred.append((kind, value))
    else:
        raise NotImplementedError(f"property type {kind:#x}")


def put_pointee(w: Writer, kind: int, value) -> None:
    if kind == PT_STRING8:  # in the call's code page (MS-OXNSPI 3.1.4.3.3)
        w.cstring(codepages.encode(value, w.code_page)[0])
    elif kind == PT_UNICODE:
        w.wstring(value)
    elif kind == PT_CLSID:
        w.bytes(value)
    elif kind == PT_BINARY:
        w.u32(len(value))
        w.bytes(value)
    elif kind & MV_FLAG:
        single = kind & ~MV_FLAG
        w.u32(len(value))
        if single in (PT_STRING8, PT_UNICODE):
            for _ in value:
                w.pointer(True)
            for item in value:
                put_pointee(w, single, item)
        elif single == PT_BINARY:
            for item in value:
                w.u32(len(item)), w.pointer(True)
            for item in value:
                put_pointee(w, PT_BINARY, item)
        elif single == PT_LONG:
            for item in value:
                w.u32(item)
        else:
            raise NotImplementedError(f"multi-valued type {kind:#x}")


def put_props(w: Writer, props: List[tuple]) -> None:
    """A PropertyRow_r's lpProps, once its row is written: the array of PropertyValue_r, then what they point to."""
    w.u32(len(props))
    deferred: list = []
    for tag, value in props:
        put_value(w, tag, value, deferred)
    for kind, value in deferred:
        put_pointee(w, kind, value)


def put_row_body(w: Writer, props: List[tuple]) -> None:
    """A PropertyRow_r on its own (what NspiGetProps returns): Reserved, cValues, lpProps, then the values."""
    w.u32(0), w.u32(len(props))
    w.pointer(True)
    put_props(w, props)


def put_rowset(w: Writer, rows: Optional[List[List[tuple]]]) -> None:
    """[out] PropertyRowSet_r**: the unique pointer, then the conformant struct (cRows hoisted as its maximum count),
    the rows, then each row's values."""
    if not w.pointer(rows is not None):
        return
    w.u32(len(rows)), w.u32(len(rows))
    for props in rows:
        w.u32(0), w.u32(len(props))
        w.pointer(True)
    for props in rows:
        put_props(w, props)


def put_tags(w: Writer, tags: Optional[List[int]]) -> None:
    """[out] PropertyTagArray_r**: cValues + 1 as the maximum count, cValues, offset 0 and cValues as the variance."""
    if not w.pointer(tags is not None):
        return
    w.u32(len(tags) + 1), w.u32(len(tags)), w.u32(0), w.u32(len(tags))
    for tag in tags:
        w.u32(tag)


def get_tags(r: Reader) -> Optional[List[int]]:
    """[in, unique] PropertyTagArray_r*."""
    if not r.pointer():
        return None
    maximum, count, offset, actual = r.u32(), r.u32(), r.u32(), r.u32()
    return [r.u32() for _ in range(actual)]


def run_deferred(r: Reader, deferred: list) -> None:
    """Read what embedded pointers point to, in order, each with its own nested deferrals."""
    for read in deferred:
        nested: list = []
        read(nested)
        run_deferred(r, nested)


def get_value(r: Reader, deferred: list) -> list:
    """A PropertyValue_r's inline part: [tag, value]. What the value points to is read from `deferred`."""
    tag = r.u32()
    r.u32()
    kind = r.u32()
    out = [tag, None]

    def later(read):
        deferred.append(lambda nested: out.__setitem__(1, read(nested)))

    if kind == PT_SHORT:
        out[1] = struct.unpack("<h", struct.pack("<H", r.u16()))[0]
    elif kind == PT_BOOLEAN:
        out[1] = bool(r.u16())
    elif kind in (PT_LONG, PT_ERROR, PT_OBJECT, 0x0001):
        out[1] = r.u32()
    elif kind == PT_SYSTIME:
        low, high = r.u32(), r.u32()
        out[1] = low | high << 32
    elif kind in (PT_STRING8, PT_UNICODE, PT_CLSID):
        if r.pointer():
            later(lambda nested: get_pointee(r, kind))
    elif kind == PT_BINARY or kind & MV_FLAG:
        r.u32()
        if r.pointer():
            later(lambda nested: get_pointee(r, kind))
    else:
        raise NotImplementedError(f"property type {kind:#x}")
    return out


def get_pointee(r: Reader, kind: int):
    if kind == PT_STRING8:  # in the call's code page (MS-OXNSPI 3.1.4.3.4)
        return codepages.decode(r.cstring(), r.code_page)
    if kind == PT_UNICODE:
        return r.wstring()
    if kind == PT_CLSID:
        return r.bytes(16)
    if kind == PT_BINARY:
        return r.bytes(r.u32())
    single, count = kind & ~MV_FLAG, r.u32()
    if single in (PT_STRING8, PT_UNICODE, PT_CLSID):
        present = [r.pointer() for _ in range(count)]
        return [get_pointee(r, single) if p else None for p in present]
    if single == PT_BINARY:
        sizes = [(r.u32(), r.pointer()) for _ in range(count)]
        return [get_pointee(r, PT_BINARY) if p else None for _, p in sizes]
    if single == PT_SHORT:
        return [r.u16() for _ in range(count)]
    if single == PT_LONG:
        return [r.u32() for _ in range(count)]
    if single == PT_SYSTIME:
        return [r.u32() | r.u32() << 32 for _ in range(count)]
    raise NotImplementedError(f"multi-valued type {kind:#x}")


RES_AND, RES_OR, RES_NOT, RES_CONTENT, RES_PROPERTY, RES_COMPAREPROPS, RES_BITMASK, RES_SIZE, RES_EXIST, RES_SUB = \
    range(10)


def get_restriction_inline(r: Reader, deferred: list) -> dict:
    """A Restriction_r's inline part: rt, the union's discriminant and its arm."""
    rt = r.u32()
    r.u32()
    res = {"rt": rt}
    if rt in (RES_AND, RES_OR):
        count = r.u32()
        res["list"] = []
        if r.pointer():
            def items(nested):
                r.u32()
                res["list"] = [get_restriction_inline(r, nested) for _ in range(count)]
            deferred.append(items)
    elif rt in (RES_NOT, RES_SUB):
        if rt == RES_SUB:
            res["subobject"] = r.u32()
        if r.pointer():
            deferred.append(lambda nested: res.__setitem__("res", get_restriction_inline(r, nested)))
    elif rt in (RES_CONTENT, RES_PROPERTY):
        res["op"], res["tag"] = r.u32(), r.u32()
        if r.pointer():
            deferred.append(lambda nested: res.__setitem__("prop", get_value(r, nested)))
    else:
        res["op"], res["tag"], res["value"] = r.u32(), r.u32(), r.u32()
    return res


def get_restriction(r: Reader) -> Optional[dict]:
    """[in, unique] Restriction_r*."""
    if not r.pointer():
        return None
    deferred: list = []
    res = get_restriction_inline(r, deferred)
    run_deferred(r, deferred)
    return res


def get_stat(r: Reader) -> List[int]:
    return [r.u32() for _ in range(9)]


def put_stat(w: Writer, stat: List[int]) -> None:
    for value in stat:
        w.u32(value)


PR_ANR = 0x360C001E
SORT_DISPLAY_NAME = 0
STAT_CONTAINER, STAT_CURRENT, STAT_DELTA, STAT_NUMPOS, STAT_TOTAL, STAT_CODEPAGE = 1, 2, 3, 4, 5, 6
MAPI_E_TABLE_TOO_BIG, MAPI_E_TOO_COMPLEX = 0x80040403, 0x80040117


def ephemeral_entry_id(guid: bytes, display_type: int, mid: int) -> bytes:
    """MS-OXNSPI's EphemeralEntryID: type 0x87, the server's GUID, version 1, the display type and the MId."""
    return b"\x87\0\0\0" + guid + struct.pack("<III", 1, display_type, mid)


class Nspi(Interface):
    """The directory (MS-OXNSPI)."""
    name = "NSPI"

    def __init__(self, server: ExchangeServer):
        super().__init__(server)
        self.version = 1  # the address book hierarchy table's

    def session(self, r: Reader) -> dict:
        wire = r.context()
        state = self.server.handles.get(wire)
        if state is None:
            raise rpcrt4.RpcFault(rpcrt4.RPC_X_SS_CONTEXT_DAMAGED)
        return state

    def op0(self, r: Reader, w: Writer) -> None:
        """NspiBind(dwFlags, [in] STAT*, [in, out, unique] FlatUID_r* pServerGuid, [out] NSPI_HANDLE*)."""
        flags = r.u32()
        stat = get_stat(r)
        has_guid = r.pointer()
        if has_guid:
            r.bytes(16)
        if stat[STAT_CODEPAGE] != CP_WINUNICODE and stat[STAT_CODEPAGE] not in SERVED_CODE_PAGES:
            # Rule 5: "If the server will not service connections using that code page, the server MUST return
            # the error code "InvalidCodepage"" (rule 1 leaves CP_WINUNICODE undefined; this server binds)
            w.pointer(False), w.context(bytes(20)), w.u32(MAPI_E_UNKNOWN_CPID)
            return
        if w.pointer(has_guid):
            w.bytes(self.server.guid)
        w.context(self.server.new_handle({"stat": stat, "flags": flags}))
        w.u32(0)

    def op1(self, r: Reader, w: Writer) -> None:
        """NspiUnbind([in, out] NSPI_HANDLE*, Reserved): 1, UnbindSuccess."""
        wire = r.context()
        self.server.handles.pop(wire, None)
        w.context(bytes(20))
        w.u32(1)

    def op12(self, r: Reader, w: Writer) -> None:
        """NspiGetSpecialTable(handle, dwFlags, [in] STAT*, [in, out] DWORD* lpVersion, [out] PropertyRowSet_r**)."""
        self.session(r)
        flags = r.u32()
        stat = get_stat(r)
        self.strings(r, w, stat[STAT_CODEPAGE])
        version = r.u32()
        unicode = bool(flags & NSPI_UNICODE_STRINGS) or stat[6] == CP_WINUNICODE
        if flags & NSPI_ADDRESS_CREATION_TEMPLATES:
            w.u32(version)
            put_rowset(w, [])
        else:
            w.u32(self.version)
            put_rowset(w, [] if version == self.version else self.server.directory.hierarchy(unicode))
        w.u32(0)


    def op14(self, r: Reader, w: Writer) -> None:
        """NspiModLinkAtt(handle, dwFlags, ulPropTag, dwMId, [in] BinaryArray_r* lpEntryIds) (MS-OXNSPI 3.1.4.1.15):
        adds the objects the entry IDs name to a link property of one object, or with fDelete removes them. Only
        PidTagAddressBookMember of a distribution list and PidTagAddressBookPublicDelegates of a mail user may be
        changed. The property keeps the objects' DNs, as NspiGetMatches reads them."""
        self.session(r)
        flags, tag, mid = r.u32(), r.u32(), r.u32()
        count = r.u32()
        r.pointer()
        r.u32()  # the conformant array's count
        sizes = [(r.u32(), r.pointer()) for _ in range(count)]
        ids = [r.bytes(r.u32()) if present else b"" for _, present in sizes]
        target = self.entry(mid)
        if tag not in (PR_EMS_AB_MEMBER, PR_EMS_AB_PUBLIC_DELEGATES):
            w.u32(MAPI_E_NOT_FOUND)
            return
        if target is None:
            w.u32(E_INVALIDARG)
            return
        wanted = DT_DISTLIST if tag == PR_EMS_AB_MEMBER else DT_MAILUSER
        if target.props.get(PR_DISPLAY_TYPE) != wanted:
            w.u32(E_ACCESSDENIED)
            return
        dns = []
        for entry_id in ids:
            named = self.named(entry_id)
            if named is None:
                w.u32(E_ACCESSDENIED)  # it can't apply what it can't find (rule 8)
                return
            dns.append(named.dn)
        values = list(target.props.get(tag, []))
        for dn in dns:
            present = any(v.lower() == dn.lower() for v in values)
            if flags & NSPI_DELETE and present:
                values = [v for v in values if v.lower() != dn.lower()]
            elif not flags & NSPI_DELETE and not present:
                values.append(dn)
        target.props[tag] = values
        w.u32(0)

    def named(self, entry_id: bytes) -> Optional[Entry]:
        """The object an Ephemeral (type 0x87, by MId) or Permanent (type 0, by DN) entry ID names."""
        if entry_id[:1] == b"\x87" and len(entry_id) >= 32:
            return self.entry(struct.unpack_from("<I", entry_id, 28)[0])
        if entry_id[:4] == bytes(4) and len(entry_id) > 28:
            dn = entry_id[28:].split(b"\0", 1)[0].decode("cp1252").lower()
            return next((e for e in self.server.directory.objects if e.dn.lower() == dn), None)
        return None

    # ----- tables --------------------------------------------------------------------------------------------

    def unicode(self, stat: List[int]) -> bool:
        return stat[STAT_CODEPAGE] == CP_WINUNICODE

    @staticmethod
    def strings(r: Reader, w: Writer, code_page: int) -> None:
        """The call's 8-bit strings, in and out, are in `code_page`, its pStat's CodePage or its dwCodePage (MS-OXNSPI
        3.1.4.3.3, 3.1.4.3.4). CP_WINUNICODE asks for Unicode strings, and a call that still has 8-bit ones (a
        restriction's or ANR's PtypString8 value) gets them in 1252, the code page of the server's own text."""
        r.code_page = w.code_page = code_page if code_page in SERVED_CODE_PAGES else 1252

    def entry(self, mid: int) -> Optional[Entry]:
        for entry in self.server.directory.objects:
            if entry.mid == mid:
                return entry
        return None

    def row(self, entry: Entry, tags: List[int], unicode: bool, ephemeral: bool) -> List[tuple]:
        """The entry's values for `tags`: a string in the type asked for, and PT_ERROR MAPI_E_NOT_FOUND for a
        property it hasn't got."""
        out = []
        for tag in tags:
            base = tag & 0xFFFF0000
            value = next((v for t, v in entry.props.items() if t & 0xFFFF0000 == base), None)
            if base == PR_ENTRYID & 0xFFFF0000 and ephemeral:
                value = ephemeral_entry_id(self.server.guid, entry.props[PR_DISPLAY_TYPE], entry.mid)
            elif base == PR_INSTANCE_KEY & 0xFFFF0000:
                value = struct.pack("<I", entry.mid)
            elif base == PR_RECORD_KEY & 0xFFFF0000:
                value = entry.props[PR_ENTRYID]
            elif isinstance(value, list) and any(t & 0xFFFF0000 == base and t & 0xFFFF == PT_OBJECT
                                                 for t in entry.props):
                # A PtypEmbeddedTable property: in a row, PROP_VAL_UNION's lReserved arm, which "All clients and
                # servers MUST set" to 0 (MS-OXNSPI 2.2.2.11). The list is opened with NspiGetMatches on the object's
                # MId (pStat's CurrentRec), not with this value.
                value = 0
            if value is None:
                out.append((base | PT_ERROR, MAPI_E_NOT_FOUND))
            elif tag & 0xFFFF in (PT_STRING8, PT_UNICODE) or tag & 0xFFFF in (PT_STRING8 | MV_FLAG,
                                                                             PT_UNICODE | MV_FLAG):
                out.append((tag, value))
            else:
                stored = next(t for t in (tag, PR_ENTRYID, PR_INSTANCE_KEY, PR_RECORD_KEY, *entry.props)
                              if t & 0xFFFF0000 == base)
                out.append((tag if tag & 0xFFFF else stored, value))
        return out

    def matches(self, res: dict, entry: Entry) -> bool:
        rt = res["rt"]
        if rt == RES_AND:
            return all(self.matches(r, entry) for r in res["list"])
        if rt == RES_OR:
            return any(self.matches(r, entry) for r in res["list"])
        if rt == RES_NOT:
            return not self.matches(res["res"], entry)
        if rt == RES_EXIST:
            return any(t & 0xFFFF0000 == res["tag"] & 0xFFFF0000 for t in entry.props)
        if rt == RES_PROPERTY and res["tag"] & 0xFFFF0000 == PR_ANR & 0xFFFF0000:
            # Ambiguous name resolution: a prefix of the display name, a word in it, the alias or the address.
            # The entry's DN (legacyExchangeDN) matches only whole: MS-NSPI's glossary defines ANR as the LDAP
            # (anr=value) search; MS-ADTS's "Ambiguous Name Resolution" rewrites it with "an exact match ... on the
            # legacyExchangeDN attribute" when that attribute is in the ANR set; and MS-ADA1's legacyExchangeDN has
            # fANR in its searchFlags and syntax 2.5.5.4 (String(Teletex)), which compares without regard to case.
            text = (res["prop"][1] or "").lower()
            if text and text == entry.dn.lower():
                return True
            names = [entry.props.get(PR_DISPLAY_NAME, ""), entry.props.get(PR_ACCOUNT, ""),
                     entry.props.get(PR_SMTP_ADDRESS, "")]
            words = [w for n in names for w in n.lower().replace("@", " ").split()]
            return any(n.lower().startswith(text) for n in names) or any(w.startswith(text) for w in words)
        if rt in (RES_PROPERTY, RES_CONTENT):
            want = res["prop"][1]
            have = next((v for t, v in entry.props.items() if t & 0xFFFF0000 == res["tag"] & 0xFFFF0000), None)
            if have is None:
                return False
            if isinstance(have, str) and isinstance(want, str):
                have, want = have.lower(), want.lower()
            if rt == RES_CONTENT:
                fuzzy = res["op"] & 0xF
                return have == want if fuzzy == 0 else (want in have if fuzzy == 1 else have.startswith(want))
            ops = {0: lambda a, b: a < b, 1: lambda a, b: a <= b, 2: lambda a, b: a > b, 3: lambda a, b: a >= b,
                   4: lambda a, b: a == b, 5: lambda a, b: a != b}
            return ops[res["op"]](have, want)
        raise NotImplementedError(f"restriction type {rt}")

    def op5(self, r: Reader, w: Writer) -> None:
        """NspiGetMatches(handle, Reserved1, [in, out] STAT*, [in, unique] PropertyTagArray_r* pReserved,
        Reserved2, [in, unique] Restriction_r* Filter, [in, unique] PropertyName_r* lpPropName, ulRequested,
        [out] PropertyTagArray_r** ppOutMIds, [in, unique] PropertyTagArray_r* pPropTags, [out] PropertyRowSet_r**)."""
        self.session(r)
        r.u32()
        stat = get_stat(r)
        self.strings(r, w, stat[STAT_CODEPAGE])
        get_tags(r)
        r.u32()
        res = get_restriction(r)
        if r.pointer():
            raise NotImplementedError("NspiGetMatches with lpPropName")
        requested = r.u32()
        tags = get_tags(r)
        if res is None:  # the objects a property of one object refers to (MS-OXNSPI 3.1.4.1.10, 8 and 11-16)
            target = next((e for e in self.server.directory.objects if e.mid == stat[STAT_CURRENT]), None)
            if target is None:
                put_stat(w, stat), put_tags(w, None), put_rowset(w, None), w.u32(MAPI_E_CALL_FAILED)
                return
            # A link property holds the DNs of the objects it refers to (the directory keeps them as a list).
            linked = target.props.get(stat[STAT_CONTAINER], [])
            by_dn = {e.dn.lower(): e for e in self.server.directory.objects}
            found = sorted((by_dn[dn.lower()] for dn in linked if dn.lower() in by_dn),
                           key=lambda e: e.props.get(PR_DISPLAY_NAME, "").lower())
            stat[STAT_CONTAINER] = stat[STAT_CURRENT]
        else:
            found = sorted((e for e in self.server.directory.entries if self.matches(res, e)),
                           key=lambda e: e.props.get(PR_DISPLAY_NAME, "").lower())
        if len(found) > requested:
            put_stat(w, stat), put_tags(w, None), put_rowset(w, None), w.u32(MAPI_E_TABLE_TOO_BIG)
            return
        put_stat(w, stat)
        put_tags(w, [e.mid for e in found])
        unicode = self.unicode(stat)
        put_rowset(w, None if tags is None else [self.row(e, tags, unicode, True) for e in found])
        w.u32(0)


    def table(self, stat: List[int]) -> Optional[List[Entry]]:
        """The container pStat names, in display-name order: the Global Address List (0) and Recipients (1) both
        hold every mailbox."""
        if stat[STAT_CONTAINER] not in (0, 1):
            return None
        return sorted(self.server.directory.entries, key=lambda e: e.props.get(PR_DISPLAY_NAME, "").lower())

    def position(self, stat: List[int], rows: List[Entry]) -> int:
        current = stat[STAT_CURRENT]
        if current == MID_BEGINNING_OF_TABLE:
            at = 0
        elif current == MID_END_OF_TABLE:
            at = len(rows)
        else:
            at = next((i for i, e in enumerate(rows) if e.mid == current), 0)
        return max(0, min(len(rows), at + struct.unpack("<i", struct.pack("<I", stat[STAT_DELTA]))[0]))

    def move(self, stat: List[int], rows: List[Entry], at: int) -> None:
        """Leave pStat at row `at`: its CurrentRec, Delta 0, NumPos and TotalRecs (NspiUpdateStat)."""
        stat[STAT_CURRENT] = rows[at].mid if at < len(rows) else MID_END_OF_TABLE
        stat[STAT_DELTA], stat[STAT_NUMPOS], stat[STAT_TOTAL] = 0, at, len(rows)

    DEFAULT_COLUMNS = [PR_EMS_AB_CONTAINERID, PR_OBJECT_TYPE, PR_DISPLAY_TYPE, PR_DISPLAY_NAME, 0x3A1A001E,
                       0x3A18001E, 0x3A19001E]

    def op2(self, r: Reader, w: Writer) -> None:
        """NspiUpdateStat(handle, Reserved, [in, out] STAT*, [in, out, unique] long* plDelta)."""
        self.session(r)
        r.u32()
        stat = get_stat(r)
        self.strings(r, w, stat[STAT_CODEPAGE])
        has_delta = r.pointer()
        if has_delta:
            r.u32()
        rows = self.table(stat)
        if rows is None:
            put_stat(w, stat), w.pointer(has_delta) and w.u32(0), w.u32(MAPI_E_INVALID_BOOKMARK)
            return
        start = self.position(stat, [e for e in rows]) - struct.unpack("<i", struct.pack("<I", stat[STAT_DELTA]))[0]
        at = self.position(stat, rows)
        self.move(stat, rows, at)
        put_stat(w, stat)
        if w.pointer(has_delta):
            w.u32((at - start) & 0xFFFFFFFF)
        w.u32(0)

    def op3(self, r: Reader, w: Writer) -> None:
        """NspiQueryRows(handle, dwFlags, [in, out] STAT*, dwETableCount, [in, unique, size_is] DWORD* lpETable,
        Count, [in, unique] PropertyTagArray_r* pPropTags, [out] PropertyRowSet_r**)."""
        self.session(r)
        flags = r.u32()
        stat = get_stat(r)
        self.strings(r, w, stat[STAT_CODEPAGE])
        r.u32()
        table = None
        if r.pointer():
            table = [r.u32() for _ in range(r.u32())]
        count = r.u32()
        tags = get_tags(r) or self.DEFAULT_COLUMNS
        unicode = self.unicode(stat)
        if table is not None:
            found = [self.entry(mid) for mid in table[:count]]
            put_stat(w, stat)
            put_rowset(w, [self.row(e, tags, unicode, bool(flags & 2)) if e else
                           [((t & 0xFFFF0000) | PT_ERROR, MAPI_E_NOT_FOUND) for t in tags] for e in found])
            w.u32(0)
            return
        rows = self.table(stat)
        if rows is None:
            put_stat(w, stat), put_rowset(w, None), w.u32(MAPI_E_INVALID_BOOKMARK)
            return
        at = self.position(stat, rows)
        chosen = rows[at:at + count]
        self.move(stat, rows, at + len(chosen))
        put_stat(w, stat)
        put_rowset(w, [self.row(e, tags, unicode, bool(flags & 2)) for e in chosen])
        w.u32(0)

    def op4(self, r: Reader, w: Writer) -> None:
        """NspiSeekEntries(handle, Reserved, [in, out] STAT*, [in] PropertyValue_r* pTarget, [in, unique]
        PropertyTagArray_r* lpETable, [in, unique] PropertyTagArray_r* pPropTags, [out] PropertyRowSet_r**)
        (MS-OXNSPI 3.1.4.1.9): the first row whose display name is at or after pTarget's, in the table's sort
        order. pStat is moved to it, and with pPropTags the rows from it on are returned as NspiQueryRows
        would; for a container, how many is the server's choice, and this one returns them all."""
        self.session(r)
        r.u32()
        stat = get_stat(r)
        self.strings(r, w, stat[STAT_CODEPAGE])
        deferred: list = []
        target = get_value(r, deferred)
        run_deferred(r, deferred)
        explicit = get_tags(r)
        tags = get_tags(r)
        rows = ([e for e in map(self.entry, explicit) if e] if explicit is not None else self.table(stat))

        def fail(code):
            put_stat(w, stat), put_rowset(w, None), w.u32(code)
        if rows is None:
            return fail(MAPI_E_INVALID_BOOKMARK)
        if stat[0] != 0 or target[0] & 0xFFFF0000 != PR_DISPLAY_NAME & 0xFFFF0000:  # SortTypeDisplayName
            return fail(MAPI_E_CALL_FAILED)
        sought = (target[1] or "").lower()
        at = next((i for i, e in enumerate(rows) if e.props.get(PR_DISPLAY_NAME, "").lower() >= sought), None)
        if at is None:
            return fail(MAPI_E_NOT_FOUND)
        stat[STAT_CURRENT], stat[STAT_NUMPOS], stat[STAT_TOTAL] = rows[at].mid, at, len(rows)
        put_stat(w, stat)
        unicode = self.unicode(stat)
        put_rowset(w, None if tags is None else [self.row(e, tags, unicode, False) for e in rows[at:]])
        w.u32(0)

    def op7(self, r: Reader, w: Writer) -> None:
        """NspiDNToMId(handle, Reserved, [in] StringsArray_r* pNames, [out] PropertyTagArray_r** ppOutMIds)."""
        self.session(r)
        r.u32()
        r.u32()
        count = r.u32()
        present = [r.pointer() for _ in range(count)]
        names = [r.cstring().decode("cp1252") if p else None for p in present]
        by_dn = {e.dn.lower(): e.mid for e in self.server.directory.objects}
        put_tags(w, [by_dn.get((n or "").lower(), 0) for n in names])
        w.u32(0)

    def op17(self, r: Reader, w: Writer) -> None:
        """NspiGetNamesFromIDs(handle, Reserved, [in, unique] FlatUID_r* lpguid, [in, unique] PropertyTagArray_r*
        pPropTags, [out] PropertyTagArray_r** ppReturnedPropTags, [out] PropertyNameSet_r** ppNames) (MS-NSPI
        3.1.4.16). This server's one property set is PS_MAPI, whose members are the proptags with IDs below 0x8000
        (MS-OXCDATA 2.6.1); a proptag of a set asked about is named (that set, the proptag as its lID), any other
        (NULL, 0) (rule 7). With no proptags it lists a set's own (rules 5.2, 9), but NotSupported for PS_MAPI
        (rule 3), none of PS_MAPI's when no set is named (rule 6), and ppReturnedPropTags is NULL when no set is
        named or proptags were given (rule 10)."""
        from .exstore import PS_MAPI

        self.session(r)
        r.u32()
        guid = r.bytes(16) if r.pointer() else None
        tags = get_tags(r)
        if tags is None and guid == PS_MAPI:
            w.pointer(False), w.pointer(False), w.u32(MAPI_E_NO_SUPPORT)
            return
        names = []
        for tag in tags or []:
            ours = tag >> 16 < 0x8000 and guid in (None, PS_MAPI)
            names.append((PS_MAPI, tag) if ours else (None, 0))
        put_tags(w, [] if tags is None and guid is not None else None)
        if w.pointer(True):
            w.u32(len(names)), w.u32(len(names))
            for set_guid, lid in names:
                w.pointer(set_guid is not None), w.u32(0), w.u32(lid)
            for set_guid, _ in names:
                if set_guid is not None:
                    w.bytes(set_guid)
        w.u32(0)

    def op19(self, r: Reader, w: Writer) -> None:
        """NspiResolveNames(handle, Reserved, [in] STAT*, [in, unique] PropertyTagArray_r* pPropTags,
        [in] StringsArray_r* paStr, [out] PropertyTagArray_r** ppMIds, [out] PropertyRowSet_r** ppRows). ANR on
        each string (MS-OXNSPI 3.1.4.7) with this directory's ANR (`matches` with PR_ANR, as NspiGetMatches uses):
        no entry gives MID_UNRESOLVED, more than one MID_AMBIGUOUS, and one entry MID_RESOLVED and a row of
        pPropTags in ppRows. ppMIds holds these ANR outcomes (3.1.4.7: "the result of the ANR process is the Minimal
        Entry ID with the value MID_RESOLVED"), not the entry's own Minimal Entry ID: EMSABP32 takes the next row of
        ppRows for each MID_RESOLVED. A null or empty string is MID_UNRESOLVED."""
        self.session(r)
        r.u32()
        stat = get_stat(r)
        self.strings(r, w, stat[STAT_CODEPAGE])
        tags = get_tags(r) or self.DEFAULT_COLUMNS
        r.u32()
        count = r.u32()
        present = [r.pointer() for _ in range(count)]
        names = [codepages.decode(r.cstring(), r.code_page) if p else None for p in present]
        if stat[STAT_CONTAINER] not in (0, 1):
            w.pointer(False), w.pointer(False), w.u32(MAPI_E_INVALID_BOOKMARK)
            return
        mids, rows = [], []
        for name in names:
            found = [e for e in self.server.directory.entries
                     if name and self.matches({"rt": RES_PROPERTY, "tag": PR_ANR, "prop": (PR_ANR, name)}, e)]
            if len(found) == 1:
                mids.append(MID_RESOLVED)
                rows.append(self.row(found[0], tags, self.unicode(stat), True))
            else:
                mids.append(MID_AMBIGUOUS if found else MID_UNRESOLVED)
        put_tags(w, mids)
        put_rowset(w, rows)
        w.u32(0)

    def op9(self, r: Reader, w: Writer) -> None:
        """NspiGetProps(handle, dwFlags, [in] STAT*, [in, unique] PropertyTagArray_r* pPropTags,
        [out] PropertyRow_r** ppRows): the object at CurrentRec. ErrorsReturned if a property isn't there."""
        self.session(r)
        flags = r.u32()
        stat = get_stat(r)
        self.strings(r, w, stat[STAT_CODEPAGE])
        tags = get_tags(r)
        entry = self.entry(stat[STAT_CURRENT])
        if entry is None:
            w.pointer(False), w.u32(MAPI_E_NOT_FOUND)
            return
        if tags is None:
            # The server makes the list: every property the object has, without the PtypEmbeddedTable ones when
            # dwFlags has fSkipObjects (rule 5, and NspiGetPropList rule 3).
            tags = [t for t in sorted(entry.props) if not (flags & FSKIPOBJECTS and t & 0xFFFF == PT_OBJECT)]
        props = self.row(entry, tags, self.unicode(stat), bool(flags & FEPHID))
        if w.pointer(True):
            put_row_body(w, props)
        w.u32(0x00040380 if any(t & 0xFFFF == PT_ERROR for t, _ in props) else 0)

    def op13(self, r: Reader, w: Writer) -> None:
        """NspiGetTemplateInfo(handle, dwFlags, ulType, [string, unique] char* pDN, dwCodePage, dwLocaleID,
        [out] PropertyRow_r** ppData). The server ignores the help-file flags (MS-OXOABKT <5>); it has no scripts."""
        self.session(r)
        flags, kind = r.u32(), r.u32()
        dn = r.cstring().decode("cp1252") if r.pointer() else None
        code_page, locale = r.u32(), r.u32()
        rows = None if dn is not None else self.server.templates.get((kind, locale))
        known = code_page in SERVED_CODE_PAGES  # rules 3 and 4: CP_WINUNICODE isn't one
        self.strings(r, w, code_page)
        if not known or rows is None:
            # Rules 3 and 4, then rule 5: no template object has a DN, and none matches another type or locale.
            w.pointer(False), w.u32(MAPI_E_UNKNOWN_CPID if not known else MAPI_E_UNKNOWN_LCID)
            return
        props = [(PR_TEMPLATE_DATA, template_data(rows, code_page))] if flags & TI_TEMPLATE else []
        if w.pointer(True):
            put_row_body(w, props)
        w.u32(0)


class Emsmdb(Interface):
    """The information store (MS-OXCRPC)."""
    name = "EMSMDB"
    # Exchange Server 5.0's build, in MS-OXCRPC's old three-WORD form (the high bit of the second WORD clear).
    VERSION = (5, 1457, 3)

    def __init__(self, server: ExchangeServer):
        super().__init__(server)
        self.sessions = 0

    def op0(self, r: Reader, w: Writer) -> None:
        """EcDoConnect([out] CXH*, [in, string] szUserDN, ulFlags, ulConMod, cbLimit, ulCpid, ulLcidString,
        ulLcidSort, ulIcxrLink, usFCanConvertCodePages, [out] pcmsPollsMax, pcRetry, pcmsRetryDelay, picxr,
        [out, string] szDNPrefix, szDisplayName, [in] rgwClientVersion[3], [out] rgwServerVersion[3],
        rgwBestVersion[3], [in, out] pulTimeStamp)."""
        user_dn = r.cstring().decode("cp1252")
        flags, con_mod, limit, code_page, lcid_string, lcid_sort, link = (r.u32() for _ in range(7))
        r.u16()
        client_version = [r.u16() for _ in range(3)]
        r.u32()
        server = self.server
        mailbox = next((m for m in server.mailboxes if server.dn(m).lower() == user_dn.lower()), None)
        if mailbox is None:
            w.context(bytes(20))
            w.u32(0), w.u32(0), w.u32(0), w.u16(0), w.pointer(False), w.pointer(False)
            for value in (*self.VERSION, *client_version):
                w.u16(value)
            w.u32(0), w.u32(MAPI_E_LOGON_FAILED)
            return
        from . import exstore

        self.sessions += 1
        # ulCpid, "the code page in which text data is sent" (EcDoConnectEx's, MS-OXCRPC 3.1.4.1, whose parameters
        # this older call has too): the session's PtypString8 values are in it (exstore.Session.code_page)
        session = exstore.Session(server, mailbox)
        session.code_page = code_page
        w.context(server.new_handle({"mailbox": mailbox, "code_page": code_page, "session": session}))
        w.u32(60000), w.u32(6), w.u32(10000), w.u16(self.sessions)
        w.pointer(True), w.cstring(server.directory.server_dn.encode("cp1252"))
        w.pointer(True), w.cstring(exstore.string8(mailbox.display_name, code_page))
        for value in (*self.VERSION, *client_version):
            w.u16(value)
        w.u32(self.sessions)
        w.u32(0)

    def op1(self, r: Reader, w: Writer) -> None:
        """EcDoDisconnect([in, out] CXH*)."""
        self.server.handles.pop(r.context(), None)
        w.context(bytes(20))
        w.u32(0)

    def op2(self, r: Reader, w: Writer) -> None:
        """EcDoRpc([in, out] CXH*, [in, out, size_is(cbMax), length_is(*pcb)] BYTE rgb[], [in, out] USHORT* pcb,
        [in] USHORT cbMax): a buffer of ROPs, XORed with 0xA5 when the client obfuscates it, and the reply in the
        same buffer."""
        from . import exstore

        wire = r.context()
        state = self.server.handles.get(wire)
        if state is None:
            raise rpcrt4.RpcFault(rpcrt4.RPC_X_SS_CONTEXT_DAMAGED)
        r.u32(), r.u32()
        length = r.u32()
        raw = r.bytes(length)
        r.align(2)
        r.u16()
        maximum = r.u16()
        plain = struct.unpack_from("<H", raw)[0]
        obfuscated = not (plain <= len(raw) and (len(raw) - plain) % 4 == 0)
        if obfuscated:
            raw = exstore.xor(raw)
        state["session"].room = maximum
        reply = state["session"].execute(raw)
        if obfuscated:
            reply = exstore.xor(reply)
        w.context(wire)
        w.u32(maximum), w.u32(0), w.u32(len(reply))
        w.bytes(reply)
        w.align(2)
        w.u16(len(reply))
        w.u32(0)

    def op4(self, r: Reader, w: Writer) -> None:
        """EcRRegisterPushNotification([in, out] CXH*, iRpc, [in, size_is(cbContext)] rgbContext, cbContext,
        grbitAdviseBits, [in, size_is(cbCallbackAddress)] rgbCallbackAddress, cbCallbackAddress,
        [out] hNotification): when the session has notifications waiting, the server sends rgbContext as a datagram
        to the callback address (a SOCKADDR), and the client asks for them."""
        import socket

        wire = r.context()
        state = self.server.handles.get(wire)
        if state is None:
            raise rpcrt4.RpcFault(rpcrt4.RPC_X_SS_CONTEXT_DAMAGED)
        r.u32()
        context = r.bytes(r.u32())
        r.align(2)
        r.u16()
        bits = r.u32()
        address = r.bytes(r.u32())
        family, port = struct.unpack_from("<H", address)[0], struct.unpack_from(">H", address, 2)[0]
        session = state["session"]
        session.push = (socket.inet_ntoa(address[4:8]), port, context, bits) if family == 2 else None
        w.context(wire)
        w.u32(1)
        w.u32(0)

    def op5(self, r: Reader, w: Writer) -> None:
        """EcRUnregisterPushNotification([in, out] CXH*, [in] iRpc)."""
        wire = r.context()
        state = self.server.handles.get(wire)
        if state is not None:
            state["session"].push = None
        w.context(wire)
        w.u32(0)
