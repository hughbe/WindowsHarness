"""The information store behind exchange.Emsmdb: mailboxes of folders and messages, and the remote operations
(ROPs) the client sends in EcDoRpc's buffer, from Microsoft's MS-OXCROPS, MS-OXCSTOR, MS-OXCFOLD, MS-OXCTABL,
MS-OXCPRPT, MS-OXCMSG and MS-OXORULE.

The buffers are the client's own; what the server does with them is this model's (see exchange.py)."""

from __future__ import annotations

import itertools
import struct
import time
import uuid
from dataclasses import dataclass, field
from typing import Dict, List, Optional

from . import codepages

PT_SHORT, PT_LONG, PT_ERROR, PT_BOOLEAN, PT_OBJECT, PT_I8 = 0x0002, 0x0003, 0x000A, 0x000B, 0x000D, 0x0014
PT_STRING8, PT_UNICODE, PT_SYSTIME, PT_CLSID, PT_BINARY, PT_NULL = 0x001E, 0x001F, 0x0040, 0x0048, 0x0102, 0x0001
PT_UNSPECIFIED, MV_FLAG = 0x0000, 0x1000
PT_SVREID, PT_SRESTRICTION, PT_ACTIONS = 0x00FB, 0x00FD, 0x00FE  # a rule's condition and actions (MS-OXCDATA 2.11.1)
# The floating-point and currency types, as struct formats: PtypFloating32, PtypFloating64, PtypCurrency (a 64-bit
# integer) and PtypFloatingTime (MS-OXCDATA 2.11.1)
FLOATING = {0x0004: "<f", 0x0005: "<d", 0x0006: "<q", 0x0007: "<d"}

ecNone = 0
ecNotFound = 0x8004010F
ecNotSupported = 0x80040102
ecInvalidBookmark = 0x80040405  # MS-OXCTABL 3.2.5.10
ecNullObject = 0x000004B9
ecBufferTooSmall = 0x0000047D  # MS-OXCDATA 2.4.1
ecDstNullObject = 0x00000503
ecInvalidParam = 0x80070057
ecAccessDenied = 0x80070005
ecDuplicateName = 0x80040604
ecWarnWithErrors = 0x00040380
ecNotEnoughMemory = 0x8007000E  # MS-OXORULE 3.2.5.2: the rules' limit exceeded
PR_COMMENT = 0x3004001E
PR_SUBJECT, PR_SUBJECT_PREFIX, PR_NORMALIZED_SUBJECT = 0x0037001E, 0x003D001E, 0x0E1D001E
PR_RECIPIENT_TYPE, PR_ADDRTYPE, PR_EMAIL_ADDRESS = 0x0C150003, 0x3002001E, 0x3003001E
PR_ROWID, PR_INSTANCE_KEY = 0x30000003, 0x0FF60102

PR_DISPLAY_NAME = 0x3001001E
PR_CONTAINER_CLASS = 0x3613001E
PR_FOLDER_TYPE = 0x36010003
PR_CONTENT_COUNT, PR_CONTENT_UNREAD, PR_SUBFOLDERS = 0x36020003, 0x36030003, 0x360A000B
PR_FID, PR_PARENT_FID, PR_MID = 0x67480014, 0x67490014, 0x674A0014
PR_PARENT_ENTRYID = 0x0E090102
MV_FLAG, MV_INSTANCE = 0x1000, 0x2000  # a property type's Multivalue and MultivalueInstance bits (MS-OXCDATA 2.11.1)
PR_INST_ID, PR_INSTANCE_NUM = 0x674D0014, 0x674E0003  # a table row's instance: its object's ID, and 0
PR_HAS_RULES = 0x663A000B
PR_ASSOCIATED, PR_DEPTH = 0x67AA000B, 0x30050003
PR_ROW_TYPE, TBL_LEAF_ROW = 0x0FF50003, 0x01  # PidTagRowType and its value for a row of data (MS-OXCTABL 2.2.1.3)
PR_MESSAGE_CLASS, PR_MESSAGE_FLAGS, PR_MESSAGE_DELIVERY_TIME = 0x001A001E, 0x0E070003, 0x0E060040
PR_DELEGATED_BY_RULE = 0x3FE3000B  # PidTagDelegatedByRule
PR_CLIENT_SUBMIT_TIME = 0x00390040
PR_ACCESS, PR_ACCESS_LEVEL = 0x0FF40003, 0x0FF70003
PR_MSG_STATUS = 0x0E170003
PR_RIGHTS = 0x66390003
# PidTagMemberRights flags (MS-OXCPERM 2.2.7)
RIGHTS_READ_ANY, RIGHTS_FOLDER_VISIBLE, RIGHTS_FOLDER_OWNER = 0x1, 0x400, 0x100
# The permissions table's columns (MS-OXCPERM 2.2.4-2.2.7)
PR_MEMBER_ID, PR_MEMBER_NAME, PR_MEMBER_RIGHTS = 0x66710014, 0x6672001E, 0x66730003
PR_ACCOUNT = 0x3A00001E
RIGHTS_OWNER = 0x7FB  # every flag but the free/busy ones: ReadAny, Create, EditOwned, DeleteOwned, EditAny, DeleteAny,
#                       CreateSubFolder, FolderOwner, FolderContact, FolderVisible
FOLDER_ACCESS = 0x3F  # MAPI_ACCESS_MODIFY, READ, DELETE, CREATE_HIERARCHY, CREATE_CONTENTS, CREATE_ASSOCIATED
MESSAGE_ACCESS = 0x07  # MAPI_ACCESS_MODIFY, READ, DELETE


def folder_access(rights: int) -> int:
    """PidTagAccess (MS-OXCPRPT 2.2.1.1: the operations available to the client) of a folder the user doesn't own,
    from the user's PidTagMemberRights (MS-OXCPERM 2.2.7): Modify and Delete, of the folder itself, and Create
    associated contents with FolderOwner ("modify properties ... set on the folder itself"); Read with FolderVisible;
    Create hierarchy with CreateSubFolder; Create contents with Create."""
    return ((0x1 | 0x4 | 0x20 if rights & RIGHTS_FOLDER_OWNER else 0) | (0x2 if rights & RIGHTS_FOLDER_VISIBLE else 0)
            | (0x8 if rights & 0x80 else 0) | (0x10 if rights & 0x2 else 0))
PR_RULE_ID, PR_RULE_SEQUENCE, PR_RULE_STATE, PR_RULE_USER_FLAGS = 0x66740014, 0x66760003, 0x66770003, 0x66780003
PR_RULE_CONDITION, PR_RULE_ACTIONS, PR_RULE_PROVIDER, PR_RULE_NAME = 0x667900FD, 0x668000FE, 0x6681001E, 0x6682001E
PR_RULE_LEVEL, PR_RULE_PROVIDER_DATA = 0x66830003, 0x66840102
# A deferred action message's properties (MS-OXORULE 2.2.6), and the flag on the message it is about (2.2.9.1)
PR_DAM_BACK_PATCHED, PR_DAM_ORIGINAL_ENTRYID, PR_CLIENT_ACTIONS = 0x6647000B, 0x66460102, 0x66450102
PR_RULE_FOLDER_ENTRYID, PR_RULE_IDS, PR_DAM_ORIGINAL_SERVER_ID = 0x66510102, 0x66750102, 0x674100FB
PR_RULE_ERROR, PR_RULE_ACTION_TYPE, PR_RULE_ACTION_NUMBER = 0x66480003, 0x66490003, 0x66500003
PR_OOF_STATE = 0x661D000B
PR_ATTACH_NUM = 0x0E210003
PR_ATTACH_SIZE, PR_RENDERING_POSITION, PR_HASATTACH = 0x0E200003, 0x370B0003, 0x0E1B000B
PR_ATTACH_METHOD, PR_ATTACH_DATA_OBJ = 0x37050003, 0x3701000D
ATTACH_EMBEDDED_MSG, MSGFLAG_HASATTACH = 5, 0x10
PR_CREATION_TIME, PR_LAST_MODIFICATION_TIME = 0x30070040, 0x30080040
ST_ERROR, ST_ONLY_WHEN_OOF = 0x02, 0x04
RULE_ERR_MOVECOPY = 6  # MS-OXORULE 2.2.7.2: "Error moving or copying the message to the destination folder"
RULE_ERR_REPLY_TEMPLATE = 0x0A  # "Error retrieving the reply template"
ST_KEEP_OOF_HIST = 0x08
PR_HAS_DAMS = 0x3FEA000B
PR_SENTMAIL_SVREID, PR_DELETE_AFTER_SUBMIT, PR_RESPONSIBILITY = 0x674000FB, 0x0E01000B, 0x0E0F000B
SENDER = {"ADDRTYPE": 0x0C1E001E, "EMAIL": 0x0C1F001E, "ENTRYID": 0x0C190102, "NAME": 0x0C1A001E,
          "SEARCH_KEY": 0x0C1D0102}  # the actual sender (MS-OXOMSG 3.3.5.1.3.2)
SENT_REPRESENTING = {"ADDRTYPE": 0x0064001E, "EMAIL": 0x0065001E, "ENTRYID": 0x00410102, "NAME": 0x0042001E,
                     "SEARCH_KEY": 0x003B0102}  # the represented sender (3.3.5.1.3.1)
SERVER_SET = {PR_HAS_DAMS}  # set by the server when it makes deferred action messages (MS-OXORULE 3.2.5.1.2), not copied
# The rule's folder as a Folder ID: EMSMDB32 asks for it in place of PR_RULE_FOLDER_ENTRYID, and makes that entry ID
# from it, as it makes PR_DAM_ORIGINAL_ENTRYID from PR_DAM_ORIGINAL_SERVER_ID. MS-OXPROPS doesn't list this tag.
PR_RULE_FOLDER_FID = 0x67420014
PR_USER_ENTRYID, PR_USER_NAME = 0x66190102, 0x661A001E
PR_MAILBOX_OWNER_ENTRYID, PR_MAILBOX_OWNER_NAME = 0x661B0102, 0x661C001E
# The Logon has no PR_STORE_SUPPORT_MASK: no MS-OX document gives the server one, and EMSMDB32 makes the mask itself.
# Its IMsgStore::GetProps answers PR_STORE_SUPPORT_MASK (0x340D) without a ROP: the switch at 0x6C0A5D1F sets 0x3F61
# and adds the bits 0x4, 0x2 and 0x80 from its own logon flags (0x6C0A5D5C-0x6C0A5DB5; the same code is at
# 0x6C0A7FFB and 0x6C0B247F).
PR_MDB_PROVIDER, PR_RECORD_KEY = 0x34140102, 0x0FF90102
MDB_PROVIDER_PRIVATE = bytes.fromhex("5494a1c0297f101ba58708002b2a2517")

FOLDER_ROOT, FOLDER_GENERIC, FOLDER_SEARCH = 0, 1, 2


@dataclass
class Encoded:
    """A value kept as the client sent it (`raw`), with what it says (`decoded`): a rule's condition or actions, or a
    search folder's restriction. `code_page` is the code page of the PtypString8 values in `raw`, the sender's
    session's (`encoded_in` gives it in another)."""
    raw: bytes
    decoded: object
    code_page: int = 1252


def xor(data: bytes) -> bytes:
    """Exchange's obfuscation of an RPC buffer: each byte XORed with 0xA5."""
    return bytes(b ^ 0xA5 for b in data)


def server_id(folder_id: int, message_id: int = 0, instance: int = 0) -> bytes:
    """A PtypServerId value (MS-OXCDATA 2.11.1.4): Ours (1), the Folder ID, the Message ID (0 for a folder) and
    the instance."""
    return struct.pack("<BQQI", 1, folder_id, message_id, instance)


def fid(repl: int, counter: int) -> int:
    """A folder or message ID as the 64-bit value on the wire: the replica ID (2 bytes, little-endian), then the
    6-byte global counter, big-endian."""
    return struct.unpack("<Q", struct.pack("<H", repl) + counter.to_bytes(6, "big"))[0]


@dataclass
class Folder:
    fid: int
    name: str
    parent: Optional["Folder"]
    props: Dict[int, object] = field(default_factory=dict)
    children: List["Folder"] = field(default_factory=list)
    messages: List["Message"] = field(default_factory=list)
    folder_type: int = FOLDER_GENERIC
    rules: List[Dict[int, object]] = field(default_factory=list)
    search: Optional[tuple] = None  # a search folder's (restriction as Encoded, folder IDs, search flags)
    static_hits: Optional[List[int]] = None  # a static search's message IDs, found when it was started (rop_30)
    # Its permissions list (MS-OXCPERM 2.2.7), {mailbox alias: PidTagMemberRights}, "" the default user's entry;
    # None for a folder the model keeps none for, which then has no PidTagRights.
    permissions: Optional[Dict[str, int]] = None
    # Its change number (MS-OXCFXICS 3.1.5.3) as [GLOBCNT, what the folder was when it got it, the time it got it];
    # None until incremental change synchronization first counts it (Session.folder_change).
    change: Optional[list] = None


@dataclass
class Message:
    mid: int
    folder: Folder
    props: Dict[int, object] = field(default_factory=dict)
    recipients: List[Dict[int, object]] = field(default_factory=list)
    saved: bool = True  # False for a message made by RopCreateMessage until RopSaveChangesMessage
    last_saved: Dict[int, object] = field(default_factory=dict)  # its properties when it was last saved
    attachments: List["Attachment"] = field(default_factory=list)
    container: Optional["Attachment"] = None  # the attachment an embedded message is in (MS-OXCMSG 2.2.3.16)
    next_attach: int = 0  # the PidTagAttachNumber its next attachment gets
    # Its change number and the change number of its read state (MS-OXCFXICS 3.1.5.3, 3.2.5.6), each as [GLOBCNT,
    # what it was when it got it, the time it got it]; None until incremental change synchronization first counts it.
    change: Optional[list] = None
    read_change: Optional[list] = None
    imported_by: Optional[object] = None  # the synchronization upload context it was imported through, until saved

    def __post_init__(self):
        # PidTagSearchKey, which every message has and the client can't set: "a unique binary-comparable key that
        # identifies an object for a search", copied with the object (MS-OXCMSG 2.2.1.1, MS-OXCPRPT 2.2.1.9). The
        # documents leave its form open; here it is 16 bytes numbering the messages made. A message made from
        # another's properties keeps its key.
        if PR_SEARCH_KEY not in self.props:
            self.props[PR_SEARCH_KEY] = b"SK" + next(_SEARCH_KEYS).to_bytes(14, "big")


_SEARCH_KEYS = itertools.count(1)


@dataclass
class Attachment:
    """An Attachment object (MS-OXCMSG 2.2.2): its PidTagAttachNumber, the message it is on, its properties and,
    for afEmbeddedMessage, the message in it."""
    num: int
    message: Message
    props: Dict[int, object] = field(default_factory=dict)
    embedded: Optional[Message] = None


def new_attachment(message: Message, now: int, props=None) -> Attachment:
    """An attachment made on `message`, with what MS-OXCMSG 3.2.5.13 has the server set when one is created:
    PidTagAttachNumber from the attachments it has had, PidTagAttachSize 0x40, PidTagAccessLevel 1,
    PidTagRenderingPosition 0xFFFFFFFF and the creation and last modification times now."""
    attachment = Attachment(message.next_attach, message, {
        PR_ATTACH_SIZE: 0x40, PR_ACCESS_LEVEL: 1, PR_RENDERING_POSITION: 0xFFFFFFFF, PR_CREATION_TIME: now,
        PR_LAST_MODIFICATION_TIME: now, **(props or {})})
    message.next_attach += 1
    return attachment


def named_id(names: Dict[tuple, int], key: tuple) -> int:
    """The ID of the named property `key` in a store's mapping, registered with a new one above 0x8000 if it has
    none, as RopGetPropertyIdsFromNames with the create flag does (MS-OXCPRPT 3.2.5.10)."""
    if key not in names:
        names[key] = 0x8001 + len(names)
    return names[key]


def renamed(props: Dict[int, object], source, target) -> Dict[int, object]:
    """`props`, written with `source` store's named property IDs, with `target` store's instead. Each database maps
    names to IDs for itself (MS-OXCPRPT 3.2.5.10; Database), so a property of a copy made in another database keeps
    its name, not its ID. An ID `source` has no name for is left as it is."""
    if source is None or target is None or source.names is target.names:
        return dict(props)
    by_id = {ident: key for key, ident in source.names.items()}
    out = {}
    for tag, value in props.items():
        key = by_id.get(tag >> 16) if tag >> 16 >= 0x8000 else None
        out[(named_id(target.names, key) << 16 | tag & 0xFFFF) if key else tag] = value
    return out


def renamed_attachments(attachments, source, target) -> list:
    """Copies of `attachments`, and of the messages embedded in them, with `target` store's named property IDs."""
    copies = []
    for attachment in attachments:
        copy = Attachment(attachment.num, attachment.message, renamed(attachment.props, source, target))
        if attachment.embedded is not None:
            inner = attachment.embedded
            copy.embedded = Message(inner.mid, inner.folder, renamed(inner.props, source, target),
                                    [renamed(r, source, target) for r in inner.recipients], container=copy)
            copy.embedded.attachments = renamed_attachments(inner.attachments, source, target)
        copies.append(copy)
    return copies


def copy_attachments(attachments, message: Message, next_id) -> None:
    """Copies of `attachments` on `message`, numbered as they were, embedded messages copied too, each with an ID
    from `next_id`."""
    for attachment in attachments:
        copy = Attachment(attachment.num, message, dict(attachment.props))
        if attachment.embedded is not None:
            inner = attachment.embedded
            copy.embedded = Message(next_id(), message.folder, dict(inner.props),
                                    [dict(r) for r in inner.recipients], container=copy)
            copy_attachments(inner.attachments, copy.embedded, next_id)
        message.attachments.append(copy)
        message.next_attach = max(message.next_attach, attachment.num + 1)


def saved(message: Message, old: Dict[int, object]) -> None:
    """What the store sets on a message it saves (mapistore.sync_saved): PR_DISPLAY_TO, CC and BCC (MS-OXOMSG
    2.2.1.7-2.2.1.9), and the RTF and the plain text kept in step (MS-OXCMSG 3.2.4.1, 2.2.1.58.5)."""
    from . import mapistore

    mapistore.sync_saved(old, message.props, message.recipients)
    message.last_saved = dict(message.props)


SPECIAL = ("Root", "Deferred Action", "Spooler Queue", "Top of Information Store", "Inbox", "Outbox", "Sent Items",
           "Deleted Items", "Common Views", "Schedule", "Finder", "Views", "Shortcuts")


@dataclass
class Database:
    """A store database: its replica GUID, its REPLGUID to REPLID mapping table (MS-OXCDATA 2.2.1.3.1) and the
    global counter its IDs come from. The mailboxes in one database share it, so their folder and message IDs are
    unique in the replica (MS-OXCDATA 2.2.1.1) and each logon reply gives the same REPLID and REPLGUID. They share
    its named properties too, (GUID, kind, LID or name) -> property ID: Outlook 97's EMSMDB32 asks for IDs
    (RopGetPropertyIdsFromNames) on its own mailbox's logon and uses them on another mailbox's logon with the same
    REPLGUID without asking again."""
    repl_guid: bytes
    counter: int = 0x100
    replicas: Dict[bytes, int] = field(default_factory=dict)
    names: Dict[tuple, int] = field(default_factory=dict)

    def __post_init__(self):
        self.replicas.setdefault(self.repl_guid, MailboxStore.REPL)


class MailboxStore:
    """One user's private store, in `database` (its own when none is given): the root, the folders MS-OXCSTOR's
    RopLogon lists in its order, and the IPM subtree's Inbox, Outbox, Sent Items and Deleted Items."""

    REPL = 1

    def __init__(self, owner: str, database: Optional[Database] = None):
        self.owner = owner
        self.guid = uuid.uuid5(uuid.NAMESPACE_DNS, "mailbox." + owner).bytes_le
        self.database = database or Database(uuid.uuid5(uuid.NAMESPACE_DNS, "replica." + owner).bytes_le)
        self.repl_guid = self.database.repl_guid
        self.replicas = self.database.replicas
        self.folders: Dict[int, Folder] = {}
        self.oof_history: Dict[int, set] = {}  # an ST_KEEP_OOF_HIST rule's ID -> its senders' search keys
        self.names: Dict[tuple, int] = self.database.names  # named properties, the database's (Database)
        root = self.folder("", None, FOLDER_ROOT)
        self.special = [root]
        ipm = None
        for name in SPECIAL[1:]:
            parent = ipm if name in ("Inbox", "Outbox", "Sent Items", "Deleted Items") else root
            made = self.folder("IPM_SUBTREE" if name == "Top of Information Store" else name, parent,
                               FOLDER_SEARCH if name == "Finder" else FOLDER_GENERIC)
            if name == "Top of Information Store":
                ipm = made
            self.special.append(made)
        for name in ("Inbox", "Outbox", "Sent Items", "Deleted Items"):
            self.special[SPECIAL.index(name)].props[PR_CONTAINER_CLASS] = "IPF.Note"
        inbox = self.special[SPECIAL.index("Inbox")]
        # The receive folders by message class: the Inbox for every class (""), IPM and reports.
        self.receive = {"": inbox.fid, "ipm": inbox.fid, "report.ipm": inbox.fid}

    def add_message(self, folder: Folder, props: Dict[int, object], recipients=(), attachments=()) -> "Message":
        message = Message(self.next_id(), folder, dict(props), [dict(r) for r in recipients])
        copy_attachments(attachments, message, self.next_id)
        saved(message, {})
        folder.messages.append(message)
        return message

    # Store object EntryIDs (MS-OXCDATA 2.2.4): Flags (0: long-term), the provider UID (a mailbox's MailboxGuid,
    # as its RopLogon reply gives it), the object type, then the database GUID of the ID's ReplicaId and its
    # GlobalCounter (the ID's last 6 bytes), padded to 8.
    PROVIDER_FOLDER, PROVIDER_MESSAGE = 0x0001, 0x0007  # eitLTPrivateFolder, eitLTPrivateMessage

    @property
    def provider_uid(self) -> bytes:
        return self.guid

    def long_term(self, ident: int) -> bytes:
        return self.repl_guid + struct.pack("<Q", ident)[2:] + b"\0\0"

    def folder_entry_id(self, folder: Folder) -> bytes:
        return struct.pack("<I", 0) + self.provider_uid + struct.pack("<H", self.PROVIDER_FOLDER) + self.long_term(folder.fid)

    def message_entry_id(self, message: "Message") -> bytes:
        return (struct.pack("<I", 0) + self.provider_uid + struct.pack("<H", self.PROVIDER_MESSAGE)
                + self.long_term(message.folder.fid) + self.long_term(message.mid))

    def find_folder(self, folder_id: int) -> Optional[Folder]:
        return self.folders.get(folder_id)

    def run_rules(self, message: "Message", member_of=None) -> List[tuple]:
        """The server's rules on a message delivered to the Inbox or posted to a public folder, as MS-OXORULE 3.2.5.1
        says: each rule that is on (ST_ENABLED), in increasing PR_RULE_SEQUENCE order, whose condition the message
        passes, with each action done as that section describes it. OP_MOVE and OP_COPY
        to a folder of this store move or copy it; OP_DEFER_ACTION leaves a deferred action message in the
        Deferred Action Folder, one for each rule provider (3.2.5.1.2); OP_DELETE deletes it, after which only Out of Office rules run; OP_TAG sets its
        property; OP_MARK_AS_READ sets MSGFLAG_READ; OP_BOUNCE removes it; other actions are only recorded, and ExchangeServer.deliver does
        those that send. After ST_EXIT_LEVEL only Out of Office rules run (3.2.5.1.1.1). Returns what was done:
        (rule, action, message).

        From 3.2.5.1.1: a rule with ST_KEEP_OOF_HIST keeps a list of senders. It doesn't run for a sender on the
        list; when its condition is true, the sender is added and the rule runs. Setting PidTagOutOfOfficeState
        clears the lists (MS-OXCSTOR 2.2.2.1.2.4, rop_0A). A sender is known by PidTagSenderSearchKey, the
        binary-comparable "TYPE:ADDRESS" key MS-OXOMSG 2.2.1.52 defines (`sender_key`). An OP_REPLY or
        OP_OOF_REPLY whose reply template isn't there makes a deferred error message with "Error retrieving the
        reply template" (2.2.7.2). `member_of` answers RELOP_MEMBER_OF_DL in conditions (`matches`).

        From MS-OXORULE 3.2.5.1: a rule with ST_ONLY_WHEN_OOF runs only while the mailbox is Out of Office
        (PR_OOF_STATE). From 3.2.5.1.3: an action that fails, here a move or copy within this store to a folder
        that doesn't exist, makes a deferred error message (`deferred_error`), and the rule gets ST_ERROR."""
        done = []
        dams = {}  # each rule provider's deferred action message for this message
        inbox = message.folder
        out_of_office = bool(self.__dict__.get("props", {}).get(PR_OOF_STATE))
        sender = sender_key(message.props)
        stopped = False
        for rule in sorted(inbox.rules, key=lambda r: r.get(PR_RULE_SEQUENCE, 0)):
            state = rule.get(PR_RULE_STATE, 0)
            if not state & 0x01:
                continue
            if state & ST_ONLY_WHEN_OOF and not out_of_office:
                continue
            if stopped and not state & ST_ONLY_WHEN_OOF:
                continue
            history = self.oof_history.setdefault(rule[PR_RULE_ID], set()) if state & ST_KEEP_OOF_HIST else None
            if history is not None and sender in history:
                continue
            condition = rule.get(PR_RULE_CONDITION)
            if condition is not None and not matches(condition.decoded, rule_row(message), member_of):
                continue
            if history is not None and sender is not None:
                history.add(sender)
            actions = rule.get(PR_RULE_ACTIONS)
            deferred = []
            for number, action in enumerate(actions.decoded if actions else []):
                kind = action["type"]
                if kind in (OP_MOVE, OP_COPY) and action.get("in_this_store") and action.get("folder") not in self.folders:
                    done.append((rule, action, self.deferred_error(message, rule, RULE_ERR_MOVECOPY, kind, number)))
                elif kind in (OP_MOVE, OP_COPY) and action.get("folder") in self.folders:
                    target = self.folders[action["folder"]]
                    if kind == OP_MOVE and message.folder is not target:
                        message.folder.messages.remove(message)
                        message.folder = target
                        target.messages.append(message)
                        done.append((rule, action, message))
                    elif kind == OP_COPY:
                        done.append((rule, action, self.add_message(target, message.props)))
                elif kind == OP_DEFER_ACTION:
                    deferred.append(action)
                elif kind in (OP_MOVE, OP_COPY) and action.get("in_this_store") == 0:
                    # A folder outside the mailbox, "a local message store that the server cannot access" (2.2.5.1.2.1):
                    # "A server MUST generate a DAM when a rule (2) condition evaluates to TRUE but the server cannot
                    # perform the actions (2) specified in the rule (2)" (3.2.5.1.2). The action goes in it as it is.
                    deferred.append(action)
                elif kind == OP_DELETE:
                    # MS-OXORULE 3.2.5.1: the message is deleted, and only Out of Office rules run after it
                    if message in message.folder.messages:
                        message.folder.messages.remove(message)
                    stopped = True
                    done.append((rule, action, None))
                elif kind == OP_BOUNCE:
                    # 3.2.5.1: the message SHOULD NOT appear; ExchangeServer.deliver sends the reply
                    if message in message.folder.messages:
                        message.folder.messages.remove(message)
                    done.append((rule, action, None))
                elif kind == OP_TAG:
                    tag, value = In(action["data"], code_page=action.get("code_page", 1252)).tagged()
                    message.props[tag] = value
                    done.append((rule, action, message))
                elif kind == OP_MARK_AS_READ:
                    message.props[PR_MESSAGE_FLAGS] = message.props.get(PR_MESSAGE_FLAGS, 0) | 0x01  # MSGFLAG_READ
                    done.append((rule, action, None))
                elif kind in (OP_REPLY, OP_OOF_REPLY) and self.reply_template(action) is None:
                    done.append((rule, action, self.deferred_error(message, rule, RULE_ERR_REPLY_TEMPLATE, kind,
                                                                   number)))
                else:
                    done.append((rule, action, None))
            if deferred:
                blocks = b"".join(struct.pack("<HBII", 9 + len(a["data"]), a["type"], a["flavor"], a["flags"])
                                  + a["data"] for a in deferred)
                actions = struct.pack("<H", len(deferred)) + blocks  # this rule's RuleAction structure (2.2.5)
                provider = rule.get(PR_RULE_PROVIDER, "")
                dam = dams.get(provider)
                if dam is not None:
                    # MS-OXORULE 3.2.5.1.2: the server SHOULD pack the deferred actions of rules of the same provider
                    # for one message into one DAM. PidTagClientActions "MUST be packed according to the RuleAction
                    # structure" (2.2.6.6), so it stays one RuleAction: the rules' action blocks one after the other,
                    # with NoOfActions their total. PidTagRuleIds repeats the first contributing rule's PidTagRuleId
                    # (2.2.6.7), once for each action: EMSMDB32's IExchangeRuleAction gives each action a rule ID from
                    # it, and refuses one that isn't 8 bytes for each action (0x6C0F257A-0x6C0F2589).
                    old = dam.props[PR_CLIENT_ACTIONS]
                    count = struct.unpack_from("<H", old)[0] + len(deferred)
                    dam.props[PR_CLIENT_ACTIONS] = struct.pack("<H", count) + old[2:] + blocks
                    dam.props[PR_RULE_IDS] += dam.props[PR_RULE_IDS][:8] * len(deferred)
                else:
                    daf = self.special[SPECIAL.index("Deferred Action")]
                    dam = dams[provider] = self.add_message(daf, {
                        PR_MESSAGE_CLASS: "IPC.Microsoft Exchange 4.0.Deferred Action",
                        PR_DAM_BACK_PATCHED: False, PR_DAM_ORIGINAL_ENTRYID: self.message_entry_id(message),
                        PR_RULE_PROVIDER: provider,
                        PR_RULE_FOLDER_ENTRYID: self.folder_entry_id(inbox),
                        PR_CLIENT_ACTIONS: actions,
                        PR_RULE_IDS: struct.pack("<Q", rule[PR_RULE_ID]) * len(deferred)})
                    # The ServerId of the message it is about: EMSMDB32's transport names the message so in
                    # RopUpdateDeferredActionMessages, which finds deferred action messages by this property
                    dam.props[PR_DAM_ORIGINAL_SERVER_ID] = server_id(message.folder.fid, message.mid)
                    dam.props[PR_RULE_FOLDER_FID] = inbox.fid
                message.props[PR_HAS_DAMS] = True
                done.append((rule, deferred, dam))
            if state & 0x10:  # ST_EXIT_LEVEL: 3.2.5.1.1.1, Out of Office rules after it still run
                stopped = True
        return done

    def reply_template(self, action: dict) -> Optional["Message"]:
        """The reply template an OP_REPLY or OP_OOF_REPLY action of a standard rule names (MS-OXORULE
        2.2.5.1.2.2): ReplyTemplateFID and ReplyTemplateMID, then ReplyTemplateGUID."""
        folder_id, message_id = struct.unpack_from("<QQ", action["data"])
        folder = self.folders.get(folder_id)
        return next((m for m in folder.messages if m.mid == message_id), None) if folder else None

    def deferred_error(self, message: "Message", rule: dict, error: int, kind: int, number: int):
        """A deferred error message (DEM) for `rule`, which failed on `message` (MS-OXORULE 2.2.7, 3.2.5.1.3): in
        the Deferred Action Folder, with the error, the failed action's type and index, the rule's provider and
        ID, the message's entry ID and the rule's folder's. The rule gets ST_ERROR; a rule that has it already
        makes no second DEM ("to prevent creating multiple DEMs with the same error information")."""
        if rule.get(PR_RULE_STATE, 0) & ST_ERROR:
            return None
        rule[PR_RULE_STATE] = rule.get(PR_RULE_STATE, 0) | ST_ERROR
        inbox = message.folder
        # As on a deferred action message, the entry IDs also as the server's IDs, which EMSMDB32 asks for in
        # their place and turns back into entry IDs
        return self.add_message(self.special[SPECIAL.index("Deferred Action")], {
            PR_MESSAGE_CLASS: "IPC.Microsoft Exchange 4.0.Deferred Error", PR_RULE_ERROR: error,
            PR_RULE_ACTION_TYPE: kind, PR_RULE_ACTION_NUMBER: number,
            PR_RULE_PROVIDER: rule.get(PR_RULE_PROVIDER, ""), PR_DAM_ORIGINAL_ENTRYID: self.message_entry_id(message),
            PR_DAM_ORIGINAL_SERVER_ID: server_id(message.folder.fid, message.mid),
            PR_RULE_FOLDER_ENTRYID: self.folder_entry_id(inbox), PR_RULE_FOLDER_FID: inbox.fid,
            PR_RULE_ID: rule[PR_RULE_ID]})

    @property
    def counter(self) -> int:
        """The database's global counter: the last ID given out."""
        return self.database.counter

    @counter.setter
    def counter(self, value: int) -> None:
        self.database.counter = value

    def next_id(self) -> int:
        self.counter += 1
        return fid(self.REPL, self.counter)

    def add_rules(self, folder: "Folder", rules) -> None:
        """Rules for `folder`, as a client's RopModifyRules adds them: copies of `rules`, each given this store's
        next PR_RULE_ID."""
        for rule in rules:
            folder.rules.append({**rule, PR_RULE_ID: self.next_id()})
        folder.props[PR_HAS_RULES] = bool(folder.rules)

    def folder(self, name: str, parent: Optional[Folder], folder_type: int = FOLDER_GENERIC) -> Folder:
        made = Folder(self.next_id(), name, parent, {PR_DISPLAY_NAME: name}, folder_type=folder_type)
        self.folders[made.fid] = made
        if parent is not None:
            parent.children.append(made)
        return made


# The folders a public folders logon lists (MS-OXCSTOR 2.2.1.1.4), by their roles there, and whether this server has
# each. It has no offline address book or NNTP folders, as Exchange 2013-2019 haven't (MS-OXCSTOR note 9), and gives
# their IDs as 0. It has the free/busy folders MS-OXOPFFB describes: SCHEDULE+ FREE BUSY in the non-interpersonal
# subtree (3.1.4.1.2) and in it the folder for the site, the administrative group its users are in, named "EX:" and
# their address book DN up to "/cn" (3.1.4.1.2.2).
PUBLIC_SPECIAL = (("Public Folders Root", True), ("Interpersonal messages subtree", True),
                  ("Non-interpersonal messages subtree", True), ("EForms Registry", True), ("Free/Busy Data", True),
                  ("Offline address book Data", False), ("EForms Registry for the user's locale", True),
                  ("Local Site's Free/Busy Data", True), ("Local Site's Offline Address Book Data", False),
                  ("NNTP Article Index", False))
MDB_PROVIDER_PUBLIC = bytes.fromhex("70fab278f7afcd119bc800aa002fc45a")  # pbExchangeProviderPublicGuid


class PublicStore(MailboxStore):
    """The server's public folders store: the root, its two subtrees, and the EForms registries and the free/busy
    folders in the non-interpersonal subtree (the user's locale's registry inside the registry, the site's free/busy
    folder inside SCHEDULE+ FREE BUSY), named by their roles or, for free/busy, as MS-OXOPFFB names them. Its IDs count from
    0x100000, so they never equal a mailbox's."""

    def __init__(self, server_dn: str):
        self.owner = None
        self.guid = uuid.uuid5(uuid.NAMESPACE_DNS, "public." + server_dn).bytes_le
        self.database = Database(uuid.uuid5(uuid.NAMESPACE_DNS, "public-replica." + server_dn).bytes_le, 0x100000)
        self.repl_guid = self.database.repl_guid
        self.replicas = self.database.replicas
        self.folders: Dict[int, Folder] = {}
        self.oof_history: Dict[int, set] = {}  # an ST_KEEP_OOF_HIST rule's ID -> its senders' search keys
        self.names: Dict[tuple, int] = self.database.names  # named properties, the database's (Database)
        root = self.folder(PUBLIC_SPECIAL[0][0], None, FOLDER_ROOT)
        ipm, non_ipm = self.folder(PUBLIC_SPECIAL[1][0], root), self.folder(PUBLIC_SPECIAL[2][0], root)
        forms = self.folder(PUBLIC_SPECIAL[3][0], non_ipm)
        free_busy = self.folder("SCHEDULE+ FREE BUSY", non_ipm)
        site = "EX:" + server_dn[:server_dn.lower().index("/cn")]
        made = {0: root, 1: ipm, 2: non_ipm, 3: forms, 4: free_busy, 6: self.folder(PUBLIC_SPECIAL[6][0], forms),
                7: self.folder(site, free_busy)}
        self.special = [made.get(i) for i in range(len(PUBLIC_SPECIAL))]
        self.receive = {}

    # In EntryIDs, the public store's provider UID is fixed (MS-OXCDATA 2.2.4.1)
    PROVIDER_FOLDER, PROVIDER_MESSAGE = 0x0003, 0x0009  # eitLTPublicFolder, eitLTPublicMessage

    @property
    def provider_uid(self) -> bytes:
        return bytes.fromhex("1a447390aa6611cd9bc800aa002fc45a")


# ----- the buffer ------------------------------------------------------------------------------------------------
#
# A PtypString8 value is in the code page the client gave EcDoConnect (ulCpid, "the code page in which text data is
# sent", MS-OXCRPC 3.1.4.1): MS-OXCDATA 2.11.1.2 has the strings of requests to a message store in that code page,
# MS-OXCPRPT 3.2.5.1 has the server use the Logon object's code page for strings in MBCS format, and MS-OXCDATA
# 2.8.3.1 has a RecipientRow's strings without its U flag in it. The server keeps strings as text and converts them
# with that code page each way (codepages: MultiByteToWideChar and WideCharToMultiByte's tables).


def string8(text: str, code_page: int) -> bytes:
    """A PtypString8 value's bytes in `code_page`, without its terminating NUL."""
    return codepages.encode(text, code_page)[0]


def text8(data: bytes, code_page: int) -> str:
    """The text of a PtypString8 value's bytes in `code_page`."""
    return codepages.decode(data, code_page)



class In:
    """A ROP request: little-endian fields, no alignment. Its PtypString8 values are in `code_page`, the session's
    (string8)."""

    def __init__(self, data: bytes, at: int = 0, code_page: int = 1252):
        self.data, self.at, self.code_page = data, at, code_page

    def part(self, data: bytes) -> "In":
        """A buffer inside this one (a restriction's or an action block's), its strings in the same code page."""
        return In(data, code_page=self.code_page)

    def take(self, n: int) -> bytes:
        if self.at + n > len(self.data):
            raise ValueError(f"ROP buffer ends at {self.at:#x}")
        raw = self.data[self.at:self.at + n]
        self.at += n
        return raw

    def u8(self) -> int: return self.take(1)[0]
    def u16(self) -> int: return struct.unpack("<H", self.take(2))[0]
    def u32(self) -> int: return struct.unpack("<I", self.take(4))[0]
    def u64(self) -> int: return struct.unpack("<Q", self.take(8))[0]

    def cstring(self) -> str:
        end = self.data.index(b"\0", self.at)
        text = text8(self.data[self.at:end], self.code_page)
        self.at = end + 1
        return text

    def wstring(self) -> str:
        end = self.at
        while self.data[end:end + 2] != b"\0\0":
            end += 2
        text = self.data[self.at:end].decode("utf-16-le")
        self.at = end + 2
        return text

    def tags(self, count: int) -> List[int]:
        return [self.u32() for _ in range(count)]

    def value(self, kind: int):
        """A property value of type `kind` (MS-OXCDATA 2.11)."""
        if kind == PT_SHORT:
            return struct.unpack("<h", self.take(2))[0]
        if kind in (PT_LONG, PT_ERROR):
            return self.u32()
        if kind == PT_BOOLEAN:
            return bool(self.u8())
        if kind in (PT_I8, PT_SYSTIME):
            return self.u64()
        if kind in FLOATING:  # PtypFloating32, PtypFloating64, PtypCurrency, PtypFloatingTime (MS-OXCDATA 2.11.1)
            return struct.unpack(FLOATING[kind], self.take(struct.calcsize(FLOATING[kind])))[0]
        if kind == PT_STRING8:
            return self.cstring()
        if kind == PT_UNICODE:
            return self.wstring()
        if kind == PT_CLSID:
            return self.take(16)
        if kind in (PT_BINARY, PT_OBJECT, PT_SVREID):
            return self.take(self.u16())
        if kind == PT_NULL:
            return None
        if kind == PT_SRESTRICTION:
            start = self.at
            decoded = read_restriction(self)
            return Encoded(self.data[start:self.at], decoded, self.code_page)
        if kind == PT_ACTIONS:
            start = self.at
            decoded = read_actions(self)
            return Encoded(self.data[start:self.at], decoded, self.code_page)
        if kind & MV_FLAG:
            return [self.value(kind & ~MV_FLAG) for _ in range(self.u32())]
        raise NotImplementedError(f"property type {kind:#06x}")

    def tagged(self):
        """A TaggedPropertyValue: (tag, value)."""
        tag = self.u32()
        return tag, self.value(tag & 0xFFFF)


class Out:
    """A ROP response: its PtypString8 values are written in `code_page`, the session's (string8)."""

    def __init__(self, code_page: int = 1252):
        self.data = bytearray()
        self.code_page = code_page

    def u8(self, v): self.data += bytes([v & 0xFF])
    def u16(self, v): self.data += struct.pack("<H", v & 0xFFFF)
    def u32(self, v): self.data += struct.pack("<I", v & 0xFFFFFFFF)
    def u64(self, v): self.data += struct.pack("<Q", v & 0xFFFFFFFFFFFFFFFF)
    def raw(self, b): self.data += b

    def tagged(self, tag: int, value) -> None:
        """A TaggedPropertyValue: the tag, then the value."""
        self.u32(tag)
        self.value(tag & 0xFFFF, value)

    def typed_string(self, text: Optional[str]) -> None:
        """A TypedString (MS-OXCDATA 2.11.1.3): type 0 when absent, 1 when empty, else 3 (reduced Unicode: one
        byte a character) or 4 (UTF-16) when a character is above U+00FF. EMSMDB32 turns every TypedString of
        RopOpenMessage into Unicode, so it misreads type 2 (8-bit)."""
        if text is None:
            self.u8(0)
        elif not text:
            self.u8(1)
        elif all(ord(c) < 0x100 for c in text):
            self.u8(3), self.raw(text.encode("latin-1") + b"\0")
        else:
            self.u8(4), self.raw(text.encode("utf-16-le") + b"\0\0")

    def value(self, kind: int, value) -> None:
        if kind == PT_SHORT:
            self.data += struct.pack("<h", value)
        elif kind in (PT_LONG, PT_ERROR):
            self.u32(value)
        elif kind == PT_BOOLEAN:
            self.u8(1 if value else 0)
        elif kind in (PT_I8, PT_SYSTIME):
            self.u64(value)
        elif kind in FLOATING:
            self.data += struct.pack(FLOATING[kind], value)
        elif kind == PT_STRING8:
            self.raw(string8(value, self.code_page) + b"\0")
        elif kind == PT_UNICODE:
            self.raw(value.encode("utf-16-le") + b"\0\0")
        elif kind == PT_CLSID:
            self.raw(value)
        elif kind in (PT_BINARY, PT_OBJECT, PT_SVREID):
            self.u16(len(value)), self.raw(value)
        elif kind & MV_FLAG:
            self.u32(len(value))
            for item in value:
                self.value(kind & ~MV_FLAG, item)
        elif kind == PT_NULL:
            pass
        elif kind in (PT_SRESTRICTION, PT_ACTIONS):
            self.raw(encoded_in(value, self.code_page))
        else:
            raise NotImplementedError(f"property type {kind:#06x}")


RECIPIENT_STANDARD = (PR_DISPLAY_NAME, PR_ADDRTYPE, PR_EMAIL_ADDRESS, PR_RECIPIENT_TYPE, PR_ROWID, PR_INSTANCE_KEY)


def recipient_columns(recipients: List[Dict[int, object]]) -> List[int]:
    """The columns a message's RecipientRows carry beside the standard fields: every other property any recipient
    has, in first-seen order."""
    columns: List[int] = []
    for recipient in recipients:
        columns += [t for t in recipient if t not in RECIPIENT_STANDARD and t not in columns]
    return columns


def write_recipient_row(w: Out, recipient: Dict[int, object], columns: List[int]) -> None:
    """A RecipientRow (MS-OXCDATA 2.8.3): RecipientFlags with the address type (an X500 DN for EX, SMTP, or
    NoType with the type spelled out), the e-mail address and display name, then the other columns."""
    kind, address = recipient.get(PR_ADDRTYPE, ""), recipient.get(PR_EMAIL_ADDRESS)
    name = recipient.get(PR_DISPLAY_NAME)
    flags = (0x0010 if name is not None else 0) | (0x0040 if name is not None else 0)
    if kind == "EX":
        flags |= 0x0001
    elif kind == "SMTP":
        flags |= 0x0003 | (0x0008 if address is not None else 0)
    else:
        flags |= (0x8000 if kind else 0) | (0x0008 if address is not None else 0)
    w.u16(flags)
    if kind == "EX":
        w.u8(0), w.u8(0), w.raw(string8(address or "", w.code_page) + b"\0")
    elif kind and kind != "SMTP":
        w.raw(string8(kind, w.code_page) + b"\0")
    if flags & 0x0008:
        w.raw(string8(address, w.code_page) + b"\0")
    if flags & 0x0010:
        w.raw(string8(name, w.code_page) + b"\0")
    w.u16(len(columns))
    write_row(w, recipient, columns)


PR_TRANSMITABLE_DISPLAY_NAME, PR_SEND_RICH_INFO = 0x3A20001E, 0x3A40000B
PR_SEARCH_KEY, PR_DISPLAY_TYPE, PR_ENTRYID = 0x300B0102, 0x39000003, 0x0FFF0102
ADDRESS_TYPES = {1: "EX", 2: "MSMAIL", 3: "SMTP", 4: "FAX", 5: "PROFS"}  # RecipientFlags Type (MS-OXCDATA 2.8.3.1)


def read_row(r: In, columns: List[int], unicode: bool = False) -> Dict[int, object]:
    """A PropertyRow (MS-OXCDATA 2.8.1) of `columns`: flag 0 and the values, or flag 1 and each value flagged (0
    there, 1 not there, 0x0A an error code). Strings are 8-bit unless `unicode`."""
    flagged, props = r.u8(), {}
    for tag in columns:
        kind = tag & 0xFFFF
        if unicode and kind == PT_STRING8:
            kind = PT_UNICODE
        if flagged:
            flag = r.u8()
            if flag == 0x01:
                continue
            if flag == 0x0A:
                props[(tag & 0xFFFF0000) | PT_ERROR] = r.u32()
                continue
        props[tag] = r.value(kind)
    return props


def read_recipient_row(r: In, columns: List[int], prefix: str = "") -> Dict[int, object]:
    """A RecipientRow (MS-OXCDATA 2.8.3) as a recipient's properties: the address type from Type (or AddressType
    when O is set), the X500 DN of an X500DN recipient (its first AddressPrefixUsed characters from `prefix`, the
    session's szDNPrefix, which MS-OXCRPC says is used "to build message recipients") or EmailAddress as
    PR_EMAIL_ADDRESS, DisplayName,
    TransmittableDisplayName (DisplayName when S is set), PR_SEND_RICH_INFO false when N is set, then the first
    RecipientColumnCount of `columns`."""
    flags = r.u16()
    unicode = bool(flags & 0x0200)
    text = r.wstring if unicode else r.cstring
    kind = flags & 0x0007
    recipient: Dict[int, object] = {}
    if kind == 1:
        used = r.u8()
        recipient[PR_DISPLAY_TYPE] = r.u8()
        recipient[PR_EMAIL_ADDRESS] = prefix[:used] + r.cstring()
    if kind in (6, 7):
        recipient[PR_ENTRYID] = r.take(r.u16())
        recipient[PR_SEARCH_KEY] = r.take(r.u16())
    if flags & 0x8000:
        recipient[PR_ADDRTYPE] = text()
    elif kind in ADDRESS_TYPES:
        recipient[PR_ADDRTYPE] = ADDRESS_TYPES[kind]
    if flags & 0x0008:
        recipient[PR_EMAIL_ADDRESS] = text()
    if flags & 0x0010:
        recipient[PR_DISPLAY_NAME] = text()
    if flags & 0x0400:
        recipient[0x39FF001E] = text()  # PR_7BIT_DISPLAY_NAME, the SimpleDisplayName
    if flags & 0x0020:
        recipient[PR_TRANSMITABLE_DISPLAY_NAME] = text()
    elif flags & 0x0040 and PR_DISPLAY_NAME in recipient:
        recipient[PR_TRANSMITABLE_DISPLAY_NAME] = recipient[PR_DISPLAY_NAME]
    if flags & 0x0100:
        recipient[PR_SEND_RICH_INFO] = False
    count = r.u16()
    recipient.update(read_row(r, columns[:count], unicode))
    return recipient


def sender_key(props: Dict[int, object]) -> Optional[bytes]:
    """A message's PidTagSenderSearchKey: as stored, or made as MS-OXOMSG 2.2.1.52 gives it, the address type and
    address with a colon between, in capitals and ended by a NUL, as MAPI writes search keys."""
    if SENDER["SEARCH_KEY"] in props:
        return bytes(props[SENDER["SEARCH_KEY"]])
    address = props.get(SENDER["EMAIL"])
    if not address:
        return None
    return f"{props.get(SENDER['ADDRTYPE'], '')}:{address}".upper().encode("cp1252") + b"\0"


def forward_recipients(data: bytes, code_page: int = 1252) -> List[Dict[int, object]]:
    """The recipients of an OP_FORWARD or OP_DELEGATE action of a standard rule (MS-OXORULE 2.2.5.1.2.4):
    RecipientCount, then each RecipientBlockData: Reserved, NoOfProperties and the TaggedPropertyValues (the
    counts are 2 bytes in a standard rule's actions), their strings in `code_page`."""
    r = In(data, code_page=code_page)
    recipients = []
    for _ in range(r.u16()):
        r.u8()
        recipients.append(dict(r.tagged() for _ in range(r.u16())))
    return recipients


def logon_time(when: float) -> bytes:
    t = time.gmtime(when)
    return struct.pack("<BBBBBBH", t.tm_sec, t.tm_min, t.tm_hour, (t.tm_wday + 1) % 7, t.tm_mday, t.tm_mon,
                       t.tm_year)


def rules_size(rules) -> int:
    """The aggregate size of a folder's rules, which MS-OXORULE 3.2.5.2 lets a server limit (its note 20): here the
    bytes of each rule's property values as a ROP buffer carries them."""
    total = 0
    for rule in rules:
        for tag, value in rule.items():
            w = Out()
            w.value(tag & 0xFFFF, value)
            total += 4 + len(w.data)
    return total


def write_row(w: Out, props: Dict[int, object], tags: List[int], unicode: bool = False, room: Optional[int] = None,
              size_limit: int = 0, cut: int = 0) -> None:
    """A PropertyRow (MS-OXCDATA 2.8.1). A StandardPropertyRow (flag 0) holds the values when all are there and
    every tag has a type. Otherwise it is a FlaggedPropertyRow (flag 1), which MS-OXCDATA 2.8.1.2 also requires
    when a PtypUnspecified tag gets its value's type: each value is a FlaggedPropertyValue (flag 0 and the value,
    or 0x0A and an error code when it isn't there, 2.11.5), or for a PtypUnspecified tag a
    FlaggedPropertyValueWithType: the type, then the flag, then the value (2.11.6). A missing PtypUnspecified
    property is given as PtypErrorCode, flag 0x0A and NotFound.

    With `room` (the bytes left in the ROP response buffer) or `size_limit` (a nonzero PropertySizeLimit), a
    PtypBinary, PtypObject or string value larger than either is given as PtypErrorCode NotEnoughMemory instead,
    as MS-OXCPRPT 3.2.5.1's note <4> says Exchange 2003 and 2007 do; MS-OXCDATA 2.4.2 has the client then read it
    with RopOpenStream. The values are fitted in the order asked for.

    With `cut`, a PtypBinary or string value longer than `cut` bytes is cut to that many, as a table's rows are
    (MS-OXCTABL's RopQueryRows ROP Response Buffer: "If a property value is greater than 510 bytes in size, it
    MUST be truncated to 510 bytes")."""
    found = []
    for tag in tags:
        base, kind = tag & 0xFFFF0000, tag & 0xFFFF
        if kind & MV_INSTANCE:  # a multivalue instance: one value, of the single-valued type (MS-OXCDATA 2.11.1.3)
            found.append((kind & ~(MV_FLAG | MV_INSTANCE), props[tag]) if tag in props else None)
            continue
        stored = next((t for t in props if t & 0xFFFF0000 == base and not t & MV_INSTANCE), None)
        if stored is None:
            found.append(None)
            continue
        value, have = props[stored], stored & 0xFFFF
        if kind == PT_UNSPECIFIED:
            kind = PT_UNICODE if have in (PT_STRING8, PT_UNICODE) and unicode else have
        elif kind != have and not (kind in (PT_STRING8, PT_UNICODE) and have in (PT_STRING8, PT_UNICODE)):
            found.append(None)  # stored with another type: not there as the type asked for
            continue
        if cut and kind == PT_STRING8 and len(string8(value, w.code_page)) > cut:
            value = text8(string8(value, w.code_page)[:cut], w.code_page)
        elif cut and kind == PT_UNICODE and len(value) > cut // 2:
            value = value[:cut // 2]
        elif cut and kind in (PT_BINARY, PT_OBJECT) and len(value) > cut:
            value = value[:cut]
        found.append((kind, value))
    errors = [ecNotFound if item is None else None for item in found]
    if room is not None or size_limit:
        sizes = []
        for item in found:
            out = Out(w.code_page)
            if item is not None:
                out.value(*item)
            sizes.append(len(out.data))
        # what isn't a large value: the row's flag, each value's type and flag, and the small values
        left = (room if room is not None else 1 << 32) - 1 - sum(
            (2 if tag & 0xFFFF == PT_UNSPECIFIED else 0) + 1 for tag in tags)
        large = [item is not None and item[0] in (PT_BINARY, PT_OBJECT, PT_STRING8, PT_UNICODE) for item in found]
        left -= sum(size for size, big in zip(sizes, large) if not big)
        for i, (size, big) in enumerate(zip(sizes, large)):
            if not big:
                continue
            if size > left or (size_limit and size > size_limit):
                errors[i] = ecNotEnoughMemory
                left -= 4
            else:
                left -= size
    flagged = any(e is not None for e in errors) or any(tag & 0xFFFF == PT_UNSPECIFIED for tag in tags)
    w.u8(1 if flagged else 0)
    for tag, item, error in zip(tags, found, errors):
        typed = tag & 0xFFFF == PT_UNSPECIFIED
        if error is not None:
            if typed:
                w.u16(PT_ERROR)
            w.u8(0x0A)
            w.u32(error)
            continue
        if typed:
            w.u16(item[0])
        if flagged:
            w.u8(0)
        w.value(*item)


def expand_instances(rows: List[Dict[int, object]], tags: List[int]) -> List[Dict[int, object]]:
    """Rows expanded into multivalue instances (MS-OXCTABL 2.2.1, 3.2.5.1): for a column or sort order whose tag
    has the MultivalueInstance bit (0x2000, with the Multivalue bit; MS-OXCDATA 2.11.1.3), each row with several
    values for that property becomes one row per value, holding that single value under the column's tag and
    every other property as it was. Each instance keeps its PidTagInstID and gets its own PidTagInstanceNum, from
    0. A row without the property, or with no values, stays one row without it."""
    instance_tags = []
    for tag in tags:
        if tag & 0xFFFF & (MV_FLAG | MV_INSTANCE) == MV_FLAG | MV_INSTANCE and tag not in instance_tags:
            instance_tags.append(tag)
    for tag in instance_tags:
        stored_tag = tag & ~MV_INSTANCE
        expanded = []
        for row in rows:
            values = row.get(stored_tag)
            if not values:
                expanded.append(row)
                continue
            for value in values:
                instance = dict(row)
                instance[tag] = value
                expanded.append(instance)
        rows = expanded
    if instance_tags:
        counts: Dict[object, int] = {}
        for row in rows:
            key = row.get(PR_INST_ID, id(row))
            row[PR_INSTANCE_NUM] = counts.get(key, 0)
            counts[key] = row[PR_INSTANCE_NUM] + 1
    return rows


def _sort_key(value):
    if value is None:
        return (0, 0)
    if isinstance(value, str):
        return (1, value.lower())
    if isinstance(value, (bytes, bytearray)):
        return (1, bytes(value))
    return (1, value)


RES_AND, RES_OR, RES_NOT, RES_CONTENT, RES_PROPERTY, RES_COMPAREPROPS, RES_BITMASK, RES_SIZE, RES_EXIST, \
    RES_SUB, RES_COMMENT, RES_COUNT = range(12)


# EMSMDB32 writes a NULL restriction (no condition, as the Out of Office Assistant's AutoReply rule has) as the one
# byte 0xFF, a RestrictType MS-OXCDATA doesn't list. Like a NULL restriction in MAPI, it matches every message.
RES_NONE = 0xFF


def read_restriction(r: In) -> dict:
    """A restriction in a ROP buffer (MS-OXCDATA 2.12), with 2-byte counts."""
    rt = r.u8()
    res = {"rt": rt}
    if rt in (RES_AND, RES_OR):
        res["list"] = [read_restriction(r) for _ in range(r.u16())]
    elif rt == RES_NOT:
        res["res"] = read_restriction(r)
    elif rt == RES_CONTENT:
        res["fuzzy"], res["tag"] = r.u32(), r.u32()
        res["prop"] = r.tagged()
    elif rt == RES_PROPERTY:
        res["op"], res["tag"] = r.u8(), r.u32()
        res["prop"] = r.tagged()
    elif rt == RES_COMPAREPROPS:
        res["op"], res["tag"], res["tag2"] = r.u8(), r.u32(), r.u32()
    elif rt == RES_BITMASK:
        res["op"], res["tag"], res["mask"] = r.u8(), r.u32(), r.u32()
    elif rt == RES_SIZE:
        res["op"], res["tag"], res["size"] = r.u8(), r.u32(), r.u32()
    elif rt == RES_EXIST:
        res["tag"] = r.u32()
    elif rt == RES_SUB:
        res["tag"] = r.u32()
        res["res"] = read_restriction(r)
    elif rt == RES_COMMENT:
        res["values"] = [r.tagged() for _ in range(r.u8())]
        res["res"] = read_restriction(r) if r.u8() else None
    elif rt == RES_COUNT:
        res["count"] = r.u32()
        res["res"] = read_restriction(r)
    elif rt != RES_NONE:
        raise NotImplementedError(f"restriction type {rt}")
    return res


def write_restriction(w: "Out", res: dict) -> None:
    """A restriction in a ROP buffer, as read_restriction reads one, its PtypString8 values in w's code page."""
    rt = res["rt"]
    w.u8(rt)
    if rt in (RES_AND, RES_OR):
        w.u16(len(res["list"]))
        for item in res["list"]:
            write_restriction(w, item)
    elif rt == RES_NOT:
        write_restriction(w, res["res"])
    elif rt == RES_CONTENT:
        w.u32(res["fuzzy"]), w.u32(res["tag"]), w.tagged(*res["prop"])
    elif rt == RES_PROPERTY:
        w.u8(res["op"]), w.u32(res["tag"]), w.tagged(*res["prop"])
    elif rt == RES_COMPAREPROPS:
        w.u8(res["op"]), w.u32(res["tag"]), w.u32(res["tag2"])
    elif rt == RES_BITMASK:
        w.u8(res["op"]), w.u32(res["tag"]), w.u32(res["mask"])
    elif rt == RES_SIZE:
        w.u8(res["op"]), w.u32(res["tag"]), w.u32(res["size"])
    elif rt == RES_EXIST:
        w.u32(res["tag"])
    elif rt == RES_SUB:
        w.u32(res["tag"])
        write_restriction(w, res["res"])
    elif rt == RES_COMMENT:
        w.u8(len(res["values"]))
        for tag, value in res["values"]:
            w.tagged(tag, value)
        w.u8(1 if res["res"] is not None else 0)
        if res["res"] is not None:
            write_restriction(w, res["res"])
    elif rt == RES_COUNT:
        w.u32(res["count"])
        write_restriction(w, res["res"])


def encoded_in(value: Encoded, code_page: int) -> bytes:
    """A rule's condition or actions, or a restriction, as a client on `code_page` reads it. A rule isn't owned by a
    message, so its PtypString8 values are in the code page of the reader's Logon object, its session's (MS-OXCPRPT
    3.2.5.1, MS-OXCROPS 3.1.5.4): the server gives the values the uploader's session sent, converted from its code
    page to the reader's. On the uploader's own code page the bytes are the uploader's."""
    if value.code_page == code_page:
        return value.raw
    w = Out(code_page)
    if isinstance(value.decoded, dict):
        write_restriction(w, value.decoded)
        return bytes(w.data)
    w.u16(len(value.decoded))
    for action in value.decoded:
        data = action_data_in(action, code_page)
        w.u16(9 + len(data)), w.u8(action["type"]), w.u32(action["flavor"]), w.u32(action["flags"]), w.raw(data)
    return bytes(w.data)


def action_data_in(action: dict, code_page: int) -> bytes:
    """An action block's ActionData with its PtypString8 values in `code_page`: the TaggedPropertyValues of
    OP_FORWARD and OP_DELEGATE's RecipientBlockData and of OP_TAG (MS-OXORULE 2.2.5.1.2.4, 2.2.5.1.2.6) are the
    data with strings. The other actions' data are IDs, entry IDs and codes (2.2.5.1.2.1-2.2.5.1.2.5), kept."""
    data, source = action["data"], action.get("code_page", 1252)
    if action["type"] not in (OP_FORWARD, OP_DELEGATE, OP_TAG) or source == code_page:
        return data
    r, w = In(data, code_page=source), Out(code_page)
    if action["type"] == OP_TAG:
        w.tagged(*r.tagged())
    else:
        count = r.u16()
        w.u16(count)
        for _ in range(count):
            w.u8(r.u8())
            n = r.u16()
            w.u16(n)
            for _ in range(n):
                w.tagged(*r.tagged())
    return bytes(w.data) + data[r.at:]


OP_MOVE, OP_COPY, OP_REPLY, OP_OOF_REPLY, OP_DEFER_ACTION, OP_BOUNCE, OP_FORWARD, OP_DELEGATE, OP_TAG, \
    OP_DELETE, OP_MARK_AS_READ = range(1, 12)


def read_actions(r: In) -> List[dict]:
    """A RuleAction (MS-OXORULE 2.2.5): NoOfActions, then each ActionBlock: ActionLength, ActionType,
    ActionFlavor, ActionFlags and ActionData, kept raw and, for the folder actions, read."""
    actions = []
    for _ in range(r.u16()):
        block = r.part(r.take(r.u16()))
        action = {"type": block.u8(), "flavor": block.u32(), "flags": block.u32()}
        action["data"] = block.data[block.at:]
        action["code_page"] = block.code_page  # the code page of the strings in its data
        if action["type"] in (OP_MOVE, OP_COPY):
            in_this_store = block.u8()
            store_eid = block.take(block.u16())
            folder_eid = block.take(block.u16())
            action.update(in_this_store=in_this_store, store_eid=store_eid, folder_eid=folder_eid)
            if len(folder_eid) == 21 and folder_eid[0] == 1:  # a ServerEid: Ours, FolderId, MessageId, Instance
                action["folder"] = struct.unpack_from("<Q", folder_eid, 1)[0]
        actions.append(action)
    return actions


def _find(row: dict, tag: int):
    base = tag & 0xFFFF0000
    return next((v for t, v in row.items() if t & 0xFFFF0000 == base), None)


def with_subject(props: Dict[int, object]) -> Dict[int, object]:
    """The message's properties with its subject in both forms: PidTagSubject is PidTagSubjectPrefix followed by
    PidTagNormalizedSubject (MS-OXCMSG 2.2.1.46), and a client may set either. EMSMDB32 sends the two parts."""
    props = dict(props)
    if PR_SUBJECT in props and PR_NORMALIZED_SUBJECT not in props:
        from .mapistore import subject_parts

        props[PR_SUBJECT_PREFIX], props[PR_NORMALIZED_SUBJECT] = subject_parts(props[PR_SUBJECT])
    elif PR_NORMALIZED_SUBJECT in props and PR_SUBJECT not in props:
        props[PR_SUBJECT] = props.get(PR_SUBJECT_PREFIX, "") + props[PR_NORMALIZED_SUBJECT]
    return props


def kept_props(message, props: Optional[Dict[int, object]] = None) -> Dict[int, object]:
    """A message's properties (`props`, its own by default) with what the server keeps for it: the subject in both
    forms (with_subject), and PidTagHasAttachments and mfHasAttach in PidTagMessageFlags from its attachments
    (MS-OXCMSG 2.2.1.2, 2.2.1.6, 3.2.5.15)."""
    props = with_subject(message.props if props is None else props)
    props[PR_HASATTACH] = bool(message.attachments)
    flags = props.get(PR_MESSAGE_FLAGS, 0) & ~MSGFLAG_HASATTACH
    props[PR_MESSAGE_FLAGS] = flags | (MSGFLAG_HASATTACH if message.attachments else 0)
    return props


def rule_row(message) -> Dict[int, object]:
    """What a rule's condition is tested against (MS-OXORULE 3.2.5.1.1): the message's properties as the server
    keeps them (kept_props), and its subobject tables for RES_SUBRESTRICTION (MS-OXCDATA 2.12.8): under
    PidTagMessageRecipients the recipient table's rows, and under PidTagMessageAttachments the attachment table's."""
    row = kept_props(message)
    row[PR_MESSAGE_RECIPIENTS] = [dict(r) for r in message.recipients]
    row[PR_MESSAGE_ATTACHMENTS] = [{**a.props, PR_ATTACH_NUM: a.num} for a in message.attachments]
    return row


RELOP_MEMBER_OF_DL = 0x64
PS_MAPI = struct.pack("<IHH", 0x00020328, 0, 0) + bytes.fromhex("c000000000000046")
PS_INTERNET_HEADERS = struct.pack("<IHH", 0x00020386, 0, 0) + bytes.fromhex("c000000000000046")


def matches(res: dict, row: dict, member_of=None) -> bool:
    """Whether `row` passes the restriction. `member_of(entry_id, list_entry_id)` answers RELOP_MEMBER_OF_DL
    (MS-OXCDATA 2.12.5.1): whether the object one address-book entry ID names is in the membership of the
    distribution list the other names. Without it, RELOP_MEMBER_OF_DL is false."""
    rt = res["rt"]
    if rt == RES_NONE:
        return True
    if rt == RES_AND:
        return all(matches(x, row, member_of) for x in res["list"])
    if rt == RES_OR:
        return any(matches(x, row, member_of) for x in res["list"])
    if rt == RES_NOT:
        return not matches(res["res"], row, member_of)
    if rt == RES_EXIST:
        return _find(row, res["tag"]) is not None
    if rt in (RES_COMMENT, RES_COUNT):
        return res["res"] is None or matches(res["res"], row, member_of)
    if rt == RES_SUB:
        # MS-OXCDATA 2.12.8: the subrestriction applied to the rows of the subobject's table (the recipients or the
        # attachments), true when one of them passes it; a row with no such table (rule_row makes them) has none
        sub = row.get(res["tag"])
        return isinstance(sub, list) and any(matches(res["res"], r, member_of) for r in sub)
    have = _find(row, res["tag"])
    if have is None:
        return False
    if rt == RES_BITMASK:
        return bool(have & res["mask"]) == bool(res["op"])
    if rt == RES_SIZE:
        size = len(have) if isinstance(have, (str, bytes)) else 4
        return _compare(res["op"], size, res["size"])
    if rt == RES_COMPAREPROPS:
        other = _find(row, res["tag2"])
        return other is not None and _compare(res["op"], have, other)
    want = res["prop"][1]
    if rt == RES_PROPERTY and res["op"] == RELOP_MEMBER_OF_DL:
        return member_of is not None and member_of(bytes(have), bytes(want))
    if isinstance(have, str) and isinstance(want, str) and (rt == RES_CONTENT or True):
        if rt == RES_CONTENT and res["fuzzy"] & 0x10000 or rt != RES_CONTENT:
            have, want = have.lower(), want.lower()
    if rt == RES_CONTENT:
        level = res["fuzzy"] & 0xF
        if isinstance(have, list):
            return any(want == h for h in have)
        return have == want if level == 0 else (want in have if level == 1 else have.startswith(want))
    if isinstance(have, list) and not isinstance(want, list):
        # A multivalued property and a single value (MS-OXCDATA 2.12.5.1): each value is compared, and one match
        # satisfies the restriction; for RELOP_NE, none may match.
        if res["op"] == 5:
            return not any(_compare(4, h, want) for h in have)
        return any(_compare(res["op"], h, want) for h in have)
    return _compare(res["op"], have, want)


def _compare(op: int, a, b) -> bool:
    try:
        return {0: a < b, 1: a <= b, 2: a > b, 3: a >= b, 4: a == b, 5: a != b}.get(op, False)
    except TypeError:
        return False


# ----- the ROPs --------------------------------------------------------------------------------------------------


# ----- FastTransfer streams (MS-OXCFXICS 2.2.4) -----------------------------------------------------------------

FX_START_RECIP, FX_END_TO_RECIP = 0x40030003, 0x40040003  # markers (MS-OXCFXICS 2.2.4.1.4)
FX_NEW_ATTACH, FX_END_ATTACH = 0x40000003, 0x400E0003
FX_START_EMBED, FX_END_EMBED = 0x40010003, 0x40020003
META_FX_DEL_PROP = 0x40160003  # MetaTagFXDelProp (MS-OXCFXICS 2.2.4.1.5.1)
PR_MESSAGE_RECIPIENTS, PR_MESSAGE_ATTACHMENTS = 0x0E12000D, 0x0E13000D
NON_TRANSMITTABLE = range(0x6600, 0x6800)  # provider-defined internal non-transmittable IDs (MS-OXPROPS 1.3.3)
FIXED_SIZES = {PT_SHORT: 2, PT_LONG: 4, PT_ERROR: 4, PT_BOOLEAN: 2, 0x0004: 4, 0x0005: 8, 0x0006: 8, 0x0007: 8,
               PT_I8: 8, PT_SYSTIME: 8, PT_CLSID: 16}


class FastTransferStream:
    """A FastTransfer stream as its atoms (MS-OXCFXICS 2.2.4.1): each (bytes, splittable). A buffer may end
    between two atoms or inside a varSizeValue, never inside another atom."""

    def __init__(self, names: Dict[tuple, int], send_options: int, code_page: int = 1252):
        self.atoms: List[tuple] = []
        self.code_page = code_page  # the connection's, for PtypString8 values
        self.by_id = {ident: name for name, ident in names.items()}
        self.unicode = send_options & 0x09  # Unicode or ForceUnicode; with neither, strings go as PtypString8
        self.force = send_options & 0x08

    def marker(self, value: int) -> None:
        self.atoms.append((struct.pack("<I", value), False))

    def string_type(self, kind: int) -> int:
        """MS-OXCFXICS 3.2.5.8.1.1: no flags, the connection's code page (PtypString8); Unicode, as stored;
        ForceUnicode, Unicode."""
        if kind not in (PT_STRING8, PT_UNICODE):
            return kind
        if self.force:
            return PT_UNICODE
        return kind if self.unicode else PT_STRING8

    def prop(self, tag: int, value) -> None:
        ident, kind = tag >> 16, tag & 0xFFFF
        base = self.string_type(kind & ~MV_FLAG)
        kind = base | (kind & MV_FLAG)
        info = struct.pack("<HH", kind, ident)
        if ident >= 0x8000:  # namedPropInfo: the property set, then 0 and a LID or 1 and a name
            guid, name_kind, name = self.by_id[ident]
            info += guid + (struct.pack("<BI", 0, name) if name_kind == 0
                            else b"\x01" + (name + "\0").encode("utf-16-le"))
        self.atoms.append((info, False))
        if kind & MV_FLAG:
            self.atoms.append((struct.pack("<I", len(value)), False))
            for item in value:
                self.value(base, item)
        else:
            self.value(base, value)

    def value(self, kind: int, value) -> None:
        if kind in FIXED_SIZES:
            data = (struct.pack("<H", 1 if value else 0) if kind == PT_BOOLEAN  # 2 bytes here (2.2.4.1.3)
                    else value if kind == PT_CLSID
                    else struct.pack({2: "<h", 4: "<I", 8: "<Q"}[FIXED_SIZES[kind]], value))
            self.atoms.append((data, False))
            return
        data = (string8(value, self.code_page) + b"\0" if kind == PT_STRING8
                else value.encode("utf-16-le") + b"\0\0" if kind == PT_UNICODE
                else bytes(value))
        self.atoms.append((struct.pack("<I", len(data)), False))
        self.atoms.append((data, True))

    def props(self, props: Dict[int, object], excluded=()) -> None:
        """A propList: the properties not excluded, nor in the non-transmittable range MS-OXCFXICS 3.2.5.12
        keeps out of downloads."""
        for tag, value in props.items():
            if tag >> 16 not in NON_TRANSMITTABLE and tag not in excluded and tag & 0xFFFF != PT_NULL:
                self.prop(tag, value)

    def message_content(self, message: "Message", excluded=()) -> None:
        """messageContent (2.2.4.2): propList, then messageChildren: each kind of subobject not excluded comes
        after MetaTagFXDelProp naming it (3.2.5.10), even when there are none. A recipient starts with
        PidTagRowid (2.2.4.3.23)."""
        self.props(message.props, excluded)
        if PR_MESSAGE_RECIPIENTS not in excluded:
            self.prop(META_FX_DEL_PROP, PR_MESSAGE_RECIPIENTS)
            for row, recipient in enumerate(message.recipients):
                self.marker(FX_START_RECIP)
                self.prop(PR_ROWID, recipient.get(PR_ROWID, row))
                self.props({t: v for t, v in recipient.items() if t != PR_ROWID})
                self.marker(FX_END_TO_RECIP)
        if PR_MESSAGE_ATTACHMENTS not in excluded:
            self.prop(META_FX_DEL_PROP, PR_MESSAGE_ATTACHMENTS)
            for attachment in message.attachments:  # attachment (2.2.4.2)
                self.marker(FX_NEW_ATTACH)
                self.prop(PR_ATTACH_NUM, attachment.num)
                self.props(attachment.props)
                if attachment.embedded is not None:
                    self.marker(FX_START_EMBED)
                    self.message_content(attachment.embedded)
                    self.marker(FX_END_EMBED)
                self.marker(FX_END_ATTACH)

    def take(self, room: int) -> bytes:
        """The next buffer of at most `room` bytes."""
        out = bytearray()
        while self.atoms:
            data, splittable = self.atoms[0]
            if len(out) + len(data) <= room:
                out += data
                self.atoms.pop(0)
            elif splittable and len(out) < room:
                cut = room - len(out)
                out += data[:cut]
                self.atoms[0] = (data[cut:], True)
            else:
                break
        return bytes(out)


@dataclass
class Stream:
    """A property opened as a Stream object (RopOpenStream): the object, the property, its bytes and the seek
    pointer. Writes reach the object's property at once, so a ROP on the same object sees them (MS-OXCPRPT
    3.2.5.13); a message keeps them when it is saved, as any change to it."""
    obj: object
    tag: int
    data: bytearray
    position: int = 0
    code_page: int = 1252  # the code page of a PtypString8 property's bytes: the session's (MS-OXCPRPT 3.2.5.1)

    def encode(self, value) -> bytearray:
        kind = self.tag & 0xFFFF
        if kind == PT_STRING8:
            return bytearray(string8(value, self.code_page))
        if kind == PT_UNICODE:
            return bytearray(value.encode("utf-16-le"))
        return bytearray(value)

    def store(self, props: Dict[int, object]) -> None:
        kind = self.tag & 0xFFFF
        data = bytes(self.data)
        value = (text8(data, self.code_page) if kind == PT_STRING8 else data.decode("utf-16-le") if kind == PT_UNICODE
                 else data)
        for old in [t for t in props if t & 0xFFFF0000 == self.tag & 0xFFFF0000]:
            del props[old]
        props[self.tag] = value


@dataclass
class FastTransferSource:
    """A FastTransfer download context: what is left of its stream, and how many bytes it had."""
    stream: FastTransferStream
    total: int


class FastTransferUpload:
    """A FastTransfer upload context (MS-OXCFXICS 2.2.3.1.2): the object the stream goes into, its
    SourceOperation, the store whose named-property IDs the stream's names get, and the bytes received that
    don't yet make a whole atom. A messageContent (2.2.4.2) or attachmentContent is applied as it arrives:
    each propValue to the object being filled, MetaTagFXDelProp (2.2.4.1.5.1) clearing the recipients or
    attachments it names, and the markers (2.2.4.1.4) opening and closing recipients, attachments and
    embedded messages."""

    MARKERS = {FX_START_RECIP, FX_END_TO_RECIP, FX_NEW_ATTACH, FX_END_ATTACH, FX_START_EMBED, FX_END_EMBED}

    def __init__(self, target, operation: int, names: Dict[tuple, int], new_id, now, code_page: int = 1252):
        self.stack: list = [target]
        self.code_page = code_page  # the connection's, for PtypString8 values
        self.operation = operation
        self.names, self.new_id, self.now = names, new_id, now
        self.pending = bytearray()

    def put(self, data: bytes) -> None:
        self.pending += data
        while self.pending:
            r = In(bytes(self.pending), code_page=self.code_page)
            try:
                self.element(r)
            except ValueError:  # the atom goes on in the next buffer
                return
            del self.pending[:r.at]

    def message(self) -> Message:
        return next(o for o in reversed(self.stack) if isinstance(o, Message))

    def element(self, r: In) -> None:
        tag = r.u32()
        if tag in self.MARKERS:
            self.marker(tag)
            return
        kind, ident = tag & 0xFFFF, tag >> 16
        if ident >= 0x8000:  # namedPropInfo: the property set, then 0 and a LID or 1 and a name
            guid, name_kind = r.take(16), r.u8()
            name = r.u32() if name_kind == 0 else self.wstring(r)
            ident = named_id(self.names, (guid, name_kind, name))
        value = ([self.value(r, kind & ~MV_FLAG) for _ in range(r.u32())] if kind & MV_FLAG
                 else self.value(r, kind))
        tag = ident << 16 | kind
        if tag == META_FX_DEL_PROP:
            message = self.message()
            if value == PR_MESSAGE_RECIPIENTS:
                message.recipients.clear()
            elif value == PR_MESSAGE_ATTACHMENTS:
                message.attachments.clear()
            return
        if 0x4000 <= ident < 0x4100:  # another meta-property: not an object's property
            return
        target = self.stack[-1]
        props = target if isinstance(target, dict) else target.props
        if isinstance(target, Attachment) and tag == PR_ATTACH_NUM:
            return  # the attachment keeps the number it was given here
        for old in [t for t in props if t >> 16 == ident]:
            del props[old]
        props[tag] = value

    @staticmethod
    def wstring(r: In) -> str:
        """A name's UTF-16 string up to its terminator, which may be in a later buffer."""
        end = r.at
        while r.data[end:end + 2] != b"\0\0":
            if end + 2 > len(r.data):
                raise ValueError("the name goes on in the next buffer")
            end += 2
        return r.take(end - r.at + 2)[:-2].decode("utf-16-le")

    @staticmethod
    def value(r: In, kind: int):
        """A propValue's value (2.2.4.1.3): fixed sizes as they are, PtypBoolean in 2 bytes, the rest a
        varSizeValue: its length, then the bytes."""
        if kind == PT_BOOLEAN:
            return bool(r.u16())
        if kind in FIXED_SIZES:
            return (r.take(16) if kind == PT_CLSID
                    else struct.unpack({2: "<h", 4: "<I", 8: "<Q"}[FIXED_SIZES[kind]], r.take(FIXED_SIZES[kind]))[0])
        data = r.take(r.u32())
        if kind == PT_STRING8:
            return text8(data, r.code_page).rstrip("\0")
        if kind == PT_UNICODE:
            return data.decode("utf-16-le").rstrip("\0")
        return data

    def marker(self, tag: int) -> None:
        if tag == FX_START_RECIP:
            self.stack.append({})
        elif tag == FX_END_TO_RECIP:
            self.message().recipients.append(self.stack.pop())
        elif tag == FX_NEW_ATTACH:
            self.stack.append(new_attachment(self.message(), self.now()))
        elif tag == FX_END_ATTACH:
            attachment = self.stack.pop()
            attachment.message.attachments.append(attachment)
        elif tag == FX_START_EMBED:
            attachment = self.stack[-1]
            parent = attachment.message
            attachment.embedded = Message(self.new_id(), parent.folder, {}, container=attachment)
            self.stack.append(attachment.embedded)
        else:  # FX_END_EMBED
            self.stack.pop()


# ----- Incremental Change Synchronization (MS-OXCFXICS 2.2.3.2, 3.2.5.3) ---------------------------------------

INCR_SYNC_CHG, INCR_SYNC_DEL, INCR_SYNC_END = 0x40120003, 0x40130003, 0x40140003  # markers (2.2.4.1.4)
INCR_SYNC_STATE_BEGIN, INCR_SYNC_STATE_END = 0x403A0003, 0x403B0003
# The ICS state properties (2.2.1.1). MetaTagIdsetGiven's tag says PtypInteger32, but its value is binary
# (3.1.5.2.1).
META_IDSET_GIVEN, META_CNSET_SEEN, META_CNSET_SEEN_FAI, META_CNSET_READ = 0x40170003, 0x67960102, 0x67DA0102, 0x67D20102
# The meta-properties of the differences (2.2.1.3), REPLID-based IDSETs
META_IDSET_DELETED, META_IDSET_NO_LONGER_IN_SCOPE = 0x67E50102, 0x40210102
META_IDSET_READ, META_IDSET_UNREAD = 0x402D0102, 0x402E0102
INCR_SYNC_MESSAGE, INCR_SYNC_READ = 0x40150003, 0x402F0003
PR_CHANGE_NUMBER, PR_MESSAGE_SIZE = 0x67A40014, 0x0E080003
SYNC_IGNORE_NO_LONGER_IN_SCOPE, SYNC_READ_STATE, SYNC_FAI, SYNC_NORMAL = 0x0004, 0x0008, 0x0010, 0x0020
SYNC_ONLY_SPECIFIED_PROPERTIES, SYNC_IGNORE_SPECIFIED_ON_FAI, SYNC_PROGRESS = 0x0080, 0x4000, 0x8000
SYNC_EXTRA_MESSAGE_SIZE, SYNC_EXTRA_CN, SYNC_EXTRA_ORDER_BY_DELIVERY_TIME = 0x2, 0x4, 0x8
PR_MESSAGE_DELIVERY_TIME = 0x0E060040
PR_SOURCE_KEY, PR_PARENT_SOURCE_KEY = 0x65E00102, 0x65E10102  # 2.2.1.2.5, 2.2.1.2.6
PR_CHANGE_KEY, PR_PREDECESSOR_CHANGE_LIST = 0x65E20102, 0x65E30102  # 2.2.1.2.7, 2.2.1.2.8
SYNC_CONTENTS, SYNC_HIERARCHY = 0x01, 0x02  # SynchronizationType (2.2.3.2.1.1.1)
SYNC_NO_DELETIONS, SYNC_NO_FOREIGN_IDENTIFIERS, SYNC_RESERVED = 0x0002, 0x0100, 0x1000  # SynchronizationFlags
SYNC_EXTRA_EID = 0x00000001  # SynchronizationExtraFlags


def globcnt(ident: int) -> int:
    """The GLOBCNT of a Folder ID, Message ID or CN (MS-OXCDATA 2.2.1.1): its last 6 bytes, big-endian."""
    return int.from_bytes(struct.pack("<Q", ident)[2:], "big")


def xid(guid: bytes, counter: int) -> bytes:
    """An XID with a 6-byte LocalId (MS-OXCFXICS 2.2.2.2): a GID (MS-OXCDATA 2.2.1.3)."""
    return guid + counter.to_bytes(6, "big")


def globset(counters) -> bytes:
    """A GLOBSET (MS-OXCFXICS 2.2.2.6): each run of consecutive GLOBCNTs as a Range command, a single one as a
    6-byte Push, which the decoder takes off the stack by itself (3.1.5.4.3.1.1), then End."""
    out = bytearray()
    values = sorted(set(counters))
    i = 0
    while i < len(values):
        j = i
        while j + 1 < len(values) and values[j + 1] == values[j] + 1:
            j += 1
        low, high = values[i], values[j]
        out += (b"\x06" + low.to_bytes(6, "big") if low == high
                else b"\x52" + low.to_bytes(6, "big") + high.to_bytes(6, "big"))
        i = j + 1
    return bytes(out + b"\x00")


def read_globset(data: bytes, at: int):
    """The GLOBCNTs a GLOBSET at `at` holds, and where it ends (MS-OXCFXICS 3.1.5.4.3.2): Push adds high-order
    bytes to the common byte stack (six make a single GLOBCNT and come off again), Pop removes the last Push's,
    Bitmask adds up to eight low-order bytes under five common ones, Range adds a range, End finishes."""
    stack: List[bytes] = []
    out = set()
    while True:
        command = data[at]
        at += 1
        common = b"".join(stack)
        if 0x01 <= command <= 0x06:
            stack.append(data[at:at + command])
            at += command
            if len(common) + command == 6:
                out.add(int.from_bytes(b"".join(stack), "big"))
                stack.pop()
        elif command == 0x50:
            stack.pop()
        elif command == 0x42:
            start, mask = data[at], data[at + 1]
            at += 2
            lows = [start] + [start + 1 + n for n in range(8) if mask >> n & 1]
            out.update(int.from_bytes(common + bytes([low]), "big") for low in lows)
        elif command == 0x52:
            size = 6 - len(common)
            low = int.from_bytes(common + data[at:at + size], "big")
            high = int.from_bytes(common + data[at + size:at + 2 * size], "big")
            at += 2 * size
            out.update(range(low, high + 1))
        elif command == 0x00:
            return out, at
        else:
            raise ValueError(f"GLOBSET command {command:#04x}")


def idset(sets: Dict[bytes, set]) -> bytes:
    """A REPLGUID-based IDSET (MS-OXCFXICS 2.2.2.4.2): each REPLGUID, in ascending byte order, then its GLOBSET."""
    return b"".join(guid + globset(counters) for guid, counters in sorted(sets.items()) if counters)


def replid_idset(sets: Dict[int, set]) -> bytes:
    """A REPLID-based IDSET (MS-OXCFXICS 2.2.2.4.1): each REPLID, lowest first, then its GLOBSET."""
    return b"".join(struct.pack("<H", repl) + globset(counters) for repl, counters in sorted(sets.items()) if counters)


def read_idset(data: bytes) -> Dict[bytes, set]:
    """A REPLGUID-based IDSET as {REPLGUID: GLOBCNTs}. A zero-length one, as a client sends on its first
    synchronization (3.1.5.2), is empty."""
    out: Dict[bytes, set] = {}
    at = 0
    while at < len(data):
        guid = bytes(data[at:at + 16])
        counters, at = read_globset(data, at + 16)
        out.setdefault(guid, set()).update(counters)
    return out


def change_mark(message: "Message") -> str:
    """What a message is, for telling whether it has changed: its properties, its read state and change tracking
    aside, its recipients and its attachments."""
    tracking = {PR_SOURCE_KEY, PR_CHANGE_KEY, PR_PREDECESSOR_CHANGE_LIST, PR_LAST_MODIFICATION_TIME}
    props = {tag: (value & ~0x01 if tag == PR_MESSAGE_FLAGS else value) for tag, value in message.props.items()
             if tag not in tracking}
    return repr((sorted(props.items(), key=lambda item: item[0]), message.recipients,
                 [(a.num, sorted(a.props.items(), key=lambda item: item[0])) for a in message.attachments]))


def merge_pcl(pcl: bytes, change: bytes) -> bytes:
    """A PredecessorChangeList (MS-OXCFXICS 2.2.2.3) merged with `change`: one SizedXid per NamespaceGuid, the
    higher LocalId kept, sorted by NamespaceGuid."""
    xids: Dict[bytes, bytes] = {}
    at = 0
    while at < len(pcl):
        size = pcl[at]
        item = bytes(pcl[at + 1:at + 1 + size])
        xids[item[:16]] = item
        at += 1 + size
    old = xids.get(change[:16])
    if old is None or len(old) != len(change) or old[16:] < change[16:]:
        xids[change[:16]] = change
    return b"".join(bytes([len(x)]) + x for _, x in sorted(xids.items()))


class SyncContext:
    """A synchronization download context (MS-OXCFXICS 2.2.3.2.1.1): the folder, what RopSynchronizationConfigure
    asked for, the ICS state properties the client uploaded (3.2.5.9.2: the data of every
    RopSynchronizationUploadStateStreamContinue for a property, concatenated), and, once the first
    RopFastTransferSourceGetBuffer has made it, the stream and the final ICS state."""

    def __init__(self, folder: Folder, kind: int, send_options: int, flags: int, extra: int, tags: List[int],
                 restriction: Optional[dict] = None, upload: bool = False):
        self.folder, self.kind, self.send_options, self.flags, self.extra = folder, kind, send_options, flags, extra
        self.tags, self.restriction, self.upload = tags, restriction, upload
        self.state: Dict[int, bytearray] = {}
        self.uploading: Optional[int] = None
        self.download: Optional[FastTransferSource] = None
        self.final: Dict[int, bytes] = {}


def state_stream(names, send_options: int, code_page: int, state: Dict[int, bytes]) -> FastTransferStream:
    """A state element (MS-OXCFXICS 2.2.4.3.25): IncrSyncStateBegin, the ICS state properties, IncrSyncStateEnd.
    Each value is binary, MetaTagIdsetGiven's too (3.1.5.2.1)."""
    stream = FastTransferStream(names, send_options, code_page)
    stream.marker(INCR_SYNC_STATE_BEGIN)
    for tag, value in state.items():
        stream.atoms.append((struct.pack("<II", tag, len(value)), False))
        stream.atoms.append((bytes(value), True))
    stream.marker(INCR_SYNC_STATE_END)
    return stream


@dataclass
class Subscription:
    """A RopRegisterNotification: the events (fnev*), the folder and message, or the whole store, and the logon it
    was made on, whose LogonId its notifications carry."""
    types: int
    target: tuple
    logon_id: int = 0


@dataclass
class Table:
    """A table on a folder: its kind ("contents", "hierarchy", "rules"), columns, sort order, restriction and
    cursor. Tables are dynamic and the cursor points to a row (MS-OXCTABL 3.1.1): `anchor` is the ID of the row at
    the cursor (Session.row_id), and `position` its index when it was last placed, which stands when the row is
    gone or the cursor is at the end."""
    kind: str
    folder: Folder
    flags: int = 0
    columns: List[int] = field(default_factory=list)
    sort: List[tuple] = field(default_factory=list)
    restriction: Optional[dict] = None
    position: int = 0
    anchor: object = None
    logon_id: int = 0  # the logon it was opened on: its notifications carry this LogonId (MS-OXCNOTIF 2.2.1.4.1)
    # Custom bookmarks (MS-OXCTABL 2.2.2.1.2), by number: the row each marks (its ID) and where it was. Their bytes
    # are this server's own (2.2.2.12.2): the number, 4 bytes. A sort or restriction frees them all (3.2.5.12).
    bookmarks: Dict[int, tuple] = field(default_factory=dict)
    next_bookmark: int = 1
    # The rows as the client last had them, for table notifications: each row's key (Session.row_key) and its
    # values in the columns set then. None until the server first looks (Session.look).
    shown: Optional[List[tuple]] = None
    # A rules table's rows as they were when it was opened, on a server whose rules tables keep them
    # (ExchangeServer.rules_tables_keep_rows); None: the folder's rules as they are now.
    kept: Optional[List[Dict[int, object]]] = None


@dataclass
class Logon:
    store: MailboxStore
    logon_id: int
    spooler: bool = False  # RopSetSpooler has marked it a spooler logon (MS-OXOMSG 3.3.5.4)


class Session:
    """One EcDoConnect session: its server objects (each handle is an index into `objects`) and its logons."""

    def __init__(self, server, mailbox):
        self.server, self.mailbox = server, mailbox
        self.objects: Dict[int, object] = {}
        self.next_handle = 1
        self.logons: Dict[int, Logon] = {}
        self.log: List[tuple] = []
        self.push = None  # EcRRegisterPushNotification's (address, port, context, advise bits)
        self.pending: List[bytes] = []  # RopNotify replies not yet sent
        self.unsignalled = False  # notifications queued since its last push datagram
        self.room = 0x8000  # the size of the client's reply buffer (EcDoRpc's cbMax)
        # EcDoConnect's ulCpid: the code page of the session's PtypString8 values (MS-OXCRPC 3.1.4.1, MS-OXCDATA
        # 2.11.1.2), the Logon object's and so every object's here (MS-OXCPRPT 3.2.5.1, MS-OXCROPS 3.1.5.4)
        self.code_page = 1252

    def add(self, obj) -> int:
        handle = self.next_handle
        self.next_handle += 1
        self.objects[handle] = obj
        return handle

    def execute(self, buffer: bytes) -> bytes:
        """One EcDoRpc buffer: RopSize, the ROPs, then the handle table. The reply has the same layout."""
        size = struct.unpack_from("<H", buffer)[0]
        handles = list(struct.unpack_from(f"<{(len(buffer) - size) // 4}I", buffer, size))
        r, w = In(buffer[:size], 2, self.code_page), Out(self.code_page)
        while r.at < size:
            rop = r.u8()
            self.server.rops.append((self.mailbox.alias, rop))
            method = getattr(self, f"rop_{rop:02X}", None)
            if method is None:
                raise NotImplementedError(f"ROP {rop:#04x}: {buffer[r.at - 1:size].hex()}")
            start = len(w.data)
            method(r, w, handles)
            self.log.append((rop, bytes(w.data[start:])))
        # Notifications waiting for the session follow the replies, as far as the client's buffer allows.
        while self.pending and len(w.data) + len(self.pending[0]) + 4 * len(handles) + 2 <= self.room:
            w.raw(self.pending.pop(0))
        # What this call did may have queued notifications for the mailbox's other sessions
        for other in self.server.sessions(self.mailbox):
            if other is not self:
                self.server.wake(other)
        return struct.pack("<H", len(w.data) + 2) + bytes(w.data) + struct.pack(f"<{len(handles)}I", *handles)

    def rop_FE(self, r: In, w: Out, handles: list) -> None:
        """RopLogon: LogonId, OutputHandleIndex, LogonFlags, OpenFlags, StoreState, EssdnSize, Essdn."""
        logon_id, out_index, logon_flags = r.u8(), r.u8(), r.u8()
        open_flags, _state = r.u32(), r.u32()
        essdn = r.take(r.u16()).rstrip(b"\0").decode("cp1252")
        w.u8(0xFE), w.u8(out_index)
        if not logon_flags & 1:  # not Private: the public folders, a reply in their layout
            store = self.server.public_store()
            self.logons[logon_id] = Logon(store, logon_id)
            handles[out_index] = self.add(self.logons[logon_id])
            w.u32(ecNone), w.u8(logon_flags)
            for i in range(13):
                folder = store.special[i] if i < len(store.special) else None
                w.u64(folder.fid if folder is not None else 0)
            w.u16(MailboxStore.REPL), w.raw(store.repl_guid), w.raw(bytes(16))
            return
        mailbox = next((m for m in self.server.mailboxes if self.server.dn(m).lower() == essdn.lower()), None)
        if mailbox is None:
            w.u32(ecNotFound)
            return
        store = self.server.store(mailbox)
        self.logons[logon_id] = Logon(store, logon_id)
        handles[out_index] = self.add(self.logons[logon_id])
        w.u32(ecNone), w.u8(logon_flags)
        for folder in store.special:
            w.u64(folder.fid)
        # ResponseFlags (MS-OXCSTOR 2.2.1.1.3): Reserved; OwnerRight and SendAsRight for the mailbox's owner; OOF
        # when its Out of Office state is set
        owner = mailbox is self.mailbox
        oof = store.__dict__.get("props", {}).get(PR_OOF_STATE)
        w.u8(0x01 | (0x06 if owner else 0) | (0x10 if oof else 0))
        w.raw(store.guid), w.u16(MailboxStore.REPL), w.raw(store.repl_guid)
        now = time.time()
        w.raw(logon_time(now)), w.u64(int(now)), w.u32(0)

    # ----- objects and their properties ----------------------------------------------------------------------

    def object(self, handles: list, index: int):
        obj = self.objects.get(handles[index]) if index < len(handles) else None
        if obj is None:
            raise LookupError(index)
        return obj

    def properties(self, obj) -> Dict[int, object]:
        """An object's properties, as MS-OXCPRPT's RopGetPropertiesSpecific reads them."""
        if isinstance(obj, Logon):
            from .exchange import DT_MAILUSER, permanent_entry_id

            store = obj.store
            written = dict(store.__dict__.get("props", {}))  # what RopSetProperties wrote, e.g. PR_OOF_STATE
            if isinstance(store, PublicStore):
                return {**written, PR_DISPLAY_NAME: "Public Folders", PR_MDB_PROVIDER: MDB_PROVIDER_PUBLIC, PR_RECORD_KEY: store.guid,
                    PR_USER_ENTRYID: permanent_entry_id(DT_MAILUSER, self.server.dn(self.mailbox)),
                    PR_USER_NAME: self.mailbox.display_name}
            name = next(m.display_name for m in self.server.mailboxes if self.server.dn(m) == store.owner)
            user = self.server.dn(self.mailbox)
            return {**written, PR_DISPLAY_NAME: f"Mailbox - {name}", PR_MDB_PROVIDER: MDB_PROVIDER_PRIVATE, PR_RECORD_KEY: store.guid,
                    PR_USER_ENTRYID: permanent_entry_id(DT_MAILUSER, user), PR_USER_NAME: self.mailbox.display_name,
                    PR_MAILBOX_OWNER_ENTRYID: permanent_entry_id(DT_MAILUSER, store.owner),
                    PR_MAILBOX_OWNER_NAME: name}
        if isinstance(obj, Folder):
            props = dict(obj.props)
            props.update({PR_FID: obj.fid, PR_INST_ID: obj.fid, PR_INSTANCE_NUM: 0,
                          PR_FOLDER_TYPE: obj.folder_type, PR_ACCESS: FOLDER_ACCESS,
                          PR_ACCESS_LEVEL: 1,
                          PR_CONTENT_COUNT: len(obj.messages), PR_CONTENT_UNREAD: 0,
                          PR_SUBFOLDERS: bool(obj.children)})
            if obj.parent is not None:
                props[PR_PARENT_FID] = obj.parent.fid
                # PidTagParentEntryId: the Folder EntryID of the folder that holds it (MS-OXCFOLD 2.2.2.2.1.7)
                store = self.store_of(obj)
                if store is not None:
                    props[PR_PARENT_ENTRYID] = store.folder_entry_id(obj.parent)
            if obj.permissions is not None:  # the user's entry, else the default user's (MS-OXCPERM 3.2.4.1)
                props[PR_RIGHTS] = obj.permissions.get(self.mailbox.alias, obj.permissions.get("", 0))
                store = self.store_of(obj)
                if getattr(store, "owner", None) != self.server.dn(self.mailbox):
                    props[PR_ACCESS] = folder_access(props[PR_RIGHTS])
            return props
        if isinstance(obj, Message):
            props = dict(obj.props)
            props.update({PR_MID: obj.mid, PR_FID: obj.folder.fid, PR_INST_ID: obj.mid, PR_INSTANCE_NUM: 0,
                          PR_ACCESS: MESSAGE_ACCESS, PR_ACCESS_LEVEL: 1})
            store = self.store_of(obj)
            if store is not None:  # PidTagParentEntryId: the Folder EntryID of its folder (MS-OXCFOLD 2.2.2.2.1.7)
                props[PR_PARENT_ENTRYID] = store.folder_entry_id(obj.folder)
            # PidTagMessageStatus: "a bitwise OR of zero or more" flags (MS-OXCMSG 2.2.1.8), kept for every message
            # (MS-PST 2.4.4.5.1 copies it into each contents table row): 0 until a client sets one
            props.setdefault(PR_MSG_STATUS, 0)
            return kept_props(obj, props)
        if isinstance(obj, Attachment):
            return {**obj.props, PR_ATTACH_NUM: obj.num}
        return {}

    def rop_07(self, r: In, w: Out, handles: list) -> None:
        """RopGetPropertiesSpecific: LogonId, InputHandleIndex, PropertySizeLimit, WantUnicode, the tags."""
        r.u8()
        index = r.u8()
        size_limit = r.u16()
        unicode = bool(r.u16())
        tags = r.tags(r.u16())
        w.u8(0x07), w.u8(index)
        try:
            obj = self.object(handles, index)
        except LookupError:
            w.u32(ecNullObject)
            return
        w.u32(ecNone)
        # the room left in the client's buffer (EcDoRpc's cbMax) once the handle table and RopSize are counted
        write_row(w, self.properties(obj), tags, unicode, room=self.room - len(w.data) - 4 * len(handles) - 2,
                  size_limit=size_limit)

    def logon(self, handles: list, index: int) -> Optional[Logon]:
        obj = self.objects.get(handles[index]) if index < len(handles) else None
        return obj if isinstance(obj, Logon) else None

    def rop_7F(self, r: In, w: Out, handles: list) -> None:
        """RopGetLocalReplicaIds: LogonId, InputHandleIndex, IdCount. The store reserves IdCount global counters
        for the client to make IDs from."""
        r.u8()
        index, count = r.u8(), r.u32()
        w.u8(0x7F), w.u8(index)
        logon = self.logon(handles, index)
        if logon is None:
            w.u32(ecNullObject)
            return
        store = logon.store
        first = store.counter + 1
        store.counter += count
        w.u32(ecNone), w.raw(store.repl_guid), w.raw(first.to_bytes(6, "big"))

    def rop_02(self, r: In, w: Out, handles: list) -> None:
        """RopOpenFolder: LogonId, InputHandleIndex, OutputHandleIndex, FolderId. (This client's request has no
        OpenModeFlags.) The reply: HasRules and IsGhosted."""
        logon_id, index, out_index, folder_id = r.u8(), r.u8(), r.u8(), r.u64()
        w.u8(0x02), w.u8(out_index)
        logon = self.logons.get(logon_id)
        folder = logon.store.folders.get(folder_id) if logon else None
        if folder is None:
            w.u32(ecNotFound)
            return
        handles[out_index] = self.add(folder)
        w.u32(ecNone), w.u8(1 if folder.props.get(PR_HAS_RULES) else 0), w.u8(0)

    def rop_01(self, r: In, w: Out, handles: list) -> None:
        """RopRelease: LogonId, InputHandleIndex. No reply."""
        r.u8()
        index = r.u8()
        if index < len(handles):
            self.objects.pop(handles[index], None)

    def rop_29(self, r: In, w: Out, handles: list) -> None:
        """RopRegisterNotification: LogonId, InputHandleIndex, OutputHandleIndex, NotificationTypes,
        WantWholeStore, and FolderId and MessageId when not the whole store. (This client's request has no
        Reserved byte.)"""
        logon_id = r.u8()
        index, out_index, types, whole = r.u8(), r.u8(), r.u8(), r.u8()
        target = (None, None) if whole else (r.u64(), r.u64())
        w.u8(0x29), w.u8(out_index)
        handles[out_index] = self.add(Subscription(types, target, logon_id))
        w.u32(ecNone)

    def property_name(self, r: In) -> tuple:
        """A PropertyName (MS-OXCDATA 2.6.1): Kind, GUID, then a LID (kind 0) or a name (kind 1)."""
        kind, guid = r.u8(), r.take(16)
        if kind == 0:
            return guid, 0, r.u32()
        if kind == 1:
            size = r.u8()
            return guid, 1, r.take(size).decode("utf-16-le").rstrip("\0")
        return guid, kind, None

    def rop_56(self, r: In, w: Out, handles: list) -> None:
        """RopGetPropertyIdsFromNames: LogonId, InputHandleIndex, Flags (0x02 create), the names. As MS-OXCPRPT
        3.2.5.10 gives it: a PS_MAPI name's ID is its LID; a PS_INTERNET_HEADERS string name is matched in lower
        case; an unknown name gets 0x0000 unless Flags is 0x02, when it is registered with a new ID above 0x8000;
        no names on a logon lists every registered ID."""
        logon_id, index, flags = r.u8(), r.u8(), r.u8()
        count = r.u16()
        names = [self.property_name(r) for _ in range(count)]
        w.u8(0x56), w.u8(index)
        logon = self.logons.get(logon_id)
        if logon is None:
            w.u32(ecNullObject)
            return
        table = logon.store.names
        if count == 0:
            ids = sorted(table.values())
        else:
            ids = []
            for guid, kind, name in names:
                if guid == PS_MAPI:
                    ids.append(name if kind == 0 else 0)
                    continue
                if guid == PS_INTERNET_HEADERS and kind == 1:
                    name = name.lower()
                key = (guid, kind, name)
                ids.append(named_id(table, key) if key not in table and flags & 0x02 and kind in (0, 1)
                           else table.get(key, 0))
        w.u32(0x00040380 if 0 in ids else ecNone), w.u16(len(ids))
        for ident in ids:
            w.u16(ident)

    def rop_55(self, r: In, w: Out, handles: list) -> None:
        """RopGetNamesFromPropertyIds: LogonId, InputHandleIndex, the IDs."""
        logon_id, index = r.u8(), r.u8()
        ids = [r.u16() for _ in range(r.u16())]
        w.u8(0x55), w.u8(index)
        logon = self.logons.get(logon_id)
        if logon is None:
            w.u32(ecNullObject)
            return
        by_id = {v: k for k, v in logon.store.names.items()}
        w.u32(ecNone), w.u16(len(ids))
        for ident in ids:
            guid, kind, name = by_id.get(ident, (bytes(16), 0xFF, None))
            w.u8(kind), w.raw(guid)
            if kind == 0:
                w.u32(name)
            elif kind == 1:
                raw = (name + "\0").encode("utf-16-le")
                w.u8(len(raw)), w.raw(raw)

    # ----- tables -------------------------------------------------------------------------------------------

    def search_hits(self, folder: Folder) -> List["Message"]:
        """The messages a search folder's criteria find now, in its scope (MS-OXCFOLD 3.2.5.4)."""
        restriction, folder_ids, flags = folder.search
        store = self.store_of(folder)
        scope, todo = [], [store.folders[f] for f in folder_ids if f in store.folders]
        while todo:
            found = todo.pop(0)
            scope.append(found)
            if flags & 0x04:  # RECURSIVE_SEARCH
                todo.extend(found.children)
        hits = [m for f in scope for m in f.messages if not m.props.get(PR_ASSOCIATED)]
        if restriction is not None:
            hits = [m for m in hits if matches(restriction.decoded, self.properties(m))]
        return hits

    def table_rows(self, table: Table) -> List[Dict[int, object]]:
        """The table's rows, restricted and sorted."""
        if table.kind == "contents" and table.folder.search is not None and not table.flags & 0x02:
            hits = self.search_hits(table.folder)
            if table.folder.static_hits is not None:
                hits = [m for m in hits if m.mid in table.folder.static_hits]
            rows = [self.properties(m) for m in hits]
        elif table.kind == "contents":
            rows = [self.properties(m) for m in table.folder.messages
                    if bool(m.props.get(PR_ASSOCIATED)) == bool(table.flags & 0x02)]
        elif table.kind == "hierarchy":
            rows, todo = [], [(f, 1) for f in table.folder.children]
            while todo:
                folder, depth = todo.pop(0)
                props = self.properties(folder)
                props[PR_DEPTH] = depth
                rows.append(props)
                if table.flags & 0x04:  # TRAVERSE_SUBFOLDERS
                    todo[0:0] = [(f, depth + 1) for f in folder.children]
        elif table.kind == "permissions":
            rows = self.permission_rows(table.folder)
        elif table.kind == "attachments":
            # EMSMDB32 asks every table for PidTagMid in place of PR_INSTANCE_KEY and PR_ENTRYID
            # (0x6C0BB3DD-0x6C0BB4EC), and fails QueryRows without it. No document gives an attachment
            # row one; it gets its PidTagAttachNumber, the value that "MUST be unique among the Attachment objects
            # in a message" (MS-OXCMSG 2.2.2.6), as a PR_INSTANCE_KEY is unique among a table's rows.
            rows = [{**self.properties(a), PR_MID: a.num} for a in table.folder.attachments]
        else:
            # A rule saved without PR_RULE_NAME has the server's default (ExchangeServer.missing_rule_name).
            default = self.server.missing_rule_name
            rows = [dict(rule) if default is None else {PR_RULE_NAME: default, **rule}
                    for rule in (table.folder.rules if table.kept is None else table.kept)]
        if table.kind == "contents":  # no categories here: every row is data, at depth 0 (MS-OXCTABL 2.2.1.3-4)
            for row in rows:
                row.setdefault(PR_ROW_TYPE, TBL_LEAF_ROW)
                row.setdefault(PR_DEPTH, 0)
        rows = expand_instances(rows, table.columns + [tag for tag, _ in table.sort])
        if table.restriction is not None:
            rows = [row for row in rows if matches(table.restriction, row)]
        for tag, order in reversed(table.sort):
            base = tag & 0xFFFF0000
            rows.sort(key=lambda row: _sort_key(row[tag] if tag in row else next(
                (v for t, v in row.items() if t & 0xFFFF0000 == base and not t & MV_INSTANCE), None)),
                      reverse=bool(order & 1))
        return rows

    @staticmethod
    def row_id(table: Table, row: Dict[int, object]) -> object:
        """What a table's row is the row of: its rule's PR_RULE_ID, its message's PR_MID or its folder's PR_FID,
        and which multivalue instance of it (PidTagInstanceNum, 0 when rows aren't expanded)."""
        key = row.get({"rules": PR_RULE_ID, "contents": PR_MID, "hierarchy": PR_FID,
                       "permissions": PR_MEMBER_ID, "attachments": PR_ATTACH_NUM}.get(table.kind, PR_MID))
        return key, row.get(PR_INSTANCE_NUM, 0)

    def cursor(self, table: Table, rows: list) -> int:
        """The cursor's index in `rows`: the index of its row when it is still there, else where it was."""
        if table.anchor is not None:
            table.position = next((i for i, row in enumerate(rows) if self.row_id(table, row) == table.anchor),
                                  table.position)
        return min(table.position, len(rows))

    def place(self, table: Table, rows: list, index: int) -> None:
        """Put the cursor at `index` of `rows`, on that row (none at the end)."""
        table.position = index
        table.anchor = self.row_id(table, rows[index]) if 0 <= index < len(rows) else None

    def table(self, handles: list, index: int) -> Optional[Table]:
        obj = self.objects.get(handles[index]) if index < len(handles) else None
        return obj if isinstance(obj, Table) else None

    def open_table(self, rop: int, kind: str, r: In, w: Out, handles: list) -> None:
        logon_id = r.u8()
        index, out_index, flags = r.u8(), r.u8(), r.u8()
        w.u8(rop), w.u8(out_index)
        folder = self.objects.get(handles[index]) if index < len(handles) else None
        if not isinstance(folder, Folder):
            w.u32(ecNullObject)
            return
        table = Table(kind, folder, flags, logon_id=logon_id)
        if kind == "rules" and self.server.rules_tables_keep_rows:
            table.kept = [dict(rule) for rule in folder.rules]
        handles[out_index] = self.add(table)
        self.look(table)
        w.u32(ecNone)
        if kind not in ("rules", "permissions"):
            w.u32(len(self.table_rows(table)))

    def rop_04(self, r: In, w: Out, handles: list) -> None:
        """RopGetHierarchyTable: LogonId, InputHandleIndex, OutputHandleIndex, TableFlags. Reply: RowCount."""
        self.open_table(0x04, "hierarchy", r, w, handles)

    def rop_05(self, r: In, w: Out, handles: list) -> None:
        """RopGetContentsTable: LogonId, InputHandleIndex, OutputHandleIndex, TableFlags (0x02 associated).
        Reply: RowCount."""
        self.open_table(0x05, "contents", r, w, handles)

    def table_rop(self, rop: int, index: int, w: Out, handles: list) -> Optional[Table]:
        w.u8(rop), w.u8(index)
        table = self.table(handles, index)
        if table is None:
            w.u32(ecNullObject)
        return table

    def rop_12(self, r: In, w: Out, handles: list) -> None:
        """RopSetColumns: LogonId, InputHandleIndex, SetColumnsFlags, the tags. Reply: TableStatus."""
        r.u8()
        index, _flags = r.u8(), r.u8()
        tags = r.tags(r.u16())
        table = self.table_rop(0x12, index, w, handles)
        if table:
            table.columns = tags
            self.look(table)
            w.u32(ecNone), w.u8(0)

    def rop_13(self, r: In, w: Out, handles: list) -> None:
        """RopSortTable: LogonId, InputHandleIndex, SortTableFlags, SortOrderCount, CategorizedCount,
        ExpandedCount, the sort orders (tag, order). Reply: TableStatus."""
        r.u8()
        index, _flags = r.u8(), r.u8()
        count, _categorized, _expanded = r.u16(), r.u16(), r.u16()
        orders = [(r.u32(), r.u8()) for _ in range(count)]
        table = self.table_rop(0x13, index, w, handles)
        if table:
            table.sort, table.position, table.anchor = orders, 0, None
            table.bookmarks.clear()
            self.look(table)
            w.u32(ecNone), w.u8(0)

    def rop_14(self, r: In, w: Out, handles: list) -> None:
        """RopRestrict: LogonId, InputHandleIndex, RestrictFlags, RestrictionDataSize, the restriction. Reply:
        TableStatus."""
        r.u8()
        index, _flags = r.u8(), r.u8()
        size = r.u16()
        restriction = read_restriction(r.part(r.take(size))) if size else None
        table = self.table_rop(0x14, index, w, handles)
        if table:
            table.restriction, table.position, table.anchor = restriction, 0, None
            table.bookmarks.clear()
            self.look(table)
            w.u32(ecNone), w.u8(0)

    def rop_15(self, r: In, w: Out, handles: list) -> None:
        """RopQueryRows: LogonId, InputHandleIndex, QueryRowsFlags (0x01 don't advance), ForwardRead, RowCount.
        Reply: Origin, RowCount and the rows. MS-OXCTABL 3.2.5.5: as many whole rows as fit in the ROP response
        buffer, up to RowCount; when not even one fits, ecBufferTooSmall."""
        r.u8()
        index, flags, forward, count = r.u8(), r.u8(), r.u8(), r.u16()
        table = self.table_rop(0x15, index, w, handles)
        if not table:
            return
        rows = self.table_rows(table)
        at = self.cursor(table, rows)
        chosen = rows[at:at + count] if forward else rows[max(0, at - count):at][::-1]
        # the room left in the client's buffer (EcDoRpc's cbMax) once this reply's ReturnValue, Origin and RowCount,
        # the handle table and RopSize are counted
        room, fitted = self.room - len(w.data) - 7 - 4 * len(handles) - 2, []
        for row in chosen:
            one = Out(w.code_page)
            write_row(one, row, table.columns, True, cut=510)  # MS-OXCTABL: a row's values are cut to 510 bytes
            if len(one.data) > room:
                break
            room -= len(one.data)
            fitted.append(bytes(one.data))
        if chosen and not fitted:
            w.u32(ecBufferTooSmall)
            return
        if not flags & 0x01:
            self.place(table, rows, at + len(fitted) if forward else at - len(fitted))
        position = table.position
        w.u32(ecNone)
        w.u8(0x02 if position >= len(rows) else (0x00 if position == 0 else 0x01))  # BOOKMARK_END/BEGINNING/CURRENT
        w.u16(len(fitted))
        for data in fitted:
            w.raw(data)

    def rop_18(self, r: In, w: Out, handles: list) -> None:
        """RopSeekRow: LogonId, InputHandleIndex, Origin, RowCount, WantRowMovedCount. Reply: HasSoughtLess,
        RowsSought."""
        r.u8()
        index, origin = r.u8(), r.u8()
        count = struct.unpack("<i", r.take(4))[0]
        r.u8()
        table = self.table_rop(0x18, index, w, handles)
        if not table:
            return
        rows = self.table_rows(table)
        total = len(rows)
        start = {0: 0, 1: self.cursor(table, rows), 2: total}.get(origin, 0)
        target = max(0, min(total, start + count))
        self.place(table, rows, target)
        w.u32(ecNone), w.u8(1 if target - start != count else 0), w.raw(struct.pack("<i", target - start))

    def rop_1B(self, r: In, w: Out, handles: list) -> None:
        """RopCreateBookmark (MS-OXCTABL 3.2.5.12): LogonId, InputHandleIndex. Marks the row at the cursor. Reply:
        BookmarkSize and the bookmark."""
        r.u8()
        index = r.u8()
        table = self.table_rop(0x1B, index, w, handles)
        if table:
            rows = self.table_rows(table)
            at = self.cursor(table, rows)
            number = table.next_bookmark
            table.next_bookmark += 1
            table.bookmarks[number] = (self.row_id(table, rows[at]) if at < len(rows) else None, at)
            w.u32(ecNone), w.u16(4), w.u32(number)

    def bookmark(self, r: In) -> Optional[int]:
        """A custom bookmark's number, from BookmarkSize and the bookmark; None for bytes this server never gave."""
        data = r.take(r.u16())
        return struct.unpack("<I", data)[0] if len(data) == 4 else None

    def rop_19(self, r: In, w: Out, handles: list) -> None:
        """RopSeekRowBookmark (MS-OXCTABL 3.2.5.10): LogonId, InputHandleIndex, the bookmark, RowCount,
        WantRowMovedCount. Moves as RopSeekRow does, from the bookmarked row. A freed bookmark, or one a sort or
        restriction freed, is ecInvalidBookmark; when the row is gone, RowNoLongerVisible is TRUE and the seek
        starts at the next row. Reply: RowNoLongerVisible, HasSoughtLess, RowsSought."""
        r.u8()
        index = r.u8()
        number = self.bookmark(r)
        count = struct.unpack("<i", r.take(4))[0]
        r.u8()
        table = self.table_rop(0x19, index, w, handles)
        if not table:
            return
        if number not in table.bookmarks:
            w.u32(ecInvalidBookmark)
            return
        anchor, was = table.bookmarks[number]
        rows = self.table_rows(table)
        ids = [self.row_id(table, row) for row in rows]
        gone = anchor is not None and anchor not in ids
        start = len(rows) if anchor is None else (min(was, len(rows)) if gone else ids.index(anchor))
        target = max(0, min(len(rows), start + count))
        self.place(table, rows, target)
        w.u32(ecNone), w.u8(int(gone)), w.u8(1 if target - start != count else 0)
        w.raw(struct.pack("<i", target - start))

    def rop_89(self, r: In, w: Out, handles: list) -> None:
        """RopFreeBookmark (MS-OXCTABL 3.2.5.15): LogonId, InputHandleIndex, the bookmark. A bookmark already freed
        is ecInvalidBookmark."""
        r.u8()
        index = r.u8()
        number = self.bookmark(r)
        table = self.table_rop(0x89, index, w, handles)
        if table:
            w.u32(ecNone if table.bookmarks.pop(number, None) is not None else ecInvalidBookmark)

    def rop_17(self, r: In, w: Out, handles: list) -> None:
        """RopQueryPosition: LogonId, InputHandleIndex. Reply: Numerator, Denominator."""
        r.u8()
        index = r.u8()
        table = self.table_rop(0x17, index, w, handles)
        if table:
            rows = self.table_rows(table)
            w.u32(ecNone), w.u32(self.cursor(table, rows)), w.u32(len(rows))


    def rop_26(self, r: In, w: Out, handles: list) -> None:
        """RopSetReceiveFolder (MS-OXCSTOR 3.2.5.3): LogonId, InputHandleIndex, FolderId, MessageClass. The class's
        receive folder becomes FolderId; FolderId 0 removes the class's row. Refused on a public folders logon
        (0x80040102), for a class that breaks 2.2.1.3.1's rules (0x80070057), for "IPM" and "Report.IPM"
        (0x80070005), and for the empty class with FolderId 0 (0x80004005). Classes are kept in lower case."""
        logon_id, index, folder_id = r.u8(), r.u8(), r.u64()
        message_class = r.cstring()
        w.u8(0x26), w.u8(index)
        logon = self.logons.get(logon_id)
        if logon is None:
            w.u32(ecNullObject)
            return
        if isinstance(logon.store, PublicStore):
            w.u32(0x80040102)
            return
        valid = (len(message_class) < 255 and all(32 <= ord(c) <= 126 for c in message_class)
                 and not message_class.startswith(".") and not message_class.endswith(".") and ".." not in message_class)
        if not valid:
            w.u32(0x80070057)
            return
        key = message_class.lower()
        if key in ("ipm", "report.ipm"):
            w.u32(0x80070005)
            return
        if key == "" and folder_id == 0:
            w.u32(0x80004005)
            return
        if folder_id:
            logon.store.receive[key] = folder_id
        else:
            logon.store.receive.pop(key, None)
        w.u32(ecNone)

    def rop_27(self, r: In, w: Out, handles: list) -> None:
        """RopGetReceiveFolder: LogonId, InputHandleIndex, MessageClass. Reply: FolderId and
        ExplicitMessageClass, the longest class set that the message class starts with."""
        logon_id, index = r.u8(), r.u8()
        wanted = r.cstring()
        w.u8(0x27), w.u8(index)
        logon = self.logons.get(logon_id)
        if logon is None:
            w.u32(ecNullObject)
            return
        receive = logon.store.receive
        explicit = max((c for c in receive if c == "" or wanted.lower() == c or wanted.lower().startswith(c + ".")),
                       key=len)
        w.u32(ecNone), w.u64(receive[explicit]), w.raw(string8(explicit, self.code_page) + b"\0")

    def permission_rows(self, folder: Folder) -> List[Dict[int, object]]:
        """The folder's permissions list (MS-OXCPERM 2.2.4): the two reserved entries, the default user (member
        ID 0, name "") and Anonymous (member ID -1), then a row for each mailbox the list names, with its
        directory entry ID and display name. Member IDs of named users are the server's own: their order in the
        list, from 1. The reserved entries' rights are the list's "" and None entries, else 0."""
        listed = folder.permissions or {}
        rows = [{PR_MEMBER_ID: 0, PR_MEMBER_NAME: "", PR_MEMBER_RIGHTS: listed.get("", 0), PR_ENTRYID: b""},
                {PR_MEMBER_ID: 0xFFFFFFFFFFFFFFFF, PR_MEMBER_NAME: "Anonymous",
                 PR_MEMBER_RIGHTS: listed.get(None, 0), PR_ENTRYID: b""}]
        entries = {e.props.get(PR_ACCOUNT): e for e in self.server.directory.entries}
        for number, (alias, rights) in enumerate(((a, r) for a, r in listed.items() if a), 1):
            entry = entries[alias]
            rows.append({PR_MEMBER_ID: number, PR_MEMBER_NAME: entry.props[PR_DISPLAY_NAME],
                         PR_MEMBER_RIGHTS: rights, PR_ENTRYID: entry.props[PR_ENTRYID]})
        return rows

    def rop_21(self, r: In, w: Out, handles: list) -> None:
        """RopGetAttachmentTable (MS-OXCROPS 2.2.6.17): LogonId, InputHandleIndex, OutputHandleIndex, TableFlags.
        The reply has no row count. The table is on the message (its `folder` here), one row per attachment."""
        logon_id, index, out_index, flags = r.u8(), r.u8(), r.u8(), r.u8()
        w.u8(0x21), w.u8(out_index)
        message = self.objects.get(handles[index]) if index < len(handles) else None
        if not isinstance(message, Message):
            w.u32(ecNullObject)
            return
        handles[out_index] = self.add(Table("attachments", message, flags, logon_id=logon_id))
        w.u32(ecNone)

    def rop_22(self, r: In, w: Out, handles: list) -> None:
        """RopOpenAttachment (MS-OXCROPS 2.2.6.12): LogonId, InputHandleIndex, OutputHandleIndex,
        OpenAttachmentFlags, AttachmentID (its PidTagAttachNumber). MS-OXCMSG 3.2.5.12."""
        r.u8()
        index, out_index, _flags, num = r.u8(), r.u8(), r.u8(), r.u32()
        w.u8(0x22), w.u8(out_index)
        message = self.objects.get(handles[index]) if index < len(handles) else None
        if not isinstance(message, Message):
            w.u32(ecNullObject)
            return
        attachment = next((a for a in message.attachments if a.num == num), None)
        if attachment is None:
            w.u32(ecNotFound)
            return
        handles[out_index] = self.add(attachment)
        w.u32(ecNone)

    def rop_23(self, r: In, w: Out, handles: list) -> None:
        """RopCreateAttachment (MS-OXCROPS 2.2.6.13): LogonId, InputHandleIndex, OutputHandleIndex. Reply:
        AttachmentID. MS-OXCMSG 3.2.5.13: the properties the server sets (`new_attachment`); the attachment is
        the message's once RopSaveChangesAttachment saves it."""
        from . import winapi

        r.u8()
        index, out_index = r.u8(), r.u8()
        w.u8(0x23), w.u8(out_index)
        message = self.objects.get(handles[index]) if index < len(handles) else None
        if not isinstance(message, Message):
            w.u32(ecNullObject)
            return
        attachment = new_attachment(message, winapi.now_filetime(self.server.emu))
        handles[out_index] = self.add(attachment)
        w.u32(ecNone), w.u32(attachment.num)

    def rop_24(self, r: In, w: Out, handles: list) -> None:
        """RopDeleteAttachment (MS-OXCROPS 2.2.6.14): LogonId, InputHandleIndex, AttachmentID. MS-OXCMSG
        3.2.5.15."""
        r.u8()
        index, num = r.u8(), r.u32()
        w.u8(0x24), w.u8(index)
        message = self.objects.get(handles[index]) if index < len(handles) else None
        if not isinstance(message, Message):
            w.u32(ecNullObject)
            return
        attachment = next((a for a in message.attachments if a.num == num), None)
        if attachment is None:
            w.u32(ecNotFound)
            return
        message.attachments.remove(attachment)
        w.u32(ecNone)

    def rop_25(self, r: In, w: Out, handles: list) -> None:
        """RopSaveChangesAttachment (MS-OXCROPS 2.2.6.15): LogonId, ResponseHandleIndex, InputHandleIndex,
        SaveFlags. The attachment is the message's from now on (MS-OXCMSG 3.2.5.14)."""
        r.u8()
        response_index, index, _flags = r.u8(), r.u8(), r.u8()
        w.u8(0x25), w.u8(response_index)
        attachment = self.objects.get(handles[index]) if index < len(handles) else None
        if not isinstance(attachment, Attachment):
            w.u32(ecNotSupported)
            return
        if attachment not in attachment.message.attachments:
            attachment.message.attachments.append(attachment)
        w.u32(ecNone)

    def rop_46(self, r: In, w: Out, handles: list) -> None:
        """RopOpenEmbeddedMessage (MS-OXCROPS 2.2.6.16): LogonId, InputHandleIndex, OutputHandleIndex, CodePageId,
        OpenModeFlags. Reply: as RopOpenMessage's, with Reserved and the MessageId first. With Create (0x02) and
        no message in the attachment, a new one, which is the attachment's once RopSaveChangesMessage saves it
        (MS-OXCMSG 2.2.3.16.1, 3.2.5.16)."""
        r.u8()
        index, out_index, _code_page, mode = r.u8(), r.u8(), r.u16(), r.u8()
        w.u8(0x46), w.u8(out_index)
        attachment = self.objects.get(handles[index]) if index < len(handles) else None
        if not isinstance(attachment, Attachment):
            w.u32(ecNullObject)
            return
        message = attachment.embedded
        if message is None:
            if not mode & 0x02:
                w.u32(ecNotFound)
                return
            parent = attachment.message
            message = Message(self.store_of(parent).next_id(), parent.folder,
                              {PR_MESSAGE_FLAGS: 0x08}, saved=False, container=attachment)
        handles[out_index] = self.add(message)
        self.message_reply(w, message, embedded=True)

    def rop_3E(self, r: In, w: Out, handles: list) -> None:
        """RopGetPermissionsTable: LogonId, InputHandleIndex, OutputHandleIndex, TableFlags (0x02
        IncludeFreeBusy). The folder's permissions list (MS-OXCPERM 3.2.5.1); the reply has no row count."""
        self.open_table(0x3E, "permissions", r, w, handles)

    def rop_40(self, r: In, w: Out, handles: list) -> None:
        """RopModifyPermissions (MS-OXCPERM 2.2.2, 3.2.5.2): LogonId, InputHandleIndex, ModifyFlags (0x01
        ReplaceRows, 0x02 IncludeFreeBusy), ModifyCount and each PermissionData: its flags (0x01 AddRow, 0x02
        ModifyRow, 0x04 RemoveRow) and property values. Only a user with FolderOwner may change the list; the
        mailbox's owner always may. AddRow names the user by PidTagEntryId; the reserved entries have an empty one
        (2.2.4), so such a row names no user and is passed over. ModifyRow and RemoveRow name an entry by
        PidTagMemberId; one not in the list is ignored. ReplaceRows keeps only the default user's entry first."""
        logon_id = r.u8()
        index, flags = r.u8(), r.u8()
        changes = []
        for _ in range(r.u16()):
            row_flags = r.u8()
            changes.append((row_flags, dict(r.tagged() for _ in range(r.u16()))))
        w.u8(0x40), w.u8(index)
        folder = self.objects.get(handles[index]) if index < len(handles) else None
        if not isinstance(folder, Folder):
            w.u32(ecNullObject)
            return
        logon = self.logons.get(logon_id)
        owner = logon is not None and getattr(logon.store, "owner", None) == self.server.dn(self.mailbox)
        listed = dict(folder.permissions or {})
        if not owner and not listed.get(self.mailbox.alias, listed.get("", 0)) & RIGHTS_FOLDER_OWNER:
            w.u32(ecAccessDenied)
            return
        by_member = {row[PR_MEMBER_ID]: alias for row, alias in zip(
            self.permission_rows(folder), ["", None] + [a for a in listed if a])}
        if flags & 0x01:
            listed = {"": listed.get("", 0)}
        by_entry_id = {bytes(e.props[PR_ENTRYID]): e.props.get(PR_ACCOUNT) for e in self.server.directory.entries}
        for row_flags, values in changes:
            rights = values.get(PR_MEMBER_RIGHTS, 0)
            if row_flags & 0x01:
                alias = by_entry_id.get(bytes(values.get(PR_ENTRYID, b"")))
                if alias:
                    listed[alias] = rights
            elif values.get(PR_MEMBER_ID) in by_member:
                alias = by_member[values[PR_MEMBER_ID]]
                if row_flags & 0x04:
                    listed.pop(alias, None)
                elif row_flags & 0x02:
                    listed[alias] = rights
        folder.permissions = listed
        w.u32(ecNone)

    def rop_3F(self, r: In, w: Out, handles: list) -> None:
        """RopGetRulesTable: LogonId, InputHandleIndex, OutputHandleIndex, TableFlags. The folder's server rules
        (MS-OXORULE), one row each."""
        self.open_table(0x3F, "rules", r, w, handles)

    def rop_41(self, r: In, w: Out, handles: list) -> None:
        """RopModifyRules: LogonId, InputHandleIndex, ModifyRulesFlags (0x01 replace every rule), RulesCount and
        each RuleData: RuleDataFlags (0x01 add, 0x02 modify, 0x04 remove) and its property values. The store gives
        each added rule a PR_RULE_ID."""
        r.u8()
        index, flags = r.u8(), r.u8()
        changes = []
        for _ in range(r.u16()):
            row_flags = r.u8()
            changes.append((row_flags, dict(r.tagged() for _ in range(r.u16()))))
        w.u8(0x41), w.u8(index)
        folder = self.objects.get(handles[index]) if index < len(handles) else None
        if not isinstance(folder, Folder):
            w.u32(ecNullObject)
            return
        store = next(l.store for l in self.logons.values() if folder.fid in l.store.folders)
        before = [dict(rule) for rule in folder.rules]
        if flags & 0x01:
            folder.rules.clear()
        for row_flags, props in changes:
            ident = props.get(PR_RULE_ID)
            if row_flags & 0x01:
                rule = {PR_RULE_ID: store.next_id(), PR_RULE_SEQUENCE: 0, PR_RULE_STATE: 0, PR_RULE_LEVEL: 0,
                        PR_RULE_USER_FLAGS: 0}
                rule.update({t: v for t, v in props.items() if t != PR_RULE_ID})
                folder.rules.append(rule)
            elif row_flags & 0x02:
                for rule in folder.rules:
                    if rule[PR_RULE_ID] == ident:
                        rule.update(props)
            elif row_flags & 0x04:
                folder.rules[:] = [rule for rule in folder.rules if rule[PR_RULE_ID] != ident]
        limit = self.server.rules_size_limit
        if limit is not None and rules_size(folder.rules) > limit:
            # MS-OXORULE 3.2.5.2: over the limit, ecNotEnoughMemory; its note 21: Exchange 2003-2010 save none of
            # the request's changes (the oldest servers it describes)
            folder.rules[:] = before
            w.u32(ecNotEnoughMemory)
            return
        folder.props[PR_HAS_RULES] = bool(folder.rules)
        w.u32(ecNone)

    # ----- events ---------------------------------------------------------------------------------------------

    def notify(self, logon_id: int, handle: int, data: bytes) -> None:
        self.pending.append(bytes([0x2A]) + struct.pack("<I", handle) + bytes([logon_id]) + data)
        self.unsignalled = True
        table = self.objects.get(handle)
        if isinstance(table, Table) and data == struct.pack("<HH", 0x0100, 0x0001):
            self.look(table)  # TableChanged: the client reads the table again, and has it as it is now

    def message_gone(self, folder: Folder, mid: int, moved_to: Optional[Folder] = None) -> None:
        """ObjectDeleted for message `mid` of `folder`, or ObjectMoved when it moved to `moved_to` (a move keeps the
        message's ID), for this session's subscriptions on the folder's store whose scope has it. Their data, as
        MS-OXCNOTIF 2.2.1.4.1.2 gives it for a message (bit 0x8000): FolderId and MessageId, then for a move
        OldFolderId and OldMessageId."""
        for handle, obj in list(self.objects.items()):
            if not isinstance(obj, Subscription):
                continue
            logon = self.logons.get(obj.logon_id)
            if logon is None or folder.fid not in logon.store.folders:
                continue
            if obj.target[0] not in (None, folder.fid) or obj.target[1] not in (None, 0, mid):
                continue
            if moved_to is None and obj.types & 0x08:
                self.notify(obj.logon_id, handle, struct.pack("<HQQ", 0x8008, folder.fid, mid))
            elif moved_to is not None and obj.types & 0x20:
                self.notify(obj.logon_id, handle, struct.pack("<HQQQQ", 0x8020, moved_to.fid, mid, folder.fid, mid))

    def message_created(self, store: MailboxStore, message: "Message", new_mail: bool) -> None:
        """The notifications a message new in `store` raises for this session: NewMail (when `new_mail`) and
        ObjectCreated for the subscriptions whose scope has it, and the table notifications of the tables that show
        its folder (tables_changed). Each carries the LogonId its subscription or table was made on."""
        folder, flags = message.folder, message.props.get(PR_MESSAGE_FLAGS, 0)
        for handle, obj in list(self.objects.items()):
            if isinstance(obj, Subscription):
                logon = self.logons.get(obj.logon_id)
                if logon is None or logon.store is not store:
                    continue
                logon_id, scope = obj.logon_id, obj.target[0]
                if scope not in (None, folder.fid) or obj.target[1] not in (None, 0, message.mid):
                    continue
                if obj.types & 0x02 and new_mail:
                    cls = message.props.get(PR_MESSAGE_CLASS, "IPM.Note")
                    self.notify(logon_id, handle, struct.pack("<HQQIB", 0x8002, folder.fid, message.mid, flags, 0)
                                + string8(cls, self.code_page) + b"\0")
                if obj.types & 0x04:
                    self.notify(logon_id, handle, struct.pack("<HQQH", 0x8004, folder.fid, message.mid, 0))
        self.tables_changed(folder)

    def contents_tables(self, folder: Folder):
        """The contents tables open on `folder` that get table notifications: all but those opened with
        NoNotifications (0x10). Exchange 2003 and 2007, the oldest servers MS-OXCNOTIF describes, need no
        RopRegisterNotification and no table view for them (its notes 12 and 17)."""
        return [(h, t) for h, t in list(self.objects.items())
                if isinstance(t, Table) and t.kind == "contents" and t.folder is folder and not t.flags & 0x10]

    def row_added(self, message: "Message", event: int = 0x0003) -> None:
        """TableRowAdded (MS-OXCNOTIF 2.2.1.4.1.2), or with `event` 0x0005 TableRowModified, for each contents
        table open on the message's folder, announcing that one row whatever else changed. A table with no columns
        set has no row data to send, so it gets the basic TableChanged instead (MS-OXCNOTIF 3.1.4.3: informative
        where it can, basic where it can't). The server's own changes are told with tables_changed."""
        for handle, table in self.contents_tables(message.folder):
            if not table.columns:
                self.notify(table.logon_id, handle, struct.pack("<HH", 0x0100, 0x0001))
                continue
            rows = self.table_rows(table)
            at = next((i for i, row in enumerate(rows) if row.get(PR_MID) == message.mid), None)
            if at is None:
                continue
            before = rows[at - 1] if at else {}
            row = Out(self.code_page)
            write_row(row, rows[at], table.columns, True)
            self.notify(table.logon_id, handle, struct.pack("<HHQQIQQIH", 0x8100, event, message.folder.fid, message.mid,
                                                      0, before.get(PR_FID, 0), before.get(PR_INST_ID, 0), 0,
                                                      len(row.data)) + bytes(row.data))
            self.look(table)

    def row_deleted(self, folder: Folder, mid: int) -> None:
        """TableRowDeleted for each contents table open on `folder`: TableRowFolderID, TableRowMessageID and
        TableRowInstance, announcing that one row."""
        for handle, table in self.contents_tables(folder):
            self.notify(table.logon_id, handle, struct.pack("<HHQQI", 0x8100, 0x0004, folder.fid, mid, 0))
            self.look(table)

    # ----- table notifications (MS-OXCNOTIF 3.1.4.3) ---------------------------------------------------------

    @staticmethod
    def row_key(table: Table, row: Dict[int, object]) -> tuple:
        """What a table notification names a row by (MS-OXCNOTIF 2.2.1.4.1.2): a contents table's by its
        message's Folder ID, Message ID and instance (TableRowFolderID, TableRowMessageID, TableRowInstance), a
        hierarchy table's by its folder's Folder ID alone."""
        if table.kind == "hierarchy":
            return (row.get(PR_FID, 0),)
        return row.get(PR_FID, 0), row.get(PR_MID, 0), row.get(PR_INSTANCE_NUM, 0)

    def view(self, table: Table) -> List[tuple]:
        """The table's rows now, each as (key, the row's values in its columns as a PropertyRow): as RopQueryRows
        would give them, values cut to 510 bytes."""
        shown = []
        for row in self.table_rows(table):
            data = Out(self.code_page)
            if table.columns:
                write_row(data, row, table.columns, True, cut=510)
            shown.append((self.row_key(table, row), bytes(data.data)))
        return shown

    def look(self, table: Table) -> None:
        """The table as the client has it now: a new table, or one whose columns, sort order or restriction the
        client has just set, or reread."""
        table.shown = self.view(table)

    def notified_tables(self, folder: Folder) -> List[tuple]:
        """The tables open in this session whose rows show `folder` or its messages and that get table
        notifications, as (handle, table). MS-OXCNOTIF 3.1.4.3: every table but those opened with NoNotifications
        (0x10, MS-OXCFOLD 2.2.1.13.1 and 2.2.1.14.1); Exchange 2003 and 2007, the oldest servers it describes,
        need no RopRegisterNotification and no table view for them (its notes 12 and 17). They are the folder's
        contents tables (its FAI table, flag 0x02, as well), a search folder's whose scope holds it, and the
        hierarchy tables that list it: its parent's, and an ancestor's opened with Depth (0x04). A deleted folder
        is still found through its parent."""
        ancestors, up = [], folder.parent
        while up is not None:
            ancestors.append(up)
            up = up.parent
        found = []
        for handle, table in list(self.objects.items()):
            if not isinstance(table, Table) or table.flags & 0x10:
                continue
            if table.kind == "contents":
                if table.folder is folder:
                    found.append((handle, table))
                elif table.folder.search is not None and table.folder.static_hits is None and not table.flags & 0x02:
                    _restriction, folder_ids, flags = table.folder.search
                    scope = [folder] + (ancestors if flags & 0x04 else [])  # RECURSIVE_SEARCH
                    if any(f.fid in folder_ids for f in scope):
                        found.append((handle, table))
            elif table.kind == "hierarchy" and ancestors:
                if table.folder is ancestors[0] or (table.flags & 0x04 and table.folder in ancestors):
                    found.append((handle, table))
        return found

    def tables_changed(self, *folders: Folder) -> None:
        """Tell this session's tables that show `folders` or their messages how they changed since the client
        last had them (table_changed): after the server adds, changes, moves or deletes a message or a folder."""
        done = set()
        for folder in folders:
            for handle, table in self.notified_tables(folder):
                if handle not in done:
                    done.add(handle)
                    self.table_changed(handle, table)

    def table_changed(self, handle: int, table: Table) -> None:
        """The table's TableModified notifications (MS-OXCNOTIF 2.2.1.1.1, 2.2.1.4.1.2), from what the client
        last had (Table.shown) to the rows now. MS-OXCNOTIF 3.1.4.3 has the server send informative notifications
        whenever it can: TableRowDeleted for each row gone, then, in the table's order, TableRowAdded for a new
        row and TableRowModified for a row whose values or place changed, each after the row before it now
        (InsertAfterTableRowFolderID, InsertAfterTableRowID, InsertAfterTableRowInstance; all 0 for the first
        row) and with its values in the table's columns. A contents table's notifications have bit 0x8000 (an
        event on a message) and name the message; a hierarchy table's name the folder alone. When it can't, the
        basic TableChanged goes instead, for the whole table: when no columns are set, so there is no row data to
        send, and when a row's RopNotify wouldn't fit in the client's reply buffer (EcDoRpc's cbMax), so it could
        never be fetched."""
        now, before = self.view(table), table.shown
        table.shown = now
        if before is None or before == now:
            return
        if not table.columns:
            self.notify(table.logon_id, handle, struct.pack("<HH", 0x0100, 0x0001))
            return
        message = table.kind != "hierarchy"
        flags = 0x8100 if message else 0x0100

        def key(k: tuple) -> bytes:
            return struct.pack("<QQI", *k) if message else struct.pack("<Q", *k)

        notes = []
        gone = {k for k, _ in before} - {k for k, _ in now}
        for k, _ in before:
            if k in gone:
                notes.append(struct.pack("<HH", flags, 0x0004) + key(k))
        had = [(k, d) for k, d in before if k not in gone]
        for i, (k, data) in enumerate(now):
            if i < len(had) and had[i] == (k, data):
                continue
            event = 0x0005 if any(k == x for x, _ in had) else 0x0003
            had = [(x, d) for x, d in had if x != k]
            had.insert(i, (k, data))
            after = now[i - 1][0] if i else ((0, 0, 0) if message else (0,))
            notes.append(struct.pack("<HH", flags, event) + key(k) + key(after) + struct.pack("<H", len(data)) + data)
        if any(1 + 4 + 1 + len(n) + 2 > self.room for n in notes):
            self.notify(table.logon_id, handle, struct.pack("<HH", 0x0100, 0x0001))
            return
        for n in notes:
            self.notify(table.logon_id, handle, n)

    def rop_4F(self, r: In, w: Out, handles: list) -> None:
        """RopFindRow: LogonId, InputHandleIndex, FindRowFlags (0x01 backwards), RestrictionDataSize, the
        restriction, Origin, BookmarkSize, Bookmark. Reply: RowNoLongerVisible, HasRowData and the row; the table
        is left at the row."""
        r.u8()
        index, flags = r.u8(), r.u8()
        restriction = read_restriction(r.part(r.take(r.u16())))
        origin = r.u8()
        r.take(r.u16())
        table = self.table_rop(0x4F, index, w, handles)
        if not table:
            return
        rows = self.table_rows(table)
        start = {0: 0, 1: self.cursor(table, rows), 2: len(rows)}.get(origin, self.cursor(table, rows))
        order = range(start - 1, -1, -1) if flags & 0x01 else range(start, len(rows))
        found = next((i for i in order if matches(restriction, rows[i])), None)
        if found is None:
            w.u32(ecNotFound)
            return
        self.place(table, rows, found)
        w.u32(ecNone), w.u8(0), w.u8(1)
        write_row(w, rows[found], table.columns, True)

    # ----- folders, messages and properties --------------------------------------------------------------------

    def store_of(self, obj) -> Optional[MailboxStore]:
        if isinstance(obj, Attachment):
            obj = obj.message
        folder = obj.folder if isinstance(obj, Message) else obj
        for logon in self.logons.values():
            if isinstance(folder, Folder) and folder.fid in logon.store.folders:
                return logon.store
        return None

    def rop_1C(self, r: In, w: Out, handles: list) -> None:
        """RopCreateFolder: LogonId, InputHandleIndex, OutputHandleIndex, FolderType, UseUnicodeStrings,
        OpenExisting, Reserved, DisplayName, Comment. Reply: FolderId, IsExistingFolder (and for an existing one
        HasRules, IsGhosted)."""
        r.u8()
        index, out_index, folder_type, unicode, open_existing, _reserved = (r.u8() for _ in range(6))
        name, comment = (r.wstring(), r.wstring()) if unicode else (r.cstring(), r.cstring())
        w.u8(0x1C), w.u8(out_index)
        parent = self.objects.get(handles[index]) if index < len(handles) else None
        store = self.store_of(parent) if isinstance(parent, Folder) else None
        if store is None:
            w.u32(ecNullObject)
            return
        existing = next((f for f in parent.children if f.name.lower() == name.lower()), None)
        if existing is not None and not open_existing:
            w.u32(ecDuplicateName)
            return
        folder = existing or store.folder(name, parent, folder_type)
        if existing is None and comment:
            folder.props[PR_COMMENT] = comment
        handles[out_index] = self.add(folder)
        if existing is None:  # the hierarchy tables that list the new folder are told
            for session in self.server.all_sessions():
                session.tables_changed(folder)
        w.u32(ecNone), w.u64(folder.fid), w.u8(1 if existing else 0)
        if existing:
            w.u8(1 if folder.rules else 0), w.u8(0)

    def rop_1D(self, r: In, w: Out, handles: list) -> None:
        """RopDeleteFolder (MS-OXCFOLD 2.2.1.3, 3.2.5.3): LogonId, InputHandleIndex (the parent folder),
        DeleteFolderFlags, FolderId. Reply: ReturnValue, PartialCompletion. Only DEL_MESSAGES (0x01), DEL_FOLDERS
        (0x04) and DELETE_HARD_DELETE (0x10) are valid; another bit fails with ecInvalidParam. A folder holding
        messages without DEL_MESSAGES, or subfolders without DEL_FOLDERS, isn't deleted: ReturnValue 0 and
        PartialCompletion TRUE. A deleted folder is gone from the hierarchy; the model keeps no soft-deleted
        folders to recover, so soft and hard deletion are alike here."""
        r.u8()
        index, flags, fid = r.u8(), r.u8(), r.u64()
        w.u8(0x1D), w.u8(index)
        parent = self.objects.get(handles[index]) if index < len(handles) else None
        store = self.store_of(parent) if isinstance(parent, Folder) else None
        if store is None:
            w.u32(ecNotSupported)
            return
        if flags & ~0x15:
            w.u32(ecInvalidParam)
            return
        folder = store.folders.get(fid)
        if folder is None or folder.parent is not parent:
            w.u32(ecNotFound)
            return
        if (folder.messages and not flags & 0x01) or (folder.children and not flags & 0x04):
            w.u32(ecNone), w.u8(1)
            return

        def remove(f: Folder) -> None:
            for child in list(f.children):
                remove(child)
            store.folders.pop(f.fid, None)
        remove(folder)
        parent.children.remove(folder)
        for session in self.server.all_sessions():
            session.tables_changed(folder)
        w.u32(ecNone), w.u8(0)

    def writable(self, handles: list, index: int):
        obj = self.objects.get(handles[index]) if index < len(handles) else None
        return obj if isinstance(obj, (Folder, Message, Logon, Attachment)) else None

    def props_of(self, obj) -> Dict[int, object]:
        """Where an object's own properties are kept."""
        if isinstance(obj, Logon):
            return obj.store.__dict__.setdefault("props", {})
        return obj.props

    def rop_0A(self, r: In, w: Out, handles: list, rop: int = 0x0A) -> None:
        """RopSetProperties: LogonId, InputHandleIndex, PropertyValueSize, PropertyValueCount, the values.
        Reply: PropertyProblemCount (0)."""
        r.u8()
        index = r.u8()
        body = r.part(r.take(r.u16()))
        values = [body.tagged() for _ in range(body.u16())]
        w.u8(rop), w.u8(index)
        obj = self.writable(handles, index)
        if obj is None:
            w.u32(ecNullObject)
            return
        props = self.props_of(obj)
        for tag, value in values:
            for old in [t for t in props if t & 0xFFFF0000 == tag & 0xFFFF0000]:
                del props[old]
            props[tag] = value
            if isinstance(obj, Folder) and tag == PR_DISPLAY_NAME:
                obj.name = value
            if isinstance(obj, Logon) and tag == PR_OOF_STATE:
                obj.store.oof_history.clear()  # MS-OXCSTOR 2.2.2.1.2.4: set, whatever the value
        if isinstance(obj, Folder):  # a folder's properties change at once: the tables listing it are told
            for session in self.server.all_sessions():
                session.tables_changed(obj)
        w.u32(ecNone), w.u16(0)

    def rop_79(self, r: In, w: Out, handles: list) -> None:
        """RopSetPropertiesNoReplicate: as RopSetProperties. (A mailbox doesn't replicate.)"""
        self.rop_0A(r, w, handles, 0x79)

    def rop_0B(self, r: In, w: Out, handles: list, rop: int = 0x0B) -> None:
        """RopDeleteProperties: LogonId, InputHandleIndex, the tags. Reply: PropertyProblemCount (0)."""
        r.u8()
        index = r.u8()
        tags = r.tags(r.u16())
        w.u8(rop), w.u8(index)
        obj = self.writable(handles, index)
        if obj is None:
            w.u32(ecNullObject)
            return
        props = self.props_of(obj)
        for tag in tags:
            for old in [t for t in props if t & 0xFFFF0000 == tag & 0xFFFF0000]:
                del props[old]
        if isinstance(obj, Folder):
            for session in self.server.all_sessions():
                session.tables_changed(obj)
        w.u32(ecNone), w.u16(0)

    def rop_7A(self, r: In, w: Out, handles: list) -> None:
        """RopDeletePropertiesNoReplicate: as RopDeleteProperties."""
        self.rop_0B(r, w, handles, 0x7A)

    def rop_08(self, r: In, w: Out, handles: list) -> None:
        """RopGetPropertiesAll: LogonId, InputHandleIndex, PropertySizeLimit, WantUnicode. Reply: the values,
        tagged."""
        r.u8()
        index = r.u8()
        r.u16()
        unicode = bool(r.u16())
        w.u8(0x08), w.u8(index)
        obj = self.writable(handles, index)
        if obj is None:
            w.u32(ecNullObject)
            return
        props = self.properties(obj)
        w.u32(ecNone), w.u16(len(props))
        for tag, value in props.items():
            w.u32(tag), w.value(tag & 0xFFFF, value)

    def rop_09(self, r: In, w: Out, handles: list) -> None:
        """RopGetPropertiesList: LogonId, InputHandleIndex. Reply: the tags."""
        r.u8()
        index = r.u8()
        w.u8(0x09), w.u8(index)
        obj = self.writable(handles, index)
        if obj is None:
            w.u32(ecNullObject)
            return
        tags = list(self.properties(obj))
        w.u32(ecNone), w.u16(len(tags))
        for tag in tags:
            w.u32(tag)

    def rop_06(self, r: In, w: Out, handles: list) -> None:
        """RopCreateMessage: LogonId, InputHandleIndex, OutputHandleIndex, CodePageId, FolderId, AssociatedFlag.
        Reply: HasMessageId (0: the ID comes when it is saved)."""
        logon_id, index, out_index, _code_page, folder_id, associated = (r.u8(), r.u8(), r.u8(), r.u16(), r.u64(),
                                                                         r.u8())
        w.u8(0x06), w.u8(out_index)
        logon = self.logons.get(logon_id)
        folder = logon.store.folders.get(folder_id) if logon else None
        if folder is None:
            w.u32(ecNotFound)
            return
        from . import winapi

        # MS-OXCMSG 3.2.5.2: PidTagCreationTime, and PidTagLastModificationTime the same, is when the ROP is processed
        now = winapi.now_filetime(self.server.emu)
        message = Message(0, folder, {PR_ASSOCIATED: bool(associated), PR_MESSAGE_FLAGS: 0x08, PR_CREATION_TIME: now,
                                      PR_LAST_MODIFICATION_TIME: now}, saved=False)
        handles[out_index] = self.add(message)
        w.u32(ecNone), w.u8(0)

    def rop_0C(self, r: In, w: Out, handles: list) -> None:
        """RopSaveChangesMessage: LogonId, ResponseHandleIndex, InputHandleIndex, SaveFlags. Reply:
        InputHandleIndex, MessageId. Each table that shows the folder, in any session, is told of the change
        (tables_changed, MS-OXCNOTIF 3.1.4.3): TableRowAdded for a new message, TableRowModified for a changed one.
        A new message saved in a public folder has been posted to it, so the folder's rules run on it (MS-OXORULE
        3.2.5.1, ExchangeServer.posted); a folder associated information message isn't posted, and rules run only on
        a message's arrival, not when it is saved again."""
        r.u8()
        response_index, index, _flags = r.u8(), r.u8(), r.u8()
        w.u8(0x0C), w.u8(response_index)
        message = self.objects.get(handles[index]) if index < len(handles) else None
        if not isinstance(message, Message):
            w.u32(ecNullObject)
            return
        from . import winapi

        # Saving changes PidTagLastModificationTime (MS-OXCMSG 3.2.5.8 names it among what RopSaveChangesMessage changes)
        message.props[PR_LAST_MODIFICATION_TIME] = winapi.now_filetime(self.server.emu)
        saved(message, message.last_saved)
        if message.container is not None:  # an embedded message goes into its attachment (MS-OXCMSG 3.2.5.16)
            message.container.embedded, message.saved = message, True
        else:
            posted = False
            if not message.saved:
                store = self.store_of(message)
                message.mid, message.saved = store.next_id(), True
                message.folder.messages.append(message)
                posted = isinstance(store, PublicStore) and not message.props.get(PR_ASSOCIATED)
            folder = message.folder
            if message.imported_by is not None:  # a new internal change number, the change key kept (MS-OXCFXICS 3.1.5.3)
                context, message.imported_by = message.imported_by, None
                store = self.store_of(message)
                store.counter += 1
                message.change = [store.counter, change_mark(message), message.props[PR_LAST_MODIFICATION_TIME]]
                seen = META_CNSET_SEEN_FAI if message.props.get(PR_ASSOCIATED) else META_CNSET_SEEN
                state = read_idset(bytes(context.state.get(seen, b"")))
                state.setdefault(store.repl_guid, set()).add(store.counter)
                context.state[seen] = bytearray(idset(state))
            if posted:
                self.server.posted(message, message.props[PR_LAST_MODIFICATION_TIME])
            for session in self.server.all_sessions():
                session.tables_changed(folder)
        w.u32(ecNone), w.u8(index), w.u64(message.mid)

    def rop_0D(self, r: In, w: Out, handles: list) -> None:
        """RopRemoveAllRecipients: LogonId, InputHandleIndex, Reserved (ignored). MS-OXCMSG 3.2.5.4."""
        r.u8()
        index = r.u8()
        r.u32()
        w.u8(0x0D), w.u8(index)
        message = self.objects.get(handles[index]) if index < len(handles) else None
        if not isinstance(message, Message):
            w.u32(ecNullObject)
            return
        message.recipients = []
        w.u32(ecNone)

    def rop_0E(self, r: In, w: Out, handles: list) -> None:
        """RopModifyRecipients: LogonId, InputHandleIndex, ColumnCount, RecipientColumns, RowCount, then each
        ModifyRecipientRow: RowId, RecipientType, RecipientRowSize, RecipientRow. MS-OXCMSG 3.2.5.5: a row
        replaces the recipient with its RowId, or is added; a RecipientRowSize of 0 deletes it."""
        r.u8()
        index = r.u8()
        columns = r.tags(r.u16())
        rows = []
        for _ in range(r.u16()):
            row_id, kind, size = r.u32(), r.u8(), r.u16()
            rows.append((row_id, kind, read_recipient_row(r.part(r.take(size)), columns, self.server.directory.server_dn)
                         if size else None))
        w.u8(0x0E), w.u8(index)
        message = self.objects.get(handles[index]) if index < len(handles) else None
        if not isinstance(message, Message):
            w.u32(ecNullObject)
            return
        for row_id, kind, recipient in rows:
            message.recipients = [x for x in message.recipients if x.get(PR_ROWID) != row_id]
            if recipient is not None:
                recipient.update({PR_ROWID: row_id, PR_RECIPIENT_TYPE: kind})
                message.recipients.append(recipient)
        message.recipients.sort(key=lambda x: x.get(PR_ROWID, 0))
        w.u32(ecNone)

    def rop_32(self, r: In, w: Out, handles: list) -> None:
        """RopSubmitMessage: LogonId, InputHandleIndex, SubmitFlags. MS-OXOMSG 3.3.5.1: pending changes are saved;
        an FAI message is AccessDenied, and a public logon NotSupported. PidTagClientSubmitTime is set to now, the
        represented sender properties to the mailbox owner when they aren't there, and the actual sender's always.
        With NeedsSpooler (0x02) it is placed in the spooler queue folder and nothing more is done (3.3.5.1.2).
        Without it the server's transport sends it (ExchangeServer.send) and sets PR_RESPONSIBILITY on each
        recipient it could send to. Then the message is copied to the folder named by
        PidTagSentMailSvrEID, and deleted when PidTagDeleteAfterSubmit is set."""
        from . import winapi

        logon_id, index, flags = r.u8(), r.u8(), r.u8()
        w.u8(0x32), w.u8(index)
        message = self.objects.get(handles[index]) if index < len(handles) else None
        logon = self.logons.get(logon_id)
        if not isinstance(message, Message) or logon is None or isinstance(logon.store, PublicStore):
            w.u32(ecNullObject if message is None else ecNotSupported)
            return
        if message.props.get(PR_ASSOCIATED):
            w.u32(0x80070005)
            return
        saved(message, message.last_saved)
        store = logon.store
        if not message.saved:
            message.mid, message.saved = store.next_id(), True
            message.folder.messages.append(message)
        sender = self.server.sender(self.mailbox)
        message.props[PR_CLIENT_SUBMIT_TIME] = winapi.now_filetime(self.server.emu)
        for key, tag in SENT_REPRESENTING.items():
            if not any(t & 0xFFFF0000 == tag & 0xFFFF0000 for t in message.props):
                message.props[tag] = sender[key]
        for key, tag in SENDER.items():
            for old in [t for t in message.props if t & 0xFFFF0000 == tag & 0xFFFF0000]:
                del message.props[old]
            message.props[tag] = sender[key]
        if flags & 0x02:
            # NeedsSpooler: MS-OXOMSG 3.3.5.1.2, the server places the message in the spooler queue folder, for a
            # client spooler (a logon that sent RopSetSpooler) to lock and send (3.2.4.8). The message stays where it
            # was saved, and the queue lists it.
            # Sending it, and the PidTagSentMailSvrEID copy, wait for that spooler (RopSpoolerLockMessage).
            queue = store.special[SPECIAL.index("Spooler Queue")]
            if message not in queue.messages:
                queue.messages.append(message)
            for session in self.server.all_sessions():
                session.tables_changed(queue)
            w.u32(ecNone)
            return
        for recipient in self.server.send(self.mailbox, message.props, message.recipients,
                                          attachments=message.attachments, source=self.store_of(message)):
            recipient[PR_RESPONSIBILITY] = True
        sent_items = message.props.get(PR_SENTMAIL_SVREID)
        if sent_items and sent_items[0] == 1:
            target = store.folders.get(struct.unpack_from("<Q", sent_items, 1)[0])
            if target is not None:
                copy = store.add_message(target, dict(message.props), [dict(x) for x in message.recipients],
                                         message.attachments)
                for session in self.server.all_sessions():
                    session.tables_changed(target)
        if message.props.get(PR_DELETE_AFTER_SUBMIT):
            message.folder.messages.remove(message)
            for session in self.server.all_sessions():
                session.tables_changed(message.folder)
        w.u32(ecNone)

    def rop_39(self, r: In, w: Out, handles: list) -> None:
        """RopCopyTo: LogonId, SourceHandleIndex, DestHandleIndex, WantAsynchronous, WantSubObjects, CopyFlags,
        ExcludedTagCount, ExcludedTags. Reply: PropertyProblemCount (0); DestHandleIndex instead when the
        destination is missing. MS-OXCPRPT 3.2.5.8: the source's writable properties not excluded are copied
        (kept, as this server always does, when the Move flag is set); NoOverwrite (0x02) keeps the destination's
        values; other flags are InvalidParameter. Here only message to message, with WantSubObjects copying the
        recipients; the destination keeps the copy only once it is saved, as any change to an open message."""
        r.u8()
        index, dest_index, _asynchronous, sub_objects, flags = r.u8(), r.u8(), r.u8(), r.u8(), r.u8()
        excluded = {tag & 0xFFFF0000 for tag in r.tags(r.u16())}
        w.u8(0x39), w.u8(index)
        source = self.objects.get(handles[index]) if index < len(handles) else None
        dest = self.objects.get(handles[dest_index]) if dest_index < len(handles) else None
        if dest is None:
            w.u32(ecDstNullObject), w.u32(dest_index)
            return
        if flags & ~0x03:
            w.u32(ecInvalidParam), w.u16(0)
            return
        if not isinstance(source, Message) or not isinstance(dest, Message):
            w.u32(ecNullObject if source is None else ecNotSupported), w.u16(0)
            return
        have = {tag & 0xFFFF0000 for tag in dest.props}
        for tag, value in source.props.items():
            if tag & 0xFFFF0000 in excluded or tag in SERVER_SET or (flags & 0x02 and tag & 0xFFFF0000 in have):
                continue
            for old in [t for t in dest.props if t & 0xFFFF0000 == tag & 0xFFFF0000]:
                del dest.props[old]
            dest.props[tag] = value
        if sub_objects and not (flags & 0x02 and dest.recipients):
            dest.recipients = [dict(recipient) for recipient in source.recipients]
        if sub_objects and not (flags & 0x02 and dest.attachments):
            dest.attachments, dest.next_attach = [], 0
            copy_attachments(source.attachments, dest, self.store_of(dest).next_id)
        w.u32(ecNone), w.u16(0)

    def rop_03(self, r: In, w: Out, handles: list) -> None:
        """RopOpenMessage: LogonId, InputHandleIndex, OutputHandleIndex, CodePageId, FolderId, OpenModeFlags,
        MessageId. Reply: HasNamedProperties, SubjectPrefix and NormalizedSubject (TypedStrings), RecipientCount,
        the recipient columns and the first rows."""
        logon_id, _index, out_index, _code_page = r.u8(), r.u8(), r.u8(), r.u16()
        folder_id, _mode, message_id = r.u64(), r.u8(), r.u64()
        w.u8(0x03), w.u8(out_index)
        logon = self.logons.get(logon_id)
        folder = logon.store.folders.get(folder_id) if logon else None
        message = next((m for m in folder.messages if m.mid == message_id), None) if folder else None
        if message is None:
            w.u32(ecNotFound)
            return
        handles[out_index] = self.add(message)
        self.message_reply(w, message)

    def rop_10(self, r: In, w: Out, handles: list) -> None:
        """RopReloadCachedInformation: LogonId, InputHandleIndex, Reserved. Reply: as RopOpenMessage's, from
        ReturnValue on, for the open message (MS-OXCROPS 2.2.6.7)."""
        r.u8()
        index = r.u8()
        r.u16()
        w.u8(0x10), w.u8(index)
        message = self.objects.get(handles[index]) if index < len(handles) else None
        if not isinstance(message, Message):
            w.u32(ecNullObject)
            return
        self.message_reply(w, message)

    def message_reply(self, w: Out, message: "Message", embedded: bool = False) -> None:
        """RopOpenMessage's reply from ReturnValue on: HasNamedProperties, SubjectPrefix and NormalizedSubject
        (TypedStrings), RecipientCount, the recipient columns and the first rows. RopOpenEmbeddedMessage's has
        Reserved and the MessageId before HasNamedProperties (MS-OXCROPS 2.2.6.16.2)."""
        props = self.properties(message)
        w.u32(ecNone)
        if embedded:
            w.u8(0), w.u64(message.mid)
        w.u8(1 if any(t >> 16 >= 0x8000 for t in props) else 0)
        for tag in (PR_SUBJECT_PREFIX, PR_NORMALIZED_SUBJECT):
            w.typed_string(props.get(tag))
        columns = recipient_columns(message.recipients)
        w.u16(len(message.recipients)), w.u16(len(columns))
        for tag in columns:
            w.u32(tag)
        rows = message.recipients[:self.room // 64 or 1]
        w.u8(len(rows))
        for recipient in rows:
            w.u8(recipient.get(PR_RECIPIENT_TYPE, 1))
            # The code page: the row's strings are in the Logon's, which 0x0FFF names (MS-OXCMSG 2.2.3.1.1)
            w.u16(0x0FFF)
            w.u16(0)
            body = Out(w.code_page)
            write_recipient_row(body, recipient, columns)
            w.u16(len(body.data)), w.raw(bytes(body.data))

    def rop_11(self, r: In, w: Out, handles: list) -> None:
        """RopSetMessageReadFlag: LogonId, ResponseHandleIndex, InputHandleIndex, ReadFlags (ClientData only on a
        public folders logon: the message's LongTermID, MS-OXCMSG 2.2.3.11.1). Reply: ReadStatusChanged, nonzero
        only when the read state changed on a public folders logon; then LogonId and ClientData from the request
        follow (MS-OXCMSG 2.2.3.11.2)."""
        logon_id = r.u8()
        response_index, index, flags = r.u8(), r.u8(), r.u8()
        logon = self.logons.get(logon_id)
        public = logon is not None and isinstance(logon.store, PublicStore)
        client_data = r.take(24) if public else b""
        w.u8(0x11), w.u8(response_index)
        message = self.objects.get(handles[index]) if index < len(handles) else None
        if not isinstance(message, Message):
            w.u32(ecNullObject)
            return
        old = message.props.get(PR_MESSAGE_FLAGS, 0)
        new = old & ~0x01 if flags & 0x04 else old | 0x01  # CLEAR_READ_FLAG, or MSGFLAG_READ
        message.props[PR_MESSAGE_FLAGS] = new
        if message.saved and message.container is None:
            for session in self.server.all_sessions():
                session.tables_changed(message.folder)
        w.u32(ecNone)
        if public and new != old:
            w.u8(1), w.u8(logon_id), w.raw(client_data)
        else:
            w.u8(0)

    def rop_33(self, r: In, w: Out, handles: list) -> None:
        """RopMoveCopyMessages: LogonId, SourceHandleIndex, DestHandleIndex, the message IDs, WantAsynchronous,
        WantCopy. Reply: PartialCompletion. A move keeps the message's ID; a copy gets a new one, as "a Message ID
        structure uniquely identifies a message in the context of a logon to a Store object" (MS-OXCDATA 2.2.1.2)."""
        logon_id, index, dest_index = r.u8(), r.u8(), r.u8()
        ids = [r.u64() for _ in range(r.u16())]
        _asynchronous, copy = r.u8(), r.u8()
        w.u8(0x33), w.u8(index)
        source, dest = (self.objects.get(handles[i]) if i < len(handles) else None for i in (index, dest_index))
        if not isinstance(source, Folder):
            w.u32(ecNullObject), w.u8(0)
            return
        if not isinstance(dest, Folder):
            w.data[-1:] = bytes([dest_index])
            w.u32(ecDstNullObject), w.u8(0)
            return
        store, partial = self.store_of(dest), 0
        for mid in ids:
            message = next((m for m in source.messages if m.mid == mid), None)
            if message is None:
                partial = 1
                continue
            if copy:
                message = store.add_message(dest, message.props, message.recipients, message.attachments)
            else:
                source.messages.remove(message)
                message.folder = dest
                dest.messages.append(message)
            for session in self.server.all_sessions():
                if not copy:
                    session.message_gone(source, mid, dest)
                session.tables_changed(source, dest)
        w.u32(ecNone), w.u8(partial)

    def rop_1E(self, r: In, w: Out, handles: list) -> None:
        """RopDeleteMessages: LogonId, InputHandleIndex, WantAsynchronous, NotifyNonRead, the message IDs. Reply:
        PartialCompletion."""
        r.u8()
        index, _asynchronous, _notify = r.u8(), r.u8(), r.u8()
        ids = [r.u64() for _ in range(r.u16())]
        w.u8(0x1E), w.u8(index)
        folder = self.objects.get(handles[index]) if index < len(handles) else None
        if not isinstance(folder, Folder):
            w.u32(ecNullObject), w.u8(0)
            return
        partial = 0
        for mid in ids:
            message = next((m for m in folder.messages if m.mid == mid), None)
            if message is None:
                partial = 1
                continue
            folder.messages.remove(message)
            for session in self.server.all_sessions():
                session.message_gone(folder, mid)
                session.tables_changed(folder)
        w.u32(ecNone), w.u8(partial)

    def rop_4D(self, r: In, w: Out, handles: list) -> None:
        """RopFastTransferSourceCopyTo: LogonId, InputHandleIndex, OutputHandleIndex, Level, CopyFlags,
        SendOptions, the tags to leave out. Reply: ReturnValue; the download context is the output object. A
        message gives a messageContent stream (MS-OXCFXICS 2.2.4.4); a nonzero Level leaves out its recipients
        and attachments (3.2.5.8.1.1). Outlook 97's EMSMDB32 sets CopyFlags 0x100, which MS-OXCFXICS doesn't
        list. This server ignores it, where MS-OXCFXICS says a server SHOULD fail unknown flags."""
        logon_id, index, out_index, level = r.u8(), r.u8(), r.u8(), r.u8()
        _copy_flags, send_options = r.u32(), r.u8()
        excluded = set(r.tags(r.u16()))
        w.u8(0x4D), w.u8(out_index)
        obj = self.objects.get(handles[index]) if index < len(handles) else None
        logon = self.logons.get(logon_id)
        if not isinstance(obj, Message) or logon is None:
            w.u32(ecNullObject if obj is None else ecNotSupported)
            return
        if level:
            excluded |= {PR_MESSAGE_RECIPIENTS, PR_MESSAGE_ATTACHMENTS}
        stream = FastTransferStream(logon.store.names, send_options, self.code_page)
        stream.message_content(obj, excluded)
        handles[out_index] = self.add(FastTransferSource(stream, sum(len(a) for a, _ in stream.atoms)))
        w.u32(ecNone)

    def stream(self, handles: list, index: int) -> Optional[Stream]:
        obj = self.objects.get(handles[index]) if index < len(handles) else None
        return obj if isinstance(obj, Stream) else None

    def rop_2B(self, r: In, w: Out, handles: list) -> None:
        """RopOpenStream: LogonId, InputHandleIndex, OutputHandleIndex, PropertyTag, OpenModeFlags. Reply:
        StreamSize. MS-OXCPRPT 2.2.14 and 3.2.5.11: on a folder, message or attachment, for PtypBinary, PtypObject,
        PtypString8 or PtypString; filled with the property's value; Create (0x02) deletes the value first, and a
        property that isn't set without Create is NotFound."""
        r.u8()
        index, out_index, tag, mode = r.u8(), r.u8(), r.u32(), r.u8()
        w.u8(0x2B), w.u8(out_index)
        obj = self.objects.get(handles[index]) if index < len(handles) else None
        if not isinstance(obj, (Folder, Message, Attachment)):
            w.u32(ecNullObject if obj is None else ecNotSupported)
            return
        if tag & 0xFFFF not in (PT_BINARY, PT_OBJECT, PT_STRING8, PT_UNICODE):
            w.u32(ecNotSupported)
            return
        props = self.props_of(obj)
        value = next((v for t, v in props.items() if t & 0xFFFF0000 == tag & 0xFFFF0000), None)
        stream = Stream(obj, tag, bytearray(), code_page=self.code_page)
        if mode == 0x02:
            stream.store(props)
        elif value is None:
            w.u32(ecNotFound)
            return
        else:
            stream.data = stream.encode(value)
        handles[out_index] = self.add(stream)
        w.u32(ecNone), w.u32(len(stream.data))

    def rop_2C(self, r: In, w: Out, handles: list) -> None:
        """RopReadStream: LogonId, InputHandleIndex, ByteCount (0xBABE: MaximumByteCount follows). Reply:
        DataSize and the bytes from the seek pointer, which moves past them (MS-OXCPRPT 3.2.5.12)."""
        r.u8()
        index, count = r.u8(), r.u16()
        if count == 0xBABE:
            count = r.u32()
        w.u8(0x2C), w.u8(index)
        stream = self.stream(handles, index)
        if stream is None:
            w.u32(ecNullObject), w.u16(0)
            return
        data = bytes(stream.data[stream.position:stream.position + min(count, max(self.room - 16, 0))])
        stream.position += len(data)
        w.u32(ecNone), w.u16(len(data)), w.raw(data)

    def rop_2D(self, r: In, w: Out, handles: list) -> None:
        """RopWriteStream: LogonId, InputHandleIndex, DataSize, Data. Reply: WrittenSize. Written at the seek
        pointer, which moves past them (MS-OXCPRPT 3.2.5.13)."""
        r.u8()
        index = r.u8()
        data = r.take(r.u16())
        w.u8(0x2D), w.u8(index)
        stream = self.stream(handles, index)
        if stream is None:
            w.u32(ecNullObject), w.u16(0)
            return
        end = stream.position + len(data)
        if end > len(stream.data):
            stream.data.extend(bytes(end - len(stream.data)))
        stream.data[stream.position:end] = data
        stream.position = end
        stream.store(self.props_of(stream.obj))
        w.u32(ecNone), w.u16(len(data))

    def rop_3A(self, r: In, w: Out, handles: list) -> None:
        """RopCopyToStream: LogonId, SourceHandleIndex, DestHandleIndex, ByteCount (8 bytes). Reply:
        ReadByteCount and WrittenByteCount; NullDestinationObject has DestHandleIndex first. MS-OXCPRPT 3.2.5.19:
        the bytes from the source stream's seek pointer are written at the destination's, and both seek pointers
        move past them."""
        r.u8()
        index, dest_index, count = r.u8(), r.u8(), r.u64()
        w.u8(0x3A), w.u8(index)
        source, dest = self.stream(handles, index), self.stream(handles, dest_index)
        if source is None:
            w.u32(ecNullObject), w.u64(0), w.u64(0)
            return
        if dest is None:
            w.u32(ecDstNullObject), w.u32(dest_index), w.u64(0), w.u64(0)
            return
        data = bytes(source.data[source.position:source.position + count])
        source.position += len(data)
        end = dest.position + len(data)
        if end > len(dest.data):
            dest.data.extend(bytes(end - len(dest.data)))
        dest.data[dest.position:end] = data
        dest.position = end
        dest.store(self.props_of(dest.obj))
        w.u32(ecNone), w.u64(len(data)), w.u64(len(data))

    def rop_5D(self, r: In, w: Out, handles: list) -> None:
        """RopCommitStream: LogonId, InputHandleIndex. The property gets the stream's data (MS-OXCPRPT 3.2.5.15)."""
        r.u8()
        index = r.u8()
        w.u8(0x5D), w.u8(index)
        stream = self.stream(handles, index)
        if stream is None:
            w.u32(ecNullObject)
            return
        stream.store(self.props_of(stream.obj))
        w.u32(ecNone)

    def rop_5E(self, r: In, w: Out, handles: list) -> None:
        """RopGetStreamSize: LogonId, InputHandleIndex. Reply: StreamSize."""
        r.u8()
        index = r.u8()
        w.u8(0x5E), w.u8(index)
        stream = self.stream(handles, index)
        if stream is None:
            w.u32(ecNullObject)
            return
        w.u32(ecNone), w.u32(len(stream.data))

    def rop_2F(self, r: In, w: Out, handles: list) -> None:
        """RopSetStreamSize: LogonId, InputHandleIndex, StreamSize (8 bytes). Grown with zeros or cut
        (MS-OXCPRPT 3.2.5.17)."""
        r.u8()
        index, size = r.u8(), r.u64()
        w.u8(0x2F), w.u8(index)
        stream = self.stream(handles, index)
        if stream is None:
            w.u32(ecNullObject)
            return
        stream.data = stream.data[:size] + bytearray(max(0, size - len(stream.data)))
        stream.store(self.props_of(stream.obj))
        w.u32(ecNone)

    def rop_2E(self, r: In, w: Out, handles: list) -> None:
        """RopSeekStream: LogonId, InputHandleIndex, Origin (0 start, 1 current, 2 end), Offset (8 bytes, signed).
        Reply: NewPosition. Past the end the stream grows with zeros; before the start or beyond 2^31 is
        StreamSeekError, and another Origin StreamInvalidParam (MS-OXCPRPT 3.2.5.18)."""
        r.u8()
        index, origin = r.u8(), r.u8()
        offset = struct.unpack("<q", r.take(8))[0]
        w.u8(0x2E), w.u8(index)
        stream = self.stream(handles, index)
        if stream is None:
            w.u32(ecNullObject)
            return
        if origin not in (0, 1, 2):
            w.u32(0x80030057)
            return
        at = (0, stream.position, len(stream.data))[origin] + offset
        if not 0 <= at <= 2 ** 31:
            w.u32(0x80030019)
            return
        if at > len(stream.data):
            stream.data.extend(bytes(at - len(stream.data)))
            stream.store(self.props_of(stream.obj))
        stream.position = at
        w.u32(ecNone), w.u64(at)

    def rop_4E(self, r: In, w: Out, handles: list) -> None:
        """RopFastTransferSourceGetBuffer: LogonId, InputHandleIndex, BufferSize (0xBABE: MaximumBufferSize
        follows, and the room left in the reply decides). Reply: ReturnValue, TransferStatus (0x0001 Partial,
        0x0003 Done), InProgressCount, TotalStepCount, Reserved, TransferBufferSize, TransferBuffer. The step
        counts are only for a progress display (MS-OXCFXICS 2.2.3.1.1.5.2): this server counts the stream's
        bytes in KB."""
        r.u8()
        index, size = r.u8(), r.u16()
        if size == 0xBABE:
            size = min(r.u16(), self.room - 64)
        w.u8(0x4E), w.u8(index)
        source = self.objects.get(handles[index]) if index < len(handles) else None
        if isinstance(source, SyncContext):
            source = self.sync_download(source)
        if not isinstance(source, FastTransferSource):
            w.u32(ecNullObject)
            return
        data = source.stream.take(size)
        left = sum(len(a) for a, _ in source.stream.atoms)
        w.u32(ecNone), w.u16(0x0001 if left else 0x0003)
        w.u16((source.total - left) // 1024), w.u16(source.total // 1024), w.u8(0)
        w.u16(len(data)), w.raw(data)

    def rop_53(self, r: In, w: Out, handles: list) -> None:
        """RopFastTransferDestinationConfigure: LogonId, InputHandleIndex, OutputHandleIndex, SourceOperation,
        CopyFlags. The output object is an upload context for the message, attachment or folder (MS-OXCFXICS
        2.2.3.1.2.1). An unknown SourceOperation (CopyTo 1, CopyProperties 2, CopyMessages 3, CopyFolder 4)
        stops the ROP (3.2.5.8.2.1). This server takes a messageContent or attachmentContent, the stream CopyTo
        and CopyProperties give for a message or attachment."""
        logon_id, index, out_index, operation, _copy_flags = r.u8(), r.u8(), r.u8(), r.u8(), r.u8()
        w.u8(0x53), w.u8(out_index)
        obj = self.objects.get(handles[index]) if index < len(handles) else None
        if not isinstance(obj, (Message, Attachment, Folder)) or self.logons.get(logon_id) is None:
            w.u32(ecNullObject)
            return
        if operation not in (1, 2, 3, 4):
            w.u32(ecInvalidParam)
            return
        if operation not in (1, 2) or isinstance(obj, Folder):
            raise NotImplementedError(f"FastTransfer upload of operation {operation} into {type(obj).__name__}")
        from . import winapi
        message = obj if isinstance(obj, Message) else obj.message
        store = self.store_of(message)
        upload = FastTransferUpload(obj, operation, store.names, store.next_id,
                                    lambda: winapi.now_filetime(self.server.emu), self.code_page)
        handles[out_index] = self.add(upload)
        w.u32(ecNone)

    def rop_54(self, r: In, w: Out, handles: list) -> None:
        """RopFastTransferDestinationPutBuffer: LogonId, InputHandleIndex, TransferDataSize, TransferData.
        Reply: ReturnValue, TransferStatus (clients ignore it), InProgressCount (0, as MS-OXCFXICS
        2.2.3.1.2.2.2 has a server set it), TotalStepCount, Reserved, BufferUsedSize (all of it)."""
        r.u8()
        index = r.u8()
        data = r.take(r.u16())
        w.u8(0x54), w.u8(index)
        upload = self.objects.get(handles[index]) if index < len(handles) else None
        if not isinstance(upload, FastTransferUpload):
            w.u32(ecNullObject)
            return
        upload.put(data)
        w.u32(ecNone), w.u16(0x0001), w.u16(0), w.u16(0), w.u8(0), w.u16(len(data))

    def rop_70(self, r: In, w: Out, handles: list) -> None:
        """RopSynchronizationConfigure: LogonId, InputHandleIndex, OutputHandleIndex, SynchronizationType,
        SendOptions, SynchronizationFlags, RestrictionDataSize, RestrictionData, SynchronizationExtraFlags,
        PropertyTagCount, PropertyTags. Reply: ReturnValue; the output object is a synchronization download
        context on the folder (MS-OXCFXICS 2.2.3.2.1.1). An unknown SynchronizationType or the Reserved flag
        fails the ROP (3.2.5.9.1.1)."""
        logon_id, index, out_index, kind, send_options = r.u8(), r.u8(), r.u8(), r.u8(), r.u8()
        flags = r.u16()
        raw = r.take(r.u16())  # RestrictionData: for a content synchronization only
        restriction = read_restriction(r.part(raw)) if raw else None
        extra = r.u32()
        tags = r.tags(r.u16())
        w.u8(0x70), w.u8(out_index)
        folder = self.objects.get(handles[index]) if index < len(handles) else None
        if not isinstance(folder, Folder) or self.logons.get(logon_id) is None:
            w.u32(ecNullObject)
            return
        if kind not in (SYNC_CONTENTS, SYNC_HIERARCHY) or flags & SYNC_RESERVED:
            w.u32(ecInvalidParam)
            return
        handles[out_index] = self.add(SyncContext(folder, kind, send_options, flags, extra, tags, restriction))
        w.u32(ecNone)

    def rop_7E(self, r: In, w: Out, handles: list) -> None:
        """RopSynchronizationOpenCollector: LogonId, InputHandleIndex, OutputHandleIndex, IsContentsCollector.
        The output object is a synchronization upload context on the folder (MS-OXCFXICS 2.2.3.2.4.1), for
        contents or for the hierarchy."""
        logon_id, index, out_index, contents = r.u8(), r.u8(), r.u8(), r.u8()
        w.u8(0x7E), w.u8(out_index)
        folder = self.objects.get(handles[index]) if index < len(handles) else None
        if not isinstance(folder, Folder) or self.logons.get(logon_id) is None:
            w.u32(ecNullObject)
            return
        kind = SYNC_CONTENTS if contents else SYNC_HIERARCHY
        handles[out_index] = self.add(SyncContext(folder, kind, 0, 0, 0, [], upload=True))
        w.u32(ecNone)

    def sync_context(self, handles: list, index: int) -> Optional[SyncContext]:
        obj = self.objects.get(handles[index]) if index < len(handles) else None
        return obj if isinstance(obj, SyncContext) else None

    def rop_75(self, r: In, w: Out, handles: list) -> None:
        """RopSynchronizationUploadStateStreamBegin: LogonId, InputHandleIndex, StateProperty,
        TransferBufferSize. The ICS state property's value starts again empty (MS-OXCFXICS 3.2.5.9.2.1)."""
        r.u8()
        index, tag, _size = r.u8(), r.u32(), r.u32()
        w.u8(0x75), w.u8(index)
        context = self.sync_context(handles, index)
        if context is None:
            w.u32(ecNullObject)
            return
        context.uploading = tag
        context.state[tag] = bytearray()
        w.u32(ecNone)

    def rop_76(self, r: In, w: Out, handles: list) -> None:
        """RopSynchronizationUploadStateStreamContinue: LogonId, InputHandleIndex, StreamDataSize (4 bytes),
        StreamData, added to the property being uploaded (MS-OXCFXICS 3.2.5.9.2.2)."""
        r.u8()
        index = r.u8()
        data = r.take(r.u32())
        w.u8(0x76), w.u8(index)
        context = self.sync_context(handles, index)
        if context is None or context.uploading is None:
            w.u32(ecNullObject)
            return
        context.state[context.uploading] += data
        w.u32(ecNone)

    def rop_77(self, r: In, w: Out, handles: list) -> None:
        """RopSynchronizationUploadStateStreamEnd: LogonId, InputHandleIndex (MS-OXCFXICS 3.2.5.9.2.3)."""
        r.u8()
        index = r.u8()
        w.u8(0x77), w.u8(index)
        context = self.sync_context(handles, index)
        if context is None:
            w.u32(ecNullObject)
            return
        context.uploading = None
        w.u32(ecNone)

    def rop_82(self, r: In, w: Out, handles: list) -> None:
        """RopSynchronizationGetTransferState: LogonId, InputHandleIndex, OutputHandleIndex. The output object is
        a FastTransfer download context whose stream is a state element (MS-OXCFXICS 2.2.3.2.3.1): the initial
        ICS state until the download's stream has all gone, then the final state (3.2.5.9.3.1)."""
        logon_id, index, out_index = r.u8(), r.u8(), r.u8()
        w.u8(0x82), w.u8(out_index)
        context = self.sync_context(handles, index)
        logon = self.logons.get(logon_id)
        if context is None or logon is None:
            w.u32(ecNullObject)
            return
        done = context.download is not None and not context.download.stream.atoms
        state = context.final if done else {tag: bytes(value) for tag, value in context.state.items()}
        if context.upload:  # the checkpoint state, which leaves out MetaTagIdsetGiven (3.1.5.2.1)
            state = {tag: value for tag, value in state.items() if tag >> 16 != META_IDSET_GIVEN >> 16}
        stream = state_stream(logon.store.names, context.send_options, self.code_page, state)
        handles[out_index] = self.add(FastTransferSource(stream, sum(len(a) for a, _ in stream.atoms)))
        w.u32(ecNone)

    def folder_change(self, store, folder: Folder) -> tuple:
        """A folder's change number (its GLOBCNT) and last modification time. The folder gets one when this is
        first asked, and a new one whenever its name, parent or own properties have changed since: "a new change
        number is assigned to a messaging object each time it is modified" (MS-OXCFXICS 3.1.5.3)."""
        from . import winapi

        mark = (folder.name, folder.parent.fid if folder.parent else 0,
                repr(sorted(folder.props.items(), key=lambda item: item[0])))
        if folder.change is None or folder.change[1] != mark:
            store.counter += 1
            folder.change = [store.counter, mark, winapi.now_filetime(self.server.emu)]
        return folder.change[0], folder.change[2]

    def sync_download(self, context: SyncContext) -> FastTransferSource:
        """The download stream of a synchronization context, made once, from the ICS state the client uploaded
        (MS-OXCFXICS 3.2.5.3). A hierarchy synchronization is a hierarchySync (2.2.4.3.9): a folderChange for
        each folder under the context's folder whose change number MetaTagCnsetSeen doesn't hold, parents before
        children; deletions for the Folder IDs MetaTagIdsetGiven holds that are no longer there, unless
        NoDeletions; then the final ICS state: every Folder ID there now, and the change numbers seen with
        those just sent."""
        if context.download is not None:
            return context.download
        if context.kind == SYNC_CONTENTS:
            return self.contents_download(context)
        store = self.store_of(context.folder)
        guid = store.repl_guid
        stream = FastTransferStream(store.names, context.send_options, self.code_page)
        given = read_idset(bytes(context.state.get(META_IDSET_GIVEN, b"")))
        seen = read_idset(bytes(context.state.get(META_CNSET_SEEN, b"")))
        excluded = {tag >> 16 for tag in context.tags}
        folders, todo = [], list(reversed(context.folder.children))
        while todo:  # depth first, a parent before its children
            folder = todo.pop()
            folders.append(folder)
            todo.extend(reversed(folder.children))
        for folder in folders:
            cn, when = self.folder_change(store, folder)
            seen.setdefault(guid, set())
            if cn in seen[guid]:
                continue
            seen[guid].add(cn)
            own = folder.props.get(PR_SOURCE_KEY) if not context.flags & SYNC_NO_FOREIGN_IDENTIFIERS else None
            parent = (b"" if folder.parent is context.folder
                      else (folder.parent.props.get(PR_SOURCE_KEY) if not context.flags & SYNC_NO_FOREIGN_IDENTIFIERS
                            else None) or xid(guid, globcnt(folder.parent.fid)))
            change = xid(guid, cn)
            stream.marker(INCR_SYNC_CHG)
            stream.prop(PR_PARENT_SOURCE_KEY, parent)
            stream.prop(PR_SOURCE_KEY, own or xid(guid, globcnt(folder.fid)))
            stream.prop(PR_LAST_MODIFICATION_TIME, folder.props.get(PR_LAST_MODIFICATION_TIME, when))
            stream.prop(PR_CHANGE_KEY, change)
            stream.prop(PR_PREDECESSOR_CHANGE_LIST, bytes([len(change)]) + change)
            stream.prop(PR_DISPLAY_NAME, folder.props.get(PR_DISPLAY_NAME, folder.name))
            if context.extra & SYNC_EXTRA_EID:
                stream.prop(PR_FID, folder.fid)
            if context.flags & SYNC_NO_FOREIGN_IDENTIFIERS or context.extra & SYNC_EXTRA_EID:
                stream.prop(PR_PARENT_FID, folder.parent.fid)
            fixed = {PR_PARENT_SOURCE_KEY, PR_SOURCE_KEY, PR_LAST_MODIFICATION_TIME, PR_CHANGE_KEY,
                     PR_PREDECESSOR_CHANGE_LIST, PR_FID, PR_PARENT_FID}
            stream.props({tag: value for tag, value in self.properties(folder).items()
                          if tag >> 16 not in excluded and tag not in fixed and tag >> 16 != PR_DISPLAY_NAME >> 16})
        now = {globcnt(folder.fid) for folder in folders}
        gone = given.get(guid, set()) - now
        if gone and not context.flags & SYNC_NO_DELETIONS:
            stream.marker(INCR_SYNC_DEL)
            stream.prop(META_IDSET_DELETED, replid_idset({store.replicas[guid]: gone}))
        context.final = {META_IDSET_GIVEN: idset({guid: now}), META_CNSET_SEEN: idset(seen)}
        stream.atoms += state_stream(store.names, context.send_options, self.code_page, context.final).atoms
        stream.marker(INCR_SYNC_END)
        context.download = FastTransferSource(stream, sum(len(a) for a, _ in stream.atoms))
        return context.download

    def rop_72(self, r: In, w: Out, handles: list) -> None:
        """RopSynchronizationImportMessageChange: LogonId, InputHandleIndex, OutputHandleIndex, ImportFlag
        (Associated 0x10, FailOnConflict 0x40), PropertyValueCount, PropertyValues (PidTagSourceKey,
        PidTagLastModificationTime, PidTagChangeKey, PidTagPredecessorChangeList). Reply: ReturnValue, MessageId
        (0). The output object is the message to fill, empty; nothing is kept until RopSaveChangesMessage
        (MS-OXCFXICS 2.2.3.2.4.2, 3.2.5.9.4.2), which keeps the change key and PCL given here (3.1.5.3)."""
        logon_id, index, out_index, flags = r.u8(), r.u8(), r.u8(), r.u8()
        values = dict(r.tagged() for _ in range(r.u16()))
        w.u8(0x72), w.u8(out_index)
        context = self.sync_context(handles, index)
        if context is None or not context.upload or context.kind != SYNC_CONTENTS:
            w.u32(ecNullObject)
            return
        if flags & ~0x50:
            w.u32(ecInvalidParam)
            return
        store = self.store_of(context.folder)
        source = values.get(PR_SOURCE_KEY)
        existing = [m for m in context.folder.messages
                    if m.props.get(PR_SOURCE_KEY, xid(store.repl_guid, globcnt(m.mid))) == source]
        if existing:
            raise NotImplementedError("importing a change to a message the server has")
        from . import winapi

        now = winapi.now_filetime(self.server.emu)
        message = Message(0, context.folder, {PR_ASSOCIATED: bool(flags & 0x10), PR_CREATION_TIME: now, **values},
                          saved=False, imported_by=context)
        handles[out_index] = self.add(message)
        w.u32(ecNone), w.u64(0)

    def message_change(self, store, message: Message) -> tuple:
        """A message's change number, the time it got it, and the change number of its read state. The message
        gets a new change number whenever its properties, recipients or attachments have changed, its read state
        aside, which has its own (MS-OXCFXICS 3.1.5.3, 3.2.5.6)."""
        from . import winapi

        now = winapi.now_filetime(self.server.emu)
        mark = change_mark(message)
        if message.change is None or message.change[1] != mark:
            store.counter += 1
            message.change = [store.counter, mark, now]
            # A change made here: its change key is made from the new change number, and the PCL merged with it
            # (2.2.1.2.7, 3.1.5.3)
            change = xid(store.repl_guid, store.counter)
            message.props.pop(PR_CHANGE_KEY, None)
            message.props[PR_PREDECESSOR_CHANGE_LIST] = merge_pcl(message.props.get(PR_PREDECESSOR_CHANGE_LIST, b""),
                                                                   change)
        read = bool(message.props.get(PR_MESSAGE_FLAGS, 0) & 0x01)
        if message.read_change is None or message.read_change[1] != read:
            store.counter += 1
            message.read_change = [store.counter, read, now]
        return message.change[0], message.change[2], message.read_change[0]

    def contents_download(self, context: SyncContext) -> FastTransferSource:
        """A content synchronization's contentsSync (MS-OXCFXICS 2.2.4.3.2, 3.2.5.3): a messageChangeFull for
        each message in scope, normal ones with the Normal flag, FAI ones with the FAI flag, whose change number
        the matching CNSET doesn't hold; deletions for the Message IDs MetaTagIdsetGiven holds that are gone or,
        unless IgnoreNoLongerInScope, no longer match the restriction; with ReadState, the read state changes
        the client hasn't had; then the final ICS state."""
        store = self.store_of(context.folder)
        guid, repl = store.repl_guid, store.replicas[store.repl_guid]
        stream = FastTransferStream(store.names, context.send_options, self.code_page)
        state = {tag: read_idset(bytes(context.state.get(tag, b""))) for tag in
                 (META_IDSET_GIVEN, META_CNSET_SEEN, META_CNSET_SEEN_FAI, META_CNSET_READ)}
        given = state[META_IDSET_GIVEN].get(guid, set())
        for tag in (META_CNSET_SEEN, META_CNSET_SEEN_FAI, META_CNSET_READ):
            state[tag].setdefault(guid, set())
        excluded = {tag >> 16 for tag in context.tags}
        only = context.flags & SYNC_ONLY_SPECIFIED_PROPERTIES
        everything = [m for m in context.folder.messages if m.saved and m.container is None]
        kinds = [m for m in everything if (context.flags & SYNC_FAI if m.props.get(PR_ASSOCIATED)
                                           else context.flags & SYNC_NORMAL)]
        scope = [m for m in kinds if context.restriction is None or matches(context.restriction, self.properties(m))]
        if context.extra & SYNC_EXTRA_ORDER_BY_DELIVERY_TIME:  # newest first (3.2.5.9.1.1)
            scope.sort(key=lambda m: m.props.get(PR_MESSAGE_DELIVERY_TIME, m.props.get(PR_LAST_MODIFICATION_TIME, 0)),
                       reverse=True)
        downloaded, read, unread = set(), set(), set()
        for message in scope:
            cn, when, read_cn = self.message_change(store, message)
            fai = bool(message.props.get(PR_ASSOCIATED))
            seen = state[META_CNSET_SEEN_FAI if fai else META_CNSET_SEEN][guid]
            if cn in seen:
                continue
            seen.add(cn)
            downloaded.add(message.mid)
            own = message.props.get(PR_SOURCE_KEY) if not context.flags & SYNC_NO_FOREIGN_IDENTIFIERS else None
            change = message.props.get(PR_CHANGE_KEY, xid(guid, cn))
            stream.marker(INCR_SYNC_CHG)
            stream.prop(PR_SOURCE_KEY, own or xid(guid, globcnt(message.mid)))
            stream.prop(PR_LAST_MODIFICATION_TIME, message.props.get(PR_LAST_MODIFICATION_TIME, when))
            stream.prop(PR_CHANGE_KEY, change)
            stream.prop(PR_PREDECESSOR_CHANGE_LIST,
                        message.props.get(PR_PREDECESSOR_CHANGE_LIST, bytes([len(change)]) + change))
            stream.prop(PR_ASSOCIATED, fai)
            if context.extra & SYNC_EXTRA_EID:
                stream.prop(PR_MID, message.mid)
            if context.extra & SYNC_EXTRA_MESSAGE_SIZE:  # the store keeps no PidTagMessageSize
                raise NotImplementedError("PidTagMessageSize in a message change header")
            if context.extra & SYNC_EXTRA_CN:
                stream.prop(PR_CHANGE_NUMBER, fid(repl, cn))
            stream.marker(INCR_SYNC_MESSAGE)
            props = self.properties(message)
            if only and not (fai and context.flags & SYNC_IGNORE_SPECIFIED_ON_FAI):
                keep = {tag >> 16 for tag in context.tags}
                leave = {tag for tag in props if tag >> 16 not in keep}
                leave |= {t for t in (PR_MESSAGE_RECIPIENTS, PR_MESSAGE_ATTACHMENTS) if t >> 16 not in keep}
            elif only:
                leave = set()
            else:
                leave = {tag for tag in props if tag >> 16 in excluded}
                leave |= {t for t in (PR_MESSAGE_RECIPIENTS, PR_MESSAGE_ATTACHMENTS) if t >> 16 in excluded}
            leave |= {PR_SOURCE_KEY, PR_CHANGE_KEY, PR_PREDECESSOR_CHANGE_LIST, PR_LAST_MODIFICATION_TIME, PR_ASSOCIATED,
                      PR_MID}
            content = Message(message.mid, message.folder, {t: v for t, v in props.items() if t not in leave},
                              message.recipients, attachments=message.attachments)
            stream.message_content(content, leave)
        now = {globcnt(m.mid) for m in scope}
        if not context.flags & SYNC_NO_DELETIONS:
            present = {globcnt(m.mid) for m in kinds}
            gone, out = given - present, set()
            if not context.flags & SYNC_IGNORE_NO_LONGER_IN_SCOPE:
                out = (given & present) - now
            if gone or out:
                stream.marker(INCR_SYNC_DEL)
                if gone:
                    stream.prop(META_IDSET_DELETED, replid_idset({repl: gone}))
                if out:
                    stream.prop(META_IDSET_NO_LONGER_IN_SCOPE, replid_idset({repl: out}))
        for message in scope:
            _cn, _when, read_cn = self.message_change(store, message)
            if message.props.get(PR_ASSOCIATED) or read_cn in state[META_CNSET_READ][guid]:
                continue
            state[META_CNSET_READ][guid].add(read_cn)
            if message.mid not in downloaded:
                (read if message.props.get(PR_MESSAGE_FLAGS, 0) & 0x01 else unread).add(globcnt(message.mid))
        if context.flags & SYNC_READ_STATE and (read or unread):
            stream.marker(INCR_SYNC_READ)
            if read:
                stream.prop(META_IDSET_READ, replid_idset({repl: read}))
            if unread:
                stream.prop(META_IDSET_UNREAD, replid_idset({repl: unread}))
        context.final = {META_IDSET_GIVEN: idset({guid: now}), META_CNSET_SEEN: idset(state[META_CNSET_SEEN]),
                         META_CNSET_SEEN_FAI: idset(state[META_CNSET_SEEN_FAI]),
                         META_CNSET_READ: idset(state[META_CNSET_READ])}
        stream.atoms += state_stream(store.names, context.send_options, self.code_page, context.final).atoms
        stream.marker(INCR_SYNC_END)
        context.download = FastTransferSource(stream, sum(len(a) for a, _ in stream.atoms))
        return context.download

    def rop_86(self, r: In, w: Out, handles: list) -> None:
        """RopTellVersion: LogonId, InputHandleIndex, Version (three 16-bit numbers): the other server's
        version, told to a FastTransfer context (MS-OXCROPS 2.2.12.9). Nothing here depends on it."""
        r.u8()
        index = r.u8()
        r.take(6)
        w.u8(0x86), w.u8(index)
        obj = self.objects.get(handles[index]) if index < len(handles) else None
        w.u32(ecNone if isinstance(obj, (FastTransferSource, FastTransferUpload)) else ecNullObject)

    def rop_47(self, r: In, w: Out, handles: list) -> None:
        """RopSetSpooler: LogonId, InputHandleIndex. The logon becomes a spooler logon (MS-OXOMSG 3.3.5.4)."""
        logon_id, index = r.u8(), r.u8()
        w.u8(0x47), w.u8(index)
        logon = self.logons.get(logon_id)
        if logon is None:
            w.u32(ecNullObject)
            return
        logon.spooler = True
        w.u32(ecNone)

    def rop_6D(self, r: In, w: Out, handles: list) -> None:
        """RopGetTransportFolder (MS-OXCROPS 2.2.7.8): LogonId, InputHandleIndex, a Logon object (MS-OXOMSG
        2.2.5.2.1). Reply: the FolderId of a folder the client can use to keep messages to be sent until it sends
        them with RopTransportSend (MS-OXOMSG 3.3.5.5, 3.2.4.8); ecNullObject when the handle isn't a logon. The
        folder is the store's own, made the first time it is asked for. MS-OXOMSG names no place for it in the
        folder hierarchy, so it is in none: no hierarchy table lists it."""
        r.u8()
        index = r.u8()
        w.u8(0x6D), w.u8(index)
        logon = self.logon(handles, index)
        if logon is None or isinstance(logon.store, PublicStore):
            w.u32(ecNullObject)
            return
        store = logon.store
        if store.__dict__.get("transport_folder") is None:
            store.transport_folder = store.folder("", None)
        w.u32(ecNone), w.u64(store.transport_folder.fid)

    def rop_4A(self, r: In, w: Out, handles: list) -> None:
        """RopTransportSend (MS-OXCROPS 2.2.7.6): LogonId, InputHandleIndex, the message to send (MS-OXOMSG
        2.2.5.4). The server sends it to its recipients, setting the R flag (PR_RESPONSIBILITY) on each it could
        send to (MS-OXOMSG 3.3.5.1.2), as for a RopSubmitMessage without NeedsSpooler. MS-OXOMSG 3.3.5.1.3 lists
        the properties the server sets only for RopSubmitMessage, so none are set here, and the reply has
        NoPropertiesReturned 1 (2.2.5.4.2): none returned. Not a message: ecNotSupported (3.3.5.7)."""
        r.u8()
        index = r.u8()
        w.u8(0x4A), w.u8(index)
        message = self.objects.get(handles[index]) if index < len(handles) else None
        if not isinstance(message, Message):
            w.u32(ecNullObject if message is None else ecNotSupported)
            return
        for recipient in self.server.send(self.mailbox, message.props, message.recipients,
                                          attachments=message.attachments, source=self.store_of(message)):
            recipient[PR_RESPONSIBILITY] = True
        w.u32(ecNone), w.u8(1)

    def rop_57(self, r: In, w: Out, handles: list) -> None:
        """RopUpdateDeferredActionMessages: LogonId, InputHandleIndex, ServerEntryId and ClientEntryId (each
        after its 2-byte size). MS-OXORULE 3.2.5.4: every deferred action message whose
        PidTagDeferredActionMessageOriginalEntryId equals ServerEntryId gets ClientEntryId there instead, and
        PidTagDamBackPatched TRUE.

        The message itself is then removed from the mailbox. MS-OXORULE 3.1.4.3 has the client delete it after
        downloading, but Outlook 97's EMSMDB32 sends this ROP in place of RopDeleteMessages when the message's
        PidTagHasDeferredActionMessages is TRUE (EMSMDB32 0x6C0F52DB), so without this its transport downloads the
        message again at every table notification. What real Exchange does here isn't documented."""
        logon_id, index = r.u8(), r.u8()
        server_entry_id = r.take(r.u16())
        client_entry_id = r.take(r.u16())
        w.u8(0x57), w.u8(index)
        logon = self.logons.get(logon_id)
        if logon is None:
            w.u32(ecNullObject)
            return
        store = logon.store
        daf = store.special[SPECIAL.index("Deferred Action")]
        for dam in daf.messages:
            if dam.props.get(PR_DAM_ORIGINAL_SERVER_ID) == server_entry_id:
                dam.props[PR_DAM_ORIGINAL_SERVER_ID] = client_entry_id
                dam.props[PR_DAM_BACK_PATCHED] = True
                for session in self.server.all_sessions():
                    session.tables_changed(daf)
        if len(server_entry_id) == 21 and server_entry_id[0] == 1:
            _ours, folder_id, message_id, _instance = struct.unpack("<BQQI", server_entry_id)
            folder = store.find_folder(folder_id)
            message = next((m for m in folder.messages if m.mid == message_id), None) if folder else None
            if message is not None:
                folder.messages.remove(message)
                for session in self.server.all_sessions():
                    session.tables_changed(folder)
        w.u32(ecNone)

    def rop_49(self, r: In, w: Out, handles: list) -> None:
        """RopGetAddressTypes: LogonId, InputHandleIndex. Reply: AddressTypeCount, AddressTypeSize and the types
        the server's transport routes (ExchangeServer.address_types), each ending in a null."""
        r.u8()
        index = r.u8()
        types = self.server.address_types()
        data = b"".join(t.encode("ascii") + b"\0" for t in types)
        w.u8(0x49), w.u8(index), w.u32(ecNone), w.u16(len(types)), w.u16(len(data)), w.raw(data)

    def rop_6F(self, r: In, w: Out, handles: list) -> None:
        """RopOptionsData: LogonId, InputHandleIndex, AddressType, WantWin32. Reply: Reserved (1), OptionsInfo and
        HelpFile. MS-OXCROPS calls OptionsInfo opaque, and notes Exchange 2003-2010 don't send it empty. EMSMDB32
        reads it, without checking its size, as the size of the message options and of the recipient options, a
        name at offset 8 and the options from offset 0x12C, read only when a size isn't 0. This server has no
        options for any address type: both sizes are 0. It has no help files either."""
        r.u8()
        index = r.u8()
        r.cstring(), r.u8()
        options = struct.pack("<II", 0, 0)
        w.u8(0x6F), w.u8(index), w.u32(ecNone), w.u8(1), w.u16(len(options)), w.raw(options), w.u16(0)

    def rop_60(self, r: In, w: Out, handles: list) -> None:
        """RopGetPerUserLongTermIds: LogonId, InputHandleIndex, DatabaseGuid. Reply: the long-term IDs of the public
        folders in that database whose per-user read data the server keeps for this user (RopWritePerUserInformation
        records it)."""
        r.u8()
        index = r.u8()
        database = r.take(16)
        ids = list(self.server.per_user.get((self.mailbox.alias, database), {}))
        w.u8(0x60), w.u8(index), w.u32(ecNone), w.u16(len(ids))
        for long_term_id in ids:
            w.raw(long_term_id)

    def rop_43(self, r: In, w: Out, handles: list) -> None:
        """RopLongTermIdFromId: LogonId, InputHandleIndex, ObjectId (a folder's or message's ID: its replica ID, then its
        counter). Reply: its LongTermID, the REPLGUID this logon's store maps the replica ID to, the counter and 2 zero bytes
        (MS-OXCSTOR 3.2.5.8, MS-OXCDATA 2.2.1.3.1). The server doesn't look whether there is such an object. A replica ID the
        store doesn't know is 0x8004010F."""
        r.u8()
        index = r.u8()
        replica, counter = r.u16(), r.take(6)
        w.u8(0x43), w.u8(index)
        logon = self.logon(handles, index)
        if logon is None:
            w.u32(ecNullObject)
            return
        guid = next((g for g, known in logon.store.replicas.items() if known == replica), None)
        if guid is None:
            w.u32(ecNotFound)
            return
        w.u32(ecNone), w.raw(guid + counter + b"\0\0")

    def rop_44(self, r: In, w: Out, handles: list) -> None:
        """RopIdFromLongTermId: LogonId, InputHandleIndex, LongTermId (REPLGUID, GlobalCounter, pad). Reply: the
        Id, the replica ID this logon's store maps the REPLGUID to, then the counter (MS-OXCSTOR 3.2.5.9). A
        REPLGUID the store doesn't know gets the next free replica ID, the same one every time."""
        r.u8()
        index = r.u8()
        guid, counter = r.take(16), r.take(6)
        r.take(2)
        w.u8(0x44), w.u8(index)
        logon = self.logon(handles, index)
        if logon is None:
            w.u32(ecNullObject)
            return
        if guid == bytes(16):
            w.u32(ecInvalidParam)
            return
        replicas = logon.store.replicas
        if guid not in replicas:
            replicas[guid] = max(replicas.values()) + 1
        w.u32(ecNone), w.raw(struct.pack("<H", replicas[guid]) + counter)

    def rop_61(self, r: In, w: Out, handles: list) -> None:
        """RopGetPerUserGuid: LogonId, InputHandleIndex, LongTermId. Reply: the DatabaseGuid of the per-user data
        the server keeps for this user for that public folder (MS-OXCSTOR 3.2.5.11): ecNotFound when it keeps none,
        ecNotSupported on a public folders logon."""
        logon_id, index = r.u8(), r.u8()
        long_term_id = r.take(24)
        w.u8(0x61), w.u8(index)
        logon = self.logons.get(logon_id)
        if logon is None or isinstance(logon.store, PublicStore):
            w.u32(ecNotSupported)
            return
        database = next((db for (alias, db), kept in self.server.per_user.items()
                         if alias == self.mailbox.alias and long_term_id in kept), None)
        if database is None:
            w.u32(ecNotFound)
            return
        w.u32(ecNone), w.raw(database)

    def rop_30(self, r: In, w: Out, handles: list) -> None:
        """RopSetSearchCriteria: LogonId, InputHandleIndex, RestrictionDataSize, the restriction, FolderIdCount,
        the folder IDs, SearchFlags. MS-OXCFOLD 3.2.5.4: "the server can return the RopSetSearchCriteria ROP response
        before the search folder is fully updated"; this server returns it after, and a dynamic search's contents
        are worked out each time its contents table is read, so they follow messages that start or cease to match.
        A static search (STATIC_SEARCH) is populated once, when it is started or restarted, and is not updated
        after that. STOP_SEARCH has no effect on a dynamic search that has finished its first population, which
        here is every one."""
        r.u8()
        index = r.u8()
        raw = r.take(r.u16())
        restriction = Encoded(raw, read_restriction(r.part(raw)), r.code_page) if raw else None
        folder_ids = [r.u64() for _ in range(r.u16())]
        flags = r.u32()
        w.u8(0x30), w.u8(index)
        folder = self.objects.get(handles[index]) if index < len(handles) else None
        if not isinstance(folder, Folder):
            w.u32(ecNullObject)
            return
        old = folder.search
        if flags & 0x01 and old is not None:  # STOP_SEARCH
            w.u32(ecNone)
            return
        folder.search = (restriction if raw or old is None else old[0], folder_ids or (old[1] if old else []), flags)
        folder.static_hits = None
        if flags & 0x00040000:  # STATIC_SEARCH
            folder.static_hits = [m.mid for m in self.search_hits(folder)]
        w.u32(ecNone)

    def rop_31(self, r: In, w: Out, handles: list) -> None:
        """RopGetSearchCriteria: LogonId, InputHandleIndex, UseUnicode, IncludeRestriction, IncludeFolders.
        Reply: the restriction, LogonId, the folder IDs and SearchFlags (SEARCH_COMPLETE once set up)."""
        logon_id, index, _unicode, with_restriction, with_folders = (r.u8() for _ in range(5))
        w.u8(0x31), w.u8(index)
        folder = self.objects.get(handles[index]) if index < len(handles) else None
        if not isinstance(folder, Folder):
            w.u32(ecNullObject)
            return
        restriction, folder_ids, flags = folder.search or (None, [], 0)
        raw = encoded_in(restriction, w.code_page) if restriction is not None and with_restriction else b""
        w.u32(ecNone), w.u16(len(raw)), w.raw(raw), w.u8(logon_id)
        ids = folder_ids if with_folders else []
        w.u16(len(ids))
        for folder_id in ids:
            w.u64(folder_id)
        # SEARCH_COMPLETE, with SEARCH_RECURSIVE and SEARCH_STATIC as the criteria say (MS-OXCFOLD 2.2.1.5.2)
        state = 0
        if folder.search:
            state = 0x1000 | (0x04 if flags & 0x04 else 0) | (0x10000 if folder.static_hits is not None else 0)
        w.u32(state)
