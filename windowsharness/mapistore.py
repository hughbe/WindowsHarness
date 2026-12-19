"""A MAPI message store that keeps its folders and messages: what a store provider (Personal Folders, a
mailbox) gives a client, kept in Python.

The store's contents are StoreData: nodes (folders and messages), each with its properties. A client works
through COM objects made per OpenEntry, as with a real provider: IMsgStore, IMAPIFolder, IMessage, IAttach,
IStream and IMAPITable. A message is transacted: changes made through an IMessage reach the store at
SaveChanges. Tables are live: each query reads the store as it is then, and a table's advise sinks hear of
changes to the rows it shows.

Entry IDs are 24 bytes, as Personal Folders makes them: 4 flag bytes (0), the store's 16-byte record key, and
the node's 4-byte ID. The store's own entry ID is wrapped as MAPI wraps one: 4 flag bytes, MAPI's store-wrap
UID, a version and a flag byte, the provider DLL's name, and the provider's own entry ID.

Notifications (object created, modified, deleted, moved, copied, new mail, and table changes) go to the advise
sinks in the order MAPI would send them. They are queued and delivered when the program next pumps messages or
calls HrDispatchNotifications, as MAPI delivers them through a window of its own on the client's thread.
"""

from __future__ import annotations

import struct
import time
from dataclasses import dataclass, field
from typing import Callable, Dict, List, Optional, Tuple

from .mapi import (INTERFACES, MAPI_E_NO_SUPPORT, MAPI_E_NOT_FOUND, MapiObject, S_OK, call_method, objects, read_prop,
                   read_restriction, write_prop)

# ----- property tags ---------------------------------------------------------------------------------------------
PT_UNSPECIFIED, PT_NULL, PT_I2, PT_LONG, PT_BOOLEAN, PT_ERROR, PT_OBJECT = 0, 1, 2, 3, 0xB, 0xA, 0xD
PT_I8, PT_STRING8, PT_UNICODE, PT_SYSTIME, PT_CLSID, PT_BINARY = 0x14, 0x1E, 0x1F, 0x40, 0x48, 0x102


def tag(pid: int, kind: int) -> int:
    return (pid << 16) | kind


PR_ENTRYID = tag(0x0FFF, PT_BINARY)
PR_OBJECT_TYPE = tag(0x0FFE, PT_LONG)
PR_RECORD_KEY = tag(0x0FF9, PT_BINARY)
PR_STORE_RECORD_KEY = tag(0x0FFA, PT_BINARY)
PR_STORE_ENTRYID = tag(0x0FFB, PT_BINARY)
PR_PARENT_ENTRYID = tag(0x0E09, PT_BINARY)
PR_INSTANCE_KEY = tag(0x0FF6, PT_BINARY)
PR_ACCESS = tag(0x0FF4, PT_LONG)
PR_ACCESS_LEVEL = tag(0x0FF7, PT_LONG)
PR_MAPPING_SIGNATURE = tag(0x0FF8, PT_BINARY)
PR_DISPLAY_NAME = tag(0x3001, PT_STRING8)
PR_COMMENT = tag(0x3004, PT_STRING8)
PR_DEPTH = tag(0x3005, PT_LONG)
PR_CREATION_TIME = tag(0x3007, PT_SYSTIME)
PR_LAST_MODIFICATION_TIME = tag(0x3008, PT_SYSTIME)
PR_SEARCH_KEY = tag(0x300B, PT_BINARY)
PR_CONTENT_COUNT = tag(0x3602, PT_LONG)
PR_CONTENT_UNREAD = tag(0x3603, PT_LONG)
PR_SUBFOLDERS = tag(0x360A, PT_BOOLEAN)
PR_FOLDER_TYPE = tag(0x3601, PT_LONG)
PR_STATUS = tag(0x360B, PT_LONG)
PR_CONTAINER_CLASS = tag(0x3613, PT_STRING8)
PR_ASSOC_CONTENT_COUNT = tag(0x3617, PT_LONG)
PR_CONTAINER_FLAGS = tag(0x3600, PT_LONG)
PR_MESSAGE_CLASS = tag(0x001A, PT_STRING8)
PR_SUBJECT = tag(0x0037, PT_STRING8)
PR_SUBJECT_PREFIX = tag(0x003D, PT_STRING8)
PR_NORMALIZED_SUBJECT = tag(0x0E1D, PT_STRING8)
PR_MESSAGE_FLAGS = tag(0x0E07, PT_LONG)
PR_MESSAGE_SIZE = tag(0x0E08, PT_LONG)
PR_MSG_STATUS = tag(0x0E17, PT_LONG)
PR_HASATTACH = tag(0x0E1B, PT_BOOLEAN)
PR_BODY = tag(0x1000, PT_STRING8)
PR_RTF_COMPRESSED = tag(0x1009, PT_BINARY)
PR_RTF_IN_SYNC = tag(0x0E1F, PT_BOOLEAN)
PR_ATTACH_NUM = tag(0x0E21, PT_LONG)
PR_ATTACH_METHOD = tag(0x3705, PT_LONG)
PR_ATTACH_DATA_BIN = tag(0x3701, PT_BINARY)
PR_ATTACH_DATA_OBJ = tag(0x3701, PT_OBJECT)
PR_ATTACH_SIZE = tag(0x0E20, PT_LONG)
PR_RENDERING_POSITION = tag(0x370B, PT_LONG)
PR_ROWID = tag(0x3000, PT_LONG)
PR_RECIPIENT_TYPE = tag(0x0C15, PT_LONG)
PR_MESSAGE_RECIPIENTS = tag(0x0E12, PT_OBJECT)
PR_MESSAGE_ATTACHMENTS = tag(0x0E13, PT_OBJECT)
PR_CONTAINER_HIERARCHY = tag(0x360E, PT_OBJECT)
PR_CONTAINER_CONTENTS = tag(0x360F, PT_OBJECT)
PR_FOLDER_ASSOCIATED_CONTENTS = tag(0x3610, PT_OBJECT)
PR_STORE_SUPPORT_MASK = tag(0x340D, PT_LONG)
PR_STORE_STATE = tag(0x340E, PT_LONG)
PR_MDB_PROVIDER = tag(0x3414, PT_BINARY)
PR_DEFAULT_STORE = tag(0x3400, PT_BOOLEAN)
PR_PROVIDER_DISPLAY = tag(0x3006, PT_STRING8)
PR_RESOURCE_FLAGS = tag(0x3009, PT_LONG)
PR_RULES_TABLE = 0x3FE1000D  # PT_OBJECT: IExchangeModifyTable
PR_IPM_SUBTREE_ENTRYID = tag(0x35E0, PT_BINARY)
PR_IPM_OUTBOX_ENTRYID = tag(0x35E2, PT_BINARY)
PR_IPM_WASTEBASKET_ENTRYID = tag(0x35E3, PT_BINARY)
PR_IPM_SENTMAIL_ENTRYID = tag(0x35E4, PT_BINARY)
PR_VIEWS_ENTRYID = tag(0x35E5, PT_BINARY)
PR_COMMON_VIEWS_ENTRYID = tag(0x35E6, PT_BINARY)
PR_FINDER_ENTRYID = tag(0x35E7, PT_BINARY)
PR_VALID_FOLDER_MASK = tag(0x35DF, PT_LONG)
PR_IPM_SUBTREE_SEARCH_KEY = tag(0x3304, PT_BINARY)
PR_SENTMAIL_ENTRYID = tag(0x0E0A, PT_BINARY)
PR_DELETE_AFTER_SUBMIT = tag(0x0E01, PT_BOOLEAN)
PR_SUBMIT_FLAGS = tag(0x0E14, PT_LONG)
PR_MESSAGE_DELIVERY_TIME = tag(0x0E06, PT_SYSTIME)
PR_CLIENT_SUBMIT_TIME = tag(0x0039, PT_SYSTIME)

MAPI_STORE, MAPI_FOLDER, MAPI_MESSAGE, MAPI_ATTACH = 1, 3, 5, 7
FOLDER_ROOT, FOLDER_GENERIC, FOLDER_SEARCH = 0, 1, 2
MSGFLAG_READ, MSGFLAG_UNMODIFIED, MSGFLAG_SUBMIT, MSGFLAG_UNSENT, MSGFLAG_HASATTACH = 0x1, 0x2, 0x4, 0x8, 0x10
MSGFLAG_FROMME, MSGFLAG_ASSOCIATED = 0x20, 0x40
MAPI_ACCESS_MODIFY, MAPI_ACCESS_READ, MAPI_ACCESS_DELETE = 0x1, 0x2, 0x4
MAPI_ACCESS_CREATE_HIERARCHY, MAPI_ACCESS_CREATE_CONTENTS, MAPI_ACCESS_CREATE_ASSOCIATED = 0x8, 0x10, 0x20
MAPI_MODIFY, MAPI_ASSOCIATED, MAPI_CREATE, MAPI_DEFERRED_ERRORS = 0x1, 0x40, 0x2, 0x8
OPEN_IF_EXISTS, DEL_FOLDERS, DEL_MESSAGES, DEL_ASSOCIATED = 0x1, 0x4, 0x8, 0x8
CONVENIENT_DEPTH = 0x1
MESSAGE_MOVE, FOLDER_MOVE = 0x1, 0x1
CLEAR_READ_FLAG, SUPPRESS_RECEIPT, GENERATE_RECEIPT_ONLY, CLEAR_NRN_PENDING = 0x4, 0x1, 0x10, 0x40
MAPI_E_NOT_ENOUGH_MEMORY, MAPI_E_INVALID_PARAMETER, MAPI_E_INVALID_ENTRYID = 0x8007000E, 0x80070057, 0x80040107
MAPI_E_COLLISION, MAPI_E_OBJECT_DELETED, MAPI_E_NO_ACCESS, MAPI_E_NOT_IN_QUEUE = (0x80040604, 0x80040108,
                                                                                0x80070005, 0x80040601)
MAPI_E_INTERFACE_NOT_SUPPORTED, MAPI_E_BAD_CHARWIDTH, MAPI_E_HAS_FOLDERS = 0x80004002, 0x80040103, 0x80040609
MAPI_W_PARTIAL_COMPLETION = 0x00040680  # some of the entries asked for were not done
MAPI_E_HAS_MESSAGES, MAPI_E_UNKNOWN_FLAGS, MAPI_E_TOO_COMPLEX, MAPI_E_BUSY = (0x8004060A, 0x80040106,
                                                                             0x80040117, 0x8004010B)
MAPI_E_INVALID_BOOKMARK, MAPI_W_ERRORS_RETURNED, MAPI_E_CALL_FAILED = 0x80040405, 0x00040380, 0x80004005
MAPI_E_UNABLE_TO_COMPLETE = 0x80040400
STG_E_INVALIDFUNCTION, STG_E_ACCESSDENIED = 0x80030001, 0x80030005

STORE_ENTRYID_UNIQUE, STORE_READONLY, STORE_SEARCH_OK, STORE_MODIFY_OK, STORE_CREATE_OK = 0x1, 0x2, 0x4, 0x8, 0x10
STORE_ATTACH_OK, STORE_OLE_OK, STORE_SUBMIT_OK, STORE_NOTIFY_OK, STORE_MV_PROPS_OK = 0x20, 0x40, 0x80, 0x100, 0x200
STORE_CATEGORIZE_OK, STORE_RTF_OK, STORE_RESTRICTION_OK, STORE_SORT_OK = 0x400, 0x800, 0x1000, 0x2000
PERSONAL_FOLDERS_MASK = (STORE_ENTRYID_UNIQUE | STORE_SEARCH_OK | STORE_MODIFY_OK | STORE_CREATE_OK | STORE_ATTACH_OK
                         | STORE_OLE_OK | STORE_NOTIFY_OK | STORE_MV_PROPS_OK | STORE_CATEGORIZE_OK | STORE_RTF_OK
                         | STORE_RESTRICTION_OK | STORE_SORT_OK)

# notification events
fnevCriticalError, fnevNewMail, fnevObjectCreated, fnevObjectDeleted = 0x1, 0x2, 0x4, 0x8
fnevObjectModified, fnevObjectMoved, fnevObjectCopied, fnevSearchComplete, fnevTableModified = (0x10, 0x20, 0x40,
                                                                                               0x80, 0x100)
TABLE_CHANGED, TABLE_ROW_ADDED, TABLE_ROW_DELETED, TABLE_ROW_MODIFIED, TABLE_RELOAD = 1, 3, 4, 5, 9

MUID_STORE_WRAP = bytes.fromhex("38a1bb1005e5101aa1bb08002b2a56c2")
PST_PROVIDER_UID = bytes.fromhex("4e495441f9bfb80100aa0037d96e0000")

IID_IUNKNOWN = bytes(8) + bytes.fromhex("C000000000000046")
IID_ISTREAM = bytes.fromhex("0c00000000000000C000000000000046")
IID_IMESSAGE = bytes.fromhex("0703020000000000C000000000000046")
IID_IMAPITABLE = bytes.fromhex("0103020000000000C000000000000046")

_UNKNOWN = [("QueryInterface", 3), ("AddRef", 1), ("Release", 1)]
INTERFACES.setdefault("IAttach", INTERFACES["IMailUser"])
INTERFACES.setdefault("IStream", _UNKNOWN + [
    ("Read", 4), ("Write", 4), ("Seek", 5), ("SetSize", 3), ("CopyTo", 6), ("Commit", 2), ("Revert", 1),
    ("LockRegion", 6), ("UnlockRegion", 6), ("Stat", 3), ("Clone", 2)])


def filetime_now(emu) -> int:
    """The current time as a FILETIME: the emulated clock if the run set one, else this machine's."""
    fixed = emu.state.get("filetime")
    if fixed is not None:
        return fixed
    return int(time.time() * 10_000_000) + 116444736000000000


# ----- the data -----------------------------------------------------------------------------------------------

@dataclass
class Node:
    nid: int
    kind: str  # "folder", "message", "attach"
    parent: int  # the folder's (or message's, for an attachment) node ID; 0 for the root
    props: Dict[int, object] = field(default_factory=dict)
    folders: List[int] = field(default_factory=list)
    contents: List[int] = field(default_factory=list)
    associated: List[int] = field(default_factory=list)
    recipients: List[Dict[int, object]] = field(default_factory=list)
    attachments: Dict[int, "Node"] = field(default_factory=dict)  # by PR_ATTACH_NUM
    embedded: Optional["Node"] = None  # an attachment's message, for ATTACH_EMBEDDED_MSG
    next_attach: int = 0
    next_rowid: int = 0


@dataclass
class StoreData:
    uid: bytes  # the store's record key (and the provider's UID for its entry IDs)
    name: str
    provider_dll: str = "mspst.dll"
    mdb_provider: bytes = PST_PROVIDER_UID
    path: str = ""
    support_mask: int = PERSONAL_FOLDERS_MASK
    nodes: Dict[int, Node] = field(default_factory=dict)
    root: int = 0
    next_nid: int = 0x21
    props: Dict[int, object] = field(default_factory=dict)  # the store object's own properties
    receive: Dict[str, int] = field(default_factory=dict)  # message class (lower case) → folder node
    outgoing: List[int] = field(default_factory=list)  # submitted messages, in order
    default: bool = True
    resource_flags: int = 0
    server_rules: Optional[List[dict]] = None  # an Exchange mailbox's Inbox rules table (mapi.ExchangeModifyTable)
    add_error: int = 0  # what the server answers a rules table change that adds a row, if it fails

    def entry_id(self, nid: int) -> bytes:
        return b"\0\0\0\0" + self.uid + struct.pack("<I", nid)

    def node_of(self, entry_id: bytes) -> Optional[Node]:
        if len(entry_id) != 24 or entry_id[4:20] != self.uid:
            return None
        return self.nodes.get(struct.unpack_from("<I", entry_id, 20)[0])

    def store_entry_id(self) -> bytes:
        inner = b"\0\0\0\0" + self.mdb_provider + self.uid + self.path.encode("cp1252") + b"\0"
        return b"\0\0\0\0" + MUID_STORE_WRAP + b"\0\0" + self.provider_dll.encode("cp1252") + b"\0" + inner

    def new_node(self, kind: str, parent: int, props: Optional[Dict[int, object]] = None) -> Node:
        nid = self.next_nid
        self.next_nid += 1
        node = Node(nid, kind, parent, dict(props or {}))
        self.nodes[nid] = node
        return node


def stores(emu) -> Dict[bytes, StoreData]:
    """Every store that exists in the run, by record key. Kept outside emu.state, so a snapshot keeps them."""
    return emu.__dict__.setdefault("_mapi_stores", {})


def create_store(emu, name: str, uid: Optional[bytes] = None, **kwargs) -> StoreData:
    """A new store with only its root folder, as a new Personal Folders file has."""
    if uid is None:
        uid = struct.pack("<I", 0x53545245) + struct.pack("<I", len(stores(emu)) + 1) + bytes.fromhex("00aa0037d96e0001")
    data = StoreData(uid, name, **kwargs)
    now = filetime_now(emu)
    root = data.new_node("folder", 0, {PR_DISPLAY_NAME: "", PR_FOLDER_TYPE: FOLDER_ROOT, PR_CREATION_TIME: now,
                                       PR_LAST_MODIFICATION_TIME: now})
    data.root = root.nid
    stores(emu)[uid] = data
    return data


def find_node(emu, entry_id: bytes) -> Tuple[Optional[StoreData], Optional[Node]]:
    for data in stores(emu).values():
        node = data.node_of(entry_id)
        if node is not None:
            return data, node
    return None, None


# ----- property values ---------------------------------------------------------------------------------------------

def get(props: Dict[int, object], wanted: int):
    """A property by tag, with a string given as the type asked for (PT_STRING8 or PT_UNICODE, or as it is kept
    for PT_UNSPECIFIED), as a provider converts. None if it has no value."""
    if wanted in props:
        return props[wanted]
    pid, kind = wanted >> 16, wanted & 0xFFFF
    for t, v in props.items():
        if t >> 16 != pid:
            continue
        have = t & 0xFFFF
        if kind == PT_UNSPECIFIED:
            return v
        if {kind, have} == {PT_STRING8, PT_UNICODE} or {kind, have} == {0x101E, 0x101F}:
            return v
    return None


def actual_tag(props: Dict[int, object], wanted: int) -> int:
    """The tag a value is given back with: the one asked for, or for PT_UNSPECIFIED the one it is kept with."""
    if wanted & 0xFFFF != PT_UNSPECIFIED:
        return wanted
    for t in props:
        if t >> 16 == wanted >> 16:
            return t
    return wanted


def put(props: Dict[int, object], t: int, value) -> None:
    """Set a property, replacing a value kept for the same ID in the other string width."""
    for old in [k for k in props if k >> 16 == t >> 16 and k != t]:
        if {old & 0xFFFF, t & 0xFFFF} <= {PT_STRING8, PT_UNICODE, 0x101E, 0x101F}:
            del props[old]
    props[t] = value


def subject_parts(subject: str) -> Tuple[str, str]:
    """PR_SUBJECT_PREFIX and PR_NORMALIZED_SUBJECT, as MAPI derives them: a prefix is one to three characters
    with no digit or space, a colon and a space ("RE: ", "FW: ")."""
    head, sep, rest = subject.partition(": ")
    if sep and 1 <= len(head) <= 3 and not any(c.isdigit() or c.isspace() for c in head):
        return head + sep, rest
    return "", subject


def _size(props: Dict[int, object]) -> int:
    total = 0
    for v in props.values():
        if isinstance(v, (bytes, bytearray)):
            total += len(v)
        elif isinstance(v, str):
            total += len(v) + 1
        elif isinstance(v, list):
            total += sum(len(x) if isinstance(x, (bytes, str)) else 8 for x in v)
        else:
            total += 8
    return total


# ----- notifications ---------------------------------------------------------------------------------------------

@dataclass
class Sink:
    connection: int
    store: bytes
    entry_id: Optional[bytes]  # None: the whole store
    mask: int
    sink: int  # the program's IMAPIAdviseSink


def _sinks(emu) -> List[Sink]:
    return emu.__dict__.setdefault("_mapi_store_advise", [])


def pending(emu) -> list:
    """Notifications waiting to be delivered: (sink address, NOTIFICATION address)."""
    return emu.__dict__.setdefault("_mapi_pending_notifications", [])


WM_MAPI_NOTIFY = 0x0400  # the message MAPI's notification window is posted (the harness's own number)
NOTIFY_CLASS = "MAPI NOTIFICATIONS"  # the harness's name for MAPI's hidden window class (class names are kept in upper case)


def queue(emu, sink: int, notification: int) -> None:
    """Queue a notification for a sink and make sure MAPI's hidden notification window has a message waiting, so
    the program gets it when it next pumps messages, as MAPI delivers notifications on the client's thread."""
    from . import user32

    pending(emu).append((sink, notification))
    ws = user32.windows(emu)
    hwnd = emu.__dict__.get("_mapi_notify_window", 0)
    if hwnd not in ws or ws[hwnd].cls.name != NOTIFY_CLASS:
        classes = user32._state(emu)["classes"]
        if NOTIFY_CLASS not in classes:
            classes[NOTIFY_CLASS] = user32.WindowClass(NOTIFY_CLASS, 0, 0, python_proc=_notify_proc)
        hwnd = user32.create_window(emu, 0, emu.alloc_bytes(NOTIFY_CLASS.encode() + b"\0"), 0, 0x80000000, 0, 0, 0, 0,
                                    0, 0, 0, 0)  # WS_POPUP, never shown
        emu.__dict__["_mapi_notify_window"] = hwnd
    if not any(m[0] == hwnd and m[1] == WM_MAPI_NOTIFY for m in user32._state(emu)["queue"]):
        user32.PostMessageA(emu, hwnd, WM_MAPI_NOTIFY, 0, 0)


def _notify_proc(emu, win, msg, wparam, lparam):
    from . import user32

    if msg == WM_MAPI_NOTIFY:
        deliver(emu)
        return 0
    return user32.default_proc(emu, win.hwnd, msg, wparam, lparam)


def deliver(emu) -> int:
    """Deliver what is queued, oldest first, as MAPI's notification window does. Returns how many were sent."""
    sent = 0
    while pending(emu):
        sink, notification = pending(emu).pop(0)
        emu.call(emu.u32(emu.u32(sink) + 12), sink, 1, notification)  # IMAPIAdviseSink::OnNotify
        sent += 1
    return sent


def _object_notification(emu, event: int, data: StoreData, node: Node, old: Optional[Node] = None) -> int:
    """A NOTIFICATION (64 bytes on x86) with an OBJECT_NOTIFICATION: entry ID, object type, parent, old entry ID
    and old parent (moves and copies), and no property tags."""
    eid = data.entry_id(node.nid)
    parent = data.entry_id(node.parent) if node.parent else b""
    kind = MAPI_FOLDER if node.kind == "folder" else MAPI_MESSAGE
    old_eid = data.entry_id(old.nid) if old else b""
    old_parent = data.entry_id(old.parent) if old and old.parent else b""

    def blob(b):
        return (len(b), emu.alloc_bytes(b) if b else 0)

    n = emu.alloc(64)
    emu.write(n, struct.pack("<II", event, 0) + struct.pack("<2II2I2I2II", *blob(eid), kind, *blob(parent),
                                                            *blob(old_eid), *blob(old_parent), 0))
    return n


def notify(emu, data: StoreData, event: int, node: Node, old: Optional[Node] = None) -> None:
    targets = {data.entry_id(node.nid)}
    if node.parent:
        targets.add(data.entry_id(node.parent))
    for s in list(_sinks(emu)):
        if s.store != data.uid or not s.mask & event:
            continue
        if s.entry_id is not None and s.entry_id not in targets:
            continue
        queue(emu, s.sink, _object_notification(emu, event, data, node, old))
    for table in list(_live_tables(emu)):
        table.changed(emu, data, node)


def notify_new_mail(emu, data: StoreData, node: Node) -> None:
    for s in list(_sinks(emu)):
        if s.store != data.uid or not s.mask & fnevNewMail:
            continue
        if s.entry_id is not None and s.entry_id not in (data.entry_id(node.parent),):
            continue
        eid, parent = data.entry_id(node.nid), data.entry_id(node.parent)
        cls = str(get(node.props, PR_MESSAGE_CLASS) or "IPM.Note").encode("cp1252") + b"\0"
        n = emu.alloc(64)
        emu.write(n, struct.pack("<II", fnevNewMail, 0) + struct.pack(
            "<7I", len(eid), emu.alloc_bytes(eid), len(parent), emu.alloc_bytes(parent), 0, emu.alloc_bytes(cls),
            int(get(node.props, PR_MESSAGE_FLAGS) or 0)) + bytes(28))
        queue(emu, s.sink, n)



def default_store(emu) -> Optional[StoreData]:
    for data in stores(emu).values():
        if data.default:
            return data
    return None


PR_DISPLAY_TO, PR_DISPLAY_CC, PR_DISPLAY_BCC = tag(0x0E04, PT_STRING8), tag(0x0E03, PT_STRING8), tag(0x0E02, PT_STRING8)


def display_lines(props: Dict[int, object], recipients) -> None:
    """PR_DISPLAY_TO, PR_DISPLAY_CC and PR_DISPLAY_BCC, which a store sets on a message it saves: "a list of the
    primary recipient display names, separated by semicolons" (MS-OXOMSG 2.2.1.7-2.2.1.9), for each
    PR_RECIPIENT_TYPE. Personal Folders (MSPST32.DLL, run on real MAPI) joins them with "; " and sets "" when there
    are none of a type."""
    for kind, display in ((1, PR_DISPLAY_TO), (2, PR_DISPLAY_CC), (3, PR_DISPLAY_BCC)):
        names = [str(get(r, PR_DISPLAY_NAME) or "") for r in recipients if get(r, PR_RECIPIENT_TYPE) == kind]
        put(props, display, "; ".join(names))


def sync_saved(old: Dict[int, object], props: Dict[int, object], recipients) -> None:
    """What the Exchange server's store (exstore.saved) sets on a message it saves: the display lines
    (`display_lines`), and the plain text and the RTF in step. MS-OXCMSG 3.2.4.1 has the server convert "whatever body
    property it has for the message into the requested format" and calls the conversion implementation-dependent;
    PidTagRtfInSync is TRUE when the RTF "has been synchronized with" PidTagBody (2.2.1.58.5). This model converts
    when the message is saved, so every later read and restriction sees both: when PR_RTF_COMPRESSED is new or
    changed and PR_RTF_IN_SYNC isn't set, PR_BODY becomes the RTF's text (rtf.to_text); when only PR_BODY is new or
    changed, the RTF is that text as the CD's RICHED20.DLL writes it (rtf.from_text), in the font a Rich Edit control
    starts with, as no document gives the server a font. Either sets
    PR_RTF_IN_SYNC. Personal Folders does neither (MSPST32.DLL keeps a message
    saved with only one of the two as it is), so mapistore's own store sets only the display lines."""
    from . import rtf, rtfcomp

    display_lines(props, recipients)
    packed, body = get(props, PR_RTF_COMPRESSED), get(props, PR_BODY)
    rtf_changed = packed is not None and packed != get(old, PR_RTF_COMPRESSED)
    if rtf_changed and not get(props, PR_RTF_IN_SYNC):
        try:
            text = rtf.to_text(rtfcomp.decompress(bytes(packed)))
        except (rtfcomp.RtfError, IndexError):
            return
        put(props, PR_BODY, text.replace(b"\r", b"\r\n").decode("cp1252"))
        props[PR_RTF_IN_SYNC] = 1
    elif not rtf_changed and isinstance(body, str) and body != get(old, PR_BODY):
        text = body.encode("cp1252", "replace").replace(b"\r\n", b"\r")
        put(props, PR_RTF_COMPRESSED, rtfcomp.compress(rtf.from_text(text)))
        props[PR_RTF_IN_SYNC] = 1


def receive_message(emu, props: Dict[int, object], recipients=(), data: Optional[StoreData] = None) -> Node:
    """A message arrives, as the spooler delivers one: it is saved, unread, in the store's receive folder for its
    class (fnevObjectCreated), then the store is told of new mail (fnevNewMail). The program hears of both when it
    next pumps messages. `data` is the default store when not given."""
    data = data or default_store(emu)
    props = dict(props)
    props.setdefault(PR_MESSAGE_CLASS, "IPM.Note")
    nid = None
    cls = str(props[PR_MESSAGE_CLASS]).lower()
    while nid is None:
        nid = data.receive.get(cls)
        if not cls:
            break
        cls = cls.rsplit(".", 1)[0] if "." in cls else ""
    if nid is None:
        raise ValueError("the store has no receive folder")
    now = filetime_now(emu)
    for t, v in ((PR_MESSAGE_FLAGS, 0), (PR_MESSAGE_DELIVERY_TIME, now), (PR_CLIENT_SUBMIT_TIME, now),
                 (PR_CREATION_TIME, now), (PR_LAST_MODIFICATION_TIME, now)):
        props.setdefault(t, v)
    subject = get(props, PR_SUBJECT)
    if isinstance(subject, str):
        prefix, normalized = subject_parts(subject)
        put(props, PR_SUBJECT_PREFIX, prefix)
        put(props, PR_NORMALIZED_SUBJECT, normalized)
    display_lines(props, recipients)
    node = data.new_node("message", nid, props)
    node.props.setdefault(PR_SEARCH_KEY, data.uid[:8] + struct.pack("<II", node.nid, 0))
    node.recipients = [{**r, PR_ROWID: i} for i, r in enumerate(recipients)]
    node.next_rowid = len(node.recipients)
    data.nodes[nid].contents.append(node.nid)
    notify(emu, data, fnevObjectCreated, node)
    notify_new_mail(emu, data, node)
    return node

# ----- tables -----------------------------------------------------------------------------------------------------

def _live_tables(emu) -> list:
    return emu.__dict__.setdefault("_mapi_live_tables", [])


def _compare(a, b) -> int:
    if a is None and b is None:
        return 0
    if a is None:
        return -1
    if b is None:
        return 1
    if isinstance(a, str) and isinstance(b, str):
        a, b = a.lower(), b.lower()
    try:
        return (a > b) - (a < b)
    except TypeError:
        return 0


def evaluate(row: Dict[int, object], r) -> bool:
    """Whether a row matches a restriction (read_restriction's form), comparing as a store does: strings ignore
    case unless the restriction asks otherwise, a missing property matches nothing but NOT and EXIST's opposite."""
    kind = r[0]
    if kind == "AND":
        return all(evaluate(row, x) for x in r[1])
    if kind == "OR":
        return any(evaluate(row, x) for x in r[1])
    if kind == "NOT":
        return not evaluate(row, r[1])
    if kind == "EXIST":
        return get(row, r[1]) is not None
    if kind == "PROPERTY":
        _, relop, t, value = r
        have = get(row, t)
        if have is None:
            return False
        c = _compare(have, value)
        return {0: c < 0, 1: c <= 0, 2: c > 0, 3: c >= 0, 4: c == 0, 5: c != 0}.get(relop, False)
    if kind == "COMPAREPROPS":
        _, relop, t1, t2 = r
        a, b = get(row, t1), get(row, t2)
        if a is None or b is None:
            return False
        c = _compare(a, b)
        return {0: c < 0, 1: c <= 0, 2: c > 0, 3: c >= 0, 4: c == 0, 5: c != 0}.get(relop, False)
    if kind == "CONTENT":
        _, fuzzy, t, value = r
        have = get(row, t)
        if have is None:
            return False
        if isinstance(have, list):
            return any(evaluate({t: h}, r) for h in have)
        if isinstance(have, str) and isinstance(value, str):
            if fuzzy & 0x30000:  # FL_IGNORECASE, FL_IGNORENONSPACE
                have, value = have.lower(), value.lower()
        level = fuzzy & 0xFFFF
        if level == 0:
            return have == value
        if level == 1:
            return value in have
        if level == 2:
            return have[:len(value)] == value
        return False
    if kind == "BITMASK":
        _, rel, t, mask = r
        have = get(row, t) or 0
        return bool(int(have) & mask) == (rel == 1)
    if kind == "SIZE":
        _, relop, t, size = r
        have = get(row, t)
        if have is None:
            return False
        n = len(have) if isinstance(have, (bytes, str)) else 4
        c = (n > size) - (n < size)
        return {0: c < 0, 1: c <= 0, 2: c > 0, 3: c >= 0, 4: c == 0, 5: c != 0}.get(relop, False)
    if kind == "SUBRESTRICTION":
        _, sub_tag, sub = r
        rows = row.get(sub_tag) or []
        return any(evaluate(x, sub) for x in rows)
    if kind == "COMMENT":
        return evaluate(row, r[1]) if r[1] else True
    return False


class LiveTable(MapiObject):
    """An IMAPITable over rows a function gives each time the table is read. Columns, restriction, sort order,
    position and bookmarks are the table's own; advise sinks hear TABLE_CHANGED when the rows change."""

    interface = "IMAPITable"

    def __init__(self, emu, source: Callable[[], List[Dict[int, object]]], default_columns: List[int],
                 watches: Optional[Tuple[bytes, int]] = None):
        super().__init__(emu)
        self.source = source
        self.columns = list(default_columns)
        self.restriction = None
        self.sort: List[Tuple[int, int]] = []
        self.position = 0
        self.bookmarks: Dict[int, int] = {}
        self.sinks: List[Tuple[int, int, int]] = []
        self.watches = watches  # (store uid, node) whose children this table shows
        _live_tables(emu).append(self)

    def rows(self) -> List[Dict[int, object]]:
        out = self.source()
        if self.restriction is not None:
            out = [r for r in out if evaluate(r, self.restriction)]
        for t, order in reversed(self.sort):
            out.sort(key=lambda r: _SortKey(get(r, t)), reverse=bool(order & 1))  # TABLE_SORT_DESCEND
        return out

    def changed(self, emu, data: StoreData, node: Node) -> None:
        if self.watches is None or not self.sinks:
            return
        uid, parent = self.watches
        if data.uid != uid or (node.parent != parent and node.nid != parent):
            return
        for connection, mask, sink in self.sinks:
            if mask & fnevTableModified:
                n = emu.alloc(64)
                emu.write(n, struct.pack("<II", fnevTableModified, 0) + struct.pack("<II", TABLE_CHANGED, 0)
                          + bytes(48))
                queue(emu, sink, n)

    def Advise(self, emu, mask, p_sink, p_connection):
        connection = new_connection(emu)
        self.sinks.append((connection, mask, p_sink))
        _add_ref(emu, p_sink)
        emu.put_u32(p_connection, connection)
        return S_OK

    def Unadvise(self, emu, connection):
        gone = [s for s in self.sinks if s[0] == connection]
        if not gone:
            return MAPI_E_NOT_FOUND
        self.sinks = [s for s in self.sinks if s[0] != connection]
        unadvise(emu, gone[0][2])
        return S_OK

    def GetStatus(self, emu, p_status, p_type):
        emu.put_u32(p_status, 0)  # TBLSTAT_COMPLETE
        emu.put_u32(p_type, 1)  # TBLTYPE_DYNAMIC
        return S_OK

    def SetColumns(self, emu, p_tags, flags):
        n = emu.u32(p_tags)
        self.columns = list(struct.unpack(f"<{n}I", emu.read(p_tags + 4, 4 * n)))
        return S_OK

    def QueryColumns(self, emu, flags, p_out):
        cols = self.columns
        if flags & 1:  # TBL_ALL_COLUMNS
            seen = []
            for r in self.source():
                for t in r:
                    if t not in seen:
                        seen.append(t)
            cols = seen
        array = emu.alloc(4 + 4 * len(cols))
        emu.write(array, struct.pack(f"<I{len(cols)}I", len(cols), *cols))
        emu.put_u32(p_out, array)
        return S_OK

    def GetRowCount(self, emu, flags, p_count):
        emu.put_u32(p_count, len(self.rows()))
        return S_OK

    def _origin(self, bookmark: int) -> Optional[int]:
        if bookmark == 0:
            return 0
        if bookmark == 1:
            return self.position
        if bookmark == 2:
            return len(self.rows())
        return self.bookmarks.get(bookmark)

    def SeekRow(self, emu, bookmark, count, p_sought):
        start = self._origin(bookmark)
        if start is None:
            return MAPI_E_INVALID_BOOKMARK
        count = count - (1 << 32) if count & 0x80000000 else count
        total = len(self.rows())
        new = max(0, min(total, start + count))
        if p_sought:
            emu.put_u32(p_sought, (new - start) & 0xFFFFFFFF)
        self.position = new
        return S_OK

    def SeekRowApprox(self, emu, numerator, denominator):
        total = len(self.rows())
        self.position = total if not denominator or numerator >= denominator else total * numerator // denominator
        return S_OK

    def QueryPosition(self, emu, p_row, p_num, p_den):
        total = len(self.rows())
        emu.put_u32(p_row, self.position)
        emu.put_u32(p_num, self.position)
        emu.put_u32(p_den, total)
        return S_OK

    def FindRow(self, emu, p_restriction, bookmark, flags):
        r = read_restriction(emu, p_restriction)
        start = self._origin(bookmark)
        if start is None:
            return MAPI_E_INVALID_BOOKMARK
        rows = self.rows()
        order = range(start - 1, -1, -1) if flags & 1 else range(start, len(rows))  # DIR_BACKWARD
        for i in order:
            if evaluate(rows[i], r):
                self.position = i
                return S_OK
        return MAPI_E_NOT_FOUND

    def Restrict(self, emu, p_restriction, flags):
        self.restriction = read_restriction(emu, p_restriction) if p_restriction else None
        self.position = 0
        return S_OK

    def CreateBookmark(self, emu, p_out):
        mark = 3 + len(self.bookmarks)
        self.bookmarks[mark] = self.position
        emu.put_u32(p_out, mark)
        return S_OK

    def FreeBookmark(self, emu, bookmark):
        self.bookmarks.pop(bookmark, None)
        return S_OK

    def SortTable(self, emu, p_sort, flags):
        count, categories, expanded = struct.unpack("<III", emu.read(p_sort, 12))
        self.sort = [struct.unpack("<II", emu.read(p_sort + 12 + 8 * i, 8)) for i in range(count)]
        self.position = 0
        return S_OK

    def QuerySortOrder(self, emu, p_out):
        block = emu.alloc(12 + 8 * len(self.sort))
        emu.write(block, struct.pack("<III", len(self.sort), 0, 0)
                  + b"".join(struct.pack("<II", t, o) for t, o in self.sort))
        emu.put_u32(p_out, block)
        return S_OK

    def QueryRows(self, emu, count, flags, p_rows):
        count = count - (1 << 32) if count & 0x80000000 else count
        rows = self.rows()
        if count >= 0:
            chosen = rows[self.position:self.position + count]
            if not flags & 1:  # TBL_NOADVANCE
                self.position += len(chosen)
        else:
            begin = max(0, self.position + count)
            chosen = rows[begin:self.position]
            if not flags & 1:
                self.position = begin
        emu.put_u32(p_rows, write_rowset(emu, chosen, self.columns))
        return S_OK

    def Abort(self, emu):
        return S_OK

    def WaitForCompletion(self, emu, flags, timeout, p_status):
        if p_status:
            emu.put_u32(p_status, 0)
        return S_OK

    def ExpandRow(self, emu, *args):
        return MAPI_E_NO_SUPPORT

    def CollapseRow(self, emu, *args):
        return MAPI_E_NO_SUPPORT

    def GetCollapseState(self, emu, *args):
        return MAPI_E_NO_SUPPORT

    def SetCollapseState(self, emu, *args):
        return MAPI_E_NO_SUPPORT


class _SortKey:
    """Orders values as a table sorts them: a missing value first, strings ignoring case."""

    def __init__(self, v):
        self.v = v

    def __lt__(self, other):
        return _compare(self.v, other.v) < 0


def write_rowset(emu, rows: List[Dict[int, object]], columns: List[int]) -> int:
    rowset = emu.alloc(4 + 12 * len(rows))
    emu.put_u32(rowset, len(rows))
    for i, row in enumerate(rows):
        props = emu.alloc(16 * max(len(columns), 1))
        for j, t in enumerate(columns):
            value = get(row, t)
            if value is None:
                write_prop(emu, props + 16 * j, (t & 0xFFFF0000) | PT_ERROR, MAPI_E_NOT_FOUND)
            else:
                try:
                    write_prop(emu, props + 16 * j, actual_tag(row, t), value)
                except ValueError:
                    write_prop(emu, props + 16 * j, (t & 0xFFFF0000) | PT_ERROR, MAPI_E_NO_SUPPORT)
        emu.write(rowset + 4 + 12 * i, struct.pack("<III", 0, len(columns), props))
    return rowset


def _add_ref(emu, obj: int) -> None:
    if obj:
        emu.call(emu.u32(emu.u32(obj) + 4), obj)


def _release(emu, obj: int) -> None:
    if obj:
        emu.call(emu.u32(emu.u32(obj) + 8), obj)


def new_connection(emu) -> int:
    """A connection number for Advise: nonzero and never given twice in the run, as MAPI's are."""
    emu.__dict__["_mapi_connections"] = emu.__dict__.get("_mapi_connections", 0) + 1
    return emu.__dict__["_mapi_connections"]


def unadvise(emu, sink: int) -> None:
    """A sink that is no longer advised gets no notification still queued for it, and is released."""
    pending(emu)[:] = [p for p in pending(emu) if p[0] != sink]
    _release(emu, sink)


# ----- property objects ------------------------------------------------------------------------------------------

def _write_props(emu, props: Dict[int, object], wanted: Optional[List[int]], p_count, p_values) -> int:
    tags = wanted if wanted is not None else list(props)
    array = emu.alloc(16 * max(len(tags), 1))
    missing = False
    for i, t in enumerate(tags):
        value = get(props, t)
        if value is None:
            missing = True
            write_prop(emu, array + 16 * i, (t & 0xFFFF0000) | PT_ERROR, MAPI_E_NOT_FOUND)
            continue
        try:
            write_prop(emu, array + 16 * i, actual_tag(props, t), value)
        except ValueError:
            missing = True
            write_prop(emu, array + 16 * i, (t & 0xFFFF0000) | PT_ERROR, MAPI_E_NO_SUPPORT)
    emu.put_u32(p_count, len(tags))
    emu.put_u32(p_values, array)
    return MAPI_W_ERRORS_RETURNED if missing else S_OK


def _tag_list(emu, p_tags) -> Optional[List[int]]:
    if not p_tags:
        return None
    n = emu.u32(p_tags)
    return list(struct.unpack(f"<{n}I", emu.read(p_tags + 4, 4 * n)))


class PropObject(MapiObject):
    """IMAPIProp over a dict of properties (`view()`), with computed ones added by `computed()`."""

    read_only_ids = {0x0FFF, 0x0FFE, 0x0FF9, 0x0FFA, 0x0FFB, 0x0E09, 0x0FF6, 0x0FF4, 0x0FF7, 0x3602, 0x3603, 0x360A,
                     0x3617, 0x0E08, 0x0E1B}

    def view(self) -> Dict[int, object]:
        raise NotImplementedError

    def computed(self) -> Dict[int, object]:
        return {}

    def all_props(self) -> Dict[int, object]:
        props = dict(self.view())
        props.update(self.computed())
        return props

    def _find(self, t):
        return get(self.all_props(), t)

    def GetProps(self, emu, p_tags, flags, p_count, p_values):
        return _write_props(emu, self.all_props(), _tag_list(emu, p_tags), p_count, p_values)

    def GetPropList(self, emu, flags, p_out):
        tags = list(self.all_props())
        array = emu.alloc(4 + 4 * len(tags))
        emu.write(array, struct.pack(f"<I{len(tags)}I", len(tags), *tags))
        emu.put_u32(p_out, array)
        return S_OK

    def SetProps(self, emu, count, p_values, p_problems):
        props = self.view()
        problems = []
        for i in range(count):
            try:
                t, value = read_prop(emu, p_values + 16 * i)
            except ValueError:
                problems.append((i, emu.u32(p_values + 16 * i), MAPI_E_NO_SUPPORT))
                continue
            if t & 0xFFFF == PT_ERROR:
                continue
            if t >> 16 in self.read_only_ids:
                problems.append((i, t, MAPI_E_NO_ACCESS))
                continue
            put(props, t, value)
            self.after_set(t, value)
        if p_problems:
            emu.put_u32(p_problems, _problem_array(emu, problems) if problems else 0)
        self.touched()
        return S_OK

    def after_set(self, t, value) -> None:
        pass

    def touched(self) -> None:
        pass

    def DeleteProps(self, emu, p_tags, p_problems):
        props = self.view()
        for t in _tag_list(emu, p_tags) or []:
            for k in [k for k in props if k >> 16 == t >> 16]:
                del props[k]
        if p_problems:
            emu.put_u32(p_problems, 0)
        self.touched()
        return S_OK

    def GetLastError(self, emu, hr, flags, p_error):
        emu.put_u32(p_error, 0)
        return S_OK

    def SaveChanges(self, emu, flags):
        return S_OK

    def GetIDsFromNames(self, emu, count, p_names, flags, p_out):
        from .mapi import MapiObject as Base
        return Base.GetIDsFromNames(self, emu, count, p_names, flags, p_out)

    def GetNamesFromIDs(self, emu, p_tags, p_guid, flags, p_count, p_out):
        """The names of named properties (IDs 0x8000 and up), as GetIDsFromNames gave them out."""
        from .winapi import lstrlenW  # noqa: F401

        names = emu.__dict__.setdefault("_named_props", {})
        by_id = {v: k for k, v in names.items()}
        tags = _tag_list(emu, emu.u32(p_tags)) if p_tags and emu.u32(p_tags) else \
            [(i << 16) for i in sorted(by_id)]
        array = emu.alloc(4 * max(len(tags), 1))
        for i, t in enumerate(tags):
            key = by_id.get(t >> 16)
            if key is None:
                emu.put_u32(array + 4 * i, 0)
                continue
            guid, kind, value = key
            p_guid_copy = emu.alloc_bytes(guid or bytes(16))
            entry = emu.alloc(12)
            if kind == 0:
                emu.write(entry, struct.pack("<III", p_guid_copy, 0, value))
            else:
                emu.write(entry, struct.pack("<III", p_guid_copy, 1,
                                             emu.alloc_bytes(value.encode("utf-16-le") + b"\0\0")))
            emu.put_u32(array + 4 * i, entry)
        emu.put_u32(p_count, len(tags))
        emu.put_u32(p_out, array)
        return S_OK

    def CopyTo(self, emu, count_iid, p_iids, p_exclude, ui_param, progress, p_iid, p_dest, flags, p_problems):
        exclude = set(t >> 16 for t in (_tag_list(emu, p_exclude) or []))
        props = {t: v for t, v in self.all_props().items() if t >> 16 not in exclude
                 and t >> 16 not in self.read_only_ids}
        return self._copy_into(emu, props, p_dest, p_problems)

    def CopyProps(self, emu, p_tags, ui_param, progress, p_iid, p_dest, flags, p_problems):
        wanted = _tag_list(emu, p_tags) or []
        all_props = self.all_props()
        props = {}
        for t in wanted:
            v = get(all_props, t)
            if v is not None:
                props[actual_tag(all_props, t)] = v
        return self._copy_into(emu, props, p_dest, p_problems)

    def _copy_into(self, emu, props, p_dest, p_problems):
        dest = objects(emu).get(p_dest)
        if isinstance(dest, PropObject):
            view = dest.view()
            for t, v in props.items():
                put(view, t, v)
            dest.touched()
        else:  # the program's own object: SetProps through its vtable
            array = emu.alloc(16 * max(len(props), 1))
            n = 0
            for t, v in props.items():
                try:
                    write_prop(emu, array + 16 * n, t, v)
                    n += 1
                except ValueError:
                    pass
            emu.call(emu.u32(emu.u32(p_dest) + 4 * 7), p_dest, n, array, 0)  # IMAPIProp::SetProps
        if p_problems:
            emu.put_u32(p_problems, 0)
        return S_OK

    def OpenProperty(self, emu, t, p_iid, options, flags, p_out):
        iid = emu.read(p_iid, 16) if p_iid else b""
        if iid == IID_ISTREAM or t & 0xFFFF in (PT_BINARY, PT_STRING8, PT_UNICODE):
            if iid and iid != IID_ISTREAM:
                emu.put_u32(p_out, 0)
                return MAPI_E_INTERFACE_NOT_SUPPORTED
            props = self.view()
            value = get(self.all_props(), t)
            if value is None and not flags & MAPI_CREATE:
                emu.put_u32(p_out, 0)
                return MAPI_E_NOT_FOUND
            stream = Stream(emu, self, t, b"" if (flags & MAPI_CREATE and options & 2) or value is None
                            else _stream_bytes(t, value), bool(flags & MAPI_MODIFY))
            props  # the stream writes back through this object
            emu.put_u32(p_out, stream.address)
            return S_OK
        emu.put_u32(p_out, 0)
        return MAPI_E_NO_SUPPORT


def _problem_array(emu, problems) -> int:
    block = emu.alloc(4 + 12 * len(problems))
    emu.put_u32(block, len(problems))
    for i, (index, t, scode) in enumerate(problems):
        emu.write(block + 4 + 12 * i, struct.pack("<III", index, t, scode))
    return block


def _stream_bytes(t: int, value) -> bytes:
    kind = t & 0xFFFF
    if kind == PT_UNICODE:
        return str(value).encode("utf-16-le")
    if kind == PT_STRING8 or isinstance(value, str):
        return str(value).encode("cp1252", "replace")
    return bytes(value)


def _stream_value(t: int, data: bytes):
    kind = t & 0xFFFF
    if kind == PT_UNICODE:
        return data.decode("utf-16-le", "replace").split("\0", 1)[0]
    if kind == PT_STRING8:
        return data.decode("cp1252", "replace").split("\0", 1)[0]
    return bytes(data)


class Stream(MapiObject):
    """IStream over a property's bytes; with MAPI_MODIFY, Commit (and the last Release) writes them back."""

    interface = "IStream"

    def __init__(self, emu, owner: Optional[PropObject], t: int, data: bytes, writable: bool):
        super().__init__(emu)
        self.owner, self.tag, self.data, self.pos, self.writable = owner, t, bytearray(data), 0, writable
        self.dirty = False

    def Read(self, emu, p_buf, count, p_read):
        chunk = bytes(self.data[self.pos:self.pos + count])
        emu.write(p_buf, chunk)
        self.pos += len(chunk)
        if p_read:
            emu.put_u32(p_read, len(chunk))
        return S_OK

    def Write(self, emu, p_buf, count, p_written):
        if not self.writable:
            return STG_E_ACCESSDENIED
        chunk = emu.read(p_buf, count)
        end = self.pos + len(chunk)
        if end > len(self.data):
            self.data.extend(bytes(end - len(self.data)))
        self.data[self.pos:end] = chunk
        self.pos = end
        self.dirty = True
        if p_written:
            emu.put_u32(p_written, len(chunk))
        return S_OK

    def Seek(self, emu, low, high, origin, p_new):
        move = low | (high << 32)
        move = move - (1 << 64) if move & (1 << 63) else move
        base = {0: 0, 1: self.pos, 2: len(self.data)}.get(origin)
        if base is None:
            return STG_E_INVALIDFUNCTION
        self.pos = max(0, base + move)
        if p_new:
            emu.write(p_new, struct.pack("<Q", self.pos))
        return S_OK

    def SetSize(self, emu, low, high):
        size = low | (high << 32)
        if size < len(self.data):
            del self.data[size:]
        else:
            self.data.extend(bytes(size - len(self.data)))
        self.dirty = True
        return S_OK

    def CopyTo(self, emu, p_dest, low, high, p_read, p_written):
        count = low | (high << 32)
        chunk = bytes(self.data[self.pos:self.pos + count])
        self.pos += len(chunk)
        block = emu.alloc_bytes(chunk) if chunk else emu.alloc(1)
        written = emu.alloc(4)
        call_method(emu, p_dest, "IStream", "Write", block, len(chunk), written)
        if p_read:
            emu.write(p_read, struct.pack("<Q", len(chunk)))
        if p_written:
            emu.write(p_written, struct.pack("<Q", emu.u32(written)))
        return S_OK

    def Commit(self, emu, flags):
        if self.dirty and self.owner is not None:
            put(self.owner.view(), self.tag, _stream_value(self.tag, bytes(self.data)))
            self.owner.touched()
            self.dirty = False
        return S_OK

    def Revert(self, emu):
        return S_OK

    def LockRegion(self, emu, *args):
        return STG_E_INVALIDFUNCTION

    def UnlockRegion(self, emu, *args):
        return STG_E_INVALIDFUNCTION

    def Stat(self, emu, p_stat, flags):
        emu.write(p_stat, bytes(72))
        emu.put_u32(p_stat + 4, 2)  # STGTY_STREAM
        emu.write(p_stat + 8, struct.pack("<Q", len(self.data)))
        return S_OK

    def Clone(self, emu, p_out):
        other = Stream(emu, self.owner, self.tag, bytes(self.data), self.writable)
        other.pos = self.pos
        emu.put_u32(p_out, other.address)
        return S_OK

    def Release(self, emu):
        self.refs -= 1
        if self.refs <= 0:
            self.Commit(emu, 0)
        return max(self.refs, 0)


# ----- the store, its folders and messages ----------------------------------------------------------------------------

class StoreObject(PropObject):
    interface = "IMsgStore"

    def __init__(self, emu, data: StoreData):
        super().__init__(emu)
        self.data = data

    def view(self):
        return self.data.props

    def computed(self):
        d = self.data
        out = {PR_ENTRYID: d.store_entry_id(), PR_STORE_ENTRYID: d.store_entry_id(), PR_RECORD_KEY: d.uid,
               PR_STORE_RECORD_KEY: d.uid, PR_MAPPING_SIGNATURE: d.uid, PR_OBJECT_TYPE: MAPI_STORE,
               PR_DISPLAY_NAME: d.name, PR_MDB_PROVIDER: d.mdb_provider, PR_STORE_SUPPORT_MASK: d.support_mask,
               PR_STORE_STATE: 0, PR_DEFAULT_STORE: int(d.default), PR_INSTANCE_KEY: d.uid,
               PR_RESOURCE_FLAGS: d.resource_flags}
        mask = 0
        for t, bit in ((PR_IPM_SUBTREE_ENTRYID, 0x1), (PR_IPM_OUTBOX_ENTRYID, 0x4),
                       (PR_IPM_WASTEBASKET_ENTRYID, 0x8), (PR_IPM_SENTMAIL_ENTRYID, 0x10),
                       (PR_VIEWS_ENTRYID, 0x20), (PR_COMMON_VIEWS_ENTRYID, 0x40), (PR_FINDER_ENTRYID, 0x80)):
            if t in d.props and find_node(self.emu, d.props[t])[1] is not None:
                mask |= bit
        if d.receive:
            mask |= 0x2  # FOLDER_IPM_INBOX_VALID
        out[PR_VALID_FOLDER_MASK] = mask
        return out

    def Advise(self, emu, size, p_entry_id, mask, p_sink, p_connection):
        entry_id = emu.read(p_entry_id, size) if size and p_entry_id else None
        if entry_id == self.data.store_entry_id():
            entry_id = None  # the store itself: every object in it
        connection = new_connection(emu)
        _sinks(emu).append(Sink(connection, self.data.uid, entry_id, mask, p_sink))
        _add_ref(emu, p_sink)
        emu.put_u32(p_connection, connection)
        return S_OK

    def Unadvise(self, emu, connection):
        sinks = _sinks(emu)
        gone = [s for s in sinks if s.connection == connection and s.store == self.data.uid]
        if not gone:
            return MAPI_E_NOT_FOUND
        sinks.remove(gone[0])
        unadvise(emu, gone[0].sink)
        return S_OK

    def CompareEntryIDs(self, emu, size_a, p_a, size_b, p_b, flags, p_result):
        a = emu.read(p_a, size_a) if size_a else b""
        b = emu.read(p_b, size_b) if size_b else b""
        emu.put_u32(p_result, int(a == b))
        return S_OK

    def OpenEntry(self, emu, size, p_entry_id, p_iid, flags, p_type, p_out):
        entry_id = emu.read(p_entry_id, size) if size and p_entry_id else b""
        if not entry_id:
            node = self.data.nodes[self.data.root]
        elif entry_id == self.data.store_entry_id():
            self.refs += 1
            if p_type:
                emu.put_u32(p_type, MAPI_STORE)
            emu.put_u32(p_out, self.address)
            return S_OK
        else:
            node = self.data.node_of(entry_id)
        if node is None:
            emu.put_u32(p_out, 0)
            return MAPI_E_NOT_FOUND if len(entry_id) == 24 else MAPI_E_INVALID_ENTRYID
        obj = open_node(emu, self.data, node, bool(flags & MAPI_MODIFY))
        if p_type:
            emu.put_u32(p_type, MAPI_FOLDER if node.kind == "folder" else MAPI_MESSAGE)
        emu.put_u32(p_out, obj.address)
        return S_OK

    def SetReceiveFolder(self, emu, p_class, flags, size, p_entry_id):
        cls = emu.cstr(p_class).decode("cp1252").lower() if p_class else ""
        if not size:
            self.data.receive.pop(cls, None)
            return S_OK
        node = self.data.node_of(emu.read(p_entry_id, size))
        if node is None:
            return MAPI_E_NOT_FOUND
        self.data.receive[cls] = node.nid
        return S_OK

    def _receive_for(self, cls: str) -> Tuple[Optional[int], str]:
        cls = cls.lower()
        while True:
            if cls in self.data.receive:
                return self.data.receive[cls], cls
            if not cls:
                return None, ""
            cls = cls.rsplit(".", 1)[0] if "." in cls else ""

    def GetReceiveFolder(self, emu, p_class, flags, p_size, p_entry_id, p_explicit):
        cls = emu.cstr(p_class).decode("cp1252") if p_class else ""
        nid, explicit = self._receive_for(cls)
        eid = self.data.entry_id(nid) if nid else b""
        emu.put_u32(p_size, len(eid))
        emu.put_u32(p_entry_id, emu.alloc_bytes(eid) if eid else 0)
        if p_explicit:
            emu.put_u32(p_explicit, emu.alloc_bytes(explicit.encode("cp1252") + b"\0"))
        return S_OK

    def GetReceiveFolderTable(self, emu, flags, p_out):
        def rows():
            return [{PR_ENTRYID: self.data.entry_id(nid), PR_MESSAGE_CLASS: cls, PR_RECORD_KEY: self.data.uid,
                     PR_INSTANCE_KEY: struct.pack("<I", i + 1)}
                    for i, (cls, nid) in enumerate(self.data.receive.items())]
        emu.put_u32(p_out, LiveTable(emu, rows, [PR_ENTRYID, PR_MESSAGE_CLASS, PR_RECORD_KEY]).address)
        return S_OK

    def StoreLogoff(self, emu, p_flags):
        return S_OK

    def AbortSubmit(self, emu, size, p_entry_id, flags):
        node = self.data.node_of(emu.read(p_entry_id, size))
        if node is None or node.nid not in self.data.outgoing:
            return MAPI_E_NOT_IN_QUEUE
        self.data.outgoing.remove(node.nid)
        node.props[PR_MESSAGE_FLAGS] = int(node.props.get(PR_MESSAGE_FLAGS, 0)) & ~MSGFLAG_SUBMIT
        return S_OK

    def GetOutgoingQueue(self, emu, flags, p_out):
        def rows():
            return [message_row(self.data, self.data.nodes[nid]) for nid in self.data.outgoing
                    if nid in self.data.nodes]
        emu.put_u32(p_out, LiveTable(emu, rows, [PR_ENTRYID, PR_SUBMIT_FLAGS]).address)
        return S_OK

    def SetLockState(self, emu, p_message, state):
        return S_OK

    def FinishedMsg(self, emu, flags, size, p_entry_id):
        node = self.data.node_of(emu.read(p_entry_id, size))
        if node is None:
            return MAPI_E_NOT_FOUND
        if node.nid in self.data.outgoing:
            self.data.outgoing.remove(node.nid)
        return S_OK

    def NotifyNewMail(self, emu, p_notification):
        return S_OK


def open_node(emu, data: StoreData, node: Node, writable: bool):
    if node.kind == "folder":
        return FolderObject(emu, data, node)
    return MessageObject(emu, data, node, writable)


def folder_row(data: StoreData, node: Node, depth: int = 0) -> Dict[int, object]:
    row = dict(node.props)
    row.update(folder_computed(data, node))
    row[PR_DEPTH] = depth
    return row


def folder_computed(data: StoreData, node: Node) -> Dict[int, object]:
    unread = sum(1 for nid in node.contents
                 if nid in data.nodes and not int(data.nodes[nid].props.get(PR_MESSAGE_FLAGS, 0)) & MSGFLAG_READ)
    return {PR_ENTRYID: data.entry_id(node.nid), PR_RECORD_KEY: data.entry_id(node.nid)[4:],
            PR_INSTANCE_KEY: struct.pack("<I", node.nid), PR_PARENT_ENTRYID: data.entry_id(node.parent or node.nid),
            PR_STORE_ENTRYID: data.store_entry_id(), PR_STORE_RECORD_KEY: data.uid, PR_MAPPING_SIGNATURE: data.uid,
            PR_OBJECT_TYPE: MAPI_FOLDER, PR_CONTENT_COUNT: len(node.contents), PR_CONTENT_UNREAD: unread,
            PR_ASSOC_CONTENT_COUNT: len(node.associated), PR_SUBFOLDERS: int(bool(node.folders)),
            PR_FOLDER_TYPE: int(node.props.get(PR_FOLDER_TYPE, FOLDER_GENERIC)),
            PR_ACCESS: (MAPI_ACCESS_MODIFY | MAPI_ACCESS_READ | MAPI_ACCESS_DELETE | MAPI_ACCESS_CREATE_HIERARCHY
                        | MAPI_ACCESS_CREATE_CONTENTS | MAPI_ACCESS_CREATE_ASSOCIATED),
            PR_ACCESS_LEVEL: 1, PR_STATUS: int(node.props.get(PR_STATUS, 0))}


def message_computed(data: StoreData, node: Node) -> Dict[int, object]:
    flags = int(node.props.get(PR_MESSAGE_FLAGS, MSGFLAG_UNSENT | MSGFLAG_READ))
    if node.attachments:
        flags |= MSGFLAG_HASATTACH
    else:
        flags &= ~MSGFLAG_HASATTACH
    out = {PR_ENTRYID: data.entry_id(node.nid), PR_RECORD_KEY: data.entry_id(node.nid)[4:],
           PR_INSTANCE_KEY: struct.pack("<I", node.nid), PR_PARENT_ENTRYID: data.entry_id(node.parent),
           PR_STORE_ENTRYID: data.store_entry_id(), PR_STORE_RECORD_KEY: data.uid, PR_MAPPING_SIGNATURE: data.uid,
           PR_OBJECT_TYPE: MAPI_MESSAGE, PR_MESSAGE_FLAGS: flags, PR_HASATTACH: int(bool(node.attachments)),
           PR_MESSAGE_SIZE: _size(node.props), PR_ACCESS: MAPI_ACCESS_MODIFY | MAPI_ACCESS_READ | MAPI_ACCESS_DELETE,
           PR_ACCESS_LEVEL: 1, PR_MSG_STATUS: int(node.props.get(PR_MSG_STATUS, 0))}
    return out


def message_row(data: StoreData, node: Node) -> Dict[int, object]:
    row = dict(node.props)
    row.update(message_computed(data, node))
    row[PR_DEPTH] = 0
    return row


class FolderObject(PropObject):
    interface = "IMAPIFolder"

    def __init__(self, emu, data: StoreData, node: Node):
        super().__init__(emu)
        self.data, self.node = data, node

    def view(self):
        return self.node.props

    def computed(self):
        return folder_computed(self.data, self.node)

    def touched(self):
        self.node.props[PR_LAST_MODIFICATION_TIME] = filetime_now(self.emu)
        notify(self.emu, self.data, fnevObjectModified, self.node)

    def _alive(self) -> bool:
        return self.node.nid in self.data.nodes

    def GetContentsTable(self, emu, flags, p_out):
        data, node = self.data, self.node
        associated = bool(flags & MAPI_ASSOCIATED)

        def rows():
            ids = node.associated if associated else node.contents
            return [message_row(data, data.nodes[nid]) for nid in ids if nid in data.nodes]

        columns = [PR_ENTRYID, PR_INSTANCE_KEY, PR_DISPLAY_NAME, PR_SUBJECT, PR_MESSAGE_CLASS, PR_MESSAGE_FLAGS,
                   PR_MESSAGE_SIZE, PR_LAST_MODIFICATION_TIME]
        emu.put_u32(p_out, LiveTable(emu, rows, columns, (data.uid, node.nid)).address)
        return S_OK

    def GetHierarchyTable(self, emu, flags, p_out):
        data, node = self.data, self.node
        deep = not flags & CONVENIENT_DEPTH

        def rows():
            out = []

            def walk(n: Node, depth: int):
                for nid in n.folders:
                    child = data.nodes.get(nid)
                    if child is None:
                        continue
                    out.append(folder_row(data, child, depth))
                    if not deep:
                        walk(child, depth + 1)

            walk(node, 0)
            return out

        columns = [PR_ENTRYID, PR_INSTANCE_KEY, PR_DISPLAY_NAME, PR_CONTENT_COUNT, PR_CONTENT_UNREAD, PR_SUBFOLDERS,
                   PR_DEPTH, PR_OBJECT_TYPE, PR_CONTAINER_CLASS]
        emu.put_u32(p_out, LiveTable(emu, rows, columns, (data.uid, node.nid)).address)
        return S_OK

    def OpenProperty(self, emu, t, p_iid, options, flags, p_out):
        if t == PR_CONTAINER_CONTENTS:
            return self.GetContentsTable(emu, 0, p_out)
        if t == PR_FOLDER_ASSOCIATED_CONTENTS:
            return self.GetContentsTable(emu, MAPI_ASSOCIATED, p_out)
        if t == PR_CONTAINER_HIERARCHY:
            return self.GetHierarchyTable(emu, 0, p_out)
        if t == PR_RULES_TABLE and self.data.server_rules is not None and self.node.nid == self.data.receive.get("ipm"):
            from .mapi import ExchangeModifyTable  # the server's rules for the mailbox's Inbox

            emu.put_u32(p_out, ExchangeModifyTable(emu, self.data).address)
            return S_OK
        return super().OpenProperty(emu, t, p_iid, options, flags, p_out)

    def OpenEntry(self, emu, size, p_entry_id, p_iid, flags, p_type, p_out):
        return StoreObject(emu, self.data).OpenEntry(emu, size, p_entry_id, p_iid, flags, p_type, p_out)

    def CreateMessage(self, emu, p_iid, flags, p_out):
        node = Node(0, "message", self.node.nid)
        now = filetime_now(emu)
        node.props.update({PR_MESSAGE_FLAGS: MSGFLAG_UNSENT | MSGFLAG_READ, PR_CREATION_TIME: now,
                           PR_LAST_MODIFICATION_TIME: now})
        if flags & MAPI_ASSOCIATED:
            node.props[PR_MESSAGE_FLAGS] |= MSGFLAG_ASSOCIATED
        message = MessageObject(emu, self.data, node, True, new=True, associated=bool(flags & MAPI_ASSOCIATED))
        emu.put_u32(p_out, message.address)
        return S_OK

    def _entry_list(self, emu, p_list) -> List[bytes]:
        count, p_values = struct.unpack("<II", emu.read(p_list, 8))
        out = []
        for i in range(count):
            size, p = struct.unpack("<II", emu.read(p_values + 8 * i, 8))
            out.append(emu.read(p, size) if size else b"")
        return out

    def _dest_folder(self, emu, p_dest) -> Optional[Tuple[StoreData, Node]]:
        dest = objects(emu).get(p_dest)
        if isinstance(dest, FolderObject):
            return dest.data, dest.node
        return None

    def CopyMessages(self, emu, p_list, p_iid, p_dest, ui_param, progress, flags):
        target = self._dest_folder(emu, p_dest)
        if target is None:
            return MAPI_E_NO_SUPPORT
        tdata, tnode = target
        missing = False
        for eid in self._entry_list(emu, p_list):
            node = self._child_message(eid)
            if node is None:
                missing = True
                continue
            if flags & MESSAGE_MOVE and tdata is self.data:
                self._unlink(node)
                old = Node(node.nid, node.kind, node.parent)
                node.parent = tnode.nid
                (tnode.associated if node.props.get(PR_MESSAGE_FLAGS, 0) & MSGFLAG_ASSOCIATED
                 else tnode.contents).append(node.nid)
                notify(emu, self.data, fnevObjectMoved, node, old)
            else:
                copy = copy_message(tdata, node, tnode.nid)
                notify(emu, tdata, fnevObjectCopied, copy, node)
                if flags & MESSAGE_MOVE:
                    self._unlink(node)
                    self.data.nodes.pop(node.nid, None)
                    notify(emu, self.data, fnevObjectDeleted, node)
        return MAPI_W_PARTIAL_COMPLETION if missing else S_OK

    def _child_message(self, entry_id: bytes) -> Optional[Node]:
        """The message with this entry ID if it is in this folder: a folder copies, moves and deletes only its own
        messages, and reports the rest as not done."""
        node = self.data.node_of(entry_id)
        if node is None or node.kind != "message" or node.parent != self.node.nid:
            return None
        return node

    def _unlink(self, node: Node):
        parent = self.data.nodes.get(node.parent)
        if parent is None:
            return
        for lst in (parent.contents, parent.associated, parent.folders):
            if node.nid in lst:
                lst.remove(node.nid)

    def DeleteMessages(self, emu, p_list, ui_param, progress, flags):
        missing = False
        for eid in self._entry_list(emu, p_list):
            node = self._child_message(eid)
            if node is None:
                missing = True
                continue
            self._unlink(node)
            self.data.nodes.pop(node.nid, None)
            if node.nid in self.data.outgoing:
                self.data.outgoing.remove(node.nid)
            notify(emu, self.data, fnevObjectDeleted, node)
        return MAPI_W_PARTIAL_COMPLETION if missing else S_OK

    def CreateFolder(self, emu, kind, p_name, p_comment, p_iid, flags, p_out):
        unicode = bool(flags & 0x80000000)
        name = _text(emu, p_name, unicode)
        comment = _text(emu, p_comment, unicode) if p_comment else None
        for nid in self.node.folders:
            child = self.data.nodes.get(nid)
            if child is not None and str(get(child.props, PR_DISPLAY_NAME) or "").lower() == name.lower():
                if flags & OPEN_IF_EXISTS:
                    emu.put_u32(p_out, FolderObject(emu, self.data, child).address)
                    return S_OK
                emu.put_u32(p_out, 0)
                return MAPI_E_COLLISION
        now = filetime_now(emu)
        props = {PR_DISPLAY_NAME: name, PR_FOLDER_TYPE: kind or FOLDER_GENERIC, PR_CREATION_TIME: now,
                 PR_LAST_MODIFICATION_TIME: now}
        if comment:
            props[PR_COMMENT] = comment
        child = self.data.new_node("folder", self.node.nid, props)
        self.node.folders.append(child.nid)
        notify(emu, self.data, fnevObjectCreated, child)
        emu.put_u32(p_out, FolderObject(emu, self.data, child).address)
        return S_OK

    def CopyFolder(self, emu, size, p_entry_id, p_iid, p_dest, p_name, ui_param, progress, flags):
        node = self.data.node_of(emu.read(p_entry_id, size))
        target = self._dest_folder(emu, p_dest)
        if node is None or target is None:
            return MAPI_E_NOT_FOUND
        tdata, tnode = target
        new_name = _text(emu, p_name, bool(flags & 0x80000000)) if p_name else None
        if flags & FOLDER_MOVE and tdata is self.data:
            self._unlink(node)
            old = Node(node.nid, node.kind, node.parent)
            node.parent = tnode.nid
            tnode.folders.append(node.nid)
            if new_name:
                put(node.props, PR_DISPLAY_NAME, new_name)
            notify(emu, self.data, fnevObjectMoved, node, old)
            return S_OK
        copy = copy_folder(tdata, self.data, node, tnode.nid, bool(flags & 0x10))  # COPY_SUBFOLDERS
        if new_name:
            put(copy.props, PR_DISPLAY_NAME, new_name)
        notify(emu, tdata, fnevObjectCopied, copy, node)
        return S_OK

    def DeleteFolder(self, emu, size, p_entry_id, ui_param, progress, flags):
        node = self.data.node_of(emu.read(p_entry_id, size))
        if node is None or node.kind != "folder" or node.nid == self.data.root:
            return MAPI_E_NOT_FOUND
        if node.folders and not flags & DEL_FOLDERS:
            return MAPI_E_HAS_FOLDERS
        if (node.contents or node.associated) and not flags & DEL_MESSAGES:
            return MAPI_E_HAS_MESSAGES

        def drop(n: Node):
            for nid in n.folders + n.contents + n.associated:
                child = self.data.nodes.pop(nid, None)
                if child is not None:
                    drop(child)

        drop(node)
        self._unlink(node)
        self.data.nodes.pop(node.nid, None)
        notify(emu, self.data, fnevObjectDeleted, node)
        return S_OK

    def SetReadFlags(self, emu, p_list, ui_param, progress, flags):
        ids = self._entry_list(emu, p_list) if p_list else [self.data.entry_id(n) for n in self.node.contents]
        for eid in ids:
            node = self.data.node_of(eid)
            if node is None:
                continue
            current = int(node.props.get(PR_MESSAGE_FLAGS, 0))
            node.props[PR_MESSAGE_FLAGS] = current & ~MSGFLAG_READ if flags & CLEAR_READ_FLAG \
                else current | MSGFLAG_READ
            notify(emu, self.data, fnevObjectModified, node)
        return S_OK

    def GetMessageStatus(self, emu, size, p_entry_id, flags, p_status):
        node = self.data.node_of(emu.read(p_entry_id, size))
        if node is None:
            return MAPI_E_NOT_FOUND
        emu.put_u32(p_status, int(node.props.get(PR_MSG_STATUS, 0)))
        return S_OK

    def SetMessageStatus(self, emu, size, p_entry_id, new, mask, p_old):
        node = self.data.node_of(emu.read(p_entry_id, size))
        if node is None:
            return MAPI_E_NOT_FOUND
        old = int(node.props.get(PR_MSG_STATUS, 0))
        if p_old:
            emu.put_u32(p_old, old)
        node.props[PR_MSG_STATUS] = (old & ~mask) | (new & mask)
        return S_OK

    def SaveContentsSort(self, emu, p_sort, flags):
        return S_OK

    def EmptyFolder(self, emu, ui_param, progress, flags):
        for nid in list(self.node.contents) + (list(self.node.associated) if flags & DEL_ASSOCIATED else []):
            node = self.data.nodes.pop(nid, None)
            if node is not None:
                self._unlink(node)
                notify(emu, self.data, fnevObjectDeleted, node)
        for nid in list(self.node.folders):
            node = self.data.nodes.get(nid)
            if node is not None:
                eid = emu.alloc_bytes(self.data.entry_id(nid))
                self.DeleteFolder(emu, 24, eid, 0, 0, DEL_FOLDERS | DEL_MESSAGES)
        return S_OK

    def SetSearchCriteria(self, emu, *args):
        return MAPI_E_NO_SUPPORT

    def GetSearchCriteria(self, emu, *args):
        return MAPI_E_NOT_FOUND


def _text(emu, p, unicode: bool) -> str:
    if not p:
        return ""
    if unicode:
        out = bytearray()
        while True:
            ch = emu.read(p + len(out), 2)
            if ch == b"\0\0":
                return out.decode("utf-16-le", "replace")
            out += ch
    return emu.cstr(p).decode("cp1252", "replace")


def _clone(node: Node, nid: int, parent: int) -> Node:
    copy = Node(nid, node.kind, parent, dict(node.props))
    copy.recipients = [dict(r) for r in node.recipients]
    copy.next_attach = node.next_attach
    copy.next_rowid = node.next_rowid
    for num, att in node.attachments.items():
        a = Node(0, "attach", nid, dict(att.props))
        if att.embedded is not None:
            a.embedded = _clone(att.embedded, 0, 0)
        copy.attachments[num] = a
    return copy


def copy_message(data: StoreData, node: Node, parent: int) -> Node:
    nid = data.next_nid
    data.next_nid += 1
    copy = _clone(node, nid, parent)
    data.nodes[nid] = copy
    folder = data.nodes[parent]
    (folder.associated if int(copy.props.get(PR_MESSAGE_FLAGS, 0)) & MSGFLAG_ASSOCIATED else folder.contents).append(nid)
    return copy


def copy_folder(data: StoreData, source: StoreData, node: Node, parent: int, subfolders: bool) -> Node:
    copy = data.new_node("folder", parent, dict(node.props))
    data.nodes[parent].folders.append(copy.nid)
    for nid in node.contents + node.associated:
        child = source.nodes.get(nid)
        if child is not None:
            copy_message(data, child, copy.nid)
    if subfolders:
        for nid in node.folders:
            child = source.nodes.get(nid)
            if child is not None:
                copy_folder(data, source, child, copy.nid, True)
    return copy


class MessageObject(PropObject):
    """An open message: its properties, recipients and attachments are a working copy until SaveChanges."""

    interface = "IMessage"

    def __init__(self, emu, data: StoreData, node: Node, writable: bool, new: bool = False,
                 associated: bool = False, embedded_in: Optional["AttachObject"] = None):
        super().__init__(emu)
        self.data, self.node, self.writable, self.new = data, node, writable, new
        self.associated = associated
        self.embedded_in = embedded_in
        self.work = _clone(node, node.nid, node.parent)
        self.saved = not new

    def view(self):
        return self.work.props

    def computed(self):
        if self.embedded_in is not None or self.new and not self.node.nid:
            flags = int(self.work.props.get(PR_MESSAGE_FLAGS, MSGFLAG_UNSENT | MSGFLAG_READ))
            out = {PR_OBJECT_TYPE: MAPI_MESSAGE, PR_MESSAGE_FLAGS: flags, PR_HASATTACH: int(bool(self.work.attachments)),
                   PR_MESSAGE_SIZE: _size(self.work.props), PR_STORE_ENTRYID: self.data.store_entry_id(),
                   PR_STORE_RECORD_KEY: self.data.uid, PR_MAPPING_SIGNATURE: self.data.uid,
                   PR_ACCESS: MAPI_ACCESS_MODIFY | MAPI_ACCESS_READ | MAPI_ACCESS_DELETE, PR_ACCESS_LEVEL: 1}
            if self.work.parent:
                out[PR_PARENT_ENTRYID] = self.data.entry_id(self.work.parent)
            return out
        return message_computed(self.data, self.work)

    def CopyTo(self, emu, count_iid, p_iids, p_exclude, ui_param, progress, p_iid, p_dest, flags, p_problems):
        """A message's properties, and with them its recipients and attachments unless PR_MESSAGE_RECIPIENTS or
        PR_MESSAGE_ATTACHMENTS is excluded: they replace the destination's."""
        hr = super().CopyTo(emu, count_iid, p_iids, p_exclude, ui_param, progress, p_iid, p_dest, flags, p_problems)
        exclude = set(t >> 16 for t in (_tag_list(emu, p_exclude) or []))
        dest = objects(emu).get(p_dest)
        if hr == S_OK and isinstance(dest, MessageObject):
            source = _clone(self.work, dest.work.nid, dest.work.parent)
            if PR_MESSAGE_RECIPIENTS >> 16 not in exclude:
                dest.work.recipients, dest.work.next_rowid = source.recipients, source.next_rowid
            if PR_MESSAGE_ATTACHMENTS >> 16 not in exclude:
                dest.work.attachments, dest.work.next_attach = source.attachments, source.next_attach
        return hr

    def after_set(self, t, value):
        if t >> 16 == PR_SUBJECT >> 16 and isinstance(value, str):
            prefix, normalized = subject_parts(value)
            put(self.work.props, PR_SUBJECT_PREFIX, prefix)
            put(self.work.props, PR_NORMALIZED_SUBJECT, normalized)

    def _display_lines(self) -> None:
        display_lines(self.work.props, self.work.recipients)

    def SaveChanges(self, emu, flags):
        if not self.writable:
            return MAPI_E_NO_ACCESS
        self.work.props[PR_LAST_MODIFICATION_TIME] = filetime_now(emu)
        self._display_lines()
        if self.embedded_in is not None:
            self.embedded_in.work.embedded = _clone(self.work, 0, 0)
            return S_OK
        if self.new and not self.node.nid:
            node = self.data.new_node("message", self.work.parent)
            self.node = node
            self.work.nid = node.nid
            if PR_SEARCH_KEY not in self.work.props:
                self.work.props[PR_SEARCH_KEY] = self.data.uid[:8] + struct.pack("<II", node.nid, 0)
            folder = self.data.nodes.get(self.work.parent)
            if folder is not None:
                (folder.associated if self.associated else folder.contents).append(node.nid)
            created = True
        else:
            created = False
        saved = _clone(self.work, self.node.nid, self.node.parent)
        self.node.props, self.node.recipients = saved.props, saved.recipients
        self.node.attachments, self.node.next_attach, self.node.next_rowid = (saved.attachments, saved.next_attach,
                                                                            saved.next_rowid)
        self.saved = True
        notify(emu, self.data, fnevObjectCreated if created else fnevObjectModified, self.node)
        return S_OK

    # recipients
    def GetRecipientTable(self, emu, flags, p_out):
        work = self.work

        def rows():
            return [{**r, PR_INSTANCE_KEY: struct.pack("<I", int(r.get(PR_ROWID, i))),
                     PR_ROWID: int(r.get(PR_ROWID, i))} for i, r in enumerate(work.recipients)]

        columns = [PR_ROWID, PR_DISPLAY_NAME, tag(0x3003, PT_STRING8), tag(0x3002, PT_STRING8), PR_RECIPIENT_TYPE,
                   PR_ENTRYID]
        emu.put_u32(p_out, LiveTable(emu, rows, columns).address)
        return S_OK

    def ModifyRecipients(self, emu, flags, p_list):
        from .mapi import read_adrlist

        rows = read_adrlist(emu, p_list) or []
        MODRECIP_ADD, MODRECIP_MODIFY, MODRECIP_REMOVE = 0x2, 0x4, 0x8
        if flags == 0:  # replace them all
            self.work.recipients = []
            self.work.next_rowid = 0
        for row in rows:
            if flags & (MODRECIP_MODIFY | MODRECIP_REMOVE):
                rowid = row.get(PR_ROWID)
                index = next((i for i, r in enumerate(self.work.recipients) if r.get(PR_ROWID) == rowid), None)
                if index is None:
                    continue
                if flags & MODRECIP_REMOVE:
                    del self.work.recipients[index]
                else:
                    self.work.recipients[index] = dict(row)
                continue
            row = dict(row)
            row[PR_ROWID] = self.work.next_rowid
            self.work.next_rowid += 1
            self.work.recipients.append(row)
        return S_OK

    # attachments
    def GetAttachmentTable(self, emu, flags, p_out):
        work = self.work

        def rows():
            return [dict(a.props, **{PR_ATTACH_NUM: num, PR_INSTANCE_KEY: struct.pack("<I", num), PR_ROWID: num})
                    for num, a in sorted(work.attachments.items())]

        emu.put_u32(p_out, LiveTable(emu, rows, [PR_ATTACH_NUM, PR_INSTANCE_KEY, PR_RENDERING_POSITION,
                                                 tag(0x3704, PT_STRING8), PR_ATTACH_METHOD]).address)
        return S_OK

    def OpenAttach(self, emu, num, p_iid, flags, p_out):
        attach = self.work.attachments.get(num)
        if attach is None:
            emu.put_u32(p_out, 0)
            return MAPI_E_NOT_FOUND
        emu.put_u32(p_out, AttachObject(emu, self, num, attach).address)
        return S_OK

    def CreateAttach(self, emu, p_iid, flags, p_num, p_out):
        num = self.work.next_attach
        self.work.next_attach += 1
        attach = Node(0, "attach", 0, {PR_ATTACH_NUM: num, PR_RENDERING_POSITION: 0xFFFFFFFF})
        emu.put_u32(p_num, num)
        emu.put_u32(p_out, AttachObject(emu, self, num, attach, new=True).address)
        return S_OK

    def DeleteAttach(self, emu, num, ui_param, progress, flags):
        if self.work.attachments.pop(num, None) is None:
            return MAPI_E_NOT_FOUND
        return S_OK

    def SubmitMessage(self, emu, flags):
        self.work.props[PR_MESSAGE_FLAGS] = int(self.work.props.get(PR_MESSAGE_FLAGS, 0)) | MSGFLAG_SUBMIT
        self.work.props[PR_CLIENT_SUBMIT_TIME] = filetime_now(emu)
        hr = self.SaveChanges(emu, 0)
        if hr == S_OK and self.node.nid not in self.data.outgoing:
            self.data.outgoing.append(self.node.nid)
        emu.events.append(("IMessage::SubmitMessage", get(self.node.props, PR_SUBJECT)))
        return hr

    def SetReadFlag(self, emu, flags):
        current = int(self.work.props.get(PR_MESSAGE_FLAGS, 0))
        new = current & ~MSGFLAG_READ if flags & CLEAR_READ_FLAG else current | MSGFLAG_READ
        self.work.props[PR_MESSAGE_FLAGS] = new
        if self.node.nid and self.node.nid in self.data.nodes:
            self.node.props[PR_MESSAGE_FLAGS] = new
            notify(emu, self.data, fnevObjectModified, self.node)
        return S_OK

    def OpenProperty(self, emu, t, p_iid, options, flags, p_out):
        if t == PR_MESSAGE_RECIPIENTS:
            return self.GetRecipientTable(emu, 0, p_out)
        if t == PR_MESSAGE_ATTACHMENTS:
            return self.GetAttachmentTable(emu, 0, p_out)
        return super().OpenProperty(emu, t, p_iid, options, flags, p_out)


class AttachObject(PropObject):
    interface = "IAttach"

    def __init__(self, emu, message: MessageObject, num: int, node: Node, new: bool = False):
        super().__init__(emu)
        self.message, self.num, self.work, self.new = message, num, _clone(node, 0, 0), new
        if node.embedded is not None:
            self.work.embedded = _clone(node.embedded, 0, 0)

    def view(self):
        return self.work.props

    def computed(self):
        data = self.work.props.get(PR_ATTACH_DATA_BIN)
        return {PR_ATTACH_NUM: self.num, PR_OBJECT_TYPE: MAPI_ATTACH,
                PR_ATTACH_SIZE: _size(self.work.props) + (len(data) if isinstance(data, bytes) else 0)}

    def SaveChanges(self, emu, flags):
        saved = Node(0, "attach", 0, dict(self.work.props))
        saved.embedded = _clone(self.work.embedded, 0, 0) if self.work.embedded is not None else None
        self.message.work.attachments[self.num] = saved
        return S_OK

    def OpenProperty(self, emu, t, p_iid, options, flags, p_out):
        if t == PR_ATTACH_DATA_OBJ:
            embedded = self.work.embedded
            if embedded is None:
                if not flags & MAPI_CREATE:
                    emu.put_u32(p_out, 0)
                    return MAPI_E_NOT_FOUND
                embedded = Node(0, "message", 0, {PR_MESSAGE_FLAGS: MSGFLAG_UNSENT | MSGFLAG_READ})
                self.work.embedded = embedded
            message = MessageObject(emu, self.message.data, embedded, True, new=True, embedded_in=self)
            emu.put_u32(p_out, message.address)
            return S_OK
        return super().OpenProperty(emu, t, p_iid, options, flags, p_out)


# ----- HrValidateIPMSubtree and the standard folders ----------------------------------------------------------------

STANDARD_FOLDERS = (
    # (store property, display name, under the IPM subtree?)
    (PR_IPM_SUBTREE_ENTRYID, "Top of Personal Folders", False),
    (PR_IPM_WASTEBASKET_ENTRYID, "Deleted Items", True),
    (None, "Inbox", True),
    (PR_IPM_OUTBOX_ENTRYID, "Outbox", True),
    (PR_IPM_SENTMAIL_ENTRYID, "Sent Items", True),
    (PR_VIEWS_ENTRYID, "IPM_VIEWS", False),
    (PR_COMMON_VIEWS_ENTRYID, "IPM_COMMON_VIEWS", False),
    (PR_FINDER_ENTRYID, "Finder", False),
)
