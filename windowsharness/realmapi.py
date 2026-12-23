"""Windows Messaging's own MAPI run in the emulator (outlook97.install_mapi): MAPI32.DLL, with the Personal Folders
store MSPST32.DLL and the Outlook Address Book CONTAB32.DLL, in place of the Python stand-ins of mapi.py and
mapistore.py. A profile is made as Windows' profile wizard makes one, through MAPI's own IProfAdmin and
IMsgServiceAdmin, so the profile is in the registry and the Personal Folders file is MSPST32's own."""

from __future__ import annotations

import struct
from typing import Dict, List, Optional

from .emu import EmuError

S_OK = 0
MAPI_EXTENDED, MAPI_NEW_SESSION, MAPI_NO_MAIL, MAPI_EXPLICIT_PROFILE = 0x20, 0x2, 0x8000, 0x10
MAPI_BEST_ACCESS = 0x10
PR_DISPLAY_NAME, PR_ENTRYID, PR_SERVICE_UID = 0x3001001E, 0x0FFF0102, 0x3D0C0102
PR_SERVICE_NAME = 0x3D09001E
PR_PST_PATH = 0x6700001E
PR_IPM_SUBTREE_ENTRYID = 0x35E00102
BUDGET = 40_000_000  # blocks of code (budget.py)

# Vtable slots (in the order of mapix.h, mapidefs.h)
PROFADMIN_CREATE_PROFILE, PROFADMIN_SET_DEFAULT, PROFADMIN_ADMIN_SERVICES = 5, 10, 11
SERVICEADMIN_GET_TABLE, SERVICEADMIN_CREATE, SERVICEADMIN_CONFIGURE = 4, 5, 9
SESSION_GET_STORES_TABLE, SESSION_OPEN_STORE = 4, 5
PROP_GET_PROPS = 5
STORE_OPEN_ENTRY = 17
CONTAINER_GET_CONTENTS_TABLE, CONTAINER_GET_HIERARCHY_TABLE = 14, 15
UNKNOWN_RELEASE = 2


class MapiError(RuntimeError):
    def __init__(self, what: str, hr: int):
        super().__init__(f"{what} failed: 0x{hr:08X}")
        self.hr = hr


def load(emu) -> None:
    """Install Windows Messaging (if a run hasn't) and load MAPI32.DLL, as a program's first MAPI call would."""
    from . import outlook97, winapi

    name = library(emu)
    if not getattr(emu, "libraries", {}).get(name):
        outlook97.install_mapi(emu)
    if not emu.module_named(name):
        if not winapi.load_library_now(emu, name, emu.libraries[name]):
            raise EmuError("dllmain", f"{name}'s DllMain failed", 0)


def library(emu) -> str:
    """The DLL a program calls MAPI in: MAPI32.DLL, or Outlook's own OLMAPI32.DLL in a 64-bit program, since the 64-bit
    MAPI32.DLL is part of Windows and not on Outlook's discs. OLMAPI32.DLL exports the same functions, which the stub
    passes calls on to."""
    return "MAPI32.DLL" if emu.arch.bits == 32 else "OLMAPI32.DLL"


def export(emu, name: str) -> int:
    module = emu.module_named(library(emu))
    for key in module.exports:
        if isinstance(key, str) and (key == name or key.startswith(name + "@")):
            return module.exports[key]
    raise KeyError(name)


def call(emu, name: str, *args) -> int:
    return emu.call(export(emu, name), *args, budget=BUDGET) & 0xFFFFFFFF


def vcall(emu, obj: int, slot: int, *args) -> int:
    return emu.vcall(obj, slot, *args, budget=BUDGET) & 0xFFFFFFFF


# ----- MAPI's structures, by the machine's pointer size ---------------------------------------------------------
# An SPropValue is a tag, 4 bytes of padding and an 8-byte union on x86, where a count and a pointer (SBinary, and the
# multiple-value types) are 4 bytes each. On x64 the pointer is 8 bytes, at a multiple of 8, so the union is 16.


def prop_size(emu) -> int:
    return emu.arch.layout("II2P").size


def counted(emu, count: int, items: int) -> bytes:
    """A count and a pointer: an SBinary, an ENTRYLIST or a multiple-value property's value."""
    return emu.arch.layout("IP").pack(count, items)


def read_counted(emu, p: int) -> tuple:
    return emu.unpack("IP", p)


def binaries(emu, items) -> int:
    """An SBinary array."""
    return emu.alloc_bytes(b"".join(counted(emu, len(v), emu.alloc_bytes(bytes(v) or b"\0")) for v in items)
                           or bytes(16))


def rows_of(emu, row_set: int) -> List[tuple]:
    """The rows of an SRowSet, each as its SPropValue array's address and count."""
    layout = emu.arch.layout("IIP")
    rows = (emu.unpack("IIP", row_set + emu.pointer_size + layout.size * r) for r in range(emu.u32(row_set)))
    return [(values, count) for _, count, values in rows]


def address_list(emu, recipients) -> int:
    """An ADRLIST, which has an SRowSet's layout, from each recipient's (SPropValue array, count)."""
    entries = b"".join(emu.arch.layout("IIP").pack(0, count, values) for values, count in recipients)
    return emu.alloc_bytes(emu.arch.pack(len(recipients)) + entries)


def entry_list(emu, entry_ids) -> int:
    return emu.alloc_bytes(counted(emu, len(entry_ids), binaries(emu, entry_ids)))


def names(emu, guid: bytes, ids) -> int:
    """An array of pointers to MAPINAMEIDs in one property set, each a number (MNID_ID) or a string (MNID_STRING)."""
    p_guid = emu.alloc_bytes(guid)
    pointers = []
    for name in ids:
        kind = MNID_ID if isinstance(name, int) else MNID_STRING
        value = name if isinstance(name, int) else emu.alloc_bytes(name.encode("utf-16-le") + b"\0\0")
        pointers.append(emu.alloc_bytes(emu.arch.layout("PIP").pack(p_guid, kind, value)))
    return emu.alloc_bytes(emu.arch.pack(*pointers))


def check(what: str, hr: int) -> None:
    if hr & 0x80000000:
        raise MapiError(what, hr)


def _text(emu, text: str) -> int:
    """A string for an ANSI MAPI call: in the machine's ANSI code page (user32.ansi_bytes), as the program's text."""
    return emu.alloc_bytes(_ansi(emu, text) + b"\0")


def _ansi(emu, text: str) -> bytes:
    from .user32 import ansi_bytes

    return ansi_bytes(emu, text)


def _unansi(emu, data: bytes) -> str:
    from .user32 import ansi_text

    return ansi_text(emu, data)


def read_value(emu, p: int):
    """The value of the SPropValue at p, by its type."""
    tag = emu.u32(p)
    kind = tag & 0xFFFF
    if kind == 0x001E:
        return _unansi(emu, emu.cstr(emu.u32(p + 8)))
    if kind == 0x0102:
        size, data = read_counted(emu, p + 8)
        return emu.read(data, size)
    if kind in (0x0003, 0x000A):
        return emu.u32(p + 8)
    if kind == 0x000B:
        return bool(emu.u32(p + 8) & 0xFFFF)
    if kind in (0x0040, 0x0014):
        return struct.unpack("<Q", emu.read(p + 8, 8))[0]
    if kind == 0x101E:
        count, items = read_counted(emu, p + 8)
        return [_unansi(emu, emu.cstr(item)) for item in emu.pointers(items, count)]
    return emu.read(p + 8, 8)


def props(emu, p_props: int, count: int) -> Dict[int, object]:
    at = [p_props + prop_size(emu) * i for i in range(count)]
    return {emu.u32(p): read_value(emu, p) for p in at}


def all_rows(emu, table: int) -> List[Dict[int, object]]:
    """Every row of a table (HrQueryAllRows), each as {tag: value}."""
    out = emu.alloc(4)
    check("HrQueryAllRows", call(emu, "HrQueryAllRows", table, 0, 0, 0, 0, out))
    return [props(emu, values, count) for values, count in rows_of(emu, emu.u32(out))]


def initialize(emu) -> None:
    load(emu)
    check("MAPIInitialize", call(emu, "MAPIInitialize", 0))


def create_profile(emu, name: str, pst_path: str, display: str = "Personal Folders", default: bool = True) -> bytes:
    """A profile with one Personal Folders service, whose file MSPST32 creates at pst_path, made as the profile
    wizard makes it: IProfAdmin::CreateProfile, AdminServices, CreateMsgService("MSPST MS") and
    ConfigureMsgService with PR_PST_PATH and PR_DISPLAY_NAME, without UI; with `default`, SetDefaultProfile.
    Returns the service's UID."""
    out = emu.alloc(4)
    check("MAPIAdminProfiles", call(emu, "MAPIAdminProfiles", 0, out))
    admin = emu.u32(out)
    p_name = _text(emu, name)
    check("CreateProfile", vcall(emu, admin, PROFADMIN_CREATE_PROFILE, p_name, 0, 0, 0))
    check("AdminServices", vcall(emu, admin, PROFADMIN_ADMIN_SERVICES, p_name, 0, 0, 0, out))
    services = emu.u32(out)
    check("CreateMsgService", vcall(emu, services, SERVICEADMIN_CREATE, _text(emu, "MSPST MS"), _text(emu, display), 0, 0))
    check("GetMsgServiceTable", vcall(emu, services, SERVICEADMIN_GET_TABLE, 0, out))
    uid = next(r[PR_SERVICE_UID] for r in all_rows(emu, emu.u32(out)) if r.get(PR_SERVICE_NAME) == "MSPST MS")
    values = prop_values(emu, {PR_PST_PATH: pst_path, PR_DISPLAY_NAME: display})
    check("ConfigureMsgService", vcall(emu, services, SERVICEADMIN_CONFIGURE, emu.alloc_bytes(uid), 0, 0, 2, values))
    vcall(emu, services, UNKNOWN_RELEASE)
    if default:
        check("SetDefaultProfile", vcall(emu, admin, PROFADMIN_SET_DEFAULT, p_name, 0))
    vcall(emu, admin, UNKNOWN_RELEASE)
    return uid


def create_empty_profile(emu, name: str, default: bool = True) -> None:
    """A profile with no services yet (IProfAdmin::CreateProfile); with `default`, SetDefaultProfile."""
    out = emu.alloc(4)
    check("MAPIAdminProfiles", call(emu, "MAPIAdminProfiles", 0, out))
    admin = emu.u32(out)
    p_name = _text(emu, name)
    check("CreateProfile", vcall(emu, admin, PROFADMIN_CREATE_PROFILE, p_name, 0, 0, 0))
    if default:
        check("SetDefaultProfile", vcall(emu, admin, PROFADMIN_SET_DEFAULT, p_name, 0))
    vcall(emu, admin, UNKNOWN_RELEASE)


# The Microsoft Exchange Server service's settings before it is configured (EMSUI32's EMSCfg): the mailbox and the
# server as the user types them on its General page.
PR_PROFILE_UNRESOLVED_NAME = 0x6607001E
PR_PROFILE_UNRESOLVED_SERVER = 0x6608001E


def add_exchange(emu, profile: str, server: str, mailbox: str) -> bytes:
    """The Microsoft Exchange Server service ("MSEMS": EMSUI32, EMSABP32 and EMSMDB32), configured without UI for
    `mailbox` on `server`. Configuring it resolves the mailbox in the server's directory, so the server must be on
    the network (exchange.install)."""
    return add_service(emu, profile, "MSEMS", "Microsoft Exchange Server",
                       {PR_PROFILE_UNRESOLVED_NAME: mailbox, PR_PROFILE_UNRESOLVED_SERVER: server})


def add_service(emu, profile: str, service: str, display: str, props: dict) -> bytes:
    """Add message service `service` (its MAPISVC.INF name) to the profile and configure it without UI, as a
    setup program does: CreateMsgService, then ConfigureMsgService with `props` ({tag: value}, see prop_values).
    Returns the service's UID."""
    out = emu.alloc(4)
    check("MAPIAdminProfiles", call(emu, "MAPIAdminProfiles", 0, out))
    admin = emu.u32(out)
    check("AdminServices", vcall(emu, admin, PROFADMIN_ADMIN_SERVICES, _text(emu, profile), 0, 0, 0, out))
    services = emu.u32(out)
    check("CreateMsgService", vcall(emu, services, SERVICEADMIN_CREATE, _text(emu, service), _text(emu, display), 0, 0))
    check("GetMsgServiceTable", vcall(emu, services, SERVICEADMIN_GET_TABLE, 0, out))
    rows = all_rows(emu, emu.u32(out))
    uid = next(r[PR_SERVICE_UID] for r in rows if r.get(PR_SERVICE_NAME) == service)
    check("ConfigureMsgService", vcall(emu, services, SERVICEADMIN_CONFIGURE, emu.alloc_bytes(uid), 0, 0,
                                       len(props), prop_values(emu, props)))
    vcall(emu, services, UNKNOWN_RELEASE)
    vcall(emu, admin, UNKNOWN_RELEASE)
    return uid


# Internet Mail's settings (MINET32's CIMailConfig), in the service's profile section. The names are those of the
# fields of its General page; MINET32 keeps the password in the secure range (0x67F0-0x67FF).
PR_IMAIL_SERVER = 0x6600001E  # Internet Mail server
PR_IMAIL_EMAIL_ADDRESS = 0x6605001E  # E-mail address
PR_IMAIL_ACCOUNT = 0x6606001E  # Account name
PR_IMAIL_FULL_NAME = 0x6607001E  # Full name
PR_IMAIL_PASSWORD = 0x67F0001E  # Password


def add_internet_mail(emu, profile: str, server: str, account: str, password: str, address: str,
                      full_name: str) -> bytes:
    """The Internet Mail service ("IMAIL", MINET32.DLL), set up as its General page would set it up."""
    return add_service(emu, profile, "IMAIL", "Internet Mail", {
        PR_IMAIL_FULL_NAME: full_name, PR_IMAIL_EMAIL_ADDRESS: address, PR_IMAIL_SERVER: server,
        PR_IMAIL_ACCOUNT: account, PR_IMAIL_PASSWORD: password})


def uninitialize(emu) -> None:
    call(emu, "MAPIUninitialize")


def logon(emu, name: str) -> int:
    """MAPILogonEx to the profile, an extended session without mail (as a program that only reads stores)."""
    out = emu.alloc(4)
    check("MAPILogonEx", call(emu, "MAPILogonEx", 0, _text(emu, name), 0,
                              MAPI_EXTENDED | MAPI_NEW_SESSION | MAPI_NO_MAIL | MAPI_EXPLICIT_PROFILE, out))
    return emu.u32(out)


SESSION_LOGOFF = 17


def logoff(emu, session: int) -> None:
    """IMAPISession::Logoff, then Release: the session ends, as a program ends it."""
    check("Logoff", vcall(emu, session, SESSION_LOGOFF, 0, 0, 0))
    vcall(emu, session, UNKNOWN_RELEASE)


def stores(emu, session: int) -> List[Dict[int, object]]:
    out = emu.alloc(4)
    check("GetMsgStoresTable", vcall(emu, session, SESSION_GET_STORES_TABLE, 0, out))
    return all_rows(emu, emu.u32(out))


def open_store(emu, session: int, entry_id: bytes) -> int:
    out = emu.alloc(4)
    check("OpenMsgStore", vcall(emu, session, SESSION_OPEN_STORE, 0, len(entry_id), emu.alloc_bytes(entry_id), 0,
                                MAPI_BEST_ACCESS | 0x1, out))
    return emu.u32(out)


def get_prop(emu, obj: int, tag: int):
    out = emu.alloc(4)
    check("HrGetOneProp", call(emu, "HrGetOneProp", obj, tag, out))
    return read_value(emu, emu.u32(out))


def open_entry(emu, store: int, entry_id: bytes) -> int:
    out, kind = emu.alloc(4), emu.alloc(4)
    check("OpenEntry", vcall(emu, store, STORE_OPEN_ENTRY, len(entry_id), emu.alloc_bytes(entry_id), 0,
                             MAPI_BEST_ACCESS, kind, out))
    return emu.u32(out)


def subfolders(emu, folder: int) -> List[Dict[int, object]]:
    """Every row of the folder's hierarchy table, which is released once read."""
    out = emu.alloc(4)
    check("GetHierarchyTable", vcall(emu, folder, CONTAINER_GET_HIERARCHY_TABLE, 0, out))
    return _rows_then_release(emu, emu.u32(out))


def _rows_then_release(emu, table: int) -> List[Dict[int, object]]:
    try:
        return all_rows(emu, table)
    finally:
        vcall(emu, table, UNKNOWN_RELEASE)


# ----- writing to the store, as another client would -----------------------------------------------------------

MAPI_USE_DEFAULT = 0x40
STORE_GET_RECEIVE_FOLDER = 19
PROP_SAVE_CHANGES, PROP_SET_PROPS = 4, 8
FOLDER_CREATE_MESSAGE = 19
MESSAGE_MODIFY_RECIPIENTS = 19
PR_DEFAULT_STORE = 0x3400000B
KEEP_OPEN_READWRITE = 0x2


def prop_values(emu, props: dict) -> int:
    """An SPropValue array in the emulator's memory, from {tag: value} (by the tag's type)."""
    pack = struct.pack

    def ansi(value: str) -> int:
        return emu.alloc_bytes(_ansi(emu, value) + b"\0")

    def wide(value: str) -> int:
        return emu.alloc_bytes(value.encode("utf-16-le") + b"\0\0")

    def array(fmt: str, items) -> bytes:
        return counted(emu, len(items), emu.alloc_bytes(b"".join(pack(fmt, i) for i in items) or bytes(8)))

    def pointers(items) -> bytes:
        return counted(emu, len(items), emu.alloc_bytes(emu.arch.pack(*items) or bytes(8)))

    bodies = {
        0x0002: lambda v: pack("<h", v), 0x0003: lambda v: pack("<I", v & 0xFFFFFFFF), 0x0004: lambda v: pack("<f", v),
        0x0005: lambda v: pack("<d", v), 0x0006: lambda v: pack("<q", v), 0x0007: lambda v: pack("<d", v),
        0x000A: lambda v: pack("<I", v & 0xFFFFFFFF), 0x000B: lambda v: pack("<H", 1 if v else 0),
        0x0014: lambda v: pack("<Q", v), 0x0040: lambda v: pack("<Q", v),
        0x001E: lambda v: emu.arch.pack(ansi(v)), 0x001F: lambda v: emu.arch.pack(wide(v)),
        0x0048: lambda v: emu.arch.pack(emu.alloc_bytes(v)),
        0x0102: lambda v: counted(emu, len(v), emu.alloc_bytes(bytes(v) or b"\0")),
        0x1002: lambda v: array("<h", v), 0x1003: lambda v: array("<I", v), 0x1005: lambda v: array("<d", v),
        0x1014: lambda v: array("<Q", v), 0x1040: lambda v: array("<Q", v),
        0x101E: lambda v: pointers([ansi(item) for item in v]), 0x101F: lambda v: pointers([wide(item) for item in v]),
        0x1048: lambda v: counted(emu, len(v), emu.alloc_bytes(b"".join(v) or bytes(16))),
        0x1102: lambda v: counted(emu, len(v), binaries(emu, v)),
    }
    out = bytearray()
    for tag, value in props.items():
        if tag & 0xFFFF not in bodies:
            raise ValueError(f"type 0x{tag & 0xFFFF:04X}")
        out += pack("<II", tag, 0) + bodies[tag & 0xFFFF](value).ljust(prop_size(emu) - 8, b"\0")
    return emu.alloc_bytes(bytes(out) or bytes(16))


def set_props(emu, obj: int, props: dict) -> None:
    check("SetProps", vcall(emu, obj, PROP_SET_PROPS, len(props), prop_values(emu, props), 0))


def shared_session(emu) -> int:
    """The session a client gets by logging on to the default profile while Outlook is logged on with
    MAPI_ALLOW_OTHERS: Outlook's own, shared."""
    out = emu.alloc(4)
    check("MAPILogonEx", call(emu, "MAPILogonEx", 0, 0, 0, MAPI_EXTENDED | MAPI_USE_DEFAULT | MAPI_NO_MAIL, out))
    return emu.u32(out)


def default_store(emu, session: int) -> int:
    row = next(r for r in stores(emu, session) if r.get(PR_DEFAULT_STORE))
    return open_store(emu, session, row[PR_ENTRYID])


def receive_folder(emu, store: int, message_class: str = "IPM.Note") -> int:
    size, eid = emu.alloc(4), emu.alloc(4)
    check("GetReceiveFolder", vcall(emu, store, STORE_GET_RECEIVE_FOLDER,
                                          emu.alloc_bytes(message_class.encode() + b"\0"), 0, size, eid, 0))
    return open_entry(emu, store, emu.read(emu.u32(eid), emu.u32(size)))


FOLDER_CREATE_FOLDER, FOLDER_GENERIC = 22, 1
PR_CONTAINER_CLASS = 0x3613001E


def create_folder(emu, parent: int, name: str, container_class: str = "IPF.Note") -> int:
    """IMAPIFolder::CreateFolder: a generic folder for mail items (its PR_CONTAINER_CLASS), as Outlook makes one."""
    out = emu.alloc(4)
    check("CreateFolder", vcall(emu, parent, FOLDER_CREATE_FOLDER, FOLDER_GENERIC, _text(emu, name), 0, 0, 0, out))
    folder = emu.u32(out)
    set_props(emu, folder, {PR_CONTAINER_CLASS: container_class})
    check("SaveChanges", vcall(emu, folder, PROP_SAVE_CHANGES, KEEP_OPEN_READWRITE))
    return folder


FOLDER_DELETE_FOLDER, DEL_FOLDERS = 24, 0x4


def delete_folder(emu, parent: int, entry_id: bytes, flags: int = DEL_FOLDERS) -> None:
    """IMAPIFolder::DeleteFolder of a subfolder, with its subfolders (DEL_FOLDERS). The CD's Exchange client
    (EMSMDB32) refuses DEL_MESSAGES (0x8) with MAPI_E_UNKNOWN_FLAGS, so a folder with messages can't be deleted
    in one call there."""
    check("DeleteFolder", vcall(emu, parent, FOLDER_DELETE_FOLDER, len(entry_id), emu.alloc_bytes(entry_id), 0, 0,
                                flags))


FOLDER_DELETE_MESSAGES = 21


def delete_messages(emu, folder: int, entry_ids) -> None:
    """IMAPIFolder::DeleteMessages: the messages with these entry IDs (an ENTRYLIST of SBinary), no flags."""
    check("DeleteMessages", vcall(emu, folder, FOLDER_DELETE_MESSAGES, entry_list(emu, entry_ids), 0, 0, 0))


def ipm_subtree(emu, store: int) -> int:
    return open_entry(emu, store, get_prop(emu, store, PR_IPM_SUBTREE_ENTRYID))


def contents(emu, folder: int) -> List[Dict[int, object]]:
    """Every row of the folder's contents table, with its default columns. The table is released once read."""
    out = emu.alloc(4)
    check("GetContentsTable", vcall(emu, folder, CONTAINER_GET_CONTENTS_TABLE, 0, out))
    return _rows_then_release(emu, emu.u32(out))


def folders_by_name(emu, store: int) -> Dict[str, int]:
    """The folders at the top of the store's IPM subtree, opened, by name. The caller releases each."""
    subtree = ipm_subtree(emu, store)
    try:
        rows = subfolders(emu, subtree)
    finally:
        vcall(emu, subtree, UNKNOWN_RELEASE)
    return {r[PR_DISPLAY_NAME]: open_entry(emu, store, r[PR_ENTRYID]) for r in rows}


def create_message(emu, folder: int, props: dict, recipients=()) -> int:
    out = emu.alloc(4)
    check("CreateMessage", vcall(emu, folder, FOLDER_CREATE_MESSAGE, 0, 0, out))
    message = emu.u32(out)
    set_props(emu, message, props)
    if recipients:
        adrlist = address_list(emu, [(prop_values(emu, r), len(r)) for r in recipients])
        check("ModifyRecipients", vcall(emu, message, MESSAGE_MODIFY_RECIPIENTS, 0, adrlist))  # MODRECIP_ADD
    check("SaveChanges", vcall(emu, message, PROP_SAVE_CHANGES, KEEP_OPEN_READWRITE))
    return message


PROP_GET_IDS_FROM_NAMES = 13
MAPI_CREATE = 0x2
MNID_ID, MNID_STRING = 0, 1


def named_tags(emu, obj: int, guid: bytes, ids, create: bool = True) -> List[int]:
    """IMAPIProp::GetIDsFromNames for numbered names (MNID_ID) in one property set: the property tag each maps to in
    obj's store, with its type left as PT_UNSPECIFIED (0); made if `create` (MAPI_CREATE)."""
    ids, out = list(ids), emu.alloc(4)
    check("GetIDsFromNames", vcall(emu, obj, PROP_GET_IDS_FROM_NAMES, len(ids), names(emu, guid, ids),
                                   MAPI_CREATE if create else 0, out))
    tags = emu.u32(out)
    return [emu.u32(tags + 4 + 4 * i) for i in range(emu.u32(tags))]


PSETID_ADDRESS = bytes.fromhex("0420060000000000c000000000000046")  # {00062004-0000-0000-C000-000000000046}
# Outlook's contact properties in PSETID_Address ([MS-OXOCNTC]): the addresses the Outlook Address Book offers
# (AddressBookProviderEmailList, PT_MV_LONG: 0 for Email1; AddressBookProviderArrayType, PT_LONG: bit 0 for
# Email1), then Email1DisplayName, Email1AddrType, Email1Address, Email1OriginalDisplayName and
# Email1OriginalEntryID.
EMAIL1 = ((0x8028, 0x1003), (0x8029, 0x0003), (0x8080, 0x001E), (0x8082, 0x001E), (0x8083, 0x001E),
          (0x8084, 0x001E), (0x8085, 0x0102))


def create_contact(emu, folder: int, name: str, address: str, address_type: str = "SMTP") -> int:
    """A contact with one e-mail address (Outlook's Email1 properties), written to folder by another client, as
    Outlook writes one from its contact form: IPM.Contact, its names, the list of addresses the Outlook Address
    Book offers, and Email1's display name, type, address and one-off entry ID. Returns the message."""
    from .mapisys import one_off_entry_id

    shown = name
    tags = named_tags(emu, folder, PSETID_ADDRESS, [lid for lid, _ in EMAIL1])
    values = ([0], 0x1, shown, address_type, address, address,
              one_off_entry_id(name, address_type, address, encode=lambda t: _ansi(emu, t)))
    named = {(tag & 0xFFFF0000) | kind: value for tag, (_, kind), value in zip(tags, EMAIL1, values)}
    return create_message(emu, folder, {0x001A001E: "IPM.Contact", 0x3001001E: name, 0x0037001E: name,
                                        0x3A06001E: name.split()[0], 0x3A11001E: name.split()[-1], **named})


# ----- changing a running session's profile, as a program does with IMAPISession::AdminServices --------------------
# IMAPISession's AdminServices and SetDefaultStore, and IMsgServiceAdmin's DeleteMsgService (mapix.h's order).
SESSION_SET_DEFAULT_STORE, SESSION_ADMIN_SERVICES = 18, 19
SERVICEADMIN_DELETE = 6
MAPI_DEFAULT_STORE = 0x1  # SetDefaultStore: make the store the default


def session_services(emu, session: int) -> int:
    """IMAPISession::AdminServices: the message service administration object of the session's own profile.
    Changes made through it reach the running session (MAPI updates its stores table and tells its advise sinks)."""
    out = emu.alloc(4)
    check("AdminServices", vcall(emu, session, SESSION_ADMIN_SERVICES, 0, out))
    return emu.u32(out)


def add_session_service(emu, session: int, service: str, display: str, props: dict) -> bytes:
    """Add message service `service` to the running session's profile and configure it without UI:
    CreateMsgService and ConfigureMsgService through IMAPISession::AdminServices. Returns the service's UID."""
    services = session_services(emu, session)
    out = emu.alloc(4)
    try:
        check("CreateMsgService", vcall(emu, services, SERVICEADMIN_CREATE, _text(emu, service), _text(emu, display),
                                        0, 0))
        check("GetMsgServiceTable", vcall(emu, services, SERVICEADMIN_GET_TABLE, 0, out))
        uid = [r[PR_SERVICE_UID] for r in all_rows(emu, emu.u32(out)) if r.get(PR_SERVICE_NAME) == service][-1]
        check("ConfigureMsgService", vcall(emu, services, SERVICEADMIN_CONFIGURE, emu.alloc_bytes(uid), 0, 0,
                                           len(props), prop_values(emu, props)))
    finally:
        vcall(emu, services, UNKNOWN_RELEASE)
    return uid


def add_session_pst(emu, session: int, pst_path: str, display: str = "Personal Folders") -> bytes:
    """A Personal Folders service (MSPST32), its file made at `pst_path`, added to the running session's profile."""
    return add_session_service(emu, session, "MSPST MS", display, {PR_PST_PATH: pst_path, PR_DISPLAY_NAME: display})


def delete_session_service(emu, session: int, uid: bytes) -> None:
    """IMsgServiceAdmin::DeleteMsgService on the running session's profile: the service's stores leave it."""
    services = session_services(emu, session)
    try:
        check("DeleteMsgService", vcall(emu, services, SERVICEADMIN_DELETE, emu.alloc_bytes(uid)))
    finally:
        vcall(emu, services, UNKNOWN_RELEASE)


def set_default_store(emu, session: int, entry_id: bytes) -> None:
    """IMAPISession::SetDefaultStore(MAPI_DEFAULT_STORE): the store becomes the session's default."""
    check("SetDefaultStore", vcall(emu, session, SESSION_SET_DEFAULT_STORE, MAPI_DEFAULT_STORE, len(entry_id),
                                   emu.alloc_bytes(entry_id)))


# ----- the Personal Address Book (MSPST32's "MSPST AB" service) ------------------------------------------------------

PR_PAB_PATH = 0x6600001E  # the Personal Address Book file's path, in the service's profile section
PR_CREATE_TEMPLATES = 0x3604000D  # a container's table of templates for new entries
PR_ADDRTYPE, PR_EMAIL_ADDRESS = 0x3002001E, 0x3003001E
IID_IMAPITABLE = bytes.fromhex("0103020000000000c000000000000046")  # {00020301-0000-0000-C000-000000000046}
SESSION_OPEN_ADDRESS_BOOK = 6
ADDRBOOK_OPEN_ENTRY, ADDRBOOK_GET_PAB = 14, 25
PROP_OPEN_PROPERTY = 7
ABCONTAINER_CREATE_ENTRY = 19  # after IMAPIContainer's GetContentsTable, GetHierarchyTable, OpenEntry and the two
#                                search criteria methods
AB_NO_DIALOG, MAPI_MODIFY, CREATE_CHECK_DUP_STRICT = 0x1, 0x1, 0x1


def add_pab(emu, profile: str, path: str, display: str = "Personal Address Book") -> bytes:
    """The Personal Address Book service, its file at `path`, added to the profile."""
    return add_service(emu, profile, "MSPST AB", display, {PR_PAB_PATH: path})


def _templates(emu, container: int) -> List[Dict[int, object]]:
    out = emu.alloc(4)
    check("OpenProperty", vcall(emu, container, PROP_OPEN_PROPERTY, PR_CREATE_TEMPLATES,
                                emu.alloc_bytes(IID_IMAPITABLE), 0, 0, out))
    return all_rows(emu, emu.u32(out))


def _create_from_template(emu, container: int, address_type: str, props: dict) -> int:
    """IABContainer::CreateEntry from the container's template for `address_type` ("" for "Other Address", a
    one-off address), `props` set on it and saved (KEEP_OPEN_READWRITE). Returns the new entry."""
    template = next(r for r in _templates(emu, container) if r.get(PR_ADDRTYPE, "") == address_type)[PR_ENTRYID]
    out = emu.alloc(4)
    check("CreateEntry", vcall(emu, container, ABCONTAINER_CREATE_ENTRY, len(template), emu.alloc_bytes(template),
                               CREATE_CHECK_DUP_STRICT, out))
    entry = emu.u32(out)
    set_props(emu, entry, props)
    check("SaveChanges", vcall(emu, entry, PROP_SAVE_CHANGES, KEEP_OPEN_READWRITE))
    return entry


def create_personal_list(emu, session: int, name: str, members) -> None:
    """A personal distribution list in the session's Personal Address Book (IAddrBook::GetPAB), made from its
    "Personal Distribution List" template (address type MAPIPDL), with each member, (display name, address type,
    address), made in it from its "Other Address" template, as the Personal Address Book's New Entry makes them."""
    out, size, kind = emu.alloc(4), emu.alloc(4), emu.alloc(4)
    check("OpenAddressBook", vcall(emu, session, SESSION_OPEN_ADDRESS_BOOK, 0, 0, AB_NO_DIALOG, out))
    book = emu.u32(out)
    check("GetPAB", vcall(emu, book, ADDRBOOK_GET_PAB, size, out))
    pab_id = emu.read(emu.u32(out), emu.u32(size))
    check("OpenEntry", vcall(emu, book, ADDRBOOK_OPEN_ENTRY, len(pab_id), emu.alloc_bytes(pab_id), 0, MAPI_MODIFY,
                             kind, out))
    entry = _create_from_template(emu, emu.u32(out), "MAPIPDL", {PR_DISPLAY_NAME: name})
    list_id = get_prop(emu, entry, PR_ENTRYID)
    check("OpenEntry", vcall(emu, book, ADDRBOOK_OPEN_ENTRY, len(list_id), emu.alloc_bytes(list_id), 0, MAPI_MODIFY,
                             kind, out))
    dist_list = emu.u32(out)
    for display, address_type, address in members:
        _create_from_template(emu, dist_list, "", {PR_DISPLAY_NAME: display, PR_ADDRTYPE: address_type,
                                                   PR_EMAIL_ADDRESS: address})
    check("SaveChanges", vcall(emu, dist_list, PROP_SAVE_CHANGES, 0))


# ----- the Outlook Address Book (CONTAB32's "CONTAB" service) -----------------------------------------------------------
# The provider's profile section lists the Contacts folders it shows, one item of each property for each folder. Outlook
# writes them when a folder is made an address book; the names are this module's.

PR_CONTAB_FOLDERS, PR_CONTAB_MASKS, PR_CONTAB_FLAGS, PR_CONTAB_STORES = 0x66201102, 0x66211003, 0x66251003, 0x66261102
PR_CONTAB_NAMES = 0x6627101F, 0x6628101F, 0x6629101F  # the folder's name, its store's, and the one shown
PR_STORE_SUPPORT_MASK, PR_PROVIDER_DISPLAY, PR_PROVIDER_UID = 0x340D0003, 0x3006001E, 0x300C0102
SERVICEADMIN_OPEN_SECTION, SERVICEADMIN_GET_PROVIDERS = 10, 14
FORCE_ACCESS = 0x80000  # OpenProfileSection: a provider's section too
ABCONTAINER_GET_HIERARCHY, CONVENIENT_DEPTH = 15, 1
PR_DEPTH = 0x30050003


def add_contacts_list(emu, session: int, store: int, folder: int, name: str) -> None:
    """The Outlook Address Book added to the session's profile, showing one Contacts folder. The provider reads its list
    as it logs on, so the address list is there for the next session that opens the profile."""
    title = "Outlook Address Book"
    add_session_service(emu, session, "CONTAB", title, {})
    services, out = session_services(emu, session), emu.alloc(8)
    check("GetProviderTable", vcall(emu, services, SERVICEADMIN_GET_PROVIDERS, 0, out))
    uid = [r[PR_PROVIDER_UID] for r in all_rows(emu, emu.ptr(out)) if r.get(PR_PROVIDER_DISPLAY) == title][-1]
    check("OpenProfileSection", vcall(emu, services, SERVICEADMIN_OPEN_SECTION, emu.alloc_bytes(uid), 0,
                                      MAPI_MODIFY | FORCE_ACCESS, out))
    section = emu.ptr(out)
    names = dict(zip(PR_CONTAB_NAMES, ([name], ["Personal Folders"], [name])))
    set_props(emu, section, {
        PR_CONTAB_FOLDERS: [get_prop(emu, folder, PR_ENTRYID)], PR_CONTAB_FLAGS: [0], **names,
        PR_CONTAB_STORES: [get_prop(emu, store, PR_ENTRYID)],
        PR_CONTAB_MASKS: [get_prop(emu, store, PR_STORE_SUPPORT_MASK)]})
    check("SaveChanges", vcall(emu, section, PROP_SAVE_CHANGES, KEEP_OPEN_READWRITE))


def address_lists(emu, session: int) -> List[Dict[int, object]]:
    """The session's address lists, with their depth (PR_DEPTH) in the address book: IAddrBook::OpenEntry with no entry
    ID, then its hierarchy table."""
    out, kind = emu.alloc(8), emu.alloc(4)
    check("OpenAddressBook", vcall(emu, session, SESSION_OPEN_ADDRESS_BOOK, 0, 0, AB_NO_DIALOG, out))
    check("OpenEntry", vcall(emu, emu.ptr(out), ADDRBOOK_OPEN_ENTRY, 0, 0, 0, 0, kind, out))
    check("GetHierarchyTable", vcall(emu, emu.ptr(out), ABCONTAINER_GET_HIERARCHY, CONVENIENT_DEPTH, out))
    return all_rows(emu, emu.ptr(out))
