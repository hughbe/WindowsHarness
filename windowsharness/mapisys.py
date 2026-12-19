"""The MAPI subsystem around a client: initialisation, profiles and profile administration.

Profiles live in the registry, where MAPI on Windows NT keeps them: HKEY_CURRENT_USER\\Software\\Microsoft\\
Windows NT\\CurrentVersion\\Windows Messaging Subsystem\\Profiles, with the default profile's name in its
"DefaultProfile" value. Each profile is a subkey; each of its profile sections is a subkey named by the section's
UID (32 lower-case hex digits), and each property is a REG_BINARY value named by its tag (8 lower-case hex
digits) holding the value's bytes: a PT_STRING8 with its NUL, a PT_UNICODE in UTF-16 with its NUL, a PT_LONG or
PT_BOOLEAN in 4 bytes, a PT_BINARY as it is.

IProfAdmin (MAPIAdminProfiles) lists, creates, copies, renames and deletes profiles and sets the default.
"""

from __future__ import annotations

import struct
from typing import Dict, List, Optional

from .mapi import (INTERFACES, MAPI_E_NOT_FOUND, MapiObject, PT_BINARY, PT_BOOLEAN, PT_LONG, PT_STRING8, S_OK, Table,
                   _mapi, objects)

HKCU = 0x80000001
PROFILES_KEY = "Software\\Microsoft\\Windows NT\\CurrentVersion\\Windows Messaging Subsystem\\Profiles"
GLOBAL_SECTION = bytes.fromhex("13dbb0c8aa05101a9bb000aa002fc45a")  # pbGlobalProfileSectionGuid
PT_UNICODE = 0x001F

PR_DISPLAY_NAME_A = 0x3001001E
PR_DEFAULT_PROFILE = 0x3D04000B
PR_PROFILE_NAME_A = 0x3D12001E
PR_INSTANCE_KEY = 0x0FF60102
PR_ROWID = 0x30000003

MAPI_E_CALL_FAILED = 0x80004005
MAPI_E_NO_ACCESS = 0x80070005
MAPI_E_INVALID_PARAMETER = 0x80070057
MAPI_E_NOT_INITIALIZED = 0x80040605
MAPI_E_LOGON_FAILED = 0x80040111
MAPI_E_USER_CANCEL = 0x80040113
MAPI_E_COLLISION = 0x80040604
MAPI_DIALOG = 0x8
MAPI_DEFAULT_SERVICES = 0x1

INTERFACES.setdefault("IProfAdmin", [("QueryInterface", 3), ("AddRef", 1), ("Release", 1),
                                     ("GetLastError", 4), ("GetProfileTable", 3), ("CreateProfile", 5),
                                     ("DeleteProfile", 3), ("ChangeProfilePassword", 5), ("CopyProfile", 6),
                                     ("RenameProfile", 6), ("SetDefaultProfile", 3), ("AdminServices", 6)])


# ----- the profiles in the registry -------------------------------------------------------------------------------

def _registry():
    from . import registry
    return registry


def _key(*parts: str):
    return (HKCU, "\\".join((PROFILES_KEY,) + parts))


def profile_names(emu) -> List[str]:
    reg = _registry()
    if reg._find(emu, _key()) is None:
        return []
    return list(reg._subkeys(emu, _key()))


def default_profile(emu) -> Optional[str]:
    reg = _registry()
    _, entry = reg._value(reg._values(emu, _key()), "DefaultProfile")
    if entry is None:
        return None
    name = entry[1].split(b"\0", 1)[0].decode("cp1252", "replace")
    return name if _find_profile(emu, name) else None


def _find_profile(emu, name: str) -> Optional[str]:
    """The profile's name as the registry spells it, matched ignoring case, or None."""
    return next((n for n in profile_names(emu) if n.lower() == name.lower()), None)


def _encode(tag: int, value) -> bytes:
    kind = tag & 0xFFFF
    if kind == PT_STRING8:
        return str(value).encode("cp1252", "replace") + b"\0"
    if kind == PT_UNICODE:
        return (str(value) + "\0").encode("utf-16-le")
    if kind in (PT_LONG, PT_BOOLEAN):
        return struct.pack("<I", int(value) & 0xFFFFFFFF)
    if kind == PT_BINARY:
        return bytes(value)
    if kind in (0x101E, 0x101F):  # a count, then each string with its NUL
        items = [value] if isinstance(value, str) else list(value)
        enc = "cp1252" if kind == 0x101E else "utf-16-le"
        nul = b"\0" if kind == 0x101E else b"\0\0"
        return struct.pack("<I", len(items)) + b"".join(str(v).encode(enc, "replace") + nul for v in items)
    if isinstance(value, (bytes, bytearray)):
        return bytes(value)
    raise ValueError(f"can't keep a property of type {kind:#x} in a profile")


def _decode(tag: int, data: bytes):
    kind = tag & 0xFFFF
    if kind == PT_STRING8:
        return data.split(b"\0", 1)[0].decode("cp1252", "replace")
    if kind == PT_UNICODE:
        return data.decode("utf-16-le", "replace").split("\0", 1)[0]
    if kind in (PT_LONG, PT_BOOLEAN):
        return struct.unpack("<I", data[:4].ljust(4, b"\0"))[0]
    if kind in (0x101E, 0x101F) and len(data) >= 4:
        count = struct.unpack_from("<I", data)[0]
        if kind == 0x101E:
            return [x.decode("cp1252", "replace") for x in data[4:].split(b"\0")[:count]]
        return data[4:].decode("utf-16-le", "replace").split("\0")[:count]
    return data


def set_section(emu, profile: str, uid: bytes, props: Dict[int, object]) -> None:
    reg = _registry()
    key = _key(profile, uid.hex())
    values = reg.table(emu).setdefault(reg._find(emu, key) or key, {})
    for tag, value in props.items():
        name = f"{tag:08x}"
        old, _ = reg._value(values, name)
        if old is not None:
            del values[old]
        values[name] = (reg.REG_BINARY, _encode(tag, value))


MAPI_MODIFY = 0x1


def has_section(emu, profile: str, uid: bytes) -> bool:
    return _registry()._find(emu, _key(profile, uid.hex())) is not None


def section(emu, profile: str, uid: bytes) -> Dict[int, object]:
    """A profile section's properties, {tag: value}; empty if it has none."""
    reg = _registry()
    out = {}
    for name, (_, data) in reg._values(emu, _key(profile, uid.hex())).items():
        try:
            tag = int(name, 16)
        except ValueError:
            continue
        out[tag] = _decode(tag, data)
    return out


def create_profile(emu, name: str, default: bool = False) -> int:
    reg = _registry()
    if _find_profile(emu, name):
        return MAPI_E_NO_ACCESS  # a profile of that name exists
    reg.table(emu).setdefault(_key(), {})
    set_section(emu, name, GLOBAL_SECTION, {PR_PROFILE_NAME_A: name})
    if default or default_profile(emu) is None:
        set_default(emu, name)
    reg.log(emu, "CreateProfile", name)
    return S_OK


def set_default(emu, name: str) -> None:
    reg = _registry()
    values = reg.table(emu).setdefault(reg._find(emu, _key()) or _key(), {})
    old, _ = reg._value(values, "DefaultProfile")
    if old is not None:
        del values[old]
    values["DefaultProfile"] = (reg.REG_SZ, name.encode("cp1252") + b"\0")


def delete_profile(emu, name: str) -> int:
    reg = _registry()
    found = _find_profile(emu, name)
    if found is None:
        return MAPI_E_NOT_FOUND
    base = _key(found)[1].lower()
    for k in [k for k in reg.table(emu) if k[0] == HKCU and (k[1].lower() == base or k[1].lower().startswith(base + "\\"))]:
        del reg.table(emu)[k]
    if (default_profile(emu) or "").lower() == found.lower():
        values = reg._values(emu, _key())
        old, _ = reg._value(values, "DefaultProfile")
        if old is not None:
            del values[old]
    return S_OK


def copy_profile(emu, old: str, new: str, rename: bool) -> int:
    reg = _registry()
    found = _find_profile(emu, old)
    if found is None:
        return MAPI_E_NOT_FOUND
    if _find_profile(emu, new):
        return MAPI_E_NO_ACCESS
    base = _key(found)[1]
    for k in [k for k in reg.table(emu) if k[0] == HKCU and (k[1].lower() == base.lower()
                                                               or k[1].lower().startswith(base.lower() + "\\"))]:
        reg.table(emu)[(HKCU, _key(new)[1] + k[1][len(base):])] = {n: v for n, v in reg.table(emu)[k].items()}
    set_section(emu, new, GLOBAL_SECTION, {PR_PROFILE_NAME_A: new})
    if rename:
        was_default = (default_profile(emu) or "").lower() == found.lower()
        delete_profile(emu, found)
        if was_default:
            set_default(emu, new)
    return S_OK


# ----- the MAPI32 calls -------------------------------------------------------------------------------------------

def _ansi(emu, p) -> str:
    return emu.cstr(p).decode("cp1252", "replace") if p else ""


@_mapi(21, 1)
def MAPIInitialize(emu, p_init):
    """Counted, as MAPI counts it: each MAPIInitialize needs a MAPIUninitialize."""
    emu.state["mapi_initialized"] = emu.state.get("mapi_initialized", 0) + 1
    return S_OK


@_mapi(23, 0)
def MAPIUninitialize(emu):
    emu.state["mapi_initialized"] = max(0, emu.state.get("mapi_initialized", 0) - 1)
    return 0



MAPI_ONE_OFF_UID = bytes.fromhex("812b1fa4bea310199d6e00dd010f5402")
MAPI_ONE_OFF_UNICODE, MAPI_ONE_OFF_NO_RICH_INFO = 0x8000, 0x0001


def one_off_entry_id(name: str, addrtype: str, address: str, rich: bool = True, encode=None) -> bytes:
    """A one-off entry ID, as MAPI's CreateOneOff makes one: flags, MAPI_ONE_OFF_UID, a version of 0, its own
    flags, then the display name, address type and address, each ending in a null: ANSI strings, in code page 1252
    unless `encode` gives the machine's (user32.ansi_bytes)."""
    encode = encode or (lambda t: t.encode("cp1252"))
    return (b"\0\0\0\0" + MAPI_ONE_OFF_UID + struct.pack("<HH", 0, 0 if rich else MAPI_ONE_OFF_NO_RICH_INFO)
            + b"".join(encode(t) + b"\0" for t in (name, addrtype, address)))


def parse_one_off(entry_id: bytes):
    """(display name, address type, address, rich) of a one-off entry ID, or None for any other entry ID."""
    if len(entry_id) < 24 or entry_id[4:20] != MAPI_ONE_OFF_UID:
        return None
    flags = struct.unpack_from("<H", entry_id, 22)[0]
    if flags & MAPI_ONE_OFF_UNICODE:
        parts = entry_id[24:].decode("utf-16-le", "replace").split("\0")
    else:
        parts = entry_id[24:].decode("cp1252", "replace").split("\0")
    if len(parts) < 3:
        return None
    return parts[0], parts[1], parts[2], not flags & MAPI_ONE_OFF_NO_RICH_INFO


def one_off_props(entry_id: bytes, name: str, addrtype: str, address: str, rich: bool) -> dict:
    """The properties MAPI gives a one-off messaging user."""
    return {0x3001001E: name, 0x3002001E: addrtype, 0x3003001E: address, 0x0FFF0102: entry_id,
            0x300B0102: (addrtype + ":" + address).upper().encode("cp1252") + b"\0",
            0x0FFE0003: 6, 0x39000003: 0, 0x3A40000B: int(rich)}  # PR_OBJECT_TYPE, PR_DISPLAY_TYPE, PR_SEND_RICH_INFO


class ProfAdmin(MapiObject):
    interface = "IProfAdmin"

    def GetLastError(self, emu, hr, flags, p_error):
        emu.put_u32(p_error, 0)
        return S_OK

    def GetProfileTable(self, emu, flags, p_out):
        default = (default_profile(emu) or "").lower()
        rows = []
        for i, name in enumerate(profile_names(emu)):
            rows.append({PR_DISPLAY_NAME_A: name, PR_DEFAULT_PROFILE: int(name.lower() == default),
                         PR_INSTANCE_KEY: struct.pack("<I", i + 1), PR_ROWID: i})
        emu.put_u32(p_out, Table(emu, rows).address)
        return S_OK

    def CreateProfile(self, emu, p_name, p_password, ui_param, flags):
        name = _ansi(emu, p_name)
        emu.events.append(("IProfAdmin::CreateProfile", name, hex(flags)))
        if not name:
            return MAPI_E_INVALID_PARAMETER
        result = create_profile(emu, name)
        if result == S_OK and flags & MAPI_DEFAULT_SERVICES:
            emu.events.append(("IProfAdmin::CreateProfile", "default services", name))
        return result

    def DeleteProfile(self, emu, p_name, flags):
        return delete_profile(emu, _ansi(emu, p_name))

    def ChangeProfilePassword(self, emu, p_name, p_old, p_new, flags):
        return S_OK if _find_profile(emu, _ansi(emu, p_name)) else MAPI_E_NOT_FOUND

    def CopyProfile(self, emu, p_old, p_password, p_new, ui_param, flags):
        return copy_profile(emu, _ansi(emu, p_old), _ansi(emu, p_new), False)

    def RenameProfile(self, emu, p_old, p_password, p_new, ui_param, flags):
        return copy_profile(emu, _ansi(emu, p_old), _ansi(emu, p_new), True)

    def SetDefaultProfile(self, emu, p_name, flags):
        if not p_name:
            reg = _registry()
            values = reg._values(emu, _key())
            old, _ = reg._value(values, "DefaultProfile")
            if old is not None:
                del values[old]
            return S_OK
        found = _find_profile(emu, _ansi(emu, p_name))
        if found is None:
            return MAPI_E_NOT_FOUND
        set_default(emu, found)
        return S_OK

    def AdminServices(self, emu, p_name, p_password, ui_param, flags, p_out):
        name = _find_profile(emu, _ansi(emu, p_name))
        emu.events.append(("IProfAdmin::AdminServices", name))
        if name is None:
            emu.put_u32(p_out, 0)
            return MAPI_E_NOT_FOUND
        from . import mapisvc
        emu.put_u32(p_out, mapisvc.ServiceAdmin(emu, name).address)
        return S_OK


@_mapi(19, 2)
def MAPIAdminProfiles(emu, flags, p_out):
    emu.put_u32(p_out, ProfAdmin(emu).address)
    return S_OK


# ----- HrQueryAllRows, which works on any table, the program's or ours ---------------------------------------------

def _method(emu, obj: int, slot: int, *args: int) -> int:
    return emu.call(emu.u32(emu.u32(obj) + 4 * slot), obj, *args)


# IMAPITable's vtable slots
T_SETCOLUMNS, T_SEEKROW, T_RESTRICT, T_SORTTABLE, T_QUERYROWS = 7, 10, 14, 17, 19


@_mapi(75, 6)
def HrQueryAllRows(emu, table, p_tags, p_restriction, p_sort, max_rows, p_rows):
    """Set the columns, restrict, sort, go to the start and read every row (up to max_rows, if not 0), as MAPI's
    own HrQueryAllRows does through the table's methods. MAPI_E_TABLE_TOO_BIG if there are more than max_rows."""
    if p_tags:
        hr = _method(emu, table, T_SETCOLUMNS, p_tags, 0)
        if hr & 0x80000000:
            return hr
    if p_restriction:
        hr = _method(emu, table, T_RESTRICT, p_restriction, 0)
        if hr & 0x80000000:
            return hr
    if p_sort:
        hr = _method(emu, table, T_SORTTABLE, p_sort, 0)
        if hr & 0x80000000 and hr != 0x80040102:  # a table that can't sort still gives its rows
            return hr
    hr = _method(emu, table, T_SEEKROW, 0, 0, 0)  # BOOKMARK_BEGINNING
    if hr & 0x80000000:
        return hr
    want = max_rows if max_rows else 0x7FFFFFFF
    hr = _method(emu, table, T_QUERYROWS, want if not max_rows else max_rows + 1, 0, p_rows)
    if hr & 0x80000000:
        return hr
    rows = emu.u32(p_rows)
    if max_rows and rows and emu.u32(rows) > max_rows:
        return 0x80040403  # MAPI_E_TABLE_TOO_BIG
    return S_OK


# ----- a profile section as an object (IProfSect), read from and written to the registry --------------------------

class ProfileSectionObject(MapiObject):
    """IProfSect over one section of a profile in the registry: GetProps reads it, SetProps and DeleteProps write
    it at once (a profile section needs no SaveChanges)."""

    interface = "IProfSect"

    def __init__(self, emu, profile: str, uid: bytes):
        super().__init__(emu)
        self.profile, self.uid = profile, uid

    @property
    def props(self):
        """The section's values, and PR_PROFILE_NAME, which every section gives whether or not it holds it, as
        real MAPI32's do: a section just made by OpenProfileSection with MAPI_MODIFY, Outlook 97's own
        {00020D0A-0000-0000-C000-000000000046} and the global section each answer the profile's name, and nothing
        else."""
        if not hasattr(self, "uid"):
            return {}
        values = dict(section(self.emu, self.profile, self.uid))
        if not any(t >> 16 == PR_PROFILE_NAME_A >> 16 for t in values):
            values[PR_PROFILE_NAME_A] = self.profile
        return values

    @props.setter
    def props(self, value):
        pass  # MapiObject's constructor sets it; the registry is the store

    def _find(self, tag):
        props = self.props
        if tag in props:
            return props[tag]
        if tag & 0xFFFF in (0, PT_UNICODE):  # PT_UNSPECIFIED, or the string asked for in Unicode
            for t, v in props.items():
                if t >> 16 == tag >> 16:
                    return v
        return None

    def SetProps(self, emu, count, p_props, p_problems):
        from .mapi import read_prop

        values = dict(read_prop(emu, p_props + 16 * i) for i in range(count))
        try:
            set_section(emu, self.profile, self.uid, values)
        except ValueError:
            pass
        if p_problems:
            emu.put_u32(p_problems, 0)
        return S_OK

    def DeleteProps(self, emu, p_tags, p_problems):
        reg = _registry()
        n = emu.u32(p_tags)
        values = reg._values(emu, _key(self.profile, self.uid.hex()))
        for tag in struct.unpack(f"<{n}I", emu.read(p_tags + 4, 4 * n)):
            old, _ = reg._value(values, f"{tag:08x}")
            if old is not None:
                del values[old]
        if p_problems:
            emu.put_u32(p_problems, 0)
        return S_OK

    def GetPropList(self, emu, flags, p_out):
        tags = list(self.props)
        array = emu.alloc(4 + 4 * len(tags))
        emu.write(array, struct.pack(f"<I{len(tags)}I", len(tags), *tags))
        emu.put_u32(p_out, array)
        return S_OK


# ----- logging on: a session over a profile ----------------------------------------------------------------------

INTERFACES.setdefault("IMAPIStatus", [("QueryInterface", 3), ("AddRef", 1), ("Release", 1),
                                      ("GetLastError", 4), ("SaveChanges", 2), ("GetProps", 5),
                                      ("GetPropList", 3), ("OpenProperty", 6), ("SetProps", 4),
                                      ("DeleteProps", 3), ("CopyTo", 10), ("CopyProps", 8),
                                      ("GetNamesFromIDs", 6), ("GetIDsFromNames", 5), ("ValidateState", 3),
                                      ("SettingsDialog", 3), ("ChangePassword", 4), ("FlushQueues", 5)])

PR_PST_PATH = 0x6700001E
PR_RESOURCE_TYPE = 0x3E030003
PR_STATUS_CODE = 0x3E040003
PR_RESOURCE_METHODS = 0x3E020003
PR_STATUS_STRING = 0x3E08001E
PR_PROVIDER_DISPLAY = 0x3006001E
PR_PROVIDER_DLL_NAME = 0x300A001E
PR_RESOURCE_FLAGS = 0x30090003
PR_SERVICE_UID = 0x3D0C0102
PR_PROVIDER_UID = 0x300C0102
PR_MDB_PROVIDER = 0x34140102
PR_ENTRYID = 0x0FFF0102
PR_RECORD_KEY = 0x0FF90102
PR_OBJECT_TYPE = 0x0FFE0003
PR_DEFAULT_STORE = 0x3400000B
STATUS_AVAILABLE = 0x1
STATUS_DEFAULT_STORE = 0x2
MAPI_SUBSYSTEM, MAPI_SPOOLER, MAPI_STORE_PROVIDER, MAPI_AB_PROVIDER = 39, 37, 33, 35
MAPI_LOGON_UI, MAPI_NEW_SESSION, MAPI_EXPLICIT_PROFILE, MAPI_EXTENDED = 0x1, 0x2, 0x10, 0x20
MAPI_USE_DEFAULT, MAPI_NO_MAIL, MAPI_UNICODE = 0x40, 0x8000, 0x80000000


def _pst_entry(emu, profile, service_uid, context, props):
    """Personal Folders' ServiceEntry: configuring it with PR_PST_PATH (and, optionally, PR_DISPLAY_NAME) puts them
    in its store provider's section; the file is made when the store is first opened."""
    from . import mapisvc

    if context != mapisvc.MSG_SERVICE_CONFIGURE:
        return S_OK
    for uid, pprops in mapisvc.providers(emu, profile, service_uid):
        if pprops.get(PR_RESOURCE_TYPE) == MAPI_STORE_PROVIDER:
            values = {k: v for k, v in props.items() if k in (PR_PST_PATH, PR_DISPLAY_NAME_A)}
            set_section(emu, profile, uid, values)
    return S_OK



def pst_files(emu) -> Dict[str, bytes]:
    """Personal Folders files that exist, by full path (upper case): the record key of the store each holds."""
    return emu.__dict__.setdefault("_mapi_pst_files", {})


def open_pst(emu, path: str, name: str):
    """The store kept in a Personal Folders file, made (with only its root folder) if the file is new."""
    from . import filesystem, mapistore

    full = filesystem.full_path(emu, path)
    uid = pst_files(emu).get(full)
    if uid is not None and uid in mapistore.stores(emu):
        return mapistore.stores(emu)[uid]
    data = mapistore.create_store(emu, name, path=full)
    pst_files(emu)[full] = data.uid
    emu.files.setdefault(full, bytearray(b"!BDN" + bytes(508)))  # a Personal Folders file starts "!BDN"
    return data


EXCHANGE_PRIVATE_STORE = bytes.fromhex("5494a1c0297f101ba58708002b2a2517")  # pbExchangeProviderPrimaryUserGuid
PR_PROFILE_HOME_SERVER = 0x6602001E
PR_PROFILE_USER = 0x6603001E
EXCHANGE_SUPPORT_MASK = 0x00010FFD  # STORE_ENTRYID_UNIQUE ... STORE_RESTRICTION_OK, STORE_PUSHER_OK, not STORE_HAS_SEARCHES


def mailboxes(emu) -> Dict[bytes, bytes]:
    """The Exchange mailbox each private store provider in a profile opens: provider UID → store record key."""
    return emu.__dict__.setdefault("_mapi_mailboxes", {})


def open_mailbox(emu, provider_uid: bytes):
    """The mailbox on the Exchange server that a profile's private store provider opens (made by
    add_exchange_service), or None. The server is not stood in; the mailbox is kept here."""
    from . import mapistore

    uid = mailboxes(emu).get(provider_uid)
    return mapistore.stores(emu).get(uid) if uid is not None else None


class StatusObject(MapiObject):
    interface = "IMAPIStatus"

    def ValidateState(self, emu, ui_param, flags):
        return S_OK

    def SettingsDialog(self, emu, ui_param, flags):
        return 0x80040102  # MAPI_E_NO_SUPPORT

    def ChangePassword(self, emu, p_old, p_new, flags):
        return 0x80040102

    def FlushQueues(self, emu, ui_param, size, p_target, flags):
        return S_OK


class ProfileSession(MapiObject):
    """IMAPISession for a logon to a profile. Its message stores are its store providers', opened with Python
    stand-ins for the providers (Personal Folders: open_pst); its profile sections are the registry's."""

    interface = "IMAPISession"

    def __init__(self, emu, profile: str, flags: int):
        super().__init__(emu)
        self.profile, self.flags = profile, flags
        self.stores: List = []  # (provider UID, provider props, StoreData)
        self.advise: List = []
        self._open_stores()

    def _open_stores(self):
        from . import mapisvc

        first = True
        for uid, props in mapisvc.providers(self.emu, self.profile):
            if props.get(PR_RESOURCE_TYPE) != MAPI_STORE_PROVIDER:
                continue
            service = str(props.get(mapisvc.PR_SERVICE_NAME, "")).upper()
            if service == "MSPST MS":
                path = props.get(PR_PST_PATH)
                if not path:
                    self.emu.events.append(("MAPILogonEx", "Personal Folders with no file", uid.hex()))
                    continue
                data = open_pst(self.emu, path, str(props.get(PR_DISPLAY_NAME_A, "Personal Folders")))
            elif service == "MSEMS" and props.get(PR_MDB_PROVIDER) == EXCHANGE_PRIVATE_STORE:
                data = open_mailbox(self.emu, uid)
                if data is None:
                    self.emu.events.append(("MAPILogonEx", "no mailbox for the Exchange store", uid.hex()))
                    continue
            else:
                self.emu.events.append(("MAPILogonEx", "no stand-in for the store provider", service,
                                        str(props.get(PR_DISPLAY_NAME_A, ""))))
                continue
            flags = int(props.get(PR_RESOURCE_FLAGS, 0))
            data.default = bool(flags & STATUS_DEFAULT_STORE) or (first and not any(
                int(p.get(PR_RESOURCE_FLAGS, 0)) & STATUS_DEFAULT_STORE for _, p in mapisvc.providers(
                    self.emu, self.profile) if p.get(PR_RESOURCE_TYPE) == MAPI_STORE_PROVIDER))
            data.resource_flags = flags | (STATUS_DEFAULT_STORE if data.default else 0)
            self.stores.append((uid, props, data))
            first = False

    def _store_row(self, i, uid, props, data):
        from . import mapistore

        return {PR_ENTRYID: data.store_entry_id(), PR_RECORD_KEY: data.uid, PR_INSTANCE_KEY: data.uid,
                PR_DISPLAY_NAME_A: data.name, PR_DEFAULT_STORE: int(data.default),
                PR_PROVIDER_DISPLAY: str(props.get(PR_PROVIDER_DISPLAY, "")), PR_RESOURCE_FLAGS: data.resource_flags,
                PR_MDB_PROVIDER: data.mdb_provider, PR_OBJECT_TYPE: mapistore.MAPI_STORE,
                PR_SERVICE_UID: props.get(PR_SERVICE_UID, b""), PR_PROVIDER_UID: uid, PR_ROWID: i,
                PR_RESOURCE_TYPE: MAPI_STORE_PROVIDER}

    def GetLastError(self, emu, hr, flags, p_error):
        emu.put_u32(p_error, 0)
        return S_OK

    def GetMsgStoresTable(self, emu, flags, p_out):
        from . import mapistore

        def rows():
            return [self._store_row(i, *entry) for i, entry in enumerate(self.stores)]
        emu.put_u32(p_out, mapistore.LiveTable(emu, rows, [PR_ENTRYID, PR_DISPLAY_NAME_A, PR_DEFAULT_STORE,
                                                            PR_PROVIDER_DISPLAY, PR_RESOURCE_FLAGS,
                                                            PR_MDB_PROVIDER, PR_RECORD_KEY]).address)
        return S_OK

    def _store_for(self, entry_id: bytes):
        for _, _, data in self.stores:
            if entry_id == data.store_entry_id() or (len(entry_id) == 24 and entry_id[4:20] == data.uid):
                return data
        return None

    def OpenMsgStore(self, emu, ui_param, size, p_entry_id, p_iid, flags, p_out):
        from . import mapistore

        entry_id = emu.read(p_entry_id, size) if size else b""
        data = self._store_for(entry_id)
        if data is None:
            emu.put_u32(p_out, 0)
            return MAPI_E_NOT_FOUND
        emu.put_u32(p_out, mapistore.StoreObject(emu, data).address)
        return S_OK

    def OpenAddressBook(self, emu, ui_param, p_iid, flags, p_out):
        from .mapi import AddrBook

        emu.put_u32(p_out, AddrBook(emu).address)
        return S_OK

    def OpenProfileSection(self, emu, p_uid, p_iid, flags, p_out):
        """As Windows Messaging's MAPI does: a section that isn't in the profile yet is made only when it is opened
        with MAPI_MODIFY; otherwise MAPI_E_NOT_FOUND and a NULL section."""
        uid = emu.read(p_uid, 16) if p_uid else GLOBAL_SECTION
        if not has_section(emu, self.profile, uid):
            if not flags & MAPI_MODIFY:
                emu.put_u32(p_out, 0)
                return MAPI_E_NOT_FOUND
            set_section(emu, self.profile, uid, {})
        emu.put_u32(p_out, ProfileSectionObject(emu, self.profile, uid).address)
        return S_OK

    def GetStatusTable(self, emu, flags, p_out):
        from . import mapistore

        def rows():
            out = [{PR_DISPLAY_NAME_A: "MAPI Subsystem", PR_RESOURCE_TYPE: MAPI_SUBSYSTEM,
                    PR_STATUS_CODE: STATUS_AVAILABLE, PR_RESOURCE_METHODS: 0, PR_ENTRYID: b"STATUS:MAPI",
                    PR_ROWID: 0, PR_INSTANCE_KEY: b"\x00\x00\x00\x00"},
                   {PR_DISPLAY_NAME_A: "MAPI Spooler", PR_RESOURCE_TYPE: MAPI_SPOOLER,
                    PR_STATUS_CODE: STATUS_AVAILABLE, PR_RESOURCE_METHODS: 0, PR_ENTRYID: b"STATUS:SPOOLER",
                    PR_ROWID: 1, PR_INSTANCE_KEY: b"\x01\x00\x00\x00"}]
            for i, (uid, props, data) in enumerate(self.stores):
                out.append({PR_DISPLAY_NAME_A: data.name, PR_RESOURCE_TYPE: MAPI_STORE_PROVIDER,
                            PR_PROVIDER_DISPLAY: str(props.get(PR_PROVIDER_DISPLAY, "")),
                            PR_PROVIDER_DLL_NAME: str(props.get(PR_PROVIDER_DLL_NAME, "")),
                            PR_RESOURCE_FLAGS: data.resource_flags, PR_STATUS_CODE: STATUS_AVAILABLE,
                            PR_RESOURCE_METHODS: 0, PR_ENTRYID: b"STATUS:" + uid, PR_PROVIDER_UID: uid,
                            PR_ROWID: i + 2, PR_INSTANCE_KEY: struct.pack("<I", i + 2)})
            return out
        emu.put_u32(p_out, mapistore.LiveTable(emu, rows, [PR_DISPLAY_NAME_A, PR_RESOURCE_TYPE, PR_STATUS_CODE,
                                                            PR_ENTRYID]).address)
        return S_OK

    def OpenEntry(self, emu, size, p_entry_id, p_iid, flags, p_type, p_out):
        from . import mapistore

        entry_id = emu.read(p_entry_id, size) if size and p_entry_id else b""
        if entry_id.startswith(b"STATUS:"):
            if p_type:
                emu.put_u32(p_type, 2)  # MAPI_STATUS
            emu.put_u32(p_out, StatusObject(emu).address)
            return S_OK
        data = self._store_for(entry_id)
        if data is not None:
            return mapistore.StoreObject(emu, data).OpenEntry(emu, size, p_entry_id, p_iid, flags, p_type, p_out)
        one_off = parse_one_off(entry_id)
        if one_off is not None:  # MAPI opens one-off entry IDs itself, with no address book provider
            from .mapi import MailUser

            user = MailUser(emu, one_off_props(entry_id, *one_off))
            if p_type:
                emu.put_u32(p_type, 6)  # MAPI_MAILUSER
            emu.put_u32(p_out, user.address)
            return S_OK
        from .mapi import AddrBook
        return AddrBook(emu).OpenEntry(emu, size, p_entry_id, p_iid, flags, p_type, p_out) \
            if hasattr(AddrBook, "OpenEntry") else MAPI_E_NOT_FOUND

    def CompareEntryIDs(self, emu, size_a, p_a, size_b, p_b, flags, p_result):
        a = emu.read(p_a, size_a) if size_a else b""
        b = emu.read(p_b, size_b) if size_b else b""
        emu.put_u32(p_result, int(a == b))
        return S_OK

    def Advise(self, emu, size, p_entry_id, mask, p_sink, p_connection):
        """An entry ID in one of the session's stores is advised on that store, as MAPI passes it to the store's
        provider; without one the sink hears session-wide events (none are raised here)."""
        from . import mapistore

        entry_id = emu.read(p_entry_id, size) if size and p_entry_id else b""
        data = self._store_for(entry_id) if entry_id else None
        if data is not None:
            return mapistore.StoreObject(emu, data).Advise(emu, size, p_entry_id, mask, p_sink, p_connection)
        connection = mapistore.new_connection(emu)
        self.advise.append((connection, mask, p_sink))
        mapistore._add_ref(emu, p_sink)
        emu.put_u32(p_connection, connection)
        return S_OK

    def Unadvise(self, emu, connection):
        from . import mapistore

        for s in mapistore._sinks(emu):
            if s.connection == connection:
                mapistore._sinks(emu).remove(s)
                mapistore.unadvise(emu, s.sink)
                return S_OK
        for entry in self.advise:
            if entry[0] == connection:
                self.advise.remove(entry)
                mapistore.unadvise(emu, entry[2])
                return S_OK
        return MAPI_E_NOT_FOUND

    def MessageOptions(self, emu, *args):
        return 0x80040102

    def QueryDefaultMessageOpt(self, emu, p_type, flags, p_count, p_out):
        emu.put_u32(p_count, 0)
        emu.put_u32(p_out, 0)
        return S_OK

    def EnumAdrTypes(self, emu, flags, p_count, p_out):
        """The address types the profile's transports handle: none, with no transport."""
        emu.put_u32(p_count, 0)
        emu.put_u32(p_out, emu.alloc(4))
        return S_OK

    def QueryIdentity(self, emu, p_size, p_out):
        """No provider in the profile gives an identity, so MAPI makes one up and says so (MAPI_W_NO_SERVICE): here
        a one-off entry ID named after the profile, with no address type or address (the harness's own choice of
        contents), which OpenEntry opens as MAPI opens any one-off."""
        identity = one_off_entry_id(self.profile, "", "")
        emu.put_u32(p_size, len(identity))
        emu.put_u32(p_out, emu.alloc_bytes(identity))
        return 0x00040203

    def Logoff(self, emu, ui_param, flags, reserved):
        emu.events.append(("IMAPISession::Logoff", self.profile))
        return S_OK

    def SetDefaultStore(self, emu, flags, size, p_entry_id):
        data = self._store_for(emu.read(p_entry_id, size) if size else b"")
        if data is None:
            return MAPI_E_NOT_FOUND
        for _, _, other in self.stores:
            other.default = other is data
            other.resource_flags = (other.resource_flags & ~STATUS_DEFAULT_STORE) | (
                STATUS_DEFAULT_STORE if other.default else 0)
        return S_OK

    def AdminServices(self, emu, flags, p_out):
        from . import mapisvc

        emu.put_u32(p_out, mapisvc.ServiceAdmin(emu, self.profile).address)
        return S_OK

    def ShowForm(self, emu, *args):
        return 0x80040102

    def PrepareForm(self, emu, *args):
        return 0x80040102


@_mapi(11, 5)
def MAPILogonEx(emu, ui_param, p_profile, p_password, flags, p_out):
    """Log on to the named profile, or with MAPI_USE_DEFAULT (or the logon dialog, which offers it first) to the
    default one. MAPI_E_LOGON_FAILED if there is no such profile, MAPI_E_USER_CANCEL if MAPI would have had to ask
    for one and there is none to offer."""
    name = (p_profile and emu.u16(p_profile) and (_text_any(emu, p_profile, bool(flags & MAPI_UNICODE)))) or ""
    emu.events.append(("MAPILogonEx", name, hex(flags)))
    if name:
        found = _find_profile(emu, name)
        if found is None:
            emu.put_u32(p_out, 0)
            return MAPI_E_LOGON_FAILED
    else:
        found = default_profile(emu)
        if found is None:
            emu.put_u32(p_out, 0)
            return MAPI_E_USER_CANCEL if flags & MAPI_LOGON_UI else MAPI_E_LOGON_FAILED
        if not flags & MAPI_USE_DEFAULT:
            emu.events.append(("MAPILogonEx", "Choose Profile", found))  # the dialog, with its first choice taken
    session = ProfileSession(emu, found, flags)
    emu.put_u32(p_out, session.address)
    return S_OK


def _text_any(emu, p, unicode: bool) -> str:
    if unicode:
        from .mapi import _wstr
        return _wstr(emu, p)
    return emu.cstr(p).decode("cp1252", "replace")


@_mapi(239, 1)
def HrDispatchNotifications(emu, flags):
    from . import mapistore

    mapistore.deliver(emu)
    return S_OK


MAPI_FULL_IPM_TREE = 0x1


PR_VALID_FOLDER_MASK = 0x35DF0003
FOLDER_IPM_SUBTREE_VALID, FOLDER_IPM_INBOX_VALID, FOLDER_IPM_OUTBOX_VALID = 0x1, 0x2, 0x4
FOLDER_IPM_WASTEBASKET_VALID, FOLDER_IPM_SENTMAIL_VALID, FOLDER_VIEWS_VALID = 0x8, 0x10, 0x20
FOLDER_COMMON_VIEWS_VALID, FOLDER_FINDER_VALID = 0x40, 0x80


def _ipm_folder_bits():
    from . import mapistore as ms

    return [(FOLDER_IPM_SUBTREE_VALID, ms.PR_IPM_SUBTREE_ENTRYID), (FOLDER_IPM_OUTBOX_VALID, ms.PR_IPM_OUTBOX_ENTRYID),
            (FOLDER_IPM_WASTEBASKET_VALID, ms.PR_IPM_WASTEBASKET_ENTRYID),
            (FOLDER_IPM_SENTMAIL_VALID, ms.PR_IPM_SENTMAIL_ENTRYID), (FOLDER_VIEWS_VALID, ms.PR_VIEWS_ENTRYID),
            (FOLDER_COMMON_VIEWS_VALID, ms.PR_COMMON_VIEWS_ENTRYID), (FOLDER_FINDER_VALID, ms.PR_FINDER_ENTRYID)]


def ipm_folders(emu, data, full: bool, subtree_name: str = "Top of Personal Folders") -> Dict[int, bytes]:
    """Make the store's IPM folders that it lacks, as HrValidateIPMSubtree does, and point the store's properties
    at them: the IPM subtree, Deleted Items, the views folders and the search root; when `full`, also the Inbox
    (the receive folder for IPM and for everything), Outbox and Sent Items. Returns the entry IDs of the folders
    made, by store property."""
    from . import mapistore as ms

    root = data.nodes[data.root]
    made: Dict[int, bytes] = {}

    def ensure(parent: "ms.Node", name: str, prop: Optional[int], kind: int = ms.FOLDER_GENERIC) -> "ms.Node":
        existing = data.props.get(prop) if prop else None
        node = data.node_of(existing) if existing else None
        if node is None:
            for nid in parent.folders:
                child = data.nodes.get(nid)
                if child is not None and str(ms.get(child.props, ms.PR_DISPLAY_NAME) or "") == name:
                    node = child
                    break
        if node is None:
            now = ms.filetime_now(emu)
            node = data.new_node("folder", parent.nid, {ms.PR_DISPLAY_NAME: name, ms.PR_FOLDER_TYPE: kind,
                                                        ms.PR_CREATION_TIME: now,
                                                        ms.PR_LAST_MODIFICATION_TIME: now})
            parent.folders.append(node.nid)
            ms.notify(emu, data, ms.fnevObjectCreated, node)
            if prop:
                made[prop] = data.entry_id(node.nid)
        if prop:
            data.props[prop] = data.entry_id(node.nid)
        return node

    subtree = ensure(root, subtree_name, ms.PR_IPM_SUBTREE_ENTRYID)
    ensure(subtree, "Deleted Items", ms.PR_IPM_WASTEBASKET_ENTRYID)
    if full:
        inbox = ensure(subtree, "Inbox", None)
        data.receive.setdefault("", inbox.nid)
        data.receive.setdefault("ipm", inbox.nid)
        data.receive.setdefault("report.ipm", inbox.nid)
        ensure(subtree, "Outbox", ms.PR_IPM_OUTBOX_ENTRYID)
        ensure(subtree, "Sent Items", ms.PR_IPM_SENTMAIL_ENTRYID)
    ensure(root, "IPM_VIEWS", ms.PR_VIEWS_ENTRYID)
    ensure(root, "IPM_COMMON_VIEWS", ms.PR_COMMON_VIEWS_ENTRYID)
    ensure(root, "Finder", ms.PR_FINDER_ENTRYID, ms.FOLDER_GENERIC)
    return made


@_mapi(195, 5)
def HrValidateIPMSubtree(emu, p_store, flags, p_count, p_values, p_error):
    """Make sure the store has its IPM folders, making those it lacks, and point the store's properties at them:
    the IPM subtree (Top of Personal Folders), Deleted Items, the views folders and the search root; with
    MAPI_FULL_IPM_TREE also the Inbox (the receive folder for IPM and for everything), Outbox and Sent Items.
    The folders made are given back as properties. Only for a store kept here."""
    from . import mapistore as ms

    store = objects(emu).get(p_store)
    if not isinstance(store, ms.StoreObject):
        emu.events.append(("HrValidateIPMSubtree", "not one of ours"))
        return 0x80040102
    data = store.data
    ipm_folders(emu, data, bool(flags & MAPI_FULL_IPM_TREE))
    # What it gives back is the store's folder properties, whether or not it made the folders: the mask of
    # those that are valid, then each entry ID (MAPI's documentation of HrValidateIPMSubtree).
    from .mapi import PT_ERROR, write_prop

    mask = FOLDER_IPM_INBOX_VALID if data.receive.get("ipm") in data.nodes else 0
    bits = _ipm_folder_bits()
    for bit, t in bits:
        if data.props.get(t) and data.node_of(data.props[t]) is not None:
            mask |= bit
    data.props[PR_VALID_FOLDER_MASK] = mask
    values = [(PR_VALID_FOLDER_MASK, mask)] + [(t, data.props.get(t)) for _, t in bits]
    if p_count:
        emu.put_u32(p_count, len(values))
    if p_values:
        array = emu.alloc(16 * len(values))
        for i, (t, value) in enumerate(values):
            if value is None:
                write_prop(emu, array + 16 * i, (t & 0xFFFF0000) | PT_ERROR, 0x8004010F)  # MAPI_E_NOT_FOUND
            else:
                write_prop(emu, array + 16 * i, t, value)
        emu.put_u32(p_values, array)
    if p_error:
        emu.put_u32(p_error, 0)
    return S_OK


# ----- setting up a profile, as a user would with the Control Panel's Mail and Fax -------------------------------

def setup_profile(emu, name: str, pst_path: str, display: str = "Personal Folders", default: bool = True) -> None:
    """A profile with one Personal Folders store in pst_path (and MAPISVC.INF's other default services left out),
    as a user would make it before starting Outlook."""
    from . import mapisvc

    create_profile(emu, name, default)
    hr, uid = mapisvc.create_service(emu, name, "MSPST MS")
    if hr & 0x80000000 or uid is None:
        raise RuntimeError(f"Personal Folders could not be added: {hr:#x}")
    mapisvc.configure_service(emu, name, uid, {PR_PST_PATH: pst_path, PR_DISPLAY_NAME_A: display})


def add_exchange_service(emu, profile: str, user: str, server: str = "EXCHANGE1", rules=None):
    """Add Microsoft Exchange Server (MAPISVC.INF's MSEMS) to a profile, as the profile wizard does, for `user`'s
    mailbox on `server`. Only its private store is stood in: a mailbox "Mailbox - user" whose folders the server
    already has (the IPM subtree "Top of Information Store", Inbox, Outbox, Sent Items, Deleted Items) and whose
    Inbox has a server rules table holding `rules` (rows as mapi.ExchangeModifyTable keeps them). Exchange's
    public folders, directory and transport have no stand-in. Returns the mailbox (a mapistore.StoreData)."""
    from . import mapistore, mapisvc

    hr, uid = mapisvc.create_service(emu, profile, "MSEMS")
    if hr & 0x80000000 or uid is None:
        raise RuntimeError(f"Microsoft Exchange Server could not be added: {hr:#x}")
    mapisvc.configure_service(emu, profile, uid, {PR_PROFILE_HOME_SERVER: server, PR_PROFILE_USER: user})
    data = mapistore.create_store(emu, f"Mailbox - {user}", provider_dll="emsmdb.dll",
                                  mdb_provider=EXCHANGE_PRIVATE_STORE, support_mask=EXCHANGE_SUPPORT_MASK,
                                  server_rules=list(rules or []))
    ipm_folders(emu, data, True, "Top of Information Store")
    for puid, props in mapisvc.providers(emu, profile, uid):
        if props.get(PR_MDB_PROVIDER) == EXCHANGE_PRIVATE_STORE:
            mailboxes(emu)[puid] = data.uid
    return data
