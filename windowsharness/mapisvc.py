"""Message services: MAPISVC.INF, and IMsgServiceAdmin over a profile.

MAPISVC.INF lists the services MAPI can put in a profile ([Services]), and for each service and provider the
properties its profile sections start with. Office Setup writes it line by line (wmsset32.dll's AddMapiSvcLine,
"section=key=value"); build_inf replays those lines from a Setup table (.stf). Properties are named
(PR_DISPLAY_NAME=...) or given by tag in hex (34140102=...), with binary and PT_LONG values in hex bytes in
memory order, and flag names joined by "|".

CreateMsgService makes a profile section for the service and one for each of its providers, from MAPISVC.INF,
each with the service's PR_SERVICE_UID; providers get a PR_PROVIDER_UID of their own. A service's own DLL is not
run: SERVICE_ENTRIES names a Python stand-in for its ServiceEntry, which configures it (ConfigureMsgService).
"""

from __future__ import annotations

import os
import struct
from typing import Callable, Dict, List, Optional, Tuple

from .mapi import INTERFACES, MAPI_E_NOT_FOUND, MapiObject, S_OK, Table
from . import mapisys

PR_DISPLAY_NAME = 0x3001001E
PR_PROVIDER_DISPLAY = 0x3006001E
PR_RESOURCE_FLAGS = 0x30090003
PR_PROVIDER_DLL_NAME = 0x300A001E
PR_PROVIDER_UID = 0x300C0102
PR_PROVIDER_ORDINAL = 0x300D0003
PR_SERVICE_NAME = 0x3D09001E
PR_SERVICE_DLL_NAME = 0x3D0A001E
PR_SERVICE_ENTRY_NAME = 0x3D0B001E
PR_SERVICE_UID = 0x3D0C0102
PR_SERVICE_EXTRA_UIDS = 0x3D0D0102
PR_SERVICES = 0x3D0E0102
PR_SERVICE_SUPPORT_FILES = 0x3D0F101E
PR_SERVICE_DELETE_FILES = 0x3D10101E
PR_RESOURCE_METHODS = 0x3E020003
PR_RESOURCE_TYPE = 0x3E030003
PR_MDB_PROVIDER = 0x34140102
PR_INSTANCE_KEY = 0x0FF60102
PR_ROWID = 0x30000003

NAMED_TAGS = {
    "PR_DISPLAY_NAME": PR_DISPLAY_NAME, "PR_PROVIDER_DISPLAY": PR_PROVIDER_DISPLAY,
    "PR_RESOURCE_FLAGS": PR_RESOURCE_FLAGS, "PR_PROVIDER_DLL_NAME": PR_PROVIDER_DLL_NAME,
    "PR_SERVICE_DLL_NAME": PR_SERVICE_DLL_NAME, "PR_SERVICE_ENTRY_NAME": PR_SERVICE_ENTRY_NAME,
    "PR_SERVICE_SUPPORT_FILES": PR_SERVICE_SUPPORT_FILES, "PR_SERVICE_DELETE_FILES": PR_SERVICE_DELETE_FILES,
    "PR_RESOURCE_METHODS": PR_RESOURCE_METHODS, "PR_RESOURCE_TYPE": PR_RESOURCE_TYPE,
    "PR_MDB_PROVIDER": PR_MDB_PROVIDER,
}
NAMED_VALUES = {
    "SERVICE_DEFAULT_STORE": 0x1, "SERVICE_SINGLE_COPY": 0x2, "SERVICE_CREATE_WITH_STORE": 0x4,
    "SERVICE_PRIMARY_IDENTITY": 0x8, "SERVICE_NO_PRIMARY_IDENTITY": 0x20,
    "STATUS_DEFAULT_OUTBOUND": 0x1, "STATUS_DEFAULT_STORE": 0x2, "STATUS_PRIMARY_IDENTITY": 0x4,
    "STATUS_SIMPLE_STORE": 0x8, "STATUS_XP_PREFER_LAST": 0x10, "STATUS_NO_PRIMARY_IDENTITY": 0x20,
    "STATUS_NO_DEFAULT_STORE": 0x40, "STATUS_TEMP_SECTION": 0x80, "STATUS_OWN_STORE": 0x100,
    "HOOK_INBOUND": 0x200, "HOOK_OUTBOUND": 0x400, "STATUS_NEED_IPM_TREE": 0x800,
    "STATUS_PRIMARY_STORE": 0x1000, "STATUS_SECONDARY_STORE": 0x2000,
    "STATUS_VALIDATE_STATE": 0x1, "STATUS_SETTINGS_DIALOG": 0x2, "STATUS_CHANGE_PASSWORD": 0x4,  # PR_RESOURCE_METHODS
    "STATUS_FLUSH_QUEUES": 0x8,
    "MAPI_STORE_PROVIDER": 33, "MAPI_AB": 34, "MAPI_AB_PROVIDER": 35, "MAPI_TRANSPORT_PROVIDER": 36,
    "MAPI_SPOOLER": 37, "MAPI_PROFILE_PROVIDER": 38, "MAPI_SUBSYSTEM": 39, "MAPI_HOOK_PROVIDER": 40,
}
MAPI_STORE_PROVIDER, MAPI_AB_PROVIDER, MAPI_TRANSPORT_PROVIDER = 33, 35, 36
MAPI_E_NOT_FOUND_SERVICE = MAPI_E_NOT_FOUND
MAPI_E_NO_SUPPORT = 0x80040102
MAPI_E_USER_CANCEL = 0x80040113
MAPI_E_UNCONFIGURED = 0x8004011C
SERVICE_UI_ALLOWED, SERVICE_UI_ALWAYS = 0x10, 0x2

INTERFACES.setdefault("IMsgServiceAdmin", [
    ("QueryInterface", 3), ("AddRef", 1), ("Release", 1), ("GetLastError", 4), ("GetMsgServiceTable", 3),
    ("CreateMsgService", 5), ("DeleteMsgService", 2), ("CopyMsgService", 8), ("RenameMsgService", 4),
    ("ConfigureMsgService", 6), ("OpenProfileSection", 5), ("MsgServiceTransportOrder", 4),
    ("AdminProviders", 4), ("SetPrimaryIdentity", 3), ("GetProviderTable", 3)])
INTERFACES.setdefault("IProviderAdmin", [
    ("QueryInterface", 3), ("AddRef", 1), ("Release", 1), ("GetLastError", 4), ("GetProviderTable", 3),
    ("CreateProvider", 6), ("DeleteProvider", 2), ("OpenProfileSection", 5)])


# ----- MAPISVC.INF --------------------------------------------------------------------------------------------------

def build_inf(stf_text: str) -> str:
    """MAPISVC.INF as Office Setup writes it: each AddMapiSvcLine "section=key=value" in the table, in order,
    setting that key as WritePrivateProfileString does (a later line replaces an earlier one's value)."""
    import re

    sections: Dict[str, Dict[str, str]] = {}
    for line in re.findall(r'AddMapiSvcLine"", ""([^"]*)', stf_text):
        section, _, rest = line.partition("=")
        key, _, value = rest.partition("=")
        entries = sections.setdefault(section, {})
        existing = next((k for k in entries if k.lower() == key.lower()), None)
        entries[existing or key] = value
    out = []
    for section, entries in sections.items():
        out.append(f"[{section}]")
        out.extend(f"{k}={v}" for k, v in entries.items())
        out.append("")
    return "\r\n".join(out)


def inf_path(emu) -> str:
    from .filesystem import system_directory

    return system_directory(emu).upper() + "\\MAPISVC.INF"


def install_inf(emu, text: str) -> None:
    emu.files[inf_path(emu)] = bytearray(text.encode("cp1252"))


def read_inf(emu) -> Dict[str, Dict[str, str]]:
    data = emu.files.get(inf_path(emu))
    sections: Dict[str, Dict[str, str]] = {}
    if data is None:
        return sections
    current = None
    for raw in bytes(data).decode("cp1252", "replace").splitlines():
        line = raw.strip()
        if line.startswith("[") and line.endswith("]"):
            current = sections.setdefault(line[1:-1], {})
        elif current is not None and "=" in line and not line.startswith(";"):
            k, _, v = line.partition("=")
            current[k.strip()] = v.strip()
    return sections


def _section(inf, name: str) -> Optional[Dict[str, str]]:
    return next((v for k, v in inf.items() if k.lower() == name.lower()), None)


def _inf_value(tag: int, text: str):
    kind = tag & 0xFFFF
    if kind == 0x001E:
        return text
    if kind == 0x101E:
        return [part.strip() for part in text.split(",") if part.strip()]  # written comma-separated
    if kind == 0x0003:
        if all(part.strip() in NAMED_VALUES for part in text.split("|")):
            value = 0
            for part in text.split("|"):
                value |= NAMED_VALUES[part.strip()]
            return value
        try:
            return struct.unpack("<I", bytes.fromhex(text)[:4].ljust(4, b"\0"))[0]
        except ValueError:
            return int(text, 0)
    if kind == 0x0102:
        return bytes.fromhex(text)
    if kind == 0x000B:
        return 1 if text.strip() not in ("0", "", "00000000") else 0
    return text


def inf_props(entries: Dict[str, str]) -> Dict[int, object]:
    props = {}
    for key, value in entries.items():
        tag = NAMED_TAGS.get(key.upper())
        if tag is None:
            try:
                tag = int(key, 16)
            except ValueError:
                continue  # Providers, Sections, UID, WIZARD_ENTRY_NAME: not properties
        props[tag] = _inf_value(tag, value)
    return props


# ----- services in a profile ------------------------------------------------------------------------------------------

def _new_uid(emu) -> bytes:
    """A new MAPIUID: random as MAPI's are, but repeatable from run to run."""
    count = emu.state.get("mapi_uid_count", 0) + 1
    emu.state["mapi_uid_count"] = count
    return struct.pack("<I", 0x4D415049) + struct.pack("<I", count) + bytes.fromhex("0000aa0037d96e00")


def _sections(emu, profile: str) -> Dict[bytes, Dict[int, object]]:
    reg = mapisys._registry()
    base = mapisys._key(profile)
    out = {}
    for name in reg._subkeys(emu, base):
        try:
            uid = bytes.fromhex(name)
        except ValueError:
            continue
        if len(uid) == 16:
            out[uid] = mapisys.section(emu, profile, uid)
    return out


def services(emu, profile: str) -> List[Tuple[bytes, Dict[int, object]]]:
    """(UID, properties) of each message service in the profile, in the order they were added."""
    found = [(uid, props) for uid, props in _sections(emu, profile).items()
             if PR_SERVICE_NAME in props and props.get(PR_SERVICE_UID) == uid]
    return sorted(found, key=lambda e: e[1].get(PR_PROVIDER_ORDINAL, 0))


def providers(emu, profile: str, service_uid: Optional[bytes] = None) -> List[Tuple[bytes, Dict[int, object]]]:
    found = [(uid, props) for uid, props in _sections(emu, profile).items()
             if PR_RESOURCE_TYPE in props and PR_SERVICE_UID in props and props[PR_SERVICE_UID] != uid
             and (service_uid is None or props[PR_SERVICE_UID] == service_uid)]
    return sorted(found, key=lambda e: e[1].get(PR_PROVIDER_ORDINAL, 0))


# A service's ServiceEntry, as Python: (emu, profile, service UID, context, props {tag: value}) -> HRESULT.
# context is MSG_SERVICE_CREATE (2), MSG_SERVICE_CONFIGURE (3), MSG_SERVICE_DELETE (4), MSG_SERVICE_INSTALL (1).
SERVICE_ENTRIES: Dict[str, Callable] = {"MSPST MS": mapisys._pst_entry}
MSG_SERVICE_INSTALL, MSG_SERVICE_CREATE, MSG_SERVICE_CONFIGURE, MSG_SERVICE_DELETE = 1, 2, 3, 4


def create_service(emu, profile: str, name: str, display: Optional[str] = None) -> Tuple[int, Optional[bytes]]:
    inf = read_inf(emu)
    entries = _section(inf, name)
    if entries is None:
        return MAPI_E_NOT_FOUND, None
    uid = _new_uid(emu)
    order = len(_sections(emu, profile)) + 1
    props = inf_props(entries)
    props.update({PR_SERVICE_NAME: name, PR_SERVICE_UID: uid, PR_PROVIDER_ORDINAL: order})
    if display:
        props[PR_DISPLAY_NAME] = display
    props.setdefault(PR_DISPLAY_NAME, (_section(inf, "Services") or {}).get(name, name))
    mapisys.set_section(emu, profile, uid, props)
    for i, provider in enumerate(p.strip() for p in entries.get("Providers", "").split(",") if p.strip()):
        pentries = _section(inf, provider) or {}
        pprops = inf_props(pentries)
        puid = _new_uid(emu)
        pprops.update({PR_SERVICE_UID: uid, PR_PROVIDER_UID: puid, PR_PROVIDER_ORDINAL: order * 100 + i,
                       PR_SERVICE_NAME: name})
        mapisys.set_section(emu, profile, puid, pprops)
    for extra in (p.strip() for p in entries.get("Sections", "").split(",") if p.strip()):
        sentries = _section(inf, extra) or {}
        suid = bytes.fromhex(sentries["UID"]) if "UID" in sentries else _new_uid(emu)
        mapisys.set_section(emu, profile, suid, inf_props(sentries))
    entry = SERVICE_ENTRIES.get(name.upper())
    if entry is not None:
        hr = entry(emu, profile, uid, MSG_SERVICE_CREATE, {})
        if hr & 0x80000000:
            return hr, uid
    emu.events.append(("CreateMsgService", profile, name))
    return S_OK, uid


def configure_service(emu, profile: str, uid: bytes, props: Dict[int, object]) -> int:
    sections = _sections(emu, profile)
    service = sections.get(uid)
    if service is None or PR_SERVICE_NAME not in service:
        return MAPI_E_NOT_FOUND
    entry = SERVICE_ENTRIES.get(str(service[PR_SERVICE_NAME]).upper())
    if entry is None:
        # a service with no stand-in keeps what it is given in its own section
        mapisys.set_section(emu, profile, uid, props)
        return S_OK
    return entry(emu, profile, uid, MSG_SERVICE_CONFIGURE, props)


def delete_service(emu, profile: str, uid: bytes) -> int:
    reg = mapisys._registry()
    doomed = [u for u, p in _sections(emu, profile).items() if p.get(PR_SERVICE_UID) == uid or u == uid]
    if uid not in doomed:
        return MAPI_E_NOT_FOUND
    for u in doomed:
        key = reg._find(emu, mapisys._key(profile, u.hex()))
        if key is not None:
            reg.table(emu).pop(key, None)
    return S_OK


# ----- IMsgServiceAdmin ------------------------------------------------------------------------------------------------

class ServiceAdmin(MapiObject):
    interface = "IMsgServiceAdmin"

    def __init__(self, emu, profile: str):
        super().__init__(emu)
        self.profile = profile

    def GetLastError(self, emu, hr, flags, p_error):
        emu.put_u32(p_error, 0)
        return S_OK

    def GetMsgServiceTable(self, emu, flags, p_out):
        rows = []
        for i, (uid, props) in enumerate(services(emu, self.profile)):
            row = {k: v for k, v in props.items() if k in (PR_DISPLAY_NAME, PR_SERVICE_NAME, PR_SERVICE_UID,
                                                           PR_RESOURCE_FLAGS, PR_SERVICE_DLL_NAME,
                                                           PR_SERVICE_ENTRY_NAME)}
            row.update({PR_INSTANCE_KEY: uid, PR_ROWID: i})
            rows.append(row)
        emu.put_u32(p_out, Table(emu, rows).address)
        return S_OK

    def CreateMsgService(self, emu, p_service, p_display, ui_param, flags):
        name = mapisys._ansi(emu, p_service)
        display = mapisys._ansi(emu, p_display) if p_display else None
        hr, uid = create_service(emu, self.profile, name, display)
        self.last_uid = uid
        return hr

    def DeleteMsgService(self, emu, p_uid):
        return delete_service(emu, self.profile, emu.read(p_uid, 16))

    def RenameMsgService(self, emu, p_uid, flags, p_name):
        uid = emu.read(p_uid, 16)
        if uid not in dict(services(emu, self.profile)):
            return MAPI_E_NOT_FOUND
        mapisys.set_section(emu, self.profile, uid, {PR_DISPLAY_NAME: mapisys._ansi(emu, p_name)})
        return S_OK

    def ConfigureMsgService(self, emu, p_uid, ui_param, flags, count, p_props):
        from .mapi import read_prop

        uid = emu.read(p_uid, 16)
        props = dict(read_prop(emu, p_props + 16 * i) for i in range(count)) if p_props else {}
        emu.events.append(("IMsgServiceAdmin::ConfigureMsgService", uid.hex(), hex(flags),
                           {hex(k): v for k, v in props.items()}))
        return configure_service(emu, self.profile, uid, props)

    def OpenProfileSection(self, emu, p_uid, p_iid, flags, p_out):
        from .mapisys import ProfileSectionObject

        uid = emu.read(p_uid, 16) if p_uid else mapisys.GLOBAL_SECTION
        emu.put_u32(p_out, ProfileSectionObject(emu, self.profile, uid).address)
        return S_OK

    def MsgServiceTransportOrder(self, emu, count, p_uids, flags):
        return S_OK

    def AdminProviders(self, emu, p_uid, flags, p_out):
        emu.put_u32(p_out, ProviderAdmin(emu, self.profile, emu.read(p_uid, 16)).address)
        return S_OK

    def SetPrimaryIdentity(self, emu, p_uid, flags):
        return S_OK

    def GetProviderTable(self, emu, flags, p_out):
        emu.put_u32(p_out, Table(emu, _provider_rows(emu, self.profile, None)).address)
        return S_OK


def _provider_rows(emu, profile, service_uid):
    rows = []
    for i, (uid, props) in enumerate(providers(emu, profile, service_uid)):
        row = dict(props)
        row.update({PR_INSTANCE_KEY: uid, PR_ROWID: i})
        rows.append(row)
    return rows


class ProviderAdmin(MapiObject):
    interface = "IProviderAdmin"

    def __init__(self, emu, profile: str, service_uid: bytes):
        super().__init__(emu)
        self.profile, self.service_uid = profile, service_uid

    def GetLastError(self, emu, hr, flags, p_error):
        emu.put_u32(p_error, 0)
        return S_OK

    def GetProviderTable(self, emu, flags, p_out):
        emu.put_u32(p_out, Table(emu, _provider_rows(emu, self.profile, self.service_uid)).address)
        return S_OK

    def OpenProfileSection(self, emu, p_uid, p_iid, flags, p_out):
        from .mapisys import ProfileSectionObject

        uid = emu.read(p_uid, 16) if p_uid else self.service_uid
        emu.put_u32(p_out, ProfileSectionObject(emu, self.profile, uid).address)
        return S_OK
