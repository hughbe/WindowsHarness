"""Stand-ins for MAPI: the MAPI32 calls and the objects a MAPI client uses.

Outlook 97's Rules Wizard (RULESWIZ.DLL) is a MAPI client. Its imports from
MAPI32 are by ordinal, named here as "MAPI32#n". The objects it is given
(a session, a profile section, ...) are fake COM objects built by
`MapiObject`: each has a real vtable in emulated memory whose slots are
stubs, so the program calls them as it would call MAPI's own. A method this
module doesn't implement records the call in `emu.events` and returns
MAPI_E_NO_SUPPORT.

Properties are kept in Python, as {tag: value}: bytes for PT_BINARY, str for
PT_STRING8, int for PT_LONG and PT_BOOLEAN.
"""

from __future__ import annotations

import struct
from dataclasses import dataclass, field
from typing import Callable, Dict, List, Optional, Tuple

from .winapi import HANDLERS

S_OK = 0
E_NOINTERFACE = 0x80004002
MAPI_E_NO_SUPPORT = 0x80040102
MAPI_E_NOT_FOUND = 0x8004010F
MAPI_E_USER_CANCEL = 0x80040113
MAPI_E_INVALID_PARAMETER = 0x80070057
MAPI_W_ERRORS_RETURNED = 0x00040380

PT_I2 = 0x0002
PT_LONG = 0x0003
PT_SYSTIME = 0x0040
PT_BOOLEAN = 0x000B
PT_ERROR = 0x000A
PT_STRING8 = 0x001E
PT_BINARY = 0x0102
PT_MV_STRING8 = 0x101E

PR_PROFILE_NAME = 0x3D12001E

# Interfaces in vtable order: (method, stdcall argument count including this).
_IUNKNOWN = [("QueryInterface", 3), ("AddRef", 1), ("Release", 1)]
_IMAPIPROP = _IUNKNOWN + [
    ("GetLastError", 4), ("SaveChanges", 2), ("GetProps", 5), ("GetPropList", 3), ("OpenProperty", 6),
    ("SetProps", 4), ("DeleteProps", 3), ("CopyTo", 10), ("CopyProps", 8), ("GetNamesFromIDs", 6),
    ("GetIDsFromNames", 5),
]
INTERFACES: Dict[str, List[Tuple[str, int]]] = {
    "IMAPISession": _IUNKNOWN + [
        ("GetLastError", 4), ("GetMsgStoresTable", 3), ("OpenMsgStore", 7), ("OpenAddressBook", 5),
        ("OpenProfileSection", 5), ("GetStatusTable", 3), ("OpenEntry", 7), ("CompareEntryIDs", 7),
        ("Advise", 6), ("Unadvise", 2), ("MessageOptions", 6), ("QueryDefaultMessageOpt", 4),
        ("EnumAdrTypes", 4), ("QueryIdentity", 3), ("Logoff", 4), ("SetDefaultStore", 4),
        ("AdminServices", 3), ("ShowForm", 13), ("PrepareForm", 4),
    ],
    "IMAPITable": _IUNKNOWN + [
        ("GetLastError", 4), ("Advise", 4), ("Unadvise", 2), ("GetStatus", 3), ("SetColumns", 3),
        ("QueryColumns", 3), ("GetRowCount", 3), ("SeekRow", 4), ("SeekRowApprox", 3), ("QueryPosition", 4),
        ("FindRow", 4), ("Restrict", 3), ("CreateBookmark", 2), ("FreeBookmark", 2), ("SortTable", 3),
        ("QuerySortOrder", 2), ("QueryRows", 4), ("Abort", 1), ("ExpandRow", 7), ("CollapseRow", 5),
        ("WaitForCompletion", 4), ("GetCollapseState", 5), ("SetCollapseState", 5),
    ],
    "IProfSect": _IMAPIPROP,
    "IMailUser": _IMAPIPROP,
    "IMessage": _IMAPIPROP + [
        ("GetAttachmentTable", 3), ("OpenAttach", 5), ("CreateAttach", 5), ("DeleteAttach", 5),
        ("GetRecipientTable", 3), ("ModifyRecipients", 3), ("SubmitMessage", 2), ("SetReadFlag", 2),
    ],
    "IMsgStore": _IMAPIPROP + [
        ("Advise", 6), ("Unadvise", 2), ("CompareEntryIDs", 7), ("OpenEntry", 7), ("SetReceiveFolder", 5),
        ("GetReceiveFolder", 6), ("GetReceiveFolderTable", 3), ("StoreLogoff", 2), ("AbortSubmit", 4),
        ("GetOutgoingQueue", 3), ("SetLockState", 3), ("FinishedMsg", 4), ("NotifyNewMail", 2),
    ],
    "IMAPIFolder": _IMAPIPROP + [
        ("GetContentsTable", 3), ("GetHierarchyTable", 3), ("OpenEntry", 7), ("SetSearchCriteria", 4),
        ("GetSearchCriteria", 5), ("CreateMessage", 4), ("CopyMessages", 7), ("DeleteMessages", 5),
        ("CreateFolder", 7), ("CopyFolder", 9), ("DeleteFolder", 6), ("SetReadFlags", 6),
        ("GetMessageStatus", 5), ("SetMessageStatus", 6), ("SaveContentsSort", 3), ("EmptyFolder", 5),
    ],
    # Forms (MAPIFORM.H): the form manager MAPIOpenFormMgr gives, and the description of one form.
    "IMAPIFormMgr": _IUNKNOWN + [
        ("GetLastError", 4), ("LoadForm", 9), ("ResolveMessageClass", 5), ("ResolveMultipleMessageClasses", 5),
        ("CalcFormPropSet", 4), ("CreateForm", 5), ("SelectForm", 6), ("SelectMultipleForms", 7),
        ("SelectFormContainer", 4), ("OpenFormContainer", 4), ("PrepareForm", 4), ("IsInConflict", 5),
    ],
    "IMAPIFormInfo": _IMAPIPROP + [
        ("CalcFormPropSet", 3), ("CalcVerbSet", 3), ("MakeIconFromBinary", 3), ("SaveForm", 2),
        ("OpenFormContainer", 2),
    ],
    # A custom action's object (RULESWIZ.DLL asks for {00020E11-0000-0000-C000-000000000046}). The method names
    # are the harness's; the argument counts, with `this`, are from Outlook 97's calls.
    "ICustomAction": _IUNKNOWN + [
        ("Install", 3), ("Uninstall", 1), ("ChooseValue", 6), ("Method18", 2), ("Run", 5),
    ],
    "IAddrBook": _IMAPIPROP + [
        ("OpenEntry", 7), ("CompareEntryIDs", 7), ("Advise", 6), ("Unadvise", 2), ("CreateOneOff", 7),
        ("NewEntry", 9), ("ResolveName", 5), ("Address", 4), ("Details", 10), ("RecipOptions", 5),
        ("QueryDefaultRecipOpt", 6), ("GetPAB", 3), ("SetPAB", 3), ("GetDefaultDir", 3), ("SetDefaultDir", 3),
        ("GetSearchPath", 4), ("SetSearchPath", 3), ("PrepareRecips", 4),
    ],
    # Exchange client extensions are given one of these by their host (Outlook).
    "IExchExtCallback": _IUNKNOWN + [  # argument counts include `this` (EXCHEXT.H)
        ("GetVersion", 3), ("GetWindow", 2), ("GetMenu", 2), ("GetToolbar", 3), ("GetSession", 3),
        ("GetObject", 3), ("GetSelectionCount", 2), ("GetSelectionItem", 9), ("GetMenuPos", 6),
        ("GetSharedExtsDir", 4), ("GetRecipients", 2), ("SetRecipients", 2), ("GetNewMessageSite", 8),
        ("RegisterModeless", 3), ("ChooseFolder", 2),
    ],
    "IMAPIProp": _IMAPIPROP,
    "IMAPIAdviseSink": _IUNKNOWN + [("OnNotify", 3)],
    "IDispatch": _IUNKNOWN + [("GetTypeInfoCount", 2), ("GetTypeInfo", 4), ("GetIDsOfNames", 6), ("Invoke", 9)],
    # A deferred action message's PR_CLIENT_ACTIONS, opened with OpenProperty (EDKMDB.H).
    "IExchangeRuleAction": _IUNKNOWN + [("ActionCount", 2), ("GetAction", 4)],
    # Exchange's rules table on a folder (PR_RULES_TABLE), from EDKMDB.H.
    "IExchangeModifyTable": _IUNKNOWN + [("GetLastError", 4), ("GetTable", 3), ("ModifyTable", 3)],
}


def install(emu) -> None:
    """Build one vtable per interface. Call it once, before a snapshot is taken: the vtables then
    survive every restore, and the stub slots they use are never used up."""
    if "_mapi_vtables" in emu.__dict__:
        return
    vtables = {}
    for iface, methods in INTERFACES.items():
        slots = [emu.add_stub("MAPI", f"{iface}::{name}", _dispatch(iface, name), nargs) for name, nargs in methods]
        vtables[iface] = emu.alloc_bytes(struct.pack(f"<{len(slots)}I", *slots))
    emu._mapi_vtables = vtables


def _dispatch(iface: str, name: str) -> Callable:
    def fn(emu, this, *args):
        obj = objects(emu).get(this)
        method = getattr(obj, name, None) if obj is not None else None
        if method is None:
            emu.events.append((f"{iface}::{name}", args))
            return MAPI_E_NO_SUPPORT
        return method(emu, *args)

    return fn


class MapiObject:
    """A fake MAPI object. Subclasses implement methods by name, as Python methods taking (emu, *args)
    without `this`. Properties live in self.props. `install(emu)` must have run."""

    interface = "IMAPIProp"

    def __init__(self, emu, props: Optional[Dict[int, object]] = None):
        self.emu = emu
        self.props: Dict[int, object] = dict(props or {})
        self.refs = 1
        self.address = emu.alloc(16)
        emu.put_u32(self.address, emu._mapi_vtables[self.interface])
        objects(emu)[self.address] = self

    # IUnknown
    def QueryInterface(self, emu, iid, p_out):
        emu.put_u32(p_out, self.address)
        self.refs += 1
        return S_OK

    def AddRef(self, emu):
        self.refs += 1
        return self.refs

    def Release(self, emu):
        self.refs -= 1
        return max(self.refs, 0)

    # IMAPIProp
    def GetProps(self, emu, p_tags, flags, p_count, p_props):
        if not p_tags:
            tags = list(self.props)
        else:
            n = emu.u32(p_tags)
            tags = list(struct.unpack(f"<{n}I", emu.read(p_tags + 4, 4 * n)))
        array = emu.alloc(16 * len(tags))
        missing = False
        for i, tag in enumerate(tags):
            value = self._find(tag)
            if value is None:
                missing = True
                write_prop(emu, array + 16 * i, (tag & 0xFFFF0000) | PT_ERROR, MAPI_E_NOT_FOUND)
            else:
                write_prop(emu, array + 16 * i, tag, value)
        emu.put_u32(p_count, len(tags))
        emu.put_u32(p_props, array)
        return MAPI_W_ERRORS_RETURNED if missing else S_OK

    def SetProps(self, emu, count, p_props, p_problems):
        for i in range(count):
            tag, value = read_prop(emu, p_props + 16 * i)
            self.props[tag] = value
            emu.events.append((f"{self.interface}::SetProps", tag))
            if isinstance(self, Message):
                actions(emu).append(("SetProps", tag, value))
        if p_problems:
            emu.put_u32(p_problems, 0)
        return S_OK

    def DeleteProps(self, emu, p_tags, p_problems):
        n = emu.u32(p_tags)
        for tag in struct.unpack(f"<{n}I", emu.read(p_tags + 4, 4 * n)):
            self.props.pop(tag, None)
            if isinstance(self, Message):
                actions(emu).append(("DeleteProps", tag))
        if p_problems:
            emu.put_u32(p_problems, 0)
        return S_OK

    def GetIDsFromNames(self, emu, count, p_names, flags, p_out):
        """Named properties get IDs from 0x8000 up, the same in every object of the run, as in one store."""
        names = emu.__dict__.setdefault("_named_props", {})
        ids = []
        for i in range(count):
            p = emu.u32(p_names + 4 * i)
            guid = emu.read(emu.u32(p), 16) if emu.u32(p) else b""
            kind = emu.u32(p + 4)
            if kind == 0:  # MNID_ID
                key = (guid, 0, emu.u32(p + 8))
            else:  # MNID_STRING
                from .winapi import lstrlenW

                text = emu.u32(p + 8)
                key = (guid, 1, emu.read(text, 2 * lstrlenW(emu, text)).decode("utf-16-le"))
            if key not in names:
                names[key] = 0x8000 + len(names)
            ids.append(names[key] << 16)
        array = emu.alloc(4 + 4 * count)
        emu.write(array, struct.pack(f"<I{count}I", count, *ids))
        emu.put_u32(p_out, array)
        emu.events.append(("GetIDsFromNames", [(k[0].hex(), k[2], hex(names[k])) for k in names]))
        return S_OK

    def SaveChanges(self, emu, flags):
        emu.events.append((f"{self.interface}::SaveChanges", flags))
        return S_OK

    def _find(self, tag):
        if tag in self.props:
            return self.props[tag]
        return None


class ProfileSection(MapiObject):
    interface = "IProfSect"


class Table(MapiObject):
    """A MAPI table over rows of properties ({tag: value} each). Rows come back with the columns set by
    SetColumns, or every property of the row before that. Restrict keeps the rows matches() accepts; each
    restriction replaces the last and applies to all the table's rows, as in MAPI. FindRow finds nothing.
    Both are recorded in emu.events."""

    interface = "IMAPITable"

    def __init__(self, emu, rows: Optional[List[Dict[int, object]]] = None):
        super().__init__(emu)
        self.rows = list(rows or [])
        self.all_rows = self.rows  # what a restriction is applied to
        self.columns: Optional[List[int]] = None
        self.position = 0

    def Advise(self, emu, mask, p_sink, p_connection):
        """Keep the advise sink, so notify_table can call it, as the store would when the table changes."""
        self.sinks = getattr(self, "sinks", []) + [(mask, p_sink)]
        emu.events.append(("IMAPITable::Advise", hex(mask)))
        emu.put_u32(p_connection, len(self.sinks))
        return S_OK

    def Unadvise(self, emu, connection):
        return S_OK

    def notify_row_added(self, emu, row: Dict[int, object]) -> None:
        """Add a row and tell every advise sink, as the store does: one NOTIFICATION (64 bytes on x86) of type
        fnevTableModified (0x100) whose TABLE_NOTIFICATION is TABLE_ROW_ADDED (3) with the row's properties."""
        self.rows.append(dict(row))
        if self.all_rows is not self.rows:
            self.all_rows.append(dict(row))
        tags = self.columns if self.columns is not None else list(row)
        props = emu.alloc(16 * max(len(tags), 1))
        for j, tag in enumerate(tags):
            value = row.get(tag)
            if value is None:
                write_prop(emu, props + 16 * j, (tag & 0xFFFF0000) | PT_ERROR, MAPI_E_NOT_FOUND)
            else:
                write_prop(emu, props + 16 * j, tag, value)
        n = emu.alloc(64)
        emu.write(n, struct.pack("<II", 0x100, 0) + struct.pack("<II", 3, 0) + bytes(32) + struct.pack("<III", 0, len(tags), props))
        for mask, sink in getattr(self, "sinks", []):
            if mask & 0x100:
                emu.call(emu.u32(emu.u32(sink) + 12), sink, 1, n)  # IMAPIAdviseSink::OnNotify

    def SetColumns(self, emu, p_tags, flags):
        n = emu.u32(p_tags)
        self.columns = list(struct.unpack(f"<{n}I", emu.read(p_tags + 4, 4 * n)))
        emu.events.append(("IMAPITable::SetColumns", [hex(c) for c in self.columns]))
        return S_OK

    def GetRowCount(self, emu, flags, p_count):
        emu.put_u32(p_count, len(self.rows))
        return S_OK

    def SeekRow(self, emu, origin, count, p_sought):
        start = {0: 0, 1: self.position, 2: len(self.rows)}.get(origin, 0)  # BOOKMARK_BEGINNING/CURRENT/END
        new = max(0, min(len(self.rows), start + _signed32(count)))
        if p_sought:
            emu.put_u32(p_sought, (new - start) & 0xFFFFFFFF)
        self.position = new
        return S_OK

    def QueryRows(self, emu, count, flags, p_rows):
        rows = self.rows[self.position : self.position + _signed32(count)]
        if not flags & 1:  # TBL_NOADVANCE
            self.position += len(rows)
        rowset = emu.alloc(4 + 12 * len(rows))
        emu.put_u32(rowset, len(rows))
        for i, row in enumerate(rows):
            tags = self.columns if self.columns is not None else list(row)
            props = emu.alloc(16 * max(len(tags), 1))
            for j, tag in enumerate(tags):
                value = row.get(tag)
                if value is None:
                    write_prop(emu, props + 16 * j, (tag & 0xFFFF0000) | PT_ERROR, MAPI_E_NOT_FOUND)
                else:
                    write_prop(emu, props + 16 * j, tag, value)
            emu.write(rowset + 4 + 12 * i, struct.pack("<III", 0, len(tags), props))
        emu.put_u32(p_rows, rowset)
        return S_OK

    def FindRow(self, emu, p_restriction, origin, flags):
        emu.events.append(("IMAPITable::FindRow", p_restriction, origin, flags))
        return MAPI_E_NOT_FOUND

    def Restrict(self, emu, p_restriction, flags):
        """Keep the rows the restriction matches (matches()), or every row if it can't be evaluated."""
        restriction = read_restriction(emu, p_restriction) if p_restriction else None
        emu.events.append(("IMAPITable::Restrict", restriction, flags))
        self.rows = list(self.all_rows)
        if restriction is not None:
            try:
                self.rows = [row for row in self.all_rows if matches(row, restriction)]
            except ValueError:
                pass
        self.position = 0
        return S_OK

    def FindRow(self, emu, p_restriction, bookmark, flags):
        """Move to the first row the restriction matches, from the start (BOOKMARK_BEGINNING, 0) or the current
        row; MAPI_E_NOT_FOUND if none does. Only forward searches."""
        restriction = read_restriction(emu, p_restriction)
        emu.events.append(("IMAPITable::FindRow", restriction, bookmark, flags))
        start = 0 if bookmark == 0 else self.position
        for i in range(start, len(self.rows)):
            if matches(self.rows[i], restriction):
                self.position = i
                return S_OK
        return MAPI_E_NOT_FOUND


def _signed32(v: int) -> int:
    return v - (1 << 32) if v & 0x80000000 else v


# ----- Exchange server rules ---------------------------------------------------------
PR_MDB_PROVIDER = 0x34140102
EXCHANGE_PRIVATE_STORE = bytes.fromhex("5494a1c0297f101ba58708002b2a2517")  # pbExchangeProviderPrimaryUserGuid
PR_RULES_TABLE = 0x3FE1000D
PR_IPM_DAF_ENTRYID = 0x661F0102
PR_RULE_ID = 0x66740014
ROWLIST_REPLACE = 0x1
ROW_ADD, ROW_MODIFY, ROW_REMOVE, ROW_EMPTY = 1, 2, 4, 5
ROW_NAMES = {ROW_ADD: "add", ROW_MODIFY: "modify", ROW_REMOVE: "remove", ROW_EMPTY: "empty"}


def tables(emu) -> list:
    """The contents tables handed out, in order, so a test can notify their advise sinks."""
    return emu.__dict__.setdefault("_mapi_tables", [])


def server_rule_changes(emu) -> list:
    """Every ModifyTable call on a server rules table, in order: (flags, [(row flag name, {tag: value}), ...])."""
    return emu.__dict__.setdefault("_mapi_rule_changes", [])


class ExchangeModifyTable(MapiObject):
    """The Inbox's server rules table. Rows live in the store's StoreSpec.server_rules; ModifyTable applies the
    changes to them (a new row gets the next PR_RULE_ID) and records them in server_rule_changes(emu)."""

    interface = "IExchangeModifyTable"

    def __init__(self, emu, spec: "StoreSpec"):
        super().__init__(emu)
        self.spec = spec

    def GetTable(self, emu, flags, p_out):
        table = Table(emu, [dict(row) for row in self.spec.server_rules])
        emu.put_u32(p_out, table.address)
        return S_OK

    def ModifyTable(self, emu, flags, p_rowlist):
        count = emu.u32(p_rowlist)
        rows = []
        for i in range(count):
            row_flags, n, p_props = struct.unpack("<III", emu.read(p_rowlist + 4 + 12 * i, 12))
            props = {}
            for j in range(n):
                tag, value = read_prop(emu, p_props + 16 * j)
                props[tag] = value
            rows.append((ROW_NAMES.get(row_flags, row_flags), props))
        server_rule_changes(emu).append((flags, rows))
        if self.spec.add_error and any(kind == "add" for kind, _ in rows):
            return self.spec.add_error
        rules = self.spec.server_rules
        if flags & ROWLIST_REPLACE:
            rules.clear()
        for kind, props in rows:
            if kind == "add":
                props = dict(props)
                props.setdefault(PR_RULE_ID, max([r.get(PR_RULE_ID, 0) for r in rules] + [0]) + 1)
                rules.append(props)
            elif kind in ("modify", "remove"):
                found = [r for r in rules if r.get(PR_RULE_ID) == props.get(PR_RULE_ID)]
                for r in found:
                    if kind == "remove":
                        rules.remove(r)
                    else:
                        r.update(props)
            elif kind == "empty":
                rules.clear()
        return S_OK


PT_I8 = 0x0014
PT_SRESTRICTION = 0x00FD
PT_ACTIONS = 0x00FE
RESTRICTION_NAMES = {0: "AND", 1: "OR", 2: "NOT", 3: "CONTENT", 4: "PROPERTY", 5: "COMPAREPROPS", 6: "BITMASK",
                     7: "SIZE", 8: "EXIST", 9: "SUBRESTRICTION", 10: "COMMENT"}
ACTION_NAMES = {1: "OP_MOVE", 2: "OP_COPY", 3: "OP_REPLY", 4: "OP_OOF_REPLY", 5: "OP_DEFER_ACTION", 6: "OP_BOUNCE",
                7: "OP_FORWARD", 8: "OP_DELEGATE", 9: "OP_TAG", 10: "OP_DELETE", 11: "OP_MARK_AS_READ"}


def read_restriction(emu, p):
    """An SRestriction (16 bytes on x86) as nested tuples: ("AND", [...]), ("CONTENT", fuzzy level, tag, value),
    ("PROPERTY", relop, tag, value), ("BITMASK", relBMR, tag, mask), ("EXIST", tag), ..."""
    if not p:
        return None
    rt, a, b, c = struct.unpack("<IIII", emu.read(p, 16))
    name = RESTRICTION_NAMES.get(rt, rt)
    if rt in (0, 1):
        return (name, [read_restriction(emu, b + 16 * i) for i in range(a)])
    if rt == 2:
        return (name, read_restriction(emu, b))
    if rt in (3, 4):
        return (name, a, b, read_prop(emu, c)[1] if c else None)
    if rt in (5, 6, 7):
        return (name, a, b, c)
    if rt == 8:
        return (name, b)
    if rt == 9:
        return (name, a, read_restriction(emu, b))
    if rt == 10:
        return (name, read_restriction(emu, b), [read_prop(emu, c + 16 * i) for i in range(a)])
    return (name, a, b, c)


def write_restriction(emu, restriction) -> int:
    """Build an SRestriction from read_restriction's form, and return its address (0 for None)."""
    if restriction is None:
        return 0
    p = emu.alloc(16)
    kind = restriction[0]
    rt = {v: k for k, v in RESTRICTION_NAMES.items()}[kind]
    a = b = c = 0
    if kind in ("AND", "OR"):
        subs = restriction[1]
        block = emu.alloc(16 * max(len(subs), 1))
        for i, sub in enumerate(subs):
            emu.copy(write_restriction(emu, sub), block + 16 * i, 16)
        a, b = len(subs), block
    elif kind == "NOT":
        b = write_restriction(emu, restriction[1])
    elif kind in ("CONTENT", "PROPERTY"):
        _, a, b, value = restriction
        c = emu.alloc(16)
        write_prop(emu, c, b, value)
    elif kind in ("COMPAREPROPS", "BITMASK", "SIZE"):
        _, a, b, c = restriction
    elif kind == "EXIST":
        b = restriction[1]
    elif kind == "SUBRESTRICTION":
        a, b = restriction[1], write_restriction(emu, restriction[2])
    elif kind == "COMMENT":  # (restriction, [(tag, value), ...])
        props = restriction[2]
        c = emu.alloc(16 * max(len(props), 1))
        for i, (tag, value) in enumerate(props):
            write_prop(emu, c + 16 * i, tag, value)
        a, b = len(props), write_restriction(emu, restriction[1])
    else:
        raise ValueError(f"can't write restriction {restriction!r}")
    emu.write(p, struct.pack("<IIII", rt, a, b, c))
    return p


def write_adrlist(emu, rows) -> int:
    p = emu.alloc(4 + 12 * len(rows))
    emu.put_u32(p, len(rows))
    for i, row in enumerate(rows):
        props = emu.alloc(16 * max(len(row), 1))
        for j, (tag, value) in enumerate(row.items()):
            write_prop(emu, props + 16 * j, tag, value)
        emu.write(p + 4 + 12 * i, struct.pack("<III", 0, len(row), props))
    return p


def write_actions(emu, value) -> int:
    """Build an ACTIONS block from read_actions's form, (version, [action dict, ...]), and return its address."""
    version, actions = value
    block = emu.alloc(48 * max(len(actions), 1))
    by_name = {v: k for k, v in ACTION_NAMES.items()}
    for i, action in enumerate(actions):
        q = block + 48 * i
        kind = by_name[action["type"]]
        emu.write(q, struct.pack("<IIIIII", kind, action.get("flavor", 0), write_restriction(emu, action.get("restriction")),
                                 0, action.get("flags", 0), 0))
        u = q + 24
        if kind in (1, 2):
            store, folder = action.get("store", b""), action.get("folder", b"")
            emu.write(u, struct.pack("<IIII", len(store), emu.alloc_bytes(store) if store else 0,
                                     len(folder), emu.alloc_bytes(folder) if folder else 0))
        elif kind in (3, 4):
            eid = action.get("entry_id", b"")
            emu.write(u, struct.pack("<II", len(eid), emu.alloc_bytes(eid) if eid else 0) + action.get("template_guid", bytes(16)))
        elif kind == 5:
            data = action.get("data", b"")
            emu.write(u, struct.pack("<II", len(data), emu.alloc_bytes(data) if data else 0))
        elif kind == 6:
            emu.put_u32(u, action.get("code", 0))
        elif kind in (7, 8):
            emu.put_u32(u, write_adrlist(emu, action.get("recipients", [])))
        elif kind == 9:
            tag, tag_value = action["tag"]
            write_prop(emu, u, tag, tag_value)
    p = emu.alloc(12)
    emu.write(p, struct.pack("<III", version, len(actions), block))
    return p


def matches(row: Dict[int, object], restriction) -> bool:
    """Whether a row of {tag: value} matches a restriction from read_restriction. Raises ValueError for a
    restriction it can't evaluate."""
    kind = restriction[0]
    if kind == "AND":
        return all(matches(row, r) for r in restriction[1])
    if kind == "OR":
        return any(matches(row, r) for r in restriction[1])
    if kind == "NOT":
        return not matches(row, restriction[1])
    if kind == "EXIST":
        return restriction[1] in row
    if kind == "PROPERTY":
        _, relop, tag, value = restriction
        if tag not in row:
            return False
        have = row[tag]
        return {0: have < value, 1: have <= value, 2: have > value, 3: have >= value, 4: have == value,
                5: have != value}.get(relop, False) if relop <= 5 else _unsupported(restriction)
    if kind == "CONTENT":
        _, fuzzy, tag, value = restriction
        if tag not in row:
            return False
        have, want = row[tag], value
        if fuzzy & 0x10000 and isinstance(have, str):  # FL_IGNORECASE
            have, want = have.lower(), want.lower()
        return {0: have == want, 1: want in have, 2: have[: len(want)] == want}.get(fuzzy & 0xF, False)
    if kind == "BITMASK":
        _, rel, tag, mask = restriction
        return bool(row.get(tag, 0) & mask) == (rel == 1)  # BMR_EQZ 0, BMR_NEZ 1
    return _unsupported(restriction)


def _unsupported(restriction):
    raise ValueError(f"restriction not evaluated: {restriction!r}")


def read_adrlist(emu, p):
    """An ADRLIST as a list of {tag: value} rows."""
    if not p:
        return None
    out = []
    for i in range(emu.u32(p)):
        _, n, props = struct.unpack("<III", emu.read(p + 4 + 12 * i, 12))
        out.append(dict(read_prop(emu, props + 16 * j) for j in range(n)))
    return out


def read_actions(emu, p):
    """An ACTIONS block as (version, [action, ...]), each action a dict. ACTION is 48 bytes on x86."""
    if not p:
        return None
    version, count, p_actions = struct.unpack("<III", emu.read(p, 12))
    out = []
    for i in range(count):
        q = p_actions + 48 * i
        kind, flavor, p_res, p_tags, flags, _ = struct.unpack("<IIIIII", emu.read(q, 24))
        u = q + 24
        action = {"type": ACTION_NAMES.get(kind, kind), "flavor": flavor, "flags": flags}
        if p_res:
            action["restriction"] = read_restriction(emu, p_res)
        if kind in (1, 2):
            cb_store, p_store, cb_folder, p_folder = struct.unpack("<IIII", emu.read(u, 16))
            action["store"] = emu.read(p_store, cb_store) if cb_store else b""
            action["folder"] = emu.read(p_folder, cb_folder) if cb_folder else b""
        elif kind in (3, 4):
            cb, p_eid = struct.unpack("<II", emu.read(u, 8))
            action["entry_id"] = emu.read(p_eid, cb) if cb else b""
            action["template_guid"] = emu.read(u + 8, 16)
        elif kind == 5:
            cb, p_data = struct.unpack("<II", emu.read(u, 8))
            action["data"] = emu.read(p_data, cb) if cb else b""
        elif kind == 6:
            action["code"] = emu.u32(u)
        elif kind in (7, 8):
            action["recipients"] = read_adrlist(emu, emu.u32(u))
        elif kind == 9:
            action["tag"] = read_prop(emu, u)
        out.append(action)
    return version, out


PR_ENTRYID = 0x0FFF0102
PR_DISPLAY_NAME = 0x3001001E
PR_ACCESS = 0x0FF40003
PR_OBJECT_TYPE = 0x0FFE0003
PR_DEFAULT_STORE = 0x3400000B
PR_IPM_SUBTREE_ENTRYID = 0x35E00102
MAPI_STORE, MAPI_FOLDER = 1, 3
MAPI_ACCESS_MODIFY, MAPI_ACCESS_READ = 0x1, 0x2


@dataclass
class StoreSpec:
    """A message store in the profile: its entry ID and display name, and its folders as {entry ID: display
    name}. `subtree` is the entry ID of the top of its folders (PR_IPM_SUBTREE_ENTRYID), which may be one of
    the folders. Only the default store has the Inbox and the server rules."""

    entry_id: bytes
    name: str
    folders: Dict[bytes, str] = field(default_factory=dict)
    subtree: Optional[bytes] = None
    default: bool = False
    read_only: Tuple[bytes, ...] = ()  # folders the user can read but not change
    # The standard folders, added to `folders` with these names: the root (empty entry ID), the Inbox,
    # Deleted Items, the Outbox and Sent Items.
    standard: Dict[str, bytes] = field(default_factory=lambda: {
        "Root": b"", "Inbox": b"FOLDER-INBOX", "Deleted Items": b"FOLDER-DELETED", "Outbox": b"FOLDER-OUTBOX",
        "Sent Items": b"FOLDER-SENT"})
    # An Exchange mailbox: its PR_MDB_PROVIDER is Exchange's private store, and its Inbox has a server rules
    # table (PR_RULES_TABLE), whose rows are kept in `server_rules` ({tag: value} each, decoded by read_prop).
    exchange: bool = False
    server_rules: List[Dict[int, object]] = field(default_factory=list)
    deferred_action_folder: bytes = b"FOLDER-DAF"  # PR_IPM_DAF_ENTRYID, in an Exchange mailbox
    # What the rules table's ModifyTable returns for a change that adds a row, for example
    # MAPI_E_NOT_ENOUGH_DISK when the server has no room. The change is recorded but not applied.
    add_error: int = 0
    # The Deferred Action Folder's messages, as rows of its contents table ({tag: value} each). A message with
    # PR_ENTRYID in messages(emu) also opens.
    deferred_actions: List[Dict[int, object]] = field(default_factory=list)

    def all_folders(self) -> Dict[bytes, str]:
        out = {entry_id: name for name, entry_id in self.standard.items()}
        if self.exchange:
            out[self.deferred_action_folder] = "Deferred Action"
        out.update(self.folders)
        return out


def store_sinks(emu) -> list:
    """The advise sinks given to IMsgStore::Advise: (store, event mask, sink)."""
    return emu.__dict__.setdefault("_mapi_store_sinks", [])


def notify_new_mail(emu, entry_id: bytes, parent_id: bytes, message_class: str = "IPM.Note", flags: int = 0) -> None:
    """Tell every store sink advised for fnevNewMail (2) that a message arrived: one NOTIFICATION (64 bytes on
    x86) whose NEWMAIL_NOTIFICATION (at +8) has the entry ID, the parent folder's, flags, class and message flags."""
    n = emu.alloc(64)
    eid, parent, cls = emu.alloc_bytes(entry_id), emu.alloc_bytes(parent_id), emu.alloc_bytes(message_class.encode() + b"\0")
    emu.write(n, struct.pack("<II7I", 2, 0, len(entry_id), eid, len(parent_id), parent, 0, cls, flags) + bytes(28))
    for _, mask, sink in list(store_sinks(emu)):
        if mask & 2:
            emu.call(emu.u32(emu.u32(sink) + 12), sink, 1, n)  # IMAPIAdviseSink::OnNotify


def messages(emu) -> Dict[bytes, "Message"]:
    """The messages that exist, by entry ID, so stores and the session can open them."""
    return emu.__dict__.setdefault("_mapi_messages", {})


def actions(emu) -> list:
    """What the program did to messages and folders, in order: ("copy", folder name, props),
    ("CopyMessages", folder name, entry IDs, flags), ("DeleteMessages", folder name, entry IDs), ..."""
    return emu.__dict__.setdefault("_mapi_actions", [])


class Folder(MapiObject):
    interface = "IMAPIFolder"

    def __init__(self, emu, props: Optional[Dict[int, object]] = None):
        super().__init__(emu, props)
        self.name = str((props or {}).get(PR_DISPLAY_NAME, ""))
        self.spec: Optional[StoreSpec] = None
        self.entry_id = b""

    def OpenEntry(self, emu, size, p_entry_id, p_iid, flags, p_type, p_out):
        """A message, by entry ID, from messages(emu)."""
        entry_id = emu.read(p_entry_id, size) if size else b""
        message = messages(emu).get(entry_id)
        emu.events.append(("IMAPIFolder::OpenEntry", entry_id.hex(), flags))
        if message is None:
            emu.put_u32(p_out, 0)
            return MAPI_E_NOT_FOUND
        message.refs += 1
        if p_type:
            emu.put_u32(p_type, 5)  # MAPI_MESSAGE
        emu.put_u32(p_out, message.address)
        return S_OK

    def GetContentsTable(self, emu, flags, p_out):
        """The Deferred Action Folder's messages; every other folder is empty."""
        spec = self.spec
        rows = spec.deferred_actions if spec is not None and spec.exchange and self.entry_id == spec.deferred_action_folder else []
        table = Table(emu, [dict(r) for r in rows])
        table.folder = self.name
        tables(emu).append(table)
        emu.put_u32(p_out, table.address)
        return S_OK

    def OpenProperty(self, emu, tag, p_iid, options, flags, p_out):
        spec = self.spec
        if tag == PR_RULES_TABLE and spec is not None and spec.exchange and self.entry_id == spec.standard.get("Inbox"):
            table = ExchangeModifyTable(emu, spec)
            emu.put_u32(p_out, table.address)
            return S_OK
        emu.events.append(("IMAPIFolder::OpenProperty", hex(tag)))
        emu.put_u32(p_out, 0)
        return MAPI_E_NO_SUPPORT

    def CreateMessage(self, emu, p_iid, flags, p_out):
        message = Message(emu)
        message.folder = self.name
        emu.put_u32(p_out, message.address)
        return S_OK

    def _entry_list(self, emu, p_list):
        count, p_values = struct.unpack("<II", emu.read(p_list, 8))
        out = []
        for i in range(count):
            size, p = struct.unpack("<II", emu.read(p_values + 8 * i, 8))
            out.append(emu.read(p, size) if size else b"")
        return out

    def CopyMessages(self, emu, p_list, p_iid, p_dest, ui_param, progress, flags):
        dest = objects(emu).get(p_dest)
        actions(emu).append(("CopyMessages", self.name, getattr(dest, "name", None), self._entry_list(emu, p_list), flags))
        return S_OK

    def DeleteMessages(self, emu, p_list, ui_param, progress, flags):
        actions(emu).append(("DeleteMessages", self.name, self._entry_list(emu, p_list), flags))
        return S_OK


class MessageStore(MapiObject):
    """A message store whose folders open by entry ID, with read and write access."""

    interface = "IMsgStore"

    def __init__(self, emu, spec: StoreSpec):
        subtree = spec.subtree if spec.subtree is not None else b"\x00subtree:" + spec.entry_id[:16]
        props = {PR_ENTRYID: spec.entry_id, PR_DISPLAY_NAME: spec.name, PR_OBJECT_TYPE: MAPI_STORE,
                 PR_IPM_SUBTREE_ENTRYID: subtree, PR_DEFAULT_STORE: int(spec.default)}
        for name, tag in (("Deleted Items", 0x35E30102), ("Outbox", 0x35E20102), ("Sent Items", 0x35E40102)):
            if name in spec.standard:
                props[tag] = spec.standard[name]
        if spec.exchange:
            props[PR_MDB_PROVIDER] = EXCHANGE_PRIVATE_STORE
            props[PR_IPM_DAF_ENTRYID] = spec.deferred_action_folder
        super().__init__(emu, props)
        self.spec = spec

    def Advise(self, emu, size, p_entry_id, mask, p_sink, p_connection):
        """Keep the advise sink in store_sinks(emu), so notify_new_mail can call it as the store would."""
        entry_id = emu.read(p_entry_id, size) if size and p_entry_id else None
        store_sinks(emu).append((self, mask, p_sink))
        emu.events.append(("IMsgStore::Advise", entry_id, hex(mask)))
        emu.put_u32(p_connection, len(store_sinks(emu)))
        return S_OK

    def Unadvise(self, emu, connection):
        emu.events.append(("IMsgStore::Unadvise", connection))
        return S_OK

    def GetReceiveFolder(self, emu, p_class, flags, p_size, p_entry_id, p_explicit):
        inbox = self.spec.standard.get("Inbox", b"")
        emu.put_u32(p_size, len(inbox))
        emu.put_u32(p_entry_id, emu.alloc_bytes(inbox) if inbox else 0)
        if p_explicit:
            emu.put_u32(p_explicit, 0)
        return S_OK

    def OpenEntry(self, emu, size, p_entry_id, p_iid, flags, p_type, p_out):
        entry_id = emu.read(p_entry_id, size) if size else b""
        emu.events.append(("IMsgStore::OpenEntry", entry_id.hex()))
        message = messages(emu).get(entry_id)
        if message is not None:
            message.refs += 1
            if p_type:
                emu.put_u32(p_type, 5)  # MAPI_MESSAGE
            emu.put_u32(p_out, message.address)
            return S_OK
        name = self.spec.all_folders().get(entry_id)
        if name is None:
            emu.put_u32(p_out, 0)
            return MAPI_E_NOT_FOUND
        access = MAPI_ACCESS_READ if entry_id in self.spec.read_only else MAPI_ACCESS_MODIFY | MAPI_ACCESS_READ
        folder = Folder(emu, {PR_ENTRYID: entry_id, PR_DISPLAY_NAME: name, PR_OBJECT_TYPE: MAPI_FOLDER,
                              PR_ACCESS: access})
        folder.spec = self.spec
        folder.entry_id = entry_id
        if p_type:
            emu.put_u32(p_type, MAPI_FOLDER)
        emu.put_u32(p_out, folder.address)
        return S_OK


PR_CLIENT_ACTIONS = 0x664500FE
IID_IEXCHANGE_RULE_ACTION = bytes.fromhex("40a8bb743ac9ce11958100aa005742f7")


class ExchangeRuleAction(MapiObject):
    """PR_CLIENT_ACTIONS of a deferred action message: its actions, one at a time."""

    interface = "IExchangeRuleAction"

    def __init__(self, emu, actions):
        super().__init__(emu)
        self.actions = list(actions)

    def ActionCount(self, emu, p_count):
        emu.put_u32(p_count, len(self.actions))
        return S_OK

    def GetAction(self, emu, index, lcid, p_out):
        if index >= len(self.actions):
            return MAPI_E_NOT_FOUND
        block = write_actions(emu, (1, [self.actions[index]]))
        emu.put_u32(p_out, emu.u32(block + 8))  # the ACTION itself
        return S_OK


class MailUser(MapiObject):
    interface = "IMailUser"


class Message(MapiObject):
    """A message: its properties, its recipients (a row of properties each) and its attachments (likewise)."""

    interface = "IMessage"

    def __init__(self, emu, props: Optional[Dict[int, object]] = None,
                 recipients: Optional[List[Dict[int, object]]] = None,
                 attachments: Optional[List[Dict[int, object]]] = None):
        super().__init__(emu, props)
        self.recipients = list(recipients or [])
        self.attachments = list(attachments or [])

    def OpenProperty(self, emu, tag, p_iid, options, flags, p_out):
        iid = emu.read(p_iid, 16) if p_iid else b""
        if tag >> 16 == PR_CLIENT_ACTIONS >> 16 and iid == IID_IEXCHANGE_RULE_ACTION and PR_CLIENT_ACTIONS in self.props:
            emu.put_u32(p_out, ExchangeRuleAction(emu, self.props[PR_CLIENT_ACTIONS][1]).address)
            return S_OK
        emu.events.append(("IMessage::OpenProperty", hex(tag), iid.hex()))
        emu.put_u32(p_out, 0)
        return MAPI_E_NO_SUPPORT

    def GetRecipientTable(self, emu, flags, p_out):
        emu.put_u32(p_out, Table(emu, self.recipients).address)
        return S_OK

    def GetAttachmentTable(self, emu, flags, p_out):
        emu.put_u32(p_out, Table(emu, self.attachments).address)
        return S_OK

    def SetReadFlag(self, emu, flags):
        actions(emu).append(("SetReadFlag", flags))
        return S_OK

    def ModifyRecipients(self, emu, flags, p_list):
        """ADRLIST: cEntries, then ADRENTRYs (ulReserved1, cValues, rgPropVals). MODRECIP_ADD (2) adds, MODRECIP_REMOVE
        (1) removes by PR_ROWID, MODRECIP_MODIFY (4) replaces; with no flag the list replaces every recipient."""
        count = emu.u32(p_list)
        rows = []
        for i in range(count):
            _, n, p_props = struct.unpack("<III", emu.read(p_list + 4 + 12 * i, 12))
            row = {}
            for j in range(n):
                try:
                    tag, value = read_prop(emu, p_props + 16 * j)
                except ValueError:
                    continue
                row[tag] = value
            rows.append(row)
        if flags & 2:
            self.recipients.extend(rows)
        elif flags & 1:
            ids = {r.get(0x30000003) for r in rows}
            self.recipients = [r for r in self.recipients if r.get(0x30000003) not in ids]
        else:
            self.recipients = rows
        actions(emu).append(("ModifyRecipients", getattr(self, "folder", None), flags, rows))
        return S_OK

    def SubmitMessage(self, emu, flags):
        actions(emu).append(("SubmitMessage", getattr(self, "folder", None), dict(self.props), list(self.recipients)))
        return S_OK

    def CopyTo(self, emu, n_iids, p_iids, p_exclude, ui_param, progress, p_iid, p_dest, flags, p_problems):
        """Copy every property, recipient and attachment to another message (except the excluded properties)."""
        dest = objects(emu).get(p_dest)
        exclude = set()
        if p_exclude:
            n = emu.u32(p_exclude)
            exclude = set(struct.unpack(f"<{n}I", emu.read(p_exclude + 4, 4 * n)))
        if isinstance(dest, Message):
            dest.props.update({tag: value for tag, value in self.props.items() if tag not in exclude})
            dest.recipients = [dict(r) for r in self.recipients]
            dest.attachments = [dict(a) for a in self.attachments]
        if p_problems:
            emu.put_u32(p_problems, 0)
        return S_OK

    def SaveChanges(self, emu, flags):
        folder = getattr(self, "folder", None)
        if folder is not None:
            actions(emu).append(("copy", folder, dict(self.props)))
        return S_OK


class Session(MapiObject):
    """A MAPI session with one profile. Every profile section it opens is the same one, `profile`. Its message
    stores are `stores` (StoreSpec): none by default, so there is no default store and no folder resolves."""

    interface = "IMAPISession"

    def __init__(self, emu, profile_name: str = "Harness", stores: Optional[List[StoreSpec]] = None):
        super().__init__(emu)
        self.profile = ProfileSection(emu, {PR_PROFILE_NAME: profile_name})
        self.store_specs: List[StoreSpec] = list(stores or [])

    def GetMsgStoresTable(self, emu, flags, p_out):
        rows = [{PR_ENTRYID: spec.entry_id, PR_DISPLAY_NAME: spec.name, PR_DEFAULT_STORE: int(spec.default)}
                for spec in self.store_specs]
        emu.put_u32(p_out, Table(emu, rows).address)
        return S_OK

    identity = b"IDENTITY:me@example.com"  # the user's own entry ID (QueryIdentity)
    # the user's own address-book entry, which OpenEntry gives for the identity
    me = {0x3001001E: "Me", 0x3003001E: "me@example.com", 0x3002001E: "SMTP", 0x300B0102: b"SMTP:ME@EXAMPLE.COM",
          0x0FFE0003: 6, 0x39000003: 0}  # display name, address, address type, search key, object and display type

    def OpenEntry(self, emu, size, p_entry_id, p_iid, flags, p_type, p_out):
        entry_id = emu.read(p_entry_id, size) if size else b""
        message = messages(emu).get(entry_id)
        if message is not None:
            message.refs += 1
            if p_type:
                emu.put_u32(p_type, 5)  # MAPI_MESSAGE
            emu.put_u32(p_out, message.address)
            return S_OK
        for spec in self.store_specs:
            name = spec.all_folders().get(entry_id)
            if name is not None and entry_id:
                return MessageStore(emu, spec).OpenEntry(emu, size, p_entry_id, p_iid, flags, p_type, p_out)
        if entry_id == self.identity:
            user = MailUser(emu, {**self.me, PR_ENTRYID: entry_id})
            if p_type:
                emu.put_u32(p_type, 6)  # MAPI_MAILUSER
            emu.put_u32(p_out, user.address)
            return S_OK
        emu.events.append(("IMAPISession::OpenEntry", entry_id.hex()))
        emu.put_u32(p_out, 0)
        return MAPI_E_NOT_FOUND

    def QueryIdentity(self, emu, p_size, p_out):
        emu.put_u32(p_size, len(self.identity))
        emu.put_u32(p_out, emu.alloc_bytes(self.identity))
        return S_OK

    def CompareEntryIDs(self, emu, size_a, p_a, size_b, p_b, flags, p_result):
        a = emu.read(p_a, size_a) if size_a else b""
        b = emu.read(p_b, size_b) if size_b else b""
        emu.put_u32(p_result, int(a == b))
        return S_OK

    def OpenMsgStore(self, emu, ui_param, size, p_entry_id, p_iid, flags, p_out):
        entry_id = emu.read(p_entry_id, size) if size else b""
        emu.events.append(("IMAPISession::OpenMsgStore", entry_id.hex(), flags))
        for spec in self.store_specs:
            if spec.entry_id == entry_id:
                emu.put_u32(p_out, MessageStore(emu, spec).address)
                return S_OK
        emu.put_u32(p_out, 0)
        return MAPI_E_NOT_FOUND

    def OpenAddressBook(self, emu, ui_param, p_iid, flags, p_out):
        """The session's address book (AddrBook). The request is recorded in events."""
        emu.events.append(("IMAPISession::OpenAddressBook", flags))
        emu.put_u32(p_out, AddrBook(emu).address)
        return S_OK

    def OpenProfileSection(self, emu, p_uid, p_iid, flags, p_out):
        emu.events.append(("IMAPISession::OpenProfileSection", emu.read(p_uid, 16).hex() if p_uid else None, flags))
        self.profile.refs += 1
        emu.put_u32(p_out, self.profile.address)
        return S_OK


def objects(emu) -> Dict[int, MapiObject]:
    """The fake MAPI objects, by address. Kept outside emu.state, which snapshots deep-copy."""
    found = emu.__dict__.get("_mapi_objects")
    if found is None:
        found = emu._mapi_objects = {}
    return found


# ----- property values ---------------------------------------------------------
# SPropValue: ulPropTag, dwAlignPad, then an 8-byte union.


def write_prop(emu, p, tag: int, value) -> None:
    kind = tag & 0xFFFF
    if kind == PT_BINARY:
        data = bytes(value)
        block = emu.alloc_bytes(data) if data else 0
        emu.write(p, struct.pack("<IIII", tag, 0, len(data), block))
    elif kind == PT_STRING8:
        block = emu.alloc_bytes(str(value).encode("cp1252") + b"\0")
        emu.write(p, struct.pack("<IIII", tag, 0, block, 0))
    elif kind in (PT_LONG, PT_BOOLEAN, PT_ERROR, PT_I2):
        emu.write(p, struct.pack("<IIII", tag, 0, int(value) & (0xFFFF if kind == PT_I2 else 0xFFFFFFFF), 0))
    elif kind == PT_SRESTRICTION:
        emu.write(p, struct.pack("<IIII", tag, 0, write_restriction(emu, value), 0))
    elif kind == PT_ACTIONS:
        emu.write(p, struct.pack("<IIII", tag, 0, write_actions(emu, value), 0))
    elif kind == PT_UNICODE:
        emu.write(p, struct.pack("<IIII", tag, 0, emu.alloc_bytes(str(value).encode("utf-16-le") + b"\0\0"), 0))
    elif kind == PT_CLSID:  # 16 bytes
        emu.write(p, struct.pack("<IIII", tag, 0, emu.alloc_bytes(bytes(value)), 0))
    elif kind in (PT_SYSTIME, PT_I8):  # a FILETIME or a 64-bit integer, as an int
        emu.write(p, struct.pack("<IIQ", tag, 0, int(value)))
    elif kind == PT_MV_STRING8:  # a list of str
        strings = [emu.alloc_bytes(str(v).encode("cp1252") + b"\0") for v in value]
        array = emu.alloc_bytes(struct.pack(f"<{len(strings)}I", *strings)) if strings else 0
        emu.write(p, struct.pack("<IIII", tag, 0, len(strings), array))
    else:
        raise ValueError(f"property type 0x{kind:04X} not supported")


def read_prop(emu, p) -> Tuple[int, object]:
    tag, _, a, b = struct.unpack("<IIII", emu.read(p, 16))
    kind = tag & 0xFFFF
    if kind == PT_BINARY:
        return tag, emu.read(b, a) if a else b""
    if kind == PT_STRING8:
        return tag, emu.cstr(a).decode("cp1252") if a else ""
    if kind in (PT_LONG, PT_ERROR):
        return tag, a
    if kind == PT_BOOLEAN:  # an unsigned short: the upper bytes of the slot are whatever was there
        return tag, int(bool(a & 0xFFFF))
    if kind == PT_I2:
        return tag, a & 0xFFFF
    if kind == PT_SYSTIME:
        return tag, a | (b << 32)
    if kind == PT_MV_STRING8:
        return tag, [emu.cstr(emu.u32(b + 4 * i)).decode("cp1252") for i in range(a)]
    if kind == PT_I8:
        return tag, a | (b << 32)
    if kind == PT_CLSID:  # a pointer to 16 bytes
        return tag, emu.read(a, 16) if a else b""
    if kind == PT_SRESTRICTION:
        return tag, read_restriction(emu, a)
    if kind == PT_ACTIONS:
        return tag, read_actions(emu, a)
    if kind == PT_UNICODE:
        return tag, _wstr(emu, a) if a else ""
    raise ValueError(f"property type 0x{kind:04X} not supported")


def _wstr(emu, p) -> str:
    out = bytearray()
    while True:
        ch = emu.read(p + len(out), 2)
        if ch == b"\0\0":
            return out.decode("utf-16-le")
        out += ch


# ----- MAPI32 ----------------------------------------------------------------


def _mapi(ordinal: int, nargs: int):
    def register(fn: Callable) -> Callable:
        HANDLERS[f"MAPI32#{ordinal}"] = (fn, nargs)
        return fn

    return register


def _return64(emu, value: int) -> int:
    """Return a 64-bit result in EDX:EAX, as MAPI's FILETIME helpers do."""
    from unicorn.x86_const import UC_X86_REG_EDX

    value &= 0xFFFFFFFFFFFFFFFF
    emu.uc.reg_write(UC_X86_REG_EDX, value >> 32)
    return value & 0xFFFFFFFF


@_mapi(76, 4)
def PropCopyMore(emu, p_dst, p_src, allocate_more, base):
    """SCODE PropCopyMore(LPSPropValue dest, LPSPropValue src, ALLOCATEMORE*, LPVOID): copy one value with its data."""
    tag, value = read_prop(emu, p_src)
    write_prop(emu, p_dst, tag, value)
    return S_OK


@_mapi(123, 4)
def FtAddFt(emu, low1, high1, low2, high2):
    """FILETIME FtAddFt(FILETIME ftAddend1, FILETIME ftAddend2)."""
    return _return64(emu, (low1 | (high1 << 32)) + (low2 | (high2 << 32)))


class AdviseSink(MapiObject):
    """What HrAllocAdviseSink makes: OnNotify calls the program's callback(context, count, notifications)."""

    interface = "IMAPIAdviseSink"

    def __init__(self, emu, callback: int, context: int):
        super().__init__(emu)
        self.callback, self.context = callback, context

    def OnNotify(self, emu, count, p_notifications):
        return emu.call(self.callback, self.context, count, p_notifications)


@_mapi(36, 3)
def HrAllocAdviseSink(emu, callback, context, p_out):
    emu.put_u32(p_out, AdviseSink(emu, callback, context).address)
    return S_OK


@_mapi(42, 2)
def HrThisThreadAdviseSink(emu, p_sink, p_out):
    """One thread here, so the sink itself."""
    sink = objects(emu).get(p_sink)
    if sink is not None:
        sink.refs += 1
    emu.put_u32(p_out, p_sink)
    return S_OK


@_mapi(124, 3)
def FtMulDw(emu, multiplier, low, high):
    """FILETIME FtMulDw(DWORD ftMultiplier, FILETIME ftMultiplicand)."""
    return _return64(emu, multiplier * (low | (high << 32)))


MAPI_E_NOT_ENOUGH_MEMORY = 0x8007000E
LARGEST_ALLOCATION = 0x1000000  # 16 MB: a larger request fails, as it would on a 1997 machine


@_mapi(13, 2)
def MAPIAllocateBuffer(emu, size, p_out):
    if size > LARGEST_ALLOCATION:
        emu.put_u32(p_out, 0)
        return MAPI_E_NOT_ENOUGH_MEMORY
    emu.put_u32(p_out, emu.alloc(size))
    return S_OK


@_mapi(15, 3)
def MAPIAllocateMore(emu, size, base, p_out):
    emu.put_u32(p_out, emu.alloc(size))
    return S_OK


@_mapi(17, 1)
def MAPIFreeBuffer(emu, p):
    return S_OK  # the emulated heap never reuses memory


@_mapi(135, 3)
def HrGetOneProp(emu, obj, tag, p_out):
    """As MAPI does it: ask the object's GetProps for one property, and fail if it comes back as an error."""
    tags = emu.alloc_bytes(struct.pack("<II", 1, tag))
    p_count, p_props = emu.alloc(4), emu.alloc(4)
    get_props = emu.u32(emu.u32(obj) + 0x14)
    hr = emu.call(get_props, obj, tags, 0, p_count, p_props)
    props = emu.u32(p_props)
    if hr & 0x80000000:
        emu.put_u32(p_out, 0)
        return hr
    if (emu.u32(props) & 0xFFFF) == PT_ERROR:
        emu.put_u32(p_out, 0)
        return emu.u32(props + 8)
    emu.put_u32(p_out, props)
    return S_OK


@_mapi(136, 2)
def HrSetOneProp(emu, obj, p_prop):
    set_props = emu.u32(emu.u32(obj) + 0x20)  # IMAPIProp::SetProps
    return emu.call(set_props, obj, 1, p_prop, 0)


@_mapi(139, 1)
def FreePadrlist(emu, p):
    return S_OK


@_mapi(140, 1)
def FreeProws(emu, p):
    return S_OK


# ----- property arrays: counting, copying and relocating (ScCountProps, ScCopyProps, ScRelocProps) --------
# A property array and everything it points to, in one block: the SPropValues first, then the data each
# points to, in property order. On x86 MAPI packs the pieces with no padding between them: Outlook 97's
# address blocks have a 0x37-byte entry ID followed directly by a string.

PT_UNICODE = 0x001F
PT_CLSID = 0x0048
MV_FLAG = 0x1000


def _align(n: int) -> int:
    return n  # no alignment on x86 (see above); the name keeps the place where a RISC build would round


def _pointer_fields(emu, p) -> List[Tuple[int, int]]:
    """(address of a pointer, size of what it points to) for the data one SPropValue at p points to,
    outer pointers first. A multi-valued property's array comes before its elements' data."""
    tag = emu.u32(p)
    kind = tag & 0xFFFF
    base = kind & ~MV_FLAG
    if not kind & MV_FLAG:
        if kind == PT_STRING8:
            ptr = emu.u32(p + 8)
            return [(p + 8, len(emu.cstr(ptr)) + 1 if ptr else 0)]
        if kind == PT_UNICODE:
            from .winapi import lstrlenW

            ptr = emu.u32(p + 8)
            return [(p + 8, 2 * (lstrlenW(emu, ptr) + 1) if ptr else 0)]
        if kind == PT_CLSID:
            return [(p + 8, 16)]
        if kind == PT_BINARY:
            return [(p + 12, emu.u32(p + 8))]
        return []
    count, array = emu.u32(p + 8), emu.u32(p + 12)
    width = {PT_STRING8: 4, PT_UNICODE: 4, PT_BINARY: 8, PT_CLSID: 16, PT_LONG: 4, 0x0002: 2, 0x0004: 4,
             0x0005: 8, 0x0006: 8, 0x0007: 8, 0x0014: 8, 0x0040: 8}.get(base, 8)
    return [(p + 12, count * width)]  # the elements' own data is not followed (no sample needs it)


def _count(emu, count, props) -> int:
    total = 16 * count
    for i in range(count):
        for _, size in _pointer_fields(emu, props + 16 * i):
            total += _align(size)
    return total


@_mapi(170, 3)
def ScCountProps(emu, count, props, p_size):
    if p_size:
        emu.put_u32(p_size, _count(emu, count, props))
    return S_OK


@_mapi(171, 4)
def ScCopyProps(emu, count, props, dst, p_size):
    emu.copy(props, dst, 16 * count)
    next_free = dst + 16 * count
    for i in range(count):
        for field_at, size in _pointer_fields(emu, props + 16 * i):
            src = emu.u32(field_at)
            out_field = dst + (field_at - props)
            if not src or not size:
                continue
            emu.copy(src, next_free, size)
            emu.put_u32(out_field, next_free)
            next_free += _align(size)
    if p_size:
        emu.put_u32(p_size, next_free - dst)
    return S_OK


@_mapi(172, 5)
def ScRelocProps(emu, count, props, old_base, new_base, p_size):
    """Move every pointer in the array by (new_base - old_base): offsets from 0 to pointers (old_base 0),
    or pointers to offsets (new_base 0). The block's size is measured through whichever pointers reach
    the data: the old ones before relocating, or the new ones after."""
    delta = (new_base - old_base) & 0xFFFFFFFF
    total = 16 * count
    for i in range(count):
        p = props + 16 * i
        kind = emu.u32(p) & 0xFFFF
        if old_base:
            total += sum(_align(size) for _, size in _pointer_fields(emu, p))
        fields = [p + 12] if kind == PT_BINARY or kind & MV_FLAG else [p + 8] if kind in (PT_STRING8, PT_UNICODE, PT_CLSID) else []
        for field_at in fields:
            value = emu.u32(field_at)
            if value or old_base == 0:
                emu.put_u32(field_at, (value + delta) & 0xFFFFFFFF)
        if not old_base:
            total += sum(_align(size) for _, size in _pointer_fields(emu, p))
    if p_size:
        emu.put_u32(p_size, total)
    return S_OK


@_mapi(174, 4)
def ScDupPropset(emu, count, props, allocate, p_out):
    """Copy a property array into a new block. The block comes from the emulated heap rather than from
    `allocate` (which is MAPIAllocateBuffer in every caller seen)."""
    dst = emu.alloc(_count(emu, count, props))
    ScCopyProps(emu, count, props, dst, 0)
    emu.put_u32(p_out, dst)
    return S_OK


def read_adrlist(emu, p) -> List[Dict[int, object]]:
    """An ADRLIST: the count, then for each entry a reserved value, its property count and its properties."""
    if not p:
        return []
    out = []
    for i in range(emu.u32(p)):
        _, count, props = struct.unpack("<III", emu.read(p + 4 + 12 * i, 12))
        entry = {}
        for k in range(count):
            try:
                tag, value = read_prop(emu, props + 16 * k)
            except ValueError:
                continue
            entry[tag] = value
        out.append(entry)
    return out


def write_adrlist(emu, entries: List[Dict[int, object]]) -> int:
    block = emu.alloc(4 + 12 * len(entries))
    emu.put_u32(block, len(entries))
    for i, entry in enumerate(entries):
        props = emu.alloc(16 * len(entry)) if entry else 0
        for k, (tag, value) in enumerate(entry.items()):
            write_prop(emu, props + 16 * k, tag, value)
        emu.write(block + 4 + 12 * i, struct.pack("<III", 0, len(entry), props))
    return block


class Automation(MapiObject):
    """An object of Outlook's object model, as RULESWIZ.DLL uses it: by name, through IDispatch. Names get DISPIDs
    from GetIDsOfNames, the same for every object. Each Invoke is recorded in events as ("Automation", object,
    member, flags, arguments), the arguments in their order. A property put keeps the value, and a get gives it
    back. A member named in OBJECTS gives a new object of that name, made from `values` for CreateItemFromTemplate
    (emu.state["outlook_application"]["template"]); Resolve gives its "resolve", True by default; any other member gives nothing."""

    interface = "IDispatch"
    OBJECTS = {"CreateItemFromTemplate", "Recipients", "Add", "GetNamespace", "CreateItem", "Reply"}

    def __init__(self, emu, name: str, values: Optional[Dict[str, object]] = None):
        super().__init__(emu)
        self.name = name
        self.values: Dict[str, object] = dict(values or {})

    def GetIDsOfNames(self, emu, iid, p_names, count, lcid, p_ids):
        names = emu.__dict__.setdefault("_automation_names", [])
        for i in range(count):
            p = emu.u32(p_names + 4 * i)
            name = _wide(emu, p)
            if name not in names:
                names.append(name)
            emu.put_u32(p_ids + 4 * i, names.index(name) + 1)
        return S_OK

    def Invoke(self, emu, dispid, iid, lcid, flags, p_params, p_result, p_excep, p_argerr):
        member = emu.__dict__.get("_automation_names", [])[dispid - 1]
        args = []
        if p_params:
            p_args, _, count, _ = struct.unpack("<IIII", emu.read(p_params, 16))
            args = [_read_variant(emu, p_args + 16 * i) for i in reversed(range(count))]
        emu.events.append(("Automation", self.name, member, flags, args))
        result = None
        if flags & 4:  # DISPATCH_PROPERTYPUT
            self.values[member] = args[-1] if args else None
        elif member in self.OBJECTS:
            template = (emu.state.get("outlook_application") or {}).get("template", {})
            result = Automation(emu, member, template if member == "CreateItemFromTemplate" else None)
        elif member == "Resolve":
            result = (emu.state.get("outlook_application") or {}).get("resolve", True)
        else:
            result = self.values.get(member)
        if p_result:
            _write_variant(emu, p_result, result)
        return S_OK


def _wide(emu, p: int) -> str:
    data = b""
    while p and emu.read(p + len(data), 2) != b"\0\0":
        data += emu.read(p + len(data), 2)
    return data.decode("utf-16-le")


def _read_variant(emu, p: int):
    vt = struct.unpack("<H", emu.read(p, 2))[0]
    if vt & 0x4000:  # VT_BYREF
        target = emu.u32(p + 8)
        if vt & 0xFFF == 12:  # VT_VARIANT
            return _read_variant(emu, target)
        return ("byref", vt, target)
    if vt in (0, 1):
        return None
    if vt == 2:
        return struct.unpack("<h", emu.read(p + 8, 2))[0]
    if vt == 3:
        return struct.unpack("<i", emu.read(p + 8, 4))[0]
    if vt == 8:
        return _wide(emu, emu.u32(p + 8))
    if vt == 11:
        return struct.unpack("<h", emu.read(p + 8, 2))[0] != 0
    if vt == 9:
        obj = objects(emu).get(emu.u32(p + 8))
        return obj if obj is not None else ("dispatch", emu.u32(p + 8))
    return ("vt", vt, emu.read(p + 8, 8).hex())


def _write_variant(emu, p: int, value) -> None:
    from .other import alloc_bstr

    if value is None:
        emu.write(p, struct.pack("<HHHHQ", 0, 0, 0, 0, 0))
    elif isinstance(value, bool):
        emu.write(p, struct.pack("<HHHHhxxxxxx", 11, 0, 0, 0, -1 if value else 0))
    elif isinstance(value, int):
        emu.write(p, struct.pack("<HHHHixxxx", 3, 0, 0, 0, value))
    elif isinstance(value, str):
        emu.write(p, struct.pack("<HHHHIxxxx", 8, 0, 0, 0, alloc_bstr(emu, value)))
    elif isinstance(value, MapiObject):
        value.refs += 1
        emu.write(p, struct.pack("<HHHHIxxxx", 9, 0, 0, 0, value.address))
    else:
        raise ValueError(f"no VARIANT for {value!r}")


class AddrBook(MapiObject):
    """The session's address book. Address is Outlook's address book dialog: the user's choice is
    emu.state["address_book"], a list of recipients ({tag: value} each) put in the first well; with none, the
    user cancels. What the program asked for (caption, flags, wells and the recipients shown first) is recorded
    in events."""

    interface = "IAddrBook"

    def PrepareRecips(self, emu, flags, p_tags, p_list):
        """Give each recipient the properties asked for, in that order, then the others it has, as MAPI does:
        from its address-book entry in emu.state["address_entries"] ({entry ID: {tag: value}}) for its
        PR_ENTRYID, and what the recipient already has. A property asked for that neither has comes back as
        PT_ERROR. The request is recorded in events."""
        tags = []
        if p_tags:
            n = emu.u32(p_tags)
            tags = list(struct.unpack(f"<{n}I", emu.read(p_tags + 4, 4 * n)))
        entries = read_adrlist(emu, p_list)
        emu.events.append(("IAddrBook::PrepareRecips", flags, [hex(x) for x in tags], entries))
        book = emu.state.get("address_entries", {})
        for i, entry in enumerate(entries):
            known = {**entry, **book.get(entry.get(PR_ENTRYID), {})}
            wanted = tags + [tag for tag in known if tag not in tags]  # those asked for first, then the rest
            props = emu.alloc(16 * max(len(wanted), 1))
            for k, tag in enumerate(wanted):
                value = known.get(tag)
                if value is None:
                    write_prop(emu, props + 16 * k, (tag & 0xFFFF0000) | PT_ERROR, MAPI_E_NOT_FOUND)
                else:
                    write_prop(emu, props + 16 * k, tag, value)
            emu.write(p_list + 4 + 12 * i + 4, struct.pack("<II", len(wanted), props))
        return S_OK

    def Address(self, emu, p_ui_param, p_params, p_list):
        caption = emu.u32(p_params + 0x24)
        wells = emu.u32(p_params + 0x30)
        titles = emu.u32(p_params + 0x38)
        shown = read_adrlist(emu, emu.u32(p_list)) if p_list else []
        emu.events.append(("IAddrBook::Address", {
            "caption": emu.cstr(caption).decode("cp1252") if caption else None,
            "flags": emu.u32(p_params + 8), "wells": wells,
            "titles": [emu.cstr(emu.u32(titles + 4 * i)).decode("cp1252") for i in range(wells)] if titles else [],
            "shown": shown}))
        choice = emu.state.get("address_book")
        if choice is None:
            return MAPI_E_USER_CANCEL
        recipients = [dict(r) for r in choice]
        for r in recipients:
            r.setdefault(0x0C150003, 1)  # PR_RECIPIENT_TYPE: MAPI_TO, the first well
        emu.put_u32(p_list, write_adrlist(emu, recipients))
        return S_OK


PS_PUBLIC_STRINGS = bytes.fromhex("2903020000000000c000000000000046")


@dataclass
class FormSpec:
    """A form in the forms registry: its display name, message class and the fields it defines, as
    (property type, name) pairs. CalcFormPropSet gives each field as a named property in PS_PUBLIC_STRINGS
    under its name, which is also its display name."""

    name: str
    message_class: str
    fields: List[Tuple[int, str]] = field(default_factory=list)


class FormInfo(MapiObject):
    interface = "IMAPIFormInfo"

    def __init__(self, emu, spec: FormSpec):
        super().__init__(emu, {PR_DISPLAY_NAME: spec.name, 0x001A001E: spec.message_class})
        self.spec = spec

    def CalcFormPropSet(self, emu, flags, p_out):
        """An SMAPIFormPropArray: the count, padding, then 48 bytes per field (flags, type, MAPINAMEID, display
        name, special type and its union)."""
        fields = self.spec.fields
        block = emu.alloc(8 + 48 * len(fields))
        emu.write(block, struct.pack("<II", len(fields), 0))
        guid = emu.alloc_bytes(PS_PUBLIC_STRINGS)
        for i, (kind, name) in enumerate(fields):
            wide = emu.alloc_bytes(name.encode("utf-16-le") + b"\0\0")
            display = emu.alloc_bytes(name.encode("cp1252") + b"\0")
            emu.write(block + 8 + 48 * i, struct.pack("<II III II 12x II", 0, kind, guid, 1, wide, display, 0, 0, 0))
        emu.put_u32(p_out, block)
        return S_OK


class FormMgr(MapiObject):
    """The forms manager. SelectForm is Outlook's form chooser: the user's choice is emu.state["choose_form"], a
    FormSpec; with none, the user cancels. Every other method is recorded in events, as for any fake."""

    interface = "IMAPIFormMgr"

    def SelectForm(self, emu, ui_param, flags, p_title, p_folder, p_out):
        emu.events.append(("IMAPIFormMgr::SelectForm", emu.cstr(p_title).decode("cp1252") if p_title else None,
                           flags, p_folder))
        choice = emu.state.get("choose_form")
        if choice is None:
            emu.put_u32(p_out, 0)
            return MAPI_E_USER_CANCEL
        emu.put_u32(p_out, FormInfo(emu, choice).address)
        return S_OK


    def SelectMultipleForms(self, emu, ui_param, flags, p_title, p_folder, p_in, p_out):
        """Outlook's chooser for several forms: emu.state["choose_forms"], a list of FormSpec; with none, the user
        cancels. The result is an SMAPIFormInfoArray (count, then one IMAPIFormInfo pointer per form)."""
        emu.events.append(("IMAPIFormMgr::SelectMultipleForms", emu.cstr(p_title).decode("cp1252") if p_title else None,
                           flags, emu.u32(p_in) if p_in else 0))
        choice = emu.state.get("choose_forms")
        if choice is None:
            emu.put_u32(p_out, 0)
            return MAPI_E_USER_CANCEL
        infos = [FormInfo(emu, spec).address for spec in choice]
        emu.put_u32(p_out, emu.alloc_bytes(struct.pack(f"<I{len(infos)}I", len(infos), *infos)))
        return S_OK


@_mapi(30, 2)
def MAPIOpenFormMgr(emu, session, p_out):
    emu.put_u32(p_out, FormMgr(emu).address)
    return S_OK


IID_CUSTOM_ACTION = bytes.fromhex("110e020000000000c000000000000046")  # {00020E11-0000-0000-C000-000000000046}
IID_CUSTOM_ACTION_CALLBACK = bytes.fromhex("100e020000000000c000000000000046")  # {00020E10-...}, Outlook's side


class CustomAction(MapiObject):
    """A custom action, as its DLL's export gives it. Every call is recorded in emu.events. Install calls the
    object Outlook gives it back (version, window, session) and records the answers. ChooseValue writes
    emu.state["custom_action_choice"], (options, value), into Outlook's buffers. Run records the message's
    properties and the strings it is given."""

    interface = "ICustomAction"

    def QueryInterface(self, emu, iid, p_out):
        wanted = emu.read(iid, 16)
        emu.events.append(("CustomAction::QueryInterface", wanted.hex()))
        if wanted not in (IID_CUSTOM_ACTION, bytes.fromhex("00000000000000000c00000000000046")):
            emu.put_u32(p_out, 0)
            return 0x80004002  # E_NOINTERFACE
        return super().QueryInterface(emu, iid, p_out)

    def Install(self, emu, p_callback, mode):
        vtable = emu.u32(p_callback)
        out = emu.alloc(8)
        answers = {}
        iid = emu.alloc_bytes(IID_CUSTOM_ACTION_CALLBACK)
        answers["QueryInterface"] = (emu.call(emu.u32(vtable), p_callback, iid, out), hex(emu.u32(out)))
        emu.put_u32(out, 0)
        for flags in (1, 2, 4):
            emu.put_u32(out, 0)
            answers[f"GetVersion({flags})"] = (emu.call(emu.u32(vtable + 0xC), p_callback, out, flags), hex(emu.u32(out)))
        answers["GetWindow"] = (emu.call(emu.u32(vtable + 0x10), p_callback, out), hex(emu.u32(out)))
        answers["GetSession"] = (emu.call(emu.u32(vtable + 0x14), p_callback, out), emu.u32(out))
        self.callback = p_callback
        emu.events.append(("CustomAction::Install", mode, answers))
        return S_OK

    def Uninstall(self, emu):
        emu.events.append(("CustomAction::Uninstall",))
        return S_OK

    def ChooseValue(self, emu, window, p_options, options_size, p_value, value_size):
        before = (emu.cstr(p_options).decode("cp1252"), emu.cstr(p_value).decode("cp1252"))
        emu.events.append(("CustomAction::ChooseValue", window, before, options_size, value_size))
        choice = emu.state.get("custom_action_choice")
        if choice is None:
            return 0x80040113  # MAPI_E_USER_CANCEL
        emu.write(p_options, choice[0].encode("cp1252")[: options_size - 1] + b"\0")
        emu.write(p_value, choice[1].encode("cp1252")[: value_size - 1] + b"\0")
        return S_OK

    def Method18(self, emu, a):
        emu.events.append(("CustomAction::Method18", a))
        return S_OK

    def Run(self, emu, a, b, c, d):
        def describe(v):
            obj = objects(emu).get(v)
            if obj is not None:
                return (type(obj).__name__, obj.props.get(0x0037001E))
            try:
                text = emu.cstr(v)
                return text.decode("cp1252") if v >= 0x10000 and text.isascii() else hex(v)
            except Exception:
                return hex(v)
        entry_id = emu.read(d, c) if d and c < 0x1000 else b""
        emu.events.append(("CustomAction::Run", describe(a), describe(b), c, entry_id))
        return emu.state.get("custom_action_result", S_OK)


def install_custom_action_dll(name: str, ordinal: int) -> None:
    """Make LoadLibraryA(<any path>\\name) give a fake DLL whose export `ordinal` returns a CustomAction."""
    from .winapi import FAKE_MODULES

    def factory(emu):
        emu.events.append(("CustomActionDll", name, ordinal))
        return CustomAction(emu).address

    FAKE_MODULES.setdefault(name.upper(), {})[ordinal] = (factory, 0)


class ExchExtCallback(MapiObject):
    """What Outlook gives an Exchange client extension: here, just its session."""

    interface = "IExchExtCallback"
    VERSION = 0x000D0000  # what Install checks the high word of (Outlook 97)

    def __init__(self, emu, session: Session):
        super().__init__(emu)
        self.session = session

    # IUnknown and IExchExtCallback only. Outlook's own callback also has IOutlookExtCallback, which the Rules
    # Wizard asks for only to give the Office Assistant (not faked) its window.
    IIDS = (bytes.fromhex("00000000000000000c00000000000046"), bytes.fromhex("100d020000000000c000000000000046"))

    def QueryInterface(self, emu, iid, p_out):
        if emu.read(iid, 16) not in self.IIDS:
            emu.events.append(("IExchExtCallback::QueryInterface", emu.read(iid, 16).hex()))
            emu.put_u32(p_out, 0)
            return E_NOINTERFACE
        return super().QueryInterface(emu, iid, p_out)

    def GetVersion(self, emu, p_version, flags):
        emu.put_u32(p_version, self.VERSION)
        return S_OK

    def ChooseFolder(self, emu, p_choice):
        """Outlook's folder chooser, given an EXCHEXTCHOOSEFOLDER (0x44 bytes): its size, window, caption, label,
        ..., flags (+0x28), then the store (+0x2C) and folder (+0x30) shown first, which the choice replaces, and
        the chosen folder's name (+0x34, allocated as MAPIAllocateBuffer would). The user's choice is
        emu.state["choose_folder"], (store entry ID, folder entry ID) from the session's stores; with none, the
        user cancels. The caption, label, flags and the folder shown first are recorded in events."""
        caption, label = (emu.cstr(emu.u32(p_choice + o)).decode("cp1252") if emu.u32(p_choice + o) else None
                          for o in (8, 12))
        shown = objects(emu).get(emu.u32(p_choice + 0x30))
        emu.events.append(("IExchExtCallback::ChooseFolder", caption, label, emu.u32(p_choice + 0x28),
                           getattr(shown, "entry_id", None)))
        choice = emu.state.get("choose_folder")
        spec = next((s for s in self.session.store_specs if choice and s.entry_id == choice[0]), None)
        if spec is None:
            return MAPI_E_USER_CANCEL
        store = MessageStore(emu, spec)
        out = emu.alloc(4)
        if store.OpenEntry(emu, len(choice[1]), emu.alloc_bytes(choice[1]), 0, 0, 0, out) != S_OK:
            return MAPI_E_NOT_FOUND
        folder = objects(emu)[emu.u32(out)]
        emu.put_u32(p_choice + 0x2C, store.address)
        emu.put_u32(p_choice + 0x30, folder.address)
        emu.put_u32(p_choice + 0x34, emu.alloc_bytes(folder.name.encode("cp1252") + b"\0"))
        return S_OK

    def GetMenuPos(self, emu, command, p_menu, p_first, p_last, flags):
        """Where Outlook's command `command` is: in one popup menu, made once per callback, at position 0."""
        from . import user32

        if not getattr(self, "menu", 0):
            self.menu = user32.CreatePopupMenu(emu)
        emu.events.append(("IExchExtCallback::GetMenuPos", command))
        emu.put_u32(p_menu, self.menu)
        for p in (p_first, p_last):
            if p:
                emu.put_u32(p, 0)
        return S_OK

    def GetRecipients(self, emu, p_list):
        """The recipients of the item the window shows (emu.state["current_item"]), as an ADRLIST."""
        item = emu.state.get("current_item")
        emu.put_u32(p_list, write_adrlist(emu, [dict(r) for r in item.recipients] if item is not None else []))
        return S_OK

    def GetSession(self, emu, p_session, p_address_book):
        if p_session:
            self.session.refs += 1
            emu.put_u32(p_session, self.session.address)
        if p_address_book:
            emu.put_u32(p_address_book, AddrBook(emu).address)
        return S_OK

    def GetWindow(self, emu, p_hwnd):
        emu.put_u32(p_hwnd, 0)
        return S_OK

    def GetObject(self, emu, p_store, p_object):
        """The object Outlook is showing, and its store: the item in emu.state["current_item"] (a Message, as in
        a window showing a message), or else the default store's Inbox. Neither if the profile has no default
        store."""
        spec = next((s for s in self.session.store_specs if s.default), None)
        store = MessageStore(emu, spec) if spec else None
        item = emu.state.get("current_item")
        if item is not None and spec is not None:
            item.refs += 1
            if p_store:
                emu.put_u32(p_store, store.address)
            emu.put_u32(p_object, item.address)
            return S_OK
        folder = None
        if spec is not None:
            inbox = spec.standard.get("Inbox", b"")
            folder = Folder(emu, {PR_ENTRYID: inbox, PR_DISPLAY_NAME: "Inbox", PR_OBJECT_TYPE: MAPI_FOLDER})
            folder.spec, folder.entry_id = spec, inbox
        if p_store:
            emu.put_u32(p_store, store.address if store else 0)
        if p_object:
            emu.put_u32(p_object, folder.address if folder else 0)
        return S_OK if spec else MAPI_E_NOT_FOUND


@_mapi(80, 2)
def LPropCompareProp(emu, p_a, p_b):
    """Compare two property values of the same type: below, at or above 0 as the first is less, equal or more.
    Binary values compare by size, then by bytes."""
    tag_a, a = read_prop(emu, p_a)
    tag_b, b = read_prop(emu, p_b)
    if isinstance(a, bytes) and isinstance(b, bytes):
        a, b = (len(a), a), (len(b), b)
    return 0 if a == b else (0xFFFFFFFF if a < b else 1)


@_mapi(78, 3)
def FPropContainsProp(emu, p_dst, p_src, fuzzy):
    """Whether the first value contains the second: the whole of it (FL_FULLSTRING, 0), a substring (1) or a prefix
    (2); with FL_IGNORECASE (0x10000) case is ignored. Strings and binary values."""
    _, dst = read_prop(emu, p_dst)
    _, src = read_prop(emu, p_src)
    if isinstance(dst, str) and isinstance(src, str) and fuzzy & 0x10000:
        dst, src = dst.lower(), src.lower()
    if not isinstance(dst, (str, bytes)) or type(dst) is not type(src):
        return 0
    level = fuzzy & 0xFFFF
    if level == 1:
        return int(src in dst)
    if level == 2:
        return int(dst.startswith(src))
    return int(dst == src)


@_mapi(138, 3)
def PpropFindProp(emu, p_props, count, tag):
    """The address of the property in the array with this tag (ignoring the type when it is PT_UNSPECIFIED), or 0."""
    for i in range(count):
        p = p_props + 16 * i
        found = emu.u32(p)
        if found == tag or ((tag & 0xFFFF) == 0 and found >> 16 == tag >> 16):
            return p
    return 0
