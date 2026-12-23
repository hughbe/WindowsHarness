"""An Inbox with Exchange server rules, for Outlook 2002 and later's own functions that write rules to the server and read
them back, called on their own as the outlook*_rules and outlook*_run modules call the functions that load, save and run
rules. Outlook isn't started.

Outlook opens the Inbox's PR_RULES_TABLE as an IExchangeModifyTable: it reads the rules from the table that GetTable
gives, and writes rows with ModifyTable. A Personal Folders file has no such property, so here the real folder's
OpenProperty gives a RulesTable for it, and answers everything else itself. The table keeps the rows it is given, with
their restrictions and actions, laid out as the Exchange SDK's EDKMDB.H has them for 32-bit and 64-bit programs.
"""
from __future__ import annotations

from typing import Dict, List, Optional, Tuple

from . import mapi, realmapi
from .emu import EmuError
from .mapi import ACTION_NAMES, RESTRICTION_NAMES
from .outlook2002_rules import BUDGET
from .realmapi import read_counted

PT_UNICODE, PT_MV_UNICODE, PT_SRESTRICTION, PT_ACTIONS = 0x001F, 0x101F, 0x00FD, 0x00FE
FOLDER_OPEN_PROPERTY = 7

# A rules collection's state: whether the two sets of rules still have to be compared, or all the collection's rules are to
# be written. The flags say whether the call is from opening the store or from saving, without which nothing is written.
COMPARE, UPLOAD_ALL = 0x0, 0x8
OPENING, SAVING = 0x1, 0x2
STORE_KIND, EXCHANGE_STORE = 0x30, 2  # Outlook 2019 and later: the only kind of store whose collection has server rules

# Each version's function that brings a collection and the server's rules together, given the MAPI session, the flags and the
# Inbox; where a collection has its state; and whether the flags are passed by their address.
FUNCTIONS = {
    "2002": (0x3463F220, 0x50, True), "2003": (0x300C4936, 0x5C, True), "2007": (0x309BB0C3, 0x5C, True),
    "2010": (0x3015C4D8, 0x5C, False), "2013": (0x57154C, 0x5C, False), "2016": (0x14019F7D0, 0x80, False),
    "2019": (0x1402B3F38, 0x88, False), "2021": (0x1402D2378, 0x88, False), "2024": (0x1403D9B4C, 0x88, False),
    "365": (0x14016145C, 0x88, False)}

# Each version's function that puts Outlook's own session object around a MAPI session. Rules ask the object they are given
# for the Deleted Items folder and for the names of folders. A constructor is given a new object's size in bytes; the later
# versions' functions make the object themselves. Outlook's start also keeps an object like this in a global. That global is
# left empty here, as is everything else that only a started Outlook has.
SESSIONS = {
    "2002": (0x3493465E, 0x1D8), "2003": (0x30491401, 0x1BC), "2007": (0x300382DD, 0x370),
    "2010": (0x30055E61, 0), "2013": (0x4481BD, 0), "2016": (0x140145DF4, 0),
    "2019": (0x14020B848, 0), "2021": (0x140181FF4, 0),
    "2024": (0x1404C0BC8, 0), "365": (0x1403F9C9C, 0)}


# ----- the structures ------------------------------------------------------------------------------------------


def restriction_size(emu) -> int:
    return 16 if emu.pointer_size == 4 else 32


def read_restriction(emu, p: int):
    """An SRestriction in the form of mapi.read_restriction."""
    if not p:
        return None
    kind = emu.u32(p)
    name, u = RESTRICTION_NAMES.get(kind, kind), p + emu.pointer_size
    if name in ("AND", "OR"):
        count, items = emu.unpack("IP", u)
        return name, [read_restriction(emu, items + restriction_size(emu) * i) for i in range(count)]
    if name == "NOT":
        return name, read_restriction(emu, emu.unpack("IP", u)[1])
    if name in ("CONTENT", "PROPERTY"):
        how, tag, value = emu.unpack("IIP", u)
        return name, how, tag, read_prop(emu, value) if value else None
    if name in ("COMPAREPROPS", "BITMASK", "SIZE"):
        return (name,) + tuple(emu.unpack("III", u))
    if name == "EXIST":
        return name, emu.unpack("III", u)[1]
    if name == "SUBRESTRICTION":
        tag, inner = emu.unpack("IP", u)
        return name, tag, read_restriction(emu, inner)
    if name == "COMMENT":
        count, inner, values = emu.unpack("IPP", u)
        return name, read_restriction(emu, inner), read_props(emu, values, count)
    raise ValueError(f"restriction type {kind}")


def write_restriction(emu, restriction) -> int:
    """The address of an SRestriction made from read_restriction's form."""
    if restriction is None:
        return 0
    name, *rest = restriction
    pack = lambda fields, *values: emu.arch.layout(fields).pack(*values)  # noqa: E731
    if name in ("AND", "OR"):
        items = b"".join(emu.read(write_restriction(emu, r), restriction_size(emu)) for r in rest[0])
        body = pack("IP", len(rest[0]), emu.alloc_bytes(items or bytes(16)))
    elif name == "NOT":
        body = pack("IP", 0, write_restriction(emu, rest[0]))
    elif name in ("CONTENT", "PROPERTY"):
        body = pack("IIP", rest[0], rest[1], write_props(emu, [rest[2]]) if rest[2] else 0)
    elif name in ("COMPAREPROPS", "BITMASK", "SIZE"):
        body = pack("III", *rest)
    elif name == "EXIST":
        body = pack("III", 0, rest[0], 0)
    elif name == "SUBRESTRICTION":
        body = pack("IP", rest[0], write_restriction(emu, rest[1]))
    elif name == "COMMENT":
        body = pack("IPP", len(rest[1]), write_restriction(emu, rest[0]), write_props(emu, rest[1]))
    else:
        raise ValueError(f"restriction {restriction!r}")
    kind = {v: k for k, v in RESTRICTION_NAMES.items()}[name]
    return emu.alloc_bytes((emu.arch.pack(kind) + body).ljust(restriction_size(emu), b"\0"))


_ACTION = "IIPPII"  # the type, the flavour, a restriction, property tags, the flags, padding; then a union


def action_size(emu) -> int:
    return 48 if emu.pointer_size == 4 else 64


def read_actions(emu, p: int) -> Tuple[int, List[dict]]:
    """An ACTIONS block: its version and each action."""
    version, count, items = emu.unpack("IIP", p)
    out = []
    for i in range(count):
        at = items + action_size(emu) * i
        kind, flavour, restriction, tags, flags, _ = emu.unpack(_ACTION, at)
        u = at + emu.arch.layout(_ACTION).size
        name = ACTION_NAMES.get(kind, kind)
        action = {"type": name, "flavor": flavour, "flags": flags}
        if restriction:
            action["restriction"] = read_restriction(emu, restriction)
        if tags:
            action["tags"] = [emu.u32(tags + 4 + 4 * n) for n in range(emu.u32(tags))]
        if name in ("OP_MOVE", "OP_COPY"):
            store, p_store, folder, p_folder = emu.unpack("IPIP", u)
            action["store"], action["folder"] = _bytes(emu, p_store, store), _bytes(emu, p_folder, folder)
        elif name in ("OP_REPLY", "OP_OOF_REPLY"):
            size, entry = read_counted(emu, u)
            action["entry_id"] = _bytes(emu, entry, size)
            action["template_guid"] = emu.read(u + emu.arch.layout("IP").size, 16)
        elif name == "OP_DEFER_ACTION":
            size, data = read_counted(emu, u)
            action["data"] = _bytes(emu, data, size)
        elif name == "OP_BOUNCE":
            action["code"] = emu.u32(u)
        elif name in ("OP_FORWARD", "OP_DELEGATE"):
            action["recipients"] = [read_props(emu, *row) for row in realmapi.rows_of(emu, emu.ptr(u))]
        elif name == "OP_TAG":
            action["tag"] = read_prop(emu, u)
        out.append(action)
    return version, out


def write_actions(emu, value: Tuple[int, List[dict]]) -> int:
    """The address of an ACTIONS block made from read_actions' form."""
    version, actions = value
    kinds, items = {v: k for k, v in ACTION_NAMES.items()}, b""
    counted = lambda data: realmapi.counted(emu, len(data), emu.alloc_bytes(data) if data else 0)  # noqa: E731
    for action in actions:
        name, tags = action["type"], action.get("tags")
        head = emu.arch.layout(_ACTION).pack(
            kinds.get(name, name), action["flavor"], write_restriction(emu, action.get("restriction")),
            emu.alloc_bytes(b"".join(n.to_bytes(4, "little") for n in [len(tags)] + tags)) if tags else 0,
            action["flags"], 0)
        body = b""
        if name in ("OP_MOVE", "OP_COPY"):
            body = counted(action["store"]) + counted(action["folder"])
        elif name in ("OP_REPLY", "OP_OOF_REPLY"):
            body = counted(action["entry_id"]) + action["template_guid"]
        elif name == "OP_DEFER_ACTION":
            body = counted(action["data"])
        elif name == "OP_BOUNCE":
            body = action["code"].to_bytes(4, "little")
        elif name in ("OP_FORWARD", "OP_DELEGATE"):
            body = emu.arch.pack(realmapi.address_list(
                emu, [(write_props(emu, row), len(row)) for row in action["recipients"]]))
        elif name == "OP_TAG":
            body = _prop(emu, *action["tag"])
        items += (head + body).ljust(action_size(emu), b"\0")
    return emu.alloc_bytes(emu.arch.layout("IIP").pack(version, len(actions), emu.alloc_bytes(items or bytes(16))))


def _bytes(emu, p: int, size: int) -> bytes:
    return emu.read(p, size) if size else b""


def read_prop(emu, p: int) -> Tuple[int, object]:
    """An SPropValue as its tag and value, with a rule's condition and actions read too."""
    tag = emu.u32(p)
    if tag & 0xFFFF == PT_SRESTRICTION:
        return tag, read_restriction(emu, emu.ptr(p + 8))
    if tag & 0xFFFF == PT_ACTIONS:
        return tag, read_actions(emu, emu.ptr(p + 8))
    if tag & 0xFFFF == PT_UNICODE:
        return tag, mapi._wstr(emu, emu.ptr(p + 8))
    if tag & 0xFFFF == PT_MV_UNICODE:
        count, items = read_counted(emu, p + 8)
        return tag, [mapi._wstr(emu, item) for item in emu.pointers(items, count)]
    return tag, realmapi.read_value(emu, p)


def read_props(emu, p: int, count: int) -> List[Tuple[int, object]]:
    return [read_prop(emu, p + realmapi.prop_size(emu) * i) for i in range(count)]


def _prop(emu, tag: int, value) -> bytes:
    size = realmapi.prop_size(emu)
    writer = {PT_SRESTRICTION: write_restriction, PT_ACTIONS: write_actions}.get(tag & 0xFFFF)
    if writer:
        return (emu.arch.layout("II").pack(tag, 0) + emu.arch.pack(writer(emu, value))).ljust(size, b"\0")
    return emu.read(realmapi.prop_values(emu, {tag: value}), size)


def write_props(emu, items) -> int:
    return emu.alloc_bytes(b"".join(_prop(emu, tag, value) for tag, value in items) or bytes(16))


# ----- the table -----------------------------------------------------------------------------------------------


class _Rows(mapi.Table):
    """The table of the server's rules. Its rows are in memory from MAPI's own allocator, since the caller frees them."""

    def QueryRows(self, emu, count, flags, p_rows):
        rows = self.rows[self.position:self.position + mapi._signed32(count)]
        if not flags & 1:  # TBL_NOADVANCE
            self.position += len(rows)
        layout, entries = emu.arch.layout("IIP"), b""
        for row in rows:
            tags = self.columns if self.columns is not None else list(row)
            values = b"".join(_prop(emu, tag, row[tag]) if tag in row
                              else _prop(emu, tag & 0xFFFF0000 | mapi.PT_ERROR, mapi.MAPI_E_NOT_FOUND) for tag in tags)
            entries += layout.pack(0, len(tags), _allocated(emu, values))
        emu.put_ptr(p_rows, _allocated(emu, emu.arch.pack(len(rows)) + entries))
        return 0

    def Restrict(self, emu, p_restriction, flags):
        restriction = _plain(read_restriction(emu, p_restriction))
        self.rows = [row for row in self.all_rows if restriction is None or mapi.matches(row, restriction)]
        self.position = 0
        return 0

    def FindRow(self, emu, p_restriction, bookmark, flags):
        restriction = _plain(read_restriction(emu, p_restriction))
        for i in range(0 if bookmark == 0 else self.position, len(self.rows)):
            if mapi.matches(self.rows[i], restriction):
                self.position = i
                return 0
        return mapi.MAPI_E_NOT_FOUND


def _plain(restriction):
    """A restriction as mapi.matches takes it: a value without its tag."""
    if restriction is None:
        return None
    name, *rest = restriction
    if name in ("AND", "OR"):
        return name, [_plain(r) for r in rest[0]]
    if name == "NOT":
        return name, _plain(rest[0])
    if name in ("CONTENT", "PROPERTY"):
        return name, rest[0], rest[1], rest[2][1]
    return restriction


def _allocated(emu, data: bytes) -> int:
    out = emu.alloc(8)
    realmapi.check("MAPIAllocateBuffer", realmapi.call(emu, "MAPIAllocateBuffer", len(data) or 1, out))
    emu.write(emu.ptr(out), data)
    return emu.ptr(out)


class RulesTable(mapi.MapiObject):
    """The Inbox's PR_RULES_TABLE. `rows` are the server's rules, each {tag: value}; `changes` has every ModifyTable call:
    its flags, and each row's kind and properties. As Exchange does, a new row gets the next PR_RULE_ID."""

    interface = "IExchangeModifyTable"

    def __init__(self, emu, rows: Optional[List[Dict[int, object]]] = None):
        super().__init__(emu)
        self.rows: List[Dict[int, object]] = [dict(row) for row in rows or []]
        self.changes: List[tuple] = []

    def GetTable(self, emu, flags, p_out):
        emu.put_ptr(p_out, _Rows(emu, [dict(row) for row in self.rows]).address)
        return 0

    def ModifyTable(self, emu, flags, p_list):
        layout, change = emu.arch.layout("IIP"), []
        for i in range(emu.u32(p_list)):
            kind, count, values = emu.unpack("IIP", p_list + emu.pointer_size + layout.size * i)
            change.append((mapi.ROW_NAMES.get(kind, kind), dict(read_props(emu, values, count))))
        self.changes.append((flags, change))
        if flags & mapi.ROWLIST_REPLACE:
            self.rows.clear()
        for kind, values in change:
            same = [row for row in self.rows if row[mapi.PR_RULE_ID] == values.get(mapi.PR_RULE_ID)]
            if kind == "add":
                number = max([row[mapi.PR_RULE_ID] for row in self.rows], default=0) + 1
                self.rows.append({mapi.PR_RULE_ID: number, **values})
            elif kind == "modify":
                for row in same:
                    row.update(values)
            elif kind == "remove":
                self.rows = [row for row in self.rows if row not in same]
            elif kind == "empty":
                self.rows.clear()
        return 0


def session(box, version: str) -> int:
    """Outlook's own session object around the Mailbox's MAPI session: the address of its IMAPISession."""
    emu, (function, size) = box.emu, SESSIONS[version]
    own = 1  # not the session that Outlook's start made
    if size:
        made = emu.alloc_bytes(bytes(size))
        box._call(function, made, *((box.session,) if version in ("2002", "2003") else (box.session, own)))
    else:
        p_made = emu.alloc_bytes(bytes(8))
        error = emu.call(box._at(function), p_made, box.session, own, budget=BUDGET) & 0xFFFFFFFF
        made = emu.ptr(p_made)
        if error or not made:
            raise EmuError(f"Outlook's session object: 0x{error:08X}")
    return made + (0x68 if emu.pointer_size == 8 else {"2010": 0x44, "2013": 0x40}.get(version, 4))


class Server:
    """A Mailbox (outlook*_run) whose folder has the server's rules."""

    def __init__(self, box, version: str):
        self.box, self.emu, self.table = box, box.emu, RulesTable(box.emu)
        self.function, self.state, self.by_address = FUNCTIONS[version]
        self.session = session(box, version)
        self.kind = version in ("2019", "2021", "2024", "365")
        self.emu.watch(self.emu.ptr(self.emu.ptr(box.folder) + FOLDER_OPEN_PROPERTY * self.emu.pointer_size), self._open)

    def _open(self, emu) -> None:
        """At the start of IMAPIProp::OpenProperty(tag, interface, options, flags, object): return the rules table for
        PR_RULES_TABLE, and let the folder answer for anything else."""
        wide = emu.pointer_size == 8
        stack = emu.reg("rsp" if wide else "esp")
        if (emu.reg("rdx") & 0xFFFFFFFF if wide else emu.u32(stack + 8)) != mapi.PR_RULES_TABLE:
            return
        self.table.refs += 1
        emu.put_ptr(emu.ptr(stack + (0x30 if wide else 0x18)), self.table.address)
        _return_zero(emu, stack, 0 if wide else 0x18)

    def _together(self, rules, state: int, flags: int) -> int:
        emu, box = self.emu, self.box
        emu.put_u32(rules.address + self.state, state)
        if self.kind:
            emu.put_u32(rules.address + STORE_KIND, EXCHANGE_STORE)
        if self.by_address:
            arguments = self.session, emu.alloc_bytes(flags.to_bytes(4, "little")), box.folder, 0
            if self.state == 0x50:  # Outlook 2002 has no fourth argument
                arguments = arguments[:3]
        else:
            arguments = self.session, flags, 0, box.folder, 0
        return box._call(self.function, rules.address, *arguments)

    def upload(self, rules) -> int:
        """Write all the rules of a collection to the server, as saving does when the client's rules are kept."""
        return self._together(rules, UPLOAD_ALL, SAVING)

    def read(self, rules) -> int:
        """Bring in the server's rules, as opening the store does. A collection with no rules takes them without asking."""
        return self._together(rules, COMPARE, OPENING)


def _return_zero(emu, stack: int, arguments: int) -> None:
    from unicorn import x86_const as x86

    names = ("RAX", "RSP", "RIP") if emu.pointer_size == 8 else ("EAX", "ESP", "EIP")
    values = 0, stack + emu.pointer_size + arguments, emu.ptr(stack)
    for name, value in zip(names, values):
        emu.uc.reg_write(getattr(x86, "UC_X86_REG_" + name), value)
