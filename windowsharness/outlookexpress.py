"""Outlook's import of Outlook Express mail rules, without Outlook or Outlook Express being started.

OUTLLIB.DLL's HrImportRules loads IMPMAIL.DLL and gives its ImportRules a table of functions that make a rule, its
conditions and its actions. IMPMAIL's wizard calls HrImportRules with an options structure it has filled in, so this
module fills one in with what those two functions read:

* the MAPI session and an object of Outlook's that opens its default folders (`Folders`);
* the list of folders that were imported before the rules, by their Outlook Express folder ID (`_folder_list`);
* whether to read Outlook Express 4's rules, which are in the registry (`rules4`), or ask Outlook Express 5's rules
  manager for its rules (`RulesManager`). Outlook Express isn't here, so the manager is a model that returns the
  criteria and actions it's given, as the types and values IMPMAIL reads.
"""
from __future__ import annotations

import struct
from typing import Dict, List, Sequence, Tuple

from . import mapi, ole32, outlook2002_rules, realmapi, registry
from .mapi import S_OK, MapiObject
from .winapi import HANDLERS, load_library_now

CURRENT_USER = 0x80000001
RULES_KEY = "Software\\Microsoft\\Outlook Express\\Mail\\Inbox Rules"
MOVE, COPY, FORWARD, REPLY, NOT_IMPORTED, DELETE = 0x01, 0x02, 0x04, 0x08, 0x10, 0x20  # bits of `Actions`

# IMPMAIL.DLL 10.0.2627
MAPI_FUNCTIONS = 0x34307FDE  # finds the MAPI functions it calls
IMPORT_RULES = 3  # HrImportRules's last argument
OPTIONS_SIZE, SESSION, FOLDERS, FROM_VERSION_5, ADDRESS_BOOK, FOLDER_LIST = 0x100, 0x04, 0x0C, 0x28, 0x34, 0x80
NODE_SIZE, NODE_NAME, NODE_FOLDER, NODE_NEXT, NODE_CHILD, NODE_ID = 0x38, 0x00, 0x10, 0x1C, 0x20, 0x2C
CONTACTS = 10
# {626BAFE1-E5D6-11D1-B1DD-006097D503D9}, the class IMPMAIL asks COM for. {626BAFE0-...} is the interface.
RULES_MANAGER = bytes.fromhex("e1af6b62d6e5d111b1dd006097d503d9")

VT_EMPTY, VT_UI4, VT_LPSTR, VT_BLOB = 0, 19, 30, 65
NAME, CRITERIA, ACTIONS = 0, 2, 3  # a rule's properties

_UNKNOWN = mapi.INTERFACES["IStream"][:3]
mapi.INTERFACES.setdefault("OutlookFolders", _UNKNOWN + [
    ("M3", 1), ("M4", 1), ("M5", 1), ("M6", 1), ("CreateItem", 6), ("SaveItem", 6), ("GetDefaultFolder", 3)])
mapi.INTERFACES.setdefault("IOERuleManager", _UNKNOWN + [
    ("Initialize", 2), ("M4", 1), ("M5", 1), ("M6", 1), ("M7", 1), ("EnumRules", 4)])
mapi.INTERFACES.setdefault("IOEEnumRules", _UNKNOWN + [("Next", 4)])
mapi.INTERFACES.setdefault("IOERule", _UNKNOWN + [("M3", 1), ("M4", 1), ("M5", 1), ("GetProp", 4)])


def rules4(emu, rules: Sequence[Dict[str, object]]) -> None:
    """Put Outlook Express 4 rules in the registry: each a dict of its values, texts as REG_SZ and numbers as
    REG_DWORD."""
    table = registry.table(emu)
    table.setdefault((CURRENT_USER, RULES_KEY), {})
    for number, rule in enumerate(rules):
        table[(CURRENT_USER, f"{RULES_KEY}\\Rule{number:04d}")] = {
            name: (4, struct.pack("<I", value)) if isinstance(value, int) else (1, value.encode("cp1252") + b"\0")
            for name, value in rule.items()}


def variant(emu, value) -> bytes:
    """A PROPVARIANT: None, a number (VT_UI4), a text (VT_LPSTR) or bytes (VT_BLOB)."""
    if value is None:
        return bytes(16)
    if isinstance(value, int):
        return struct.pack("<HHHHII", VT_UI4, 0, 0, 0, value, 0)
    if isinstance(value, str):
        return struct.pack("<HHHHII", VT_LPSTR, 0, 0, 0, _task_memory(emu, value.encode("cp1252") + b"\0"), 0)
    return struct.pack("<HHHHII", VT_BLOB, 0, 0, 0, len(value), _task_memory(emu, value))


def _task_memory(emu, data: bytes) -> int:
    """Memory from CoTaskMemAlloc, which PropVariantClear frees."""
    block = HANDLERS["CoTaskMemAlloc"][0](emu, len(data))
    emu.write(block, data)
    return block


def texts(*items: str) -> bytes:
    """The value of a criterion with several words: each text with its NUL, then one more NUL."""
    return b"".join(item.encode("cp1252") + b"\0" for item in items) + b"\0"


Item = Tuple[int, int, object]  # a type, its flags and its value


class Rule(MapiObject):
    """One of Outlook Express 5's rules: its name, its criteria (32 bytes each) and its actions (24 bytes each)."""

    interface = "IOERule"

    def __init__(self, emu, name: str, criteria: Sequence[Item], actions: Sequence[Item]):
        super().__init__(emu)
        self.name, self.criteria, self.actions = name, criteria, actions

    def GetProp(self, emu, number, flags, p_value):
        if number == NAME:
            emu.write(p_value, variant(emu, self.name))
            return S_OK
        items, size = {CRITERIA: (self.criteria, 32), ACTIONS: (self.actions, 24)}[number]
        data = b"".join((struct.pack("<II", kind, flag) + variant(emu, value)).ljust(size, b"\0")
                        for kind, flag, value in items)
        emu.write(p_value, variant(emu, data) if data else variant(emu, None))
        return S_OK


class RulesManager(MapiObject):
    """Outlook Express 5's rules manager, with the rules it's given."""

    interface = "IOERuleManager"

    def __init__(self, emu, rules: Sequence[Tuple[str, Sequence[Item], Sequence[Item]]]):
        super().__init__(emu)
        self.rules = rules

    def QueryInterface(self, emu, iid, p_out):
        emu.put_u32(p_out, self.address)
        return S_OK

    def Initialize(self, emu, flags):
        return S_OK

    def EnumRules(self, emu, flags, kind, p_out):
        emu.put_u32(p_out, _Rules(emu, self.rules).address)
        return S_OK


class _Rules(MapiObject):
    interface = "IOEEnumRules"

    def __init__(self, emu, rules):
        super().__init__(emu)
        self.left = list(rules)

    def Next(self, emu, count, p_rules, p_fetched):
        given = self.left[:count]
        del self.left[:count]
        for i, rule in enumerate(given):
            emu.put_u32(p_rules + 4 * i, Rule(emu, *rule).address)
        if p_fetched:
            emu.put_u32(p_fetched, len(given))
        return S_OK if len(given) == count else 1


class _Factory(MapiObject):
    interface = "IClassFactory"

    def __init__(self, emu, instance: MapiObject):
        super().__init__(emu)
        self.instance = instance

    def CreateInstance(self, emu, outer, iid, p_out):
        emu.put_u32(p_out, self.instance.address)
        return S_OK


class Folders(MapiObject):
    """Outlook's object that IMPMAIL opens default folders and makes contacts with. The Contacts folder is one in the
    test mailbox."""

    interface = "OutlookFolders"

    def __init__(self, emu, contacts: int):
        super().__init__(emu)
        entry = realmapi.get_prop(emu, contacts, realmapi.PR_ENTRYID)
        self.contacts, self.made = contacts, []
        self.entry_id = emu.alloc_bytes(struct.pack("<II", len(entry), emu.alloc_bytes(entry)))

    def GetDefaultFolder(self, emu, number, p_out):
        if number != CONTACTS:
            return mapi.MAPI_E_NOT_FOUND
        emu.put_u32(p_out, self.entry_id)
        return S_OK

    def CreateItem(self, emu, folder, unused, message_class, p_out, flags):
        return realmapi.vcall(emu, folder, realmapi.FOLDER_CREATE_MESSAGE, 0, 0, p_out)

    def SaveItem(self, emu, folder, message, flags, row, unused):
        count, values = emu.u32(row + 4), emu.u32(row + 8)
        self.made.append(realmapi.props(emu, values, count))
        hr = realmapi.vcall(emu, message, realmapi.PROP_SET_PROPS, count, values, 0)
        return hr or realmapi.vcall(emu, message, realmapi.PROP_SAVE_CHANGES, 0)


def _folder_list(emu, folders: Dict[int, Tuple[str, int]]) -> int:
    """The list the folders' import leaves: a tree of 0x38-byte nodes. Here a root with each folder as its child."""
    def node(name: str, folder: int, number: int) -> int:
        address = emu.alloc_bytes(bytes(NODE_SIZE))
        emu.put_u32(address + NODE_NAME, emu.alloc_bytes(name.encode("cp1252") + b"\0"))
        emu.put_u32(address + NODE_FOLDER, folder)
        emu.put_u32(address + NODE_ID, number)
        return address

    root = node("", 0, 0xFFFFFFFF)
    link = root + NODE_CHILD
    for number, (name, folder) in folders.items():
        child = node(name, folder, number)
        emu.put_u32(link, child)
        link = child + NODE_NEXT
    return emu.alloc_bytes(struct.pack("<I", root).ljust(0x4C, b"\0"))


def import_rules(emu, session: int, folders: Dict[int, Tuple[str, int]], contacts: int,
                 rules5: Sequence[Tuple[str, Sequence[Item], Sequence[Item]]] = None, table: int = 0,
                 rules: int = 0) -> Tuple[int, str, Folders]:
    """Call Outlook 2002's HrImportRules. It reads Outlook Express 4's rules from the registry, or `rules5` from
    Outlook Express 5's manager. `folders` gives each Outlook Express folder ID its name and MAPI folder. Returns the
    result, the message IMPMAIL gives back to show, and the object that made the contacts.

    With `table` and `rules`, IMPMAIL's ImportRules is called directly, with the functions that a later Outlook's own
    code at `table` puts in its table (they take the same arguments) and its rules collection."""
    if not emu.module_named("IMPMAIL.DLL"):
        load_library_now(emu, "IMPMAIL.DLL", emu.libraries["IMPMAIL.DLL"])
        realmapi.check("IMPMAIL's MAPI functions", emu.call(MAPI_FUNCTIONS, 0, budget=outlook2002_rules.BUDGET))
    if rules5 is not None:
        factory = _Factory(emu, RulesManager(emu, rules5))
        HANDLERS["CoRegisterClassObject"][0](emu, emu.alloc_bytes(RULES_MANAGER), factory.address, 1, 1, emu.alloc(4))
    helper = Folders(emu, contacts)
    options = emu.alloc_bytes(bytes(OPTIONS_SIZE))
    for offset, value in ((SESSION, session), (FOLDERS, helper.address), (FROM_VERSION_5, int(rules5 is not None)),
                          (FOLDER_LIST, _folder_list(emu, folders))):
        emu.put_u32(options + offset, value)
    message = emu.alloc_bytes(bytes(0x104))
    budget = 10 * outlook2002_rules.BUDGET
    if table:
        functions = emu.alloc(0x40)
        emu.call(table, functions, budget=budget)
        entry = emu.module_named("IMPMAIL.DLL").exports["ImportRules"]
        hr = emu.call(entry, session, functions, rules, message, options, IMPORT_RULES, budget=budget)
    else:
        entry = emu.module_named("OUTLLIB.DLL").exports["HrImportRules"]
        hr = emu.call(entry, session, message, options, IMPORT_RULES, budget=budget)
    hr &= 0xFFFFFFFF
    return hr, emu.cstr(message).decode("cp1252"), helper
