"""The message that Outlook 2002 and later keep their rules in, read and written by Outlook's own functions.

Outlook 2002 moved the rules from a file to a hidden message in the Inbox (class IPM.RuleOrganizer), with the rules in
PR_RW_RULES_STREAM. Outlook loads them with one function, which also brings in the rules file of an older version and, in
Outlook 2007 and 2010, adds the "Clear categories on mail" rule. The functions are called here on the Inbox of a Mailbox
(outlook*_run), without starting Outlook.
"""
from __future__ import annotations

import importlib
from typing import Dict, List, Tuple

from . import clock, filesystem, realmapi, registry, serverrules, winapi

CLASS, SUBJECT = "IPM.RuleOrganizer", "Outlook Rules Organizer"
PR_MESSAGE_CLASS, PR_SUBJECT, PR_RW_RULES_STREAM = 0x001A001E, 0x0037001E, 0x68020102
MAPI_ASSOCIATED, KEEP_OPEN_READWRITE = 0x40, 2
SECOND = 10_000_000

# Loads a store's rules: thiscall (0, session, store, Inbox, flags).
LOAD = {"2002": 0x3463EA84, "2003": 0x300C3C57, "2007": 0x309EBC50, "2010": 0x3015BC2B}
SAVE_2002 = 0x34AB9B51  # thiscall (session, flags, Inbox)
STRINGS_2007 = 0x300065E5  # chooses the string functions for the system's code page, for the path of an old rules file
RULES_FILE = "C:\\WINDOWS\\APPLICATION DATA\\MICROSOFT\\OUTLOOK\\RULES.RWZ"  # the older versions', for this profile
OTHER_PROGRAM = 0xBEEF  # the process id of the program that holds the file
PREFERENCES = "Software\\Microsoft\\Office\\%s\\Outlook\\Preferences"
OFFICE = {"2007": "12.0", "2010": "14.0"}


class RulesMessage:
    """The rules message of a Mailbox's store, for one version of Outlook."""

    def __init__(self, box, version: str):
        self.box, self.emu, self.version = box, box.emu, version
        self.folder = box.folder = realmapi.folders_by_name(box.emu, box.store)["Inbox"]
        self.session = serverrules.session(box, version)
        self.rules = importlib.import_module(f"windowsharness.outlook{version}_rules")
        if version == "2007":
            box.emu.call(STRINGS_2007)

    def load(self) -> Tuple[int, object]:
        """Load the store's rules as Outlook does. Returns the result and the rules."""
        rules = self.rules.Rules(self.emu)
        error = self.box._call(LOAD[self.version], rules.address, 0, self.session, self.box.store, self.folder, 0)
        return error & 0xFFFFFFFF, rules

    def save(self, rules) -> int:
        """Save the rules to the message, making one if there is none (Outlook 2002)."""
        return self.box._call(SAVE_2002, rules.address, self.session, 0, self.folder) & 0xFFFFFFFF

    def add(self, data=None, message_class: str = CLASS) -> None:
        """Put a rules message in the Inbox, a second later than the last. Without `data` it has no stream."""
        emu, out = self.emu, self.emu.alloc(4)
        realmapi.check("CreateMessage", realmapi.vcall(
            emu, self.folder, realmapi.FOLDER_CREATE_MESSAGE, 0, MAPI_ASSOCIATED, out))
        message, values = emu.u32(out), {PR_MESSAGE_CLASS: message_class, PR_SUBJECT: SUBJECT}
        if data is not None:
            values[PR_RW_RULES_STREAM] = data
        realmapi.set_props(emu, message, values)
        realmapi.check("SaveChanges", realmapi.vcall(
            emu, message, realmapi.PROP_SAVE_CHANGES, KEEP_OPEN_READWRITE))
        clock.advance(emu, SECOND)

    def messages(self) -> List[Dict[int, object]]:
        """The properties of the Inbox's hidden messages."""
        from .outlook2002_run import all_props
        emu, out = self.emu, self.emu.alloc(4)
        realmapi.check("GetContentsTable", realmapi.vcall(
            emu, self.folder, realmapi.CONTAINER_GET_CONTENTS_TABLE, MAPI_ASSOCIATED, out))
        rows = realmapi._rows_then_release(emu, emu.u32(out))
        return [all_props(emu, realmapi.open_entry(emu, self.box.store, row[realmapi.PR_ENTRYID])) for row in rows]

    def streams(self) -> List[object]:
        """Each rules message's stream, or None for one without."""
        return [message.get(PR_RW_RULES_STREAM) for message in self.messages()]

    def put_old_file(self, data: bytes) -> None:
        """Put an older version's rules file where Outlook looks for it."""
        self.emu.files[RULES_FILE] = bytearray(data)

    def hold_old_file(self, access: int, share: int, locked=None) -> None:
        """Another program opens the older version's rules file, and locks the bytes `locked` (from, to) of it. `access` and
        `share` are winapi.SHARE_* bits."""
        path = filesystem.full_path(self.emu, RULES_FILE).upper()
        winapi.file_opens(self.emu).setdefault(path, []).append((OTHER_PROGRAM, 0, access, share))
        if locked:
            winapi.file_locks(self.emu).setdefault(path, []).append((OTHER_PROGRAM, 0, *locked))

    def let_go(self) -> None:
        """The other program closes the file."""
        winapi.release_locks(self.emu, OTHER_PROGRAM)

    def accept_categories(self, value: int) -> None:
        """Set AcceptCategories, which turns the "Clear categories on mail" rule off (Outlook 2007 and 2010)."""
        key = registry.table(self.emu).setdefault((0x80000001, PREFERENCES % OFFICE[self.version]), {})
        key["AcceptCategories"] = (4, value.to_bytes(4, "little"))
