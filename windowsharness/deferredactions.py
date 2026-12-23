"""Outlook's own handling of a deferred action message, called by itself, for Outlook 2002 to Microsoft 365.

When a rule's actions need the client, the Exchange server leaves a message in the mailbox's Deferred Action Folder. Outlook
reads that folder's contents table and handles one row at a time: it opens the message, asks it for its actions, opens the
original message, runs the rule on it and deletes the deferred action message. Here the row, the message and the folder are
the harness's own, made from a row that the version uploaded to its rules table (serverrules.py). The original message is a
real one, in a Mailbox (outlook*_run).
"""
from __future__ import annotations

import struct
from typing import Optional

from unicorn import x86_const

from . import mapi, realmapi, serverrules

DEFERRED_ACTION = "IPC.Microsoft Exchange 4.0.Deferred Action"
(PR_MESSAGE_CLASS, PR_DAM_ORIGINAL_ENTRYID, PR_ENTRYID, PR_RULE_FOLDER_ENTRYID, PR_CREATION_TIME, PR_RULE_ID,
 PR_RULE_PROVIDER, PR_DAM_BACK_PATCHED, PR_DISPLAY_NAME, PR_RULE_IDS, STALE_FLAGS) = COLUMNS = (
    0x001A001E, 0x66460102, 0x0FFF0102, 0x66510102, 0x30070040, 0x66740014, 0x6681001E, 0x6647000B, 0x3001001E, 0x66750102,
    0x0E2E0003)
CREATED = 0x01C72D36D50D4000  # 1 January 2007
ENTRY_ID = b"DEFERRED-ACTION-MESSAGE"

# Each version's function that handles one row, whether it is given the watched folder's object as well as the row, and where
# that object has the store and the folder, and the function's own object has the session and the watched folder's object.
FUNCTIONS = {
    "2002": (0x34AA48CD, True, 0x4, 0xC, 0x4, None), "2003": (0x30601828, True, 0xC, 0x10, 0x4, 0x10),
    "2010": (0x309E8AB2, False, 0x8, 0xC, 0x8, 0xC),
    "2013": (0xEDFE6F, False, 0x8, 0xC, 0x8, 0xC), "2016": (0x141002BB8, False, 0x10, 0x18, 0x10, 0x18),
    "2019": (0x14155ECD8, False, 0x10, 0x18, 0x10, 0x18), "2021": (0x141566CB0, False, 0x10, 0x18, 0x10, 0x18),
    "2024": (0x140A2C088, False, 0x10, 0x18, 0x10, 0x18), "365": (0x140B03900, False, 0x10, 0x18, 0x10, 0x18)}

# Outlook 2003 handles the row on a thread of its own, and hands running the rule to Outlook's main thread: this function
# registers a routine (its first argument) with its parameter (the second) for that thread, and waits for it. With no such
# threads here, the routine is called in its place. The watched folder's object has two stores for the main thread too, the
# one with the original message and the one to open other folders from, and the function's own object.
HAND_OVER = {"2003": 0x30600C77}
MAIN_STORE, OTHER_STORE, OWN = 0x4, 0x8, 0x20
# For Cached Exchange Mode, Outlook 2003 goes through the rows of the folder's table with this function, which is given the
# watched folder's object (with the table), the mode's bit and where to say that a message was left.
WAITING_2003, WAITING_TABLE = 0x30601D30, 0x14
# Outlook 2007 does the same, but its function for a row first asks for the session that a started Outlook keeps for each
# thread. There is none here, so its steps are called one at a time: a new message object, reading the row into it, and
# running its actions, which says whether the message is then to be deleted.
MESSAGE_2007, READ_2007, RUN_2007 = 0x3065357A, 0x303AB2CC, 0x302C64AB
STRINGS_2007 = 0x300065E5  # chooses the string functions for the system's code page, for the path of an old rules file


class Actions(mapi.MapiObject):
    """The object that a deferred action message's PR_CLIENT_ACTIONS opens as."""

    interface = "IExchangeRuleAction2"

    def __init__(self, emu, actions, original: bytes):
        super().__init__(emu)
        self.actions, self.original = list(actions), original

    def ActionCount(self, emu, p_count):
        emu.put_u32(p_count, len(self.actions))
        return 0

    def GetAction(self, emu, index, p_rule_id, p_out):
        if index >= len(self.actions):
            return mapi.MAPI_E_NOT_FOUND
        if p_rule_id:
            emu.write(p_rule_id, struct.pack("<Q", 1))
        items = emu.unpack("IIP", serverrules.write_actions(emu, (1, [self.actions[index]])))[2]
        emu.put_ptr(p_out, serverrules._allocated(emu, emu.read(items, serverrules.action_size(emu))))
        return 0

    def GetOriginalEntryID(self, emu, p_out):
        """A copy of PR_DAM_ORIGINAL_ENTRYID in one block of memory, as EMSMDB32 gives it (Outlook 2016: 0x18041A4DC)."""
        head = emu.arch.layout("IP")
        block = serverrules._allocated(emu, bytes(head.size) + self.original)
        emu.write(block, head.pack(len(self.original), block + head.size))
        emu.put_ptr(p_out, block)
        return 0


class Message(mapi.Message):
    """A deferred action message."""

    actions, original = (), b""

    def OpenProperty(self, emu, tag, p_iid, options, flags, p_out):
        if tag >> 16 != mapi.PR_CLIENT_ACTIONS >> 16:
            return super().OpenProperty(emu, tag, p_iid, options, flags, p_out)
        emu.put_ptr(p_out, Actions(emu, self.actions, self.original).address)
        return 0


class DeferredActions:
    """A Mailbox's Deferred Action Folder, for one version of Outlook."""

    def __init__(self, box, version: str):
        self.box, self.emu, self.version = box, box.emu, version
        self.delete: Optional[bool] = None  # Outlook 2007: whether the last deferred action message is to be deleted
        if version == "2007":
            box._call(STRINGS_2007, 0)
        if version in HAND_OVER:
            # push [esp+8]; call [esp+8]; xor eax, eax; ret 8
            direct = self.emu.native("deferredactions.hand_over", bytes.fromhex("ff742408ff54240833c0c20800"))
            self.emu.watch(box._at(HAND_OVER[version]), lambda emu: emu.uc.reg_write(x86_const.UC_X86_REG_EIP, direct))

    def _properties(self, row, message: int, data: Optional[bytes], provider: Optional[str], entry_id: bytes) -> dict:
        """The deferred action message that a server rule, `row`, leaves for a message, and its row in the folder's table."""
        emu, box = self.emu, self.box
        actions = [dict(action) for action in row[0x668000FE][1]]
        if data is not None:
            actions[0]["data"] = data
        original = realmapi.get_prop(emu, message, PR_ENTRYID)
        deferred = Message(emu, {PR_ENTRYID: entry_id})
        deferred.actions, deferred.original = actions, original
        mapi.messages(emu)[entry_id] = deferred
        return dict(zip(COLUMNS, (
            DEFERRED_ACTION, original, entry_id, realmapi.get_prop(emu, box.folder, PR_ENTRYID), CREATED, 1,
            provider or row[PR_RULE_PROVIDER], 0, "", struct.pack("<Q", 1) * len(actions), 0)))

    def _objects(self, folder: int):
        """The watched folder's object and the function's own object, for the versions that take them."""
        emu, box = self.emu, self.box
        _, _, store, at_folder, at_session, at_watched = FUNCTIONS[self.version]
        watched, own = emu.alloc_bytes(bytes(0x200)), emu.alloc_bytes(bytes(0x200))
        emu.put_ptr(watched + store, box.store)
        emu.put_ptr(watched + at_folder, folder)
        emu.put_ptr(own + at_session, box.session)
        if self.version in HAND_OVER:
            for at, value in ((MAIN_STORE, box.store), (OTHER_STORE, box.store), (OWN, own)):
                emu.put_ptr(watched + at, value)
        if at_watched:
            emu.put_ptr(own + at_watched, watched)
        return watched, own

    def run_waiting(self, waiting) -> int:
        """Outlook 2003: go through every message waiting in the folder, as it does for Cached Exchange Mode. `waiting` is
        pairs of a server rule and the message it left a deferred action message for."""
        emu = self.emu
        rows = [self._properties(row, message, None, None, ENTRY_ID + b"-%d" % i)
                for i, (row, message) in enumerate(waiting)]
        table = mapi.Table(emu, rows)
        table.columns = list(COLUMNS[:-1])  # without the stale flags, as Outlook 2003 asks for them
        watched, own = self._objects(mapi.Folder(emu, {PR_DISPLAY_NAME: "Deferred Action"}).address)
        emu.put_ptr(watched + WAITING_TABLE, table.address)
        return self.box._call(WAITING_2003, own, watched, 0, 0)

    def run(self, row, message: int, data: Optional[bytes] = None, provider: Optional[str] = None) -> int:
        """Handle the deferred action message that a server rule, `row`, leaves for a message in the Mailbox's folder. `data`
        and `provider` replace the action's data and the rule's provider. Returns the function's result; mapi.actions says
        whether it deleted the deferred action message, except in Outlook 2007 (see `delete`)."""
        emu, box = self.emu, self.box
        values = self._properties(row, message, data, provider, ENTRY_ID)
        folder = mapi.Folder(emu, {PR_DISPLAY_NAME: "Deferred Action"})
        table_row = serverrules.write_props(emu, values.items())

        if self.version == "2007":
            return self._run_2007(table_row, folder.address)
        function, two = FUNCTIONS[self.version][:2]
        watched, own = self._objects(folder.address)
        arguments = (watched, table_row, 0) if two else (table_row,)
        return box._call(function, own, *arguments, *((0,) if self.version == "2003" else ()))

    def _run_2007(self, table_row: int, folder: int) -> int:
        emu, box = self.emu, self.box
        message, own, p_delete = emu.alloc_bytes(bytes(0x200)), emu.alloc_bytes(bytes(0x200)), emu.alloc(8)
        emu.put_ptr(own + 4, box.session)
        box._call(MESSAGE_2007, message)
        error = box._call(READ_2007, message, table_row, folder, 0, box.store)
        if error:
            self.delete = False
            return error
        error = box._call(RUN_2007, own, message, box.store, 0, box.store, p_delete, 0)
        self.delete = bool(emu.u32(p_delete))
        return error
