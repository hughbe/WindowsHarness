"""Outlook 2000's own functions that run rules on a message, called on their own (outlook2002_run.py).

They need what outlook2000_rules.session makes: MAPI logged on to a profile with a Personal Folders file. Nothing here
starts Outlook, and the machine has no registered user.
"""
from __future__ import annotations

from unicorn.x86_const import UC_X86_REG_EAX

from . import outlook2000_rules, outlook2002_run, realmapi, serverrules
from .outlook2000_rules import COLLECTION, LIST_COUNT, LIST_FUNCTIONS, LIST_SIZE, LOAD, NEW_LIST, SESSION
from .outlook2002_rules import BUDGET, _stream
from .outlook2002_run import ARRIVED, IN_FOLDER, SENT  # noqa: F401
from .winapi import load_library_now


# What Outlook's start gives MSO9.DLL at 0x3A42415D to 0x3A4241B1: the registry's roots, each with its number and the name
# Outlook gives it, then the list of Outlook's settings, which are read from the registry with them.
ROOT = "_MsoFOrapiPrimeKeyCache@24"
ROOTS = (0xAA, 0x80000000, 0x3A429AC4), (0xAC, 0x80000002, 0x3A429AB8), (0xAB, 0x80000001, 0x3A429AAC)
SETTINGS, OUTLOOK_SETTINGS = "_MsoFRegHookAppTables@16", (0x3A4249B0, 0x3A426718, 0x273, 0x109)

# The newest format the profile's rules have used. Outlook asks before it loads a newer file, and keeps this after a Yes.
STAMP, OUTLOOK_2000 = 0x130, 980413

UNKNOWN_ADDREF = 1


def emulator():
    """outlook2000_rules.session, ready to run rules too."""
    emu = outlook2000_rules.session()[0]
    if not emu.module_named("MSO9.DLL"):
        load_library_now(emu, "MSO9.DLL", emu.libraries["MSO9.DLL"])
    office = emu.module_named("MSO9.DLL").exports
    for number, key, name in ROOTS:
        emu.call(office[ROOT], number, 0xB, key, 0, 0, name, budget=BUDGET)
    emu.call(office[SETTINGS], *OUTLOOK_SETTINGS, budget=BUDGET)
    return emu


class Rules:
    """A list of rules, loaded from a file as Import Rules loads one."""

    def __init__(self, emu):
        self.emu, self.address = emu, emu.alloc(LIST_SIZE + 4)
        emu.write(self.address, bytes(LIST_SIZE + 4))
        emu.call(NEW_LIST, 4, this=self.address, budget=BUDGET)
        emu.put_u32(self.address, LIST_FUNCTIONS)

    def load(self, data: bytes) -> int:
        """The HRESULT."""
        stream = _stream(self.emu, data)
        collection = self.emu.call(COLLECTION, budget=BUDGET)
        self.emu.put_u32(collection + STAMP, OUTLOOK_2000)
        result = self.emu.call(LOAD, stream.address, self.address + LIST_SIZE, self.address, this=collection,
                               budget=BUDGET) & 0xFFFFFFFF
        stream.Release(self.emu)
        return result

    @property
    def count(self) -> int:
        return self.emu.u32(self.address + LIST_COUNT)


class Mailbox(outlook2002_run.Mailbox):
    SESSION = SESSION
    JOB, RUN, FREE_JOB, JOB_SIZE = 0x3A872E9F, 0x3A87312B, 0x3A872F23, 0x30  # thiscall
    JOB_REST, RUN_ARGUMENTS = (0,), (0, 0)
    RULES_IN_ERROR = 0x3A86D03D  # thiscall (the rule's name, the error's text)

    def _watch(self) -> None:
        self.emu.watch(self.RULES_IN_ERROR, lambda emu: self._returned(
            2, lambda name, text: ("Rules in Error", emu.cstr(emu.u32(name)).decode("cp1252"),
                                   emu.cstr(emu.u32(text)).decode("cp1252"))))


class Server(serverrules.Server):
    """A Mailbox whose folder has an Exchange server's rules. The profile's store is a Personal Folders file, so the
    function that finds the default store and says whether it is an Exchange mailbox is answered here: it is.

    Outlook makes an object for the server's rules of one provider: OPEN opens the Inbox's rules table."""

    EXCHANGE_MAILBOX = 0x3A4969E2  # (session, IMsgStore **or null): whether it is
    NEW, OPEN, FREE, SIZE = 0x3A4F6F92, 0x3A4F6FD0, 0x3A4F6C19, 0x114  # thiscall
    RESTRICT, READ, CONVERT = 0x3A87EEEB, 0x3A87E7AC, 0x3A87EE1B  # thiscall
    UPLOAD = 0x3A871099
    OUTLOOK, EVERY = b"RuleOrganizer\0", 0x3A4F7F98  # the providers: Outlook's own, and all of them

    def __init__(self, box: Mailbox):
        self.box, self.emu, self.table = box, box.emu, serverrules.RulesTable(box.emu)
        emu = self.emu
        emu.watch(emu.ptr(emu.ptr(box.folder) + serverrules.FOLDER_OPEN_PROPERTY * 4), self._open)
        emu.watch(self.EXCHANGE_MAILBOX, self._mailbox)

    def _mailbox(self, emu) -> None:
        stack = emu.reg("esp")
        p_store = emu.u32(stack + 8)
        if p_store:
            emu.put_u32(p_store, self.box.store)
        serverrules._return_zero(emu, stack, 8)
        emu.uc.reg_write(UC_X86_REG_EAX, 1)

    def _opened(self, provider: int):
        """The object, and the HRESULT of opening the table. A null provider stands for Outlook's own."""
        server = self.emu.alloc_bytes(bytes(self.SIZE))
        self.box._call(self.NEW, server, self.box.session)
        realmapi.vcall(self.emu, self.box.store, UNKNOWN_ADDREF)  # for the reference that _mailbox gives it
        return server, self.box._call(self.OPEN, server, provider, 0)

    def upload(self, rules: Rules) -> int:
        """Write a list of rules to the server, as the Rules Wizard's OK does: the first error, or 0."""
        server, result = self._opened(0)
        if not result:
            result = self.emu.call(self.UPLOAD, rules.address, server, 0, budget=BUDGET) & 0xFFFFFFFF
        self.box._call(self.FREE, server)
        return result

    def read(self, rules: Rules) -> int:
        """Add Outlook's rules on the server to a list, as Server in the conflict dialog does: how many, or below 0."""
        server, result = self._opened(self.EVERY)
        if not result:
            self.box._call(self.RESTRICT, server, self.emu.alloc_bytes(self.OUTLOOK))
            out = self.emu.alloc_bytes(bytes(8))
            result = self.box._call(self.READ, server, rules.address, out, out + 4, 1, 0)
        self.box._call(self.FREE, server)
        return result

    def convert(self, rules: Rules) -> int:
        """Add the Inbox Assistant's rules to a list, as opening the Rules Wizard does: how many, or below 0."""
        server, result = self._opened(self.EVERY)
        if not result:
            result = self.box._call(self.CONVERT, server, 0, rules.address, 1)
        self.box._call(self.FREE, server)
        return result
