"""Outlook 2002's own functions that run rules on a message, called on their own.

As outlook2002_rules.py does for loading and saving, nothing here starts Outlook or asks for a licence. The run needs
what outlook2002_rules.emulator makes (a session, a Personal Folders file and a loaded rules collection) and three
things more that Outlook's start would have made ready:

* the list of Outlook's settings, which it gives MSO.DLL to read them from the registry with (SETTINGS);
* the name of the open profile (PROFILE_NAME), which the account manager, OUTLCM.DLL, opens the profile's accounts by;
* a mail account, which the name conditions take the user's own address from: a made-up POP3 account (mailaccounts.py).

Outlook makes a job for each message, with what the message is to it: ARRIVED, SENT, or IN_FOLDER for Run Now. The job
opens the message, tests each rule's conditions and exceptions, and runs the actions of the rules that match.

Two of its windows need the whole of Outlook, so the run doesn't open them: "Rules in Error" and "New Items of
Interest". It returns from the functions that would add a line to them, and notes what the line was (Mailbox.windows).
Actions that make a new item, such as "forward it to people or distribution list" and "print it", need the item's
window, which needs Office's start-up code. That code asks for a licence, so a run that reaches it stops
(OFFICE_START).
"""
from __future__ import annotations

from typing import Dict, List

from unicorn.x86_const import UC_X86_REG_EAX, UC_X86_REG_EIP, UC_X86_REG_ESP

from . import mailaccounts, outlook2002_rules, realmapi
from .emu import EmuError
from .outlook2002_rules import BUDGET, SESSION, Rules
from .winapi import load_library_now

ARRIVED, SENT, IN_FOLDER = 0, 2, 4

SETTINGS, OUTLOOK_SETTINGS = 1608, (0x34656F00, 0x34659328, 0x303, 0x12D)  # what Outlook's start gives it at 0x345F489D
PROFILE_NAME, COPY_STRING = 0x34B853A4, 0x3460285E
# For the junk filter, which finds OUTLAS.DLL in Outlook's list of its installed files: MSO.DLL's _MsoInitGimme, the list,
# and where Outlook notes that it has given it. Then MSO.DLL's settings that three of the registry's keys are.
INSTALLED_FILES, OUTLOOK_FILES, FILES_GIVEN = 1813, (0x30007, 0x34B80970, 0x34B85504), 0x34B85528
SET_KEY, KEYS = 0x34B7D4D0, ((0xC4, 0x80000000, b"HKCR app"), (0xC6, 0x80000002, b"HKLM app"), (0xC5, 0x80000001, b"HKCU app"))


def emulator():
    """outlook2002_rules.emulator, ready to run rules too."""
    emu = outlook2002_rules.emulator()
    load_library_now(emu, "MSO.DLL", emu.libraries["MSO.DLL"])
    emu.call(emu.module_named("MSO.DLL").exports[SETTINGS], *OUTLOOK_SETTINGS, budget=BUDGET)
    name = emu.alloc_bytes(outlook2002_rules.PROFILE.encode() + b"\0")
    emu.put_u32(PROFILE_NAME, emu.call(COPY_STRING, name, budget=BUDGET))
    mailaccounts.add(emu, outlook2002_rules.PROFILE)
    # "reply using a specific template" asks COM for Outlook.Application, which would start Outlook as a server.
    emu.programs.discard("OUTLOOK.EXE")
    return emu


def start_junk_filter(emu) -> None:
    """Make ready what the junk filter needs besides: where OUTLAS.DLL is, and the registry keys its Disable value is read
    from. Outlook's start does both. Call it before a Mailbox is made."""
    emu.call(emu.module_named("MSO.DLL").exports[INSTALLED_FILES], *OUTLOOK_FILES, budget=BUDGET)
    emu.put_u32(FILES_GIVEN, 1)
    for setting, root, name in KEYS:
        emu.call(emu.u32(SET_KEY), setting, 0xB, root, 0, 0, emu.alloc_bytes(name + b"\0"), budget=BUDGET)


def _text(emu, address: int) -> str:
    """A null-terminated UTF-16 text."""
    out = bytearray()
    while address and (unit := emu.read(address + len(out), 2)) != b"\0\0":
        out += unit
    return out.decode("utf-16-le")


class Mailbox:
    """The profile's store, with a folder that messages are put in, and the rules run on them."""
    SESSION = SESSION
    JOB, RUN, FREE_JOB, JOB_SIZE = 0x34A9F983, 0x34A9FBFF, 0x34A9F9FB, 0x30  # thiscall
    JOB_REST, RUN_ARGUMENTS = (0,), (0, 1, 0)  # after the session, what the message is, its store, folder and rules
    RULES_IN_ERROR = 0x34AC2A66  # thiscall (the rule's name, the error's text)
    NEW_ITEMS, NEW_ITEMS_ARGUMENTS, NEW_ITEMS_TEXT = 0x34AC292E, 3, 2  # thiscall; which argument is the text

    # Where a run stops: the function that starts Office, or in Outlook 2002 the item window's first call of an MSO.DLL
    # function (ordinal 2505) that uses the object Office's start makes.
    OFFICE_START = 0x346DBEC6

    def __init__(self, emu, folder: str = "Mail"):
        self.emu = emu
        self.session = emu.ptr(self._at(self.SESSION))
        self.store = realmapi.default_store(emu, self.session)
        self.folder = realmapi.create_folder(emu, realmapi.ipm_subtree(emu, self.store), folder)
        self.windows: List[tuple] = []  # the lines the run would have added to its windows
        self._watch()

    def _watch(self) -> None:
        self.emu.watch(self._at(self.RULES_IN_ERROR), lambda emu: self._returned(
            2, lambda name, text: ("Rules in Error", _text(emu, emu.ptr(name)), _text(emu, emu.ptr(text)))))
        self.emu.watch(self._at(self.NEW_ITEMS), lambda emu: self._returned(
            self.NEW_ITEMS_ARGUMENTS, lambda *items: ("New Items", self._item_text(items[self.NEW_ITEMS_TEXT]))))
        self.emu.watch(self._at(self.OFFICE_START), _stop)

    def _at(self, address: int) -> int:
        """Where one of the program's own addresses is on this machine."""
        return address

    def _call(self, function: int, this: int, *args: int) -> int:
        return self.emu.call(function, *args, this=this, budget=BUDGET) & 0xFFFFFFFF

    def _item_text(self, argument: int) -> str:
        """The text in the argument for New Items' text, which points to a string object."""
        return _text(self.emu, self.emu.ptr(argument))

    def _returned(self, count: int, note) -> None:
        """Return 0 from the function that is starting, whose `count` arguments it would take off the stack."""
        emu, stack = self.emu, self.emu.uc.reg_read(UC_X86_REG_ESP)
        self.windows.append(note(*(emu.u32(stack + 4 + 4 * i) for i in range(count))))
        emu.uc.reg_write(UC_X86_REG_EAX, 0)
        emu.uc.reg_write(UC_X86_REG_ESP, stack + 4 + 4 * count)
        emu.uc.reg_write(UC_X86_REG_EIP, emu.u32(stack))

    def run(self, rules: Rules, message: int, kind: int = ARRIVED) -> int:
        """Run the rules on a message of the folder, as Outlook does when it is what `kind` says: the HRESULT."""
        job = self.emu.alloc(self.JOB_SIZE)
        self._call(self.JOB, job, self.session, kind, self.store, self.folder, message, rules.address, *self.JOB_REST)
        result = self._call(self.RUN, job, *self.RUN_ARGUMENTS)
        self._call(self.FREE_JOB, job)
        return result

    def messages(self) -> Dict[str, List[Dict[int, object]]]:
        """Every folder that has messages, with each message's properties, read again from the store."""
        emu, found = self.emu, {}
        for name, folder in realmapi.folders_by_name(emu, self.store).items():
            for row in realmapi.contents(emu, folder):
                found.setdefault(name, []).append(all_props(
                    emu, realmapi.open_entry(emu, self.store, row[realmapi.PR_ENTRYID])))
        return found


def _stop(emu) -> None:
    raise EmuError("office-start", "the action needs what Office's start-up code makes, which isn't run",
                   emu.reg("rip" if emu.pointer_size == 8 else "eip"))


def all_props(emu, obj: int) -> Dict[int, object]:
    """IMAPIProp::GetProps for every property the object has."""
    count, out = emu.alloc(4), emu.alloc(8)
    realmapi.check("GetProps", realmapi.vcall(emu, obj, realmapi.PROP_GET_PROPS, 0, 0, count, out) & 0x80000000)
    return realmapi.props(emu, emu.ptr(out), emu.u32(count))
