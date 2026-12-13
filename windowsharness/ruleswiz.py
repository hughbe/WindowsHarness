"""Outlook 97's Rules Wizard (RULESWIZ.DLL, 97.04.30), run headless.

RULESWIZ.DLL is the Exchange client extension that is Outlook 97's Rules
Wizard. Its rules are a stream of MFC `CArchive` records: the `.rwz`
format of the OutlookRulesReader repository, where the addresses used here
are described (spec/Decompilation.md §3).

    wizard = RulesWizard()          # runs the DLL's start-up once
    verdict = wizard.load(data)     # Outlook 97's own loader on a rules stream
    verdict.result, verdict.messages, verdict.opened

How a load works. The extension's start-up (`DllMain`) builds MFC's
application object, the object that holds the rules. Its loader
(`0x10001D13`, a method of that object) takes the MAPI session. It asks the
session for its profile section and gets the profile's name from it
(`PR_PROFILE_NAME`), then reads `<Windows directory>\\<profile>.rwz` and, only
if there is no such file, the profile's own copy (property `0x60030102`).
The stream must be a G1 stream at version 960706–970102: Outlook 97 refuses
any other version with a message. `load(data, where="profile")` puts the
stream in the profile instead of the file.

The session and profile section are fake MAPI objects (`windowsharness.mapi`). The session has the message
stores in `wizard.stores` (`mapi.StoreSpec`), none by default; a folder rule's folder resolves only if its
store and folder are there.
"""

from __future__ import annotations

import struct
from dataclasses import dataclass, field
from typing import List, Optional, Sequence

from . import binary, mapi
from .emu import Emulator, EmuError

DLL_PATH = b"C:\\OUTLOOK\\RULESWIZ.DLL"
WINDOWS_DIR = "C:\\WINDOWS"
PROFILE_NAME = "Harness"

PR_RULES_STREAM = 0x60030102  # the profile property Outlook 97 keeps its rules in
RULES_SECTION = bytes.fromhex("f86ed2903a4a11cfb57e524153480001")  # the profile section it keeps them in (0x10084E38)

# Addresses in RULESWIZ.DLL 97.04.30
GET_APP = 0x100011E4  # AfxGetApp(): the application object
LOAD = 0x10001D13  # app->Load(IMAPISession*): read the rules from the file or the profile
APP_ASSISTANT = 0xEC  # the application object's link to the Office Assistant
# The Rules Wizard dialog (template 0x8FC), and its Import and Export commands
DIALOG_SIZE = 0x3B8
DIALOG_CONSTRUCTOR = 0x1003776D  # (parent CWnd*, IExchExtCallback*)
DIALOG_TEMPLATE = 0x8FC
RULES_WINDOW = DIALOG_TEMPLATE
CREATE_DIALOG = 0x1000491B  # MFC CWnd::CreateDlgIndirect(template, parent, instance)
RUN_RULES = 0x10011FF6  # RunRules(IMAPISession*, mode, IMsgStore*, IMessage*): the new-mail notification's run
IMPORT = 0x1003A339  # dialog->Import(parent CWnd*): Import Rules
EXPORT = 0x10039B9A  # dialog->Export(parent CWnd*): Export Rules
DIALOG_LIST_BOX = 0x124  # the list box's window handle
WINDOW_DESCRIPTION = 1001  # the Rules Wizard window's rule description, an owner-drawn list box
SAVE = 0x1003E031  # app->Save(IExchExtCallback*, use_timestamp, COleDateTime*): write the rules to the file
UPDATE_SERVER = 0x1003A9AF  # dialog->UpdateServer(dialog): write the dialog's rules to the Exchange server
# The extension's interfaces (exchext.h): IExchExt is {00020D11-...}, IExchExtCommands {00020D12-...}.
IID_IEXCHEXTCOMMANDS = bytes.fromhex("120d020000000000c000000000000046")
EECONTEXT_VIEWER = 2
COMMAND_ID = 0x14  # IExchExtCommands object: the command ID InstallCommands was given for "Rules Wizard..."
RULES_WIZARD_COMMAND = 0x5000
DEFERRED_ACTION_HANDLER = 0x10087428  # the deferred action handler, made once per process
DIALOG_CHANGED = 0x348  # the Rules Wizard window's "the rules changed" flag; OK saves and updates only when it's set
APP_SERVER_OUT_OF_DATE = 0xDC
DO_MODAL = 0x1005E383  # MFC CDialog::DoModal(): run a modal dialog
MODAL_TEMPLATE = 0x3C  # a CDialog's template ID, as its constructor stores it
IDOK, IDCANCEL = 1, 2
# The prompt Outlook 97 shows when the Rules Wizard opens and the server has Inbox Assistant rules (template 0x913):
# Yes or No (+0xB0: 0 = Yes, 1 = No, preset from the profile's ConvertInboxAssistantRules) and "Do not prompt me
# again" (+0xAC), then OK.
ASSISTANT_PROMPT = 0x913
PROMPT_NO, PROMPT_DO_NOT_PROMPT = 0xB0, 0xAC
DIALOG_RULES = 0x168  # the dialog's own copy of the rules: an MFC list of CRule objects, held by value
RULE_ENABLED, RULE_RUN_ERROR, RULE_SERVER_RULE = 0x58, 0x5C, 0x60  # in a CRule
# The Rules Wizard window's New... button, and the new-rule wizard it opens (a property sheet, see propsheet):
# page 0x8FD (type of rule: the template combo box 1101, the events 1103 "When I receive a message in my Inbox"
# and 1105 "When I send a message"), then 0x8FF conditions, 0x900 actions and 0x901 exceptions (each a check
# list, 1000), then 0x902 (the name 1601 and "Turn on this rule" 1602). Every page shows the rule description
# (1001), whose underlined values open their dialogs when clicked.
NEW_RULE_BUTTON, MODIFY_BUTTON = 1004, 1006
TEMPLATES, RECEIVED, SENT = 1101, 1103, 1105
CHOICES, DESCRIPTION, NAME, TURN_ON = 1000, 1001, 1601, 1602
CHOICE_DEFINITION = 0xC  # a check list entry: the element's definition
DEFINITION_ID = 0x4  # a definition: the element's ID
LINE_LINK = 0x2C  # a description line: the rectangle of its underlined value, set when the line is drawn


# RULESWIZ.DLL's imports from MAPI32.DLL (by ordinal) that run Windows Messaging's own code: the property helpers
# PropCopyMore (76), FPropContainsProp (78), LPropCompareProp (80), FtSubFt (123), FtMulDw (124), PpropFindProp (138),
# ScCountProps (170), ScCopyProps (171), ScRelocProps (172) and ScDupPropset (174), which use no MAPI state and
# allocate only through the allocator they are given. Its other imports (MAPIAllocateBuffer, HrGetOneProp,
# FreePadrlist, ...) share buffers with the session's stand-in objects, so they stay stand-ins.
REAL_MAPI32 = (76, 78, 80, 123, 124, 138, 170, 171, 172, 174)

NEW_PROFILE_HEADER = (0, 0, 0, 0, 0, 2, 1, 1)  # the eight header fields as a new Outlook 97 profile has them


def profile_stream(g0: bytes, version: int = 970102, header: Sequence[int] = NEW_PROFILE_HEADER,
                   template_directory: bytes = b"", timestamp_status: int = 2, timestamp: float = 0.0,
                   unknown: int = 0) -> bytes:
    """A G1 stream, the layout Outlook 97 keeps its own rules in, around the rules of a G0 export (the rule
    count and the rules): the version stamp, eight header fields, the rules, then the footer (template
    directory, timestamp, Unknown). The timestamp is null by default. The Outlook 97 samples are all
    exports, so this is how they reach the profile loader."""
    return (struct.pack(f"<I{len(header)}I", version, *header) + g0
            + struct.pack("<I", len(template_directory)) + template_directory
            + struct.pack("<IdI", timestamp_status, timestamp, unknown))


@dataclass
class Verdict:
    result: Optional[int]  # the loader's return value, or None if the run failed
    messages: List[str] = field(default_factory=list)  # every message box, in order
    opened: List[str] = field(default_factory=list)  # every file the loader opened (CreateFileA), in order
    deleted: List[str] = field(default_factory=list)  # every file it deleted
    error: Optional[EmuError] = None

    @property
    def refused(self) -> bool:
        return bool(self.messages) or self.error is not None


@dataclass
class Run:
    result: Optional[int]
    actions: list = field(default_factory=list)  # mapi.actions: copies, moves, deletions, ... in order
    messages: List[str] = field(default_factory=list)
    error: Optional[EmuError] = None
    message: object = None  # the mapi.Message the rules ran on, with any changes they made

    @property
    def copied_to(self) -> List[str]:
        return [a[1] for a in self.actions if a[0] == "copy"]


@dataclass
class ServerUpdate:
    changes: list = field(default_factory=list)  # mapi.server_rule_changes: every ModifyTable call
    messages: List[str] = field(default_factory=list)
    rules: List[dict] = field(default_factory=list)  # the dialog's rules afterwards (dialog_rules)
    error: Optional[EmuError] = None

    @property
    def added(self) -> List[dict]:
        """The rows added to the server rules table, in order, as {tag: value}."""
        return [props for _, rows in self.changes for kind, props in rows if kind == "add"]


class RulesWizard:
    def __init__(self, emu: Optional[Emulator] = None):
        self.emu = emu or Emulator(binary.path("RULESWIZ.DLL"))
        emu = self.emu
        emu.module_path = DLL_PATH
        emu.module_names = ("RULESWIZ",)
        mapi.install(emu)
        # MAPI's own property helpers, from Windows Messaging's MAPI32.DLL: what they do with an odd property type or
        # a bad offset in a rules stream is MAPI's, not a stand-in's. The session, its objects and MAPI's allocator stay
        # the stand-ins of mapi.py, which nothing of the real DLL's state is shared with.
        emu.link_only["MAPI32.DLL"] = set(REAL_MAPI32)
        from . import realmapi

        realmapi.load(emu)
        emu.windows_fpu()
        emu.hardware_exceptions = True  # a bad pointer goes to the DLL's own exception handlers, as on Windows
        emu.dll_main()
        self._paths: List[tuple] = []
        emu.call_observers.append(self._observe)
        self.app = emu.call(GET_APP)
        if not self.app:
            raise EmuError("boot", "RULESWIZ.DLL has no application object after DllMain", GET_APP)
        # The application's link to the Office Assistant. Outlook gives it the Assistant's interface, which the
        # harness doesn't fake, so the link is removed: every use of it checks for none, and messages then go to
        # plain message boxes.
        emu.put_u32(self.app + APP_ASSISTANT, 0)
        # Modal dialogs don't run: each is answered from `modal_answers` in turn (see _do_modal).
        self.modal_answers: List[tuple] = []
        self.modal_refused: List[int] = []  # template IDs of run dialogs that refused their button
        self.modal_dialogs: List[int] = []
        from unicorn import UC_HOOK_CODE

        emu.uc.hook_add(UC_HOOK_CODE, self._do_modal, begin=DO_MODAL, end=DO_MODAL)
        self.boot = emu.snapshot()
        # The message stores in the profile, given to every session: none, so no folder resolves.
        self.stores: List[mapi.StoreSpec] = []

    def rules_path(self, profile: str = PROFILE_NAME) -> str:
        return f"{WINDOWS_DIR}\\{profile}.RWZ".upper()

    def load(self, data: bytes, where: str = "file", profile: str = PROFILE_NAME, saved_before: bool = True) -> Verdict:
        """Run Outlook 97's loader on a rules stream, from `where`: "file" or "profile". With `saved_before`, the
        profile is one Outlook has saved rules in before (it has the rules' profile section)."""
        emu = self.emu
        emu.restore(self.boot)
        mapi.objects(emu).clear()
        session = mapi.Session(emu, profile, self.stores)
        # Outlook 97 reads its rules only from a profile that has its rules section, which it makes when it first
        # saves rules; a profile it has never saved rules in has none, and its rules file is ignored.
        if saved_before:
            session.section(RULES_SECTION)
        if where == "file":
            emu.files[self.rules_path(profile)] = bytearray(data)
        elif where == "profile":
            session.section(RULES_SECTION).props[PR_RULES_STREAM] = bytes(data)
        else:
            raise ValueError(f"where must be 'file' or 'profile', not {where!r}")
        self.session = session
        self._paths = []
        verdict = Verdict(None)
        try:
            verdict.result = emu.call(LOAD, session.address, this=self.app)
        except EmuError as exc:
            verdict.error = exc
        verdict.messages = list(emu.messages)
        verdict.opened = [path for name, path in self._paths if name == "CreateFileA"]
        verdict.deleted = [path for name, path in self._paths if name == "DeleteFileA"]
        return verdict

    def save(self, profile: str = PROFILE_NAME) -> Optional[bytes]:
        """Save the rules the last load left, as Outlook 97 does, and return the file it writes (None if it
        writes none). The stored timestamp is written again, as for every save but the Rules Wizard
        window's own. Outlook 97 saves only to the file: the profile's copy is never written."""
        emu = self.emu
        path = self.rules_path(profile)
        emu.files.pop(path, None)
        callback = mapi.ExchExtCallback(emu, self.session)
        timestamp = emu.alloc(16)
        emu.call(SAVE, callback.address, 0, timestamp, this=self.app)
        data = emu.files.get(path)
        return bytes(data) if data is not None else None

    def run_rules(self, props: dict, recipients=None, attachments=None, mode: int = 0, store: int = 0) -> "Run":
        """Run the loaded rules on a message, as Outlook 97 does when one arrives (mode 0) or is sent (mode 2).
        The message is in `self.stores[store]`, which must exist. Returns what the rules did."""
        emu = self.emu
        spec = self.stores[store]
        message_store = mapi.MessageStore(emu, spec)
        props = dict(props)
        props.setdefault(mapi.PR_ENTRYID, b"MESSAGE-0001")
        props.setdefault(0x0E090102, spec.standard.get("Inbox", b""))  # PR_PARENT_ENTRYID: in the Inbox
        props.setdefault(0x0FFB0102, spec.entry_id)  # PR_STORE_ENTRYID
        props.setdefault(0x0FF70003, 1)  # PR_ACCESS_LEVEL: opened for writing, without which no change is saved
        message = mapi.Message(emu, props, recipients, attachments)
        message.folder_entry_id = props[0x0E090102]
        mapi.messages(emu).clear()
        mapi.messages(emu)[props[mapi.PR_ENTRYID]] = message
        mapi.actions(emu).clear()
        emu.messages.clear()
        run = Run(None, message=message)
        try:
            run.result = emu.call(RUN_RULES, self.session.address, mode, message_store.address, message.address)
        except EmuError as exc:
            run.error = exc
        run.actions = list(mapi.actions(emu))
        run.messages = list(emu.messages)
        return run

    def open_dialog(self) -> int:
        """Open the Rules Wizard dialog over the rules the last load left, as the "Rules Wizard..." command does,
        but modeless: its window is created and initialised, and no message loop runs. Returns the dialog."""
        emu = self.emu
        callback = mapi.ExchExtCallback(emu, self.session)
        dialog = emu.alloc(DIALOG_SIZE)
        emu.call(DIALOG_CONSTRUCTOR, 0, callback.address, this=dialog)
        from .winapi import find_resource

        template = find_resource(emu, 5, DIALOG_TEMPLATE)  # RT_DIALOG
        if not emu.call(CREATE_DIALOG, template[0], 0, emu.base, this=dialog):
            raise EmuError("dialog", "the Rules Wizard dialog was not created", CREATE_DIALOG)
        self.dialog = dialog
        return dialog

    def dialog_rules(self) -> List[dict]:
        """The open dialog's copy of the rules, in order: each rule's Enabled, RunError and ServerRule."""
        emu, out = self.emu, []
        node = emu.u32(self.dialog + DIALOG_RULES)
        while node:
            rule = node + 8  # the list's node: next, previous, then the CRule itself
            out.append({"enabled": emu.u32(rule + RULE_ENABLED), "run_error": emu.u32(rule + RULE_RUN_ERROR),
                        "server_rule": emu.u32(rule + RULE_SERVER_RULE)})
            node = emu.u32(node)
        return out

    def window_description(self, index: int, width: int = 360) -> List[str]:
        """Select a rule in the open Rules Wizard window and draw its description (list box 1001) as Windows
        would (WM_DRAWITEM to the window). Returns each piece of text drawn, in order."""
        from . import user32
        from .winapi import HANDLERS

        emu = self.emu
        window, rules = emu.u32(self.dialog + 0x1C), emu.u32(self.dialog + DIALOG_LIST_BOX)
        user32.send(emu, rules, 0x0186, index)  # LB_SETCURSEL
        user32.send(emu, window, 0x0111, (1 << 16) | 1000, rules)  # LBN_SELCHANGE
        box = user32.GetDlgItem(emu, window, WINDOW_DESCRIPTION)
        hdc = HANDLERS["GetDC"][0](emu, box)
        start = len(emu.gdi_log)
        for i in range(user32.send(emu, box, 0x018B)):  # LB_GETCOUNT
            data = user32.send(emu, box, 0x0199, i)  # LB_GETITEMDATA
            draw = emu.alloc(48)
            emu.write(draw, struct.pack("<7I4iI", 2, WINDOW_DESCRIPTION, i, 1, 0, box, hdc,
                                        0, i * 16, width, (i + 1) * 16, data))  # ODT_LISTBOX, ODA_DRAWENTIRE
            user32.send(emu, window, 0x002B, WINDOW_DESCRIPTION, draw)  # WM_DRAWITEM
        return [call[2][1].decode("cp1252") for call in emu.gdi_log[start:]
                if call[0] == "Text" and call[2][1].strip()]

    def update_server(self) -> "ServerUpdate":
        """Write the open dialog's rules to the Exchange server, as saving the Rules Wizard does when "Update
        server" is Automatic, and as Update Now does. The server is the Inbox rules table of the first store in
        `self.stores` with `exchange=True`. Returns what was written."""
        emu = self.emu
        mapi.server_rule_changes(emu).clear()
        emu.messages.clear()
        update = ServerUpdate()
        try:
            emu.call(UPDATE_SERVER, self.dialog, this=self.dialog)  # returns nothing
        except EmuError as exc:
            update.error = exc
        update.changes = list(mapi.server_rule_changes(emu))
        update.messages = list(emu.messages)
        update.rules = self.dialog_rules()
        return update

    def _do_modal(self, uc, address, size, _user) -> None:
        """Answer a modal dialog: the next of `modal_answers`, (result, {offset: value}), whose values are written
        into the dialog object first; IDCANCEL when there are none left. Normally the dialog doesn't run. With
        {"run": True} it does: it is created and started up, then the values in {"after_init": {offset: value}} are
        written into it, then {"script": callable} is called with its window, then the button `result` is clicked.
        If the dialog doesn't end (a value failed its check), its ID is added to `modal_refused` and it is
        cancelled. The dialog's
        template ID is added to `modal_dialogs`."""
        from unicorn.x86_const import UC_X86_REG_EAX, UC_X86_REG_ECX, UC_X86_REG_EIP, UC_X86_REG_ESP

        emu = self.emu
        this = uc.reg_read(UC_X86_REG_ECX)
        template_id = emu.u32(this + MODAL_TEMPLATE)
        self.modal_dialogs.append(template_id)
        esp = uc.reg_read(UC_X86_REG_ESP)
        result, writes = self.modal_answers.pop(0) if self.modal_answers else (IDCANCEL, {})
        for offset, value in writes.items():
            if offset not in ("run", "after_init", "script"):
                emu.put_u32(this + offset, value)
        if writes.get("run"):
            # Run it: create the dialog from its template as DoModal does, so it starts up (WM_INITDIALOG), then
            # click the button `result` (WM_COMMAND), and return that button.
            from . import user32
            from .winapi import find_resource

            template = find_resource(emu, 5, template_id)  # RT_DIALOG
            if not emu.call(CREATE_DIALOG, template[0], 0, emu.base, this=this):
                raise EmuError("dialog", f"dialog 0x{template_id:X} was not created", DO_MODAL)
            for offset, value in (writes.get("after_init") or {}).items():
                emu.put_u32(this + offset, value)
            hwnd = emu.u32(this + 0x1C)  # m_hWnd
            if writes.get("script"):
                writes["script"](hwnd)  # works the dialog's controls, given its window
            user32.send(emu, hwnd, 0x0111, result, 0)  # WM_COMMAND
            if hwnd not in emu.state.get("ended_dialogs", ()):
                # The dialog refused the button (for example a value failed its check) and stays open, as it
                # would for a user, who would then have to cancel it.
                self.modal_refused.append(template_id)
                user32.send(emu, hwnd, 0x0111, IDCANCEL, 0)
                result = IDCANCEL
        uc.reg_write(UC_X86_REG_ESP, esp)
        uc.reg_write(UC_X86_REG_EAX, result)
        uc.reg_write(UC_X86_REG_ESP, esp + 4)
        uc.reg_write(UC_X86_REG_EIP, emu.u32(esp))

    def open_main_window(self):
        """What Outlook does when its main window opens: make the extension (ExchEntryPoint) and install it for the
        window (IExchExt::Install, EECONTEXT_VIEWER). With an Exchange mailbox, the Rules Wizard then starts its
        deferred action handler, which runs the deferred action messages already waiting. Returns the extension and
        the callback it was given."""
        emu = self.emu
        entry = next(emu.base + e.address for e in emu.pe.DIRECTORY_ENTRY_EXPORT.symbols if e.name == b"ExchEntryPoint")
        extension = emu.call(entry)
        callback = mapi.ExchExtCallback(emu, self.session)
        emu.call(emu.u32(emu.u32(extension) + 12), extension, callback.address, EECONTEXT_VIEWER, 0)
        return extension, callback

    def rules_wizard_command(self, answers=((IDOK, {"run": True}),)) -> "ServerUpdate":
        """Choose "Rules Wizard..." as Outlook does: the extension is created (ExchEntryPoint), installed for the main
        window (IExchExt::Install, EECONTEXT_VIEWER), and its command run (IExchExtCommands::DoCommand), which runs
        the Rules Wizard window modally. `answers` answer the modal dialogs (see _do_modal); by default the window
        starts up and OK is clicked. Returns what was written to the server; the rules file is in emu.files."""
        emu = self.emu
        mapi.server_rule_changes(emu).clear()
        emu.messages.clear()
        extension, callback = self.open_main_window()
        iid, out = emu.alloc_bytes(IID_IEXCHEXTCOMMANDS), emu.alloc(4)
        emu.call(emu.u32(emu.u32(extension)), extension, iid, out)  # QueryInterface
        commands = emu.u32(out)
        emu.put_u32(commands + COMMAND_ID, RULES_WIZARD_COMMAND)  # as InstallCommands would
        self.modal_answers, self.modal_dialogs = list(answers), []
        update = ServerUpdate()
        try:
            emu.call(emu.u32(emu.u32(commands) + 4 * 5), commands, callback.address, RULES_WIZARD_COMMAND)  # DoCommand
        except EmuError as exc:
            update.error = exc
        update.changes = list(mapi.server_rule_changes(emu))
        update.messages = list(emu.messages)
        return update

    def new_rule(self, script) -> Verdict:
        """Press New... in the open Rules Wizard window. The new-rule wizard opens and `script` works it, given a
        NewRule; a wizard the script leaves open is cancelled. Returns the messages Outlook showed."""
        from . import user32

        emu = self.emu
        emu.messages.clear()
        self.modal_answers, self.modal_dialogs, self.modal_refused = [], [], []
        emu.state["property_sheet_script"] = lambda sheet: script(NewRule(self, sheet))
        verdict = Verdict(None)
        try:
            verdict.result = user32.send(emu, emu.u32(self.dialog + 0x1C), 0x0111, NEW_RULE_BUTTON, 0)
        except EmuError as exc:
            verdict.error = exc
        verdict.messages = list(emu.messages)
        return verdict

    def modify_rule(self, index: int, script) -> Verdict:
        """Select a rule in the open Rules Wizard window and press Modify...: the wizard opens on the rule, and
        `script` works it, given a NewRule, as for new_rule."""
        from . import user32

        emu = self.emu
        window, rules = emu.u32(self.dialog + 0x1C), emu.u32(self.dialog + DIALOG_LIST_BOX)
        user32.send(emu, rules, 0x0186, index)  # LB_SETCURSEL
        user32.send(emu, window, 0x0111, (1 << 16) | 1000, rules)  # LBN_SELCHANGE
        emu.messages.clear()
        self.modal_answers, self.modal_dialogs, self.modal_refused = [], [], []
        emu.state["property_sheet_script"] = lambda sheet: script(NewRule(self, sheet))
        verdict = Verdict(None)
        try:
            verdict.result = user32.send(emu, window, 0x0111, MODIFY_BUTTON, 0)
        except EmuError as exc:
            verdict.error = exc
        verdict.messages = list(emu.messages)
        return verdict

    def window_button(self, index: int, button: int) -> List[str]:
        """Select a rule in the open Rules Wizard window and click one of its buttons (Copy 1005, Delete 1008,
        Move Up 1009, Move Down 1010...). Returns the messages Outlook showed."""
        from . import user32

        emu = self.emu
        window, rules = emu.u32(self.dialog + 0x1C), emu.u32(self.dialog + DIALOG_LIST_BOX)
        user32.send(emu, rules, 0x0186, index)  # LB_SETCURSEL
        user32.send(emu, window, 0x0111, (1 << 16) | 1000, rules)  # LBN_SELCHANGE
        emu.messages.clear()
        user32.send(emu, window, 0x0111, button, 0)
        return list(emu.messages)

    def close_dialog(self, button: int = IDOK) -> Optional[bytes]:
        """Click OK (or Cancel) in the open Rules Wizard window, and return the rules file it saved, if any."""
        from . import user32

        emu = self.emu
        path = self.rules_path()
        emu.files.pop(path, None)
        user32.send(emu, emu.u32(self.dialog + 0x1C), 0x0111, button, 0)
        data = emu.files.get(path)
        return bytes(data) if data is not None else None

    def dialog_rule_count(self) -> int:
        from . import user32

        return user32.send(self.emu, self.emu.u32(self.dialog + DIALOG_LIST_BOX), 0x018B)  # LB_GETCOUNT

    def import_rules(self, data: bytes, path: str = "C:\\IMPORT.RWZ") -> Verdict:
        """Import Rules in the open dialog: the file dialog is answered with `path`, which holds `data`."""
        emu = self.emu
        emu.files[path.upper()] = bytearray(data)
        emu.state["file_dialog_paths"] = [path]
        return self._command(IMPORT)

    def export_rules(self, path: str = "C:\\EXPORT.RWZ") -> Optional[bytes]:
        """Export Rules from the open dialog to `path`, and return what it wrote (None if it wrote nothing)."""
        emu = self.emu
        emu.files.pop(path.upper(), None)
        emu.state["file_dialog_paths"] = [path]
        self.last_export = self._command(EXPORT)
        data = emu.files.get(path.upper())
        return bytes(data) if data is not None else None

    def _command(self, address: int) -> Verdict:
        emu = self.emu
        emu.messages.clear()
        verdict = Verdict(None)
        try:
            verdict.result = emu.call(address, self.dialog, this=self.dialog)
        except EmuError as exc:
            verdict.error = exc
        verdict.messages = list(emu.messages)
        return verdict

    def _observe(self, name, args, caller, esp) -> None:
        # Paths are read as the call is made: the program reuses the buffers afterwards.
        if name in ("CreateFileA", "DeleteFileA"):
            self._paths.append((name, self.emu.cstr(args[0]).decode("cp1252")))


class NewRule:
    """The new-rule wizard while it is open, worked as a user would (RulesWizard.new_rule gives it).

    The wizard's own buttons are pressed with next(), back(), finish() and cancel(). The rule description is
    drawn as Windows would draw it (WM_MEASUREITEM, WM_DRAWITEM), so that its underlined values can be clicked."""

    def __init__(self, wizard: "RulesWizard", sheet):
        self.wizard, self.emu, self.sheet = wizard, wizard.emu, sheet

    # ----- controls ---------------------------------------------------------------------------------------
    @property
    def page(self) -> int:
        return self.sheet.page_window()

    def _item(self, ident: int) -> int:
        from . import user32

        return user32.GetDlgItem(self.emu, self.page, ident)

    def _send(self, ident: int, msg: int, wparam: int = 0, lparam: int = 0) -> int:
        from . import user32

        return user32.send(self.emu, self._item(ident), msg, wparam, lparam)

    def _notify(self, ident: int, code: int) -> None:
        from . import user32

        user32.send(self.emu, self.page, 0x0111, (code << 16) | ident, self._item(ident))  # WM_COMMAND

    # ----- the first page ---------------------------------------------------------------------------------
    def templates(self) -> List[str]:
        return [_text(self.emu, self._item(TEMPLATES), i, 0x0148, 0x0149) for i in range(self._send(TEMPLATES, 0x0146))]

    def choose_template(self, index: int) -> None:
        self._send(TEMPLATES, 0x014E, index)  # CB_SETCURSEL
        self._notify(TEMPLATES, 1)  # CBN_SELCHANGE

    def event(self) -> str:
        return "sent" if self._send(SENT, 0x00F0) else "received"  # BM_GETCHECK

    def choose_event(self, event: str) -> None:
        """"received" or "sent"."""
        chosen = SENT if event == "sent" else RECEIVED
        for ident in (RECEIVED, SENT):
            self._send(ident, 0x00F1, int(ident == chosen))  # BM_SETCHECK
        self._notify(chosen, 0)  # BN_CLICKED

    # ----- conditions, actions and exceptions -------------------------------------------------------------
    def offered(self) -> List[int]:
        """The element IDs the current page's check list offers, in order."""
        return [self.emu.u32(self.emu.u32(data + CHOICE_DEFINITION) + DEFINITION_ID) for data in self._data(CHOICES)]

    def tick(self, element: int) -> None:
        """Tick an element in the current page's check list: select it, then press Space."""
        index = self.offered().index(element)
        self._send(CHOICES, 0x0186, index)  # LB_SETCURSEL
        self._notify(CHOICES, 1)  # LBN_SELCHANGE
        for msg in (0x0100, 0x0102, 0x0101):  # WM_KEYDOWN, WM_CHAR, WM_KEYUP
            self._send(CHOICES, msg, 0x20)

    # ----- the rule description ---------------------------------------------------------------------------
    def _data(self, ident: int) -> List[int]:
        return [self._send(ident, 0x0199, i) for i in range(self._send(ident, 0x018B))]  # LB_GETITEMDATA

    def draw(self, width: int = 360) -> None:
        """Draw the rule description, as Windows does when it is shown."""
        from . import user32
        from .winapi import HANDLERS

        emu, ident = self.emu, DESCRIPTION
        measure = emu.alloc(24)
        emu.write(measure, struct.pack("<6I", 2, ident, 0, 0, 0, 0))  # ODT_LISTBOX
        user32.send(emu, self.page, 0x002C, ident, measure)  # WM_MEASUREITEM
        height = emu.u32(measure + 16) or self._send(ident, 0x01A1)
        top = self._send(ident, 0x018E)  # LB_GETTOPINDEX: the list scrolls once its lines don't all fit
        hdc = HANDLERS["GetDC"][0](emu, self._item(ident))
        for i, data in enumerate(self._data(ident)):
            draw = emu.alloc(48)
            y = (i - top) * height
            emu.write(draw, struct.pack("<7I4iI", 2, ident, i, 1, 0, self._item(ident), hdc,
                                        0, y, width, y + height, data))  # ODA_DRAWENTIRE
            user32.send(emu, self.page, 0x002B, ident, draw)  # WM_DRAWITEM

    def _link(self, line: int) -> tuple:
        return struct.unpack("<4i", self.emu.read(self._data(DESCRIPTION)[line] + LINE_LINK, 16))

    def links(self) -> List[int]:
        """The description lines that have an underlined value to click."""
        self.draw()
        return [i for i in range(len(self._data(DESCRIPTION))) if self._link(i)[2] > self._link(i)[0]]

    def edit(self, line: int, script=None, button: int = IDOK) -> List[int]:
        """Click a description line's underlined value. A Rules Wizard dialog that opens runs: `script` (given the
        dialog's window) fills it in, then `button` is clicked. Returns the template IDs of the dialogs opened."""
        from . import user32

        # A line scrolled off the top is scrolled back into view first, as a user would, so that the click lands
        # on it.
        if line < self._send(DESCRIPTION, 0x018E):  # LB_GETTOPINDEX
            self._send(DESCRIPTION, 0x0197, line)  # LB_SETTOPINDEX
        self.draw()
        left, top, right, bottom = self._link(line)
        point = (((top + bottom) // 2) << 16) | ((left + right) // 2)
        before = len(self.wizard.modal_dialogs)
        self.wizard.modal_answers = [(button, {"run": True, "script": script})]
        for msg, keys in ((0x0200, 0), (0x0201, 1), (0x0202, 0)):  # WM_MOUSEMOVE, WM_LBUTTONDOWN, WM_LBUTTONUP
            user32.send(self.emu, self._item(DESCRIPTION), msg, keys, point)
        self.wizard.modal_answers = []
        return self.wizard.modal_dialogs[before:]

    # ----- the last page ----------------------------------------------------------------------------------
    @property
    def name(self) -> str:
        from . import user32

        return user32.windows(self.emu)[self._item(NAME)].text.decode("cp1252")

    def turned_on(self) -> bool:
        return bool(self._send(TURN_ON, 0x00F0))

    # ----- the wizard's buttons ---------------------------------------------------------------------------
    def next(self) -> None:
        self.sheet.press("next")

    def back(self) -> None:
        self.sheet.press("back")

    def finish(self) -> bool:
        """Press Finish; True if the wizard closed (it refuses while a value isn't set)."""
        self.sheet.press("finish")
        return self.sheet.result == 1

    def cancel(self) -> None:
        self.sheet.press("cancel")


def make_rule(rule, conditions=(), actions=(), exceptions=(), template=1, event=None, values=(), stay=False):
    """Work the wizard as a user would: choose a template (and event), then on each page tick the elements and fill
    in their values, (line, script) pairs, before pressing Next, since Outlook 97 refuses Next while a value on that
    page or an earlier one isn't set. A value is filled in on the first page where its line is an underlined value;
    line -1 is the last underlined value on the first page whose elements add one. With `stay`, the wizard is left
    on the last page with elements instead of going on to the name page. Returns False, leaving the wizard where it
    is, when Outlook refuses Next; True otherwise."""
    rule.choose_template(template)
    if event:
        rule.choose_event(event)
    pages = (conditions, actions, exceptions)
    last = max((i for i, elements in enumerate(pages) if elements), default=-1)
    pending = list(values)
    before = []
    for i, elements in enumerate(pages):
        if not next_page(rule):
            return False
        for element in elements:
            rule.tick(element)
        links = rule.links()
        added = len(links) > len(before)
        for value in list(pending):
            line, fill = value
            if line == -1 and added:
                line = links[-1]
            if line in links:
                rule.edit(line, fill)
                pending.remove(value)
                links = rule.links()
        before = links
        if stay and i >= last:
            return True
    if not next_page(rule):
        return False
    for line, fill in pending:
        rule.edit(rule.links()[-1] if line == -1 else line, fill)
    return True


def next_page(rule) -> bool:
    """Press Next; False if the page refused it."""
    page = rule.sheet.current
    rule.next()
    return rule.sheet.current != page


def _text(emu, hwnd: int, index: int, get: int, length: int) -> str:
    from . import user32

    size = user32.send(emu, hwnd, length, index)
    buf = emu.alloc(size + 1)
    user32.send(emu, hwnd, get, index, buf)
    return emu.read(buf, size).decode("cp1252")


def set_text(emu, dialog: int, ident: int, text: str) -> None:
    """Type `text` into a dialog's edit control (WM_SETTEXT, then EN_CHANGE to the dialog)."""
    from . import user32

    control = user32.GetDlgItem(emu, dialog, ident)
    user32.send(emu, control, 0x000C, 0, emu.alloc_bytes(text.encode("cp1252") + b"\0"))
    user32.send(emu, dialog, 0x0111, (0x0300 << 16) | ident, control)


def choose(emu, dialog: int, ident: int, index: int) -> None:
    """Choose a dialog's combo box entry as a user does: the box opened, the entry reached with the keys and picked
    with Enter (user32.pick_from_combo), so the dialog hears what Windows' combo box tells it."""
    from . import user32

    user32.pick_from_combo(emu, user32.GetDlgItem(emu, dialog, ident), index, now=True)
