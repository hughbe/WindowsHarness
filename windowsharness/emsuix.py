"""Exchange's Inbox Assistant and Out of Office Assistant (EMSUIX32.DLL, 5.0.1457.3), run headless.

EMSUIX32.DLL is the Exchange client extension on the Outlook 97 CD. Its Edit Rule dialog is shared by both
assistants. When the user clicks OK, the dialog turns its check boxes into a MAPI ACTIONS block (0x6C77D44F)
and its conditions into a restriction (0x6C77E068); its Advanced dialog adds a restriction of its own
(0x6C7756FC). These run on dialog objects whose fields are set from Python, so no window is made. A field
offset in the dialog object is given for each check box and setting.

The rest is what the extension does with the rules and deferred actions on the server: which rules belong to
this profile (0x6C773965), which rules need this computer (0x6C77387D), saving rules (0x6C78799A, 0x6C7875AE)
and handling a message in the Deferred Action Folder (0x6C76D2DE). Those need the extension's per-thread
context (0x6C786F17), whose MAPI session (+0x2AC) and address book (+0x2B4) are the harness's.
"""

from __future__ import annotations

import struct
from typing import Dict, List, Optional

from . import binary, mapi
from .emu import Emulator, EmuError

DLL_PATH = b"C:\\WINDOWS\\SYSTEM\\EMSUIX32.DLL"

# Addresses in EMSUIX32.DLL 5.0.1457.3
BUILD_ACTIONS = 0x6C77D44F  # thiscall HRESULT (ACTIONS **out, CString *description)
RESET_DIALOG = 0x6C77CD2F  # thiscall void (BOOL): clears the check boxes, then sets DELETE_AS_MOVE from WINDOW

# The Edit Rule dialog object
DIALOG_SIZE = 0x400
WINDOW = 0x134  # 0 = Inbox Assistant, 1 = Out of Office Assistant
DELETE_AS_MOVE = 0x68  # bit 0x1: "Delete" moves the message to Deleted Items
STORE = 0x128  # the IMsgStore whose Deleted Items "Delete" moves to
CHECK_BOXES = {"alert": 0x40, "delete": 0x44, "copy": 0x48, "move": 0x4C, "forward": 0x50, "reply": 0x54,
               "custom": 0x58, "return_to_sender": 0x5C, "exit": 0x60}
ALERT_NOTIFY, ALERT_SOUND, ALERT_SOUND_LENGTH, ALERT_TEXT, ALERT_TEXT_LENGTH = 0x6C, 0x80, 0x84, 0x74, 0x78
FORWARD_FLAVOR, FORWARD_RECIPIENTS = 0xAC, 0xB0
# Move and Copy's targets (0x6C77DD56): the store's and the folder's entry IDs, each as (size, pointer)
MOVE_TARGET, COPY_TARGET = ((0xA0, 0xA8), (0x9C, 0xA4)), ((0x90, 0x98), (0x8C, 0x94))
CUSTOM_NAME, CUSTOM_NAME_LENGTH, CUSTOM_DATA, CUSTOM_DATA_LENGTH = 0xD8, 0xDC, 0xCC, 0xD0

# Conditions of the Edit Rule dialog: 0x6C77E068, thiscall HRESULT (void *base, SRestriction **out,
# BOOL *exception, CString *description). With exception null, "Only items that do not match" wraps it in RES_NOT.
BUILD_CONDITION = 0x6C77E068
FROM, SENT_TO, TO_ME, CC_ME = 0xE4, 0xE8, 0xEC, 0xF0  # From and Sent To are ADRLISTs
SUBJECT, HAS_SUBJECT, BODY, HAS_BODY = 0xF4, 0xF8, 0x100, 0x104
ADVANCED, NOT_MATCH = 0x110, 0x120  # the Advanced dialog's restriction; "Only items that do not match"
MAILBOX = 0x2  # bit of DELETE_AS_MOVE's field: the texts say "Me" rather than "Folder"

# The Advanced dialog (203): 0x6C7756FC, thiscall HRESULT (void *base, SRestriction **out, BOOL *not_match,
# CString *description). Its fields, from its data exchange (0x6C7778AA):
BUILD_ADVANCED = 0x6C7756FC
ADV = {"at_least": 0x70, "has_at_least": 0x74, "at_most": 0x7C, "has_at_most": 0x80, "has_from": 0x88,
       "has_to": 0x8C, "to": 0x90, "from": 0x98, "unread": 0xA0, "attachments": 0xA4, "not_match": 0xA8,
       "has_importance": 0xAC, "importance": 0xB0, "has_sensitivity": 0xB4, "sensitivity": 0xB8,
       "show": 0xBC, "has_forms": 0xC0, "forms": 0xC4, "forms_name": 0xCC}
# Form properties: the Advanced dialog keeps the form's SMAPIFormPropArray at +0xDC (its count at +0xD8) with
# their tags at +0xE0, and one editor per property at +0xE8 (count +0xE4), made by 0x6C77710F (thiscall HRESULT
# (SRestriction *restrictions, ULONG count)). An editor is turned on at +4. 0x6C77618D builds the restriction.
PROPERTY_EDITORS = 0x6C77710F
BIND_OLE = 0x6C7897EB
FIT_TEXT = 0x6C78AB35  # void (CWnd *, CString *): fits a text into a box, ending it with string 50004 ("...")  # loads oleaut32.dll and gets VariantInit, SysAllocString, VariantChangeType, SysFreeString
# Each editor's settings, by its vtable: text (a CString), the comparison's list index, a FILETIME, Yes/No
EDITOR_TEXT = {0x6C733998: 0x2C, 0x6C7339D8: 0x2C, 0x6C733958: 0x2C, 0x6C733918: 0x2C, 0x6C7338D8: 0x2C}
EDITOR_CHOICE = {0x6C733958: 0x44, 0x6C733918: 0x44, 0x6C7338D8: 0x44, 0x6C733898: 0x34, 0x6C733A18: 0x28}
EDITOR_DATE = {0x6C733898: 0x2C}
DATE_FORMATTER = 0x6C79799C  # wmsui32.dll ordinal 46: formats a date for the description
BIND_WMSUI = 0x6C7894A3  # loads wmsui32.dll and gets its functions (by ordinal) into 0x6C797980-0x6C7979BC

CONTEXT = 0x6C786F17  # thiscall void (holder *): this thread's context, made on first use
CLIENT_ONLY = 0x6C77387D  # BOOL (ACTIONS *, ULONG ui_param)
BELONGS = 0x6C773965  # BOOL (provider, base name, suffix, BOOL *assistants, BOOL *suffixed)
SUFFIX = 0x6C7736FA  # void (char out[33], GUID *)
EXIT_LEVEL = 0x6C77D438  # thiscall HRESULT (ULONG *state) on the Edit Rule dialog
PROFILE_GUID = 0x6C771DF9
OPEN_RULES = 0x6C76E01B  # HRESULT (0, IMsgStore *, cb, entry ID, rule set **out, SRestriction *)
ADD_RULE = 0x6C78799A  # thiscall on the rule set: (sequence, state, user flags, provider, condition, actions, rule **)
SAVE_RULES = 0x6C7875AE  # thiscall on the rule set: (0, 0, 0)
DEFERRED = 0x6C76C714  # constructor of the deferred-action watcher (0x6C bytes); +0x44 is the 60-day limit
DEFERRED_SUFFIX, DEFERRED_FULL_SCAN, DEFERRED_LIMIT = 0x20, 0x4C, 0x44
HANDLE_DEFERRED = 0x6C76D2DE  # thiscall (context, folder info, row, BOOL back_patched_only)
# The Deferred Action Folder's columns (0x6C7331F0)
DAF_COLUMNS = (0x001A001E, 0x66460102, 0x0FFF0102, 0x66510102, 0x66740014, 0x66480003, 0x6681001E, 0x6647000B,
               0x30070040, 0x66750102)


# Starting as Outlook starts it. ExchangeRegExt (export 7) makes the extension object; its IExchExt::Install
# (vtable slot 3) with EECONTEXT_SESSION (2) starts watching the profile's mailbox and makes the two windows below.
# The Deferred Action Folder is then read by a hidden "DafProcessorClass" window, on message 0x600 and WM_TIMER.
EXCHANGE_REG_EXT = 0x6C78C33D
EECONTEXT_SESSION = 2
WINDOWS = 0x6C797568  # -> the windows: +0 New Items of Interest (dialog 209), +4 Rules in Error (dialog 210)
NEW_ITEMS_LIST, ERRORS_LIST, ERROR_TEXT = 0x3EB, 0x3F0, 0x3F3  # their controls


def _text(emu, value: str) -> int:
    return emu.alloc_bytes(value.encode("cp1252") + b"\0")


EXTENSION_SECTION = bytes.fromhex("42acdf40ca5b11cdb7ba00aa003cf7f1")  # EMSUIX32's profile section


class Assistant:
    def __init__(self, emu: Optional[Emulator] = None):
        self.emu = emu or Emulator(binary.path("EMSUIX32.DLL"))
        emu = self.emu
        emu.module_path = DLL_PATH
        emu.module_names = ("EMSUIX32",)
        mapi.install(emu)
        emu.windows_fpu()
        # The Exchange client's shared user interface, which the extension loads when it starts (BIND_WMSUI)
        self.wmsui = emu.load_module(binary.path("WMSUI32.DLL"), ("WMSUI32",))
        emu.dll_main()
        emu.dll_main(1, self.wmsui)
        emu.call(BIND_WMSUI)
        self.boot = emu.snapshot()

    def reset(self, stores: List[mapi.StoreSpec] = (), profile_guid: Optional[bytes] = None) -> int:
        """Restore the start-up state and make this thread's context, with a MAPI session whose stores are
        `stores` (self.session), whose profile has the GUID given, and an address book."""
        emu = self.emu
        emu.restore(self.boot)
        mapi.objects(emu).clear()
        mapi.server_rule_changes(emu).clear()
        mapi.actions(emu).clear()
        mapi.messages(emu).clear()
        mapi.store_sinks(emu).clear()
        holder = emu.alloc(8)
        emu.call(CONTEXT, this=holder)
        context = emu.u32(holder)
        self.session = mapi.Session(emu, stores=list(stores))
        # the extension's own profile section, which it opens with MAPI_MODIFY; `session.profile` stands for it
        self.session.sections[EXTENSION_SECTION] = self.session.profile
        if profile_guid is not None:
            self.session.profile.props.update({0x60020048: profile_guid, 0x6001000B: True})
        emu.put_u32(context + 0x2AC, self.session.address)
        emu.put_u32(context + 0x2B4, mapi.AddrBook(emu).address)
        self.context = context
        return context

    def condition(self, window: int = 0, mailbox: bool = True, subject: Optional[str] = None,
                  body: Optional[str] = None, sender: Optional[List[Dict[int, object]]] = None,
                  sent_to: Optional[List[Dict[int, object]]] = None, to_me: bool = False, cc_me: bool = False,
                  not_match: bool = False, address_book: Optional[Dict[bytes, Dict[int, object]]] = None,
                  advanced=None):
        """The restriction (as mapi.read_restriction gives it) and the description the Edit Rule dialog makes
        from its conditions. `sender` and `sent_to` are the From and Sent To boxes' recipients; `address_book`
        is the entries IAddrBook::OpenEntry finds. `advanced` is the Advanced dialog's restriction, as advanced()
        gives it, which the dialog keeps until it builds the rule."""
        emu = self.emu
        self.reset()
        emu.state["address_entries"] = address_book or {}
        dialog = emu.alloc(DIALOG_SIZE)
        emu.put_u32(dialog + WINDOW, window)
        emu.call(RESET_DIALOG, 0, this=dialog)
        if mailbox:
            emu.put_u32(dialog + DELETE_AS_MOVE, emu.u32(dialog + DELETE_AS_MOVE) | MAILBOX)
        for field_, flag, value in ((SUBJECT, HAS_SUBJECT, subject), (BODY, HAS_BODY, body)):
            if value is not None:
                emu.put_u32(dialog + field_, _text(emu, value))
                emu.put_u32(dialog + flag, 1)
        for field_, value in ((FROM, sender), (SENT_TO, sent_to)):
            if value:
                emu.put_u32(dialog + field_, mapi.write_adrlist(emu, value))
        emu.put_u32(dialog + TO_ME, int(to_me))
        emu.put_u32(dialog + CC_ME, int(cc_me))
        emu.put_u32(dialog + NOT_MATCH, int(not_match))
        if advanced is not None:
            emu.put_u32(dialog + ADVANCED, mapi.write_restriction(emu, advanced))
        return self._build(BUILD_CONDITION, dialog, 0)[::2]

    def advanced(self, **settings):
        """The restriction, "Only items that do not match" and the description the Advanced dialog makes.
        Settings are ADV's names; sizes are text, dates FILETIMEs, the importance and sensitivity list indexes,
        and forms a list of message classes. "show" is "Show properties of" (1 Selected forms, 2 Folder, the
        default, 3 Document: the radio buttons 2083, 2084 and 2087 that the setter storing it at 0x6C78368F
        ticks). "properties" is the form properties: (name, tag, value, choice, values), where
        value is the text typed (a FILETIME for a date; None leaves the property off), choice the list index
        (Less Than, Equal To, Greater Than; Before, After; Yes, No) and values, for a property with a fixed list,
        its (display name, number) pairs."""
        emu = self.emu
        fitted = settings.pop("fitted", False)
        self.reset()
        emu.call(BIND_OLE)  # as the Advanced dialog does when it is made (0x6C77528E)
        if fitted:
            # Fit a text into a box first (FIT_TEXT), as the Edit Rule dialog does for a Move or Copy folder
            # (0x6C780D83): the first fit loads string 50004 ("...") into 0x6C797E20
            from . import user32
            box = user32.create_window(emu, 0, _text(emu, "STATIC"), _text(emu, ""), 0x50000000, 0, 0, 40, 10, 0, 0,
                                       0, 0)
            text = emu.alloc(16)
            emu.call(0x6C78D94A, this=text)
            emu.call(0x6C78DAAD, _text(emu, "A long folder name"), this=text)
            emu.call(FIT_TEXT, emu.call(0x6C78EF64, box), text)  # CWnd::FromHandle
        dialog = emu.alloc(0x200)
        properties = settings.pop("properties", ())
        if properties:
            self._form_properties(dialog, properties)
        emu.put_u32(dialog + ADV["importance"], 0xFFFFFFFF)
        emu.put_u32(dialog + ADV["sensitivity"], 0xFFFFFFFF)
        emu.put_u32(dialog + ADV["show"], 2)
        for name, value in settings.items():
            at = dialog + ADV[name]
            if name == "forms_name":  # a CString: pointer, length and size
                emu.call(0x6C78D94A, this=at)
                emu.call(0x6C78DAAD, _text(emu, value), this=at)
            elif name in ("at_least", "at_most"):
                emu.put_u32(at, _text(emu, value))
            elif name in ("from", "to"):
                emu.write(at, struct.pack("<Q", value))
            elif name == "forms":
                p = emu.alloc(4 + 4 * len(value))
                emu.put_u32(p, len(value))
                for i, form in enumerate(value):
                    emu.put_u32(p + 4 + 4 * i, _text(emu, form))
                emu.put_u32(at, p)
            else:
                emu.put_u32(at, int(value))
        return self._build(BUILD_ADVANCED, dialog, emu.alloc(4))

    def _form_properties(self, dialog: int, properties) -> None:
        emu = self.emu
        props = emu.alloc(8 + 0x30 * len(properties))  # SMAPIFormPropArray
        tags = emu.alloc(4 + 4 * len(properties))
        emu.put_u32(props, len(properties))
        emu.put_u32(tags, len(properties))
        for i, (name, tag, _, _, values) in enumerate(properties):
            prop = props + 8 + 0x30 * i  # SMAPIFormProp
            emu.put_u32(prop + 4, tag & 0xFFFF)
            emu.put_u32(prop + 0x14, _text(emu, name))
            if values is not None:
                emu.put_u32(prop + 0x18, 1)  # FPST_ENUM_PROP
                pairs = emu.alloc(8 * len(values))
                for j, (display, number) in enumerate(values):
                    emu.put_u32(pairs + 8 * j, _text(emu, display))
                    emu.put_u32(pairs + 8 * j + 4, number)
                emu.put_u32(prop + 0x28, len(values))
                emu.put_u32(prop + 0x2C, pairs)
            emu.put_u32(tags + 4 + 4 * i, tag)
        emu.put_u32(dialog + 0xD8, len(properties))
        emu.put_u32(dialog + 0xDC, props)
        emu.put_u32(dialog + 0xE0, tags)
        result = emu.call(PROPERTY_EDITORS, 0, 0, this=dialog)
        if result:
            raise EmuError("condition", f"making the property editors returned 0x{result:08X}", PROPERTY_EDITORS)
        editors = emu.u32(dialog + 0xE8)
        for i, (_, _, value, choice, _) in enumerate(properties):
            editor = emu.u32(editors + 4 * i)
            kind = emu.u32(editor)
            if value is None:
                continue
            emu.put_u32(editor + 4, 1)
            if kind in EDITOR_TEXT:
                emu.call(0x6C78DAAD, _text(emu, value), this=editor + EDITOR_TEXT[kind])  # CString = text
            if kind in EDITOR_DATE:
                emu.write(editor + EDITOR_DATE[kind], struct.pack("<Q", value))
            if kind in EDITOR_CHOICE:
                emu.put_u32(editor + EDITOR_CHOICE[kind], choice or 0)

    def _build(self, routine: int, dialog: int, p_flag: int):
        emu = self.emu
        out = emu.alloc(4)
        description = emu.alloc(4)
        emu.call(0x6C78D94A, this=description)  # CString's constructor
        result = emu.call(routine, 0, out, p_flag, description, this=dialog)
        if result:
            raise EmuError("condition", f"the restriction builder returned 0x{result:08X}", routine)
        restriction = mapi.read_restriction(emu, emu.u32(out)) if emu.u32(out) else None
        flag = emu.u32(p_flag) if p_flag else None
        return restriction, flag, emu.cstr(emu.u32(description)).decode("cp1252")

    def client_only(self, actions: List[dict], stores: List[mapi.StoreSpec] = ()) -> bool:
        """Whether a rule with these actions needs this computer: what makes it get the profile's GUID."""
        emu = self.emu
        self.reset(stores)
        return bool(emu.call(CLIENT_ONLY, mapi.write_actions(emu, (1, actions)), 0))

    def belongs(self, provider: str, base: str, suffix: str):
        """(this profile's, the assistant's, has a suffix) for a rule's PR_RULE_PROVIDER, as the rule list
        and the deferred actions see it."""
        emu = self.emu
        ours, suffixed = emu.alloc(4), emu.alloc(4)
        mine = emu.call(BELONGS, _text(emu, provider), _text(emu, base), _text(emu, suffix), ours, suffixed)
        return bool(mine), bool(emu.u32(ours)), bool(emu.u32(suffixed))

    def suffix(self, guid: Optional[bytes]) -> bytes:
        emu = self.emu
        out = emu.alloc(40)
        emu.call(SUFFIX, out, emu.alloc_bytes(guid) if guid else 0)
        return emu.read(out, 33)

    def exit_level(self, state: int, checked: bool) -> int:
        """The state after "Do not process subsequent rules" (checked or not) is applied to it."""
        emu = self.emu
        dialog = emu.alloc(DIALOG_SIZE)
        emu.put_u32(dialog + CHECK_BOXES["exit"], int(checked))
        p = emu.alloc(4)
        emu.put_u32(p, state)
        emu.call(EXIT_LEVEL, p, this=dialog)
        return emu.u32(p)

    def profile_guid(self, profile: Dict[int, object]) -> Dict[int, object]:
        """The profile section's properties after the extension asks for the profile's GUID."""
        emu = self.emu
        self.reset()
        self.session.profile.props.update(profile)
        emu.call(PROFILE_GUID, self.session.address, emu.alloc(16), emu.alloc(4))
        return dict(self.session.profile.props)

    def open_rules(self, spec: mapi.StoreSpec, profile_guid: bytes) -> int:
        """The Inbox's rules, as the extension's rule set object."""
        emu = self.emu
        self.reset([spec], profile_guid)
        self.store = mapi.MessageStore(emu, spec)
        out = emu.alloc(4)
        inbox = spec.standard["Inbox"]
        result = emu.call(OPEN_RULES, 0, self.store.address, len(inbox), emu.alloc_bytes(inbox), out, 0)
        if result:
            raise EmuError("rules", f"opening the rules returned 0x{result:08X}", OPEN_RULES)
        return emu.u32(out)

    def add_rule(self, rules: int, sequence: int, state: int, user_flags: int, provider: str, condition,
                 actions: List[dict]) -> None:
        emu = self.emu
        result = emu.call(ADD_RULE, sequence, state, user_flags, _text(emu, provider),
                          mapi.write_restriction(emu, condition), mapi.write_actions(emu, (1, actions)),
                          emu.alloc(4), this=rules)
        assert result == 0

    def save_rules(self, rules: int) -> list:
        """Save the rule set; the ModifyTable calls it made."""
        emu = self.emu
        mapi.server_rule_changes(emu).clear()
        assert self.emu.call(SAVE_RULES, 0, 0, 0, this=rules) == 0
        return list(mapi.server_rule_changes(emu))

    def start(self, stores: List[mapi.StoreSpec], profile_guid: bytes,
              messages: Optional[Dict[bytes, Dict[int, object]]] = None, registry: Optional[dict] = None,
              profile: Optional[Dict[int, object]] = None) -> int:
        """Start the extension in a session whose stores are `stores`, as Outlook does when it logs on: the
        extension object from ExchangeRegExt, then its Install with EECONTEXT_SESSION. `messages` are the messages
        that open by entry ID ({entry ID: properties}), `registry` emu.state["registry"] and `profile` more
        properties of the profile's sections. Returns Install's result. What the Deferred Action Folder holds is
        run by pump()."""
        emu = self.emu
        self.reset(stores, profile_guid)
        self.session.profile.props.update(profile or {})
        for entry_id, props in (messages or {}).items():
            mapi.messages(emu)[entry_id] = mapi.Message(emu, props)
        if registry is not None:
            emu.state["registry"] = registry
        ext = emu.call(EXCHANGE_REG_EXT)
        self.callback = mapi.ExchExtCallback(emu, self.session)
        return emu.call(emu.u32(emu.u32(ext) + 12), ext, self.callback.address, EECONTEXT_SESSION, 0)

    def pump(self, rounds: int = 20) -> int:
        """Deliver what was posted, then fire each timer, until nothing is left (Windows would, as time passes).
        Returns how many rounds that took."""
        from . import user32

        emu = self.emu
        st = user32._state(emu)
        for done in range(rounds):
            posted, timers = list(st["queue"]), list(st["timers"])
            if not posted and not timers:
                return done
            st["queue"].clear()
            for hwnd, msg, wparam, lparam in posted:
                user32.send(emu, hwnd, msg, wparam, lparam)
            for hwnd, ident in timers:
                if (hwnd, ident) in st["timers"]:
                    user32.send(emu, hwnd, 0x0113, ident, 0)  # WM_TIMER
        raise EmuError("pump", f"still busy after {rounds} rounds", 0)

    def deferred_table(self) -> mapi.Table:
        """The Deferred Action Folder's contents table, which the extension advised on."""
        return next(o for o in mapi.objects(self.emu).values()
                    if isinstance(o, mapi.Table) and o.columns and tuple(o.columns) == DAF_COLUMNS and getattr(o, "sinks", None))

    def stores_table(self) -> mapi.Table:
        """The session's stores table, which the extension's store list advised on (0x6C789080)."""
        return next(o for o in mapi.objects(self.emu).values()
                    if isinstance(o, mapi.Table) and o.columns and mapi.PR_INSTANCE_KEY in o.columns
                    and getattr(o, "sinks", None))

    def store_list(self) -> list:
        """The extension's list of stores (the stores table's advise context): (PR_INSTANCE_KEY, flags) for each,
        newest first. Flags: 1 public store, 2 private store, 8 default store, 0x20 personal folders, 0x40 delegate."""
        emu = self.emu
        found, record = [], emu.u32(mapi.objects(emu)[self.stores_table().sinks[0][1]].context + 0x24)
        while record:
            found.append((emu.read(emu.u32(record + 4), emu.u32(record)), emu.u32(record + 0x14)))
            record = emu.u32(record + 0x1C)
        return found

    def window(self, slot: int) -> int:
        """One of the extension's windows: 0 New Items of Interest, 1 Rules in Error (0 if not made)."""
        table = self.emu.u32(WINDOWS)
        return self.emu.u32(table + 4 * slot) if table else 0

    def listed(self, slot: int, control: int) -> list:
        """The texts in a list box of one of the extension's windows, and which is selected."""
        from . import user32

        win = user32.windows(self.emu)[user32.GetDlgItem(self.emu, self.window(slot), control)]
        st = win.__dict__.get("control", {"items": [], "cursel": -1})
        return [t.decode("cp1252") for t, _ in st["items"]], st["cursel"]

    def rules_in_error(self):
        """Rules in Error: its rules, the one selected, the Error box's text and whether the window is shown."""
        from . import user32

        hwnd = self.window(1)
        rules, selected = self.listed(1, ERRORS_LIST)
        text = user32.windows(self.emu)[user32.GetDlgItem(self.emu, hwnd, ERROR_TEXT)].text.decode("cp1252")
        return rules, selected, text, user32.windows(self.emu)[hwnd].visible

    def handle_deferred(self, spec: mapi.StoreSpec, profile_guid: bytes, row: Dict[int, object],
                        full_scan: bool = False, messages: Optional[Dict[bytes, Dict[int, object]]] = None,
                        stores: List[mapi.StoreSpec] = (), registry: Optional[dict] = None) -> int:
        """Handle one row of the Deferred Action Folder (DAF_COLUMNS, missing ones as PT_ERROR) in a mailbox
        whose server rules are spec.server_rules, for the profile whose GUID is profile_guid. `messages` are
        the messages that open by entry ID ({entry ID: properties}), `stores` the profile's other stores and
        `registry` emu.state["registry"]. Returns the routine's result; what it did is in
        mapi.server_rule_changes and mapi.actions."""
        emu = self.emu
        context = self.reset([spec, *stores], profile_guid)
        for entry_id, props in (messages or {}).items():
            mapi.messages(emu)[entry_id] = mapi.Message(emu, props)
        if registry is not None:
            emu.state["registry"] = registry
        store = mapi.MessageStore(emu, spec)
        folder = mapi.Folder(emu, {mapi.PR_DISPLAY_NAME: "Deferred Action"})
        folder.spec, folder.entry_id = spec, spec.deferred_action_folder
        watcher = emu.alloc(0x6C)
        emu.call(DEFERRED, this=watcher)
        emu.write(watcher + DEFERRED_SUFFIX, profile_guid.hex().upper().encode() + b"\0")
        emu.put_u32(watcher + DEFERRED_FULL_SCAN, int(full_scan))
        self.limit = struct.unpack("<Q", emu.read(watcher + DEFERRED_LIMIT, 8))[0]
        info = emu.alloc(0x40)
        emu.put_u32(info + 0xC, store.address)
        emu.put_u32(info + 0x10, folder.address)
        p = emu.alloc(16 * len(DAF_COLUMNS))
        for i, tag in enumerate(DAF_COLUMNS):
            if tag in row:
                mapi.write_prop(emu, p + 16 * i, tag, row[tag])
            else:
                mapi.write_prop(emu, p + 16 * i, (tag & 0xFFFF0000) | 0x000A, 0x8004010F)
        emu.put_u32(context, emu.u32(context) + 1)  # the caller's reference to the context
        return emu.call(HANDLE_DEFERRED, context, info, p, 0, this=watcher)

    def build_actions(self, window: int, checked: List[str], store: Optional[mapi.StoreSpec] = None,
                      sound: str = "", text: str = "", notify: bool = False, forward_flavor: int = 0,
                      recipients: Optional[List[Dict[int, object]]] = None, custom_name: str = "",
                      custom_data: str = "", description: bool = False,
                      target: Optional[tuple] = None):
        """The actions the Edit Rule dialog of `window` (0 Inbox, 1 Out of Office) makes with the check boxes
        `checked` (names from CHECK_BOXES) and the settings given, as mapi.read_actions decodes them. With
        description, also the text the rule list shows for them. `target` is Move and Copy's folder: (StoreSpec,
        folder entry ID), in a session that has that store."""
        emu = self.emu
        if target is not None:
            self.reset(stores=[target[0]])
        else:
            emu.restore(self.boot)
            mapi.objects(emu).clear()
        dialog = emu.alloc(DIALOG_SIZE)
        emu.put_u32(dialog + WINDOW, window)
        emu.call(RESET_DIALOG, 0, this=dialog)
        for name in checked:
            emu.put_u32(dialog + CHECK_BOXES[name], 1)
        if store is not None:
            emu.put_u32(dialog + STORE, mapi.MessageStore(emu, store).address)

        def text_field(address: int, length: int, value: str) -> None:
            emu.put_u32(dialog + address, emu.alloc_bytes(value.encode("cp1252") + b"\0"))
            emu.put_u32(dialog + length, len(value.encode("cp1252")))

        text_field(ALERT_SOUND, ALERT_SOUND_LENGTH, sound)
        text_field(ALERT_TEXT, ALERT_TEXT_LENGTH, text)
        emu.put_u32(dialog + ALERT_NOTIFY, int(notify))
        text_field(CUSTOM_NAME, CUSTOM_NAME_LENGTH, custom_name)
        text_field(CUSTOM_DATA, CUSTOM_DATA_LENGTH, custom_data)
        emu.put_u32(dialog + FORWARD_FLAVOR, forward_flavor)
        if recipients is not None:
            emu.put_u32(dialog + FORWARD_RECIPIENTS, mapi.write_adrlist(emu, recipients))
        if target is not None:
            spec, folder = target
            for store_at, folder_at in (MOVE_TARGET, COPY_TARGET):  # (size, entry ID) pairs
                emu.put_u32(dialog + store_at[0], len(spec.entry_id))
                emu.put_u32(dialog + store_at[1], emu.alloc_bytes(spec.entry_id))
                emu.put_u32(dialog + folder_at[0], len(folder))
                emu.put_u32(dialog + folder_at[1], emu.alloc_bytes(folder))
        out = emu.alloc(4)
        text_out = 0
        if description:
            text_out = emu.alloc(4)
            emu.call(0x6C78D94A, this=text_out)  # CString's constructor
        result = emu.call(BUILD_ACTIONS, out, text_out, this=dialog)
        if result:
            raise EmuError("build-actions", f"the dialog's action builder returned 0x{result:08X}", BUILD_ACTIONS)
        version, actions = mapi.read_actions(emu, emu.u32(out))
        assert version == 1
        if description:
            return actions, emu.cstr(emu.u32(text_out)).decode("cp1252")
        return actions
