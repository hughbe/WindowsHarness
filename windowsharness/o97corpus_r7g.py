"""Outlook 97 corpus cases from the seventh coverage round, group g: profiles without a default store, Personal Folders delivery and CopyTo, and RULESWIZ.DLL's newly reached code (windowsharness.o97corpus)."""

from __future__ import annotations

from typing import Dict, List

from .o97corpus import Case

PROFILE = "Outlook"


# ----- the profile, changed as the profile wizard or a setup program changes it (IProfAdmin, IMsgServiceAdmin) ------

def _service_admin(emu, profile: str = PROFILE):
    """IProfAdmin::AdminServices for the profile: (the profile administration object, the service administration
    object). The caller releases both."""
    from . import realmapi as rm

    out = emu.alloc(4)
    rm.check("MAPIAdminProfiles", rm.call(emu, "MAPIAdminProfiles", 0, out))
    admin = emu.u32(out)
    rm.check("AdminServices", rm.vcall(emu, admin, rm.PROFADMIN_ADMIN_SERVICES, rm._text(emu, profile), 0, 0, 0, out))
    return admin, emu.u32(out)


def services(emu, profile: str = PROFILE) -> List[Dict[int, object]]:
    """The profile's message service table (IMsgServiceAdmin::GetMsgServiceTable), each row as {tag: value}."""
    from . import realmapi as rm

    admin, admin_services = _service_admin(emu, profile)
    out = emu.alloc(4)
    try:
        rm.check("GetMsgServiceTable", rm.vcall(emu, admin_services, rm.SERVICEADMIN_GET_TABLE, 0, out))
        return rm.all_rows(emu, emu.u32(out))
    finally:
        rm.vcall(emu, admin_services, rm.UNKNOWN_RELEASE)
        rm.vcall(emu, admin, rm.UNKNOWN_RELEASE)


def delete_service(emu, display: str, profile: str = PROFILE) -> None:
    """IMsgServiceAdmin::DeleteMsgService of the profile's service shown as `display`, as Remove on the profile's
    Services page does it: the service, its providers and their stores leave the profile."""
    from . import realmapi as rm

    uid = next(r[rm.PR_SERVICE_UID] for r in services(emu, profile) if r.get(rm.PR_DISPLAY_NAME) == display)
    admin, admin_services = _service_admin(emu, profile)
    try:
        rm.check("DeleteMsgService", rm.vcall(emu, admin_services, rm.SERVICEADMIN_DELETE, emu.alloc_bytes(uid)))
    finally:
        rm.vcall(emu, admin_services, rm.UNKNOWN_RELEASE)
        rm.vcall(emu, admin, rm.UNKNOWN_RELEASE)


def in_profile(*changes):
    """A profile_setup: MAPI initialised, each change(emu) made to the profile, and MAPI uninitialised, as a program
    that administers profiles does it before Outlook starts."""
    def setup(emu):
        from . import realmapi as rm

        rm.initialize(emu)
        try:
            for change in changes:
                change(emu)
        finally:
            rm.uninitialize(emu)
    return setup


def removed(display: str):
    """A change: the service shown as `display` removed from the profile (delete_service)."""
    return lambda emu: delete_service(emu, display)


def store_rows(emu, profile: str = PROFILE) -> List[Dict[int, object]]:
    """The stores table of a session logged on to the profile (as Outlook sees it), each row as {tag: value}."""
    from . import realmapi as rm

    session = rm.logon(emu, profile)
    try:
        return rm.stores(emu, session)
    finally:
        rm.logoff(emu, session)


def added_pst(display: str, path: str, default: bool = False):
    """A change: a Personal Folders service shown as `display`, its file made at `path` (realmapi.add_service, as
    the profile's Add... does it); with `default`, its store made the profile's default store (the profile's
    "Deliver new mail to", IMAPISession::SetDefaultStore)."""
    def change(emu):
        from . import realmapi as rm

        before = {r[rm.PR_SERVICE_UID] for r in services(emu)}
        admin, admin_services = _service_admin(emu)
        out = emu.alloc(4)
        try:
            rm.check("CreateMsgService", rm.vcall(emu, admin_services, rm.SERVICEADMIN_CREATE,
                                                  rm._text(emu, "MSPST MS"), rm._text(emu, display), 0, 0))
            rm.check("GetMsgServiceTable", rm.vcall(emu, admin_services, rm.SERVICEADMIN_GET_TABLE, 0, out))
            # the profile's other Personal Folders services are there too: the new one is the UID not there before
            uid = next(r[rm.PR_SERVICE_UID] for r in rm.all_rows(emu, emu.u32(out))
                       if r[rm.PR_SERVICE_UID] not in before)
            values = {rm.PR_PST_PATH: path, rm.PR_DISPLAY_NAME: display}
            rm.check("ConfigureMsgService", rm.vcall(emu, admin_services, rm.SERVICEADMIN_CONFIGURE,
                                                     emu.alloc_bytes(uid), 0, 0, len(values),
                                                     rm.prop_values(emu, values)))
        finally:
            rm.vcall(emu, admin_services, rm.UNKNOWN_RELEASE)
            rm.vcall(emu, admin, rm.UNKNOWN_RELEASE)
        if default:
            session = rm.logon(emu, PROFILE)
            try:
                row = next(r for r in rm.stores(emu, session) if r[rm.PR_DISPLAY_NAME] == display)
                rm.set_default_store(emu, session, row[rm.PR_ENTRYID])
            finally:
                rm.logoff(emu, session)
    return change


def removed_while_running(display: str):
    """A step: the service shown as `display` removed from the profile Outlook is logged on to, through the
    session's own IMAPISession::AdminServices (as Tools > Services... > Remove does it)."""
    def step(emu):
        from . import realmapi as rm

        session = rm.shared_session(emu)
        admin_services = rm.session_services(emu, session)
        out = emu.alloc(4)
        try:
            rm.check("GetMsgServiceTable", rm.vcall(emu, admin_services, rm.SERVICEADMIN_GET_TABLE, 0, out))
            uid = next(r[rm.PR_SERVICE_UID] for r in rm.all_rows(emu, emu.u32(out))
                       if r.get(rm.PR_DISPLAY_NAME) == display)
            rm.check("DeleteMsgService", rm.vcall(emu, admin_services, rm.SERVICEADMIN_DELETE, emu.alloc_bytes(uid)))
        finally:
            rm.vcall(emu, admin_services, rm.UNKNOWN_RELEASE)
    return step


def stores_note(key: str):
    """A step and a check: the stores table as Outlook's session has it, and what Outlook has shown, printed."""
    def check(emu, built=None):
        from . import realmapi as rm
        from .o97corpus_r6b import windows_now

        try:
            rows = [(r.get(rm.PR_DISPLAY_NAME), r.get(rm.PR_DEFAULT_STORE)) for r in rm.stores(emu, rm.shared_session(emu))]
        except Exception as exc:  # noqa: BLE001  (a note only)
            rows = repr(exc)
        print(f"NOTE {key}: stores {rows} | messages {list(emu.messages)} | windows {windows_now(emu)}", flush=True)
        from . import user32
        ws = user32.windows(emu)
        active = user32.GetActiveWindow(emu)
        for h, w in ws.items():
            if w.visible and (not w.parent or w.cls.name.startswith("#")):
                print(f"  win {h:#x} {w.cls.name} {w.text!r} parent={w.parent:#x} active={h == active} "
                      f"kids={[(ws[c].menu, ws[c].cls.name, ws[c].text, ws[c].visible) for c in w.children][:16]}", flush=True)
        module = emu.module_named("RULESWIZ.DLL")
        delta = module.base - 0x10000000 if module is not None else 0
        faults = [(hex(e[1] - delta), hex(e[2]), e[3]) for e in emu.events if e and e[0] == "AccessViolation"]
        print(f"  access violations (RULESWIZ.DLL addresses) {faults} | eax {[(n, hex(v)) for n, v in emu.state.get('r6b_eax', [])]}", flush=True)
        return []
    return check


def mail_note(key: str):
    """A step and a check: the mailbox's and Personal Folders' messages and the ROPs Kim's sessions sent, printed."""
    def check(emu, built=None):
        from .o97corpus_r6b import server_of
        from .o97corpus_ui import _pst_mail

        server = server_of(emu)
        store = server.store(server.mailboxes[0])
        mail = [(f.name, m.props.get(0x0037001E)) for f in store.folders.values() for m in f.messages]
        rops = [r for a, r in server.rops if a == "kim"]
        print(f"NOTE {key}: mailbox {mail} | pst {_pst_mail(emu)} | messages {list(emu.messages)} | "
              f"rops {len(rops)}: {' '.join(f'{r:02X}' for r in rops[-400:])}", flush=True)
        return []
    return check


def remember_profile(emu) -> None:
    """A step: Outlook's main window title and the stores table of Outlook's session, each row (PR_DISPLAY_NAME,
    PR_DEFAULT_STORE), kept in emu.state["r7g_profile"] for outlook_showed. (Read in a step, while Outlook waits for
    input: a check that calls into the emulator would leave Outlook where it can't be resumed.)"""
    from . import realmapi as rm, user32

    rows = [(r.get(rm.PR_DISPLAY_NAME), bool(r.get(rm.PR_DEFAULT_STORE))) for r in rm.stores(emu, rm.shared_session(emu))]
    titles = [w.text.decode("cp1252") for w in user32.windows(emu).values()
              if not w.parent and w.visible and w.cls.name.upper() == "RCTRL_RENWND32"]
    emu.state["r7g_profile"] = (titles, rows)


def outlook_showed(title: str, stores):
    """A check: when remember_profile ran, Outlook's main window had `title`, and the stores table held `stores`,
    each (PR_DISPLAY_NAME, PR_DEFAULT_STORE), in order."""
    def check(emu, built) -> List[str]:
        if "r7g_profile" not in emu.state:
            return ["remember_profile didn't run"]
        titles, rows = emu.state["r7g_profile"]
        problems = [] if titles == [title] else [f"Outlook's window was {titles}, not {title!r}"]
        if rows != list(stores):
            problems.append(f"the stores table was {rows}, not {list(stores)}")
        return problems
    return check


def properties_opened() -> List:
    """Steps: the Rules Wizard from Tools, New..., "Build as I go", Next >, "with selected properties of documents
    or forms" ticked, and its underlined value clicked, which opens the Document or Form Properties dialog."""
    from .o97corpus import HOME, NEW, RULES_WIZARD, TEMPLATES, click, click_new_value, keys, scroll_to_new, tick

    state: dict = {}
    return (list(RULES_WIZARD) + [click(NEW), click(TEMPLATES), keys(HOME), keys(0x28), click(text=b"&Next >")]
            + tick(0xDF, state) + [scroll_to_new(state), click_new_value(state)])


# RULESWIZ.DLL's Document or Form Properties dialog (constructor 0x1001DBD0) opens the default store from the stores
# table (0x10018F3A) and reads through the store pointer without checking that OpenMsgStore succeeded
PROPERTIES_FAULT = 0x1001DC97


def _profile_cases() -> List[Case]:
    from .o97corpus import (CONFLICT_CLIENT, CONFLICT_SERVER, DELETE_IT, RULES_WIZARD, SENT_DIRECTLY, RuleSpec,
                            click, expected, properties, words)
    from .o97corpus_r6b import all_of
    from .o97corpus_bc import messages_shown
    from .o97corpus_eg import A
    from .o97corpus_r4f import every
    from .o97corpus_r5c import ends_outlook
    from .o97corpus_r6b import note

    two_exceptions = RuleSpec([SENT_DIRECTLY], [DELETE_IT], [(0x1F9, words("report")), (0x1FA, words("draft"))],
                              name="Two exceptions")
    author = RuleSpec([(0xDF, properties(("Document fields/Author", 0, "Kim")))], [DELETE_IT], name="Author")
    second = "C:\\WINDOWS\\SECOND.PST"
    # The profile's delivery location was a second Personal Folders file, and that service is removed: MAPI leaves
    # the profile with no default store
    default_removed = in_profile(added_pst("Second Folders", second, default=True), removed("Second Folders"))
    return [
        Case("R7g_Profile_MailboxRemoved", "Options", "Upload_TwoExceptions' profile with the Microsoft Exchange "
             "Server service removed (IMsgServiceAdmin::DeleteMsgService): Personal Folders is left, not the default "
             "store. Outlook opens it without a message; the Rules Wizard finds no mailbox and OK has no server to "
             "update. Then a new rule with \"with selected properties of documents or forms\": the Document or Form "
             "Properties dialog finds no default store, OpenMsgStore fails (MAPI_E_NOT_FOUND) and Outlook ends with an "
             "access violation", [A], starts_with="Upload_TwoExceptions", start=[remember_profile] + list(RULES_WIZARD),
             profile_setup=in_profile(removed("Microsoft Exchange Server")),
             expect=[expected(A), expected(two_exceptions)], own_header={"serverUpdateMode": 2, "serverRulesOutOfDate": True},
             check=every(outlook_showed("Personal Folders - Microsoft Outlook", [("Personal Folders", False)]),
                         ends_outlook("R7g_Profile_MailboxRemoved", properties_opened(), PROPERTIES_FAULT, 0))),
        Case("R7g_Profile_DefaultRemoved_Upload", "Options", "Upload_TwoExceptions' profile, whose default store "
             "was a second Personal Folders file, that service then removed: the mailbox and Personal Folders are "
             "left and neither is the default store. Outlook opens Public Folders, the first store. A new rule "
             "\"sent directly to me, delete it\" and OK: \"delete it\" needs the default store's Deleted Items "
             "(0x10042497), which isn't there, so the upload fails with \"There is not enough space...\"",
             [A], starts_with="Upload_TwoExceptions", profile_setup=default_removed,
             start=[remember_profile] + list(RULES_WIZARD),
             expect=[expected(A), expected(two_exceptions)],
             # the rules that failed to upload are saved turned off; ServerRulesOutOfDate is cleared whatever happened
             expect_own=[{**expected(A), "enabled": False}, {**expected(two_exceptions), "enabled": False}],
             own_header={"serverUpdateMode": 2, "serverRulesOutOfDate": False},
             check=every(note("R7g_Profile_DefaultRemoved_Upload"),
                         outlook_showed("Public Folders - Microsoft Outlook",
                                       [("Public Folders", False), ("Mailbox - Kim Ellis", False),
                                        ("Personal Folders", False)]),
                         messages_shown("There is not enough space on the Microsoft Exchange Server to store all of "
                                        "your rules. The rules that failed to upload have been deactivated."))),
        Case("R7g_Profile_StoresRemovedWhileRunning", "Options", "a profile with Personal Folders only; while Outlook "
             "runs, another MAPI program on Outlook's shared session removes the Personal Folders service "
             "(IMAPISession::AdminServices, DeleteMsgService): the stores table is empty. The Rules Wizard opens and "
             "saves a rule; then the Document or Form Properties dialog: QueryRows on the empty stores table fails "
             "(MAPI_E_INVALID_PARAMETER), OpenMsgStore fails and Outlook ends with an access violation", [A],
             mailbox=False, profile_setup=lambda emu: None, own_header={"serverUpdateMode": 2, "serverRulesOutOfDate": True},
             start=[removed_while_running("Personal Folders"), remember_profile] + list(RULES_WIZARD),
             check=every(outlook_showed("Inbox - Microsoft Outlook", []),
                         ends_outlook("R7g_Profile_StoresRemovedWhileRunning", properties_opened(), PROPERTIES_FAULT,
                                      0))),
        Case("R7g_Profile_SecondPSTDefault", "Options", "a profile with two Personal Folders files, the second "
             "(added later) the default store: Outlook opens its Inbox, and the Document or Form Properties dialog "
             "opens the second store, found in the stores table's second row", [author], mailbox=False,
             profile_setup=in_profile(added_pst("Second Folders", second, default=True)),
             start=[remember_profile] + list(RULES_WIZARD),
             check=outlook_showed("Inbox - Microsoft Outlook", [("Personal Folders", False),
                                                                ("Second Folders", True)])),
        *[Case(f"R7g_Profile_SectionReadOnly_{answer}", "Options", "Upload_TwoExceptions' profile, the "
               "Rules Wizard's profile section (HKCU\\...\\Windows Messaging Subsystem\\Profiles\\Outlook\\"
               "f86ed2903a4a11cfb57e524153480001) readable but not writable by the user, as an administrator's ACL "
               "makes it" + (", and the default store's service removed" if default else "") + ". MAPI32 opens a "
               "profile section's key for all access, so every OpenProfileSection on it fails with "
               "MAPI_E_NO_ACCESS: the Rules Wizard can't tell that this profile saved the rules on the server and "
               f"asks which rules to keep; {answer}. " + (
                   "Client starts the list empty (its profile section can't be opened to record the choice). With "
                   "no default store the mailbox's own section read (0x10016B9D) fails too (0x10016BDC) and the "
                   "upload fails. " if default else
                   "Server reads the server's rules into the list, converted (delete is a move to Deleted "
                   "Items). ") + "On OK the rules file isn't written at all (0x1003E082 fails), with no message: "
               "Outlook's own file stays as it was", [A],
               starts_with="Upload_TwoExceptions",
               profile_setup=all_of(*([default_removed] if default else []), section_read_only()),
               start=list(RULES_WIZARD) + [click(button)],
               expect=export, expect_own=[expected(two_exceptions)],
               own_header={"serverUpdateMode": 2, "serverRulesOutOfDate": False},
               check=every(note(f"R7g_Profile_SectionReadOnly_{answer}"), messages_shown(*shown)))
          for answer, button, default, export, shown in (
              ("Client", CONFLICT_CLIENT, True, [expected(A)],
               ("There are no rules in your current selection. Do you wish to proceed?",
                "There is not enough space on the Microsoft Exchange Server to store all of your rules. The rules "
                "that failed to upload have been deactivated.")),
              ("Server", CONFLICT_SERVER, False,
               [expected(A), {"name": "Two exceptions", "enabled": True, "event": "received",
                              "elements": ["0x00C8", "0x012C", "0x01F9", "0x01FA"],
                              "values": {"0x01F9": {"value": "report"}, "0x01FA": {"value": "draft"}}}], ()))],
    ]


def copy_to_watched(emu) -> None:
    """A profile_setup (or step): each time the forward's CopyTo (RULESWIZ.DLL 0x1002EFA4) returns, its HRESULT and
    the problem array it gave (its count of problems, or None) are added to emu.state["r7g_copyto"]."""
    from .o97corpus_r6b import on_ruleswiz

    def fn(emu, delta):
        from unicorn.x86_const import UC_X86_REG_EAX, UC_X86_REG_EBP

        def hit(emu):
            problems = emu.u32(emu.uc.reg_read(UC_X86_REG_EBP) - 0x28)
            emu.state.setdefault("r7g_copyto", []).append(
                (emu.uc.reg_read(UC_X86_REG_EAX), emu.u32(problems) if problems else None))
        emu.watch(0x1002EFA7 + delta, hit)
    on_ruleswiz(fn)(emu)


def profile_read_only(subkeys: bool):
    """A profile_setup: the profile's key read-only for the user (registry.read_only), with `subkeys` its sections
    too, as an administrator's ACL granting the user KEY_READ on it."""
    def setup(emu):
        from . import registry
        from .mapisys import HKCU, PROFILES_KEY

        registry.read_only(emu, HKCU, PROFILES_KEY + "\\" + PROFILE, subkeys)
    return setup


RULES_SECTION = "f86ed2903a4a11cfb57e524153480001"  # the profile section RULESWIZ.DLL keeps (0x10084E38)


def section_read_only(values=None):
    """A profile_setup: the profile section RULESWIZ.DLL opens when the mailbox isn't the default store
    (0x10016B9D), there with `values` ({value name: (type, data)}) and read-only for the user, as an
    administrator's ACL granting the user KEY_READ on that key."""
    def setup(emu):
        from . import registry
        from .mapisys import HKCU, PROFILES_KEY

        path = PROFILES_KEY + "\\" + PROFILE + "\\" + RULES_SECTION
        registry.table(emu)[(HKCU, path)] = dict(values or {})
        registry.read_only(emu, HKCU, path)
    return setup


SECTION_CALLS = {0x10001DB8: "OpenProfileSection (read)", 0x1000CCAB: "OpenProfileSection (Client)",
                 0x1003E085: "OpenProfileSection (save)", 0x10016BDA: "OpenProfileSection", 0x10016BF8: "GetProps", 0x10016C45: "SetProps"}


def _explorations() -> List[Case]:
    """Cases used while looking (not kept), listed only when R7G_EXPLORE is set."""
    from .o97corpus import (BOB, RULES_WIZARD, SENT_DIRECTLY, RuleSpec, categories, expected, people,
                            personal_folders_default, settled)
    from .o97corpus_ui import delivered, mail_state, no_transport_flags
    from .o97corpus_run import downloaded

    forward_category = RuleSpec([SENT_DIRECTLY], [(0x12E, people(BOB)), (0x133, categories("Business", "Business"))],
                                name="Forward and file")
    from .o97corpus import DELETE_IT, properties
    vacation = RuleSpec([(0xDF, properties(("Document fields/Author", 0, "Kim")))], [DELETE_IT], name="Author")
    no_default = in_profile(added_pst("Second Folders", "C:\\WINDOWS\\SECOND.PST", default=True),
                            removed("Second Folders"))
    from .o97corpus_r6b import WATCHED, all_of, eax_at, note, started, stop_at, stops_were
    A2 = RuleSpec([SENT_DIRECTLY], [DELETE_IT], name="Del")
    from .o97corpus_r5b import counted
    from .o97corpus_r4f import every
    from .o97corpus import IDOK, click
    calls = eax_at({0x10019027: "DefaultStore QueryRows", 0x100191D3: "StoresTable QueryRows",
                    0x1001DC7A: "Properties OpenMsgStore", 0x10018F7D: "GetMsgStoresTable"})
    return [
        Case("R7g_X_PSTNoDefault_Form", "Options", "exploration", [vacation], mailbox=False,
             profile_setup=all_of(no_default, calls),
             start=[stores_note("X2 start")] + RULES_WIZARD, check=stores_note("X2 end"), corpus=False),
        Case("R7g_X_MailboxNoDefault_Upload", "Options", "exploration", [RuleSpec([SENT_DIRECTLY], [DELETE_IT], name="Del")],
             starts_with="Upload_TwoExceptions", profile_setup=no_default,
             start=[stores_note("X3 start")] + RULES_WIZARD, check=stores_note("X3 end"), corpus=False),
        Case("R7g_X_NoStoreRunning_Form", "Options", "exploration", [vacation], mailbox=False,
             profile_setup=calls,
             start=[stores_note("X4 start"), removed_while_running("Personal Folders"), stores_note("X4 removed")]
             + RULES_WIZARD, check=stores_note("X4 end"), corpus=False),
        Case("R7g_X_DeliveredBefore_PSTDefault", "Options", "exploration", [], start=[mail_note("X5 start"), settled(),
             mail_note("X5 settled"), *downloaded("Hello"), mail_note("X5 downloaded")] + RULES_WIZARD, profile_setup=personal_folders_default,
             server_setup=delivered(), check=mail_note("X5 end"), corpus=False, expect=[]),
        Case("R7g_X_Forward_PersonalFolders", "Options", "exploration", [],
             start=[*downloaded("Hello"), settled(), mail_note("X6 downloaded"),
                    lambda emu: print("NOTE X6 copyto", emu.state.get("r7g_copyto"), flush=True)] + RULES_WIZARD,
             starts_with="ForwardCategory_Upload", profile_setup=all_of(personal_folders_default, copy_to_watched),
             server_setup=delivered(), expect=[expected(forward_category)], check=mail_note("X6 end"), corpus=False),
        Case("R7g_X_ProfileReadOnly", "Options", "exploration", [A2], starts_with="Upload_TwoExceptions",
             profile_setup=all_of(no_default, profile_read_only(True), eax_at(SECTION_CALLS)),
             start=[stores_note("X8 start")] + list(RULES_WIZARD), check=stores_note("X8 end"), corpus=False),
        Case("R7g_X_ProfileKeyOnlyReadOnly", "Options", "exploration", [A2], starts_with="Upload_TwoExceptions",
             profile_setup=all_of(no_default, profile_read_only(False), eax_at(SECTION_CALLS)),
             start=[stores_note("X9 start")] + list(RULES_WIZARD), check=stores_note("X9 end"), corpus=False),
        *[Case(f"R7g_X_SectionReadOnly_{answer}", "Options", "exploration", [A2], starts_with="Upload_TwoExceptions",
               profile_setup=all_of(no_default, section_read_only(), eax_at(SECTION_CALLS)),
               start=[stores_note("X10 start")] + list(RULES_WIZARD) + [click(button)],
               check=stores_note("X10 end"), corpus=False)
          for answer, button in (("Client", 1), ("Server", 3))],
        Case("R7g_X_RulesTableDown", "Options", "exploration", [RuleSpec([SENT_DIRECTLY], [DELETE_IT], name="First")],
             [counted(WATCHED), eax_at({0x10041A81: "open rules table", 0x10041A95: "provider vs all",
                                        0x10041AAC: "count assistant rules"}),
              stop_at(0x10041A7C), click(IDOK), started] + list(RULES_WIZARD),
             check=every(stops_were(0x10041A7C), note("R7g_X_RulesTableDown", ("First",))), corpus=False),
        Case("R7g_X_Forward_MailboxToPST", "Options", "exploration", [],
             start=[settled(), mail_note("X7 settled"),
                    lambda emu: print("NOTE X7 copyto", emu.state.get("r7g_copyto"), flush=True)] + RULES_WIZARD,
             starts_with="ForwardCategory_Upload",
             profile_setup=all_of(personal_folders_default, no_transport_flags, copy_to_watched),
             server_setup=delivered(), expect=[expected(forward_category)], check=mail_note("X7 end"), corpus=False),
    ]


def inspector_open(title):
    """A check: a top-level window with this title (a form's, Outlook appends spaces) is visible, or with None,
    none but Outlook's main window."""
    def check(emu, built) -> List[str]:
        from . import user32

        titles = [w.text.decode("cp1252").rstrip() for w in user32.windows(emu).values()
                  if not w.style & 0x40000000 and w.visible and w.cls.name.upper() == "RCTRL_RENWND32"]
        others = [t for t in titles if not t.endswith("- Microsoft Outlook")]
        wanted = [] if title is None else [title]
        return [] if others == wanted else [f"form windows {others}, not {wanted}"]
    return check


CANNOT_OPEN = ("The selected item cannot be opened from the New Messages of Interest dialog box. Please open the "
               "request from the message list.")


def of_class(message_class: str):
    """arrive()'s `extra`: the message's PR_MESSAGE_CLASS."""
    def extra(server):
        from . import exstore

        return {exstore.PR_MESSAGE_CLASS: message_class}
    return extra


def guid_rule(server) -> None:
    """A server_setup: three Inbox Assistant rows another client wrote ("delete it"), the second's condition a
    PropertyRestriction (RELOP_EQ) on PidLidContactLinkGlobalAddressListLinkId, a PtypGuid named property
    ([MS-OXPROPS] 2.71: PSETID_Address, LID 0x80E8), with a GUID value."""
    from . import exstore
    from .o97corpus_srv import assistant, ia_row, plain
    from .o97corpus_ui import named_tag
    from .realmapi import PSETID_ADDRESS

    tag = named_tag(server.store(server.mailboxes[0]), PSETID_ADDRESS, 0x80E8, exstore.PT_CLSID)
    value = bytes.fromhex("00112233445566778899aabbccddeeff")
    assistant(plain("alpha"), ia_row("Linked contact", ("PROPERTY", 4, tag, value)), plain("gamma"))(server)


def forward_queued(emu, built) -> List[str]:
    """A check: the mailbox's Outbox holds one message, the forward, which the spooler queue folder lists, sent to
    Bob Jones; Personal Folders' Outbox is empty."""
    from . import exstore
    from .o97corpus_r6b import server_of
    from .o97corpus_ui import _pst_mail

    server = server_of(emu)
    store = server.store(server.mailboxes[0])
    outbox = store.special[exstore.SPECIAL.index("Outbox")].messages
    queue = store.special[exstore.SPECIAL.index("Spooler Queue")].messages
    problems = []
    if len(outbox) != 1 or queue != outbox:
        return [f"the mailbox's Outbox holds {len(outbox)} messages and the spooler queue {len(queue)}"]
    names = [r.get(0x3001001E) or r.get(0x3001001F) for r in outbox[0].recipients]
    if names != ["Bob Jones"]:
        problems.append(f"the forward's recipients are {names}")
    pst_outbox = dict(_pst_mail(emu)).get("Outbox")
    if pst_outbox:
        problems.append(f"Personal Folders' Outbox holds {pst_outbox}")
    return problems


def internet_mail(emu) -> None:
    """A profile_setup, with in_profile: the Internet Mail service (MINET32.DLL) added to the profile as its
    General page adds it, for Pat Doe's mailbox on a POP3 and SMTP server on the machine's network (mailserver),
    kept in emu.state["r7g_mail"]."""
    from . import mailserver, realmapi as rm

    rm.add_internet_mail(emu, PROFILE, "mail.example.com", "outlook", "secret", "outlook@example.com", "Pat Doe")
    server = mailserver.install(emu, mailserver.MailServer())
    server.add_mailbox("outlook", "secret", "outlook@example.com")
    emu.state["r7g_mail"] = server


def collected(subject: str, message_class=None):
    """Steps: once Internet Mail has made its first check (a POP3 session has ended), mail from Bob Jones with
    this subject comes to the POP3 mailbox, and the user waits until Internet Mail has collected it (the next POP3
    session has ended)."""
    from . import mailserver, outlook97

    def first(emu):
        server = emu.state["r7g_mail"]
        return outlook97.until(lambda emu: ("POP3", "QUIT") in server.log, "Internet Mail's first check")

    def mail(emu):
        server = emu.state["r7g_mail"]
        start = len(server.log)
        server.deliver("outlook", mailserver.message("Bob Jones <bob@example.com>", ["Pat Doe <outlook@example.com>"],
                                                     subject, "The numbers are attached."))
        return outlook97.until(lambda emu: ("POP3", "QUIT") in server.log[start:], "Internet Mail collecting the mail")
    return [first, mail]


def window_shown(title: str):
    """A step: the user waits until a top-level window whose title starts with `title` is visible."""
    from . import outlook97, user32

    def shown(emu):
        return any(not w.style & 0x40000000 and w.visible and w.text.decode("cp1252").startswith(title)
                   for w in user32.windows(emu).values())  # not WS_CHILD: a top-level window, owned or not
    return outlook97.until(shown, f"{title!r} shown")


def deleted_from_inbox(subject: str):
    """A step: the message with this subject is deleted from the default store's Inbox for good (IMAPIFolder::
    DeleteMessages, as Shift+Del deletes it), on Outlook's shared session."""
    def step(emu):
        from . import realmapi as rm

        store = rm.default_store(emu, rm.shared_session(emu))
        inbox = rm.folders_by_name(emu, store)["Inbox"]
        ids = [r[rm.PR_ENTRYID] for r in rm.contents(emu, inbox) if r.get(0x0037001E) == subject]
        rm.delete_messages(emu, inbox, ids)
    return step


def _newly_reached_cases() -> List[Case]:
    from .o97corpus import RULES_WIZARD, converted, expected
    from .o97corpus_r6b import note, open_alert, stop_at
    from .o97corpus_run import BUDGET, after_ok, arrive, click_main_window
    from .o97corpus import RuleSpec, message, settled
    from .o97corpus_srv import _convert_start, assistant_states
    from .o97corpus_bc import messages_shown
    from .o97corpus_r4f import every
    from .o97corpus import IDOK, click
    from .o97corpus_ui import no_messages
    from .o97corpus_r6b import CLIENT_ONLY, NO_LONGER_AVAILABLE
    from .o97corpus_run import NEW_MESSAGES
    from .o97corpus import BOB, SENT_DIRECTLY, categories, people, personal_folders_default
    from .o97corpus_r6b import all_of
    from .o97corpus_ui import delivered, no_transport_flags

    forward_category = RuleSpec([SENT_DIRECTLY], [(0x12E, people(BOB)), (0x133, categories("Business", "Business"))],
                                name="Forward and file")
    alert_budget = RuleSpec([BUDGET], [(0x130, message("New budget mail"))], name="Alert")
    from .o97corpus import folder
    archive_alert = RuleSpec([BUDGET], [(0x12C, folder(["Personal Folders", "Archive"])),
                                        (0x130, message("New budget mail"))], name="Archive and alert")

    def opened(name: str, what: str, message_class: str, check=None) -> Case:
        # RULESWIZ.DLL opens only the classes in its list at 0x10084C68 (IPM.Note, IPM.Post, IPM.Remote, REPORT,
        # IPM.Document, IPM.Outlook.Recall, IPM.Recall.Report) and those classes followed by "."
        result = ("Outlook says it can't be opened from there" if "Request" in message_class
                  else "it opens in its form")
        return Case(name, "Options", "\"with Budget in the subject, notify me using New budget mail\", Update "
                    f"server Manually, OK; {what} arrives, New Messages of Interest lists it, and its row is opened: "
                    f"{result}",
                    [alert_budget],
                    after_ok(arrive("Budget review", extra=of_class(message_class)), settled(), open_alert,
                             settled(), click_main_window, manually=True),
                    check=check if check is not None else note(name))

    return [
        opened("R7g_Alert_OpenNote", "mail (IPM.Note)", "IPM.Note",
               check=inspector_open("Budget review - Message")),
        opened("R7g_Alert_OpenReadReceipt", "a read receipt (REPORT.IPM.Note.IPNRN)", "REPORT.IPM.Note.IPNRN",
               check=inspector_open("Budget review - Report")),
        opened("R7g_Alert_OpenMeetingRequest", "a meeting request (IPM.Schedule.Meeting.Request)",
               "IPM.Schedule.Meeting.Request", check=every(messages_shown(CANNOT_OPEN), inspector_open(None))),
        opened("R7g_Alert_OpenTaskRequest", "a task request (IPM.TaskRequest)", "IPM.TaskRequest",
               check=every(messages_shown(CANNOT_OPEN), inspector_open(None))),
        Case("R7g_Forward_MailboxNotDefault", "Options", "ForwardCategory_Upload's rule; mail delivered while "
             "Outlook wasn't running left a deferred action message; Personal Folders is the default store and the "
             "profile has no PR_PROFILE_TRANSPORT_FLAGS, so the mail stays in the mailbox and Outlook handles the "
             "deferred action message there as it starts: it makes the forward in the mailbox's Outbox and submits "
             "it for a client spooler (RopSubmitMessage with NeedsSpooler), where it waits in the spooler queue",
             [], start=[settled()] + list(RULES_WIZARD), starts_with="ForwardCategory_Upload",
             profile_setup=all_of(personal_folders_default, no_transport_flags), server_setup=delivered(),
             expect=[expected(forward_category)], check=forward_queued),
        Case("R7g_Alert_OpenInternetMail", "Options", "a profile with Personal Folders and Internet Mail, no "
             "Exchange Server: \"with Budget in the subject, notify me using New budget mail\", OK; Budget mail "
             "comes by POP3, New Messages of Interest lists it, and its row is opened: the message opens in its "
             "form", [alert_budget],
             [click(IDOK), *collected("Budget review"), window_shown(NEW_MESSAGES), open_alert,
              window_shown("Budget review - Message"), click_main_window] + list(RULES_WIZARD),
             mailbox=False, profile_setup=in_profile(internet_mail),
             check=every(messages_shown(CLIENT_ONLY), inspector_open("Budget review - Message"))),
        Case("R7g_Alert_OpenDeleted", "Options", "R7g_Alert_OpenInternetMail, but the mail is deleted from the "
             "Inbox for good before its row is opened: MSPST32 opens the folder (MAPI_DEFERRED_ERRORS), the "
             "session's OpenEntry of the message fails, and Outlook says the message is no longer available", [alert_budget],
             [click(IDOK), *collected("Budget review"), window_shown(NEW_MESSAGES), deleted_from_inbox("Budget review"),
              open_alert, click_main_window] + list(RULES_WIZARD),
             mailbox=False, profile_setup=in_profile(internet_mail),
             check=every(messages_shown(CLIENT_ONLY, NO_LONGER_AVAILABLE), inspector_open(None))),
        Case("R7g_Alert_OpenStoreRemoved", "Options", "R7g_Alert_OpenInternetMail, but before the row is opened "
             "another MAPI program on Outlook's shared session removes the Personal Folders service, the store "
             "that holds the mail: the message still opens in its form (MAPI keeps the store Outlook has open)",
             [alert_budget],
             [click(IDOK), *collected("Budget review"), window_shown(NEW_MESSAGES),
              removed_while_running("Personal Folders"), open_alert, click_main_window] + list(RULES_WIZARD),
             mailbox=False, profile_setup=in_profile(internet_mail),
             check=every(messages_shown(CLIENT_ONLY), inspector_open("Budget review - Message"))),
        Case("R7g_Convert_GuidValue", "Options", "three Inbox Assistant rules another client wrote, the second with "
             "a PropertyRestriction on a PtypGuid named property (PidLidContactLinkGlobalAddressListLinkId): Yes "
             "converts the first and third, says the second's type is not supported, and turns all three off on the "
             "server", [], start=_convert_start(), server_setup=guid_rule,
             expect=[converted("alpha"), converted("gamma")],
             check=every(messages_shown("Inbox Assistant rule #2 failed to import; its type is not supported."),
                         assistant_states({"Delete alpha": 0, "Linked contact": 0, "Delete gamma": 0}))),
    ]


# ----- English Outlook 97 on Japanese Windows NT 4.0 (code page 932) ---------------------------------------------
# Each case's machine has the ANSI code page its Case.ansi_code_page gives (1252 when None).

YAMADA_JA, YAMADA_EN = "山田 太郎", "Taro Yamada"
BUDGET_MEETING = "予算会議"  # "budget meeting": 97 5C 8E 5A 89 EF 8B 63 in 932
# "accounting report", in Japanese quotation marks: 81 75 8C 6F 97 9D 95 F1 8D 90 8F 91 81 76 in 932, which holds
# each byte code page 1252 leaves undefined (0x81, 0x8D, 0x8F, 0x90, 0x9D)
ACCOUNTS_REPORT = "「経理報告書」"
ACCOUNTS = "経理報告"  # a rule name: 8C 6F 97 9D 95 F1 8D 90
ACCOUNTS_MAIL = "「経理報告書」について"  # "about the accounting report": a subject holding ACCOUNTS_REPORT


def contact_made(name: str, address: str):
    """A step: a contact in the default store's Contacts, as Outlook's contact form saves one (realmapi's strings
    in the machine's code page)."""
    def step(emu):
        from . import realmapi as rm

        store = rm.default_store(emu, rm.shared_session(emu))
        rm.create_contact(emu, rm.folders_by_name(emu, store)["Contacts"], name, address)
    return step


def on_code_page(cp: int):
    """A step: fails the case unless the machine's ANSI code page is `cp` (GetACP)."""
    def step(emu):
        from . import codepages

        if codepages.ansi(emu) != cp:
            raise RuntimeError(f"the machine's ANSI code page is {codepages.ansi(emu)}, not {cp}")
    return step


# A profile name in Japanese. MAPI32's IProfAdmin::CreateProfile and RenameProfile refuse a name holding any of the
# bytes 0x01-0x1F, ; = [ \ ] and 0x7F-0xA0, byte by byte (MAPI_E_INVALID_PARAMETER, "The profile name contains
# characters that are not valid"), on 932 as on 1252: every kana and most kanji have a lead byte in 0x81-0x9F. Kanji
# with a lead byte from 0xE0 pass; 烟 (E0 7C) has a trail byte with the value of "|", which a file name can't hold.
PROFILE_JA = "漾烟"  # E0 40 E0 7C


def profile_renamed(name: str):
    """A profile_setup: the profile renamed `name` and made the default, as the Mail and Fax control panel does
    (IProfAdmin::RenameProfile and SetDefaultProfile, through MAPI32)."""
    def setup(emu):
        from . import realmapi as rm

        rm.initialize(emu)
        out = emu.alloc(4)
        rm.check("MAPIAdminProfiles", rm.call(emu, "MAPIAdminProfiles", 0, out))
        admin = emu.u32(out)
        new = rm._text(emu, name)
        rm.check("RenameProfile", rm.vcall(emu, admin, PROFADMIN_RENAME, rm._text(emu, PROFILE), 0, new, 0, 0))
        rm.check("SetDefaultProfile", rm.vcall(emu, admin, rm.PROFADMIN_SET_DEFAULT, new, 0))
        rm.vcall(emu, admin, rm.UNKNOWN_RELEASE)
        rm.uninitialize(emu)
    return setup


PROFADMIN_RENAME = 9  # IProfAdmin::RenameProfile (mapix.h's order)


def own_file_named(emu, built) -> List[str]:
    """A check: Outlook's own rules file is C:\\WINDOWS\\<profile name>.rwz, the name made safe for a file name
    (RULESWIZ.DLL 0x1003EFB0); taken as the case's own file, and its name noted."""
    from .o97corpus import RULES_FILE

    found = [path for path in emu.files if path.startswith("C:\\WINDOWS\\") and path.endswith(".RWZ")
             and path != RULES_FILE.upper()]
    print(f"NOTE own rules file: {[(p, p.encode('cp932', 'replace').hex(' ')) for p in found]}", flush=True)
    if len(found) != 1:
        return [f"own rules files: {found}"]
    built.own = bytes(emu.files[found[0]])
    return []


def files_hold(*texts: str):
    """A check: the exported and own rules files hold each text in code page 932, as its bytes."""
    def check(emu, built) -> List[str]:
        problems = []
        for label, data in (("exported", built.export), ("own", built.own)):
            for text in texts:
                if data is None or text.encode("cp932") not in data:
                    problems.append(f"the {label} file lacks {text!r} as 932 bytes {text.encode('cp932').hex(' ')}")
        return problems
    return check


def server_rule_holds(name: str, text: str):
    """A check: the server has Kim's Inbox rule `name` (PR_RULE_NAME, a PtypString8 Outlook sent in 932), whose
    condition compares a property with `text`: the server read both with the session's code page."""
    def check(emu, built) -> List[str]:
        from . import exstore
        from .o97corpus_srv import server_rules

        def values(res):
            if isinstance(res, dict):
                if "prop" in res:
                    yield res["prop"][1]
                for key in ("list", "res"):
                    inner = res.get(key)
                    for one in (inner if isinstance(inner, list) else [inner]):
                        yield from values(one)

        rules = server_rules()(emu)
        names = [r.get(exstore.PR_RULE_NAME) for r in rules]
        found = [r for r in rules if r.get(exstore.PR_RULE_NAME) == name]
        if not found:
            return [f"the server has no rule named {name!r}: {names}"]
        condition = found[0].get(exstore.PR_RULE_CONDITION)
        compared = list(values(condition.decoded if condition is not None else None))
        print(f"NOTE server rule {name!r}: compares with {compared}", flush=True)
        return [] if text in compared else [f"the server's rule {name!r} compares with {compared}, not {text!r}"]
    return check


def delivered(subjects):
    """A server_setup: mail with each subject delivered to Kim while Outlook isn't running."""
    def setup(server):
        from .o97corpus import DELIVERED, PR_MESSAGE_TO_ME, PR_SUBJECT

        for subject in subjects:
            server.deliver("kim", {**DELIVERED, PR_SUBJECT: subject, PR_MESSAGE_TO_ME: True})
    return setup


def folders_hold(**subjects):
    """A check: the subjects of the mail in each of Kim's folders (by its name), as the server has them."""
    def check(emu, built) -> List[str]:
        from . import exstore
        from .o97corpus import PR_SUBJECT
        from .o97corpus_srv import _server

        store = _server(emu).store(_server(emu).mailboxes[0])
        problems = []
        for folder, wanted in subjects.items():
            held = [m.props.get(PR_SUBJECT) for m in store.special[exstore.SPECIAL.index(folder.replace("_", " "))]
                    .messages if m.props.get(PR_SUBJECT) in DELIVERED_SUBJECTS]
            print(f"NOTE {folder}: {held}", flush=True)
            if sorted(held) != sorted(wanted):
                problems.append(f"{folder} holds {held}, not {list(wanted)}")
        return problems
    return check


DELIVERED_SUBJECTS = (ACCOUNTS_MAIL, "Hello")


def described(*texts: str):
    """A check: the window's description of the rules (o97corpus.describe_rules, read in the machine's code page)
    shows each text."""
    def check(emu, built) -> List[str]:
        lines = [line for rule in built.descriptions or [] for line in rule]
        print(f"NOTE descriptions: {lines}", flush=True)
        return [f"no description line shows {t!r}" for t in texts if not any(t in line for line in lines)]
    return check


def _code_page_cases() -> List[Case]:
    import dataclasses

    from .o97corpus import (CONFLICT_SERVER, DELETE_IT, RULES_WIZARD, Person, RuleSpec, Value, click, expected, people,
                            words)
    from .o97corpus_bc import rule as read_back_rule
    from .o97corpus_r4f import every
    from .o97corpus_srv import TO_DELETED_ITEMS

    def rule(subject: str, name: str, typed: str) -> RuleSpec:
        person = Person("Contacts", typed, f"{name} (E-mail)")
        return RuleSpec([(0xCD, words(subject)), (0xCB, people(person))], [DELETE_IT], name="Words and person")

    def case(label: str, cp: int, subject: str, name: str, typed: str, covers: str) -> Case:
        return Case(f"R7g_CP{cp}_{label}", "Options", covers, [rule(subject, name, typed)], mailbox=False,
                    ansi_code_page=cp if cp != 1252 else None,
                    start=[on_code_page(cp), contact_made(name, "taro@example.com")] + list(RULES_WIZARD))

    latin = ("English Outlook 97 on {}: a rule \"with report in the subject, from Taro Yamada, delete it\", the "
             "contact in Personal Folders' Contacts, picked from the Outlook Address Book")
    on_932 = "English Outlook 97 on Japanese Windows NT 4.0 (ANSI code page 932)"
    note = next(c for c in _newly_reached_cases() if c.name == "R7g_Alert_OpenNote")
    note = dataclasses.replace(
        note, name="R7g_CP932_Alert_OpenNote", start=[on_code_page(932)] + list(note.start or RULES_WIZARD),
        ansi_code_page=932, covers="R7g_Alert_OpenNote on Japanese Windows NT 4.0 (ANSI code page 932): the "
        "message's class is compared with each form's class by _mbsnbicmp (0x10032880), which takes its double-byte "
        "path (0x10053016)")
    japanese_profile = dataclasses.replace(
        case("Profile", 932, "report", YAMADA_EN, "Taro", f"the R7g_CP932_Latin rule in a profile named {PROFILE_JA}, "
             "as a user on Japanese Windows NT 4.0 names it (IProfAdmin::RenameProfile): Outlook's own rules file is "
             "named from the profile name (PR_PROFILE_NAME), made safe for a file name by RULESWIZ.DLL 0x1003EFB0"),
        profile_setup=profile_renamed(PROFILE_JA), check=own_file_named)
    japanese = dataclasses.replace(
        case("Japanese", 932, BUDGET_MEETING, YAMADA_JA, "山田", f"{on_932}: a rule \"with {BUDGET_MEETING} in the "
             f"subject, from {YAMADA_JA}, delete it\", both typed with the input method; the contact in Personal "
             "Folders' Contacts, picked from the Outlook Address Book. The rules file holds the 932 bytes; 予 is "
             "97 5C, a trail byte with the value of a backslash"),
        check=files_hold(BUDGET_MEETING, YAMADA_JA + " (E-mail)"))
    undefined = dataclasses.replace(
        case("Undefined1252", 932, ACCOUNTS_REPORT, YAMADA_JA, "山田", f"{on_932}: a rule \"with {ACCOUNTS_REPORT} in "
             f"the subject, from {YAMADA_JA}, delete it\", typed with the input method. The subject's 932 bytes "
             "(81 75 8C 6F 97 9D 95 F1 8D 90 8F 91 81 76) hold each byte code page 1252 leaves undefined (0x81, "
             "0x8D, 0x8F, 0x90, 0x9D); the rule's description is read in 932"),
        check=every(files_hold(ACCOUNTS_REPORT, YAMADA_JA + " (E-mail)"), described(ACCOUNTS_REPORT, YAMADA_JA)))

    # On an Exchange profile: a rule with Japanese text uploaded to the server, read back from it, and run by the
    # server on mail delivered to the mailbox
    accounts = RuleSpec([(0xCD, words(ACCOUNTS_REPORT))], [DELETE_IT], name=ACCOUNTS)
    local = RuleSpec([(0xCD, words("report"))], [DELETE_IT], name="Report")
    exchange_cases = [
        Case("R7g_CP932_Exchange_Local", "Options", f"{on_932}, with an Exchange mailbox: a rule \"with report in "
             "the subject, delete it\", uploaded with OK (the profile the read-back case starts in)", [local],
             ansi_code_page=932, start=[on_code_page(932)] + list(RULES_WIZARD),
             check=server_rule_holds("Report", "report")),
        Case("R7g_CP932_Exchange_Upload", "Options", f"{on_932}, with an Exchange mailbox: a rule named {ACCOUNTS} "
             f"\"with {ACCOUNTS_REPORT} in the subject, delete it\", typed with the input method and uploaded with "
             "OK. EMSMDB32 connects with code page 932 (EcDoConnect's ulCpid), and the server reads the rule's name "
             "and condition as 932", [accounts], ansi_code_page=932, start=[on_code_page(932)] + list(RULES_WIZARD),
             check=every(server_rule_holds(ACCOUNTS, ACCOUNTS_REPORT), files_hold(ACCOUNTS_REPORT, ACCOUNTS))),
        Case("R7g_CP932_Exchange_ReadBack", "Options", "the profile R7g_CP932_Exchange_Local left and the server "
             f"R7g_CP932_Exchange_Upload left, on code page 932: Server drops the profile's rule and reads {ACCOUNTS} "
             "back from the server, its name and words given by the server in 932", [],
             ansi_code_page=932, start=[on_code_page(932)] + list(RULES_WIZARD) + [click(CONFLICT_SERVER)],
             starts_with="R7g_CP932_Exchange_Local", server_from="R7g_CP932_Exchange_Upload",
             expect=[read_back_rule([(0xCD, Value([], {"value": ACCOUNTS_REPORT}))], [TO_DELETED_ITEMS],
                                    name=ACCOUNTS)],
             check=files_hold(ACCOUNTS_REPORT, ACCOUNTS)),
        Case("R7g_CP932_Exchange_Delivered", "Options", "Outlook started with R7g_CP932_Exchange_Upload's rule on "
             f"code page 932; mail with the subjects {ACCOUNTS_MAIL} and Hello delivered while it wasn't running: "
             f"the server's rule moves the first to Deleted Items, as {ACCOUNTS_REPORT} is in its subject", [],
             ansi_code_page=932, start=[on_code_page(932)] + list(RULES_WIZARD),
             starts_with="R7g_CP932_Exchange_Upload", server_setup=delivered(DELIVERED_SUBJECTS),
             expect=[expected(accounts)],
             check=folders_hold(Inbox=["Hello"], Deleted_Items=[ACCOUNTS_MAIL])),
    ]
    return ([note, japanese_profile,
             case("Latin", 932, "report", YAMADA_EN, "Taro", latin.format(
                 "Japanese Windows NT 4.0 (ANSI code page 932)") + ": the same rule as R7g_CP1252_Latin"),
             japanese, undefined,
             case("Latin", 1252, "report", YAMADA_EN, "Taro", latin.format("US English Windows NT 4.0 (code page "
                                                                          "1252)"))]
            + exchange_cases)


def cases() -> List[Case]:
    import os

    return (_profile_cases() + _newly_reached_cases() + _code_page_cases()
            + (_explorations() if os.environ.get("R7G_EXPLORE") else []))
