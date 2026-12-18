"""Outlook 97 corpus cases from the sixth coverage round, group b (windowsharness.o97corpus): what Outlook 97 and
its Rules Wizard do when the Exchange server is unavailable. The server goes down (exchange.ExchangeServer.stop) when
Outlook starts, while the Rules Wizard window is open, during the upload, between mail arriving and Outlook taking it,
and while a rule's actions run, and comes back (ExchangeServer.start). The Exchange client is the CD's EMSMDB32.DLL.
See out/o97-coverage-round6/targets-b.json for the RULESWIZ.DLL branch sides they aim at."""

from __future__ import annotations

import os
import struct
from typing import List

from . import user32
from .o97corpus import (DELETE_IT, IDOK, RULES_FILE, RULES_WIZARD, SENT_DIRECTLY, Case, RuleSpec, click)

PREFERRED_BASE = 0x10000000  # RULESWIZ.DLL's ImageBase; the addresses below are the file's
# Where note() keeps what it saw for the write-up, one file per case; unset, it only prints
OUT = os.environ.get("R6B_NOTES")

# RULESWIZ.DLL functions whose runs the cases record (o97corpus_r5b.counted)
WATCHED = {
    0x10016A98: "OpenDeferredFolder",  # PR_IPM_DAF_ENTRYID, OpenEntry, GetContentsTable, SetColumns
    0x10016B4B: "OpenDeferredFolderFailed",
    0x10017E08: "DeferredSetUp",
    0x10017E54: "DeferredSetUpFailed",
    0x10041812: "FindMailbox",
    0x1001910E: "StoresTable",
    0x10018F3A: "DefaultStore",
    0x1003A9AF: "UpdateServer",
    0x1003AC57: "UpdateOpenFailed",
    0x10042E2F: "UploadRule",
    0x10042FFF: "ModifyTable",
    0x1002A1A7: "NamedFlagTag",
    0x1002A294: "NamedFlagTagFailed",
    0x1002C76A: "ReadRecipients",
    0x1001A44F: "NewMailNotify",
    0x10017C3C: "TableCallback",
    0x10017B7B: "Rescan",
}


def server_of(emu):
    """The Exchange server, serving or stopped: a stopped one is off the network (rpcrt4.stop_serving), so the
    one stopped() stopped is kept in emu.state."""
    from . import exchange, rpcrt4

    serving = next((s for s in rpcrt4._servers(emu).values() if isinstance(s, exchange.ExchangeServer)), None)
    return serving if serving is not None else emu.state["r6b_server"]


def stopped(emu) -> None:
    """A step: the Exchange server goes down (ExchangeServer.stop): its information store answers nothing, and every
    session context Outlook had on it is gone."""
    server = server_of(emu)
    emu.state["r6b_server"] = server
    server.stop()


def started(emu) -> None:
    """A step: the Exchange server comes back (ExchangeServer.start), with its stores as they were."""
    server_of(emu).start()


UNAVAILABLE = "Microsoft Exchange Server"  # the title of EMSMDB32's dialog when it can't reach the server


def exchange_dialog(*answers):
    """A driver's answer to EMSMDB32's "Your Microsoft Exchange Server is unavailable." dialog (Retry, Work Offline,
    Help), put in emu.answer_first: its text is added to emu.messages and each time it is shown the next answer is
    taken in turn: "Retry", "Work Offline", or a function of the emulator done first, then Retry (the server
    started again, say). With no answer left it is left open."""
    left = list(answers)

    def answer(emu) -> bool:
        ws = user32.windows(emu)
        hwnd = user32.GetActiveWindow(emu)
        if hwnd not in ws or ws[hwnd].text != UNAVAILABLE.encode() or not left:
            return False
        buttons = {ws[c].text.decode("cp1252").replace("&", ""): c for c in ws[hwnd].children
                   if ws[c].cls.name.upper() == "BUTTON"}
        if "Retry" not in buttons:
            return False
        texts = [ws[c].text.decode("cp1252") for c in ws[hwnd].children
                 if ws[c].cls.name.upper() == "STATIC" and ws[c].visible and ws[c].text]
        emu.messages.append(" ".join(texts))
        choice = left.pop(0)
        if callable(choice):
            choice(emu)
            choice = "Retry"
        w, h = ws[buttons[choice]].client_size
        user32.click(emu, buttons[choice], w // 2, h // 2)
        return True
    return answer


def answering(*answers):
    """A profile_setup: EMSMDB32's unavailable dialog answered with `answers` (exchange_dialog)."""
    def setup(emu):
        emu.answer_first = list(emu.answer_first) + [exchange_dialog(*answers)]
    return setup


def stop_at(address: int, then=None):
    """A step (or a profile_setup, before RULESWIZ.DLL is loaded): the server goes down the first time RULESWIZ.DLL
    reaches `address` (the file's address), as if it went down at that moment; `then(emu)` is done after."""
    def watch(emu, module):
        fired = []

        def hit(emu):
            if not fired:
                fired.append(True)
                emu.state.setdefault("r6b_stops", []).append(address)
                stopped(emu)
                if then is not None:
                    then(emu)
        emu.watch(address + module.base - PREFERRED_BASE, hit)

    def step(emu):
        module = emu.module_named("RULESWIZ.DLL")
        if module is not None:
            watch(emu, module)
            return
        load = emu.load_module

        def load_module(path, names, data_only=False):
            base = load(path, names, data_only)
            if not data_only and "RULESWIZ" in (n.upper() for n in names):
                watch(emu, emu.module(base))
            return base
        emu.load_module = load_module
    return step


def on_ruleswiz(fn):
    """A step (or a profile_setup, before RULESWIZ.DLL is loaded): fn(emu, delta) once RULESWIZ.DLL is loaded, with
    delta its load address less PREFERRED_BASE."""
    def step(emu):
        module = emu.module_named("RULESWIZ.DLL")
        if module is not None:
            fn(emu, module.base - PREFERRED_BASE)
            return
        load = emu.load_module

        def load_module(path, names, data_only=False):
            base = load(path, names, data_only)
            if not data_only and "RULESWIZ" in (n.upper() for n in names):
                fn(emu, emu.module(base).base - PREFERRED_BASE)
            return base
        emu.load_module = load_module
    return step


def eax_at(names):
    """A step: each time RULESWIZ.DLL reaches one of the addresses in `names` (just after a call), its name and EAX
    (the call's result) are added to emu.state["r6b_eax"]."""
    def fn(emu, delta):
        from unicorn.x86_const import UC_X86_REG_EAX

        for address, name in names.items():
            emu.watch(address + delta, lambda emu, name=name: emu.state.setdefault("r6b_eax", []).append(
                (name, emu.uc.reg_read(UC_X86_REG_EAX))))
    return on_ruleswiz(fn)


def all_of(*steps):
    """A step (or a profile_setup): each of `steps` in turn."""
    def step(emu):
        for s in steps:
            s(emu)
    return step


def windows_now(emu) -> List[str]:
    """Each visible top-level window: its class, title and visible titled children."""
    ws = user32.windows(emu)
    out = []
    for h, w in ws.items():
        if w.parent or not w.visible:
            continue
        kids = [ws[c].text.decode("cp1252", "replace") for c in w.children if ws[c].visible and ws[c].text]
        out.append(f"{w.cls.name}:{w.text.decode('cp1252', 'replace')!r} {kids}")
    return out


def note(key: str, names=()):
    """A step and a check: what Outlook shows and what the server and the rules file hold, printed and, when
    R6B_NOTES is set, written to R6B_NOTES/key.txt."""
    def check(emu, built=None) -> List[str]:
        from . import rpcrt4

        lines = [f"messages {list(emu.messages)}"]
        lines += [f"window {w}" for w in windows_now(emu)]
        unavailable = sum(1 for e in emu.events if e and e[0] == "RpcUnavailable")
        lines.append(f"rpc unavailable {unavailable}")
        from .o97corpus_run import NEW_MESSAGES, RULES_IN_ERROR, _list_rows, _top

        for title in (RULES_IN_ERROR, NEW_MESSAGES):
            win = _top(emu, title)
            if win is not None:
                lines.append(f"{title}: visible {win.visible} rows {_list_rows(emu, win)}")
        from . import exstore

        server = server_of(emu)
        inbox = server.store(server.mailboxes[0]).special[exstore.SPECIAL.index("Inbox")]
        rows = [r for r in inbox.rules if str(r.get(exstore.PR_RULE_PROVIDER, "")).lower() == "ruleorganizer"]
        lines.append(f"server rules {len(rows)} serving {server in rpcrt4._servers(emu).values()}")
        data = emu.files.get(RULES_FILE.upper())
        lines.append(f"rules file {len(data) if data is not None else None}")
        if data is not None:
            from .o97corpus_srv import _rule_fields

            lines.append(f"header {struct.unpack_from('<8I', data, 4)}")
            for name in names:
                try:
                    lines.append(f"rule {name!r} enabled/error/server {_rule_fields(data, name)}")
                except ValueError:
                    lines.append(f"rule {name!r} not in the file")
        from .o97corpus_run import keywords, where
        from .o97corpus_ui import _deferred

        for subject, m in emu.state.get("arrived", {}).items():
            lines.append(f"mail {subject!r} in {where(server, m)!r} categories {keywords(server, m)}")
        lines.append(f"deferred action messages {len(_deferred(server))}")
        lines.append(f"eax {[(n, hex(v)) for n, v in emu.state.get('r6b_eax', [])][:60]}")
        lines.append(f"stops {[hex(a) for a in emu.state.get('r6b_stops', [])]}")
        seen = emu.state.get("r5b", [])
        lines.append(f"watched {[(n, seen.count(n)) for n in dict.fromkeys(seen)]}")
        if OUT:
            os.makedirs(OUT, exist_ok=True)
        with open(os.path.join(OUT, key + ".txt") if OUT else os.devnull, "a") as f:
            f.write("\n".join(lines) + "\n----\n")
        print(f"NOTE {key}: " + " | ".join(lines), flush=True)
        return []
    return check


SETUP_CALLS = {0x10016AF3: "DAF GetProps", 0x10016B17: "DAF OpenEntry", 0x10016B2E: "DAF GetContentsTable",
               0x10016B45: "DAF SetColumns", 0x10017E4B: "DAF open result", 0x10041899: "stores table",
               0x100418D7: "OpenMsgStore", 0x1000FAD8: "Install FindMailbox"}


def reconnected():
    """A step: the user waits until EMSMDB32 has a session on the server again."""
    from . import outlook97

    return outlook97.until(lambda emu: bool(server_of(emu).all_sessions()), "EMSMDB32 connected again")


UPLOAD_CALLS = {0x10042E4C: "upload rule result", 0x1002A240: "GetObject", 0x1002A258: "GetIDsFromNames",
                0x1002C797: "GetRecipientTable", 0x1002C7AB: "SetColumns", 0x1002C7C2: "QueryRows"}


def open_alert(emu) -> None:
    """A step: in New Messages of Interest, a click on its first row and on Open (IDOK)."""
    from . import listview
    from .o97corpus_run import NEW_MESSAGES, _top

    win = _top(emu, NEW_MESSAGES)
    ws = user32.windows(emu)

    def find(h, test):
        for c in ws[h].children:
            if test(ws[c]):
                return ws[c]
            found = find(c, test)
            if found is not None:
                return found
        return None
    rows = find(win.hwnd, lambda w: w.cls.name.upper() == "SYSLISTVIEW32")
    left, top, right, bottom = listview.item_rect(emu, rows, 0)
    user32.click(emu, rows.hwnd, (left + right) // 2, (top + bottom) // 2)
    button = find(win.hwnd, lambda w: w.cls.name.upper() == "BUTTON" and w.menu == IDOK)
    w, h = button.client_size
    user32.click(emu, button.hwnd, w // 2, h // 2)


def until_stopped():
    from . import outlook97

    return outlook97.until(lambda emu: bool(emu.state.get("r6b_stops")), "the server stopped")


def rows_now(title: str, rows):
    """A check: Outlook's window `title` is visible with these rows once the case is done."""
    def check(emu, built) -> List[str]:
        from .o97corpus_run import _list_rows, _top

        win = _top(emu, title)
        if win is None or not win.visible:
            return [f"{title!r} isn't visible"]
        got = _list_rows(emu, win)
        return [] if got == rows else [f"{title!r} has rows {got}, not {rows}"]
    return check


def server_rules_are(count: int):
    """A check: Kim's Inbox has this many RuleOrganizer server rules once the case is done."""
    def check(emu, built) -> List[str]:
        from . import exstore

        server = server_of(emu)
        inbox = server.store(server.mailboxes[0]).special[exstore.SPECIAL.index("Inbox")]
        found = [r for r in inbox.rules if str(r.get(exstore.PR_RULE_PROVIDER, "")).lower() == "ruleorganizer"]
        return [] if len(found) == count else [f"the server has {len(found)} RuleOrganizer rules, not {count}"]
    return check


def deferred_left(count: int):
    """A check: Kim's Deferred Action Folder holds this many messages once the case is done."""
    def check(emu, built) -> List[str]:
        from .o97corpus_ui import _deferred

        left = len(_deferred(server_of(emu)))
        return [] if left == count else [f"{left} deferred action messages are left, not {count}"]
    return check


def ran(*names: str, absent=()):
    """A check: each of `names` (WATCHED) ran, and none of `absent`."""
    def check(emu, built) -> List[str]:
        seen = emu.state.get("r5b", [])
        return ([f"{n} didn't run" for n in names if n not in seen]
                + [f"{n} ran" for n in absent if n in seen])
    return check


def stops_were(*addresses: int):
    """A check: the server was stopped by stop_at at these addresses."""
    def check(emu, built) -> List[str]:
        got = emu.state.get("r6b_stops", [])
        return [] if got == list(addresses) else [f"the server stopped at {[hex(a) for a in got]}"]
    return check


def eax_was(name: str, value: int):
    """A check: the call eax_at named `name` returned `value` (its first time)."""
    def check(emu, built) -> List[str]:
        got = [v for n, v in emu.state.get("r6b_eax", []) if n == name]
        return [] if got[:1] == [value] else [f"{name} returned {[hex(v) for v in got]}, not {value:#x}"]
    return check


def no_window(title: str):
    """A check: Outlook's top-level window `title` isn't visible."""
    def check(emu, built) -> List[str]:
        from .o97corpus_run import _top

        win = _top(emu, title)
        return [f"{title!r} is visible"] if win is not None and win.visible else []
    return check


NO_SPACE = ("There is not enough space on the Microsoft Exchange Server to store all of your rules. The rules that "
            "failed to upload have been deactivated.")
EXCHANGE_UNAVAILABLE = ("Your Microsoft Exchange Server is unavailable. You can retry connecting to the server using "
                        "the network, or work offline and connect using dial-up networking. Network problems are "
                        "preventing connection to the Microsoft Exchange Server computer. Contact your system "
                        "administrator if this condition persists.")
NO_LONGER_AVAILABLE = "That message is no longer available; it may have been deleted."
CLIENT_ONLY = "is a client-only rule"
NOT_SET = ("A value in the Rule Description box has not been set. To set a value, click underlined words at the "
           "bottom of the Rules Wizard.")


def cases() -> List[Case]:
    from .o97corpus import BOB, MAILBOX_PATH, expected, flag_listed, folder, message, people, settled, words
    from .o97corpus_bc import messages_shown
    from .o97corpus_r3a import rules_file
    from .o97corpus_r4x import arrive_named, without_search_keys
    from .o97corpus_r5b import counted
    from .o97corpus_run import (BUDGET, BUSINESS, NEW_MESSAGES, RULES_IN_ERROR, after_ok, arrive, click_main_window,
                                every, mail_is, remember)
    from .o97corpus_srv import kept_file, keep_file
    from .o97corpus_ui import delivered, no_messages

    first = RuleSpec([SENT_DIRECTLY], [DELETE_IT], name="First")
    alert = RuleSpec([(0xCD, words("Alert"))], [(0x130, message("New alert"))], name="Alert")
    alert_budget = RuleSpec([BUDGET], [(0x130, message("New budget mail"))], name="Alert")
    flagged = RuleSpec([(0xD0, flag_listed(3, "Follow up"))], [DELETE_IT], name="Flagged")
    move = RuleSpec([BUDGET], [(0x12C, folder(MAILBOX_PATH + ["Projects"]))], name="To Projects")
    both = RuleSpec([(0xCD, words("Alert"))], [(0x12C, folder(MAILBOX_PATH + ["Projects"])),
                                               (0x130, message("New alert"))], name="Alert and move")
    two_exceptions = RuleSpec([SENT_DIRECTLY], [DELETE_IT], [(0x1F9, words("report")), (0x1FA, words("draft"))],
                              name="Two exceptions")
    from_and_to = RuleSpec([(0xCB, people(BOB)), (0xCC, people(BOB))], [BUSINESS], name="Bob to Bob")
    off = {"enabled": False}
    return [
        # ----- the server down when Outlook starts
        Case("R6B_Start_WorkOffline", "Options", "Upload_TwoExceptions' world (its rule uploaded), with the Exchange "
             "server down when Outlook starts: EMSMDB32 says \"Your Microsoft Exchange Server is unavailable...\" "
             "and the user clicks Work Offline. Outlook opens on Personal Folders. The Rules Wizard finds no mailbox "
             "(it opens each store in the stores table and none answers), so it sets up no deferred action handling "
             "and reads nothing from the server; the window opens with no question and no message",
             [], [note("R6B_Start_WorkOffline")], starts_with="Upload_TwoExceptions", expect=[expected(two_exceptions)],
             profile_setup=all_of(counted(WATCHED), stopped, answering("Work Offline")),
             own_header={"serverUpdateMode": 2, "serverRulesOutOfDate": False},
             check=every(messages_shown(EXCHANGE_UNAVAILABLE), ran("FindMailbox", absent=("DeferredSetUp",)),
                         note("R6B_Start_WorkOffline"))),
        Case("R6B_Start_WorkOffline_ServerBack", "Options", "As R6B_Start_WorkOffline; then the server comes back, "
             "and a new rule is made and OK clicked: the Rules Wizard still finds no mailbox (it keeps the answer "
             "from start-up), so nothing is uploaded and no message is shown; opening the window again doesn't "
             "upload either. Only starting Outlook again reaches the server",
             [first], [click(IDOK)] + RULES_WIZARD, start=[started] + RULES_WIZARD, starts_with="Upload_TwoExceptions",
             expect=[expected(first), expected(two_exceptions)],
             profile_setup=all_of(counted(WATCHED), stopped, answering("Work Offline")),
             own_header={"serverUpdateMode": 2, "serverRulesOutOfDate": True},
             check=every(messages_shown(EXCHANGE_UNAVAILABLE), ran("UpdateServer", "UpdateOpenFailed"),
                         server_rules_are(1), note("R6B_Start_WorkOffline_ServerBack", ("First", "Two exceptions")))),
        Case("R6B_Start_Retry", "Options", "Upload_TwoExceptions' world, with the server down when Outlook starts: "
             "Retry while it is still down shows the dialog again; the server comes back and Retry connects, and "
             "Outlook starts as usual (the deferred action folder is set up, the window opens with nothing to ask)",
             [], [note("R6B_Start_Retry")], starts_with="Upload_TwoExceptions", expect=[expected(two_exceptions)],
             profile_setup=all_of(counted(WATCHED), stopped, answering("Retry", started)),
             check=every(messages_shown(EXCHANGE_UNAVAILABLE, EXCHANGE_UNAVAILABLE), ran("DeferredSetUp"),
                         server_rules_are(1), note("R6B_Start_Retry"))),
        Case("R6B_Start_DownAtDeferredSetUp", "Options", "Upload_TwoExceptions' world; Outlook logs on, and the "
             "server goes down as the Rules Wizard sets up its deferred action handling: EMSMDB32 defers its errors, "
             "so GetProps(PR_IPM_DAF_ENTRYID), OpenEntry, GetContentsTable and SetColumns all succeed and the set-up "
             "succeeds. The server comes back, EMSMDB32 connects again, and the window opens as usual",
             [], [], start=[note("R6B_Start_DownAtDeferredSetUp"), started, reconnected()] + RULES_WIZARD,
             starts_with="Upload_TwoExceptions", expect=[expected(two_exceptions)],
             profile_setup=all_of(counted(WATCHED), eax_at(SETUP_CALLS), stop_at(0x10017E08)),
             check=every(stops_were(0x10017E08), ran("DeferredSetUp", absent=("DeferredSetUpFailed",
                                                                               "OpenDeferredFolderFailed")),
                         eax_was("DAF GetProps", 0), eax_was("DAF OpenEntry", 0), eax_was("DAF GetContentsTable", 0),
                         eax_was("DAF SetColumns", 0), eax_was("DAF open result", 0), server_rules_are(1),
                         note("R6B_Start_DownAtDeferredSetUp"))),
        # ----- the server down while the Rules Wizard window is open
        Case("R6B_Ok_ServerDown", "Options", "\"sent directly to me, delete it\" made; the server goes down; OK "
             "saves the rules, and the upload's open of the mailbox fails without a message: the file has "
             "ServerRulesOutOfDate 1 and the rule ServerRule 0. The server comes back, and Tools > Rules Wizard "
             "uploads the rule as the window opens", [first],
             [counted(WATCHED), stopped, click(IDOK), keep_file("r6b_after_ok"), started] + RULES_WIZARD,
             own_header={"serverUpdateMode": 2, "serverRulesOutOfDate": True},
             check=every(no_messages, kept_file("r6b_after_ok", 1, "First", 1, 0), ran("UpdateOpenFailed"),
                         server_rules_are(1), note("R6B_Ok_ServerDown", ("First",)))),
        Case("R6B_Upload_ServerGoesDown", "Options", "\"sent directly to me, delete it\" and the client-only "
             "\"with Alert in the subject, notify me\" made; OK uploads, and the server goes down as the first "
             "rule is uploaded: each ModifyTable fails, Outlook says the server has no space for the rules, turns "
             "off the rule the server would have run by itself, keeps the client-only one, and clears "
             "ServerRulesOutOfDate. The server comes back; the window opened again uploads nothing",
             [first, alert], [counted(WATCHED), stop_at(0x10042E2F), click(IDOK), started] + RULES_WIZARD,
             expect=[expected(alert), {**expected(first), **off}],
             own_header={"serverUpdateMode": 2, "serverRulesOutOfDate": False},
             check=every(messages_shown(CLIENT_ONLY, NO_SPACE), stops_were(0x10042E2F), server_rules_are(0),
                         note("R6B_Upload_ServerGoesDown", ("First", "Alert")))),
        Case("R6B_Upload_DownAtNamedProperty", "Options", "\"flagged for Follow up, delete it\" made; OK uploads, and "
             "the server goes down as the flag's named property (PidLidFlagRequest) is looked up: "
             "GetIDsFromNames fails with MAPI_E_NETWORK_ERROR and no tag array, so the lookup gives its fallback; "
             "the rule's ModifyTable fails, Outlook says the server has no space, and the rule is off",
             [flagged], [counted(WATCHED), eax_at(UPLOAD_CALLS), stop_at(0x1002A1A7), click(IDOK), started]
             + RULES_WIZARD, expect=[{**expected(flagged), **off}],
             own_header={"serverUpdateMode": 2, "serverRulesOutOfDate": False},
             check=every(messages_shown(NO_SPACE), eax_was("GetIDsFromNames", 0x80040115),
                         ran("NamedFlagTagFailed"), server_rules_are(0), note("R6B_Upload_DownAtNamedProperty",
                                                                             ("Flagged",)))),
        # ----- the server down between mail arriving and Outlook taking it
        Case("R6B_DAM_LostInOutage", "Options", "the client-only \"with Alert in the subject, notify me using New "
             "alert\" uploaded with OK; Alert mail arrives and the server leaves a deferred action message, then "
             "goes down before Outlook has fetched the notification. The server comes back; EMSMDB32 connects "
             "again and reloads the deferred action table (TABLE_RELOAD), and the Rules Wizard reads it again and "
             "deletes its own deferred action message without running the rule: no New Messages of Interest",
             [alert], after_ok(counted(WATCHED), arrive("Alert one", settle=False,
                                                       then=lambda server, m: stopped(server.emu)),
                               started, reconnected()),
             check=every(ran("TableCallback", "Rescan"), deferred_left(0), no_window(NEW_MESSAGES),
                         mail_is(Alert_one={"folder": "Inbox"}), note("R6B_DAM_LostInOutage"))),
        Case("R6B_Alert_OpenWhileDown", "Options", "\"with Budget in the subject, notify me using New budget "
             "mail\", Update server Manually, OK; Budget mail arrives and New Messages of Interest lists it; the "
             "server goes down, and the row is opened: \"That message is no longer available; it may have been "
             "deleted.\"", [alert_budget],
             after_ok(arrive("Budget review"), settled(), stopped, open_alert, started, click_main_window,
                      manually=True),
             check=every(messages_shown(NO_LONGER_AVAILABLE),
                         rows_now(NEW_MESSAGES, [["Bob Jones", "Budget review"]]), note("R6B_Alert_OpenWhileDown"))),
        Case("R6B_Move_DownAtAction", "Options", "\"with Budget in the subject, move it to Projects\", Update "
             "server Manually, OK; Budget mail arrives, and the server goes down as the rule's actions start: the "
             "move fails and Rules in Error lists the rule", [move],
             after_ok(counted(WATCHED), stop_at(0x100127F2), arrive("Budget review", settle=False), until_stopped(),
                      remember, started, reconnected(), click_main_window, manually=True),
             # Outlook turns the rule off in memory (the export has it off) but doesn't save its own copy
             expect=[{**expected(move), **off}], expect_own=[expected(move)],
             own_header={"serverUpdateMode": 1, "serverRulesOutOfDate": True},
             check=every(stops_were(0x100127F2), mail_is(Budget_review={"folder": "Inbox"}),
                         rows_now(RULES_IN_ERROR, [["To Projects", "Cannot move to the 'Projects' folder."]]),
                         note("R6B_Move_DownAtAction", ("To Projects",)))),
        Case("R6B_DAM_DownAtRow", "Options", "Y_Run_AlertAndMove_Upload's world (\"with Alert in the subject, notify "
             "me using New alert and move it to Projects\", uploaded as OP_DEFER_ACTION) with an Alert mail delivered "
             "while Outlook isn't running; Outlook logs on, and the server goes down as the Rules Wizard starts on "
             "the deferred action message: opening its PR_CLIENT_ACTIONS fails and the message is left on the "
             "server. With the server still down, the Rules Wizard window can't find the Projects folder, and OK "
             "says \"A value in the Rule Description box has not been set...\" and stays open",
             [], [note("R6B_DAM_DownAtRow")], starts_with="Y_Run_AlertAndMove_Upload",
             server_setup=delivered(subject="Alert one"), profile_setup=stop_at(0x10017942),
             # the window, finding the folder's store gone, turns the rule off and empties the folder (as
             # o97corpus_ui's folder_gone_in_window); OK refuses, so Outlook's own copy is as it started
              expect=[expected(both) | {"enabled": False, "values": {
                 k: v | ({"folderName": ""} if "folderName" in v else {})
                 for k, v in expected(both)["values"].items()}}],
             expect_own=[expected(both)],
             check=every(messages_shown(NOT_SET), stops_were(0x10017942), deferred_left(1),
                         note("R6B_DAM_DownAtRow", ("Alert and move",)))),
        # ----- "from" by display name (a file whose people have no PR_SEARCH_KEY, as R4x_Run_NoSearchKey)
        Case("R6B_Run_FromName_NoMatch", "Options", "Outlook started with R4x_FromAndTo's own copy, each address's "
             "PR_SEARCH_KEY retagged PR_RECORD_KEY; mail from Zoë to Bob and Kim arrives: \"from\" compares "
             "PR_SENDER_NAME with Bob's display name (FL_SUBSTRING | FL_IGNORECASE | FL_LOOSE), which isn't in it, so "
             "the mail gets no category", [], after_ok(arrive("From Zoe", sender="zoe", to=("bob", "kim"))),
             starts_with="R4x_FromAndTo", server_from="", profile_setup=rules_file(without_search_keys),
             expect=[expected(from_and_to)], check=mail_is(From_Zoe={"categories": None})),
        Case("R6B_Run_FromName_NoSenderName", "Options", "As R6B_Run_FromName_NoMatch, with mail from Bob whose "
             "PR_SENDER_NAME is missing: \"from\" finds no sender name and doesn't match, so the mail gets no "
             "category", [], after_ok(arrive_named("No name", None)),
             starts_with="R4x_FromAndTo", server_from="", profile_setup=rules_file(without_search_keys),
             expect=[expected(from_and_to)], check=mail_is(No_name={"categories": None})),
    ]
