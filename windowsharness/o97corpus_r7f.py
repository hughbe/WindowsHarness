"""Outlook 97 corpus cases from the seventh coverage round, group f: starting Outlook again, two clients editing
rules at once (Outlook, a second Outlook, and the Exchange client), and an unexplained server-down result
(windowsharness.o97corpus)."""

from __future__ import annotations

from typing import Callable, List

from . import user32
from .o97corpus import ALT, Case, click, keys

EXPLORER_CLASS = "RCTRL_RENWND32"  # Outlook 97's explorer window
DOWN, ENTER = 0x28, 0x0D


def explorers(emu) -> List[int]:
    """Outlook's explorer windows (top-level, visible), in the order they were made."""
    ws = user32.windows(emu)
    return sorted(h for h, w in ws.items() if not w.parent and w.visible and w.cls.name == EXPLORER_CLASS)


def activate_explorer(index: int):
    """A step: a click near the top of explorer `index`'s client area (explorers()), which activates it."""
    def step(emu):
        hwnd = explorers(emu)[index]
        w, h = user32.windows(emu)[hwnd].client_size
        user32.click(emu, hwnd, w // 2, 4)
    return step


def right_click_shortcut(index: int):
    """A step: the right mouse button clicked on shortcut `index` of the Outlook Bar (the explorer's ShortcutBar
    list view), which shows Outlook's shortcut menu (a command bar popup: Open Folder, Open in New Window, Find
    Items..., Remove from Outlook Bar, Rename Shortcut, Properties)."""
    def step(emu):
        from . import listview

        ws = user32.windows(emu)
        bar = next(h for h, w in ws.items() if w.cls.name.upper() == "SYSLISTVIEW32" and w.visible
                   and ws[w.parent].text == b"FIScrollWnd")
        left, top, right, bottom = listview.item_rect(emu, ws[bar], index)
        x, y = (left + right) // 2, (top + bottom) // 2
        ox, oy = user32._screen_origin(emu, bar)
        emu.state["cursor"] = (ox + x, oy + y)
        where = (y << 16) | x
        user32._state(emu)["queue"].extend([(bar, 0x0200, 0, where), (bar, 0x0204, 0x2, where),
                                            (bar, 0x0205, 0, where)])
    return step


def new_window() -> List[Callable]:
    """Steps: Open in New Window on the Outlook Bar's first shortcut's context menu (Inbox), which opens a second
    explorer window on it."""
    return [right_click_shortcut(0), keys(DOWN), keys(DOWN), keys(ENTER)]


# ----- an earlier run of Outlook on the same machine ----------------------------------------------------------------

EXIT = [keys(ALT), keys(ord("F")), keys(ord("X"))]  # File, Exit


def exit_all(emu) -> None:
    """A step: File > Exit in each explorer window left open. (Exit in one of two explorers closed only that one.)"""
    if explorers(emu):
        getattr(emu.on_idle, "steps", [])[0:0] = EXIT + [exit_all]


# RULESWIZ.DLL addresses the restart cases record (o97corpus_r5b.counted)
RESTART_WATCHED = {
    0x1000B6F7: "Install",
    0x1000FAD3: "InstallFindMailbox",  # Install's call of the mailbox lookup
    0x10041812: "FindMailbox",  # the mailbox lookup, which answers from its cache once it has looked
    0x10041863: "FindMailboxLookup",  # the cache is empty: the stores table is read and each store opened
    0x1004191E: "FindMailboxNone",  # no store is the mailbox: "none" is cached
    0x10041935: "FindMailboxFound",  # the mailbox is cached
    0x10001950: "CacheCleared",  # the last extension object released: the cache is emptied (0x10001911)
    0x10017E08: "DeferredSetUp",
    0x1003A9AF: "UpdateServer",
    0x1003AC57: "UpdateOpenFailed",
    0x10042E2F: "UploadRule",
}


def first_run(*steps, before: Callable = None, key: str = "r7f_first"):
    """A profile_setup: before the case's Outlook starts, Outlook runs once on the same machine and ends: a new
    emulator made as the case's was (the same programs installed, the same Exchange server on the network), given
    the machine's files and registry (outlook97.start_on), `before(emu)` done to it, `steps`, then File > Exit. What
    that run left (its files and registry, the profile's rules file among them) then becomes the case's machine, a
    minute later, so the case's Outlook is Outlook started again. The server keeps its state. What the first run
    showed and the rules file it left are kept in the case's emu.state[key]."""
    def setup(emu) -> None:
        from . import clock, exchange, outlook97, rpcrt4
        from .o97corpus import ANSWERS, RULES_FILE
        from .o97corpus_r6b import server_of

        server = server_of(emu)
        first = outlook97.emulator(profile=None, real_mapi=True)
        outlook97.install_exchange_client(first)
        outlook97.install_rules_wizard(first)
        outlook97.install_custom_action(first, "AdContac.DLL", "ADCONTAC.REG", "D:\\WINNT\\SYSTEM32")
        exchange.install(first, server)
        outlook97.start_on(first, outlook97.machine(emu))
        clock.advance_to(first, clock.now(emu))
        first.message_answers = dict(ANSWERS)
        try:
            if before is not None:
                before(first)
            left = outlook97.drive(first, list(steps) + [exit_all])
            stopped = outlook97.start(first)
            if stopped.kind != "exit" or [s for s in left if s is not exit_all]:
                from .o97corpus_r6b import windows_now
                raise RuntimeError(f"the first run didn't end: {stopped}, {len(left)} steps left, {first.messages}, "
                                   f"{windows_now(first)}")
        finally:
            serving = server in rpcrt4._servers(first).values()
            server.emu = emu
        own = first.files.get(RULES_FILE.upper())
        emu.state[key] = {"messages": list(first.messages), "own": bytes(own) if own is not None else None,
                          "seen": list(first.state.get("r5b", [])), "serving": serving,
                          "eax": list(first.state.get("r6b_eax", []))}
        outlook97.start_on(emu, outlook97.machine(first))
        clock.advance_to(emu, clock.now(first) + 60 * 1_000_000)
    return setup


def server_rule_count(emu) -> int:
    """How many RuleOrganizer rules Kim's Inbox holds."""
    from . import exstore
    from .o97corpus_r6b import server_of

    server = server_of(emu)
    inbox = server.store(server.mailboxes[0]).special[exstore.SPECIAL.index("Inbox")]
    return sum(1 for r in inbox.rules if str(r.get(exstore.PR_RULE_PROVIDER, "")).lower() == "ruleorganizer")


def server_rules_now(key: str):
    """A step: the number of RuleOrganizer rules in Kim's Inbox now, kept in emu.state[key]."""
    def step(emu):
        emu.state[key] = server_rule_count(emu)
    return step


def dialog_texts(key: str):
    """A step: the visible static texts of the active window (a dialog), kept in emu.state[key]."""
    def step(emu):
        ws = user32.windows(emu)
        hwnd = user32.GetActiveWindow(emu)
        emu.state[key] = [ws[c].text.decode("cp1252") for c in ws.get(hwnd).children
                          if ws[c].cls.name.upper() == "STATIC" and ws[c].visible and ws[c].text] if hwnd in ws else []
    return step


def state_is(key: str, value):
    """A check: emu.state[key] is `value`."""
    def check(emu, built) -> List[str]:
        got = emu.state.get(key)
        return [] if got == value else [f"{key} is {got!r}, not {value!r}"]
    return check


def first_run_was(messages=(), seen=(), not_seen=(), out_of_date=None, rules=(), key: str = "r7f_first"):
    """A check on what first_run kept: these message pieces shown, in order; these RESTART_WATCHED names run in
    this order (a subsequence) and those not run; the rules file it left with ServerRulesOutOfDate `out_of_date`
    and each (name, Enabled, ServerRule) in `rules`."""
    def check(emu, built) -> List[str]:
        import struct
        from .o97corpus_srv import _rule_fields

        first = emu.state.get(key)
        if first is None:
            return ["Outlook didn't run first"]
        problems = []
        at = 0
        for text in messages:
            found = next((i for i in range(at, len(first["messages"])) if text in first["messages"][i]), None)
            if found is None:
                problems.append(f"the first run didn't show {text!r} (it showed {first['messages']})")
            else:
                at = found + 1
        it = iter(first["seen"])
        if not all(name in it for name in seen):
            problems.append(f"the first run ran {first['seen']}, not {list(seen)} in that order")
        problems += [f"the first run ran {n}" for n in not_seen if n in first["seen"]]
        data = first["own"]
        if out_of_date is not None:
            if data is None:
                return problems + ["the first run left no rules file"]
            header = struct.unpack_from("<8I", data, 4)
            if header[4] != out_of_date:
                problems.append(f"the first run left ServerRulesOutOfDate {header[4]}")
        for name, enabled, server in rules:
            got = _rule_fields(data, name)
            if (got[0], got[2]) != (enabled, server):
                problems.append(f"the first run left {name!r} with Enabled, ServerRule {(got[0], got[2])}")
        return problems
    return check


def ran_in_order(*names: str, absent=()):
    """A check: these RESTART_WATCHED names ran in this case's Outlook, in this order (a subsequence), and none of
    `absent`."""
    def check(emu, built) -> List[str]:
        seen = emu.state.get("r5b", [])
        it = iter(seen)
        problems = [] if all(n in it for n in names) else [f"Outlook ran {seen}, not {list(names)} in that order"]
        return problems + [f"{n} ran" for n in absent if n in seen]
    return check


CONFLICT_TEXT = ("Rules created in this profile conflict with rules on the Microsoft Exchange Server. Only one set "
                 "of rules can be saved.  Which rules do you want to save?")


def _restart_cases() -> List[Case]:
    """Outlook started again after a run that worked offline (tasks: the restart after Work Offline, and the Rules
    Wizard's mailbox cache across it)."""
    from .o97corpus import (DELETE_IT, IDOK, RULES_WIZARD, SENT_DIRECTLY, CONFLICT_CLIENT, CONFLICT_SERVER, RuleSpec,
                            expected, rule_steps, words)
    from .o97corpus_r5b import counted
    from .o97corpus_r6b import EXCHANGE_UNAVAILABLE, all_of, answering, server_rules_are, started, stopped
    from .o97corpus_run import every

    first = RuleSpec([SENT_DIRECTLY], [DELETE_IT], name="First")
    two_exceptions = RuleSpec([SENT_DIRECTLY], [DELETE_IT], [(0x1F9, words("report")), (0x1FA, words("draft"))],
                              name="Two exceptions")
    # The first run: the server is down as Outlook starts, and the user clicks Work Offline; the server comes back;
    # a second explorer (Open in New Window), then in the first, a rule made and OK; then File > Exit
    offline = first_run(*([started] + new_window() + [activate_explorer(0)] + RULES_WIZARD + rule_steps(first)
                          + [click(IDOK)]),
                        before=all_of(counted(RESTART_WATCHED), stopped, answering("Work Offline")))
    first_was = first_run_was(
        messages=[EXCHANGE_UNAVAILABLE[:40]],
        seen=["InstallFindMailbox", "FindMailboxLookup", "FindMailboxNone", "FindMailbox", "UpdateServer",
              "FindMailbox", "UpdateOpenFailed", "CacheCleared"],
        not_seen=["FindMailboxFound", "UploadRule", "DeferredSetUp"], out_of_date=1,
        rules=[("First", 1, 0), ("Two exceptions", 1, 1)])
    restart = dict(starts_with="Upload_TwoExceptions", profile_setup=all_of(offline, counted(RESTART_WATCHED)))
    return [
        Case("R7F_Restart_AfterWorkOffline_Client", "Options", "Upload_TwoExceptions' world. Outlook runs once with "
             "the server down at start-up and Work Offline clicked: the Rules Wizard caches \"no mailbox\"; the server "
             "comes back; a second explorer is opened (the Rules Wizard doesn't look the mailbox up for it); \"sent "
             "directly to me, delete it\" is made and OK'd, and the upload fails without a message "
             "(ServerRulesOutOfDate 1); File > Exit empties the cache as the last extension object goes. Outlook is "
             "started again: Install looks the mailbox up afresh and finds it, but nothing is uploaded as it starts "
             "(the server still has one rule). Tools > Rules Wizard shows the conflict dialog, as the file's Timestamp "
             "is the offline save's, not the server's. Client uploads both rules from the window's start-up "
             "(0x100382B3), which clears ServerRulesOutOfDate in memory, so the start-up's out-of-date upload "
             "(0x10038886) doesn't run; the server has two rules. OK with nothing changed writes no file (Outlook bugs "
             "§15), so the file keeps ServerRulesOutOfDate 1", [], [],
             start=[server_rules_now("r7f_at_start")] + RULES_WIZARD + [dialog_texts("r7f_dialog"),
                                                                        click(CONFLICT_CLIENT),
                                                                        server_rules_now("r7f_after_answer")],
             expect=[expected(first), expected(two_exceptions)], **restart,
             # Client uploads, but the window's rules didn't change, so OK doesn't save (Outlook bugs §15)
             own_header={"serverUpdateMode": 2, "serverRulesOutOfDate": True},
             check=every(first_was, state_is("r7f_at_start", 1), state_is("r7f_dialog", [CONFLICT_TEXT]),
                         state_is("r7f_after_answer", 2),
                         ran_in_order("InstallFindMailbox", "FindMailboxLookup", "FindMailboxFound", "DeferredSetUp",
                                      "UploadRule", "UploadRule", absent=("FindMailboxNone", "UpdateOpenFailed")),
                         server_rules_are(2))),
        Case("R7F_Restart_AfterWorkOffline_Server", "Options", "As R7F_Restart_AfterWorkOffline_Client, with Server "
             "in the conflict dialog: the local rule that had been uploaded (Two exceptions, ServerRule 1) is deleted "
             "and the server's copy read back, with an empty template; the rule made offline (First, ServerRule 0) "
             "stays. Nothing is uploaded for the answer, so ServerRulesOutOfDate is still 1, and the window's "
             "start-up (0x10038886) uploads the rules it has just read back (the server then has two rows). The "
             "window's rules changed, so OK uploads again (0x1003842B) and saves with ServerRulesOutOfDate 0. Each "
             "upload removes only half of the old rows (Outlook bugs §14), so the server ends with three",
             [], [],
             start=[server_rules_now("r7f_at_start")] + RULES_WIZARD + [dialog_texts("r7f_dialog"),
                                                                        click(CONFLICT_SERVER),
                                                                        server_rules_now("r7f_after_answer")],
             expect=[expected(first), expected(two_exceptions)], **restart,
             own_header={"serverUpdateMode": 2, "serverRulesOutOfDate": False},
             check=every(first_was, state_is("r7f_at_start", 1), state_is("r7f_dialog", [CONFLICT_TEXT]),
                         state_is("r7f_after_answer", 2),
                         ran_in_order("FindMailboxLookup", "FindMailboxFound", "UpdateServer", "UploadRule",
                                      "UploadRule", "UpdateServer", "UploadRule", "UploadRule"),
                         server_rules_are(3))),
    ]


# ----- two rules editors at once -------------------------------------------------------------------------------------

def explorer_states(key: str):
    """A step: for each explorer window, whether it is enabled, and the active window's title, kept in
    emu.state[key]."""
    def step(emu):
        ws = user32.windows(emu)
        active = ws.get(user32.GetActiveWindow(emu))
        emu.state[key] = {"enabled": [ws[h].enabled for h in explorers(emu)],
                          "active": active.text.decode("cp1252") if active is not None else None}
    return step


def disabled_by(key: str):
    """A step: from now on, each EnableWindow(explorer, FALSE) is kept in emu.state[key] with the module and the
    preferred-base address of its caller."""
    def step(emu):
        found = emu.state.setdefault(key, [])

        def seen(name, args, caller, esp):
            if name != "EnableWindow" or args[1] or args[0] not in explorers(emu):
                return
            mod = next((m for m in emu.modules.values() if m.base <= caller < m.base + len(m.image)), None)
            found.append((mod.names[0] if mod else "?",
                          caller - mod.base + mod.pe.OPTIONAL_HEADER.ImageBase if mod else caller))
        emu.call_observers.append(seen)
    return step


def another_computer(menu: List[Callable], *steps, rules_wizard: bool = False, key: str = "r7f_other"):
    """A step: Kim, on another computer logged on to the same mailbox, starts Outlook 97 and takes `menu` then
    `steps` (Outlook there is left running; it isn't this machine's, so this machine's Outlook carries on as it
    was). That computer has the Rules Wizard when `rules_wizard` (made as the corpus's machine is, o97corpus.
    _new_world), and otherwise Outlook without it (made as o97corpus_r6d.on_another_computer's). What it showed is
    kept in emu.state[key]. Taken while this machine's Outlook waits in a window of its own, the two run at once
    against the server."""
    def step(emu):
        from . import exchange, outlook97, realmapi
        from .o97corpus import ANSWERS, _new_world
        from .o97corpus_r6b import server_of

        server = server_of(emu)
        try:
            if rules_wizard:
                other, _ = _new_world(server)
            else:
                other = outlook97.emulator(profile=None, real_mapi=True)
                outlook97.install_exchange_client(other)
                exchange.install(other, server)
                realmapi.initialize(other)
                realmapi.create_empty_profile(other, "Outlook")
                realmapi.add_exchange(other, "Outlook", "EXCHANGE1", "kim")
                realmapi.uninitialize(other)
            from . import clock

            clock.advance_to(other, clock.now(emu))
            other.message_answers = dict(ANSWERS)
            left = outlook97.drive(other, list(menu) + list(steps))
            stopped = outlook97.start(other)
            if stopped.kind != "idle" or left:
                raise RuntimeError(f"the other computer's Outlook didn't finish: {stopped}, {len(left)} steps left, "
                                   f"{other.messages}")
            emu.state[key] = list(other.messages)
        finally:
            server.emu = emu
    return step


def _rule_organizer_has_beta(emu) -> List[bool]:
    from . import exstore
    from .o97corpus_r6b import server_of

    server = server_of(emu)
    inbox = server.store(server.mailboxes[0]).special[exstore.SPECIAL.index("Inbox")]
    rows = [r for r in inbox.rules if str(r.get(exstore.PR_RULE_PROVIDER, "")).lower() == "ruleorganizer"]
    return [b"Beta" in (getattr(r.get(exstore.PR_RULE_CONDITION), "raw", None) or b"") for r in rows]


def server_words(key: str):
    """A step: for each RuleOrganizer rule in Kim's Inbox, whether its condition holds the word Beta, kept in
    emu.state[key]."""
    return lambda emu: emu.state.__setitem__(key, _rule_organizer_has_beta(emu))


def server_words_now(want: List[bool]):
    """A check: for each RuleOrganizer rule in Kim's Inbox now, whether its condition holds the word Beta."""
    def check(emu, built) -> List[str]:
        got = _rule_organizer_has_beta(emu)
        return [] if got == want else [f"the server's RuleOrganizer rules hold Beta: {got}, not {want}"]
    return check


def oof_rows_are(key: str, *subjects: str):
    """A check: the Out of Office rules kept at emu.state["r6d"][key] (o97corpus_r6d.remember) are, by sequence, one
    rule for each subject word (found in its condition's bytes), with these sequences."""
    def check(emu, built) -> List[str]:
        from .o97corpus_r6d import PR_RULE_CONDITION, PR_RULE_SEQUENCE

        rows = emu.state.get("r6d", {}).get(key, {}).get("rules", [])
        got = []
        for row in rows:
            raw = row.get(PR_RULE_CONDITION)
            raw = getattr(raw, "raw", raw) or b""
            word = next((w for w, _seq in subjects if w.encode() in raw), None)
            got.append((word, row.get(PR_RULE_SEQUENCE)))
        return [] if got == list(subjects) else [f"the server's Out of Office rules are {got}, not {list(subjects)}"]
    return check


def _editing_cases() -> List[Case]:
    """Two rules editors open at once: in two explorer windows of one Outlook, and in Outlook on two computers."""
    from .o97corpus import DELETE_IT, IDOK, IDCANCEL, RULES_WIZARD, RuleSpec, rule_steps, words
    from .o97corpus_bc import messages_shown
    from .o97corpus_r3a import A
    from .o97corpus_r6b import server_rules_are
    from .o97corpus_r6d import CONVERT_NO, INBOX_PROVIDER, OOF_ASSISTANT, OOF_PROVIDER, remember, subject_rule
    from .o97corpus_run import every
    from .o97corpus_ui import no_messages

    beta = RuleSpec([(0xCD, words("Beta"))], [DELETE_IT], name="Beta")
    open_both = new_window() + [activate_explorer(0), disabled_by("r7f_disabled")]
    second_click = [explorer_states("r7f_open"), activate_explorer(1), explorer_states("r7f_clicked")]
    blocked = {"enabled": [False, False], "active": None}

    def both_disabled(title: str):
        def check(emu, built) -> List[str]:
            problems = []
            for key in ("r7f_open", "r7f_clicked"):
                got = emu.state.get(key)
                want = {"enabled": [False, False], "active": title}
                if got != want:
                    problems.append(f"{key}: {got}, not {want}")
            got = [m for m, _a in emu.state.get("r7f_disabled", [])]
            if got.count("OUTLLIB.DLL") < 1:
                problems.append(f"the explorers were disabled by {emu.state.get('r7f_disabled')}")
            return problems
        return check
    return [
        Case("R7F_TwoWindows_Oof", "Options", "Two explorer windows (Open in New Window on the Outlook Bar's "
             "Inbox shortcut); Tools > Out of Office Assistant in the first. While the assistant is open Outlook "
             "(OUTLLIB.DLL) disables both explorers, so a click on the second doesn't activate it and the assistant "
             "can't be opened there: EMSUIX32's \"Rules for this folder are currently being edited elsewhere\" "
             "(0x81003475, a flag of its own in the process, at 0x6C7794A6) isn't reached. Cancel; then the Rules "
             "Wizard", [A], start=open_both + OOF_ASSISTANT + second_click + [click(IDCANCEL)] + RULES_WIZARD,
             check=every(both_disabled("Out of Office Assistant"), no_messages)),
        Case("R7F_TwoWindows_RulesWizard", "Options", "Two explorer windows; Tools > Rules Wizard in the first: "
             "Outlook disables both explorers while the window is open, so a second Rules Wizard window can't be "
             "opened from the second explorer (RULESWIZ.DLL itself has no check: DoCommand 0x1000C54C builds and "
             "runs the window each time)", [A], start=open_both + RULES_WIZARD + second_click,
             check=every(both_disabled("Rules Wizard"), no_messages)),
        Case("R7F_TwoComputers_Oof", "Options", "Tools > Out of Office Assistant open here; on another computer "
             "Kim opens it too, adds \"beta\" (Subject, Delete) and clicks OK; here \"alpha\" is added and OK "
             "clicked. Neither shows a message: nothing on the server or in the client locks the rules table "
             "(MS-OXORULE has no lock, and EMSUIX32's flag is per process). Each OK sends only its own change (a "
             "ROW_ADD), so both rules are kept; each assistant numbered its rule 100, as its list was empty",
             [A], start=OOF_ASSISTANT + [another_computer(OOF_ASSISTANT, *subject_rule("beta"), click(IDOK))]
             + subject_rule("alpha") + [click(IDOK), remember("saved")] + RULES_WIZARD,
             check=every(no_messages, state_is("r7f_other", []), oof_rows_are("saved", ("beta", 100), ("alpha", 100)))),
        Case("R7F_TwoComputers_RulesWizard", "Options", "Tools > Rules Wizard open here; on another computer that "
             "also has the Rules Wizard, Kim makes \"Beta\" (with Beta in the subject, delete it) and clicks OK, which "
             "uploads it. Here rule A is made and OK clicked: the upload removes the RuleOrganizer rows it finds "
             "(Beta's) and adds A's, with no conflict question, as the conflict check is made only when the window "
             "opens", [A], start=RULES_WIZARD + [another_computer(RULES_WIZARD, *rule_steps(beta), click(IDOK),
                                                                  rules_wizard=True), server_words("r7f_after_other")],
             check=every(no_messages, state_is("r7f_other", []), state_is("r7f_after_other", [True]),
                         server_rules_are(1), server_words_now([False]))),
    ]


def only_messages(*pieces: str):
    """A check: Outlook showed exactly one message for each of these pieces of text, in this order, and no other."""
    def check(emu, built) -> List[str]:
        shown = list(built.messages)
        if len(shown) == len(pieces) and all(p in m for p, m in zip(pieces, shown)):
            return []
        return [f"Outlook showed {shown}, not one each of {list(pieces)}"]
    return check


def _server_down_run_cases() -> List[Case]:
    """A client rule's category lost when the server goes down while the rule runs (round 6 group b's x5)."""
    from .o97corpus import BOB, RuleSpec, people
    from .o97corpus_r5b import counted
    from .o97corpus_r6b import (eax_at, eax_was, no_window, reconnected, started, stop_at, stops_were, until_stopped)
    from .o97corpus_r6b import CLIENT_ONLY
    from .o97corpus_run import BUDGET, BUSINESS, RULES_IN_ERROR, after_ok, arrive, click_main_window, every, mail_is

    no_messages = only_messages(CLIENT_ONLY)

    to_bob = RuleSpec([(0xCC, people(BOB))], [BUSINESS], name="To Bob")
    budget = RuleSpec([BUDGET], [BUSINESS], name="Budget")
    calls = {0x1002C7C2: "QueryRows", 0x1002C7E7: "PrepareRecips", 0x1002C88F: "ReadRecipients result",
             0x1002C09D: "SetProps", 0x1002C13E: "SaveChanges", 0x10012218: "run result"}
    seen = {0x1002C76A: "ReadRecipients", 0x10030399: "CategoryAction", 0x1002BFB7: "SaveMessage"}

    def ran_(*names):
        def check(emu, built):
            got = emu.state.get("r5b", [])
            return [f"{n} didn't run" for n in names if n not in got]
        return check

    def down_at(address: int, *more):
        return after_ok(counted(seen), eax_at(calls), stop_at(address), *more, until_stopped(), started,
                        reconnected(), click_main_window, manually=True)
    lost = every(eax_was("SetProps", 0), eax_was("SaveChanges", 0x80040115), eax_was("run result", 0x80040115),
                 ran_("CategoryAction", "SaveMessage"), no_window(RULES_IN_ERROR))
    return [
        Case("R7F_Run_Category_DownAtRecipients", "Options", "\"sent to Bob Jones, assign it to the Business "
             "category\", Update server Manually, OK; mail to Bob and Kim arrives, and the server goes down as the "
             "rule reads the recipients (0x1002C76A). The recipient table and the address book's PrepareRecips "
             "answer from what EMSMDB32 and EMSABP32 already hold, so the rule matches and its category action "
             "runs; the change is written once at the end of the run: SetProps succeeds, SaveChanges fails with "
             "MAPI_E_NETWORK_ERROR, and the run's caller (0x10011DFD) drops the result. No message, no Rules in "
             "Error row, the rule stays on; the mail has no category", [to_bob],
             down_at(0x1002C76A, arrive("To Bob", to=("bob", "kim"), settle=False)),
             check=every(stops_were(0x1002C76A), eax_was("QueryRows", 0), eax_was("PrepareRecips", 0),
                         eax_was("ReadRecipients result", 0), lost, mail_is(To_Bob={"categories": None}),
                         no_messages)),
        Case("R7F_Run_Category_DownAtSave", "Options", "\"with Budget in the subject, assign it to the Business "
             "category\", Update server Manually, OK; Budget mail arrives, and the server goes down as the run "
             "writes its changes (0x1002BFB7): the same silent loss of the category", [budget],
             down_at(0x1002BFB7, arrive("Budget review", settle=False)),
             check=every(stops_were(0x1002BFB7), lost, mail_is(Budget_review={"categories": None}), no_messages)),
    ]


# ----- the Exchange client (EXCHNG32.EXE) on the same machine ------------------------------------------------------

def client_windows(emu, pid=None) -> List[int]:
    """The visible top-level windows of the Exchange client's process (or process `pid`)."""
    pid = pid or emu.state.get("r7f_exchange_pid")
    ws = user32.windows(emu)
    return sorted(h for h, w in ws.items() if not w.parent and w.visible and w.process == pid)


def start_exchange_client(emu):
    """A step: the user starts the Exchange client (Inbox) on this machine while Outlook runs: EXCHNG32.EXE as a
    second process (processes.py), with no command-line options; the step waits until it shows a window."""
    from . import kernel, outlook97, processes

    path = outlook97.install_windows_messaging_client(emu)
    _h, _t, pid, _tid = kernel._start_program(emu, '"' + path + '"')  # as CreateProcess starts it
    child = processes.processes(emu).get(pid)
    if child is not None:
        child.message_answers = getattr(emu, "message_answers", {})
    emu.state["r7f_exchange_pid"] = pid
    return outlook97.until(lambda e: bool(client_windows(e)) or pid not in processes.processes(e),
                           "the Exchange client's window")


def start_exchange_client_again(emu):
    """A step: the user starts the Exchange client again (the desktop's Inbox) while it runs. The new EXCHNG32.EXE
    finds the running one's window and hands it its command line (WM_COPYDATA), then ends; the step waits until
    that process has ended."""
    from . import kernel, outlook97, processes

    path = outlook97.install_windows_messaging_client(emu)
    _h, _t, pid, _tid = kernel._start_program(emu, '"' + path + '"')
    emu.state["r7f_second_pid"] = pid
    return outlook97.until(lambda e: pid not in processes.processes(e), "the second Exchange client's end")


def in_client(step):
    """A step of the corpus's own (click, keys...) taken in the Exchange client: on its active window."""
    return lambda emu: step(client(emu))


def client_state(key: str):
    """A step: the Exchange client's viewer windows (enabled or not), its active window's title, whether its last
    menu choice was made, and Outlook's active window's title, kept in emu.state[key]."""
    def step(emu):
        ws = user32.windows(emu)
        other = client(emu)
        mine = user32._state(other) if other is not None else {}
        active = ws.get(mine.get("active"))
        outlook = ws.get(user32.GetActiveWindow(emu))
        emu.state[key] = {
            "viewers": [ws[h].enabled for h in client_windows(emu) if ws[h].cls.name == VIEWER_CLASS],
            "client_active": active.text.decode("cp1252") if active is not None else None,
            "chosen": mine.get("menu_bar_chosen"),
            "outlook_active": outlook.text.decode("cp1252") if outlook is not None else None,
            "messages": len(emu.messages)}
        print(f"STATE {key} {emu.state[key]}", flush=True)
    return step


VIEWER_CLASS = "MICROSOFT EXCHANGE 4.0 VIEWER"


def client_disabled_by(key: str):
    """A step: from now on, each EnableWindow(viewer, FALSE) in the Exchange client is kept in emu.state[key] with
    the module and the preferred-base address of its caller."""
    def step(emu):
        other = client(emu)
        found = emu.state.setdefault(key, [])

        def seen(name, args, caller, esp):
            ws = user32.windows(other)
            if name != "EnableWindow" or args[1] or args[0] not in ws or ws[args[0]].cls.name != VIEWER_CLASS:
                return
            mod = next((m for m in other.modules.values() if m.base <= caller < m.base + len(m.image)), None)
            found.append((mod.names[0] if mod else "?",
                          caller - mod.base + mod.pe.OPTIONAL_HEADER.ImageBase if mod else caller))
        other.call_observers.append(seen)
    return step


def client(emu):
    """The Exchange client's process (its emulator)."""
    from . import processes

    return processes.processes(emu).get(emu.state.get("r7f_exchange_pid"))


NEW_WINDOW, INBOX_ASSISTANT, OOF_ASSISTANT_COMMAND = 0x4E6B, 0x2731, 0x2732  # the Exchange client's menu commands


def client_command(cmd: int, index: int = -1):
    """A step: in the Exchange client's active window (or its window `index`), the menu bar opened and the item
    with command `cmd` chosen (user32.choose_from_menu). Kept in emu.state["r7f_chosen"] whether it was."""
    def step(emu):
        other = client(emu)
        hwnd = client_windows(emu)[index] if index >= 0 else user32._state(other)["active"]
        user32.choose_from_menu(other, hwnd, cmd)
    return step


def activate_client(index: int):
    """A step: a click on the status bar of the Exchange client's window `index` (client_windows), which activates
    that window and does nothing else."""
    def step(emu):
        hwnd = client_windows(emu)[index]
        w, h = user32.windows(emu)[hwnd].client_size
        user32.click(client(emu), hwnd, w // 2, h - 3)
    return step


def client_shows(title: str):
    """A step: the user waits until the Exchange client's active window is the one with this title (a dialog it
    opens, or its viewer again once the dialog has closed). The client is a process of its own, so what a step there
    sets off happens while the machine runs on."""
    from . import outlook97

    def shown(emu) -> bool:
        other = client(emu)
        win = user32.windows(emu).get(user32._state(other)["active"]) if other is not None else None
        return win is not None and win.text.decode("cp1252") == title
    return outlook97.until(shown, f"the Exchange client's window {title!r}")


VIEWER_TITLE = "Inbox - Microsoft Exchange"
ASSISTANT_TITLE = "Inbox Assistant"


def client_windows_are(n: int):
    from . import outlook97

    return outlook97.until(lambda e: len(client_windows(e)) == n, f"{n} Exchange client windows")


def _exchange_client_cases() -> List[Case]:
    """The Exchange client (EXCHNG32.EXE) and EMSUIX32.DLL's \"Rules for this folder are currently being edited
    elsewhere\" (string 0x3475)."""
    from .o97corpus import IDCANCEL, IDOK, RULES_WIZARD
    from .o97corpus_r3a import A
    from .o97corpus_r6d import CONVERT_NO, INBOX_PROVIDER, OOF_ASSISTANT, OOF_PROVIDER, remember, subject_rule
    from .o97corpus_run import every
    from .o97corpus_ui import no_messages

    return [
        Case("R7F_ExchangeClient_TwoWindows", "Options", "Outlook runs; the user starts the Exchange client (Inbox), "
             "opens a second viewer window (View > New Window), and in the first chooses Tools > Inbox Assistant. "
             "While the assistant is open both viewer windows are disabled: EMSUIX32 disables its dialog's owner "
             "(EnableWindow at 0x6C79D741) and WMSUI32's viewer then disables the other viewer (its message 0x511, "
             "EnableWindow at 0x6DEF9E90). Tools > Out of Office Assistant chosen in the second does nothing (the "
             "menu bar of a disabled window takes no click), and EMSUIX32's lock message isn't reached. Cancel; then "
             "Outlook's Rules Wizard", [A],
             start=[start_exchange_client, client_command(NEW_WINDOW), client_windows_are(2), activate_client(0),
                    client_disabled_by("r7f_disabled"), client_command(INBOX_ASSISTANT), client_shows(ASSISTANT_TITLE),
                    client_state("r7f_open"), client_command(OOF_ASSISTANT_COMMAND, 1), client_state("r7f_second"),
                    in_client(click(IDCANCEL)), client_shows(VIEWER_TITLE), client_state("r7f_closed")] + RULES_WIZARD,
             check=every(no_messages,
                         state_has("r7f_open", viewers=[False, False], client_active="Inbox Assistant", chosen=True),
                         state_has("r7f_second", viewers=[False, False], client_active="Inbox Assistant",
                                   chosen=False),
                         state_has("r7f_closed", viewers=[True, True]),
                         state_is("r7f_disabled", [("EMSUIX32.DLL", 0x6C79D747), ("WMSUI32.DLL", 0x6DEF9E96)]))),
        Case("R7F_ExchangeClient_BothOk", "Options", "In Outlook, Tools > Out of Office Assistant; the user "
             "starts the Exchange client and opens its Inbox Assistant: each has read the Inbox's rules (none). In "
             "the client's Inbox Assistant \"beta\" (Subject, Delete) is added and OK clicked; then in Outlook's "
             "Out of Office Assistant \"alpha\" is added and OK clicked. Neither shows a message, and each OK "
             "writes only its own rule: the server ends with beta (MSFT:TDX Rules) and alpha (MSFT:TDX OOF Rules)",
             [A],
             start=OOF_ASSISTANT + [start_exchange_client, client_command(INBOX_ASSISTANT),
                                    client_shows(ASSISTANT_TITLE), client_state("r7f_open")]
             + [in_client(s) for s in subject_rule("beta")]
             + [in_client(click(IDOK)), client_shows(VIEWER_TITLE), remember("client_ok", "MSFT:TDX"),
                client_state("r7f_closed")]
             + subject_rule("alpha") + [click(IDOK), remember("outlook_ok", "MSFT:TDX")] + RULES_WIZARD + CONVERT_NO,
             check=every(no_messages,
                         state_has("r7f_open", viewers=[False], client_active="Inbox Assistant",
                                   outlook_active="Out of Office Assistant"),
                         state_has("r7f_closed", viewers=[True], outlook_active="Out of Office Assistant"),
                         assistant_rows_are("client_ok", ("beta", INBOX_PROVIDER, 100)),
                         assistant_rows_are("outlook_ok", ("beta", INBOX_PROVIDER, 100),
                                            ("alpha", OOF_PROVIDER, 100)))),
        Case("R7F_ExchangeClient_WithOutlookOof", "Options", "Tools > Out of Office Assistant open in Outlook; the "
             "user starts the Exchange client and chooses Tools > Inbox Assistant there: both assistants are open at "
             "once, in two processes, with no message. Cancel in Outlook's, then in the client's; then Outlook's "
             "Rules Wizard", [A],
             start=OOF_ASSISTANT + [start_exchange_client, client_command(INBOX_ASSISTANT),
                                    client_shows(ASSISTANT_TITLE), client_state("r7f_open"), click(IDCANCEL),
                                    in_client(click(IDCANCEL)), client_shows(VIEWER_TITLE),
                                    client_state("r7f_closed")]
             + RULES_WIZARD,
             check=every(no_messages,
                         state_has("r7f_open", viewers=[False], client_active="Inbox Assistant",
                                   outlook_active="Out of Office Assistant"),
                         state_has("r7f_closed", viewers=[True], outlook_active="Inbox - Microsoft Outlook"))),
        Case("R7F_ExchangeClient_StartedAgain", "Options", "The Exchange client's Inbox Assistant open; the user "
             "starts the Exchange client again. The new EXCHNG32.EXE hands its command line to the running one "
             "(WM_COPYDATA to its \"!Microsoft Exchange!\" window). The running one, with a dialog box open, shows "
             "\"A new window could not be opened.  A dialog box is open. Close it and then try again.\" (WMSUI32 "
             "0x6DEF6CF7) and opens no window, and the new process ends. Cancel in the assistant; then Outlook's "
             "Rules Wizard", [A],
             start=[start_exchange_client, client_command(INBOX_ASSISTANT), client_shows(ASSISTANT_TITLE),
                    client_state("r7f_open"), start_exchange_client_again_now, client_state("r7f_again"),
                    in_client(click(IDCANCEL)), second_client_ended, client_shows(VIEWER_TITLE),
                    client_state("r7f_closed")] + RULES_WIZARD,
             check=every(only_messages(DIALOG_OPEN),
                         state_has("r7f_again", viewers=[False], client_active="Inbox Assistant", messages=1),
                         state_has("r7f_closed", viewers=[True]))),
    ]


def assistant_rows_are(key: str, *rows):
    """A check: the Inbox's assistant rules kept at emu.state["r6d"][key] (o97corpus_r6d.remember, by sequence) are
    one for each (subject word in its condition's bytes, PR_RULE_PROVIDER, PR_RULE_SEQUENCE), in that order."""
    def check(emu, built) -> List[str]:
        from .o97corpus_r6d import PR_RULE_CONDITION, PR_RULE_PROVIDER, PR_RULE_SEQUENCE

        got = []
        for row in emu.state.get("r6d", {}).get(key, {}).get("rules", []):
            raw = row.get(PR_RULE_CONDITION)
            raw = getattr(raw, "raw", raw) or b""
            word = next((w for w, _p, _s in rows if w.encode() in raw), None)
            got.append((word, row.get(PR_RULE_PROVIDER), row.get(PR_RULE_SEQUENCE)))
        return [] if got == list(rows) else [f"{key}: the server's assistant rules are {got}, not {list(rows)}"]
    return check


def state_has(key: str, **fields):
    """A check: emu.state[key] (a dict) has these values."""
    def check(emu, built) -> List[str]:
        got = emu.state.get(key) or {}
        return [f"{key}: {name} is {got.get(name)!r}, not {want!r}" for name, want in fields.items()
                if got.get(name) != want]
    return check


DIALOG_OPEN = "A new window could not be opened.  A dialog box is open. Close it and then try again."


def start_exchange_client_again_now(emu):
    """As start_exchange_client_again, without waiting for the new process to end."""
    start_exchange_client_again(emu)


def second_client_ended(emu):
    from . import outlook97, processes

    pid = emu.state.get("r7f_second_pid")
    return outlook97.until(lambda e: pid not in processes.processes(e), "the second Exchange client's end")


def cases() -> List[Case]:
    return _restart_cases() + _editing_cases() + _server_down_run_cases() + _exchange_client_cases()
