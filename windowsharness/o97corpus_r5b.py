"""Outlook 97 corpus cases from the fifth coverage round, group b (windowsharness.o97corpus): see
out/o97-coverage-round5/targets-b.json for the RULESWIZ.DLL branch sides they aim at (the deferred action table's
notification callback, and the three getters the New Messages of Interest window calls when a rule moves a message it
lists).

Each case is a user's steps in Outlook 97's own windows, as o97corpus's cases are; see that module for the world the
cases run in. The server's part (mail delivered while Outlook isn't running, the information store restarting) is the
Exchange server model's (exchange.py, exstore.py). Where a case saves no rules file of its own, its `check` says what
Outlook did.
"""

from __future__ import annotations

from typing import Callable, Dict, List

from .o97corpus import MAILBOX_PATH, Built, Case, RuleSpec, expected, folder, message, settled, words

PREFERRED_BASE = 0x10000000  # RULESWIZ.DLL's ImageBase; the addresses below are the file's
DAY_US = 24 * 60 * 60 * 1000 * 1000  # a day on the harness clock (clock.advance takes microseconds)
FILETIME_DAY = 24 * 60 * 60 * 10 ** 7  # a day in FILETIME's 100 ns units

# The deferred action table (RULESWIZ.DLL 0x10016xxx-0x10017xxx)
DEFERRED = {
    0x10017C3C: "TableCallback",  # the deferred action table's notification callback
    0x10017B7B: "Rescan",  # TABLE_CHANGED or TABLE_RELOAD: sets the handler's +0x3C (0x10017BA9) and reads it again
    0x100179E0: "OtherProviderAfterRescan",  # a row of another RuleOrganizer* provider, with +0x3C set
    0x10016FA4: "DeleteIfOld",  # deletes such a row's message unless it was made in the last 1440 hours
}
# The New Messages of Interest window told that a rule moved a message (RULESWIZ.DLL 0x1003220D)
MOVED = {
    0x1003220D: "WindowMessageMoved",  # the alert window's vtable slot 0xE0
    0x100322D2: "SameMessage",  # IMAPISession::CompareEntryIDs said the row is the moved message
    0x1002C400: "StoreEntryIdFreed",  # getter +0x104 (0x1002C3ED) frees the row's old store EntryID
    0x1002C597: "FolderEntryIdFreed",  # getter +0xFC (0x1002C584) frees the row's old folder EntryID
    0x1002C6D5: "MessageEntryIdFreed",  # getter +0x100 (0x1002C6C2) frees the row's old message EntryID
}


# ----- steps, set-ups and checks -------------------------------------------------------------------------------------

def counted(names: Dict[int, str]):
    """A step: from now on, each time one of the RULESWIZ.DLL addresses in `names` runs, its name is added to
    emu.state["r5b"], in the order they ran. As a profile_setup, before Outlook starts, the addresses are watched
    from when Outlook loads RULESWIZ.DLL, so that what it does as it starts is counted too."""
    def watch(emu, module):
        delta = module.base - PREFERRED_BASE
        seen = emu.state.setdefault("r5b", [])
        for address, name in names.items():
            emu.watch(address + delta, lambda emu, name=name: seen.append(name))

    def step(emu):
        module = emu.module_named("RULESWIZ.DLL")
        if module is not None:
            watch(emu, module)
            return
        load = emu.load_module

        def load_module(path, names_, data_only=False):
            base = load(path, names_, data_only)
            if not data_only and "RULESWIZ" in (n.upper() for n in names_) and "r5b" not in emu.state:
                watch(emu, emu.module(base))
            return base
        emu.load_module = load_module
    return step


def ran(*names: str, absent: tuple = ()):
    """A check: each of `names` ran at least once after counted(), and none of `absent` ran."""
    def check(emu, built: Built) -> List[str]:
        seen = emu.state.get("r5b", [])
        print(f"NOTE r5b: watched calls {[(n, seen.count(n)) for n in dict.fromkeys(seen)]}; "
              f"messages {built.messages}", flush=True)
        return ([f"{n} didn't run" for n in names if n not in seen]
                + [f"{n} ran {seen.count(n)} times" for n in absent if n in seen])
    return check


def restarted(emu) -> None:
    """A step: Exchange's information store restarts while Outlook runs (ExchangeServer.restart): every session
    context is gone, so Outlook's next call on its own fails, and EMSMDB32 connects again and opens its tables
    again."""
    from .o97corpus_run import server_of

    server_of(emu).restart()


def aged_deferred(provider: str, ages: Dict[str, int]):
    """A server_setup: for each subject, oldest first, mail from outside to Kim delivered that many days before
    Outlook starts, while it isn't running; its server rule leaves a deferred action message, which then names
    `provider` (PR_RULE_PROVIDER) as another client's rule does. The harness clock is moved on between them."""
    def setup(server):
        from . import clock
        from .exstore import PR_RULE_PROVIDER, PR_SUBJECT
        from .o97corpus_ui import DIRECT, _deferred

        order = sorted(ages.items(), key=lambda item: -item[1])
        for i, (subject, days) in enumerate(order):
            server.deliver("kim", {**DIRECT, PR_SUBJECT: subject})
            for dam in _deferred(server):
                dam.props[PR_RULE_PROVIDER] = provider
            later = order[i + 1][1] if i + 1 < len(order) else 0
            clock.advance(server.emu, (days - later) * DAY_US)
    return setup


def deferred_ages(days: List[int]):
    """A check: the deferred action messages left in Kim's Deferred Action Folder are this many days old (rounded
    down), as the harness clock has it now."""
    def check(emu, built: Built) -> List[str]:
        from . import winapi
        from .exstore import PR_CREATION_TIME
        from .o97corpus_ui import _deferred, _server_mail

        now = winapi.now_filetime(emu)
        left = sorted((now - m.props[PR_CREATION_TIME]) // FILETIME_DAY for m in _deferred(_server_mail(emu)))
        print(f"NOTE r5b: deferred action messages left, by age in days: {left}", flush=True)
        return [] if left == sorted(days) else [f"the deferred action messages left are {left} days old, not {days}"]
    return check


def every(*checks: Callable):
    return lambda emu, built: [p for c in checks for p in c(emu, built)]


# ----- the cases -----------------------------------------------------------------------------------------------------

def cases() -> List[Case]:
    from .o97corpus import RULES_WIZARD
    from .o97corpus_r3c import in_folder, note_rows, note_rows_now
    from .o97corpus_run import NEW_MESSAGES, after_ok, click_main_window, remember
    from .o97corpus_ui import delivered

    alert = RuleSpec([(0xCD, words("Alert"))], [(0x130, message("New alert"))], name="Alert")
    both = RuleSpec([(0xCD, words("Alert"))], [(0x12C, folder(MAILBOX_PATH + ["Projects"])),
                                               (0x130, message("New alert"))], name="Alert and move")
    other = "RuleOrganizer2"  # another client's rule provider that starts with Outlook 97's own, RuleOrganizer
    aged = aged_deferred(other, {"Alert old": 61, "Alert young": 59})
    return [
        # target 1: TABLE_RELOAD on the deferred action table
        Case("R5B_DAM_OtherProvider_StoreRestart", "Options", "Y_Run_AlertAndMove_Upload's world; Alert mail "
             "delivered 61 and 59 days before Outlook starts, while it isn't running, each leaving a deferred action "
             "message that names another client's rule provider, RuleOrganizer2. Outlook leaves both as it starts. "
             "Then Exchange's information store restarts, and Tools > Rules Wizard: EMSMDB32 connects again, opens "
             "the deferred action table again and tells it TABLE_RELOAD; the Rules Wizard reads the table again and "
             "deletes the deferred action message that is more than 1440 hours old", [],
             start=[settled(), counted(DEFERRED), restarted] + list(RULES_WIZARD),
             starts_with="Y_Run_AlertAndMove_Upload", server_setup=aged, expect=[expected(both)],
             check=every(ran("TableCallback", "Rescan", "OtherProviderAfterRescan", "DeleteIfOld"),
                         deferred_ages([59]))),
        Case("R5B_DAM_OtherProvider_NoRestart", "Options", "As R5B_DAM_OtherProvider_StoreRestart, with no restart: "
             "Tools > Rules Wizard; both deferred action messages are left, and from start-up on the table is never "
             "read again",
             [], start=[settled()] + list(RULES_WIZARD), profile_setup=counted(DEFERRED),
             starts_with="Y_Run_AlertAndMove_Upload", server_setup=aged, expect=[expected(both)],
             check=every(ran(absent=("Rescan", "OtherProviderAfterRescan", "DeleteIfOld")),
                         deferred_ages([59, 61]))),
        # targets 2-4: the window told of the move of a message it lists
        Case("R5B_Run_AlertFirst_Upload", "Options", "two client-only rules, \"with Alert in the subject, notify me "
             "using New alert\" and, after it in the list, \"with Alert in the subject, move it to Projects and "
             "notify me using New alert\"; OK uploads them: each server rule only leaves a deferred action message",
             [both, alert], after_ok()),
        Case("R5B_DAM_AlertFirst", "Options", "R5B_Run_AlertFirst_Upload's world; Alert mail delivered while Outlook "
             "isn't running leaves a deferred action message for each rule, which Outlook takes as it starts: the "
             "first rule lists the message in New Messages of Interest, then the second moves it to Projects and "
             "the window, told of the move, finds the row of the message and takes its new EntryIDs", [],
             start=[settled(), click_main_window, settled(), remember,
                    note_rows_now("R5B_DAM_AlertFirst")] + list(RULES_WIZARD),
             starts_with="R5B_Run_AlertFirst_Upload", server_setup=delivered(subject="Alert one"),
             profile_setup=counted(MOVED),
             expect=[expected(alert), expected(both)],
             check=every(in_folder("Projects", "Alert one"), note_rows("R5B_DAM_AlertFirst", NEW_MESSAGES),
                         ran("WindowMessageMoved", "SameMessage", "StoreEntryIdFreed", "FolderEntryIdFreed",
                             "MessageEntryIdFreed"))),
    ]
