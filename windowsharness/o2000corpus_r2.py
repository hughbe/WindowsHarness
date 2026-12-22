"""Outlook 2000's second round of corpus cases (o2000corpus): Outlook 2000's rules acting on mail, and its rules on
the Exchange server.

    python -m windowsharness.o2000corpus_r2 --out DIR [--only NAME...] [--coverage FILE] [--jobs N]

The messages, the conditions' tests and most of the actions are Outlook 98's second round's (o98corpus_r2), so the two
can be compared, with the six actions Outlook 2000 adds.

Office's licence verification ends Outlook 2000 a few seconds of the machine's time after it starts, since there is no
product key (outlook2000.REGISTERED_TO), and the harness doesn't change that. So each case is several short sessions
of Outlook (o97corpus.Session): in the first the rules are made in the Rules Wizard, exported and saved with OK, and in
each later one, on a new machine with what the first left (its rules file, profile, Personal Folders file and server),
Outlook starts, one or two messages arrive or are sent, and what happened is recorded (`look`) at once. The Rules
Wizard is then opened again for Export Rules and OK. When Outlook lives that long, those files are the case's;
otherwise the first session's are, and the manifest's `endedItself` says so.

What each session recorded is written as JSON to the folder in R2_NOTES (when it is set), one file per session.
"""

from __future__ import annotations

import sys
from dataclasses import replace
from typing import Callable, Dict, List, Optional, Sequence

from . import clock, exstore, o2000corpus, o2000corpus_r1 as r1, o97corpus as c, o98corpus_r2 as r2, outlook97
from .o97corpus import Case, RuleSpec, Session
from .o97corpus_run import BUDGET, BUSINESS, MANUALLY, click_main_window, remember, server_of
from .o98corpus_r2 import (ARCHIVE, FLAG_REQUEST, PR_FLAG_STATUS, PR_IMPORTANCE, PR_SUBJECT, PROJECTS, SENT_TO, Mail,
                           deliveries)

PREFIX = "Outlook2000"
IN_PST = "Personal Folders the default store, Update server Manually"
IN_MAILBOX = "the mailbox the default store, the rules uploaded"


# ----- what a session did --------------------------------------------------------------------------------------------

EVENTS = ("StartProgram", "CreateProcess", "ShellExecute", "ShellExecuteEx", "WinExec", "OpenPrinter", "CreateDC",
          "StartDoc", "EnumPrinters", "PrintDlg", "PlaySound", "sndPlaySound")  # what an action may ask of Windows
# OUTLLIB 9.0.0.2711's function that tests one condition or exception of a rule on a message, and the one that runs
# one of its actions. Reading each call's element says which rules ran, and on what; nothing is changed.
TEST_ELEMENT, RUN_ACTION, OUTLLIB_BASE = 0x3A87361A, 0x3A873D3D, 0x3A420000


def watching(emu) -> None:
    """A step: each element of a rule that Outlook tests or runs from now on is kept in emu.state["ran"]."""
    module = emu.module_named("OUTLLIB.DLL")
    ran = emu.state.setdefault("ran", [])
    emu.state["started_at"] = clock.now(emu)

    def noted(what: str):
        def seen_(emu):
            element = emu.u32(emu.reg("ecx") + 0x20)  # the element the evaluator is at (its ID as 0x3A4F77F6 reads it)
            ran.append((what, f"0x{emu.u32(emu.u32(element + 4) + 4):04X}",
                        round((clock.now(emu) - emu.state["started_at"]) / 1e6, 3)))
        return seen_
    for address, what in ((TEST_ELEMENT, "test"), (RUN_ACTION, "action")):
        emu.watch(address - OUTLLIB_BASE + module.base, noted(what))


def personal_folders(emu) -> Dict[str, List[dict]]:
    """The messages in each top folder of Personal Folders (the default store), with their properties by tag in hex and
    their recipients, read through the session's own MAPI. When Outlook has been ended this reads what its memory held at
    that moment, as a debugger would: MSPST32.DLL keeps its last changes in memory for a while before it writes the
    file, so the file alone lacks what a rule did just before."""
    from . import realmapi as rm

    store = rm.default_store(emu, rm.shared_session(emu))
    out: Dict[str, List[dict]] = {}
    for name, folder in rm.folders_by_name(emu, store).items():
        for row in rm.contents(emu, folder):
            message = rm.open_entry(emu, store, row[rm.PR_ENTRYID])
            count, got = emu.alloc(4), emu.alloc(4)
            rm.vcall(emu, message, 5, 0, 0, count, got)  # IMessage::GetProps, all
            props = rm.props(emu, emu.u32(got), emu.u32(count))
            out.setdefault(name, []).append({"props": {f"{t:08X}": r2._short(v) for t, v in sorted(props.items())},
                                             "recipients": _recipients(emu, message)})
    return out


def _recipients(emu, message: int) -> List[dict]:
    """The message's recipient table (IMessage::GetRecipientTable): each one's type, name, address type and address."""
    from . import realmapi as rm

    out = emu.alloc(4)
    if rm.vcall(emu, message, 17, 0, out) & 0x80000000:
        return []
    return [{key: row.get(tag) for key, tag in (("type", 0x0C150003), ("name", 0x3001001E), ("addrtype", 0x3002001E),
                                                ("address", 0x3003001E))}
            for row in rm._rows_then_release(emu, emu.u32(out))]


def result(emu, pst: bool) -> dict:
    """What the rules did in the session: with `pst`, the messages in Personal Folders (personal_folders); the messages in Kim's mailbox, what was sent, the server's rules, the Deferred Action
    Folder's messages; the elements tested and run (watching); Outlook's result windows and dialogs, and the sounds
    and programs asked for."""
    server = server_of(emu)
    deferred = server.store(server.mailboxes[0]).special[exstore.SPECIAL.index("Deferred Action")]
    if pst:
        subject = f"{PR_SUBJECT:08X}"
        messages = [{"subject": m["props"].get(subject), "folder": name, **m} for name, found in
                    personal_folders(emu).items() for m in found]
    else:
        store = server.store(server.mailboxes[0])
        subjects = {str(exstore.with_subject(m.props).get(PR_SUBJECT)) for f in store.folders.values()
                    for m in f.messages}
        messages = [{"subject": s, **m} for s in sorted(subjects) for m in r2.mailbox_messages(emu, s)]
    folders: Dict[str, List[str]] = {}
    for m in messages:
        folders.setdefault(m["folder"], []).append(str(m["subject"]))
    out = r2.mail_sent(emu)
    return {"folders": folders, "messages": [m for m in messages if not is_outlooks_own(m["subject"])],
            "sent": out, "sent_messages": [m for s in sorted({str(m["subject"]) for m in out})
                                           for m in r2.sent_messages(emu, s) if m["folder"] == "(sent)"],
            "mailbox": r2.mailbox_contents(emu), "server_rules": r2.server_rows(emu),
            "deferred": [{f"{t:08X}": r2._short(v) for t, v in sorted(m.props.items())} for m in deferred.messages],
            "ran": emu.state.get("ran", []), "result_windows": emu.state.get("result_windows", {}),
            "windows": r2.top_windows(emu), "sounds": emu.state.get("sounds_played", []),
            "dialogs": [e[1] for e in emu.events if e[0] == "DialogBox"],
            "asked": [e for e in emu.events if e[0] in EVENTS]}


def is_outlooks_own(subject) -> bool:
    """Whether a message is one Outlook 2000 itself makes: its welcome message, or a synchronization's log."""
    return str(subject).startswith((r2.SYNC_LOG, "Welcome to Microsoft Outlook"))


Check = Callable[[Dict], List[str]]  # result's dict -> problems


def seen(stem: str, session: str, pst: bool, *checks: Optional[Check]):
    """A session's check: result, noted with the messages shown, then each check's problems."""
    def check(emu, built) -> List[str]:
        got = result(emu, pst)
        r2._note(f"{stem}_{session}", shown=built.messages, **got)
        return [p for ch in checks if ch is not None for p in ch(got)]
    return check


def holds(**wanted) -> Check:
    """The subjects of the messages in these folders of the default store."""
    def check(got) -> List[str]:
        folders = {name: sorted(s for s in subjects if not is_outlooks_own(s))
                   for name, subjects in got["folders"].items()}
        return [f"{name} holds {folders.get(name, [])!r}, not {sorted(subjects)!r}"
                for name, subjects in wanted.items() if folders.get(name, []) != sorted(subjects)]
    return check


def tested(*elements: int) -> Check:
    """Outlook itself tested each of these conditions or exceptions on a message."""
    def check(got) -> List[str]:
        ran = {ident for what, ident, _ in got["ran"] if what == "test"}
        return [f"0x{e:04X} wasn't tested" for e in elements if f"0x{e:04X}" not in ran]
    return check


def copies(got: dict, subject: str) -> List[dict]:
    return [m for m in got["messages"] if m["subject"] == subject]


def prop_is(subject: str, tag: int, value) -> Check:
    """Every copy of the message `subject` in the default store has the property `tag` equal to `value` (None: hasn't
    it)."""
    def check(got) -> List[str]:
        values = [m["props"].get(f"{tag:08X}") for m in copies(got, subject)]
        return [] if values and all(v == value for v in values) else [f"{subject!r}: 0x{tag:08X} is {values}"]
    return check


def sent(*subjects: str) -> Check:
    def check(got) -> List[str]:
        return [f"{s!r} wasn't sent ({got['sent']})" for s in subjects if s not in [m["subject"] for m in got["sent"]]]
    return check


# ----- conditions and exceptions ------------------------------------------------------------------------------------

def value_of(test: r2.Test, element: int):
    if test.value is not None:
        return test.value
    return r1.plain(element)


# Outlook 2000's idle tasks first run about 5 seconds after it is up, and one of them asks the default store for its
# new-mail notifications, as in Outlook 98 (o98corpus_r2's Hello): a message that comes before then isn't tested.
SECONDS_BEFORE_MAIL = 5


def waited(seconds: float):
    """A step: the user does nothing for this many seconds."""
    def step(emu):
        end = clock.now(emu) + int(seconds * 1_000_000)
        return outlook97.until(lambda emu: clock.now(emu) >= end, f"{seconds} seconds gone")
    return step


def session(stem: str, name: str, mails: Sequence[Mail], pst: bool, checks: Sequence[Optional[Check]] = (),
            before: Sequence[Callable] = (), after: Sequence[Callable] = (), **more) -> Session:
    """A session in which `before` is done, each of `mails` arrives, and `after` is done. In Personal Folders Outlook is
    ended just after it has run the rules on the first message, before the user can do more, so only one message
    arrives, and there is no export (`cut_after`: the steps that may be left)."""
    wait = [waited(SECONDS_BEFORE_MAIL)] if pst else []
    deliver = deliveries(mails, pst)
    if pst:
        more.setdefault("export", False)
        more.setdefault("may_leave", len(deliver) + len(after))
    return Session(name, [o2000corpus.assistant_seen, watching, *before, *wait, *deliver, *after],
                   seen(stem, name, pst, *checks), **more)


def running(name: str, section: str, covers: str, rules: Sequence[RuleSpec], pst: bool, sessions: Sequence[Session],
            window: Sequence[Callable] = (), **more) -> Case:
    """A case whose rules are made in the first session, with Personal Folders the default store and Update server
    Manually (`pst`), or in the mailbox, and run in `sessions`."""
    return Case(name, section, f"{IN_PST if pst else IN_MAILBOX}: {covers}", rules,
                (MANUALLY if pst else []) + list(window) + [o2000corpus.assistant_seen],
                profile_setup=c.personal_folders_default if pst else None, later=list(sessions), **more)


def condition_cases(pst: bool) -> List[Case]:
    """For each received condition, and for each exception, a rule that moves the messages it applies to, and a
    session for a message it matches and one for a message it doesn't (o98corpus_r2.condition_cases). In the mailbox
    both arrive in one session."""
    target, where = (ARCHIVE, "Archive") if pst else (PROJECTS, "Projects")
    out = []
    for test in r2.tests():
        for kind in ("Conditions", "Exceptions"):
            element = test.element if kind == "Conditions" else r2.EXCEPTION_OF.get(test.element)
            if element is None:
                continue
            under_test = (element, value_of(test, element))
            move = (0x12C, c.folder(target))
            if kind == "Conditions":
                rule = RuleSpec([under_test], [move], name=f"Element 0x{element:04X}")
                match, other = test.match, test.other
                moved, kept = match, other
            else:
                rule = RuleSpec([BUDGET], [move], [under_test], name=f"Element 0x{element:04X}")
                match = test.match.retitled("Budget " + test.match.subject)
                other = test.other.retitled("Budget " + test.other.subject)
                moved, kept = other, match
            name = f"Run_0x{element:04X}" + ("" if pst else "_Server")
            stem = f"{PREFIX}_{kind}_{name}"
            note = (f"; {test.note}" if test.note and test.first is None else "") + (
                f"; {test.server_note}" if test.server and not pst else "")
            covers = (f"`0x{element:04X}` in a rule that moves messages to {where}; \"{match.subject}\" (which the "
                      f"{kind[:-1].lower()} matches) and \"{other.subject}\" arrive{note}")
            if pst:
                sessions = [session(stem, "Other", [kept], pst, [holds(**{"Inbox": [kept.subject], where: []}), tested(element)]),
                            session(stem, "Moved", [moved], pst, [holds(**{"Inbox": [], where: [moved.subject]}), tested(element)])]
            else:
                check = None if test.server == "unknown" else holds(**{"Inbox": [kept.subject], where: [moved.subject]})
                sessions = [session(stem, "Mail", [match, other], pst, [check])]
            out.append(running(name, kind, covers, [rule], pst, sessions))
    return out


def cases() -> List[Case]:
    return condition_cases(True) + condition_cases(False)


SECTIONS = {
    "Conditions": "x",
    "Exceptions": "x",
}

INTRO = list(o2000corpus.INTRO)

ROUND2 = replace(o2000corpus.OUTLOOK2000, module="windowsharness.o2000corpus_r2", cases=cases, intro=INTRO,
                 sections=SECTIONS)
CORPUS = ROUND2


if __name__ == "__main__":
    from windowsharness import o2000corpus_r2  # the package's module, whose functions --jobs's workers find

    sys.exit(c.main(corpus=o2000corpus_r2.ROUND2))
