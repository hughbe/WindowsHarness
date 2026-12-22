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
import struct
from dataclasses import replace
from typing import Callable, Dict, List, Optional, Sequence

from . import clock, exstore, o2000corpus, o2000corpus_r1 as r1, o97corpus as c, o98corpus_r2 as r2, outlook97
from .o97corpus import Case, RuleSpec, Session
from .o97corpus_run import BUDGET, BUSINESS, MANUALLY, click_main_window, delete_mailbox_folder, remember, server_of
from .o97corpus_ui import UPDATE_NOW
from .o98corpus_r2 import (ARCHIVE, FLAG_REQUEST, PR_BODY, PR_FLAG_STATUS, PR_IMPORTANCE, PR_SUBJECT, PROJECTS, SENT_TO, Mail,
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
# The loop over a rule's actions, where it has set the rule's RunError and Enabled for the action it just ran (the calls at
# 0x3A873CFD and 0x3A873D0C, to 0x3A874D50 and 0x3A49847B): ebx is whether the action failed, and edi the rule, which
# holds Enabled at +0x64 and RunError at +0x68
ACTION_DONE, ENABLED, RUN_ERROR = 0x3A873D0F, 0x64, 0x68


def watching(emu) -> None:
    """A step: each element of a rule that Outlook tests or runs from now on is kept in emu.state["ran"], and after each
    action, whether it failed ("failed" or "worked") and the rule's Enabled and RunError."""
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
    emu.watch(ACTION_DONE - OUTLLIB_BASE + module.base, lambda emu: ran.append((
        "failed" if emu.reg("ebx") else "worked", emu.u32(emu.reg("edi") + ENABLED), emu.u32(emu.reg("edi") + RUN_ERROR))))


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
    """What the rules did in the session: with `pst`, the messages in Personal Folders (personal_folders); the messages
    in Kim's mailbox, what was sent, the server's rules, the Deferred Action Folder's messages; the elements tested and
    run (watching); Outlook's result windows and dialogs, and the sounds and programs asked for."""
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
    for m in messages:  # PidTagAssociated: kept in the folder, but not among its messages (a server's reply template)
        where = m["folder"] + (" (associated)" if m["props"].get("67AA000B") else "")
        folders.setdefault(where, []).append(str(m["subject"]))
    out = r2.mail_sent(emu)
    return {"folders": folders, "messages": [m for m in messages if not is_outlooks_own(m["subject"])],
            "sent": out, "sent_messages": [m for s in sorted({str(m["subject"]) for m in out})
                                           for m in r2.sent_messages(emu, s) if m["folder"] == "(sent)"],
            "mailbox": r2.mailbox_contents(emu), "server_rules": r2.server_rows(emu),
            "deferred": [{f"{t:08X}": r2._short(v) for t, v in sorted(m.props.items())} for m in deferred.messages],
            "ran": emu.state.get("ran", []), "result_windows": result_windows(emu),
            "windows": emu.state.get("windows") or r2.top_windows(emu), "sounds": emu.state.get("sounds_played", []),
            "dialogs": [e[1] for e in emu.events if e[0] == "DialogBox"],
            "asked": [e for e in emu.events if e[0] in EVENTS]}


def result_windows(emu) -> dict:
    """Rules in Error and New Messages of Interest: {title: (visible, minimised, rows)}, as they were after the mail
    (a `remember` step), or as the session's end left them."""
    if "result_windows" not in emu.state:
        remember(emu)
    return emu.state.get("result_windows", {})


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


def prop_is_not(subject: str, tag: int, value) -> Check:
    """No copy of the message `subject` in the default store has the property `tag` equal to `value`."""
    def check(got) -> List[str]:
        values = [m["props"].get(f"{tag:08X}") for m in copies(got, subject)]
        return [] if values and value not in values else [f"{subject!r}: 0x{tag:08X} is {values}"]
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
    arrives, and there is no export. In the mailbox it lives longer, and ends at its own time after a rule Outlook
    itself runs. The steps after the last message's arrival may be left (`may_leave`), the wait for the rules to run
    included; the checks say whether they ran."""
    wait = [waited(SECONDS_BEFORE_MAIL)] if pst else []
    deliver = deliveries(mails, pst)
    more.setdefault("may_leave", (len(deliver) if pst else min(len(deliver), 1)) + len(after))
    if pst:
        more.setdefault("export", False)
    return Session(name, [o2000corpus.assistant_seen, watching, *before, *wait, *deliver, *after],
                   seen(stem, name, pst, *checks), **more)


def running(name: str, section: str, covers: str, rules: Sequence[RuleSpec], pst: bool, sessions: Sequence[Session],
            window: Sequence[Callable] = (), **more) -> Case:
    """A case whose rules are made in the first session, with Personal Folders the default store and Update server
    Manually (`pst`), or in the mailbox, and run in `sessions`."""
    return Case(name, section, f"{IN_PST if pst else IN_MAILBOX}: {covers}", rules,
                (MANUALLY if pst else []) + list(window) + [o2000corpus.assistant_seen],
                profile_setup=c.personal_folders_default if pst else None, later=list(sessions), **more)


def tests(pst: bool) -> List[r2.Test]:
    """o98corpus_r2.tests, with one difference: when Outlook 2000 runs the rules itself, it looks for `0x00E6`'s words in
    the search key of any sender, not only an SMTP one (0x3A878300), so Bob's Exchange address, "EX:/O=EXAMPLE/...", has
    "example" in it too. The server form still tests PR_SENDER_ADDRTYPE, as Outlook 98's does."""
    return [t if t.element != 0xE6 or not pst else
            replace(t, other=Mail("From elsewhere", smtp_sender="lee@contoso.org")) for t in r2.tests()]


FROM_BOB = Mail("From Bob")  # 0xE6's third message, in Personal Folders
# The conditions and exceptions with no server form: in the mailbox Outlook tests them, from a deferred action message,
# and is ended after the first message
CLIENT_ONLY = {0xD7, 0xDF, 0xE5, 0xEB, 0xEC, 0x203, 0x20B, 0x211}


def condition_cases(pst: bool) -> List[Case]:
    """For each received condition, and for each exception, a rule that moves the messages it applies to, and a
    session for a message it matches and one for a message it doesn't (o98corpus_r2.condition_cases). In the mailbox
    both arrive in one session when the server runs the rule."""
    target, where = (ARCHIVE, "Archive") if pst else (PROJECTS, "Projects")
    out = []
    for test in tests(pst):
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
            bob = []
            if pst and test.element == 0xE6:
                bob = [FROM_BOB if kind == "Conditions" else FROM_BOB.retitled("Budget From Bob")]
                covers += f"; \"{bob[0].subject}\", from Bob Jones's mailbox, arrives in another session"
            if pst or element in CLIENT_ONLY:
                sessions = [
                    session(stem, "Other", [kept], pst, [holds(**{"Inbox": [kept.subject], where: []}), tested(element)]),
                    session(stem, "Moved", [moved], pst, [holds(**{"Inbox": [], where: [moved.subject]}), tested(element)])]
            else:
                check = None if test.server == "unknown" else holds(**{"Inbox": [kept.subject], where: [moved.subject]})
                sessions = [session(stem, "Mail", [match, other], pst, [check])]
            for m in bob:  # the condition matches it: it is moved, or for the exception kept
                there = where if kind == "Conditions" else "Inbox"
                sessions.append(session(stem, "Exchange", [m], pst, [
                    holds(**{"Inbox": [], where: [], there: [m.subject]}), tested(element)]))
            out.append(running(name, kind, covers, [rule], pst, sessions))
    return out


# ----- several words, and "from senders on my Exception List" -------------------------------------------------------

def imported_as(change: Callable[[bytes], bytes]) -> List[Callable]:
    """The rule exported, deleted, and its file imported with `change` made to it."""
    return (c.export_to(r1.SAVED) + [r1.edited(r1.SAVED, change)] + c.press(0, c.DELETE) + c.import_from(r1.SAVED))


def word_cases(pst: bool) -> List[Case]:
    """Conditions and exceptions with two words: mail with the first, with the second, and with neither."""
    target, where = (ARCHIVE, "Archive") if pst else (PROJECTS, "Projects")
    end = "" if pst else "_Server"
    move = (0x12C, c.folder(target))
    out = []
    for element, kind in ((0xCD, "Conditions"), (0xCF, "Conditions"), (0x1F9, "Exceptions")):
        value = (element, c.words("alpha", "beta"))
        in_body = {PR_BODY: "It says beta."} if element == 0xCF else {}
        start = "Budget " if element == 0x1F9 else ""
        mails = [Mail(start + "alpha one"), Mail(start + ("body" if in_body else "beta two"), props=in_body),
                 Mail(start + "gamma three")]
        matched, other = [m.subject for m in mails[:2]], [mails[2].subject]
        moved, kept = (matched, other) if kind == "Conditions" else (other, matched)
        rule = (RuleSpec([value], [move], name="Words") if kind == "Conditions"
                else RuleSpec([BUDGET], [move], [value], name="Words"))
        name = f"Run_Words_0x{element:04X}{end}"
        stem = f"{PREFIX}_{kind}_{name}"
        ran = [tested(element)] if pst else []  # the server tests the mailbox's rules
        sessions = [session(stem, f"Mail{i}", [m], pst, ran + [holds(
            **{"Inbox": [m.subject] if m.subject in kept else [], where: [m.subject] if m.subject in moved else []})])
                    for i, m in enumerate(mails, 1)]
        out.append(running(name, kind, f"`0x{element:04X}` with two words, alpha and beta, in a rule that moves messages to "
                           f"{where}; " + ", ".join(f"\"{m.subject}\"" for m in mails) + " arrive"
                           + (" (the second has beta in its body)" if in_body else ""), [rule], pst, sessions))
    return out


def exception_list_cases() -> List[Case]:
    """`0x00E9`, which the Rules Wizard doesn't offer, from a file made from an export: "sent directly to me" (0x00C8)
    made `0x00E9` with its list's name, as o98corpus_r3d's."""
    from .o98corpus_r3d import EXCEPTION_LIST, element_changed

    made = RuleSpec([c.SENT_DIRECTLY], [(0x12C, c.folder(ARCHIVE))], name="Exception list")
    name = "Run_0x00E9"
    stem = f"{PREFIX}_Conditions_{name}"
    imported = c.expected(made)
    imported["elements"] = ["0x00E9", "0x012C"]
    mails = [Mail("Plain"), Mail("Cc me", to=("bob",), cc=("kim",), me=2, sender="zoe"),
             Mail("Exception", props={r2.JUNK_PROPERTY: 3})]
    return [running(name, "Conditions", "\"sent directly to me, move it to Archive\" exported, its `0x00C8` made `0x00E9` "
                    "(\"from senders on my Exception List\") in the file, and imported; an ordinary message, one from someone "
                    "else with Kim in Cc, and one whose junk-mail property 0x1083 is 3 arrive", [made], True,
                    [session(stem, f"Mail{i}", [m], True, [tested(0xE9), holds(**{"Inbox": [], "Archive": [m.subject]})])
                     for i, m in enumerate(mails, 1)], window=imported_as(element_changed(0xC8, 0xE9, EXCEPTION_LIST)),
                    expect=[imported])]


# ----- actions ------------------------------------------------------------------------------------------------------

def windows_kept(emu) -> None:
    """A step: the result windows and the open windows' titles, kept as they are after the mail."""
    remember(emu)
    emu.state["windows"] = r2.top_windows(emu)


def asked_to_start(program: str) -> Check:
    """Outlook called ShellExecute with this program."""
    def check(got) -> List[str]:
        return [] if any(e[0] == "ShellExecute" and program.upper() in [str(x).upper() for x in e] for e in got["asked"]
                         ) else [f"{program} wasn't started: {got['asked']}"]
    return check


def action_ran(element: int) -> Check:
    """Outlook itself ran this action."""
    def check(got) -> List[str]:
        return [] if ["action", f"0x{element:04X}"] in [list(e[:2]) for e in got["ran"]] else [
            f"Outlook didn't run 0x{element:04X}: {got['ran']}"]
    return check


def played(path: str) -> Check:
    def check(got) -> List[str]:
        return [] if any(str(w).upper() == path.upper() for w, _ in got["sounds"]) else [f"sounds {got['sounds']}"]
    return check


def in_error(text: str) -> Check:
    """The Rules in Error window opened with one row, and this in its text."""
    def check(got) -> List[str]:
        rows = got["result_windows"].get("Rules in Error", (None, None, []))[2]
        return [] if len(rows) == 1 and text in rows[0][1] else [f"Rules in Error has {rows}"]
    return check


def turned_off(*actions: int) -> Check:
    """These actions failed, and no other: each left the rule with Enabled 0 and RunError 1, and each that worked with 1
    and 0."""
    def check(got) -> List[str]:
        ran = [list(e) for e in got["ran"] if e[0] in ("action", "failed", "worked")]
        want = [state for e in ran[::2] for state in [
            e, ["failed", 0, 1] if int(e[1], 16) in actions else ["worked", 1, 0]]]
        return [] if ran and ran == want else [f"the actions left {ran}, not {want}"]
    return check


def with_attachment(subject: str) -> Check:
    """The copy in Sent Items has an attachment (PidTagHasAttachments)."""
    def check(got) -> List[str]:
        found = [m["props"].get("0E1B000B") for m in got["messages"] if (m["folder"], m["subject"]) == ("Sent Items", subject)]
        return [] if found == [True] else [f"{subject!r} in Sent Items has PidTagHasAttachments {found}"]
    return check


def two_errors(got) -> List[str]:
    """Rules in Error has a row for each of two actions that failed."""
    rows = got["result_windows"].get("Rules in Error", (None, None, []))[2]
    return [] if len(rows) == 2 else [f"Rules in Error has {rows}"]


def no_error(got) -> List[str]:
    """The Rules in Error window didn't open."""
    return ["Rules in Error opened"] if "Rules in Error" in got["result_windows"] else []


def sent_as_attachment(got) -> List[str]:
    """The server sent Bob one new message (the model's; nothing says what subject a server gives it)."""
    to_bob = [m for m in got["sent"] if m["via"] == "bob" and m["class"] == "IPM.Note"]
    return [] if len(got["sent"]) == len(to_bob) == 1 else [f"sent {got['sent']}"]


def typed_reply(subject: str) -> c.Value:
    """o2000corpus_r1.server_reply with the subject alone, typed ahead in one go: a user who types quickly. The licence
    verification ends Outlook 2000 soon after the message window opens, and ended round 1's slower case."""
    def step(emu) -> None:
        for press in (c.keys(c.ALT, ord("J")), c.typed(subject), c.keys(0x1B)):
            press(emu)
    return c.Value([step], {"name": subject})


TEMPLATE = "C:\\TEMPLATES\\REPLY.OFT"
PROGRAM = "C:\\WINDOWS\\NOTEPAD.EXE"


def redirected(data: bytes) -> bytes:
    """A rules file with its one "forward as an attachment" (0x0147) made "redirect" (0x0144)."""
    old, new = (struct.pack("<II", element, 1) for element in (0x147, 0x144))
    assert data.count(old) == 1
    return data.replace(old, new)


def templates_folder(emu) -> None:
    """A step: the folder of the reply template, which the session's new machine doesn't have."""
    from .winapi import HANDLERS

    HANDLERS["CreateDirectoryA"][0](emu, emu.alloc_bytes(TEMPLATE.rsplit("\\", 1)[0].encode() + b"\0"), 0)


def sound_there(emu) -> None:
    """A step: the sound the rule plays, which the session's new machine doesn't have. Outlook looks for the file before
    it plays it (0x3A873F8D)."""
    emu.files["C:\\WINDOWS\\MEDIA\\DING.WAV"] = bytearray(b"RIFF\x04\x00\x00\x00WAVE")


def program_there(emu) -> None:
    """A step: a file at the path of the program the rule starts. It is one byte, and nothing runs it."""
    emu.files[PROGRAM] = bytearray(b"x")


def in_the_outbox(subject: str) -> Check:
    """Personal Folders: Outlook made a message with this subject to send (it waits in the Outbox for MAPI's spooler,
    which Outlook is ended before)."""
    def check(got) -> List[str]:
        there = [name for name in ("Outbox", "Sent Items") for s in got["folders"].get(name, []) if s == subject]
        return [] if there or subject in [m["subject"] for m in got["sent"]] else [f"no {subject!r}: {got['folders']}"]
    return check


def action_cases(pst: bool) -> List[Case]:
    """Each received action in a rule "with Budget in the subject" (o98corpus_r2.action_cases), and the ones Outlook
    2000 adds. "Budget review" arrives; the conditions' cases have a message the rule doesn't apply to."""
    from .o97corpus_r4y import template_saved

    target, where = (ARCHIVE, "Archive") if pst else (PROJECTS, "Projects")
    end = "" if pst else "_Server"
    budget = Mail("Budget review")
    from_lee = replace(budget, smtp_sender=SENT_TO)
    flagged = replace(budget, props={PR_FLAG_STATUS: 2, FLAG_REQUEST: "Follow up"})
    forwarded = in_the_outbox("FW: Budget review") if pst else sent("Budget review")
    ran = (lambda element: action_ran(element)) if pst else (lambda element: None)
    stays = holds(Inbox=["Budget review"])
    # each: (element, value, steps before the mail, the mail, checks, what it covers)
    table = [
        (0x12C, c.folder(target), [], budget, [holds(**{where: ["Budget review"], "Inbox": []})], f"move it to {where}"),
        (0x139, c.folder(target), [], budget, [holds(**{where: ["Budget review"]}), stays], f"move a copy to {where}"),
        (0x12D, None, [], budget, [holds(**{"Deleted Items": ["Budget review"], "Inbox": []})], "delete it"),
        (0x14A, None, [], budget, [holds(**{"Deleted Items": [], "Inbox": []}), action_ran(0x14A)],
         "permanently delete it"),
        # Outlook is ended before MSPST32.DLL has written Alice's contact to the Personal Folders file
        (0x12E, c.people(c.BOB if pst else c.ALICE), [], budget, [forwarded, stays],
         "forward it to " + ("Bob Jones" if pst else "Alice Example (an SMTP contact)")),
        (0x147, c.people(c.BOB), [], budget, [stays, no_error] + (
            [in_the_outbox("FW: Budget review"), with_attachment("FW: Budget review")] if pst else [sent_as_attachment]),
         "forward it to Bob Jones as an attachment"),
        (0x148, None, [], budget, [stays, action_ran(0x148), in_error("There are no printers set up")],
         "print it, with no printer on the machine"),
        (0x144, c.people(c.BOB), [], budget, [stays, in_error("The redirect action is not currently supported") if pst
                                             else sent("Budget review")], "redirect it to Bob Jones"),
        (0x12F, None, [templates_folder, template_saved(TEMPLATE)], from_lee,
         [stays, action_ran(0x12F), in_the_outbox("RE: Budget review")],
         f"reply using {TEMPLATE}, an Outlook template saved by Outlook's object model before the mail, which comes from "
         "lee@example.com, an Internet sender"),
        (0x130, None, [], budget, [stays, action_ran(0x130)], "notify me using \"New mail from the boss\""),
        (0x131, None, [], budget, [prop_is("Budget review", PR_FLAG_STATUS, 2)], "flag it for Follow up in 3 days"),
        (0x132, None, [], flagged, [prop_is("Budget review", PR_FLAG_STATUS, None)],
         "clear the Message flag, on Budget mail that arrives flagged (PR_FLAG_STATUS 2, PidLidFlagRequest \"Follow up\")"),
        (0x133, None, [], budget, [stays, action_ran(0x133), categorised("Budget review", "Business")],
         "assign it to the Business category"),
        (0x136, None, [sound_there], budget, [stays, played("C:\\WINDOWS\\MEDIA\\DING.WAV")], "play C:\\WINDOWS\\MEDIA\\DING.WAV"),
        (0x149, None, [program_there], budget, [stays, asked_to_start(PROGRAM)],
         f"start {PROGRAM}, a file of one byte, which the harness doesn't let run"),
        (0x137, None, [], budget, [prop_is("Budget review", PR_IMPORTANCE, 2)], "mark it as High importance"),
        (0x13F, None, [], budget, [action_ran(0x13F)], "perform the custom action Add Sender to Contacts (Microsoft's "
         "AdContac)"),
        (0x142, None, [], budget, [stays], "stop processing more rules, alone"),
    ]
    if not pst:  # offered only where there are server rules
        table.append((0x146, typed_reply("Away"), [], from_lee, [
            stays, holds(**{"Inbox (associated)": ["Away"]}), sent("Away")], "have server reply using a message "
                      "with the subject \"Away\"; the mail comes from lee@example.com, an Internet sender"))
    out = []
    for element, value, before, mail, checks, text in table:
        name = f"Run_0x{element:04X}{end}"
        stem = f"{PREFIX}_Actions_{name}"
        value = value if value is not None else r1.plain(element)
        window, more = [], {}
        rule = RuleSpec([BUDGET], [(element, value)], name=f"Element 0x{element:04X}")
        if pst and element == 0x144:
            # Redirect isn't offered with Personal Folders the default store: the rule is made with 0x0147, which has
            # the same parameter, and comes from a file changed to 0x0144
            rule, imported = RuleSpec([BUDGET], [(0x147, value)], name=rule.name), c.expected(rule)
            window, more = imported_as(redirected), {"expect": [imported]}
        elif element == 0x146:
            more = {"answers": {"save changes": c.IDYES}}
        # New Messages of Interest stays in front; a click in the explorer gives it the activation back
        after = [] if pst else [windows_kept] + ([click_main_window] if element == 0x130 else [])
        ends = {}
        if element == 0x13F:
            after = [waited(30)]
            if not pst:  # AdContac ends Outlook, as it does Outlook 98 (o98corpus_r2.ends_by_abort)
                ends = {"ends": "ExitProcess(3)"}
        out.append(running(name, "Actions", f"\"with Budget in the subject, {text}\"; \"Budget review\" arrives"
                           + ("; the rule is imported from a file, made from an export with `0x0147`, because the Rules "
                              "Wizard doesn't offer `0x0144` with Personal Folders the default store" if window else ""),
                           [rule], pst, [session(stem, "Mail", [mail], pst, checks, before=before, after=after,
                                                 **ends)],
                           window, **more))
    out.append(stop_case(pst, budget, end))
    return out


def stop_case(pst: bool, budget: Mail, end: str) -> Case:
    name = f"Run_Stop_TwoRules{end}"
    first = RuleSpec([BUDGET], [BUSINESS, (0x142, None)], name="First")
    second = RuleSpec([BUDGET], [(0x137, c.importance(2))], name="Second")
    return running(name, "Actions", "two rules for Budget mail, the first in the list \"assign it to the Business category\" "
                   "and \"stop processing more rules\", the second \"mark it as High importance\"; Budget mail arrives: the "
                   "second doesn't run", [second, first], pst,
                   [session(f"{PREFIX}_Actions_{name}", "Mail", [budget], pst,
                            [prop_is_not("Budget review", PR_IMPORTANCE, 2), action_ran(0x142),
                             categorised("Budget review", "Business")])])


# ----- rules for sent mail -------------------------------------------------------------------------------------------

def object_model_send(to: str, subject: str, *prepare: Callable, body: str = "Hi there") -> Callable:
    """A step: a message made and sent by a program through Outlook's own object model: CreateItem(olMailItem), To,
    Subject, Body, Send. Outlook 98's round typed it in Outlook's form (o97corpus_run.send), but the licence
    verification ends Outlook 2000 when its message window opens. Each of `prepare` is given the item before Send."""
    def step(emu) -> None:
        from . import com

        item = com.create_object(emu, "Outlook.Application").call("CreateItem", 0)
        for name, value in (("To", to), ("Subject", subject), ("Body", body)):
            item.put(name, value)
        for change in prepare:
            change(item)
        item.call("Send")
    return step


def item_put(name: str, value) -> Callable:
    """The item's property `name` set (Importance, Sensitivity, Categories, MessageClass: MailItem's, in Outlook 2000's
    object model)."""
    return lambda item: item.put(name, value)


def notes_attached(item) -> None:
    """Attachments.Add of a text file."""
    item.emu.files["C:\\NOTES.TXT"] = bytearray(b"Notes")
    item.get("Attachments").call("Add", "C:\\NOTES.TXT")


def by(author: str) -> Callable:
    """UserProperties.Add("Author", olText = 1, AddToFolderFields = False, DisplayFormat = 1) and its value: a named
    property of the message (PS_PUBLIC_STRINGS)."""
    return lambda item: item.get("UserProperties").call("Add", "Author", 1, False, 1).put("Value", author)


def sent_with(subject: str, tag: int, value) -> Check:
    """The message sent with this subject has the property `tag` equal to `value`."""
    def check(got) -> List[str]:
        values = [m["props"].get(f"{tag:08X}") for m in got["sent_messages"]
                  if m["props"].get(f"{PR_SUBJECT:08X}") == subject]
        return [] if values and all(v == value for v in values) else [f"{subject!r} went with 0x{tag:08X} {values}"]
    return check


def only_budget(tag: int, value) -> Check:
    """"Budget numbers" was sent with this property, and "Lunch plans" with another value or without it."""
    def check(got) -> List[str]:
        other = [m["props"].get(f"{tag:08X}") for m in got["sent_messages"]
                 if m["props"].get(f"{PR_SUBJECT:08X}") == "Lunch plans"]
        return sent_with("Budget numbers", tag, value)(got) + (
            [f"'Lunch plans' went with 0x{tag:08X} {other}"] if value in other else [])
    return check


def only_budget_categorised(got) -> List[str]:
    """"Budget numbers" was sent in the category Business, and "Lunch plans" wasn't."""
    marked = {m["props"].get(f"{PR_SUBJECT:08X}") for m in got["sent_messages"] if ["Business"] in m["props"].values()}
    return [] if marked == {"Budget numbers"} else [f"sent in Business: {marked}"]


def copied_to_bob(got) -> List[str]:
    """Bob Jones was a recipient of "Budget numbers" and not of "Lunch plans"."""
    copied = {m["subject"] for m in got["sent"] if "Bob Jones" in m.get("to", [])}
    return [] if copied == {"Budget numbers"} else [f"sent to Bob Jones: {copied}"]


def deferred_30_minutes(got) -> List[str]:
    """PR_DEFERRED_DELIVERY_TIME of "Budget numbers" is 30 minutes, to the nearest one, after it was submitted; "Lunch
    plans" has none."""
    after = {m["props"].get(f"{PR_SUBJECT:08X}"): round((m["props"]["000F0040"] - m["props"]["00390040"]) / 600_000_000)
             for m in got["sent_messages"] if "000F0040" in m["props"]}
    return [] if after == {"Budget numbers": 30} else [f"deferred by, in minutes: {after}"]


def sent_cases() -> List[Case]:
    """Rules for sent mail (o98corpus_r2.sent_cases): "with Budget in the subject" and an action, or a condition or
    exception and "mark it as High importance"; two messages sent through Outlook's object model."""
    out = []

    def add(element: int, rule: RuleSpec, text: str, mails, checks, options={}, **more) -> None:
        name = f"Run_0x{element:04X}_Sent"
        steps = [step for to, subject, *how in mails
                 for step in (object_model_send(to, subject, *how, **options.get(subject, {})), c.settled())]
        stem = f"{PREFIX}_SentRules_{name}"
        out.append(running(name, "SentRules", f"a rule for sent messages, {text}; " + " and ".join(
            f"\"{subject}\" to {to}" for to, subject, *_ in mails) + " sent through Outlook's object model", [rule], False,
            [session(stem, "Mail", [], False, checks, after=steps, **more)]))

    both = [(SENT_TO, "Budget numbers"), (SENT_TO, "Lunch plans")]
    went = sent("Budget numbers", "Lunch plans")
    for element, value, check, text in [
            (0x139, c.folder(["Mailbox - kim", "Projects"]), holds(Projects=["Budget numbers"]), "move a copy to Projects"),
            (0x131, None, only_budget(PR_FLAG_STATUS, 2), "flag it for Follow up in 3 days"),
            (0x133, None, only_budget_categorised, "assign it to the Business category"),
            (0x137, None, only_budget(PR_IMPORTANCE, 2), "mark it as High importance"),
            (0x138, None, only_budget(r2.PR_SENSITIVITY, 3), "mark it as Confidential"),
            (0x13A, None, only_budget(r2.PR_READ_RECEIPT_REQUESTED, True), "notify me when it is read"),
            (0x13B, None, only_budget(r2.PR_ORIGINATOR_DELIVERY_REPORT_REQUESTED, True),
             "notify me when it is delivered"),
            (0x13C, c.people(c.BOB), copied_to_bob, "Cc the message to Bob Jones"),
            (0x13E, None, deferred_30_minutes, "defer delivery by 30 minutes"),
            (0x13F, None, None, "perform the custom action Add Sender to Contacts"),  # ends Outlook
            (0x142, None, None, "stop processing more rules, alone")]:
        rule = RuleSpec([BUDGET], [(element, value if value is not None else r1.plain(element))], event="sent",
                        name=f"Element 0x{element:04X}")
        # AdContac compares a value with a string at a pointer it never set (ADCONTAC.DLL+0x1C29), since the message has no
        # sender before it is submitted: an access violation, which ends Outlook
        checks, more = ([went, check], {}) if element != 0x13F else ([], {"ends": "ExitProcess(3221225477)"})
        add(element, rule, f"\"with Budget in the subject, {text}\"", both, checks + [action_ran(element)], **more)
    high, confidential = (0x137, c.importance(2)), (0x138, r1.plain(0x138))
    report, long_ = {"Numbers": {"body": "The report is attached."}}, {"Long": {"body": r2.LONG_BODY}}
    lunch = (SENT_TO, "Lunch plans")
    for element, exception, value, yes, no, *options in [
            (0xCC, 0x1F8, c.people(c.BOB), ("bob", "To Bob"), (SENT_TO, "To Lee")),
            (0xE5, 0x211, c.words("example.org"), ("lee@example.org", "To Lee org"), (SENT_TO, "To Lee com")),
            (0xCD, 0x1F9, None, (SENT_TO, "Monthly report"), (SENT_TO, "Lunch plans")),
            (0xCF, 0x1FB, None, (SENT_TO, "Monthly report"), (SENT_TO, "Lunch plans")),
            (0xCE, 0x1FA, None, (SENT_TO, "Numbers"), lunch, report),
            (0xD2, 0x1FE, None, (SENT_TO, "High", item_put("Importance", 2)), lunch),
            (0xD3, 0x1FF, None, (SENT_TO, "Confidential", item_put("Sensitivity", 3)), lunch),
            (0xD7, 0x203, None, (SENT_TO, "Business", item_put("Categories", "Business")), lunch),
            (0xDE, 0x20A, None, (SENT_TO, "Attached", notes_attached), lunch),
            (0xDF, 0x20B, None, (SENT_TO, "By Kim", by("Kim Ellis")), (SENT_TO, "By Bob", by("Bob Jones"))),
            (0xE0, 0x20C, None, (SENT_TO, "Long"), lunch),
            (0xE4, 0x210, None, (SENT_TO, "Vacation", item_put("MessageClass", "IPM.Note.Vacation")), lunch)]:
        for ident in (element, exception):
            under_test = (ident, value if value is not None else r1.plain(ident))
            # A rule on the importance marks the sensitivity, and any other rule the importance
            action, tag, mark, none, text = (
                (confidential, r2.PR_SENSITIVITY, 3, 0, "Confidential") if element == 0xD2 else
                (high, PR_IMPORTANCE, 2, 1, "High importance"))
            rule = RuleSpec([under_test] if ident == element else [], [action], [] if ident == element else [under_test],
                            event="sent", name=f"Element 0x{ident:04X}")
            marked, plain_ = (yes, no) if ident == element else (no, yes)
            if element == 0xE0:
                # The condition reads PR_MESSAGE_SIZE, which the model server doesn't keep (o98corpus_r2's Test 0xE0), and
                # MSPST32.DLL does: Personal Folders is the default store, and each message is sent in its own session
                name = f"Run_0x{ident:04X}_Sent"
                out.append(running(name, "SentRules", f"a rule for sent messages, `0x{ident:04X}` and \"mark it as {text}\"; "
                                   "\"Long\", with a body of about 20 KB, and \"Lunch plans\" sent through Outlook's object "
                                   "model, in a session each", [rule], True, [
                                       session(f"{PREFIX}_SentRules_{name}", subject.split()[0], [], True,
                                               [prop_is(subject, tag, mark if subject == marked[1] else none), tested(ident)],
                                               after=[object_model_send(to, subject, **how), c.settled()])
                                       for (to, subject), how in ((yes, long_["Long"]), (no, {}))]))
                continue
            add(ident, rule, f"`0x{ident:04X}` and \"mark it as {text}\"", [yes, no],
                [sent_with(marked[1], tag, mark), sent_with(plain_[1], tag, none), tested(ident)],
                options=options[0] if options else {})
    return out


# ----- Rules in Error, and the server --------------------------------------------------------------------------------

def template_gone(emu) -> None:
    emu.files.pop(TEMPLATE.upper(), None)


def archive_deleted(emu) -> None:
    """A session's setup: Archive deleted from Personal Folders by another MAPI program before Outlook starts. Deleted
    while Outlook 2000 runs, the licence verification ends it before the mail."""
    from . import realmapi as rm

    rm.initialize(emu)
    session = rm.logon(emu, "Outlook")
    store = rm.default_store(emu, session)
    top = rm.ipm_subtree(emu, store)
    row = next(r for r in rm.subfolders(emu, top) if r[rm.PR_DISPLAY_NAME] == "Archive")
    rm.delete_folder(emu, top, row[rm.PR_ENTRYID])
    rm.logoff(emu, session)
    rm.uninitialize(emu)


def error_cases() -> List[Case]:
    """Rules whose action fails (o98corpus_r2.error_cases, o98corpus_r3d.failing_cases): the folder or the reply
    template deleted, then Budget mail. The licence verification ends Outlook before it can save the rules again, so the
    files are from before the mail, and what the failure did to the rule is read as Outlook runs it (watching)."""
    out = []
    for pst in (True, False):
        target, where = (ARCHIVE, "Archive") if pst else (PROJECTS, "Projects")
        gone = [delete_mailbox_folder(where)]
        for name, actions, before, text in [
                ("MissingFolder", [(0x12C, c.folder(target))], gone, f"move it to {where}\"; {where} deleted"),
                ("MissingFolder_AndCategory", [(0x12C, c.folder(target)), BUSINESS], gone,
                 f"move it to {where} and assign it to the Business category\"; {where} deleted"),
                ("CopyMissingFolder", [(0x139, c.folder(target))], gone, f"move a copy to {where}\"; {where} deleted"),
                ("MissingTemplate", [(0x12F, r1.plain(0x12F))], [template_gone],
                 f"reply using {TEMPLATE}\"; there is no such file"),
                ("Several", [(0x139, c.folder(target)), (0x148, None), (0x130, r1.plain(0x130))], gone,
                 f"move a copy to {where}, print it and notify me\"; {where} deleted, and there is no printer")]:
            case = f"Error_{name}" + ("" if pst else "_Server")
            stem = f"{PREFIX}_RulesInError_{case}"
            rule = RuleSpec([BUDGET], actions, name="Budget")
            after = [] if pst else [c.settled(), windows_kept, r2.results_closed]
            more = {}
            if pst and before == gone:
                before, more = [], {"setup": archive_deleted}
            stays = holds(Inbox=["Budget review"])
            here = pst or name.endswith("Category") or name == "Several"  # Outlook runs a client-only rule itself
            if name == "MissingTemplate":
                checks = [stays, no_error, turned_off()]
            elif name == "Several":  # "notify me" runs last, so the rule is on again after it
                checks = [stays, turned_off(0x139, 0x148), two_errors]
            else:
                checks = [stays, in_error(f'to the "{where}" folder.' if here else "Folder to move/copy to doesn't exist")]
                checks += [turned_off(actions[0][0])] if here else []
            out.append(running(case, "RulesInError", f"\"with Budget in the subject, {text}, then Budget mail arrives",
                               [rule], pst, [session(stem, "Mail", [Mail("Budget review")], pst, checks, before=before,
                                                     after=after, **more)]))
    return out


def categorised(subject: str, category: str) -> Check:
    """The message has the category: one of its named properties is the list with it alone (Keywords)."""
    def check(got) -> List[str]:
        found = [m for m in got["messages"] if m["subject"] == subject]
        return [] if any([category] in m["props"].values() for m in found) else [f"{subject!r} isn't in {category}"]
    return check


def rules_noted(stem: str):
    """A check on the first session: what the server holds, and the dialogs shown."""
    def check(emu, built) -> List[str]:
        r2._note(stem, shown=built.messages, server_rules=r2.server_rows(emu),
                 dialogs=[e[1] for e in emu.events if e[0] == "DialogBox"], windows=r2.top_windows(emu))
        return []
    return check


def server_cases() -> List[Case]:
    """What "Update server" uploads at each of its values, Outlook started again with the server's rules or with others
    there, and deferred action messages left while Outlook wasn't running (o98corpus_r2.server_cases)."""
    wizard = list(o2000corpus.OUTLOOK2000.rules_wizard)
    move = RuleSpec([BUDGET], [(0x12C, c.folder(PROJECTS))], name="To Projects")
    copy = RuleSpec([BUDGET], [(0x139, c.folder(PROJECTS))], name="Copy to Projects")
    category = RuleSpec([BUDGET], [BUSINESS], name="Category")
    budget, seen_ = Mail("Budget review"), [o2000corpus.assistant_seen]

    def stem(name: str) -> str:
        return f"{PREFIX}_Server_{name}"

    def made(name: str, rule: RuleSpec, text: str, window: List[Callable], **more) -> Case:
        return Case(name, "Server", f"{IN_MAILBOX.split(',')[0]}: {text}", [rule], window + seen_,
                    check=rules_noted(stem(name)), **more)

    def again(name: str, source: str, text: str, *steps: Callable, start=None, check=None, **more) -> Case:
        return Case(name, "Server", f"Outlook started again after {source}, {text}", [], [*steps, *seen_],
                    start=start, starts_with=source, check=check or rules_noted(stem(name)), **more)
    return [
        made("Update_Automatically", move, "\"with Budget in the subject, move it to Projects\", and OK, with Update server "
             "Automatically, its default", []),
        made("Update_Manually", move, "the same rule; Options, Update server Manually, OK; OK: what reaches the server; "
             "then, in another session, Budget mail arrives", list(MANUALLY),
             later=[session(stem("Update_Manually"), "Mail", [budget], False, export=False)]),
        made("Update_Now", move, "the same rule; Options, Update server Manually, Update Now, OK; OK: what reaches the "
             "server", [c.click(c.OPTIONS), c.click(c.UPDATE_MANUALLY), c.click(UPDATE_NOW), c.click(c.IDOK)]),
        made("Update_BackToAutomatically", move, "the same rule; Options, Update server Manually, OK; Options, "
             "Automatically, OK; OK: what reaches the server",
             list(MANUALLY) + [c.click(c.OPTIONS), c.click(c.UPDATE_AUTOMATICALLY), c.click(c.IDOK)]),
        made("Upload_Copy", copy, "\"with Budget in the subject, move a copy to Projects\", and OK", []),
        made("Upload_Category", category, "\"with Budget in the subject, assign it to the Business category\" "
             "(client-only), and OK; then, in another session, the category is run on Budget mail delivered while Outlook "
             "wasn't running", [],
             later=[session(stem("Upload_Category"), "WhileClosed", [], False, [categorised("Budget review", "Business")],
                            after=[c.settled()],
                            server_setup=r2._deliver_while_closed("Budget review"))]),
        again("Start_ReadBack", "Update_Automatically", "with the rules it uploaded on the server: whether the Rules Wizard "
              "opens with no question", expect=[c.expected(move)]),
        again("Start_Conflict_Client", "Update_Automatically", "with no rules on the server (a new server): the client's "
              "and the server's rules differ when the Rules Wizard opens; Client", start=wizard + [c.click(c.CONFLICT_CLIENT)],
              server_from="", expect=[c.expected(move)]),
        again("Start_Conflict_Server", "Update_Automatically", "with Upload_Copy's server (\"move a copy to Projects\", "
              "uploaded in another session): the client's and the server's rules differ when the Rules Wizard opens; Server",
              start=wizard + [c.click(c.CONFLICT_SERVER)], server_from="Upload_Copy", expect=[c.expected(copy)]),
        # Client left the local rules and the server's with the time of rules never saved (-109205.0)
        again("Start_After_Client", "Start_Conflict_Client", "with the rules it uploaded for Client on the server: whether "
              "the Rules Wizard opens with no question", expect=[c.expected(move)]),
        again("Start_After_Server", "Start_Conflict_Server", "with the rules it uploaded for Server on the server: whether "
              "the Rules Wizard opens with no question", expect=[c.expected(copy)]),
    ]


class NobodyToo(Mail):
    """A message whose second To recipient has a display name and PR_RECIPIENT_TYPE alone, no address type."""

    def step(self, settle: bool = True) -> Callable:
        from .o97corpus_run import PR_DISPLAY_NAME, PR_RECIPIENT_TYPE

        return r2.arrive(self.subject, self.sender, self.to, self.cc, self.extra, settle=settle, resolved=True,
                         rows=[{PR_DISPLAY_NAME: "Nobody", PR_RECIPIENT_TYPE: 1}])


def old_bug_cases() -> List[Case]:
    """What makes some of Outlook 97's and 98's bugs appear when rules run (OutlookBugs.md, sections 7 and 10;
    o98corpus_r3e), and two things a rule can name that aren't there when it runs."""
    def stem(name: str) -> str:
        return f"{PREFIX}_OldBugs_{name}"

    forward = RuleSpec([BUDGET], [(0x12E, c.people(c.BOB))], name="Forward")
    category = RuleSpec([BUDGET], [BUSINESS], name="Category")
    once, nobody = "Run_Forward_Once", "Run_Recipient_NoAddressType"
    contact, sound = "Run_Forward_NoContact", "Run_Sound_Missing"
    budget = Mail("Budget review")

    def one_forward(got) -> List[str]:
        return [] if [m["subject"] for m in got["sent"]] == ["Budget review"] else [f"sent {got['sent']}"]
    return [
        running(once, "OldBugs", "\"with Budget in the subject, forward it to Bob Jones\", which the server runs, and a rule "
                "for the same mail that Outlook runs, \"assign it to the Business category\"; Budget mail arrives and is "
                "forwarded once", [forward, category], False,
                [session(stem(once), "Mail", [budget], False,
                         [one_forward, action_ran(0x133), categorised("Budget review", "Business")])]),
        running(nobody, "OldBugs", "\"sent to Bob Jones, assign it to the Business category\"; mail to Bob arrives, with one "
                "more recipient that has only a display name and PR_RECIPIENT_TYPE",
                [RuleSpec([(0xCC, c.people(c.BOB))], [BUSINESS], name="To Bob")], True,
                [session(stem(nobody), "Mail", [NobodyToo("Budget review", to=("bob",))], True,
                         [tested(0xCC), categorised("Budget review", "Business")])]),
        running(contact, "OldBugs", "\"with Budget in the subject, forward it to Alice Example\", a contact in Personal "
                "Folders that isn't there when Budget mail arrives (Outlook was ended before MSPST32.DLL wrote it to the "
                "file): Outlook ends with an access violation", [RuleSpec([BUDGET], [(0x12E, c.people(c.ALICE))],
                                                                          name="Forward")], True,
                [session(stem(contact), "Mail", [budget], True, [action_ran(0x12E)], ends="ExitProcess(3221225477)")]),
        running(sound, "OldBugs", "\"with Budget in the subject, play C:\\WINDOWS\\MEDIA\\DING.WAV\"; there is no such file "
                "when Budget mail arrives: nothing is played or shown", [RuleSpec([BUDGET], [(0x136, r1.plain(0x136))],
                                                                                  name="Sound")], True,
                [session(stem(sound), "Mail", [budget], True, [action_ran(0x136), no_error, not_played])]),
    ]


def not_played(got) -> List[str]:
    """No sound file was asked for."""
    return [f"played {w}" for w, _ in got["sounds"] if str(w).upper().endswith(".WAV")]


def restamped(stamp: int) -> Callable:
    """A setup: the version stamp of Outlook's own rules file changed on the disk before it starts."""
    def setup(emu) -> None:
        data = emu.files[o2000corpus.OUTLOOK2000.rules_file.upper()]
        data[:4] = struct.pack("<I", stamp)
    return setup


def stamp_cases() -> List[Case]:
    """Outlook started with its own rules file stamped 980412 or 980414, one below and one above its own 980413
    (o2000corpus_r1 imported such files)."""
    move = c.expected(RuleSpec([BUDGET], [(0x12C, c.folder(PROJECTS))], name="To Projects"))
    return [Case(f"Own_Stamp{stamp}", "Versions", "Outlook started again after Update_Automatically, with the version stamp "
                 f"of its own rules file changed to {stamp} on the disk", [], [o2000corpus.assistant_seen], expect=[move],
                 starts_with="Update_Automatically", profile_setup=restamped(stamp),
                 check=rules_noted(f"{PREFIX}_Versions_Own_Stamp{stamp}")) for stamp in (980412, 980414)]


def cases() -> List[Case]:
    return (condition_cases(True) + condition_cases(False) + word_cases(True) + word_cases(False)
            + exception_list_cases() + action_cases(True) + action_cases(False) + sent_cases() + error_cases()
            + server_cases() + stamp_cases() + old_bug_cases())


SECTIONS = {
    "Conditions": "Each received condition in a rule that moves the message. In the plain cases Personal Folders is "
                  "the default store, so Outlook 2000 downloads the mail and runs the rule there; Update server is "
                  "Manually, and a message that matches goes to Archive. In the `_Server` cases the mailbox is the "
                  "default store and the rule is uploaded: the server runs it, or sends a deferred action message that "
                  "Outlook runs, and a message that matches goes to Projects. The `Run_Words` cases have a condition "
                  "with two words.",
    "Actions": "Each received action in a rule \"with Budget in the subject\", in Personal Folders (run by Outlook "
               "2000) and, in the `_Server` cases, in the mailbox with the rules uploaded; \"Budget review\" arrives.",
    "SentRules": "Rules for sent messages: messages a program sends through Outlook 2000's object model and the "
                 "Exchange server. Outlook 2000 is ended when its own message window opens.",
    "RulesInError": "Rules whose action fails as Outlook 2000 or the server runs it: what Outlook shows. The "
                    "files were saved before the mail came, because Outlook was ended before it could save them again.",
    "Server": "The rules on the Exchange server: what each \"Update server\" setting uploads, Outlook started again "
              "with the server's rules, with none or with others there, and a deferred action message left while it "
              "wasn't running.",
    "Exceptions": "Each received exception, run as the conditions are, in a rule \"with Budget in the subject\": the "
                  "message the exception matches stays in the Inbox, and the other is moved.",
}

SECTIONS["OldBugs"] = ("What makes some of Outlook 97's and 98's bugs appear when rules run, and rules that name a contact "
                       "or a sound that isn't there.")
SECTIONS["Versions"] = "Outlook 2000's own rules file with another version stamp, read as it starts."

INTRO = list(o2000corpus.INTRO) + [
    "This is the second round: Outlook 2000's rules run on mail that arrives and mail it sends, and what it puts on "
    "the Exchange server. Each case's `check` says what happened to the messages.", "",
    "There is no product key, so Office's licence verification ends Outlook 2000 (MSO9.DLL's TerminateProcess) a few "
    "seconds of the machine's time after it starts to work, and the harness doesn't change that. The rules of a case "
    "are made and saved in one session of Outlook, and the mail arrives in later ones, each started on a new machine "
    "with the rules file, profile, Personal Folders file and server the first left. `endedItself` lists the sessions "
    "the verification ended. The files are the first session's, or a later one's when Outlook lived long enough to "
    "export the rules and save them again after the mail.", ""]

ROUND2 = replace(o2000corpus.OUTLOOK2000, module="windowsharness.o2000corpus_r2", cases=cases, intro=INTRO,
                 sections=SECTIONS)
CORPUS = ROUND2


if __name__ == "__main__":
    from windowsharness import o2000corpus_r2  # the package's module, whose functions --jobs's workers find

    sys.exit(c.main(corpus=o2000corpus_r2.ROUND2))
