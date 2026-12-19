"""Outlook 97 corpus cases where Outlook 97's own client rules run on mail: rules made in the Rules Wizard and saved
with OK, then mail arriving at the Exchange server while Outlook runs (the server tells EMSMDB32, whose new-mail
notification starts the rules), or a message written in Outlook's own form and sent (OnSubmit and OnWriteComplete
start the rules for sent messages). They are in the corpus's Options section, with the deferred action messages
Outlook handles as it starts (DAM_Waiting). Tools > Rules Wizard... then opens the window again, and the case ends as
o97corpus's do: Export Rules and OK, which saves the rules as they are now (a rule an action failed for is off).

Each case's `check` says what happened to the messages: the folder each is in on the server, its categories
(the Keywords named property), the recipients of what was sent, and Outlook's own windows ("Rules in Error" and
"New Messages of Interest").

The mail is as the Exchange server model delivers it (exchange.ExchangeServer.deliver): its sender and represented
sender are a mailbox's (ExchangeServer.sender), and its recipient table holds the mailboxes it was sent to, as EX
recipients with their DN (MS-OXCDATA 2.8.3's X500DN RecipientRow). MS-OXOMSG makes PidTagMessageToMe,
PidTagMessageCcMe and PidTagMessageRecipientMe optional (2.2.1.17-2.2.1.19) and doesn't say who sets the
PidTagReceivedBy* properties, so the model sets none of them; `received_by` gives them for the cases about them.

Outlook's own rule upload is left as a user leaves it (Update server: Automatically) except where a case says
"Manually": then no rule goes to the server, so the client runs every rule, the server-runnable ones included.
"""

from __future__ import annotations

import struct
from typing import Callable, Dict, List, Optional, Sequence

from . import user32
from .o97corpus import (ALICE, ALT, BOB, CTRL, DELETE_IT, IDOK, MAILBOX_PATH, OPTIONS, RULES_WIZARD, SENT_DIRECTLY,
                        TAB, UPDATE_MANUALLY, WINDOW_DESCRIPTION, Built, Case, RuleSpec, categories, click, click_text,
                        expected, flag_listed, folder, settled, keys, message, people, toggle, typed, words)

PS_PUBLIC_STRINGS = struct.pack("<IHH", 0x00020329, 0, 0) + bytes.fromhex("c000000000000046")
PR_SUBJECT, PR_BODY, PR_RECIPIENT_TYPE = 0x0037001E, 0x1000001E, 0x0C150003
PR_DISPLAY_NAME, PR_ADDRTYPE, PR_EMAIL_ADDRESS, PR_SEARCH_KEY, PR_ENTRYID = (0x3001001E, 0x3002001E, 0x3003001E,
                                                                            0x300B0102, 0x0FFF0102)
PR_MESSAGE_TO_ME, PR_MESSAGE_CC_ME, PR_MESSAGE_RECIP_ME = 0x0057000B, 0x0058000B, 0x0059000B
# PidTagReceivedBy* (MS-OXOMSG 2.2.1.36-2.2.1.40) and PidTagReceivedRepresenting* (2.2.1.23-2.2.1.27)
RECEIVED_BY = {"ENTRYID": 0x003F0102, "NAME": 0x0040001E, "SEARCH_KEY": 0x00510102, "ADDRTYPE": 0x0075001E,
               "EMAIL": 0x0076001E}
RCVD_REPRESENTING = {"ENTRYID": 0x00430102, "NAME": 0x0044001E, "SEARCH_KEY": 0x00520102, "ADDRTYPE": 0x0077001E,
                     "EMAIL": 0x0078001E}
MANUALLY = [click(OPTIONS), click(UPDATE_MANUALLY), click(IDOK)]  # Options: Update server Manually, OK
WS_CHILD = 0x40000000
RULES_IN_ERROR, NEW_MESSAGES = "Rules in Error", "New Messages of Interest"
BUDGET = (0xCD, words("Budget"))  # "with Budget in the subject"
BUSINESS = (0x133, categories("Business", "Business"))  # "assign it to the Business category", client-only


# ----- the server and its mail ------------------------------------------------------------------------------------

def server_of(emu):
    """The Exchange server Outlook talks to, found from the emulator (o97corpus run as a program, or in --jobs
    workers, is another copy of the module, with its own world)."""
    from . import exchange, rpcrt4

    return next(s for s in rpcrt4._servers(emu).values() if isinstance(s, exchange.ExchangeServer))


def _mailbox(server, alias: str):
    return next(m for m in server.mailboxes if m.alias == alias)


def recipient(server, alias: str, kind: int = 1, resolved: bool = False) -> dict:
    """A mailbox as a row of a delivered message's recipient table: its display name, EX and its DN, and
    PR_RECIPIENT_TYPE (1 MAPI_TO, 2 MAPI_CC). `resolved` adds the PR_ENTRYID and PR_SEARCH_KEY of its directory
    entry (as ExchangeServer.sender gives them), which the sender's client puts on a recipient it resolved in the
    address book."""
    m = _mailbox(server, alias)
    row = {PR_DISPLAY_NAME: m.display_name, PR_ADDRTYPE: "EX", PR_EMAIL_ADDRESS: server.dn(m), PR_RECIPIENT_TYPE: kind}
    if resolved:
        entry = server.sender(m)
        row.update({PR_ENTRYID: entry["ENTRYID"], PR_SEARCH_KEY: entry["SEARCH_KEY"]})
    return row


def received_by(server, alias: str) -> dict:
    """The receiving mailbox owner as MS-OXOMSG's actual recipient (PidTagReceivedBy*, 2.2.1.36-2.2.1.40: the
    receiver's address type and address as a RecipientRow has them, its address book entry ID, name and search
    key) and, receiving on their own behalf, as the represented recipient too (PidTagReceivedRepresenting*,
    2.2.1.23-2.2.1.27: "identical to" the PidTagReceivedBy* values). The values are the mailbox's directory entry,
    as ExchangeServer.sender gives the same user as a sender. The server sets them on delivery: MAPI's reference
    for PR_RECEIVED_BY_ENTRYID says it "must be set by the incoming transport provider", which for an Exchange
    mailbox is the server that delivers the message."""
    owner = server.sender(_mailbox(server, alias))
    props = {RECEIVED_BY[k]: v for k, v in owner.items()}
    props.update({RCVD_REPRESENTING[k]: v for k, v in owner.items()})
    return props


def arrive(subject: str, sender: str = "bob", to: Sequence[str] = ("kim",), cc: Sequence[str] = (),
           extra: Optional[Callable] = None, settle: bool = True, then: Optional[Callable] = None,
           attachments: Sequence[dict] = (), resolved: bool = False, rows: Sequence[dict] = ()):
    """A step: mail from mailbox `sender` to Kim arriving at the Exchange server while Outlook runs (its sender and
    represented sender the sender's mailbox, as the server makes them; recipients `to` and `cc`, MAPI_TO and
    MAPI_CC), and, with `settle`, Outlook settled after it (o97corpus.settled: it has taken the new-mail
    notification and run its rules).
    `resolved` gives each recipient row its entry ID and search key (`recipient`), and `rows` are more recipient
    rows, after those. `extra(server)` gives more
    properties; `attachments` are the properties of each of its attachments, numbered
    from 0; `then(server, message)` is done at once after delivery, before Outlook has had the notification. The
    message is kept in emu.state["arrived"] by its subject."""
    def step(emu):
        from . import exstore

        server = server_of(emu)
        props = {PR_SUBJECT: subject, PR_BODY: "The numbers are attached."}
        for names in (exstore.SENDER, exstore.SENT_REPRESENTING):
            props.update({names[k]: v for k, v in server.sender(_mailbox(server, sender)).items()})
        if extra is not None:
            props.update(extra(server))
        table = ([recipient(server, a, 1, resolved) for a in to] + [recipient(server, a, 2, resolved) for a in cc]
                 + [dict(r) for r in rows])
        made = server.deliver("kim", props, table,
                              [exstore.Attachment(n, None, dict(a)) for n, a in enumerate(attachments)])
        emu.state.setdefault("arrived", {})[subject] = made
        if then is not None:
            then(server, made)
        return settled() if settle else None
    return step


def deleted_by_another_client(server, message) -> None:
    """Kim's message deleted by another client of the mailbox (RopDeleteMessages on its folder, MS-OXCMSG
    2.2.3.? / MS-OXCROPS 2.2.4.11): gone from the folder, and each session told, as exstore's RopDeleteMessages
    tells them (TableRowDeleted and ObjectDeleted)."""
    folder = message.folder
    folder.messages.remove(message)
    for session in server.all_sessions():
        session.row_deleted(folder, message.mid)
        session.message_gone(folder, message.mid)
        server.wake(session)


def send(to: str, subject: str, body: str = "Hi there") -> List[Callable]:
    """Steps: a new message in Outlook's own form (Ctrl+N), `to` typed in To, Subject and the body (Tab to Cc, to
    Subject, to the body), sent (Alt+S)."""
    return [keys(CTRL, ord("N")), typed(to), keys(TAB), keys(TAB), typed(subject), keys(TAB), typed(body),
            keys(ALT, ord("S"))]


def delete_mailbox_folder(name: str):
    """A step: a folder of Kim's mailbox (under Top of Information Store) deleted through MAPI, as in Outlook's
    folder list."""
    def step(emu):
        from . import realmapi as rm

        store = rm.default_store(emu, rm.shared_session(emu))
        top = rm.ipm_subtree(emu, store)
        row = next(r for r in rm.subfolders(emu, top) if r[rm.PR_DISPLAY_NAME] == name)
        rm.delete_folder(emu, top, row[rm.PR_ENTRYID])
    return step


def keywords(server, message) -> Optional[List[str]]:
    """The message's categories: its Keywords (PS_PUBLIC_STRINGS "Keywords", PT_MV_STRING8), or None."""
    store = server.store_holding(message.folder) if message.folder is not None else None
    if store is None:
        return None
    ident = store.names.get((PS_PUBLIC_STRINGS, 1, "Keywords"))
    return None if ident is None else message.props.get(ident << 16 | 0x101E)


def where(server, message) -> Optional[str]:
    """The name of the folder the message is in now, or None when it is in none."""
    f = message.folder
    return f.name if f is not None and message in f.messages else None


def mail_is(**wanted: dict):
    """A check: each arrived message (by its subject) is where `wanted` says and has its categories. Each value is
    {"folder": name, "categories": list or None}."""
    def check(emu, built: Built) -> List[str]:
        server, arrived = server_of(emu), emu.state.get("arrived", {})
        problems = []
        for subject, want in wanted.items():
            subject = subject.replace("_", " ")
            m = arrived.get(subject)
            if m is None:
                problems.append(f"{subject!r} didn't arrive")
                continue
            got = {"folder": where(server, m), "categories": keywords(server, m)}
            for key, value in want.items():
                if got[key] != value:
                    problems.append(f"{subject!r}: {key} is {got[key]!r}, not {value!r}")
        return problems
    return check


def every(*checks: Callable):
    return lambda emu, built: [p for c in checks for p in c(emu, built)]


# ----- Outlook's result windows -------------------------------------------------------------------------------------

def _top(emu, title: str):
    ws = user32.windows(emu)
    found = [w for w in ws.values() if not w.style & WS_CHILD and w.text == title.encode("cp1252")]
    return next((w for w in found if w.visible), found[0] if found else None)


def _list_rows(emu, win) -> List[List[str]]:
    """The rows of the window's list view (each column's text), as LVM_GETITEMTEXTA gives them."""
    ws = user32.windows(emu)
    rows = []

    def walk(h):
        for c in ws[h].children:
            if ws[c].cls.name.upper() == "SYSLISTVIEW32":
                count = user32.send(emu, c, 0x1004)  # LVM_GETITEMCOUNT
                for i in range(count):
                    texts = []
                    for sub in range(2):
                        item, buf = emu.alloc(40), emu.alloc(512)
                        emu.write(item, struct.pack("<IiiIIIii", 1, i, sub, 0, 0, buf, 512, 0))
                        user32.send(emu, c, 0x102D, i, item)  # LVM_GETITEMTEXTA
                        texts.append(emu.read(buf, 512).split(b"\0", 1)[0].decode("cp1252"))
                    rows.append(texts)
            walk(c)
    walk(win.hwnd)
    return rows


def window_shows(title: str, rows: Optional[List[List[str]]] = None, minimized: Optional[bool] = None):
    """A check: Outlook's top-level window `title` is visible, with these list rows, and minimised or not."""
    def check(emu, built: Built) -> List[str]:
        win = _top(emu, title)
        if win is None:
            return [f"no {title!r} window"]
        problems = []
        if not win.visible:
            problems.append(f"{title!r} isn't visible")
        if rows is not None and _list_rows(emu, win) != rows:
            problems.append(f"{title!r} lists {_list_rows(emu, win)!r}, not {rows!r}")
        if minimized is not None and bool(win.style & user32.WS_MINIMIZE) != minimized:
            problems.append(f"{title!r} is {'' if win.style & user32.WS_MINIMIZE else 'not '}minimised")
        return problems
    return check


def click_main_window(emu) -> None:
    """A step: a click in Outlook's main window (the explorer, whose caption starts with "Inbox"), which takes the
    activation from the window that has it."""
    ws = user32.windows(emu)
    main = next(w for w in ws.values() if not w.style & WS_CHILD and w.visible and w.text.startswith(b"Inbox"))
    w, h = main.client_size
    user32.click(emu, main.hwnd, w // 2, h // 2)


def remember(emu) -> None:
    """A step: the result windows' state now, kept for a check (the window opened again changes the activation)."""
    for title in (RULES_IN_ERROR, NEW_MESSAGES):
        win = _top(emu, title)
        if win is not None:
            emu.state.setdefault("result_windows", {})[title] = (win.visible, bool(win.style & user32.WS_MINIMIZE),
                                                                 _list_rows(emu, win))


def remembered(title: str, visible: bool = True, minimized: Optional[bool] = None, rows=None):
    def check(emu, built: Built) -> List[str]:
        got = emu.state.get("result_windows", {}).get(title)
        if got is None:
            return [f"no {title!r} window was seen"]
        problems = []
        if got[0] != visible:
            problems.append(f"{title!r} visible {got[0]}")
        if minimized is not None and got[1] != minimized:
            problems.append(f"{title!r} minimised {got[1]}")
        if rows is not None and got[2] != rows:
            problems.append(f"{title!r} lists {got[2]!r}, not {rows!r}")
        return problems
    return check


# ----- the cases ---------------------------------------------------------------------------------------------------

def after_ok(*steps: Callable, manually: bool = False) -> List[Callable]:
    """Window steps: (Options, Update server Manually, OK,) OK, which saves the rules (and uploads them when
    automatic); `steps` while Outlook runs; then the Rules Wizard again (the corpus's way of opening it), for the
    case's export and OK."""
    from .o97corpus import current

    return (MANUALLY if manually else []) + [click(IDOK), *steps] + list(current().rules_wizard)


def _run_cases() -> List[Case]:
    budget = RuleSpec([BUDGET], [BUSINESS], name="Budget")
    from_bob = RuleSpec([(0xCB, people(BOB))], [BUSINESS], [(0x1F9, words("Lunch"))], name="Bob")
    move = RuleSpec([BUDGET], [(0x12C, folder(MAILBOX_PATH + ["Projects"]))], name="To Projects")
    moved_again = RuleSpec([BUDGET], [(0x12C, folder(MAILBOX_PATH + ["Customers"]))], name="To Projects")
    error = [["To Projects", "Cannot move to the 'Projects' folder."]]
    # the failed rule is off in the window; its folder chosen again (Customers) and turned on again before OK
    refix = [click_text(WINDOW_DESCRIPTION, "specified")] + folder(MAILBOX_PATH + ["Customers"]).steps + toggle(0)
    failing = [delete_mailbox_folder("Projects"), arrive("Budget review"), settled(), remember]
    close = click(text=b"&Close")  # the result window's own Close, which empties its list and hides it
    return [
        Case("Run_NoMatch", "Options", "\"with Budget in the subject, assign it to the Business category\" (client-"
             "only), OK; mail with another subject arrives while Outlook runs, then mail with Budget in it: the rule "
             "is tested on each, and only the second gets the category", [budget],
             after_ok(arrive("Lunch plans"), arrive("Budget review")),
             check=mail_is(Lunch_plans={"folder": "Inbox", "categories": None},
                           Budget_review={"folder": "Inbox", "categories": ["Business"]})),
        Case("Run_Exceptions", "Options", "\"from Bob Jones, assign it to the Business category, except if the "
             "subject contains Lunch\", OK; two messages from Bob arrive, one about lunch: only the other gets the "
             "category", [from_bob], after_ok(arrive("Lunch on Friday"), arrive("Budget review")),
             check=mail_is(Lunch_on_Friday={"categories": None}, Budget_review={"categories": ["Business"]})),
        Case("Run_StopProcessing", "Options", "two rules for Budget mail, the first in the list \"delete it\", the "
             "second \"assign it to the Business category\"; Update server Manually, OK; Budget mail arrives: it "
             "goes to Deleted Items, and the second rule doesn't run",
             [budget, RuleSpec([BUDGET], [DELETE_IT], name="Delete budget")],
             after_ok(arrive("Budget review"), manually=True),
             check=mail_is(Budget_review={"folder": "Deleted Items", "categories": None})),
        Case("Run_FailingAction", "Options", "\"with Budget in the subject, move it to Projects\", Update server "
             "Manually, OK; Projects deleted, then Budget mail arrives: the move fails, the Rules in Error window "
             "lists the rule with \"Cannot move to the 'Projects' folder.\", and the rule is off. In the window "
             "again its folder is chosen again (Customers) and it is turned on", [move],
             after_ok(*failing, close, manually=True) + refix, [expected(moved_again)],
             check=every(mail_is(Budget_review={"folder": "Inbox"}), remembered(RULES_IN_ERROR, rows=error))),
        Case("RulesInError_Deactivate", "Options", "Run_FailingAction, then a click in Outlook's main window while "
             "the Rules in Error window is active: it is minimised, not hidden", [move],
             after_ok(*failing, click_main_window, settled(), remember, manually=True) + refix, [expected(moved_again)],
             check=remembered(RULES_IN_ERROR, minimized=True, rows=error)),
        Case("NewMessages_Deactivate", "Options", "\"with Budget in the subject, notify me using New budget mail\", "
             "OK; Budget mail arrives and New Messages of Interest lists it; a click in Outlook's main window "
             "minimises it", [RuleSpec([BUDGET], [(0x130, message("New budget mail"))], name="Alert")],
             after_ok(arrive("Budget review"), settled(), click_main_window, settled(), remember),
             check=remembered(NEW_MESSAGES, minimized=True, rows=[["Bob Jones", "Budget review"]])),
    ]


def sent_is(subject: str, cc: Sequence[str] = (), category: Optional[List[str]] = None):
    """A check: the message sent with `subject` went out through the server's SMTP connector with a MAPI_CC row for
    each of `cc` (by display name), and the copy in Sent Items has the categories `category`."""
    def check(emu, built: Built) -> List[str]:
        from . import exstore

        server = server_of(emu)
        # Outlook sends PR_NORMALIZED_SUBJECT and PR_SUBJECT_PREFIX, from which the server makes PR_SUBJECT
        def subject_of(props):
            return exstore.with_subject(props).get(PR_SUBJECT)
        out = [(p, table) for p, table, _ in server.connectors.get("SMTP", []) if subject_of(p) == subject]
        if not out:
            return [f"{subject!r} wasn't sent: {[subject_of(p) for p, _, _ in server.connectors.get('SMTP', [])]}"]
        props, table = out[-1]
        problems = []
        got_cc = [r.get(PR_DISPLAY_NAME) for r in table if r.get(PR_RECIPIENT_TYPE) == 2]
        if got_cc != list(cc):
            problems.append(f"{subject!r} went with Cc {got_cc!r}, not {list(cc)!r}")
        store = server.store(server.mailboxes[0])
        copies = [m for m in store.special[exstore.SPECIAL.index("Sent Items")].messages
                  if subject_of(m.props) == subject]
        if len(copies) != 1:
            problems.append(f"{len(copies)} copies of {subject!r} in Sent Items")
        elif keywords(server, copies[0]) != category:
            problems.append(f"the copy in Sent Items has categories {keywords(server, copies[0])!r}, not {category!r}")
        return problems
    return check


def shown(*texts: str):
    """A check: each text is in a message Outlook showed."""
    def check(emu, built: Built) -> List[str]:
        return [f"no message with {t!r} (shown: {built.messages})" for t in texts
                if not any(t in m for m in built.messages)]
    return check


def downloaded(subject: str):
    """A step: the user waits until the Exchange transport has downloaded the mail `subject` from Kim's Inbox on
    the server to Personal Folders, the profile's default store (the server's Inbox no longer holds it), and
    Outlook has settled after it (o97corpus.settled)."""
    from . import exstore, outlook97

    def step(emu):
        server = server_of(emu)
        inbox = server.store(server.mailboxes[0]).special[exstore.SPECIAL.index("Inbox")]
        return outlook97.until(lambda emu: all(m.props.get(PR_SUBJECT) != subject for m in inbox.messages),
                               f"{subject!r} downloaded to Personal Folders")

    return [step, settled()]


def personal_inbox_is(*wanted: tuple):
    """A check: the messages in Personal Folders' Inbox (the default store's), each (subject, categories): read
    through MAPI as Outlook has them."""
    def check(emu, built: Built) -> List[str]:
        from . import realmapi as rm

        store = rm.default_store(emu, rm.shared_session(emu))
        inbox = rm.folders_by_name(emu, store)["Inbox"]
        got = []
        for row in rm.contents(emu, inbox):
            opened = rm.open_entry(emu, store, row[rm.PR_ENTRYID])
            count, out = emu.alloc(4), emu.alloc(4)
            rm.vcall(emu, opened, 5, 0, 0, count, out)  # IMessage::GetProps, all
            props = rm.props(emu, emu.u32(out), emu.u32(count))
            lists = [v for v in props.values() if isinstance(v, list) and all(isinstance(x, str) for x in v)]
            got.append((props.get(PR_SUBJECT), lists[0] if lists else None))
        return [] if sorted(got) == sorted(wanted) else [f"Personal Folders' Inbox holds {got!r}, not {list(wanted)!r}"]
    return check


def mailbox_folder_holds(name: str, *subjects: str):
    """A check: the subjects of the messages in a folder of Kim's mailbox (under Top of Information Store)."""
    def check(emu, built: Built) -> List[str]:
        from . import exstore

        server = server_of(emu)
        store = server.store(server.mailboxes[0])
        top = store.special[exstore.SPECIAL.index("Top of Information Store")]
        f = next(f for f in store.folders.values() if f.name == name and f.parent is top)
        got = sorted(m.props.get(PR_SUBJECT) for m in f.messages)
        return [] if got == sorted(subjects) else [f"{name} holds {got!r}, not {sorted(subjects)!r}"]
    return check


PSETID_COMMON = struct.pack("<IHH", 0x00062008, 0, 0) + bytes.fromhex("c000000000000046")
PR_FLAG_STATUS = 0x10900003


def flagged(subject: str, text: str, status: int = 2):
    """A check: the arrived message's PR_FLAG_STATUS (MS-OXOFLAG 2.2.1.1) and PidLidFlagRequest (PSETID_Common
    0x8530, 2.2.1.9), and the properties the flag action set, kept for the report in emu.state["flag"]."""
    def check(emu, built: Built) -> List[str]:
        server = server_of(emu)
        m = emu.state.get("arrived", {}).get(subject)
        if m is None:
            return [f"{subject!r} didn't arrive"]
        store = server.store_holding(m.folder)
        ident = store.names.get((PSETID_COMMON, 0, 0x8530))
        got = (m.props.get(PR_FLAG_STATUS), m.props.get(ident << 16 | 0x001E) if ident else None)
        names = {v: k for k, v in store.names.items()}
        emu.state["flag"] = {(names.get(t >> 16, hex(t >> 16)), hex(t & 0xFFFF)) if t >> 16 >= 0x8000 else hex(t): v
                             for t, v in m.props.items()}
        return [] if got == (status, text) else [f"{subject!r} is flagged {got!r}, not {(status, text)!r}"]
    return check


def keywords_set(*names: str):
    """`extra` for arrive: the message already has these categories (Keywords), as the sender's client set them."""
    def extra(server):
        from . import exstore

        store = server.store(server.mailboxes[0])
        return {exstore.named_id(store.names, (PS_PUBLIC_STRINGS, 1, "Keywords")) << 16 | 0x101E: list(names)}
    return extra


def to_me(kind: int):
    """`extra` for arrive: the delivery properties of a message whose recipient table names Kim as `kind` (1 To, 2
    Cc): PidTagReceivedBy* and PidTagReceivedRepresenting* (received_by), and PidTagMessageToMe,
    PidTagMessageCcMe and PidTagMessageRecipientMe as MS-OXOMSG 2.2.1.17-2.2.1.19 define them for that table."""
    def extra(server):
        return {**received_by(server, "kim"), PR_MESSAGE_TO_ME: kind == 1, PR_MESSAGE_CC_ME: kind == 2,
                PR_MESSAGE_RECIP_ME: True}
    return extra


def _more_cases() -> List[Case]:
    from .o97corpus import personal_folders_default

    personal = (0x133, categories("Personal", "Personal"))
    both = (0x133, categories("Business;Personal", "Business;Personal"))
    to_kim, cc_kim = dict(to=("kim",)), dict(to=("zoe",), cc=("kim",))
    from_bob = (0xCB, people(BOB))
    return [
        Case("Run_FlagMessage", "Options", "\"with Budget in the subject, flag message for Follow up in 3 days\"; "
             "Budget mail arrives and is flagged: the flag's text is a PT_STRING8 change to the message",
             [RuleSpec([BUDGET], [(0x131, flag_listed(2, "Follow up", 3))], name="Flag")],
             after_ok(arrive("Budget review")), check=flagged("Budget review", "Follow up")),
        Case("Categories_TwoRules", "Options", "two rules for Budget mail, \"assign it to the Personal category\" "
             "and, first in the list, \"... Business ...\"; Budget mail arrives: both run, and the message has "
             "both categories", [RuleSpec([BUDGET], [personal], name="Personal"), RuleSpec([BUDGET], [BUSINESS],
                                                                                         name="Business")],
             after_ok(arrive("Budget review")), check=mail_is(Budget_review={"categories": ["Business", "Personal"]})),
        Case("Run_CategoriesSeveral", "Options", "\"with Budget in the subject, assign it to the Business;Personal "
             "category\" (Categories_Several's value); Budget mail arrives and gets both, Personal first",
             [RuleSpec([BUDGET], [both], name="Both")], after_ok(arrive("Budget review")),
             check=mail_is(Budget_review={"categories": ["Personal", "Business"]})),
        Case("Run_CategoriesExisting", "Options", "\"with Budget in the subject, assign it to the Business "
             "category\"; Budget mail arrives that its sender already gave the category Personal (Keywords): the "
             "message keeps it and gets Business", [RuleSpec([BUDGET], [BUSINESS], name="Budget")],
             after_ok(arrive("Budget review", extra=keywords_set("Personal"))),
             check=mail_is(Budget_review={"categories": ["Personal", "Business"]})),
        Case("ToMe_FromRecipients", "Options", "\"sent directly to me, assign it to the Business category\"; mail "
             "with Kim in its recipient table as To, then mail to Zoë with Kim as Cc, neither with "
             "PR_MESSAGE_TO_ME or PR_MESSAGE_CC_ME: Outlook finds Kim among the recipients, and only the first "
             "matches", [RuleSpec([SENT_DIRECTLY], [BUSINESS], name="To me")],
             after_ok(arrive("To Kim", **to_kim), arrive("Cc Kim", **cc_kim)),
             check=mail_is(To_Kim={"categories": ["Business"]}, Cc_Kim={"categories": None})),
        Case("CcMe_FromRecipients", "Options", "\"where my name is in the Cc box, assign it to the Business "
             "category\"; the same two messages: only the second matches",
             [RuleSpec([(0xE2, None)], [BUSINESS], name="Cc me")],
             after_ok(arrive("To Kim", **to_kim), arrive("Cc Kim", **cc_kim)),
             check=mail_is(To_Kim={"categories": None}, Cc_Kim={"categories": ["Business"]})),
        Case("ToMe_ExchangeMailbox", "Options", "ToMe_FromRecipients's rule and messages, each with "
             "PR_RECEIVED_BY_ADDRTYPE EX (the other PidTagReceivedBy* and PidTagReceivedRepresenting* the mailbox "
             "owner's) and PR_MESSAGE_TO_ME, PR_MESSAGE_CC_ME and PR_MESSAGE_RECIP_ME as their recipient tables "
             "give them", [RuleSpec([SENT_DIRECTLY], [BUSINESS], name="To me")],
             after_ok(arrive("To Kim", extra=to_me(1), **to_kim), arrive("Cc Kim", extra=to_me(2), **cc_kim)),
             check=mail_is(To_Kim={"categories": ["Business"]}, Cc_Kim={"categories": None})),
        Case("Run_Sent", "Options", "a rule for sent messages with no condition (\"Is this correct?\" Yes): \"Cc "
             "the message to Alice Example\" and \"assign it to the Business category\"; OK, then a message "
             "written in Outlook's form to lee@example.org and sent: it goes out with Alice as Cc, and the copy in "
             "Sent Items has the category",
             [RuleSpec([], [(0x13C, people(ALICE)), (0x133, categories("Business", "Business"))], event="sent",
                       name="Cc Alice")],
             after_ok(*send("lee@example.org", "Quarterly numbers")),
             check=sent_is("Quarterly numbers", ["Alice Example (E-mail)"], ["Business"])),
        Case("Run_ServerRuleSkipped", "Options", "\"from Bob Jones, move it to Projects\", uploaded by OK as a "
             "server rule (ServerRule 1); mail from Bob arrives: the server moves it to Projects, and Outlook, told "
             "of new mail there, skips the rule", [RuleSpec([from_bob], [(0x12C, folder(MAILBOX_PATH + ["Projects"]))],
                                                            name="Bob to Projects")],
             after_ok(arrive("Budget review")), check=mail_is(Budget_review={"folder": "Projects"})),
        Case("Run_PSTDefault_EX", "Options", "Personal Folders the default store: \"from Bob Jones, assign it to "
             "the Business category\" (client-only) and, first in the list, \"from Bob Jones, move a copy to "
             "Projects\" (run by the server); mail from Bob arrives with PR_RECEIVED_BY_ADDRTYPE EX and is "
             "downloaded to Personal Folders: the copy there gets the category, and the server's copy rule isn't "
             "run again by Outlook", [RuleSpec([from_bob], [BUSINESS], name="Bob"),
                                       # the mailbox's top is named by its alias in this profile
                                       RuleSpec([from_bob], [(0x139, folder(["Mailbox - kim", "Projects"]))],
                                                name="Copy Bob")],
             after_ok(arrive("Budget review", extra=to_me(1)), *downloaded("Budget review")),
             profile_setup=personal_folders_default,
             check=every(personal_inbox_is(("Budget review", ["Business"])),
                         mailbox_folder_holds("Projects", "Budget review"))),
        Case("Run_MessageGone", "Options", "\"with Budget in the subject, assign it to the Business category\"; "
             "Budget mail arrives and another client of the mailbox deletes it before Outlook takes the new-mail "
             "notification: Outlook can't open it, and the Rules in Error window lists, as rule \"all\", "
             "\"Could not apply the rules;  the message may have been deleted or moved.\"",
             [RuleSpec([BUDGET], [BUSINESS], name="Budget")],
             after_ok(arrive("Budget review", then=deleted_by_another_client), settled(), remember,
                      click(text=b"&Close")),
             check=remembered(RULES_IN_ERROR, rows=[["all", "Could not apply the rules;  the message may have "
                                                               "been deleted or moved."]])),
    ]


def cases() -> List[Case]:
    return _run_cases() + _more_cases()
