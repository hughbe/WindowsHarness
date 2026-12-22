"""Outlook 98's third round (o98corpus_r3): the Exchange server unavailable, server rules another client wrote, and
the conversion of the Inbox Assistant's rules.

The conversion cases are Outlook 97's (o97corpus, o97corpus_srv and the later groups), started in Outlook 98: the rows
on the server are the same, and each case's expectation is Outlook 98's own. Outlook 98 asks when its Rules Wizard
window opens (dialog 2323 of OUTLLIB.DLL): Yes, No, "Do not prompt me again" and "I want to use the Inbox Assistant
instead".
"""

from __future__ import annotations

import struct
from dataclasses import replace
from typing import Callable, Dict, List, Optional

from . import o97corpus as c, o97corpus_srv as srv, o98corpus
from .o97corpus import (CONFLICT_SERVER, CONVERT_NO, CONVERT_YES, Case, DELETE_IT, DO_NOT_PROMPT, IDCANCEL, IDOK,
                        IDYES, RuleSpec, SENT_DIRECTLY, click, converted, expected, settled, words)
from .o97corpus_bc import IDNO, messages_shown, no_message, rule
from .o97corpus_file import every
from .o97corpus_r5c import ends_outlook
from .o97corpus_r6b import NO_SPACE, reconnected, started, stopped, until_stopped
from .o97corpus_r6c import ruleorganizer_row
from .o97corpus_run import BUDGET, BUSINESS, after_ok, arrive, mail_is, remember as remember_results
from .o97corpus_srv import TO_DELETED_ITEMS, assistant, ia_row, plain, subject_has
from .o98corpus_r3 import W, noting, remember

USE_ASSISTANT = 3304  # dialog 2323's "I want to use the Inbox Assistant instead"
YES = W + [click(CONVERT_YES), click(IDOK)]
OUTLLIB_BASE = 0x6E3F0000
UPLOAD_RULE = 0x6E776D15  # OUTLLIB.DLL: a rule made a server rule (Decompilation 4)
NO_DEFINITION = 0x6E40685A  # OUTLLIB.DLL: reads an element's definition, which isn't there for an unknown ID
RUN_ACTIONS = 0x6E408F3B  # OUTLLIB.DLL: a rule's actions run one by one (Decompilation 4)


def in_outlook_98(steps: Optional[List[Callable]]) -> Optional[List[Callable]]:
    """Steps written for Outlook 97 with its way of opening the Rules Wizard window replaced by Outlook 98's."""
    if steps is None:
        return None
    out: List[Callable] = []
    at, n = 0, len(c.RULES_WIZARD)
    while at < len(steps):
        if all(a is b for a, b in zip(steps[at:at + n], c.RULES_WIZARD)) and len(steps) - at >= n:
            out += W
            at += n
        else:
            out.append(steps[at])
            at += 1
    return out


# ----- the Inbox Assistant's rules -----------------------------------------------------------------------------------

def written(*rows):
    """A step: another client adds these rules to the Inbox on the server."""
    return lambda emu: assistant(*rows)(srv._server(emu))


def assistant_rows(emu) -> Dict[str, int]:
    """PR_RULE_STATE of the server's rules under every provider but RuleOrganizer, by name."""
    from . import exstore

    return {str(r.get(exstore.PR_RULE_NAME)): r.get(exstore.PR_RULE_STATE) for r in srv._inbox(srv._server(emu)).rules
            if str(r.get(exstore.PR_RULE_PROVIDER, "")).lower() != "ruleorganizer"}


def rows_left(**wanted: int):
    """A check: the server's rules of other providers are these, with these states ("_" for a space)."""
    def check(emu, built) -> List[str]:
        got, want = assistant_rows(emu), {k.replace("_", " "): v for k, v in wanted.items()}
        return [] if got == want else [f"the server's other rules are {got}, not {want}"]
    return check


# The rows that Outlook 98 can't convert, by case: it says so and goes on with the next one.
UNCONVERTED = {"NotSupported": ["Two nots"], "TooComplex": ["Forms"], "FormConditions": ["Class"],
               "Advanced": ["Hello world"], "Unusual": ["People by name"], "ByName_Several": ["Author"],
               "GuidValue": ["Linked contact"],
               "NotMatch": ["Not to", "Not high", "Not private", "Not size", "Not March", "Not attachments"]}
NOT_SPACED = ("Yes", "No", "DontPrompt", "Ten", "Fifty")


def spaced(setup: Callable, unconverted=()) -> Callable:
    """A server_setup: `setup`'s rows, each followed by one more ("filler"). Outlook 98 reads the table a row at a
    time by its position and deletes each rule it converted before it goes on, so in a table that drops the deleted
    row at once it passes over the next one. With a row to pass over, every row of the case is converted. A row it
    can't convert (`unconverted`) stays in the table and needs none."""
    def go(server):
        from . import exstore

        setup(server)
        inbox, store = srv._inbox(server), server.store(server.mailboxes[0])
        rows = list(inbox.rules)
        inbox.rules.clear()
        for row in rows:
            inbox.rules.append(row)
            if row.get(exstore.PR_RULE_NAME) not in unconverted:
                store.add_rules(inbox, [plain("filler", name=f"filler {len(inbox.rules)}")])
        for i, row in enumerate(inbox.rules):
            row[exstore.PR_RULE_SEQUENCE] = i
    return go


# What the server has left of a case's rows once OK has saved, by name, with their PR_RULE_STATE. Outlook 98 deletes the
# rows it converted, and OK turns off the others, up to a row it can't copy.
STOPPED = "Delete gamma"
LEFT = {"NotSupported": {"Two nots": 0}, "TooComplex": {"Forms": 0}, "FormConditions": {"Class": 0},
        "Advanced": {"Hello world": 0}, "ByName_Several": {"Author": 0}, "GuidValue": {"Linked contact": 0},
        "Unusual": {"People by name": 0}, "EmptyComment": {"Empty comment": 0, STOPPED: 0},
        "EmptyOr": {"Empty or": 0, STOPPED: 0}, "AndEmptyOr": {"And empty or": 0, STOPPED: 0},
        "OrEmptyOr": {"Or empty or": 0, STOPPED: 0}, "NotEmptyOr": {"Not empty or": 0, STOPPED: 0},
        "CommentNoRestriction": {"Comment only": 0, STOPPED: 0}, "DeferNoData": {"Defer nothing": 0, STOPPED: 0},
        "ServerIdValue": {"Server id": 0, STOPPED: 0}, "ServerIdContent": {"Server id prefix": 0, STOPPED: 0},
        "Count": {"Count": 1, STOPPED: 1}, "MoveNoFolder": {"Move nowhere": 1, STOPPED: 1},
        "No": {"Delete alpha": 1}, "DontPrompt": {"Delete alpha": 1},
        "Ten": {f"Delete word{n}": 0 for n in range(1, 10, 2)}, "Fifty": {f"Delete word{n}": 0 for n in range(1, 50, 2)},
        "NotMatch": dict.fromkeys(["Not to", "Not high", "Not private", "Not size", "Not March", "Not attachments"], 0)}


def left_on_server(name: str):
    """A check: LEFT's rows for the case, and nothing else but the fillers (spaced), are on the server."""
    def check(emu, built) -> List[str]:
        got = {k: v for k, v in assistant_rows(emu).items() if not k.startswith("filler")}
        want = LEFT.get(name, {})
        return [] if got == want else [f"the server's Inbox Assistant rules are {got}, not {want}"]
    return check


def covers_98(name: str, covers: str) -> str:
    """An Outlook 97 case's description, with what Outlook 98 does differently to the server's rules."""
    end = " on the server, turned on" if "on the server, turned on" in covers else ""
    covers = covers.replace("Yes converts the first and turns it off, then stops", "Yes converts the first and deletes it "
                            "from the server, then stops")
    if end:
        after = "OK turns off neither" if name in ("Count", "MoveNoFolder") else "OK turns both off"
        covers = covers.replace(end, " on the server, where " + after)
    covers = covers.replace(", and turns off only the one in the right case", "")
    covers = covers.replace("not supported, and turns all three off on the server", "not supported, and OK turns that one off")
    covers = covers.replace("; both rows are turned off", "")
    covers = covers.replace("the first rule has been turned off", "the first rule has been deleted from the server")
    if name not in NOT_SPACED:
        covers += " (each followed by one more rule, which Outlook 98 passes over)"
    return covers


def outlook_97_conversions() -> List[Case]:
    from . import o97corpus_r3b, o97corpus_r4e, o97corpus_r4x, o97corpus_r5c, o97corpus_r6c, o97corpus_r7g

    cases = [case for case in (*c._server_cases(), *srv._convert_cases(), *o97corpus_r3b._convert_cases(),
                               o97corpus_r4e.CASE, *o97corpus_r4x._convert_cases(), *o97corpus_r6c._convert_cases(),
                               *o97corpus_r7g.cases(), *o97corpus_r5c._convert_cases()) if "Convert_" in case.name]
    out = []
    for case in cases:
        name = case.name.split("Convert_", 1)[1].replace("InboxAssistant_", "").replace("Assistant_", "")
        name = name.replace("_Ends", "")
        start, window, check = in_outlook_98(case.start), in_outlook_98(case.window), None
        if name in ("UnreadOnly", "MarkAsRead"):  # these end Outlook 98 as they end Outlook 97
            name += "_Ends"
            check = ends_outlook(name, YES, NO_DEFINITION, 0x10, module="OUTLLIB.DLL", preferred=OUTLLIB_BASE)
        if name == "FireDam":  # an ordinary name in Outlook 98
            case = replace(case, covers="two Inbox Assistant rules, the second with the name Outlook 97 hides: Outlook "
                           "98 converts and lists it as any other",
                           expect=[converted("alpha"), {**converted("beta"), "name": srv.FIRE_DAM}])
        if name == "Advanced":  # Outlook 98 says the last of these (words in the subject with a space) is too complex
            case = replace(case, expect=case.expect[:-1])
        if name not in NOT_SPACED:
            case = replace(case, server_setup=spaced(case.server_setup, UNCONVERTED.get(name, ())))
        elif name in ("Ten", "Fifty"):
            case = replace(case, expect=case.expect[::2])
        if check is None:
            check = left_on_server(name)
        out.append(replace(case, name=name, section="Conversion", covers=covers_98(name, case.covers), start=start,
                           window=window, check=check))
    return out


def conversion_cases() -> List[Case]:
    cases = outlook_97_conversions()

    def add(name, covers, start, expect, rules=(), check=None, answers=None, words_=("alpha", "beta"), window=None,
            **more):
        cases.append(Case(name, "Conversion", covers, list(rules), window, expect, start=start, answers=answers or {},
                          server_setup=assistant(*[plain(w) for w in words_]), check=check, **more))
    first = RuleSpec([SENT_DIRECTLY], [DELETE_IT], name="First")
    both = [converted("alpha")]  # beta is passed over (spaced)
    other = noting("other_after_yes", assistant_rows)
    add("Yes_Cancel_Yes", "two Inbox Assistant rules converted, then the Rules Wizard window's Cancel, and Yes to its "
        "question: the converted rules are gone from Outlook; then the window again", YES + [other, click(IDCANCEL)] + W
        + [click(CONVERT_NO), click(IDOK)], [], answers={"have been converted to Rules Wizard rules": IDYES})
    add("Yes_Cancel_No", "the same with No to the question: the window stays open, and OK keeps the rules",
        YES + [other, click(IDCANCEL)], both, answers={"have been converted to Rules Wizard rules": IDNO})
    add("Yes_OK", "two Inbox Assistant rules converted and OK; the window again", YES + [other, click(IDOK)] + W, both)
    add("UseAssistant", "No and \"I want to use the Inbox Assistant instead\", and OK; the Rules Wizard window opens "
        "all the same, a rule is made and OK: the Tools menu then has Inbox Assistant... in place of Rules Wizard...",
        W + [noting("question", shown), click(CONVERT_NO), click(USE_ASSISTANT), noting("question_no", shown),
             click(IDOK)], None, [first], check=menu_has("Inbox Assistant...", "Rules Wizard..."))
    add("No_Prompt", "No and \"Do not prompt me again\"; a rule, OK and the window again: nothing is asked, and the header "
        "says so", W + [click(CONVERT_NO), click(DO_NOT_PROMPT), click(IDOK)], None, [first],
        window=[click(IDOK)] + W, own_header={"promptToConvertInboxAssistantRules": False,
                                              "convertInboxAssistantRules": False})
    add("Yes_Prompt", "Yes, with which \"Do not prompt me again\" and the Inbox Assistant's box are greyed: a click on the "
        "first does nothing", W + [click(CONVERT_YES), click(DO_NOT_PROMPT), noting("question", shown), click(IDOK)],
        both)
    add("Yes_Beside", "a rule made and saved with No to the conversion; the window again and Yes: the converted rules "
        "beside it", W + [click(CONVERT_NO), click(IDOK)], [expected(first)] + both, [first],
        window=[click(IDOK)] + YES)
    return cases


def note_menu(emu) -> None:
    remember(emu, menu=[t for t in o98corpus.menu_texts(emu) if t.endswith("...")])


def settings(emu) -> List[bytes]:
    """The value Settings of HKEY_LOCAL_MACHINE\\Software\\Microsoft\\Office\\8.0\\Outlook. The bit 0x4000 of its DWORD at
    offset 12 is set while Outlook uses the Rules Wizard (0x6E84CBBC in OUTLLIB.DLL, tested at 0x6E407D99)."""
    from . import registry

    return [values["Settings"][1] for key, values in registry.table(emu).items()
            if key[1].endswith("Office\\8.0\\Outlook") and "Settings" in values]


# The Tools menu opened, its commands noted, and closed.
TOOLS_MENU = [o98corpus.to_front, c.keys(c.ALT), c.keys(ord("T")), note_menu, c.keys(27), c.keys(27)]


def menu_has(present: str, absent: str):
    """A check: once the case is done, the Tools menu has the command `present` and not `absent`."""
    def check(emu, built) -> List[str]:
        from . import outlook97

        left = outlook97.drive(emu, list(TOOLS_MENU))
        outlook97.resume(emu)
        items = emu.state.get("noted", {}).get("menu", [])
        remember(emu, settings=settings(emu))
        return [] if present in items and absent not in items and not left else [f"the Tools menu has {items}"]
    return check


def shown(emu) -> List:
    """Each visible control of the active window: its ID, text, whether it is enabled and its check state."""
    from . import user32

    windows, active = user32.windows(emu), user32.GetActiveWindow(emu)
    return [(windows[h].menu, windows[h].text.decode("cp1252"), user32.send(emu, h, 0xF0) & 3)
            for h in (windows[active].children if active in windows else ()) if windows[h].visible]


# ----- the server unavailable ---------------------------------------------------------------------------------------

def stop_at(address: int):
    """A step: the server goes down the first time OUTLLIB.DLL reaches `address` (at its preferred base)."""
    def step(emu):
        fired = []

        def hit(emu):
            if not fired:
                fired.append(True)
                emu.state.setdefault("r6b_stops", []).append(address)
                stopped(emu)
        emu.watch(address + emu.module_named("OUTLLIB.DLL").base - OUTLLIB_BASE, hit)
    return step


def rules_now(emu) -> List:
    """The rules on the server under every provider: name, provider and state."""
    from . import exstore
    from .o97corpus_r6b import server_of

    server = server_of(emu)
    inbox = server.store(server.mailboxes[0]).special[exstore.SPECIAL.index("Inbox")]
    return [(r.get(exstore.PR_RULE_NAME), r.get(exstore.PR_RULE_PROVIDER), r.get(exstore.PR_RULE_STATE))
            for r in inbox.rules]


def results(emu):
    """Outlook's result windows as o97corpus_run.remember saw them."""
    return emu.state.get("result_windows")


def arrived_mail(emu) -> Dict:
    """Each arrived message's folder and categories, by subject."""
    from .o97corpus_run import keywords, server_of, where

    return {subject: (where(server_of(emu), m), keywords(server_of(emu), m))
            for subject, m in emu.state.get("arrived", {}).items()}


def deferred_messages(emu) -> int:
    """How many messages the Deferred Action Folder holds."""
    from .o97corpus_r6b import server_of
    from .o97corpus_ui import _deferred

    return len(_deferred(server_of(emu)))


def server_has(*names: str):
    """A check: the names of all the rules on the server, in order."""
    def check(emu, built) -> List[str]:
        got = [row[0] for row in rules_now(emu)]
        return [] if got == list(names) else [f"the server has the rules {got}, not {list(names)}"]
    return check


def server_cases() -> List[Case]:
    from .o98corpus_r3b import shown_window

    cases: List[Case] = []

    def add(name, covers, rules, window=None, expect=None, **more):
        cases.append(Case(name, "Unavailable", covers, rules, window, expect, **more))
    first = RuleSpec([SENT_DIRECTLY], [DELETE_IT], name="First")
    second = RuleSpec([(0xCD, words("lunch"))], [DELETE_IT], name="Second")
    category = RuleSpec([BUDGET], [BUSINESS], name="Budget")
    add("Uploaded", "a rule saved with OK and uploaded, for the cases Outlook starts with it in", [first])
    now = [noting("window", shown_window), noting("messages_at_start", lambda emu: list(emu.messages)),
           noting("on_server_at_start", rules_now)]
    # Outlook 98's profile has an offline folder file, so it starts offline without asking when its calls to the
    # server fail (RPC_S_SERVER_UNAVAILABLE)
    add("Start_Offline", "the server down when Outlook starts; a rule made and OK: nothing is said", [second],
        start=now + W, starts_with="Uploaded", profile_setup=stopped, expect=[expected(second), expected(first)],
        window=[click(IDOK), noting("after_ok", rules_now)] + W, check=no_message(""))
    add("Start_ServerBack", "the same, with the server back before the Rules Wizard opens: Outlook stays offline, and "
        "the new rule isn't uploaded", [second], start=[started] + W + now, starts_with="Uploaded",
        profile_setup=stopped, expect=[expected(second), expected(first)],
        window=[click(IDOK), noting("after_ok", rules_now)] + W,
        check=every(no_message(""), server_has("#NET FOLDERS#", "First")))
    add("Open_Window", "the server goes down while Outlook runs, before the Rules Wizard opens; a rule made and OK; "
        "the server back, and the window again", [first],
        [click(IDOK), noting("after_ok", rules_now), started, reconnected()] + W, start=[stopped] + W + now,
        check=every(no_message(""), server_has("#NET FOLDERS#", "First")))
    add("OK", "the server goes down while the window is open; OK; the server back, and the window again", [first],
        [stopped, click(IDOK), noting("after_ok", rules_now), noting("window", shown_window), started] + W,
        check=every(no_message(""), server_has("#NET FOLDERS#", "First")))
    add("Upload", "the server goes down as OK uploads the first rule; then it is back, and the window again",
        [first, category], [stop_at(UPLOAD_RULE), click(IDOK), noting("after_ok", rules_now),
                            noting("window", shown_window), started] + W,
        expect=[expected(category), expected(first) | {"enabled": False}],
        check=every(messages_shown("is a client-only rule", NO_SPACE), server_has()))
    add("ClientRule", "the client-only \"with Budget in the subject, assign it to the Business category\"; Budget mail "
        "arrives, and the server goes down as Outlook starts on the rule's actions: \"The operation failed.\"; then it is "
        "back, and the mail gets its category", [category],
        after_ok(stop_at(RUN_ACTIONS), arrive("Budget review", settle=False), until_stopped(), remember_results,
                 noting("results", results), started, reconnected(), settled(), remember_results,
                 noting("results_later", results), noting("mail", arrived_mail)),
        check=every(messages_shown("is a client-only rule", "The operation failed."), mail_is(Budget_review={"folder": "Inbox", "categories": ["Business"]})))
    add("DeferredAction", "the same rule; Budget mail arrives and the server goes down before Outlook has had the "
        "notification; then it is back, and the mail gets its category", [category],
        after_ok(arrive("Budget review", settle=False, then=lambda server, m: stopped(server.emu)), started,
                 reconnected(), settled(), remember_results, noting("results", results),
                 noting("mail", arrived_mail), noting("deferred", deferred_messages)),
        check=every(messages_shown("is a client-only rule", "The operation failed."), mail_is(Budget_review={"folder": "Inbox", "categories": ["Business"]})))
    return cases


# ----- server rules another client wrote -----------------------------------------------------------------------------

def foreign_cases() -> List[Case]:
    from . import exstore
    from .o97corpus_r3b import BMR_NEZ, PR_MESSAGE_FLAGS
    from .o97corpus_r5c import mark_as_read
    from .o97corpus_r6c import raw_row

    cases: List[Case] = []
    beta = subject_has("beta")
    # "First" as it comes back from the server, where "delete it" is a move to Deleted Items
    first = RuleSpec([SENT_DIRECTLY], [TO_DELETED_ITEMS, (0x142, None)], name="First")

    def add(name, covers, rows, expect, answers=None, check=None, start=W + [click(CONFLICT_SERVER)], rules=()):
        cases.append(Case(name, "OtherClients", covers, list(rules), [], expect, start=start, starts_with="Uploaded",
                          server_setup=assistant(*rows), answers=answers or {}, check=check))
    last = rule([(0xCD, words("beta"))], [DELETE_IT], name="Beta")
    unread = ("a BitMaskRestriction of MSGFLAG_READ on PR_MESSAGE_FLAGS",
              struct.pack("<BBII", 6, BMR_NEZ, PR_MESSAGE_FLAGS, 1))

    def row(name, condition):
        made = ruleorganizer_row(name, beta if isinstance(condition, bytes) else condition)
        if isinstance(condition, bytes):
            made[exstore.PR_RULE_CONDITION] = raw_row(name, condition)[exstore.PR_RULE_CONDITION]
        return made
    stops = "the rules before it are kept, and it and the rules after it aren't read"
    for name, what, condition, goes_on in (
            ("EmptyOr", "an OrRestriction with no restrictions", ("OR", []), False),
            ("EmptyAnd", "an AndRestriction with no restrictions", ("AND", []), False),
            ("AndEmptyOr", "an AndRestriction of the subject test and an empty OrRestriction",
             ("AND", [beta, ("OR", [])]), False),
            ("Exist", "an ExistRestriction (PR_BODY)", struct.pack("<BBI", 8, 0, 0x1000001E), False),
            ("Count", "a CountRestriction of the subject test", struct.pack("<BI", 0x0B, 1) + srv.res(beta), False),
            ("OtherProperty", "a test of PR_CONVERSATION_TOPIC, which Outlook 98 has no element for",
             ("CONTENT", 0x10001, 0x0070001E, "beta"), True)):
        add(f"ReadBack_{name}", f"the server has, beside Outlook's rule, a rule under its provider that another client "
            f"wrote later with {what}, and one with the subject test: Server, which reads the server's rules back: "
            + ("that rule is left out" if goes_on else stops), [row(name, condition), ruleorganizer_row("Beta", beta)],
            [expected(first)] + [last] * goes_on, check=no_message(""))
    add("ReadBack_LowerCase", "the server has, beside Outlook's rule, another client's under the provider "
        "\"ruleorganizer\": Server reads it back too",
        [{**ruleorganizer_row("Lower", beta), exstore.PR_RULE_PROVIDER: "ruleorganizer"}],
        [expected(first), {**last, "name": "Lower"}], check=no_message(""))
    made = RuleSpec([SENT_DIRECTLY], [DELETE_IT], name="First")
    for name, what, foreign in (("Unread", unread[0], row("Unread", unread[1])),
                                ("MarkAsRead", "OP_MARK_AS_READ", ruleorganizer_row("Mark", beta, mark_as_read()))):
        cases.append(Case(f"ReadBack_{name}_Ends", "OtherClients", f"a rule made and saved; another client adds a rule "
                          f"under Outlook's provider with {what}, which becomes an element that isn't in Outlook 98's "
                          "tables; the window again and Server: Outlook ends with an access violation", [made],
                          check=ends_outlook(name, [written(foreign)] + W + [click(CONFLICT_SERVER)], NO_DEFINITION,
                                             0x10, module="OUTLLIB.DLL", preferred=OUTLLIB_BASE)))
    new = RuleSpec([(0xCD, words("lunch"))], [DELETE_IT], name="New")
    add("OtherProvider", "the server has rules of the providers \"Example Client\" and \"MSFT:TDX OOF Rules\" beside "
        "Outlook's rule; a rule made and OK, which uploads the rules: the other two stay",
        [ia_row("Example", beta, provider="Example Client"), ia_row("Away", beta, provider="MSFT:TDX OOF Rules")],
        [expected(new), expected(RuleSpec([SENT_DIRECTLY], [DELETE_IT], name="First"))], start=W, rules=[new],
        check=every(no_message(""), rows_left(Example=1, Away=1)))
    return cases


def cases() -> List[Case]:
    return server_cases() + foreign_cases() + conversion_cases()
