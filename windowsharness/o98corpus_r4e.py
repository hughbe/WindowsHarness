"""A server whose rules table keeps the rows it had when it was opened until it is closed (ExchangeServer.
rules_tables_keep_rows): the cases of o98corpus_r4's KeptRows section.

Outlook 98 reads and deletes the server's rules by their position in a table it keeps open. No document found says whether
Exchange 5.5's rules table drops a deleted row at once, so the corpus has both: the server model's own table drops it, and the
cases here whose names start KeepsRows_ have a table that doesn't. Each has a DropsRows_ case beside it, or an earlier round's,
with the same steps against the model's own table."""

from __future__ import annotations

from collections import Counter
from typing import Callable, List, Optional

from . import o97corpus_srv as srv
from .o97corpus import CONFLICT_SERVER, Case, DELETE_IT, IDOK, RuleSpec, SENT_DIRECTLY, click, converted, expected, rename, words
from .o97corpus_bc import messages_shown
from .o97corpus_file import every
from .o97corpus_r6c import ruleorganizer_row
from .o97corpus_srv import assistant, plain, subject_has
from .o98corpus_r3 import W, noting, remember
from .o98corpus_r3c import YES, rows_left, rules_now

SECTION = "KeptRows"
KEEPS = ("a server whose rules table keeps the rows it had when it was opened until it is closed (no document says whether Exchange "
         "5.5's does): ")
DROPS = "the server model's own rules table, which drops a deleted row at once: "


def table(keeps: bool, setup: Optional[Callable] = None) -> Callable:
    """A server_setup: the server's rules tables keep their rows, or drop them; then `setup`."""
    def go(server):
        server.rules_tables_keep_rows = keeps
        if setup is not None:
            setup(server)
    return go


def server_holds(*names: str):
    """A check: the names of Outlook's own rules on the server when the case is done, each as many times as it is there."""
    def check(emu, built) -> List[str]:
        rows = rules_now(emu)
        remember(emu, on_server=rows)
        got = Counter(name for name, provider, _ in rows if str(provider).lower() == "ruleorganizer")
        return [] if got == Counter(names) else [f"the server has {rows}, not {list(names)}"]
    return check


def cases() -> List[Case]:
    out: List[Case] = []

    def add(name: str, covers: str, setup=None, drops: Optional[dict] = None, **how) -> None:
        """The case KeepsRows_<name>, and with `drops` (what differs) the same steps as DropsRows_<name>."""
        def made(keeps: bool, more: dict) -> Case:
            fields = {**how, **more}
            return Case(("KeepsRows_" if keeps else "DropsRows_") + name, SECTION, (KEEPS if keeps else DROPS) + covers,
                        fields.pop("rules", []), fields.pop("window", None), fields.pop("expect", None),
                        server_setup=table(keeps, setup), **fields)
        out.append(made(True, {}))
        if drops is not None:
            out.append(made(False, drops))

    ten = [f"word{i}" for i in range(10)]
    add("Convert_Ten", "ten Inbox Assistant rules, and Yes to converting them; then OK", assistant(*[plain(w) for w in ten]), start=YES,
        window=[noting("after_yes", rules_now)], expect=[converted(w) for w in ten], check=rows_left())
    add("Convert_TooComplex", "three Inbox Assistant rules, the second with two subject tests in one RES_OR, which Outlook 98 can't "
        "convert, and Yes: the first and third are converted and deleted, and OK turns the second off",
        assistant(plain("alpha"), srv.ia_row("Hello world", ("OR", [subject_has("hello"), subject_has("world")])), plain("beta")),
        start=YES, expect=[converted("alpha"), converted("beta")],
        check=every(messages_shown("Inbox Assistant rule #2 failed to import; it is too complex."), rows_left(Hello_world=0)))

    first = RuleSpec([SENT_DIRECTLY], [DELETE_IT], name="First")
    second = RuleSpec([(0xCD, words("lunch"))], [DELETE_IT], name="Second")
    third = RuleSpec([(0xCD, words("party"))], [DELETE_IT], name="Third")
    own = "#NET FOLDERS#"
    # after the first OK the server has #NET FOLDERS#, Second and First; the second upload deletes them and adds the rules again

    renamed = [{**expected(second), "name": "Changed"}, expected(first)]
    add("Upload_Again", "two rules saved with OK; the window again, Second renamed to Changed, and OK: a second upload",
        rules=[first, second], window=[click(IDOK), noting("after_first", rules_now)] + W + rename(0, "Changed") + [click(IDOK)] + W,
        expect=renamed, check=server_holds(own, "Changed", "First"),
        drops=dict(check=server_holds(own, "Second", "Changed", "First")))

    out.append(Case("Uploaded_First", SECTION, "a rule saved with OK and uploaded, for the read-back cases to start with", [first]))
    beta = ruleorganizer_row("Beta", subject_has("beta"))
    back = expected(RuleSpec([SENT_DIRECTLY], [srv.TO_DELETED_ITEMS, (0x142, None)], name="First"))
    last = expected(RuleSpec([(0xCD, words("beta"))], [DELETE_IT], name="Beta"))
    add("ReadBack_Upload", "the server has, beside Outlook's rule First, a rule another client wrote under Outlook's provider: Server in "
        "the conflict dialog, which reads the server's rules back; then a rule made and OK, which uploads them", assistant(beta),
        rules=[third], starts_with="Uploaded_First", start=W + [click(CONFLICT_SERVER)], expect=[expected(third), back, last],
        check=server_holds(own, "Third", "First", "Beta"), drops=dict(check=server_holds(own, "First", "Third", "First", "Beta")))

    # the junk filter turned on and off (o98corpus_r4a), whose second upload leaves a row behind
    from . import o98corpus_r4a as junk
    asked = noting("rows_before", rules_now)

    def conflict(wanted: bool):
        def check(emu, built) -> List[str]:
            return [] if emu.state["noted"].get("conflict") is wanted else [f"the conflict was {emu.state['noted'].get('conflict')}"]
        return check
    add("JunkFilter_Off", "Junk messages turned on, then off, each of which uploads the rules; the Rules Wizard opened " + junk.HOW,
        start=junk.turn_on() + junk.turn_off() + [asked] + junk.OPEN,
        expect=[junk.rule(junk.EXCEPTION, False)], check=conflict(False),
        drops=dict(check=conflict(True)))
    return out
