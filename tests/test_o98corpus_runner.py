"""The Outlook 98 corpus (o98corpus) on o97corpus's runner: its own stems, manifest and cases, and what one session
leaves for the next."""
from windowsharness import o97corpus, o98corpus, o98corpus_r1


def test_its_cases_are_named_for_outlook_98_and_unique(monkeypatch, tmp_path):
    """o97corpus.use switches the runner to the Outlook 98 corpus: its stems start Outlook98_, and its case names
    are unique."""
    monkeypatch.setattr(o97corpus, "_CURRENT", [])
    o97corpus.use(o98corpus.OUTLOOK98)
    names = [case.name for case in o97corpus.cases()]
    assert len(names) == len(set(names)) and {"NoConditions", "StopProcessing", "Export_Import"} <= set(names)

    def build(case, coverage=None):
        return o97corpus.Built(b"export", b"own", [], [], None, 0)

    monkeypatch.setattr(o97corpus, "build", build)
    case = o97corpus.Case("Plain", "Options", "a case", [])
    stem, _entry = o97corpus._make(case, str(tmp_path), None)
    assert stem == "Outlook98_Options_Plain"
    assert (tmp_path / "Options" / "Outlook98_Options_Plain_Own.rwz").read_bytes() == b"own"


def test_every_element_offered_has_a_case_for_each_event():
    """One case for each element the wizard offers for received messages, and a _Sent one for each it offers for
    sent messages."""
    names = {case.name for case in o98corpus_r1.cases()}
    for offered, suffix in ((o98corpus_r1.RECEIVED, ""), (o98corpus_r1.SENT, "_Sent")):
        for element in sum(offered, []):
            assert f"0x{element:04X}{suffix}" in names


def test_a_later_session_finds_the_files_left_in_the_users_outlook_folder(monkeypatch):
    """A case that starts with what another left gets the files in the user's Outlook folder too (Outlook 98's
    offline folder file and its rules file), not only the rules."""
    monkeypatch.setattr(o97corpus, "_CURRENT", [o98corpus.OUTLOOK98])
    left = {o97corpus.USER_FILES + "OUTLOOK.OST": b"ost"}

    class Started(Exception):
        pass

    class Machine:
        files = {}
        events = []

    machine = Machine()

    def new_world(server, mailbox, windows95, ansi_code_page):
        return machine, None

    def start(emu):
        raise Started

    monkeypatch.setattr(o97corpus, "_left_by", lambda *a, **k: (b"rules", {}, None, None, left))
    monkeypatch.setattr(o98corpus.OUTLOOK98, "new_world", new_world)
    from windowsharness import outlook97, registry

    monkeypatch.setattr(registry, "table", lambda emu: {})
    monkeypatch.setattr(outlook97, "drive", lambda emu, steps: [])
    monkeypatch.setattr(outlook97, "start", start)
    case = o97corpus.Case("Later", "Options", "a case", [], starts_with="Earlier", mailbox=False)
    try:
        o97corpus._started_with(case, None)
    except Started:
        pass
    assert machine.files[o97corpus.USER_FILES + "OUTLOOK.OST"] == b"ost"
    assert machine.files[o98corpus.RULES_FILE.upper()] == b"rules"


def test_a_message_s_to_me_properties_follow_ms_oxomsg():
    """PidTagMessageToMe, PidTagMessageCcMe and PidTagMessageRecipientMe as MS-OXOMSG 2.2.1.17-2.2.1.19 define them
    for the receiving mailbox owner: PidTagMessageRecipientMe is 0x01 for a To or Cc recipient, and 0x00 for one who
    is neither, such as a Bcc recipient."""
    from windowsharness import exchange, o98corpus_r2
    from windowsharness.emu import Emulator

    server = exchange.install(Emulator(), exchange.ExchangeServer(mailboxes=[exchange.Mailbox("kim", "Kim Ellis"),
                                                                             exchange.Mailbox("bob", "Bob Jones")]))
    tags = (o98corpus_r2.PR_MESSAGE_TO_ME, o98corpus_r2.PR_MESSAGE_CC_ME, o98corpus_r2.PR_MESSAGE_RECIP_ME)

    def flags(mail):
        props = mail.extra(server)
        return tuple(props[t] for t in tags)

    assert flags(o98corpus_r2.Mail("To me")) == (True, False, True)
    assert flags(o98corpus_r2.Mail("Cc me", to=("bob",), cc=("kim",), me=2)) == (False, True, True)
    assert flags(o98corpus_r2.Mail("Bcc me", to=("bob",), me=None)) == (False, False, False)


def test_a_reply_case_waits_for_the_spooler_to_send_the_reply(monkeypatch):
    """With Personal Folders the default store, Outlook submits a rule's reply to the store's Outbox and MAPI's
    spooler sends it later: sent_out waits until the server has the mail, and 0x012F_FromPostmaster waits for its
    reply before the Rules Wizard opens again."""
    from windowsharness import o98corpus_r2

    got = []
    monkeypatch.setattr(o98corpus_r2, "mail_sent", lambda emu: got)
    step = o98corpus_r2.sent_out("RE: Budget review")
    assert not step.until(None)
    got.append({"subject": "RE: Budget review"})
    assert step.until(None)

    monkeypatch.setattr(o97corpus, "_CURRENT", [])
    o97corpus.use(o98corpus_r2.ROUND2)
    case = next(c for c in o98corpus_r2.cases() if c.name == "0x012F_FromPostmaster")
    assert any(getattr(s, "what", "") == "'RE: Budget review' sent" for s in case.window)


def test_a_page_that_lists_the_rules_own_elements_first_is_read():
    """Modify lists the rule's own elements first and Create Rule the message's conditions, so rows out of the
    definition table's order are matched to their definitions; of two definitions with one text, the value tells
    importance from sensitivity."""
    defs = [(0xC8, "sent directly to me"), (0xCB, "from %s"), (0xCD, "with %s in the subject"), (0xD2, "marked as %s"),
            (0xD3, "marked as %s")]
    rows = [("marked as", "private"), ("from", "Bob Jones"), ("sent directly to me", ""),
            ("with  in the subject", "budget"), ("marked as", "importance")]
    assert o98corpus._in_any_order(defs, rows) == [0xD3, 0xCB, 0xC8, 0xCD, 0xD2]
    assert o98corpus._in_any_order(defs, [("marked as", "high importance")]) == [0xD2]
    assert o98corpus._in_any_order(defs, [("in a language of its own", "")]) is None


def test_a_path_is_typed_only_when_the_file_dialog_opened(monkeypatch):
    """Export Rules with no rules shows "There are no rules defined for export." and no file dialog: the path's steps
    are left out, so the case goes on to the Options dialog's Cancel."""
    class Machine:
        def on_idle(self):
            pass

    for opened in (True, False):
        machine = Machine()
        machine.on_idle = lambda emu: None
        machine.on_idle.steps = ["Cancel"]
        monkeypatch.setattr(o98corpus, "file_name_box", lambda emu: 39 if opened else 0)
        _click, give_path = o98corpus.office_file_dialog("C:\\OUT.RWZ", 3205)
        give_path(machine)
        assert (len(machine.on_idle.steps) > 1) == opened and machine.on_idle.steps[-1] == "Cancel"


def test_round_3_case_names_are_new(monkeypatch):
    """Round 3's stems are unique, and none is one of round 1's or round 2's: round 2's Conditions, Actions and
    Exceptions cases are kept in OutlookRulesReader's corpus with Run_ before their names."""
    from windowsharness import o98corpus_r2, o98corpus_r3

    monkeypatch.setattr(o97corpus, "_CURRENT", [o98corpus_r3.ROUND3])
    names = [case.name for case in o98corpus_r3.cases()]
    assert len(names) == len(set(names))
    earlier = {(case.section, case.name) for case in o98corpus_r1.cases()} | {
        (case.section, name) for case in o98corpus_r2.cases() for name in (case.name, "Run_" + case.name)}
    assert not {(case.section, case.name) for case in o98corpus_r3.cases()} & earlier


def test_round_4_case_names_are_new(monkeypatch):
    """Round 4's stems are unique, and none is one of an earlier round's."""
    from windowsharness import o98corpus_r2, o98corpus_r3, o98corpus_r4

    monkeypatch.setattr(o97corpus, "_CURRENT", [o98corpus_r4.ROUND4])
    mine = [(case.section, case.name) for case in o98corpus_r4.cases()]
    assert len(mine) == len(set(mine)) and {section for section, _ in mine} == set(o98corpus_r4.SECTIONS)
    earlier = {(case.section, name) for case in o98corpus_r2.cases() for name in (case.name, "Run_" + case.name)}
    assert not set(mine) & (earlier | {(case.section, case.name) for round in (o98corpus_r1, o98corpus_r3) for case in round.cases()})
