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
