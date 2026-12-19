"""How the Outlook 97 corpus runner deals out its cases and reports one that raises."""
from windowsharness import o97corpus


def _case(name):
    return o97corpus.Case(name, "Options", "a case", [])


def test_cases_not_timed_go_first_then_the_slowest():
    todo = [_case("Quick"), _case("New"), _case("Slow"), _case("Middling")]
    timings = {"Quick": 2.0, "Slow": 900.0, "Middling": 30.0}
    assert [c.name for c in o97corpus._slowest_first(todo, timings)] == ["New", "Slow", "Middling", "Quick"]


def test_a_case_that_raises_is_a_failure_with_its_traceback(monkeypatch, tmp_path, capsys):
    def build(case, coverage=None):
        raise RuntimeError("the emulator stopped")

    monkeypatch.setattr(o97corpus, "build", build)
    stem, entry = o97corpus._make_safely(_case("Broken"), str(tmp_path), None)
    assert stem == "Outlook97_Options_Broken"
    assert len(entry["problems"]) == 1
    assert entry["problems"][0].startswith("raised Traceback")
    assert "RuntimeError: the emulator stopped" in entry["problems"][0]
    assert capsys.readouterr().out.startswith("FAIL Outlook97_Options_Broken  raised Traceback")


def test_a_case_on_another_code_page_gets_a_machine_of_its_own_and_its_manifest_names_the_code_page(monkeypatch,
                                                                                                   tmp_path):
    """Case.ansi_code_page: Outlook is started afresh for the case, on a machine made with that ANSI code page
    (_new_world, outlook97.emulator), and the manifest entry says which code page the files' strings are in."""
    made = []

    class Stopped(Exception):
        pass

    def new_world(server=None, mailbox=True, windows95=False, ansi_code_page=None):
        made.append(ansi_code_page)
        raise Stopped

    monkeypatch.setattr(o97corpus, "_new_world", new_world)
    japanese = o97corpus.Case("Japanese", "Options", "a case", [], ansi_code_page=932)
    assert o97corpus._fresh(japanese) and not o97corpus._fresh(_case("Plain"))
    try:
        o97corpus.build(japanese)
    except Stopped:
        pass
    assert made == [932]

    def build(case, coverage=None):
        return o97corpus.Built(b"export", b"own", [], [], None, 0)

    monkeypatch.setattr(o97corpus, "build", build)
    _stem, entry = o97corpus._make(japanese, str(tmp_path), None)
    assert entry["ansiCodePage"] == 932
    assert "ansiCodePage" not in o97corpus._make(_case("Plain"), str(tmp_path), None)[1]


def test_the_programs_a_case_starts_are_listed_with_whether_they_ran():
    """Each request to start a program after the marks is listed once, in the order made: a program the run doesn't
    let run, one that isn't there, and requests made before the marks are left out."""
    from windowsharness import kernel
    from windowsharness.emu import Emulator

    emu = Emulator()
    emu.files["C:\\TOOLS\\RUN.EXE"] = b"MZ"
    kernel._start_program(emu, "C:\\TOOLS\\RUN.EXE before")
    marks = o97corpus._event_marks(emu)
    kernel._start_program(emu, '"C:\\TOOLS\\RUN.EXE" -x')
    kernel._start_program(emu, "MISSING.EXE")
    assert o97corpus.started_programs(emu, marks) == [
        {"command": '"C:\\TOOLS\\RUN.EXE" -x', "file": "C:\\TOOLS\\RUN.EXE", "ran": False, "process": 1},
        {"command": "MISSING.EXE", "file": None, "ran": False, "process": 1}]


def test_each_case_has_a_time_limit_from_its_corpus_or_the_command_line(monkeypatch, tmp_path):
    """build gives the emulator the corpus's case_seconds (Emulator.set_deadline), so a case that runs on stops as
    FAIL. --case-seconds sets WINDOWSHARNESS_CASE_SECONDS, which the --jobs workers inherit; 0 is no limit."""
    monkeypatch.delenv("WINDOWSHARNESS_CASE_SECONDS", raising=False)
    monkeypatch.setattr(o97corpus, "cases", lambda: [])
    assert o97corpus.case_seconds() == o97corpus.OUTLOOK97.case_seconds == 1800.0
    o97corpus.main(["--out", str(tmp_path), "--only", "No such case", "--case-seconds", "60"])
    assert o97corpus.case_seconds() == 60.0
    o97corpus.main(["--out", str(tmp_path), "--only", "No such case", "--case-seconds", "0"])
    assert o97corpus.case_seconds() is None
