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
