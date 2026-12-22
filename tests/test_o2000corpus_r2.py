"""Outlook 2000's second round of corpus cases (o2000corpus_r2): how its cases are split into sessions, and the runner's
later sessions. No Outlook is run here."""

import struct
from types import SimpleNamespace

import pytest

from windowsharness import o97corpus, o2000corpus, o2000corpus_r2 as r2
from windowsharness.emu import EmuError


@pytest.fixture
def cases(monkeypatch):
    monkeypatch.setattr(o97corpus, "_CURRENT", [r2.ROUND2])
    return r2.cases()


def test_every_case_has_a_name_of_its_own(cases, monkeypatch):
    names = [case.name for case in cases]
    assert len(names) == len(set(names))
    monkeypatch.setattr(o97corpus, "_CURRENT", [o2000corpus.OUTLOOK2000])
    assert not set(names) & {case.name for case in o97corpus.cases()}  # nor one of the first round's
    assert {case.section for case in cases} == set(r2.SECTIONS)


def test_personal_folders_sessions_have_one_message_and_no_export(cases):
    """The licence verification ends Outlook just after the rules have run on the first message."""
    for case in cases:
        if case.profile_setup is o97corpus.personal_folders_default:
            for session in case.later:
                assert not session.export and session.may_leave


def test_a_redirect_rule_for_personal_folders_is_made_from_forward_as_an_attachment():
    old, new = struct.pack("<II", 0x147, 1), struct.pack("<II", 0x144, 1)
    assert r2.redirected(b"abc" + old + b"def") == b"abc" + new + b"def"
    with pytest.raises(AssertionError):
        r2.redirected(b"abc")


def test_only_the_licence_verification_counts_as_ending_itself():
    """TerminateProcess(1) called by MSO9.DLL's licence verification, and not another way of ending."""
    ended = EmuError("exit", "TerminateProcess(1)", 0)
    assert not o2000corpus.ended_by_licence_check(ended)  # called from somewhere else
    ended.caller = o2000corpus.LICENCE_CHECK_ENDS
    assert o2000corpus.ended_by_licence_check(ended)
    crashed = EmuError("exit", "ExitProcess(3221225477)", 0)
    crashed.caller = o2000corpus.LICENCE_CHECK_ENDS
    assert not o2000corpus.ended_by_licence_check(crashed)


def test_terminate_process_says_where_it_was_called_from():
    from windowsharness.emu import Emulator
    from windowsharness.winapi import HANDLERS

    emu = Emulator()
    esp = emu.alloc(64)
    emu.put_u32(esp, 0x12345678)
    from unicorn.x86_const import UC_X86_REG_ESP

    emu.uc.reg_write(UC_X86_REG_ESP, esp)
    with pytest.raises(EmuError) as ended:
        HANDLERS["TerminateProcess"][0](emu, 0xFFFFFFFF, 1)
    assert ended.value.caller == 0x12345678 and str(ended.value) == "exit at 0x00000000: TerminateProcess(1)"


def _run(monkeypatch, stopped, left: int, may_leave: int, export: bool = True, ends=None):
    """_later_session with Outlook replaced: it stops as `stopped` says with `left` of its steps not taken."""
    from windowsharness import outlook97

    files = {o97corpus.EXPORT_FILE.upper(): b"later", r2.ROUND2.rules_file.upper(): b"own later"}

    def resume(emu):
        emu.files.update(files)
        return stopped
    emu = SimpleNamespace(files={}, messages=[], message_answers={}, events=[], state={}, set_deadline=lambda *a: None)
    monkeypatch.setattr(o97corpus, "_CURRENT", [r2.replace(r2.ROUND2, every_case=None)])
    monkeypatch.setattr(o97corpus, "_start_from", lambda *a: (emu, None))
    monkeypatch.setattr(o97corpus, "_event_marks", lambda emu: {})
    monkeypatch.setattr(o97corpus, "started_programs", lambda emu, marks: [])
    monkeypatch.setattr(o97corpus.user32, "windows", lambda emu: {})
    monkeypatch.setattr(o97corpus.user32, "GetActiveWindow", lambda emu: 0)
    monkeypatch.setattr(outlook97, "drive", lambda emu, steps: list(steps)[len(steps) - left:])
    monkeypatch.setattr(outlook97, "resume", resume)
    built = o97corpus.Built(b"first", b"own first", [], [])
    session = o97corpus.Session("Mail", [lambda emu: None] * 5, export=export, may_leave=may_leave, ends=ends)
    o97corpus._later_session(o97corpus.Case("A", "Actions", "", []), session, None, built, None)
    return built


def _licence():
    ended = EmuError("exit", "TerminateProcess(1)", 0)
    ended.caller = o2000corpus.LICENCE_CHECK_ENDS
    return ended


def test_a_session_that_ends_itself_early_keeps_the_first_session_s_files(monkeypatch):
    built = _run(monkeypatch, _licence(), left=2, may_leave=2, export=False)
    assert (built.export, built.own, built.errors) == (b"first", b"own first", [])
    assert built.cut == ["Mail, with 2 steps left"]


def test_a_session_that_ends_before_its_steps_are_done_is_a_failure(monkeypatch):
    built = _run(monkeypatch, _licence(), left=3, may_leave=2, export=False)
    assert len(built.errors) == 2 and "3 steps not taken" in built.errors[1] and built.cut == []


def test_a_session_that_takes_every_step_gives_the_case_its_files(monkeypatch):
    built = _run(monkeypatch, SimpleNamespace(kind="idle"), left=0, may_leave=0)
    assert (built.export, built.own, built.errors, built.cut) == (b"later", b"own later", [], [])


def test_a_session_a_rule_is_to_end_must_end_that_way(monkeypatch):
    """A custom action that ends Outlook: the case keeps the first session's files."""
    built = _run(monkeypatch, EmuError("exit", "ExitProcess(3)", 0), left=4, may_leave=0, ends="ExitProcess(3)")
    assert (built.export, built.errors, built.cut) == (b"first", [], ["Mail, by ExitProcess(3)"])
    built = _run(monkeypatch, _licence(), left=4, may_leave=0, ends="ExitProcess(3)")
    assert built.errors and "not ExitProcess(3)" in built.errors[0]


def test_checks_of_what_was_sent():
    subject = "0037001E"
    numbers = {subject: "Budget numbers", "00390040": 0, "000F0040": 30 * 600_000_000 + 1, "80010101E": ["Business"]}
    lunch = {subject: "Lunch plans", "00390040": 0}
    got = {"sent_messages": [{"props": numbers}, {"props": lunch}],
           "sent": [{"subject": "Budget numbers", "to": ["Bob Jones"]}, {"subject": "Lunch plans", "to": []}]}
    assert r2.deferred_30_minutes(got) == r2.only_budget_categorised(got) == r2.copied_to_bob(got) == []
    lunch["80010101E"] = ["Business"]
    got["sent"][1]["to"] = ["Bob Jones"]
    assert r2.only_budget_categorised(got) and r2.copied_to_bob(got)


def test_each_action_that_fails_turns_the_rule_off_and_the_next_that_works_turns_it_on():
    ran = [("test", "0x00CD", 7.8), ("action", "0x0148", 7.8), ("failed", 0, 1), ("action", "0x0130", 7.8), ("worked", 1, 0)]
    assert r2.turned_off(0x148)({"ran": ran}) == []
    assert r2.turned_off()({"ran": ran}) and r2.turned_off(0x148, 0x130)({"ran": ran}) and r2.turned_off(0x148)({"ran": []})
