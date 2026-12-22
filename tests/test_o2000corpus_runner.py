"""The Outlook 2000 corpus (o2000corpus) on o97corpus's runner: its cases, and the check every case has."""

import struct

from windowsharness import o97corpus, o2000corpus, o2000corpus_r1 as r1


def test_every_element_offered_has_a_case_for_each_event(monkeypatch):
    monkeypatch.setattr(o97corpus, "_CURRENT", [o2000corpus.OUTLOOK2000])
    names = [case.name for case in o97corpus.cases()]
    assert len(names) == len(set(names))
    for offered, suffix in ((r1.RECEIVED, ""), (r1.SENT, "_Sent")):
        for element in sum(offered, []):
            assert f"0x{element:04X}{suffix}" in names
    assert [f"0x{e:04X}" in names for e in (0xEE, 0x214, 0xED, 0x145)] == [False] * 4  # not offered


def test_a_case_without_the_assistant_fails(monkeypatch):
    """Every case is checked for the Office Assistant: its process, and its window."""
    from windowsharness.emu import Emulator

    assert o2000corpus.OUTLOOK2000.every_case is o2000corpus.assistant_shown
    assert o2000corpus.assistant_shown(Emulator(), None) == ["the Office Assistant isn't shown"]


def test_an_element_made_for_a_file_is_laid_out_as_outlook_writes_it():
    """0x00CD with the word "report", from the bytes Outlook 98 and Outlook 2000 write."""
    assert r1.element(0xCD, "report") == bytes.fromhex("0180cd0000000100000000000000") + b"\6report"
    assert r1.element(0x12D) == bytes.fromhex("01802d01000000000000")
    changed = r1.replaced(r1.element(0x12D), r1.element(0x148), 980413)(struct.pack("<I", 970812) + r1.element(0x12D))
    assert changed == struct.pack("<I", 980413) + r1.element(0x148)
