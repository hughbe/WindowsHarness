"""Outlook 97 loading rules files it never writes: real Outlook 97 (OUTLOOK.EXE, RULESWIZ.DLL) on real MAPI, given
hand-made files by Import Rules or as its own rules file when it starts. Each file is one Outlook 97 wrote in the
same run (an export, or its own copy), with bytes changed: a version stamp outside 960706-970102, a file that ends
early, a class schema that isn't 0, object tags MFC can write but Outlook doesn't, a bad class, a Unicode string,
a 32-bit count, dates that are invalid, null or out of range, element identifiers Outlook 97 doesn't know, rules
without their event element or with event flags Outlook doesn't write, and a rule name with no tab.

What each test asserts is what Outlook 97 was seen to do: the messages it showed, the rules its window then listed
(with Outlook's own descriptions of them), and what it saved (OK) and exported again. The Rules Wizard window's steps
are o97corpus's (windowsharness.o97corpus.case_steps): the window opened, Import Rules, the rules described, Export
Rules (to C:\\EXPORT.RWZ) and OK (C:\\WINDOWS\\OUTLOOK.RWZ)."""

import struct
from dataclasses import dataclass
from typing import Callable, List, Optional, Sequence

import pytest

RULES = "C:\\WINDOWS\\OUTLOOK.RWZ"
BASE, HAND = "C:\\BASE.RWZ", "C:\\HAND.RWZ"
DESCRIPTOR = b"\xff\xff\x00\x00\x0c\x00CRuleElement"
SCHEMA = "contains an incorrect schema."
READING = "There was an error reading your rules"


@dataclass
class Seen:
    """What Outlook 97 showed and wrote."""
    messages: List[str]
    descriptions: Optional[List[List[str]]]  # the window's rules, each as Outlook described it, top to bottom
    export: Optional[bytes]  # Export Rules after the load (None: "There are no rules defined for export.")
    own: Optional[bytes]  # Outlook's own copy, as OK saved it
    errors: List[str]
    base: bytes  # the file Outlook wrote, before the bytes were changed
    conflict: bool = False  # the Rules Wizard asked which rules to keep, the profile's or the server's (Client)


def _three():
    """Window_Three's rules: First ("sent directly to me", delete it), Second ("budget" in the subject, mark it as
    high importance) and Third (for sent mail, with an attachment, notify me when it is read)."""
    from windowsharness import o97corpus as oc

    return next(c for c in oc._window_cases() if c.name == "Three").rules


def _dates_rule():
    """A rule with 0x00E1 ("received in a specific date span") after 3/15/97 and before 4/1/97."""
    from windowsharness import o97corpus as oc

    return [oc.RuleSpec([(0xE1, oc.dates(("3/15/97", 35504.0), ("4/1/97", 35521.0)))], [oc.DELETE_IT], name="Dates")]


def imported(edit: Callable[[bytes], bytes], rules=None, then: Sequence[Callable] = ()) -> Seen:
    """The rules (Window_Three's by default) made in the Rules Wizard window and exported to BASE, then deleted;
    BASE edited into HAND, and HAND imported. Then `then` (steps in the window), and the window's usual end."""
    from windowsharness import o97corpus as oc

    rules = list(rules if rules is not None else _three())
    base = []

    def make_hand(emu):
        base.append(bytes(emu.files[BASE]))
        emu.files[HAND] = bytearray(edit(base[0]))

    window = (oc.export_to(BASE) + [s for _ in rules for s in oc.press(0, oc.DELETE)] + [make_hand]
              + oc.import_from(HAND) + list(then))
    case = oc.Case("Hand", "Options", "", rules, window, expect=[])
    built = oc.build(case)
    return Seen(built.messages, built.descriptions, built.export, built.own, built.errors, base[0] if base else b"")


def started(edit: Callable[[bytes], bytes], then: Sequence[Callable] = (), coverage: Optional[dict] = None) -> Seen:
    """Outlook started afresh with Window_Three's own copy (made in this run) edited by `edit` as its rules file, in
    the profile that copy was saved in; then the Rules Wizard window opened, `then`, and the window's usual end.
    With `coverage`, RULESWIZ.DLL's blocks run are added to it (windowsharness.coverage)."""
    from windowsharness import checkpoint, clock, exchange, o97corpus as oc, outlook97, registry, user32

    def make():
        own, profile, server, ended, files = oc._left_by("Three")
        emu, made = oc._new_world(exchange.restore(server))
        clock.advance_to(emu, oc._later(ended))
        registry.table(emu).update(profile)
        for name, data in files.items():
            emu.files[name] = bytearray(data)
        emu.files[RULES] = bytearray(own)
        return emu, made

    emu, _server = checkpoint.reuse(("o97files", "Three"), make)
    base = bytes(emu.files[RULES])
    emu.files[RULES] = bytearray(edit(base))
    emu.message_answers = dict(oc.ANSWERS)
    case = oc.Case("Hand", "Window", "", [], list(then), start=oc.RULES_WIZARD + [answer_conflict])
    steps = outlook97.drive(emu, [oc.ESC] + oc.case_steps(case))
    emu.files.pop(oc.EXPORT_FILE.upper(), None)
    errors = []
    counted: dict = {}
    if coverage is not None:
        oc._count_from_load(emu, counted)
    try:
        stopped = outlook97.start(emu)
    finally:
        if "cov" in counted:
            counted["cov"].stop()
            for address, n in counted["cov"].blocks.items():
                coverage[address] = max(coverage.get(address, 0), n)
    if stopped.kind != "idle":
        errors.append(str(stopped))
    if steps:
        shown = user32.windows(emu).get(user32.GetActiveWindow(emu))
        errors.append(f"{len(steps)} steps not taken; Outlook shows {shown.text if shown else None!r}")
    export, own = emu.files.get(oc.EXPORT_FILE.upper()), emu.files.get(RULES)
    return Seen(list(emu.messages), emu.state.get("descriptions"), bytes(export) if export is not None else None,
                bytes(own) if own is not None else None, errors, base, bool(emu.state.get("o97files_conflict")))


def answer_conflict(emu) -> None:
    """A step: if the Rules Wizard asks "Rules created in this profile conflict with rules on the Microsoft Exchange
    Server..." (dialog 234), Client, which keeps the rules Outlook loaded; otherwise nothing."""
    from windowsharness import o97corpus as oc

    try:
        oc._control(emu, oc.CONFLICT_SERVER)
    except LookupError:
        return
    emu.state["o97files_conflict"] = True
    oc._click_at(emu, oc._control(emu, oc.CONFLICT_CLIENT))


# ----- editing a file Outlook wrote ----------------------------------------------------------------------------------

def replace_once(old: bytes, new: bytes) -> Callable[[bytes], bytes]:
    def edit(data: bytes) -> bytes:
        assert data.count(old) == 1, (old, data.count(old))
        return data.replace(old, new)
    return edit


def replace_nth(old: bytes, new: bytes, n: int) -> Callable[[bytes], bytes]:
    """The n-th (from 0) occurrence of `old` replaced."""
    def edit(data: bytes) -> bytes:
        at = -1
        for _ in range(n + 1):
            at = data.index(old, at + 1)
        return data[:at] + new + data[at + len(old):]
    return edit


def element(ident: int, params: int = 0) -> bytes:
    """An element's identifier and NumberOfParameters, as they follow its object tag."""
    return struct.pack("<II", ident, params)


def cut(length: int) -> Callable[[bytes], bytes]:
    return lambda data: data[:length]


def at_offset(offset: int, value: bytes) -> Callable[[bytes], bytes]:
    return lambda data: data[:offset] + value + data[offset + len(value):]


def name_field(name: bytes) -> bytes:
    """A rule name as Outlook 97 writes it: a 1-byte length and the ANSI characters."""
    return bytes([len(name)]) + name


THIRD = name_field(b"Third\tBuild as I go")
FIRST = name_field(b"First\tBuild as I go")
# Third's elements in the export: 0x0190 (sent, 4), 0x0064, 0x00DE (with an attachment), 0x013A (notify when read)
SENT_EVENT = b"\xff\xff\x00\x00\x0c\x00CRuleElement" + element(0x190, 1) + struct.pack("<II", 0, 4)
ATTACHMENT = b"\x01\x80" + element(0xDE)


def utf16_name(text: str) -> bytes:
    """A name in MFC's Unicode CString form: FF, the WORD FFFE, then the length and UTF-16 characters."""
    return b"\xff\xfe\xff" + bytes([len(text)]) + text.encode("utf-16-le")


def modify(index: int = 0, nexts: int = 3) -> list:
    """Steps: the window's rule `index` (0 is the first imported, Third) opened with Modify, Next `nexts` times
    (the conditions, actions and exceptions pages), then the wizard's Cancel."""
    from windowsharness import o97corpus as oc

    return oc.press(index, oc.MODIFY) + [oc.click(text=b"&Next >")] * nexts + [oc.click(oc.IDCANCEL)]


def _date_status(status: int, date: Optional[float] = None) -> Callable[[bytes], bytes]:
    """The After date of 0x00E1 (3/15/97, 35504.0) given another status, or another date."""
    old = struct.pack("<Id", 0, 35504.0)
    return replace_once(old, struct.pack("<Id", status, 35504.0 if date is None else date))


# Each hand-made file: how it is made from the file Outlook wrote, and the rules to start from (Window_Three's
# export, unless named)
IMPORTS = {
    "schema_1": (replace_once(DESCRIPTOR, b"\xff\xff\x01\x00\x0c\x00CRuleElement"),),
    "back_reference": (replace_nth(b"\x01\x80" + element(0x64, 1), b"\x01\x00" + element(0x64, 1), 0),),
    "null_tag": (replace_once(ATTACHMENT, b"\x00\x00"),),
    "big_tag": (replace_nth(b"\x01\x80" + element(0x64, 1), b"\xff\x7f\x01\x00\x00\x80" + element(0x64, 1), 0),),
    "class_index_0": (replace_nth(b"\x01\x80" + element(0x64, 1), b"\x00\x80" + element(0x64, 1), 0),),
    "class_index_5": (replace_nth(b"\x01\x80" + element(0x64, 1), b"\x05\x80" + element(0x64, 1), 0),),
    "class_name": (replace_once(DESCRIPTOR, b"\xff\xff\x00\x00\x0c\x00CRuleElemenX"),),
    "class_name_64": (replace_once(DESCRIPTOR, b"\xff\xff\x00\x00\x40\x00" + b"C" * 64),),
    "unicode_name": (replace_once(THIRD, utf16_name("Third\tBuild as I go")),),
    "count32_rules": (lambda d: b"\xff\xff" + struct.pack("<I", 3) + d[2:],),
    "count32_elements": (replace_once(THIRD + struct.pack("<IIIH", 1, 0, 0, 4),
                                      THIRD + struct.pack("<IIIHI", 1, 0, 0, 0xFFFF, 4)),),
    "element_0x013D": (replace_once(ATTACHMENT, b"\x01\x80" + element(0x13D)),),
    "element_0x00D1": (replace_once(ATTACHMENT, b"\x01\x80" + element(0xD1)),),
    "element_0x0191": (replace_once(ATTACHMENT, b"\x01\x80" + element(0x191)),),
    "element_0x0213": (replace_once(ATTACHMENT, b"\x01\x80" + element(0x213)),),
    "no_event": (lambda d: replace_once(THIRD + struct.pack("<IIIH", 1, 0, 0, 4),
                                        THIRD + struct.pack("<IIIH", 1, 0, 0, 3))(
        replace_once(SENT_EVENT + b"\x01\x80", DESCRIPTOR)(d)), None, modify()),
    "event_0": (replace_once(SENT_EVENT, SENT_EVENT[:-4] + struct.pack("<I", 0)), None, modify()),
    "event_8": (replace_once(SENT_EVENT, SENT_EVENT[:-4] + struct.pack("<I", 8)), None, modify()),
    "event_5": (replace_once(SENT_EVENT, SENT_EVENT[:-4] + struct.pack("<I", 5)), None, modify()),
    # elements whose events don't fit the rule's: "notify me when it is read" (0x013A, sent only) in First, which is
    # for arriving mail, in place of "delete it"; "sent directly to me" (0x00C8, arriving only) and "except if sent
    # directly to me" (0x01F4) in Third, which is for sent mail, in place of "which has an attachment"
    "mask_action": (replace_once(b"\x01\x80" + element(0x12D), b"\x01\x80" + element(0x13A)), None, modify(2)),
    "mask_condition": (replace_once(ATTACHMENT, b"\x01\x80" + element(0xC8)), None, modify(0)),
    "mask_exception": (replace_once(ATTACHMENT, b"\x01\x80" + element(0x1F4)), None, modify(0)),
    "no_tab": (replace_once(THIRD, name_field(b"Third")),),
    "empty": (lambda d: b"\x00\x00",),
    "cut_in_name": (cut(0x10),),
    "date_invalid": (_date_status(1), "dates"),
    "date_null": (_date_status(2), "dates"),
    "date_after_9999": (_date_status(0, 3000000.0), "dates"),
    "date_before_100": (_date_status(0, -700000.0), "dates"),
}

STARTS = {
    "version_960705": (at_offset(0, struct.pack("<I", 960705)),),
    "version_970103": (at_offset(0, struct.pack("<I", 970103)),),
    "version_980413": (at_offset(0, struct.pack("<I", 980413)),),
    "cut_6": (cut(6),),
    "cut_34": (cut(34),),
    "prompt_2": (at_offset(28, struct.pack("<I", 2)),),
}


def run_import(name: str) -> Seen:
    edit, *rest = IMPORTS[name]
    rules = _dates_rule() if rest and rest[0] == "dates" else None
    then = rest[1] if len(rest) > 1 else ()
    return imported(edit, rules, then)


def run_start(name: str, coverage: Optional[dict] = None) -> Seen:
    edit, *rest = STARTS[name]
    return started(edit, rest[0] if rest else (), coverage)


# ----- what Outlook 97 does with each ---------------------------------------------------------------------------------

IMPROPER = "The file you are trying to import has an improper format. No rules were added."
NO_EXPORT = "There are no rules defined for export."
EVENT_CHANGE = ("Changing the event type will remove all conditions, actions and exceptions. Are you sure you wish this "
                "to happen?")
# The Office Assistant shows the message's line break as a space
NOT_SET = ("A value in the Rule Description box has not been set. To set a value, click underlined words at the "
           "bottom of the Rules Wizard.")
NO_SELECTION = "There are no rules in your current selection. Do you wish to proceed?"  # its closing line break isn't drawn
ACCESS_VIOLATION = "ExitProcess(3221225477)"  # 0xC0000005: Outlook ends on an access violation nothing handles
THREE = [[" Apply this rule after I send the message", " which has an attachment", " notify me when it is read"],
         [" Apply this rule after the message arrives", " with budget in the subject", " mark it as high importance"],
         [" Apply this rule after the message arrives", " sent directly to me", " delete it"]]


def after_import(seen: Seen) -> List[str]:
    """The messages from the import on: those after the last "Delete rule" question."""
    at = max([i for i, m in enumerate(seen.messages) if m.startswith("Delete rule")] or [-1])
    return seen.messages[at + 1:]


@pytest.mark.parametrize("name", ["schema_1", "class_index_0", "class_index_5", "class_name", "class_name_64",
                                  "element_0x013D", "element_0x00D1", "element_0x0191", "element_0x0213",
                                  "cut_in_name"])
def test_import_refuses(name):
    """A class schema other than 0, a class index of 0 or past the classes read, a class name that isn't
    CRuleElement or is 64 characters long, an element identifier Outlook 97 has no definition for (0x013D and 0x00D1
    inside its ranges, 0x0191 between them, 0x0213 after them), and a file that ends inside a rule name: "The file
    you are trying to import has an improper format. No rules were added." Nothing is added."""
    seen = run_import(name)
    assert not seen.errors
    assert after_import(seen) == [IMPROPER, NO_EXPORT]
    assert seen.descriptions == [] and seen.export is None


@pytest.mark.parametrize("name", ["back_reference", "null_tag"])
def test_import_ends_outlook(name):
    """An object tag that refers back to an object already read (0x0001, the class's own entry) in place of a
    class tag, and a null object tag (0x0000) in place of an element: Outlook 97 reads them as MFC does, then uses
    what it got as a rule element and ends on an access violation, with no message."""
    seen = run_import(name)
    assert any(ACCESS_VIOLATION in e for e in seen.errors), seen.errors
    assert after_import(seen) == []


@pytest.mark.parametrize("name", ["big_tag", "unicode_name", "count32_rules", "count32_elements"])
def test_import_reads_and_writes_back_outlook_s_form(name):
    """A big object tag (0x7FFF and the DWORD 0x80000001), a rule name as a Unicode CString (FF FE FF, the length,
    UTF-16), and the rule and element counts as FFFF and a DWORD: Outlook 97 reads each with no message, and exports
    the rules again as it wrote them in the first place."""
    seen = run_import(name)
    assert not seen.errors and after_import(seen) == []
    assert seen.descriptions == THREE
    assert seen.export == seen.base


@pytest.mark.parametrize("name, event_line", [
    ("no_event", None),
    ("event_0", " Apply this rule after arrival"),
    ("event_8", " Apply this rule after the server receives the message"),
    ("event_5", " Apply this rule after the message arrives or after I send the message")])
def test_events_outlook_does_not_write(name, event_line):
    """Third (for sent mail) without its 0x0190, or with its event flags 0, 8 (the server's) or 5 (arrives and
    sent): Outlook 97 loads each as it is and exports it unchanged. Its description has no event line for the
    missing 0x0190, and words of its own for the others. Modify, then Next through the pages: Outlook asks
    "Changing the event type will remove..." (Yes), and with flags 0 or 8 says twice "A value in the Rule Description
    box has not been set."; then Cancel keeps the rule."""
    seen = run_import(name)
    assert not seen.errors
    assert seen.export == IMPORTS[name][0](seen.base)
    assert seen.descriptions[0] == ([event_line] if event_line else []) + THREE[0][1:]
    assert seen.descriptions[1:] == THREE[1:]
    assert after_import(seen) == [EVENT_CHANGE] + ([NOT_SET, NOT_SET] if name in ("event_0", "event_8") else [])


@pytest.mark.parametrize("name, description", [
    ("mask_action", (2, [" Apply this rule after the message arrives", " sent directly to me",
                         " notify me when it is read"])),
    ("mask_condition", (0, [" Apply this rule after I send the message", " sent directly to me",
                            " notify me when it is read"])),
    ("mask_exception", (0, [" Apply this rule after I send the message", " notify me when it is read",
                            " except if sent directly to me"]))])
def test_elements_for_the_other_event(name, description):
    """"Notify me when it is read" (sent mail only) in First, which is for arriving mail; "sent directly to me" and
    "except if sent directly to me" (arriving mail only) in Third, which is for sent mail. Outlook 97 loads and
    describes them. Modify and Next through the pages asks "Changing the event type will remove..." (Yes), and
    Cancel keeps the rule. The export is the file as imported, except that the exception, which the file had before
    the action, is written after it."""
    seen = run_import(name)
    assert not seen.errors and after_import(seen) == [EVENT_CHANGE]
    index, lines = description
    assert seen.descriptions[index] == lines
    hand = IMPORTS[name][0](seen.base)
    if name == "mask_exception":
        exception, action = b"\x01\x80" + element(0x1F4), b"\x01\x80" + element(0x13A)
        hand = hand.replace(exception + action, action + exception)
    assert seen.export == hand


def test_rule_name_without_a_tab():
    """A rule name with no tab (so no template name after it): loaded with no message, and exported with a tab
    added after the name ("Third\\t")."""
    seen = run_import("no_tab")
    assert not seen.errors and after_import(seen) == []
    assert seen.descriptions == THREE
    assert seen.export == replace_once(name_field(b"Third"), name_field(b"Third\t"))(IMPORTS["no_tab"][0](seen.base))


def test_empty_file():
    """An export with no rules (00 00), which Outlook 97's Export Rules never writes ("There are no rules defined
    for export."): imported with no message, and nothing added."""
    seen = run_import("empty")
    assert not seen.errors and after_import(seen) == [NO_EXPORT]
    assert seen.descriptions == []


@pytest.mark.parametrize("name", ["version_960705", "version_970103", "version_980413"])
def test_start_with_a_version_outside_970102(name):
    """Outlook started with its rules file at version 960705 (before the oldest it reads, 960706), 970103 or 980413
    (Outlook 2000's): "There was an error reading your rules:  your rules contains an incorrect schema.". The file is
    deleted and Outlook has no rules. The Rules Wizard window then finds the server's copy of the rules (Window_Three's
    uploads) differs from the profile's and asks which to keep: Client, and Yes to "There are no rules in your current
    selection. Do you wish to proceed?". OK, with no rules, writes no file."""
    seen = run_start(name)
    assert not seen.errors
    assert seen.messages == ["There was an error reading your rules:  your rules contains an incorrect schema.",
                             NO_SELECTION, NO_EXPORT]
    assert seen.conflict and seen.descriptions == [] and seen.own is None


def test_start_with_a_file_of_6_bytes():
    """A rules file that ends 2 bytes into the header's second field: Outlook 97 reads past its end with no message
    and starts with no rules. The file is kept as it was: OK, with no rules, writes no file."""
    seen = run_start("cut_6")
    assert not seen.errors
    assert seen.messages == [NO_SELECTION, NO_EXPORT]
    assert seen.descriptions == [] and seen.own == seen.base[:6]


def test_start_with_a_file_of_34_bytes():
    """A rules file that ends 2 bytes into the header's last field: "There was an error reading your rules:   has a
    bad format.", and the file is deleted."""
    seen = run_start("cut_34")
    assert not seen.errors
    assert seen.messages == ["There was an error reading your rules:   has a bad format.", NO_SELECTION, NO_EXPORT]
    assert seen.descriptions == [] and seen.own is None


def test_start_with_prompt_to_convert_2():
    """PromptToConvertInboxAssistantRules 2, which Outlook 97 never writes: loaded with no message, and saved back
    as 2 (the Options dialog was opened, for Export Rules, and cancelled)."""
    seen = run_start("prompt_2")
    assert not seen.errors and seen.messages == []
    assert seen.descriptions == THREE
    assert seen.own == STARTS["prompt_2"][0](seen.base)


@pytest.mark.parametrize("name", ["date_invalid", "date_null", "date_after_9999", "date_before_100"])
def test_dates_outlook_does_not_write(name):
    """0x00E1's After date with the status invalid (1) or null (2), or a date after 31 December 9999 (3000000.0) or
    before 1 January 100 (-700000.0): loaded with no message, and exported unchanged. The description's After date
    isn't a date: GetDateFormatA refuses the SYSTEMTIME COleDateTime gives for it, and Outlook 97 doesn't check, so
    the line shows whatever was in its buffer."""
    import re

    seen = run_import(name)
    assert not seen.errors and after_import(seen) == []
    assert seen.export == IMPORTS[name][0](seen.base)
    (rule,) = seen.descriptions
    line = rule[1]
    assert line.startswith(" received after ") and line.endswith(" and before 4/1/97")
    assert not re.search(r"\d+/\d+/\d+", line[len(" received after "):-len(" and before 4/1/97")])


@pytest.mark.timeout(1500)
def test_modify_on_a_rule_with_no_event_and_no_parameter_ends_outlook_97():
    """A rule of only "sent directly to me" (0x00C8) and "delete it" (0x012D), made by hand and imported: no 0x0190,
    so Modify starts the wizard on its last page. That page's PSN_SETACTIVE reads the wizard's Finish button 0x4000,
    which the sheet creates only after COMCTL32 has activated the start page inside WM_INITDIALOG: GetDlgItem gives
    NULL, the read faults at 0x1001B3BA (as linked), and the access violation reaches Outlook's unhandled exception
    filter, which ends Outlook 97 with the exception's code."""
    from windowsharness import o97corpus as oc
    from windowsharness import o97corpus_r3c as r3c

    case = oc.Case("NoEvent_Modify", "Options", "", [r3c.A],
                   r3c.imported([r3c.TO_ME, r3c.DELETE_ELEMENT]) + oc.press(1, oc.MODIFY), expect=[])
    seen = []
    case.check = lambda emu, built: seen.append((emu.module_named("RULESWIZ.DLL").base, [
        e for e in emu.events if e[0] in ("AccessViolation", "UnhandledExceptionFilter")])) or []
    built = oc.build(case)
    assert any("ExitProcess(3221225477)" in e for e in built.errors)
    base, faults = seen[0]
    at = 0x1001B3BA - 0x10000000 + base
    assert faults[:2] == [("AccessViolation", at, 0x1C, 0), ("UnhandledExceptionFilter", 0xC0000005, at)]


@pytest.mark.timeout(1500)
def test_outlook_97_s_export_of_rules_it_loaded_at_970101_imports_only_where_it_was_made():
    """Outlook started with Property_Author's own copy stamped 970101, whose document properties have no
    MatchIfMissing: Export Rules writes them without it. Imported back in the same run, the file is read as it was
    written and its rule is added. Imported in a new profile, it is read with MatchIfMissing, and refused: "The file
    you are trying to import has an improper format. No rules were added."."""
    from windowsharness import o97corpus as oc
    from windowsharness.o97corpus_file import IMPROPER
    from windowsharness.o97corpus_r3a import before_970102, rules_file
    from windowsharness.o97corpus_r3c import put_file

    exported = []
    same = oc.Case("Export970101_Import", "Window", "", [],
                   oc.export_to(BASE) + [lambda emu: exported.append(bytes(emu.files[BASE]))] + oc.import_from(BASE),
                   starts_with="Property_Author", profile_setup=rules_file(before_970102), expect=[])
    built = oc.build(same)
    assert IMPROPER not in built.messages and len(built.descriptions) == 2
    fresh = oc.Case("Import970101Export", "Options", "", [], [put_file(HAND, exported[0])] + oc.import_from(HAND),
                    expect=[])
    built = oc.build(fresh)
    assert IMPROPER in built.messages and built.descriptions == []
