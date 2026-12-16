"""Outlook 97 corpus cases from the third coverage round, group a (windowsharness.o97corpus): see
out/o97-coverage-round3/targets-a.json for the RULESWIZ.DLL branch sides they aim at.

The cases are about the rules file Outlook 97 reads as it starts (a file at another version, cut short, written at
970101, with event Flags or elements its wizard doesn't make), the ends of CArchive's buffer inside chosen fields,
Outlook's result windows, client rules that run on arriving mail, deferred action messages, and the wizard's Finish.

A file Outlook didn't write itself is made from one it did: a case's own copy (starts_with), changed as the case
says before Outlook starts (profile_setup).
"""

from __future__ import annotations

import struct
from typing import Callable, List

from .o97corpus import (DELETE, DELETE_IT, MAILBOX_PATH, MODIFY, RULES_FILE, RULES_WIZARD, SENT_DIRECTLY, Built,
                        Case, RuleSpec, click, expected, folder, settled, message, press, rule_steps)

READ_ERROR = "There was an error reading your rules"


def _rule(name: str, on: bool = True) -> RuleSpec:
    return RuleSpec([SENT_DIRECTLY], [DELETE_IT], name=name, on=on)


A = _rule("First")


# ----- checks ------------------------------------------------------------------------------------------------------

def every(*checks: Callable):
    return lambda emu, built: [p for c in checks for p in c(emu, built)]


def shown(*fragments: str):
    """A check: Outlook showed a message with each piece of text."""
    def check(emu, built: Built) -> List[str]:
        return [f"no message with {f!r}: {built.messages}" for f in fragments
                if not any(f in m for m in built.messages)]
    return check


def note(key: str):
    """A check that prints what Outlook showed, for the report; never a problem."""
    def check(emu, built: Built) -> List[str]:
        print(f"NOTE {key}: messages {built.messages}", flush=True)
        return []
    return check


# ----- the rules file, changed before Outlook starts ---------------------------------------------------------------

def rules_file(change: Callable[[bytes], bytes]):
    """A profile_setup: the profile's rules file (the starting case's own copy) changed by `change`."""
    def setup(emu):
        key = RULES_FILE.upper()
        emu.files[key] = bytearray(change(bytes(emu.files[key])))
    return setup


def stamped(version: int) -> Callable[[bytes], bytes]:
    """The file with another version stamp (its first u32, Rules §4.1)."""
    return lambda data: struct.pack("<I", version) + data[4:]


def cut(length: int) -> Callable[[bytes], bytes]:
    """The file cut short after `length` bytes."""
    return lambda data: data[:length]


# ----- the cases ---------------------------------------------------------------------------------------------------

def _startup_cases() -> List[Case]:
    cases = []
    # A file at a version Outlook 97 doesn't read: one older than the oldest it reads (960706), one newer than its own
    # (970102), as Outlook 98 writes (980413)
    for name, version in (("Version960705", 960705), ("Version980413", 980413)):
        cases.append(Case(f"R3a_Startup_{name}", "Window", f"Outlook started with a rules file stamped {version} "
                          "(Window_Three's own copy with that stamp): \"There was an error reading your rules: your "
                          "rules contains an incorrect schema.\", the file is deleted and the window opens with no "
                          "rules; a rule made and OK", [A], starts_with="Three", server_from="",
                          profile_setup=rules_file(stamped(version)),
                          check=every(shown(READ_ERROR), note(f"Startup_{name}"))))
    # A file cut short inside its header, in the u32 after the version stamp: each of the header's u32s after it is
    # then read past the end of the file
    cases.append(Case("R3a_Startup_Cut6", "Window", "Outlook started with a rules file cut short after 6 bytes, "
                      "inside the header's first u32 after the version stamp; a rule made and OK", [A],
                      starts_with="Three", server_from="", profile_setup=rules_file(cut(6)), check=note("Cut6")))
    return cases


# ----- client rules on arriving mail, and the result windows -------------------------------------------------------

# A rule's 0x0190 element ("apply this rule after the message arrives"): its ID, the DWORD 1 Outlook 97 writes
# after an element's ID, and the EventParameter's Reserved; its Flags follow (EventParameter.md)
EVENT_ELEMENT = struct.pack("<3I", 0x0190, 1, 0)


def _expected_of(cases: Callable[[], List[Case]], name: str, rule: int = 0, **changes) -> List[dict]:
    """What the files of the case `name` (one of `cases()`) hold, with `changes` made to its `rule`th rule; a change
    to None leaves that key out, so it isn't checked."""
    from .o97corpus import expected

    case = next(c for c in cases() if c.name == name)
    rules = [dict(r) for r in (case.expect if case.expect is not None else [expected(r) for r in reversed(case.rules)])]
    for key, value in changes.items():
        if value is None:
            rules[rule].pop(key, None)
        else:
            rules[rule][key] = value
    return rules


def event_flags(flags: int, rule: int = 0) -> Callable[[bytes], bytes]:
    """The file with the EventParameter Flags of its `rule`th rule set to `flags`."""
    def change(data: bytes) -> bytes:
        at = -1
        for _ in range(rule + 1):
            at = data.index(EVENT_ELEMENT, at + 1)
        p = at + len(EVENT_ELEMENT)
        return data[:p] + struct.pack("<I", flags) + data[p + 4:]
    return change


def _string_end(data: bytes, p: int) -> int:
    """Where an MFC CString as CArchive writes it ends: a BYTE length, or 0xFF and a WORD (0xFFFF and a DWORD)."""
    n, p = data[p], p + 1
    if n == 0xFF:
        n, p = struct.unpack_from("<H", data, p)[0], p + 2
        if n == 0xFFFF:
            n, p = struct.unpack_from("<I", data, p)[0], p + 4
    return p + n


def match_if_missing_at(data: bytes, present: bool = True) -> List[int]:
    """The offsets of each DocumentProperty's MatchIfMissing in the file's 0x00DF elements (FormParameter.md): after
    the element's ID, the DWORD 1 and Reserved come Forms, a WORD count and the records, each Field, PropTag,
    StringMatch, StringValue, NumberMatch, NumberValue1/2, BoolMatch, Unknown1, DateMatch, DateValue (12 bytes) and
    MatchIfMissing (only when `present`: from version 970102)."""
    found = []
    at = data.find(struct.pack("<3I", 0xDF, 1, 0))
    if at < 0:
        raise ValueError("no 0x00DF element")
    p = _string_end(data, at + 12)
    count, p = struct.unpack_from("<H", data, p)[0], p + 2
    for _ in range(count):
        p = _string_end(data, p) + 8
        p = _string_end(data, p) + 24 + 12
        found.append(p)
        p += 4 if present else 0
    return found


def before_970102(data: bytes) -> bytes:
    """The file as the Rules Wizard wrote it at version 970101, the last before DocumentProperty records had
    MatchIfMissing (Rules §3.4): that stamp, and each record without the field."""
    out = bytearray(stamped(970101)(data))
    for p in reversed(match_if_missing_at(data)):
        del out[p:p + 4]
    return bytes(out)


def own_copy(fn: Callable[[bytes], List[str]]):
    """A check on Outlook's own copy of the rules, as OK saved it."""
    def check(emu, built: Built) -> List[str]:
        return fn(built.own) if built.own is not None else ["OK saved nothing"]
    return check


def described(index: int, *fragments: str):
    """A check: Outlook's description of the window's `index`th rule has each piece of text."""
    def check(emu, built: Built) -> List[str]:
        lines = (built.descriptions or [[]] * (index + 1))[index]
        print(f"NOTE description {index}: {lines}", flush=True)
        return [f"rule {index}'s description has no {f!r}: {lines}" for f in fragments
                if not any(f in line for line in lines)]
    return check


def _file_cases() -> List[Case]:
    from .o97corpus_bc import FINISH, NEXT

    def flags_kept(flags: int):
        def check(data: bytes) -> List[str]:
            got = struct.unpack_from("<I", data, data.index(EVENT_ELEMENT) + len(EVENT_ELEMENT))[0]
            print(f"NOTE own copy's first event flags 0x{got:X}", flush=True)
            return [] if got == flags else [f"the first rule's event flags are 0x{got:X}, not 0x{flags:X}"]
        return check

    def matches(data: bytes) -> List[str]:
        version = struct.unpack_from("<I", data, 0)[0]
        if version < 970102:
            print(f"NOTE own copy stamped {version}, records end at {match_if_missing_at(data, False)} of {len(data)}",
                  flush=True)
            return []
        values = [struct.unpack_from("<I", data, p)[0] for p in match_if_missing_at(data)]
        print(f"NOTE own copy stamped {version}, MatchIfMissing {values}", flush=True)
        return []

    from .o97corpus import _element_cases, _value_cases, _window_cases

    walk = [NEXT, NEXT, NEXT, NEXT, FINISH]
    return [
        # Every bit of EventParameter's Flags (0x01 after the message arrives, 0x04 after I send the message, 0x08
        # after the server receives the message): a value Outlook 97's wizard doesn't make, which its description
        # of the event joins with " or "
        Case("R3a_Startup_EventAllBits", "Window", "Outlook started with Window_Three's own copy whose first rule's "
             "event Flags are 0x0D (all three bits): the window describes it as \"after the message arrives or "
             "after I send the message or after the server receives the message\", and OK keeps the flags", [],
             starts_with="Three", profile_setup=rules_file(event_flags(0x0D)),
             # The flags 0x0D are no "received" or "sent", so the first rule's event isn't checked by name
             expect=_expected_of(_window_cases, "Three", event=None),
             check=every(described(0, " or "), own_copy(flags_kept(0x0D)))),
        # A rule for sent messages (Flags 0x04) with elements the wizard offers only for received ones: 0x00C8
        # ("sent directly to me"), 0x012D ("delete it") and 0x01F4 ("except if sent directly to me"). Modify lists
        # each on its page beside the ones it offers
        Case("R3a_Startup_SentRuleReceivedElements", "Window", "Outlook started with 0x01F4's own copy whose rule "
             "is made a rule for sent messages (event Flags 0x04), though its condition, action and exception "
             "(0x00C8, 0x012D, 0x01F4) are offered only for received ones; Modify through each page (each lists the "
             "rule's elements beside the ones it offers) to Finish, with Yes to \"Changing the event type will remove "
             "all conditions, actions and exceptions.\"",
             [], press(0, MODIFY) + walk, starts_with="0x01F4",
             expect=_expected_of(_element_cases, "0x01F4", event="sent"),
             profile_setup=rules_file(event_flags(0x04)), check=note("SentRuleReceivedElements")),
        # A file at 970101, whose DocumentProperty records have no MatchIfMissing: read as such, and saved again
        Case("R3a_Startup_DocumentProperty970101", "Window", "Outlook started with Property_Author's own copy as the "
             "Rules Wizard wrote it at version 970101 (that stamp, and its document properties without "
             "MatchIfMissing); the window opened and OK", [], starts_with="Property_Author",
             expect=_expected_of(_value_cases, "Property_Author"),
             profile_setup=rules_file(before_970102), check=every(note("DocumentProperty970101"), own_copy(matches))),
    ]


# ----- buffer boundaries --------------------------------------------------------------------------------------------
# As o97corpus_file's Boundary cases: OK writes Outlook's own copy, and the start-up load reads it, through CArchive's
# 0x200-byte buffer, and a DWORD that would cross the buffer's end makes it write out (Flush) or refill (FillBuffer)
# first. Each file below puts a buffer end inside one field: the address list's BlockSize ("from"), the Defer
# parameter, the event Flags, a folder's entry ID size ("move") and the first DocumentProperty's three DWORDs after
# PropTag ("props"). The name lengths come from a run that logged, at each of those fields, the bytes left in the
# buffer (CArchive's m_lpBufMax - m_lpBufCur): names are lengthened by that many bytes less two, which moves the
# field to two bytes before the buffer's end. The layouts are in file order, as (kind, name length), with
# o97corpus_file.component's kinds.

R3A_BOUNDARY_FILES = {
    "BlockSize": [("importance", 18), ("from", 254), ("importance", 120), ("defer", 1), ("importance", 120),
                  ("move", 1), ("importance", 120), ("props", 1), ("importance", 120), ("importance", 1)],
    "Defer": [("importance", 1), ("from", 1), ("importance", 120), ("defer", 152), ("importance", 120), ("move", 1),
              ("importance", 120), ("props", 1), ("importance", 120), ("importance", 1)],
    "EventFlags": [("importance", 1), ("from", 1), ("importance", 120), ("defer", 1), ("importance", 120),
                   ("move", 1), ("importance", 140), ("props", 1), ("importance", 120), ("importance", 1)],
    "FolderEntryID": [("importance", 1), ("from", 1), ("importance", 120), ("defer", 1), ("importance", 234),
                      ("move", 243), ("importance", 120), ("props", 1), ("importance", 120), ("importance", 1)],
    "PropertyField1": [("importance", 1), ("props", 249), ("importance", 1)],
    "PropertyField2": [("importance", 1), ("props", 245), ("importance", 1)],
    "PropertyField3": [("importance", 1), ("props", 241), ("importance", 1)],
}


def _boundary_cases() -> List[Case]:
    from .o97corpus_file import component

    cases = []
    for label, layout in R3A_BOUNDARY_FILES.items():
        rules = [component(kind, n) for kind, n in reversed(layout)]
        name = f"R3a_Boundary_{label}"
        cases.append(Case(name, "Window", f"{len(rules)} rules whose names put the end of OK's 0x200-byte write "
                          f"buffer inside one field of Outlook's own copy ({label})", rules))
        cases.append(Case(f"R3a_Startup_Load_Boundary_{label}", "Window", f"Outlook started with {name}'s own copy: "
                          "the end of the start-up load's 0x200-byte read buffer falls inside the same field", [],
                          starts_with=name, expect=[expected(r) for r in reversed(rules)]))
    return cases


def _run_cases() -> List[Case]:
    from .o97corpus_file import exits
    from .o97corpus_run import (BUDGET, NEW_MESSAGES, RULES_IN_ERROR, after_ok, arrive, click_main_window,
                                delete_mailbox_folder, mail_is, mailbox_folder_holds, remember, remembered)

    to_projects = RuleSpec([BUDGET], [(0x12C, folder(MAILBOX_PATH + ["Projects"]))], name="To Projects")
    to_customers = RuleSpec([BUDGET], [(0x12C, folder(MAILBOX_PATH + ["Customers"]))], name="To Customers")
    alert = RuleSpec([BUDGET], [(0x130, message("New budget mail"))], name="Alert")
    close = click(text=b"&Close")  # the result window's own Close, which empties its list and hides it
    # both rules off after their failure, with their folders unset: deleted in the window, and a rule made instead
    replaced = press(0, DELETE) + press(0, DELETE) + rule_steps(A)
    return [
        Case("R3a_Run_TwoErrors_Close", "Options", "two rules for Budget mail, \"move it to Customers\" and, first "
             "in the list, \"move it to Projects\"; Update server Manually, OK; both folders deleted, then Budget mail "
             "arrives: both moves fail, and the Rules in Error window lists both rules; its Close empties the list. "
             "In the window again both rules, off, are deleted and another made",
             [to_customers, to_projects],
             after_ok(delete_mailbox_folder("Projects"), delete_mailbox_folder("Customers"), arrive("Budget review"),
                      settled(), remember, close, manually=True) + replaced, [expected(A)],
             check=every(mail_is(Budget_review={"folder": "Inbox"}),
                         remembered(RULES_IN_ERROR, rows=[["To Customers", "Cannot move to the 'Customers' "
                                                                           "folder."],
                                                          ["To Projects", "Cannot move to the 'Projects' folder."]]))),
        Case("R3a_Run_Move", "Options", "\"with Budget in the subject, move it to Projects\", Update server "
             "Manually (so the server has no rule and Outlook runs it), OK; Budget mail arrives and Outlook moves it "
             "to Projects (a copy there, the Inbox's deleted)", [to_projects],
             after_ok(arrive("Budget review"), manually=True),
             check=every(mailbox_folder_holds("Projects", "Budget review"), mailbox_folder_holds("Inbox"))),
        Case("R3a_NewMessages_Exit", "Options", "\"with Budget in the subject, notify me using New budget mail\", "
             "OK; Budget mail arrives and New Messages of Interest lists it; then File > Exit with the window and "
             "its row still there (minimised by a click in the main window)", [alert],
             after_ok(arrive("Budget review"), settled(), click_main_window, settled(), remember),
             check=every(remembered(NEW_MESSAGES, minimized=True, rows=[["Bob Jones", "Budget review"]]), exits)),
    ]


# ----- deferred action messages ------------------------------------------------------------------------------------

RULES_SECTION_KEY = "f86ed2903a4a11cfb57e524153480001"  # the Rules Wizard's profile section (Storage.md)
PR_PROFILE_GUID = "00486002"  # its property 0x60020048 (PT_CLSID), as MAPI's profile keeps it in the registry


def profile_guid(emu) -> str:
    """The GUID Outlook 97 keeps in its rules' profile section (property 0x60020048, which it makes with CoCreateGuid
    the first time), as RULESWIZ writes it after "RuleOrganizer": each of its 16 bytes as %02X."""
    from . import registry

    for (_root, path), values in registry.table(emu).items():
        if RULES_SECTION_KEY in path.lower().replace("-", "") and "\\profiles\\outlook\\" in path.lower():
            for name, (_kind, data) in values.items():
                if name.lower() == PR_PROFILE_GUID:
                    return "".join(f"{b:02X}" for b in bytes(data))
    raise LookupError("the profile has no rules GUID")


def own_profile_provider(emu) -> None:
    """A profile_setup: each deferred action message the server left names this profile's own provider,
    "RuleOrganizer" and the profile's GUID, as a rule uploaded with that provider gives it."""
    from .o97corpus_run import server_of
    from .o97corpus_ui import PR_RULE_PROVIDER, _deferred

    provider = "RuleOrganizer" + profile_guid(emu)
    print(f"NOTE DAM_OwnProfile: provider {provider}", flush=True)
    for dam in _deferred(server_of(emu)):
        dam.props[PR_RULE_PROVIDER] = provider


def original_deleted(subject: str):
    """A server_setup: Kim's message with `subject` deleted from the Inbox by another client (RopDeleteMessages)."""
    def setup(server):
        from . import exstore
        from .o97corpus_run import deleted_by_another_client
        from .o97corpus_ui import _kim_store

        inbox = _kim_store(server).special[exstore.SPECIAL.index("Inbox")]
        deleted_by_another_client(server, next(m for m in inbox.messages if m.props.get(0x0037001E) == subject))
    return setup


def deferred_left(emu, built: Built) -> List[str]:
    """A check that prints the deferred action messages left in Kim's Deferred Action folder; never a problem."""
    from .o97corpus_run import server_of
    from .o97corpus_ui import PR_RULE_PROVIDER, _deferred

    left = [(m.props.get(0x001A001E), m.props.get(PR_RULE_PROVIDER)) for m in _deferred(server_of(emu))]
    print(f"NOTE deferred left {left}; messages {built.messages}; result windows {emu.state.get('result_windows')}",
          flush=True)
    return []


def _dam_cases() -> List[Case]:
    from .o97corpus import _element_cases, _value_cases
    from .o97corpus_run import RULES_IN_ERROR, remember, remembered
    from .o97corpus_ui import both, delivered, mail_state

    category = [expected(next(c for c in _element_cases() if c.name == "0x0133").rules[0])]
    personal = [expected(next(c for c in _value_cases() if c.name == "Move_Personal").rules[0])]
    return [
        Case("R3a_DAM_OwnProfile", "Options", "DAM_Waiting with the deferred action message's provider "
             "\"RuleOrganizer\" followed by this profile's own GUID (the rules' profile section's 0x60020048, as 32 "
             "hex digits): Outlook takes it as its own, and the mail gets its category", [], starts_with="0x0133",
             server_setup=delivered(), profile_setup=own_profile_provider, expect=category,
             check=mail_state("R3a_DAM_OwnProfile", 0, [("Inbox", "Hello", ["Business"])])),
        Case("R3a_DAM_OriginalGone", "Options", "DAM_MoveToPersonal with the delivered mail deleted from the Inbox by "
             "another client before Outlook starts, its deferred action message left: Outlook opens the message "
             "with MAPI_DEFERRED_ERRORS, so the open succeeds and the copy to Archive fails; Rules in Error lists "
             "\"Server-Requested Client Action\", \"  MoveCopy, Unable to create dest msg.\", and the deferred action "
             "message is deleted", [], starts_with="Move_Personal",
             server_setup=both(delivered(), original_deleted("Hello")), expect=personal,
             start=[settled(), remember, click(text=b"&Close")] + RULES_WIZARD,
             check=every(deferred_left, mail_state("R3a_DAM_OriginalGone", 0, [], {"Archive": []}),
                         remembered(RULES_IN_ERROR, rows=[["Server-Requested Client Action",
                                                           "  MoveCopy, Unable to create dest msg."]]))),
    ]


# ----- the new-rule wizard's Finish ---------------------------------------------------------------------------------

def rulewiz_ini(text: str):
    """A step: rulewiz.ini in Outlook's current folder, which RULESWIZ reads with GetPrivateProfileInt
    (".\\rulewiz.ini", section RulesWizard)."""
    def step(emu):
        from . import filesystem

        emu.files[filesystem.full_path(emu, ".\\rulewiz.ini").upper()] = bytearray(text.encode("cp1252"))
    return step


def _wizard_cases() -> List[Case]:
    from .o97corpus_bc import (EVERY_MESSAGE, FINISH, NEXT, NOT_SET, PERSON, messages_shown, named, new, rule,
                               set_value, ticks)

    return [
        Case("R3a_Finish_Unset_Exception", "Rules", "\"except if from people\" ticked on the exceptions page and "
             "Finish before it is set: \"A value in the Rule Description box has not been set.\", then set and "
             "Finish", [RuleSpec(steps=new() + [NEXT] + ticks(0xC8) + [NEXT] + ticks(0x12D) + [NEXT] + ticks(0x1F7)
                                 + [FINISH] + set_value("people or distribution list", PERSON()) + [NEXT]
                                 + named("Exception") + [FINISH])],
             expect=[rule([SENT_DIRECTLY], [DELETE_IT], [(0x1F7, PERSON())], name="Exception")],
             check=messages_shown(NOT_SET)),
        Case("R3a_Finish_EveryMessage_DontResolve", "Rules", "rulewiz.ini with DontResolve=1 in Outlook's folder, "
             "so the conditions page's Next doesn't ask about a rule with no condition; nothing ticked there, "
             "\"delete it\" on the actions page, and Finish on the last page: Finish asks \"This rule will be "
             "applied to every message you receive. Is this correct?\" (Yes)",
             [RuleSpec(steps=new() + [NEXT, NEXT] + ticks(0x12D) + [NEXT, NEXT, FINISH])],
             start=[rulewiz_ini("[RulesWizard]\r\nDontResolve=1\r\n")] + RULES_WIZARD,
             # The rule is named after its first element, "delete it" (RulesWizard.md, the last page)
             expect=[rule([], [DELETE_IT], name="delete it")], check=messages_shown(EVERY_MESSAGE)),
    ]


def cases() -> List[Case]:
    return _startup_cases() + _file_cases() + _boundary_cases() + _run_cases() + _dam_cases() + _wizard_cases()
