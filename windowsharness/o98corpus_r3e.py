"""Outlook 98's third round (o98corpus_r3): what makes Outlook 97's bugs appear (OutlookBugs.md), done in Outlook 98.

Many of the steps are the Outlook 97 cases' own, started in Outlook 98; each case's expectation is Outlook 98's.
"""

from __future__ import annotations

import struct
from dataclasses import replace
from typing import Callable, List, Optional, Sequence

from . import o97corpus as c, o97corpus_eg as eg, o98corpus_r1 as r1, o98corpus_r2 as r2
from .o97corpus import Case, RuleSpec, click, expected
from .o97corpus_bc import EVENT_CHANGE, FINISH, NEXT, messages_shown, no_message
from .o97corpus_file import every
from .o97corpus_r3c import (DELETE_ELEMENT, HAND_MADE, MESSAGES, RECEIVED_EVENT, TO_ME, _string, flags_parameter, g0,
                            put_file)
from .o97corpus_r6b import NO_SPACE
from .o97corpus_r5c import ends_outlook, refused_address_list
from .o97corpus_r6a import both, kept_file, remember_start
from .o97corpus_run import BUDGET, BUSINESS, after_ok, arrive
from . import o97corpus_srv as srv
from .o97corpus_srv import assistant, plain
from .o97corpus_ui import GOOD, registered
from .o98corpus import RULES_FILE
from .o98corpus_r3 import W, noting, remember
from .o98corpus_r3b import (FIRST, OUTLOOK_97_OWN, OUTLOOK_FOLDER, SECOND, THIRD, WINDOWS_FILE, changed, dialog_to_front, keep_now, on_conflict, shown_window)
from .o98corpus_r3d import categories_are, lists
from .o98corpus_r3c import OUTLLIB_BASE, YES, arrived_mail, in_outlook_98, rows_left, rules_now

OUTLLIB = dict(module="OUTLLIB.DLL", preferred=OUTLLIB_BASE)
NO_EVENT, DESCRIBE_ADDRESS, NO_ADDRESSES = 0x6E78AEF9, 0x6E778AAA, 0x6E7780C1  # where Outlook 98 reads through a null pointer
SECTION = "OldBugs"


# ----- document and form properties (sections 8, 19, 20, 21) ----------------------------------------------------------

def noting_criteria(then: Optional[Callable] = None):
    """A check: the export's document properties kept for the note, then `then`'s problems."""
    def check(emu, built) -> List[str]:
        remember(emu, criteria=eg._criteria(built.export or b""))
        return then(emu, built) if then is not None else []
    return check


def value_boxes(emu) -> List:
    """The Document or Form Properties dialog's Field, Condition and value boxes as they are now."""
    from . import user32

    windows = user32.windows(emu)
    dialog = windows[user32.GetActiveWindow(emu)]
    return [(windows[h].menu, user32.window_text(emu, h).decode("cp1252")) for h in dialog.children
            if windows[h].visible and windows[h].menu in (2105, 2107, *range(2109, 2114))]


OUTLOOK_97_VALUES = ("Property_NotAdded_No", "Property_Number_0", "Property_Number_Decimal",
                     "Property_Number_1e3", "Property_Number_AlmostOne")


def property_cases() -> List[Case]:
    cases = [replace(case, section=SECTION, start=in_outlook_98(case.start), check=noting_criteria(case.check))
             for case in eg._property_cases() if case.name in OUTLOOK_97_VALUES]
    cases.append(Case("Property_NotAdded_Yes", SECTION, "Document properties: OK with \"Author contains Kim\" not added to the "
                      "list, and Yes to \"You have a partially-specified criterion...\"; the boxes as Outlook leaves them; "
                      "Add to List and OK",
                      [eg._one(c.Value(eg.criterion(eg.AUTHOR, 0, "Kim", add=False)
                                       + [noting("before", value_boxes), click(c.IDOK), noting("after", value_boxes)]
                                       + [click(c.ADD_TO_LIST), noting("added", value_boxes), click(c.IDOK)]))],
                      answers={"partially-specified": c.IDYES},
                      check=noting_criteria(eg.criteria_are(("Author", "text", "")))))
    mixed: List[Callable] = []
    for field in ("Tags", "Counts"):
        mixed += [*eg.criterion("Status Report/" + field, None, add=False), noting(field, value_boxes),
                  click(c.ADD_TO_LIST)]
    cases.append(Case("Property_FormTypes", SECTION, "a form's Unicode text field Notes, whose value \"draft\" is typed, its multi-valued "
                      "text field Tags and its multi-valued number field Counts, whose Condition list is empty and which "
                      "shows no value box, each added to the list",
                      [eg._one(eg.properties_dialog(eg.forms_chosen(eg.STATUS)
                                                    + eg.criterion("Status Report/Notes", 0, "draft") + mixed,
                                                    (eg.STATUS,)))], start=in_outlook_98(eg.WITH_FORMS),
                      check=noting_criteria(every(eg.criteria_are(("", "fields", ["Notes", "Tags", "Counts"])),
                                                  eg.criteria_are(("Notes", "text", ""))))))
    cases.append(Case("Property_Pair_Tags", SECTION, "Document properties Bytes, Author, Words and Creation Time: the tag of each one's "
                      "second record", [eg._one(eg.properties_dialog(
                          eg.criterion("Document fields/Bytes", 3, "10") + eg.criterion(eg.AUTHOR, 0, "Kim")
                          + eg.criterion("Document fields/Words", 3, "7") + eg.criterion(eg.CREATED, 0, "3/15/97")))],
                      check=noting_criteria()))
    return cases


# ----- rules files made by hand (sections 12, 16, 17, 22, 23) ----------------------------------------------------------

HANDMADE = "Handmade\tBuild as I go"


def made(*elements, then: Sequence = ()) -> List[Callable]:
    """Steps: Import Rules from an Outlook 97 export made by hand, whose first rule, Handmade, has these elements, and
    whose other rules are `then`."""
    return [put_file(HAND_MADE, g0([(HANDMADE, list(elements)), *then]))] + c.import_from(HAND_MADE)


def out_of_block(data: bytes, offset: int) -> bytes:
    """An address list whose one entry's PR_SEARCH_KEY starts at `offset` of the entry's block."""
    at = data.index(struct.pack("<I", 0x300B0102))
    return data[:at + 12] + struct.pack("<I", offset) + data[at + 16:]


def file_970101() -> bytes:
    """Outlook 97's own rules file at version 970101, whose document property has no MatchIfMissing: one rule,
    "with Author contains Kim, delete it"."""
    date = struct.pack("<Id", 0, 35504.0)
    author = (_string("Author") + struct.pack("<II", 0x8038001E, 0) + _string("Kim")
              + struct.pack("<6I", 0, 0, 0, 0, 1, 0) + date)
    form = struct.pack("<I", 0) + _string("") + struct.pack("<H", 1) + author + struct.pack("<I", 0)
    rules = g0([("Author\tBuild as I go", [RECEIVED_EVENT, MESSAGES, (0xDF, form), DELETE_ELEMENT])])
    return struct.pack("<I", 970101) + OUTLOOK_97_OWN[4:OUTLOOK_97_OWN.index(b"\x01\x00\x13Plain")] + rules + OUTLOOK_97_OWN[-20:]


def save_fails(steps: Sequence[Callable], *messages: str, ends: bytes):
    """A check, and the user's last steps: `steps`, whose OK shows `messages` and leaves Outlook running with its own
    rules file cut short in the rule named `ends`. The file is kept with the damaged ones."""
    def check(emu, built) -> List[str]:
        from . import outlook97

        shown = len(emu.messages)
        left = outlook97.drive(emu, list(steps))
        stopped = outlook97.resume(emu)
        got = [text for text in emu.messages[shown:]]
        own = bytes(emu.files[RULES_FILE.upper()])
        remember(emu, save_messages=[str(m) for m in got], own_size=len(own))
        keep_now(RULES_FILE)(emu)
        problems = [] if stopped.kind == "idle" and not left else [f"Outlook stopped: {stopped}, {len(left)} steps left"]
        problems += [] if [str(m) for m in got] == list(messages) else [f"messages {got}, not {messages}"]
        return problems + ([] if ends in own and not own.endswith(OUTLOOK_97_OWN[-4:]) else ["the rules file is whole"])
    return check


def imported_cases() -> List[Case]:
    plain_rule = RuleSpec([c.SENT_DIRECTLY], [c.DELETE_IT], name="Handmade")
    walk = [NEXT, NEXT, NEXT, NEXT, FINISH]
    cases: List[Case] = []
    for flags in (0, 8):
        cases.append(Case(
            f"Import_Event{flags}_Modify", SECTION, f"Import Rules from a file whose rule's event has the flags {flags}, with neither 0x1 "
            "(received) nor 0x4 (sent); Modify through each page to Finish, with Yes to \"Changing the event type will "
            "remove all conditions, actions and exceptions.\" The choice Outlook 98 never set is 1, left on the stack by "
            "earlier code: the rule keeps its elements and becomes one for sent messages",
            [FIRST], made((0x190, flags_parameter(flags)), MESSAGES, TO_ME, DELETE_ELEMENT) + c.press(1, c.MODIFY) + walk,
            [expected(FIRST), {**expected(plain_rule), "event": "sent"}], check=messages_shown(EVENT_CHANGE)))
    name = "Import_NoEvent_Modify_Ends"
    cases.append(Case(name, SECTION, "a rule made and saved; Import Rules from a file made by hand whose rule is \"sent directly to me\" "
                      "and \"delete it\" alone, so no element has a parameter, and Modify on it: the wizard starts at "
                      "its last page and Outlook ends with an access violation", [FIRST],
                      check=ends_outlook(name, W + made(TO_ME, DELETE_ELEMENT) + c.press(1, c.MODIFY), NO_EVENT, 4, **OUTLLIB)))
    refused = (0xCC, refused_address_list())
    name = "Import_RefusedType_Ends"
    cases.append(Case(name, SECTION, "a rule made and saved; Import Rules from a file whose last rule's address has a property of a type "
                      "MAPI refuses (PR_RECIPIENT_TYPE made PT_UNSPECIFIED): the window describes the rule it imported "
                      "last, and Outlook ends with an access violation", [FIRST],
                      check=ends_outlook(name, W + made(RECEIVED_EVENT, MESSAGES, refused, DELETE_ELEMENT), DESCRIBE_ADDRESS, 0, **OUTLLIB)))
    name = "Import_RefusedType_Save"
    refused_rule = (HANDMADE, [RECEIVED_EVENT, MESSAGES, refused, DELETE_ELEMENT])
    steps = [put_file(HAND_MADE, g0([("Plain\tBuild as I go", [RECEIVED_EVENT, MESSAGES, TO_ME, DELETE_ELEMENT]), refused_rule]))]
    cases.append(Case(name, SECTION, "a rule made and saved; Import Rules from a file with a plain rule, then the rule "
                      "whose address MAPI refuses; OK: the rule isn't uploaded, the save fails, and Outlook goes on with its rules file cut "
                      "short in that rule", [FIRST], check=save_fails(
                          W + steps + c.import_from(HAND_MADE) + [click(c.IDOK), noting("window", shown_window)],
                          NO_SPACE, "The operation failed.", ends=b"\x08Handmade")))
    return cases


KEY = b"EX:/O=EXAMPLE/OU=SITE/CN=RECIPIENTS/CN=BOB\0"  # Bob's PR_SEARCH_KEY
KEY_OFFSET = 0xC1  # where Outlook puts it in the entry's block


def search_key(data: bytes) -> bytes:
    """The PR_SEARCH_KEY of the one address in a rules file made from Address_Made's: the entry's block starts with
    its seven SPropValues of 16 bytes, PR_SEARCH_KEY's the fifth."""
    at = data.index(struct.pack("<I", 0x300B0102))
    size, offset = struct.unpack_from("<II", data, at + 8)
    return data[at - 4 * 16 + offset:][:size]


def address_cases() -> List[Case]:
    to_bob = RuleSpec([(0xCB, c.people(c.BOB))], [c.DELETE_IT], name="Bob")
    cases = [Case("Address_Made", SECTION, "a rule \"from Bob Jones, delete it\", for the cases that start with it", [to_bob])]
    for label, offset, start in (("Past", 0xE0, KEY[0xE0 - KEY_OFFSET:]), ("Far", 0x1000000, bytes(len(KEY)))):
        def key_is(emu, built, start=start) -> List[str]:
            keys = [search_key(data) for data in (built.export, built.own)]
            remember(emu, search_keys=[key.hex(" ") for key in keys])
            return [f"the key was {key!r}" for key in keys
                    if len(key) != len(KEY) or key == KEY or not key.startswith(start)]
        cases.append(Case(f"Address_{label}Block", SECTION, "Address_Made's rules file with the offset of the address's "
                          f"PR_SEARCH_KEY (0x300B0102) made 0x{offset:X}, so that its 43 bytes "
                          + ("run past the end of the entry's block of 0xEC bytes" if label == "Past" else "are far from the block")
                          + ": loaded with no message; the rule renamed, and Export and OK, which write memory in the key's "
                          "place", [], c.rename(0, "Renamed"), [{**expected(to_bob), "name": "Renamed"}],
                          starts_with="Address_Made", start=W, check=key_is,
                          profile_setup=changed(RULES_FILE, lambda data, o=offset: out_of_block(data, o))))
    return cases


def version_cases() -> List[Case]:
    author = RuleSpec([(0xDF, c.properties((eg.AUTHOR, 0, "Kim")))], [c.DELETE_IT], name="Author")
    return [Case("Startup_970101", SECTION, "Outlook started with Outlook 97's own rules file at version 970101, whose document property has no "
                 "MatchIfMissing; the rule exported, and imported from the export", [], c.export_to("C:\\AUTHOR.RWZ") + c.import_from("C:\\AUTHOR.RWZ"), [expected(author)] * 2, starts_with="Two", server_from="",
                 profile_setup=both(gone_own, put_file(WINDOWS_FILE, file_970101())), start=W + [on_conflict(c.CONFLICT_CLIENT)])]


def gone_own(emu) -> None:
    """A profile_setup: Outlook's own rules file deleted."""
    emu.files.pop(RULES_FILE.upper(), None)


# ----- the server (sections 7, 13, 15, 24) -----------------------------------------------------------------------------

def server_rule_cleared(name: str):
    """A change to Outlook's own rules file: the rule `name`'s ServerRule, which says the server has it, made 0."""
    def change(data: bytes) -> bytes:
        at = data.index(bytes([len(name)]) + name.encode()) + 1 + len(name) + 8
        assert data[at:at + 4] == b"\1\0\0\0"
        return data[:at] + bytes(4) + data[at + 4:]
    return change


def sent_are(*subjects: str):
    """A check: the messages the mailbox sent, by subject."""
    def check(emu, built) -> List[str]:
        got = [m["subject"] for m in emu.state.get("noted", {}).get("sent", [])]
        return [] if got == list(subjects) else [f"sent {got}, not {list(subjects)}"]
    return check


def server_cases() -> List[Case]:
    from . import exstore, o97corpus_r4x

    bare = next(case for case in o97corpus_r4x._convert_cases() if case.name == "R4x_Convert_BareKeys")
    no_data = {k: v for k, v in plain("alpha").items() if k != exstore.PR_RULE_PROVIDER_DATA}
    forward = RuleSpec([BUDGET], [(0x12E, c.people(c.BOB))], name="Forward")
    category = RuleSpec([BUDGET], [BUSINESS], name="Category")
    after = [noting("sent", r2.mail_sent), noting("mail", arrived_mail)]
    out = [
        Case("Convert_NoProviderData", SECTION, "Yes to converting an Inbox Assistant rule with no PR_RULE_PROVIDER_DATA (0x66840102), "
             "which the server gives an error for: nothing is converted, nothing is said, and the rule stays on the server", [],
             start=YES, expect=[], server_setup=assistant(no_data), check=rows_left(**{"Delete alpha": 1})),
        Case("Client_Again", SECTION, "the rules file of a profile whose rules were uploaded, and a server that has none of them; "
             "Client, which uploads the rules; OK with nothing changed; the window again, with no question", [],
             start=W + [on_conflict(c.CONFLICT_CLIENT)], starts_with="Two", server_from="",
             window=[click(c.IDOK), noting("own", lambda emu: len(emu.files[RULES_FILE.upper()]))] + W + [on_conflict(c.CONFLICT_CLIENT)], expect=[expected(SECOND), expected(FIRST)]),
        Case("Forward_Once", SECTION, "\"with Budget in the subject, forward it to Bob Jones\" and a client-only rule for the same mail, both "
             "uploaded; Budget mail arrives while Outlook runs: the server forwards it, and Outlook doesn't again", [forward, category],
             after_ok(arrive("Budget review"), c.settled(), *after), check=sent_are("Budget review")),
        Case("Forward_ServerRule0", SECTION, "the same rules, in a second session whose rules file has the forward rule's ServerRule made 0", [],
             start=[arrive("Budget again"), c.settled(), *after] + W, expect=[expected(category), expected(forward)],
             starts_with="Forward_Once", profile_setup=changed(RULES_FILE, server_rule_cleared("Forward")),
             check=sent_are("Budget review", "Budget again")),
    ]
    for key, at in (("SenderKey", 0), ("SearchKey", 1)):
        name = f"Convert_{key}_Ends"

        def bare_key(emu, at=at):
            """A step: another client adds the one Inbox Assistant row to the server."""
            inbox = srv._inbox(srv._server(emu))
            before = list(inbox.rules)
            bare.server_setup(srv._server(emu))
            added = [r for r in inbox.rules if r not in before]
            inbox.rules[:] = before + [added[at]]
        out.append(Case(name, SECTION, "a rule made and saved; an Inbox Assistant row added that tests "
                        + ("PR_SENDER_SEARCH_KEY" if at == 0 else "PR_SEARCH_KEY") + " with no person around the test; Yes, which "
                        "converts it to a rule with no address list, and OK, which ends Outlook with an access violation as it "
                        "uploads the rule", [FIRST],
                        check=ends_outlook(name, [bare_key] + YES + [noting("window", shown_window), click(c.IDOK)], NO_ADDRESSES, 0, **OUTLLIB)))
    return out


# ----- running rules (sections 9, 10) ----------------------------------------------------------------------------------

def running_cases() -> List[Case]:
    from .o97corpus_run import PR_DISPLAY_NAME, PR_RECIPIENT_TYPE, downloaded

    cases: List[Case] = []
    custom = RuleSpec([BUDGET], [(0x13F, r1.plain(0x13F))], name="Budget")
    pst = c.personal_folders_default
    cases.append(Case("Custom_Number", SECTION, "a custom action registered as its .reg file does, \"4.0;<path>;1\", chosen and changed in the "
                      "Rules Wizard: the rule is saved without the export's number", [custom], after_ok(manually=True),
                      profile_setup=both(pst, registered(GOOD)), check=location_ends("own", b"")))
    mail = r2.deliveries([r2.Mail("Budget review")], True)
    from_number = dict(starts_with="Custom_Number", expect=[expected(custom)])
    cases.append(Case("Custom_Export2", SECTION, "Custom_Number's rules file with the Location's number made 2, an export the DLL doesn't "
                      "have; Budget mail arrives: the action is skipped with no message, and the number is gone from the "
                      "rule Export writes", [], start=mail + [c.settled()] + W, check=every(no_message(""), location_ends("export", b"")),
                      profile_setup=both(pst, changed(RULES_FILE, location(b";2"))), **from_number))
    name = "Custom_Export2_Lost"
    cases.append(Case(name, SECTION, "the same with a NUL before the 2, as Outlook 97 saves it: Outlook looks for export 1, and the "
                      "action runs (the sample then ends Outlook)", [], start=W, check=r2.ends_by_abort(name, mail),
                      profile_setup=both(pst, changed(RULES_FILE, location(b"\0002"))), **from_number))
    to_bob = RuleSpec([(0xCC, c.people(c.BOB))], [BUSINESS], name="To Bob")
    for label, rows in (("Control", []), ("NoAddressType", [{PR_DISPLAY_NAME: "Nobody", PR_RECIPIENT_TYPE: 1}])):
        cases.append(Case(f"Recipient_{label}", SECTION, "Personal Folders the default store: \"sent to Bob Jones, assign it to the "
                          "Business category\"; mail to Bob arrives" + (", with one more recipient that has only a "
                          "display name and PR_RECIPIENT_TYPE" if rows else ""), [to_bob],
                          after_ok(arrive("Budget review", to=("bob",), rows=rows, resolved=True), *downloaded("Budget review"), c.settled(),
                                   noting("categories", lambda emu: lists(r2.pst_messages(emu, "Budget review"))), manually=True), check=categories_are("Business"), profile_setup=c.personal_folders_default))
    return cases


LOCATION_END = b"AdContac.DLL"


def location(end: bytes):
    """A change to a rules file: what follows the DLL's path in the custom action's Location made `end`."""
    def change(data: bytes) -> bytes:
        at = data.index(b"4.0;")
        stop = data.index(LOCATION_END, at) + len(LOCATION_END)
        new = data[at:stop] + end
        return data[:at - 1] + bytes([len(new)]) + new + data[at + data[at - 1]:]
    return change


def location_ends(which: str, end: bytes):
    """A check: in the export or Outlook's own file (`which`), the custom action's Location is "4.0;<path>" and `end`."""
    def check(emu, built) -> List[str]:
        data = getattr(built, which) or b""
        at = data.index(b"4.0;")
        got = data[at:at + data[at - 1]]
        return [] if got.endswith(LOCATION_END + end) else [f"the Location in the {which} is {got!r}"]
    return check


# ----- profiles (sections 33, 34, 35) ----------------------------------------------------------------------------------

def profile_cases() -> List[Case]:
    from . import o97corpus_r7g as r7g

    japanese = r7g.PROFILE_JA
    two = [expected(SECOND), expected(FIRST)]
    # The rules as they come back from the server, where "delete it" is a move to Deleted Items
    read_back = [expected(replace(x, actions=[srv.TO_DELETED_ITEMS, (0x142, None)])) for x in (SECOND, FIRST)]
    kept = kept_file(RULES_FILE)
    cases = [Case("Profile_NoDefaultStore", SECTION, "Two's profile with its Exchange service removed, which leaves Personal Folders, not the default "
                  "store; \"with selected properties of documents or forms\" ticked for a new rule and its underlined value clicked",
                  [], starts_with="Two", start=[r7g.remember_profile] + W,
                  window=in_outlook_98(r7g.properties_opened())[len(W):] + [noting("window", shown_window), dialog_to_front, noting("wizard", shown_window), click(c.IDCANCEL)],
                  profile_setup=r7g.in_profile(r7g.removed("Microsoft Exchange Server")), expect=two,
                  check=every(r7g.outlook_showed("Personal Folders - Microsoft Outlook", [("Personal Folders", False)]), messages_shown("The operation failed.")))]
    for answer, button, rules in (("Client", c.CONFLICT_CLIENT, []), ("Server", c.CONFLICT_SERVER, read_back)):
        cases.append(Case(f"Profile_SectionReadOnly_{answer}", SECTION, "Two's profile, its Rules Wizard section (f86ed2903a4a11cfb57e524153480001) "
                          f"readable but not writable by the user: the window asks which rules to keep; {answer}; a rule and "
                          "OK, which leaves the rules file as it was", [THIRD], starts_with="Two",
                          profile_setup=both(r7g.section_read_only(), remember_start(RULES_FILE)), start=W + [on_conflict(button)],
                          expect=[expected(THIRD)] + rules, expect_own=two, check=kept))
    cases.append(Case("Profile_Japanese", SECTION, f"a rule in a profile named {japanese} (E0 40 E0 7C) on Japanese Windows NT 4.0 (ANSI code page "
                      "932): the trail byte 7C, the code of |, is replaced with a space in the rules file's name", [FIRST],
                      mailbox=False, ansi_code_page=932, start=[r7g.on_code_page(932)] + W,
                      profile_setup=r7g.profile_renamed(japanese), check=japanese_file))
    return cases


def japanese_file(emu, built) -> List[str]:
    """A check: Outlook's own rules file in its folder, by the bytes of its name in code page 932."""
    found = [p for p in emu.files if p.startswith(OUTLOOK_FOLDER.upper()) and p.endswith(".RWZ")]
    remember(emu, own_file=[ascii(p) for p in found])
    if len(found) != 1:
        return [f"own rules files: {found}"]
    built.own = bytes(emu.files[found[0]])
    return []


def cases() -> List[Case]:
    return (property_cases() + imported_cases() + address_cases() + version_cases() + server_cases() + running_cases()
            + profile_cases())
