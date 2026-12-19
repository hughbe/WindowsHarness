"""Outlook 97 corpus cases from the seventh coverage round, group e: the address book pickers of Exchange's Inbox
Assistant and Out of Office Assistant, personal distribution lists in their rules, and the rest of EMSUIX32.DLL's
reachable code (windowsharness.o97corpus).

The Edit Rule dialog of the Inbox Assistant and of the Out of Office Assistant (EMSUIX32NT's template 201) has three
buttons that open MAPI's address book (WMSUI32's Choose Sender and Choose Recipient dialogs): From..., Sent To... and
the Forward action's To.... These cases pick people and distribution lists with them, as a user does (the list from
"Show Names from the:", the name typed in "Type Name or Select from List:", the dialog's "->" button and OK), and
check what the server's rules then hold, as round 6 group d's cases (o97corpus_r6d) do for names typed in the boxes
and resolved with Check Names.

A personal distribution list is one a user makes in the Personal Address Book (MSPST32's "MSPST AB" service, which
Office setup's MAPISVC.INF lists among the default services). The Edit Rule dialog refuses one ("%s is a personal
distribution list, which may not be used with this feature.  Would you like to use the individual members of %s
instead?", string 0x59F8, in its own dialog "Add Personal Distribution List"), and OK there puts the list's members in
its place. Those cases add the Personal Address Book to the profile and make a list in it through MAPI's documented
calls, as the address book's New Entry does (realmapi.create_personal_list), before Outlook starts.

The Folder Assistant and Moderated Folder cases run the same extension on a public folder Kim owns (Discussions,
in All Public Folders), from its Properties' Administration page: the folder's rules (provider "MSFT:TDX Rules"), the
moderated folder's two rules (provider "MSFT:MR") and reply template, mail posted to the folder afterwards, and the
refusals of each dialog.

Every case ends as the corpus's cases do, in the Rules Wizard, where it makes round 3's rule A, so that OK saves a
rules file (expect [A]).
"""

from __future__ import annotations

from typing import Callable, List, Sequence

import datetime
import struct
from typing import Optional

from . import user32
from .o97corpus import (ALICE, ALT, BOB, RULES_WIZARD, TEAM, Built, Case, Person, _click_at, _control, click, keys,
                        people)
from .o97corpus_r3a import A
from .o97corpus_r6d import (ADVANCED, ALERT, ALERT_ACTION, AT_LEAST, AT_MOST, CHECK_NAMES, DELETE, EDIT_RULE,
                            FORWARD, FORWARD_BOX, FROM_BOX, IDCANCEL, IDOK, OOF_DELETE_STATE, OP_DEFER_ACTION, PLAY,
                            PR_DISPLAY_NAME, PR_DISPLAY_TYPE, PR_ENTRYID, PR_MESSAGE_DELIVERY_TIME,
                            PR_MESSAGE_RECIPIENTS, PR_MESSAGE_SIZE, PR_SEARCH_KEY, PR_SENDER_SEARCH_KEY, RELOP_EQ,
                            RELOP_GE, RELOP_LE, RELOP_LT, SENT_TO_BOX, ST_ENABLED, ST_ONLY_WHEN_OOF,
                            SUBJECT_BOX, TO_ME, TO_ME_TEST, WAVE, ActionCheck, Rule, _wave, action, actions, advanced,
                            alert_data, check_box, checks, edit_rule, fill, forward_to, holds, ia, ia_case, oof_case,
                            select_rule, sender, sent_to, subject, to_wastebasket, typed_text)

# The Edit Rule dialog's address book buttons (EMSUIX32NT template 201)
FROM_BUTTON, SENT_TO_BUTTON, FORWARD_TO_BUTTON = 2002, 2005, 2029
# The refusal of a personal distribution list (EMSUIX32NT's own dialog "Add Personal Distribution List"): its text,
# its OK (6, IDYES) and its Cancel
PDL_TEXT, PDL_OK, PDL_CANCEL = 2164, 6, 2
PDL_MESSAGE = ("Friends is a personal distribution list, which may not be used with this feature.  Would you like to "
               "use the individual members of Friends instead?")
PAB_FILE = "C:\\WINDOWS\\MAILBOX.PAB"
FRIENDS = Person("Personal Address Book", "Friends", "Friends")
ZOE = Person("Global Address List", "Zo", "Zoë Ångström")
MEMBERS = [("Carol Smith", "SMTP", "carol@example.com"), ("Dan Brown", "SMTP", "dan@example.com")]
PR_ADDRTYPE, PR_EMAIL_ADDRESS, PR_RECIPIENT_TYPE = 0x3002001E, 0x3003001E, 0x0C150003
MAPI_TO, OP_FORWARD = 1, 7
CONTAINER_GET_CONTENTS_TABLE, CONTAINER_GET_HIERARCHY_TABLE, CONVENIENT_DEPTH = 14, 15, 0x1


# ----- the address book, read through MAPI --------------------------------------------------------------------------

def _open(emu, book: int, entry_id: bytes) -> int:
    from . import realmapi as rm

    out, kind = emu.alloc(4), emu.alloc(4)
    rm.check("OpenEntry", rm.vcall(emu, book, rm.ADDRBOOK_OPEN_ENTRY, len(entry_id),
                                   emu.alloc_bytes(entry_id) if entry_id else 0, 0, 0, kind, out))
    return emu.u32(out)


def _table(emu, container: int, slot: int, flags: int = 0) -> List[dict]:
    from . import realmapi as rm

    out = emu.alloc(4)
    rm.check("GetTable", rm.vcall(emu, container, slot, flags, out))
    return rm.all_rows(emu, emu.u32(out))


def _address_book(emu, session: int) -> int:
    from . import realmapi as rm

    out = emu.alloc(4)
    rm.check("OpenAddressBook", rm.vcall(emu, session, rm.SESSION_OPEN_ADDRESS_BOOK, 0, 0, rm.AB_NO_DIALOG, out))
    return emu.u32(out)


def ab_entry_id(emu, container_name: str, display_name: str) -> bytes:
    """The PR_ENTRYID the address book's container `container_name` lists for `display_name` (its contents table),
    read through Outlook's own MAPI session (realmapi.shared_session)."""
    from . import realmapi as rm

    book = _address_book(emu, rm.shared_session(emu))
    root = _open(emu, book, b"")
    row = next(r for r in _table(emu, root, CONTAINER_GET_HIERARCHY_TABLE, CONVENIENT_DEPTH)
               if r.get(PR_DISPLAY_NAME) == container_name)
    contents = _table(emu, _open(emu, book, row[PR_ENTRYID]), CONTAINER_GET_CONTENTS_TABLE)
    return next(r for r in contents if r.get(PR_DISPLAY_NAME) == display_name)[PR_ENTRYID]


def remember_entry(container_name: str, display_name: str):
    """A step: ab_entry_id kept in emu.state["r7e_entries"][display_name]."""
    def step(emu):
        emu.state.setdefault("r7e_entries", {})[display_name] = ab_entry_id(emu, container_name, display_name)
    return step


# ----- the Personal Address Book and its list -----------------------------------------------------------------------

def personal_list(emu) -> None:
    """A profile_setup: the Personal Address Book (MSPST32's service) added to the profile, and in it a personal
    distribution list, Friends, of two one-off addresses (MEMBERS), made through MAPI as its New Entry makes them.
    Kept in emu.state["r7e_pab"] for the checks, from MAPI itself: the Personal Address Book's provider UID (bytes 4
    to 20 of its container's entry ID, IAddrBook::GetPAB), and for each member the PR_ENTRYID the list's contents
    table gives (what a program that expands the list reads)."""
    from . import realmapi as rm

    rm.initialize(emu)
    rm.add_pab(emu, "Outlook", PAB_FILE)
    session = rm.logon(emu, "Outlook")
    rm.create_personal_list(emu, session, "Friends", MEMBERS)
    book = _address_book(emu, session)
    out, size = emu.alloc(4), emu.alloc(4)
    rm.check("GetPAB", rm.vcall(emu, book, rm.ADDRBOOK_GET_PAB, size, out))
    pab_id = emu.read(emu.u32(out), emu.u32(size))
    row = next(r for r in _table(emu, _open(emu, book, pab_id), CONTAINER_GET_CONTENTS_TABLE)
               if r.get(PR_DISPLAY_NAME) == "Friends")
    members = {r.get(PR_DISPLAY_NAME): r[PR_ENTRYID]
               for r in _table(emu, _open(emu, book, row[PR_ENTRYID]), CONTAINER_GET_CONTENTS_TABLE)}
    emu.state["r7e_pab"] = {"uid": pab_id[4:20], "members": members}
    rm.logoff(emu, session)
    rm.uninitialize(emu)


def _pab(server) -> dict:
    return server.emu.state["r7e_pab"]


def person_comment(test_tag: int, entry_id: bytes, display_name: str, key: bytes, display_type: int = 0):
    """A person comment (Exchange assistants §4, kind 1: entry ID, display name, display type) around the test of
    their search key on `test_tag`."""
    return ("COMMENT", ("PROPERTY", RELOP_EQ, test_tag, key),
            [(0x60000003, 1), (0x00010102, entry_id), (0x0001001E, display_name), (PR_DISPLAY_TYPE, display_type)])


def search_key(address_type: str, address: str) -> bytes:
    """MAPI's PR_SEARCH_KEY of an address: ADDRTYPE:ADDRESS in capitals, NUL-terminated."""
    return f"{address_type}:{address}".upper().encode("cp1252") + b"\0"


def member(test_tag: int, display_name: str):
    """A member of Friends as the Edit Rule dialog puts it in a condition: the person comment with the member's entry
    ID from the list's contents table, its display name and DT_MAILUSER (0), around the test of its search key."""
    def make(server):
        _, address_type, address = next(m for m in MEMBERS if m[0] == display_name)
        return person_comment(test_tag, _pab(server)["members"][display_name], display_name,
                              search_key(address_type, address))
    return make


def members_from(server):
    return ("OR", [member(PR_SENDER_SEARCH_KEY, n)(server) for n, _, _ in MEMBERS])


def members_sent_to(server):
    return ("SUB", PR_MESSAGE_RECIPIENTS, ("OR", [member(PR_SEARCH_KEY, n)(server) for n, _, _ in MEMBERS]))


# In an Outlook Address Book entry ID (CONTAB32's), the contact's message entry ID follows at byte 0x24 (its length
# at 0x20), and it is a short-term one (flags 0xEF): EMSMDB32's, whose WORD at its byte 22 differs between the table
# the address book dialog read and a contents table read later (0 in the dialog's, 3 in a later one).
CONTAB_SHORT_TERM_WORD = 0x24 + 22


def contact_sender(server):
    """From Alice picked from Contacts: the person comment with the Outlook Address Book's entry ID for her e-mail
    address (remember_entry), the name it lists, and her SMTP search key. The entry ID's embedded short-term message
    entry ID differs in its word at CONTAB_SHORT_TERM_WORD between the table the address book dialog read and the
    one read for the check, so that word is taken from the saved rule when every other byte is the one listed."""
    from .o97corpus_r6d import PR_RULE_CONDITION

    name = ALICE.name
    listed = server.emu.state["r7e_entries"][name]
    entry_id, at = listed, CONTAB_SHORT_TERM_WORD
    saved = server.emu.state.get("r6d", {}).get("saved", {}).get("rules", [])
    raw = bytes(saved[0][PR_RULE_CONDITION].raw) if saved else b""
    found = raw.find(listed[:at])
    if found >= 0:
        got = raw[found:found + len(listed)]
        if got[at + 2:] == listed[at + 2:]:
            entry_id = got
    return person_comment(PR_SENDER_SEARCH_KEY, entry_id, name, search_key("SMTP", "alice@example.com"))


def forward_to_members(flavor: int = 0) -> ActionCheck:
    """One OP_FORWARD to the members of Friends: a recipient block for each (MS-OXORULE 2.2.5.1.2.4) with an entry ID
    of the Personal Address Book's (its provider UID), its PR_DISPLAY_NAME, PR_ADDRTYPE, PR_EMAIL_ADDRESS and
    PR_SEARCH_KEY, and PR_RECIPIENT_TYPE MAPI_TO."""
    def check(server, seen, got) -> List[str]:
        from . import exstore

        decoded = got.decoded
        if [(a["type"], a["flavor"], a["flags"]) for a in decoded] != [(OP_FORWARD, flavor, 0)]:
            return [f"{[(a['type'], a['flavor'], a['flags']) for a in decoded]}, not one OP_FORWARD flavor {flavor}"]
        recipients = exstore.forward_recipients(decoded[0]["data"])
        found = [(r.get(PR_DISPLAY_NAME), r.get(PR_ADDRTYPE), r.get(PR_EMAIL_ADDRESS), r.get(PR_SEARCH_KEY),
                  r.get(PR_RECIPIENT_TYPE), bytes(r.get(PR_ENTRYID, b""))[4:20]) for r in recipients]
        wanted = [(n, t, a, search_key(t, a), MAPI_TO, _pab(server)["uid"]) for n, t, a in MEMBERS]
        return [] if found == wanted else [f"recipients {found}, not {wanted}"]
    return ActionCheck(check)


# ----- steps and checks ---------------------------------------------------------------------------------------------

def pick(button: int, *entries: Person, ok: bool = True) -> List[Callable]:
    """Steps: one of the Edit Rule dialog's address book buttons, then in MAPI's address book each person picked from
    their list (o97corpus.people), and OK (or, with `ok` False, Cancel). The dialog's title is kept in
    emu.state["r7e_titles"]."""
    def title(emu):
        emu.state.setdefault("r7e_titles", []).append(user32.windows(emu)[user32.GetActiveWindow(emu)].text)
    steps = people(*entries).steps
    if not ok:
        steps = steps[:-1] + [click(IDCANCEL)]
    return [click(button), title] + steps


def refusal(answer: int):
    """A step: the "Add Personal Distribution List" dialog's text kept in emu.state["r7e_refusals"], and its OK
    (PDL_OK) or Cancel clicked."""
    def step(emu):
        text = user32.windows(emu)[_control(emu, PDL_TEXT)].text.decode("cp1252")
        emu.state.setdefault("r7e_refusals", []).append(text)
        _click_at(emu, _control(emu, answer), 2, 2)
    return step


def titles_were(*titles: bytes):
    def check(emu, built: Built) -> List[str]:
        got = emu.state.get("r7e_titles", [])
        return [] if got == list(titles) else [f"the address book's titles were {got}, not {list(titles)}"]
    return check


def refused(times: int):
    """A check: the personal distribution list was refused `times` times, with the message PDL_MESSAGE."""
    def check(emu, built: Built) -> List[str]:
        got = emu.state.get("r7e_refusals", [])
        return [] if got == [PDL_MESSAGE] * times else [f"the refusals were {got}"]
    return check


def pdl_case(name: str, covers: str, steps: Sequence, check: Callable) -> Case:
    """An Out of Office Assistant case (o97corpus_r6d.oof_case) in a profile with the Personal Address Book and its
    list Friends (personal_list); Outlook is started afresh in it."""
    made = oof_case(name, covers, steps, check)
    made.profile_setup = personal_list
    return made


# ----- 1. the address book pickers ----------------------------------------------------------------------------------

def _picker_cases() -> List[Case]:
    sender_title, recipient_title = b"Choose Sender", b"Choose Recipient"

    def one(name, covers, steps, condition, acts=to_wastebasket, state=OOF_DELETE_STATE, title=sender_title,
            before=()):
        made = oof_case(name, covers, [edit_rule(*steps)],
                        checks(holds("saved", Rule(condition, acts, state=state)), titles_were(title)))
        made.start = list(before) + made.start
        return made

    hello = fill(SUBJECT_BOX, "hello")
    forwarded = dict(title=recipient_title, state=ST_ENABLED | ST_ONLY_WHEN_OOF)
    return [
        one("R7E_Oof_From_Pick_Bob", "From..., Bob picked from the Global Address List: the same person comment "
            "around PR_SENDER_SEARCH_KEY as Check Names gives (R6D_Oof_From)",
            [pick(FROM_BUTTON, BOB), check_box(DELETE)], sender("Bob Jones")),
        one("R7E_Oof_From_Pick_Team", "From..., the Sales Team (an Exchange distribution list) picked: the comment "
            "around a RES_OR of PR_SENDER_ENTRYID RELOP_MEMBER_OF_DL the list and the search key test",
            [pick(FROM_BUTTON, TEAM), check_box(DELETE)], sender("Sales Team", dl_member=True)),
        one("R7E_Oof_From_Pick_Two", "From..., Bob and then the Sales Team picked in one visit: a RES_OR of the two "
            "comments in the order picked", [pick(FROM_BUTTON, BOB, TEAM), check_box(DELETE)],
            lambda server: ("OR", [sender("Bob Jones")(server), sender("Sales Team", dl_member=True)(server)])),
        one("R7E_Oof_From_Pick_Added", "From Bob typed and resolved with Check Names, then From... and the Sales Team "
            "picked: the address book starts with Bob in its From box and the list is added after him",
            [fill(FROM_BOX, "Bob"), CHECK_NAMES, pick(FROM_BUTTON, TEAM), check_box(DELETE)],
            lambda server: ("OR", [sender("Bob Jones")(server), sender("Sales Team", dl_member=True)(server)])),
        one("R7E_Oof_From_Pick_Cancel", "From..., Bob picked and the address book's Cancel: the From box stays empty, "
            "and the rule has only its subject",
            [hello, pick(FROM_BUTTON, BOB, ok=False), check_box(DELETE)], subject("hello")),
        one("R7E_Oof_From_Pick_Contact", "From..., Alice picked from Contacts (the Outlook Address Book, CONTAB32): "
            "a person comment with the Outlook Address Book's entry ID for her e-mail address, the name it lists, "
            "DT_MAILUSER, and her SMTP search key",
            [pick(FROM_BUTTON, ALICE), check_box(DELETE)], contact_sender,
            before=[remember_entry(ALICE.container, ALICE.name)]),
        one("R7E_Oof_SentTo_Pick_Bob", "Sent To..., Bob picked: RES_SUB on PR_MESSAGE_RECIPIENTS around his comment "
            "and PR_SEARCH_KEY", [pick(SENT_TO_BUTTON, BOB), check_box(DELETE)], sent_to("Bob Jones"),
            title=recipient_title),
        one("R7E_Oof_SentTo_Pick_Team", "Sent To..., the Sales Team picked: the list's search key, with no "
            "membership test", [pick(SENT_TO_BUTTON, TEAM), check_box(DELETE)], sent_to("Sales Team"),
            title=recipient_title),
        one("R7E_Oof_SentTo_Pick_And_ToMe", "Sent To..., Bob picked, and Sent directly to me: a RES_OR of the To test "
            "and then the recipient test", [pick(SENT_TO_BUTTON, BOB), check_box(TO_ME), check_box(DELETE)],
            lambda server: ("OR", [TO_ME_TEST, sent_to("Bob Jones")(server)]), title=recipient_title),
        one("R7E_Oof_Forward_Pick_Bob", "Forward, To..., Bob picked: OP_FORWARD flavor 0 with Bob's recipient block",
            [hello, check_box(FORWARD), pick(FORWARD_TO_BUTTON, BOB)], subject("hello"),
            acts=forward_to(["Bob Jones"], 0), **forwarded),
        one("R7E_Oof_Forward_Pick_Team", "Forward, To..., the Sales Team picked: the list's recipient block",
            [hello, check_box(FORWARD), pick(FORWARD_TO_BUTTON, TEAM)], subject("hello"),
            acts=forward_to(["Sales Team"], 0), **forwarded),
        one("R7E_Oof_Forward_Pick_Two", "Forward, To..., Bob and Zoë picked: two recipient blocks in the order picked",
            [hello, check_box(FORWARD), pick(FORWARD_TO_BUTTON, BOB, ZOE)], subject("hello"),
            acts=forward_to(["Bob Jones", "Zoë Ångström"], 0), **forwarded),
        ia_case("R7E_Inbox_From_Pick_Bob", "the Inbox Assistant's From..., Bob picked from the Global Address List, "
                "on the computer without the Rules Wizard", [edit_rule(pick(FROM_BUTTON, BOB), check_box(DELETE))],
                ia(Rule(sender("Bob Jones"), to_wastebasket, state=OOF_DELETE_STATE))),
        ia_case("R7E_Inbox_SentTo_Pick_Team", "the Inbox Assistant's Sent To..., the Sales Team picked",
                [edit_rule(pick(SENT_TO_BUTTON, TEAM), check_box(DELETE))],
                ia(Rule(sent_to("Sales Team"), to_wastebasket, state=OOF_DELETE_STATE))),
    ]


# ----- 2. personal distribution lists -------------------------------------------------------------------------------

def _pdl_cases() -> List[Case]:
    def one(name, covers, steps, condition, acts=to_wastebasket, state=OOF_DELETE_STATE, times=1):
        return pdl_case(name, covers, steps, checks(holds("saved", Rule(condition, acts, state=state)),
                                                    refused(times)))

    return [
        one("R7E_Pdl_From_Members", "From Friends, a personal distribution list, resolved with Check Names; OK in Edit "
            "Rule refuses it (\"Friends is a personal distribution list, which may not be used with this feature...\") "
            "and OK there puts its members in its place: a RES_OR of a person comment for each",
            [edit_rule(fill(FROM_BOX, "Friends"), CHECK_NAMES, check_box(DELETE)), refusal(PDL_OK)], members_from),
        one("R7E_Pdl_From_Cancel", "the same refusal answered Cancel: back in Edit Rule with the list still in From; "
            "From emptied and OK saves the subject alone",
            [edit_rule(fill(FROM_BOX, "Friends"), CHECK_NAMES, fill(SUBJECT_BOX, "hello"), check_box(DELETE)),
             refusal(PDL_CANCEL)] + fill(FROM_BOX, "") + [click(1)], subject("hello")),
        one("R7E_Pdl_From_Picked", "From..., Friends picked from the Personal Address Book: the same refusal, OK, "
            "and the members", [edit_rule(pick(FROM_BUTTON, FRIENDS), check_box(DELETE)), refusal(PDL_OK)],
            members_from),
        one("R7E_Pdl_From_With_Bob", "From Bob and Friends: Bob's comment, then the members'",
            [edit_rule(fill(FROM_BOX, "Bob; Friends"), CHECK_NAMES, check_box(DELETE)), refusal(PDL_OK)],
            lambda server: ("OR", [sender("Bob Jones")(server)] + members_from(server)[1])),
        one("R7E_Pdl_SentTo_Members", "Sent To Friends: refused, OK, and RES_SUB on PR_MESSAGE_RECIPIENTS around the "
            "members' comments with PR_SEARCH_KEY",
            [edit_rule(fill(SENT_TO_BOX, "Friends"), CHECK_NAMES, check_box(DELETE)), refusal(PDL_OK)],
            members_sent_to),
        one("R7E_Pdl_Forward_Members", "Forward to Friends: refused, OK, and a recipient block for each member",
            [edit_rule(fill(SUBJECT_BOX, "hello"), check_box(FORWARD), fill(FORWARD_BOX, "Friends"), CHECK_NAMES),
             refusal(PDL_OK)], subject("hello"), acts=forward_to_members(), state=ST_ENABLED | ST_ONLY_WHEN_OOF),
    ]


# ----- 3. the Advanced dialog's received dates and sizes, and the Alert Actions dialog's sound ----------------------

# The Advanced dialog (EMSUIX32NT template 203): Received From and To, each a check box and Outlook's date box
# (MLVIEW_DATE, WMSUI32's), which starts on today's date; the clock's today is 1 January 1996
RECEIVED_FROM, RECEIVED_TO, FROM_DATE, TO_DATE = 2047, 2048, 2129, 2130
SELECTED_FORMS = 1  # "Show properties of" Selected forms, where the Out of Office Assistant's dialog starts
# The Advanced dialog's OK puts the text of string 0x33E3 before each of its messages
CRITERIA = "You must enter criteria for the Custom Properties field(s) you selected. "
SIZES_MESSAGE = CRITERIA + "The specified message sizes are not valid."
DATES_MESSAGE = CRITERIA + "The date in the From box cannot be later than the date in the To box."
# The Alert Actions dialog (template 204): Sound... opens comdlg32's Open dialog; Test plays the sound
SOUND_BROWSE, SOUND_TEST, OPEN_FILE_NAME = 2059, 2159, 1152
SND_ASYNC = 0x1
NO_WAVE_MESSAGE = ("The alert action could not be set. You have requested a sound alert. You must specify a .WAV file "
                   "for a sound alert.")


def filetime(year: int, month: int, day: int, seconds: int = 0) -> int:
    """A FILETIME (100-nanosecond intervals since 1601) for a local date and time (the clock's zone is UTC)."""
    return ((datetime.datetime(year, month, day) - datetime.datetime(1601, 1, 1)).days * 86400 + seconds) * 10 ** 7


def received_from(day: int):
    """Received From a day of January 1996: PR_MESSAGE_DELIVERY_TIME RELOP_GE the start of the day."""
    return ("PROPERTY", RELOP_GE, PR_MESSAGE_DELIVERY_TIME, filetime(1996, 1, day))


def received_to(day: int):
    """Received To a day of January 1996: PR_MESSAGE_DELIVERY_TIME RELOP_LT 23:59:30 that day."""
    return ("PROPERTY", RELOP_LT, PR_MESSAGE_DELIVERY_TIME, filetime(1996, 1, day, 86370))


def date(ident: int, digits: str) -> List[Callable]:
    """Steps: click a date box on its first field (the day) and type `digits` there."""
    return [click(ident), typed_text(digits)]


def played(*sounds):
    """A check: the sounds played (sndPlaySound, PlaySound), with their flags, were these."""
    def check(emu, built: Built) -> List[str]:
        got = [s for s in emu.state.get("sounds_played", []) if s[0] not in ("MenuPopup", "MenuCommand")]
        return [] if got == list(sounds) else [f"the sounds played were {got}"]
    return check


def _advanced_cases() -> List[Case]:
    def one(name, covers, steps, test, messages=None, more=()):
        return oof_case(name, covers, [edit_rule(click(ADVANCED), *steps, click(IDOK), check_box(DELETE)), *more],
                        holds("saved", Rule(advanced(test, SELECTED_FORMS), to_wastebasket, state=OOF_DELETE_STATE),
                              messages=messages))

    both = ("AND", [received_from(1), received_to(1)])
    return [
        one("R7E_Oof_Advanced_Received", "Advanced, Received From and To ticked on today's date: a RES_AND of "
            "PR_MESSAGE_DELIVERY_TIME RELOP_GE the day's start and RELOP_LT 23:59:30 that day",
            [check_box(RECEIVED_FROM), check_box(RECEIVED_TO)], both),
        one("R7E_Oof_Advanced_Received_From", "Received From alone: RELOP_GE the day's start",
            [check_box(RECEIVED_FROM)], received_from(1)),
        one("R7E_Oof_Advanced_Received_To", "Received To alone: RELOP_LT 23:59:30", [check_box(RECEIVED_TO)],
            received_to(1)),
        one("R7E_Oof_Advanced_Received_Days", "From 2 January and To 3 January typed in the date boxes",
            [check_box(RECEIVED_FROM), check_box(RECEIVED_TO)] + date(FROM_DATE, "2") + date(TO_DATE, "3"),
            ("AND", [received_from(2), received_to(3)])),
        one("R7E_Oof_Advanced_Received_Reversed", "From 2 January and To 1 January: OK refuses (\"The date in the "
            "From box cannot be later than the date in the To box.\", after string 0x33E3) and the dialog stays "
            "open; To 3 January and OK", [check_box(RECEIVED_FROM), check_box(RECEIVED_TO)] + date(FROM_DATE, "2")
            + [click(IDOK)] + date(TO_DATE, "3"), ("AND", [received_from(2), received_to(3)]),
            messages=[DATES_MESSAGE]),
        one("R7E_Oof_Advanced_Sizes_Reversed", "At least 9 K and At most 5 K: OK refuses (\"The specified message "
            "sizes are not valid.\"); At most 10 and OK", fill(AT_LEAST, "9") + fill(AT_MOST, "5") + [click(IDOK)]
            + fill(AT_MOST, "10"), ("AND", [("PROPERTY", RELOP_GE, PR_MESSAGE_SIZE, 9 * 1024 - 1023),
                                            ("PROPERTY", RELOP_LE, PR_MESSAGE_SIZE, 10 * 1024)]),
            messages=[SIZES_MESSAGE]),
        one("R7E_Oof_Advanced_AtMost_Zero", "At most 0 K: OK refuses with the same message; At most 4 and OK",
            fill(AT_MOST, "0") + [click(IDOK)] + fill(AT_MOST, "4"), ("PROPERTY", RELOP_LE, PR_MESSAGE_SIZE, 4096),
            messages=[SIZES_MESSAGE]),
        oof_case("R7E_Oof_Advanced_Received_Edited", "a rule with Received From and To saved; the assistant opened "
                 "again, Edit Rule..., Advanced... (the dialog reads the rule's dates into its date boxes), OK, OK: "
                 "the rule is unchanged",
                 [edit_rule(click(ADVANCED), check_box(RECEIVED_FROM), check_box(RECEIVED_TO), click(IDOK),
                            check_box(DELETE)), click(IDOK), keys(ALT), keys(ord("T")), keys(ord("U")),
                  select_rule(0), click(EDIT_RULE), click(ADVANCED), click(IDOK), click(IDOK)],
                 holds("saved", Rule(advanced(both, SELECTED_FORMS), to_wastebasket, state=OOF_DELETE_STATE))),
    ]


def _alert_cases() -> List[Case]:
    hello = fill(SUBJECT_BOX, "hello")
    sound = [_wave, check_box(ALERT), click(ALERT_ACTION), check_box(PLAY), click(SOUND_BROWSE)]

    def one(name, covers, steps, data, sounds=(), messages=None):
        return oof_case(name, covers, [edit_rule(hello, *steps)],
                        checks(holds("saved", Rule(subject("hello"), actions(action(OP_DEFER_ACTION, data)),
                                                   client=True), messages=messages), played(*sounds)))

    return [
        one("R7E_Oof_Alert_Browse", "Alert with, Action..., Play ticked, Sound... (comdlg32's Open dialog, Wave "
            "Files), C:\\DING.WAV typed and Open: the sound's box holds the path; Test plays it (sndPlaySound, "
            "SND_ASYNC); OK: OP_DEFER_ACTION nT= with the sound and no text",
            sound + [click(OPEN_FILE_NAME), typed_text(WAVE), click(IDOK), click(SOUND_TEST), click(IDOK)],
            alert_data(True, WAVE, ""), sounds=[(WAVE, SND_ASYNC)]),
        one("R7E_Oof_Alert_Browse_Cancel", "Sound... and the Open dialog's Cancel: the sound's box stays empty; OK "
            "with Play ticked refuses (\"The alert action could not be set. You have requested a sound alert. You "
            "must specify a .WAV file for a sound alert.\") and the dialog stays open; Play unticked and OK: the alert "
            "has no sound", sound + [click(IDCANCEL), click(IDOK), check_box(PLAY), click(IDOK)],
            alert_data(True, "", ""), messages=[NO_WAVE_MESSAGE]),
    ]


# ----- another client's rules the Out of Office Assistant can't show --------------------------------------------------

TOO_COMPLEX = "The Out Of Office Assistant could not be displayed. The rule is too complex to be implemented."
PR_DISPLAY_TO, PR_READ_RECEIPT_REQUESTED = 0x0E04001E, 0x0029000B


def _other_cases() -> List[Case]:
    """Rules another client wrote under the Out of Office Assistant's provider, with conditions of shapes the
    assistant's condition reader (EMSUIX32NT 0x6C789AD0 and 0x6C78A770) doesn't take. The assistant is opened and
    OK clicked; the rule is left as it was."""
    from .o97corpus_r6d import CC_ME_TEST, LOOSE, PR_MESSAGE_CC_ME, PR_MESSAGE_TO_ME, RELOP_NE, other_rules, row

    def one(name, covers, condition, messages=(TOO_COMPLEX,)):
        return oof_case(name, covers, [], holds("saved", Rule(condition, to_wastebasket, state=OOF_DELETE_STATE),
                                                messages=list(messages)),
                        server_setup=other_rules(row(condition)))

    return [
        one("R7E_Other_Display_To", "RES_CONTENT on PR_DISPLAY_TO (not one of the dialog's text properties)",
            ("CONTENT", LOOSE, PR_DISPLAY_TO, "Zoe")),
        one("R7E_Other_Display_Name", "RES_CONTENT on PR_DISPLAY_NAME, which the reader takes as names for a box "
            "(0x6C78A656)", ("CONTENT", LOOSE, PR_DISPLAY_NAME, "Zoe"), messages=()),
        one("R7E_Other_Read_Receipt", "RES_PROPERTY on a boolean other than PR_MESSAGE_TO_ME and PR_MESSAGE_CC_ME "
            "(PR_READ_RECEIPT_REQUESTED RELOP_NE false)", ("PROPERTY", RELOP_NE, PR_READ_RECEIPT_REQUESTED, False)),
        one("R7E_Other_CcMe_Eq", "PR_MESSAGE_CC_ME RELOP_EQ true (not RELOP_NE false)",
            ("PROPERTY", RELOP_EQ, PR_MESSAGE_CC_ME, True)),
        one("R7E_Other_CcMe_Ne_True", "PR_MESSAGE_CC_ME RELOP_NE true", ("PROPERTY", RELOP_NE, PR_MESSAGE_CC_ME, True)),
        one("R7E_Other_Comment_Kind3", "a top-level comment of kind 3 (the selected forms' comment) around a class "
            "test", ("COMMENT", ("CONTENT", 0x00040002, 0x001A001E, "IPM.Note"),
                     [(0x60000003, 3), (0x0001001E, "Message")]), messages=()),
        one("R7E_Other_Or_First_And", "a RES_OR whose first member is a RES_AND",
            ("OR", [("AND", [subject("a"), subject("b")]), subject("c")])),
        one("R7E_Other_Or_First_Not", "a RES_OR whose first member is a RES_NOT",
            ("OR", [("NOT", subject("a")), subject("b")])),
        one("R7E_Other_Or_CcMe_ToMe", "a RES_OR of the cc-me test and then the to-me test (the dialog writes to-me "
            "first)", ("OR", [CC_ME_TEST, ("PROPERTY", RELOP_NE, PR_MESSAGE_TO_ME, False)]), messages=()),
    ]


# ----- the Folder Assistant and Moderated Folder, on a public folder Kim owns ---------------------------------------

PUBLIC = "Discussions"
CTRL, TAB_KEY, END_KEY, RIGHT, UP, DOWN, ENTER_KEY = 0x11, 0x09, 0x23, 0x27, 0x26, 0x28, 0x0D
# Go to Folder (Ctrl+Y): the tree, its last top item (Public Folders), opened, All Public Folders, opened, its first
# folder; then File, Folder, Properties for that folder (the submenu's last item)
PUBLIC_PROPERTIES = [keys(CTRL, ord("Y")), keys(TAB_KEY), keys(TAB_KEY), keys(END_KEY), keys(RIGHT), keys(DOWN),
                     keys(DOWN), keys(RIGHT), keys(DOWN), keys(ENTER_KEY), keys(ALT), keys(ord("F")), keys(ord("F")),
                     keys(UP), keys(ENTER_KEY)]
FOLDER_ASSISTANT, MODERATED_FOLDER = 3999, 4000  # the Administration page's buttons


def public_folder(server) -> None:
    """A server_setup: a public folder, Discussions, in All Public Folders, that Kim owns (PidTagMemberRights
    ecRightsOwner, MS-OXCPERM 2.2.7; others may see and read it), with its directory object, through which mail
    reaches it."""
    from . import exstore

    public = server.public_store()
    made = public.folder(PUBLIC, public.special[1])
    made.permissions = {"kim": exstore.RIGHTS_OWNER, "": exstore.RIGHTS_FOLDER_VISIBLE | exstore.RIGHTS_READ_ANY}
    server.directory.add_public_folder(made, PUBLIC)


def _public(server):
    from . import exstore

    public = server.public_store()
    return next(f for f in public.folders.values() if f.props.get(exstore.PR_DISPLAY_NAME) == PUBLIC)


def administration(emu) -> None:
    """A step: the Properties sheet's second page, Administration for an owner (PSM_SETCURSEL)."""
    from . import propsheet

    user32.send(emu, propsheet.sheets(emu)[-1].hwnd, 0x465, 1, 0)


def page_button(ident: int):
    """A step: click the current property sheet page's control `ident`."""
    def step(emu):
        from . import propsheet

        windows, page = user32.windows(emu), propsheet.sheets(emu)[-1].page_window()
        _click_at(emu, next(c for c in windows[page].children if windows[c].menu == ident), 2, 2)
    return step


def ok_button(emu) -> None:
    """A step: the active window's button "OK" (WMSUI32's address book dialogs number theirs 100)."""
    windows = user32.windows(emu)
    dialog = windows[user32.GetActiveWindow(emu)]
    _click_at(emu, next(c for c in dialog.children if windows[c].text == b"OK"), 2, 2)


def pick_named(name: str) -> List[Callable]:
    """Steps: in an address book dialog with one box to fill (the Moderated Folder dialog's), type `name`, its Add
    button (Alt+A), and OK."""
    return [typed_text(name), keys(ALT, ord("A")), ok_button]


# The Folder Assistant's Edit Rule dialog (template 201 with the public folder's actions): Return to Sender
RETURN_TO_SENDER = 2156
FOLDER_PROVIDER, MODERATOR_PROVIDER = "MSFT:TDX Rules", "MSFT:MR"
OP_BOUNCE, OP_TAG, OP_DELETE = 6, 9, 10
PR_ACTIVE_USER_ENTRYID, PR_INTERNET_APPROVED = 0x66520102, 0x1030001E
BOUNCE_DENIED = 0x26  # BounceCode "The message delivery was denied for other reasons" (MS-OXORULE 2.2.5.1.2.5)
EDIT_MODERATED = "To edit this rule, select 'Moderated Folder...' on the Administration tab."
DELETE_MODERATED = ("To remove this rule, select 'Moderated Folder...' on the Administration tab and uncheck the 'Set "
                    "folder up as a moderated folder' option.")
NO_MODERATORS = "Unable to save the Moderated Folder changes. You must specify moderators for this folder."
NO_LOCATION = "Unable to save the Moderated Folder changes. You must specify a location for new items."


def remember_public(key: str):
    """A step: Discussions' rules (by sequence), its associated messages and the subjects of its other messages,
    kept in emu.state["r6d"][key] as o97corpus_r6d.remember keeps the Inbox's."""
    from .o97corpus_r6d import PR_ASSOCIATED, PR_RULE_ID, PR_RULE_SEQUENCE, PR_SUBJECT, _server

    def step(emu):
        folder = _public(_server(emu))
        rules = sorted((dict(r) for r in folder.rules),
                       key=lambda r: (r.get(PR_RULE_SEQUENCE, 0), r.get(PR_RULE_ID, 0)))
        emu.state.setdefault("r6d", {})[key] = {
            "rules": rules, "oof": None,
            "templates": [dict(m.props, mid=m.mid) for m in folder.messages if m.props.get(PR_ASSOCIATED)],
            "subjects": [m.props.get(PR_SUBJECT) for m in folder.messages if not m.props.get(PR_ASSOCIATED)]}
    return step


def post(alias: str, subject: str):
    """A step: the mailbox `alias` sends mail with this subject to Discussions, addressed to the folder's directory
    object. The server sets the represented and actual sender to the mailbox owner (MS-OXOMSG 3.3.5.1.3.1 and
    3.3.5.1.3.2), here PidTagSentRepresenting* and PidTagSender* from ExchangeServer.sender."""
    def step(emu):
        from . import exstore
        from .o97corpus_r6d import _server

        server = _server(emu)
        mailbox = next(m for m in server.mailboxes if m.alias == alias)
        owner = server.sender(mailbox)
        props = {0x0037001E: subject, **{exstore.SENDER[k]: v for k, v in owner.items()},
                 **{exstore.SENT_REPRESENTING[k]: v for k, v in owner.items()}}
        server.send(mailbox, props, [{0x3001001E: PUBLIC, 0x3002001E: "EX", 0x0C150003: 1,
                                      0x3003001E: server.directory.recipients + "/cn=" + PUBLIC}])
    return step


def mail_was(folder_subjects: Sequence[str], inboxes: dict = None, replies: dict = None, arrived: dict = None):
    """A check: after the posts, Discussions holds mail with these subjects (in order), each mailbox's Inbox in
    `inboxes` holds mail with its subjects, each mailbox in `arrived` has that many messages in its Inbox, and the
    server sent `replies` (alias: the number of rule replies to it). The cases check only what a document says the
    server does with the folder's rules (MS-OXORULE 3.2.5.1, the server running a public folder's rules on a post):
    * OP_DELETE: "The server MUST delete the message";
    * OP_BOUNCE: the server SHOULD send the sender a reply saying why the message couldn't be delivered, and the
      message SHOULD NOT stay. That reply is a non-delivery report (MS-OXOMSG 1.1), with PidTagSubjectPrefix
      "Undeliverable: " (MS-OXOMSG 2.2.1.60), so its PidTagSubject is that and the normalized subject (MS-OXCMSG
      2.2.1.46), and class "REPORT." + the message's class + ".NDR" (MS-OXOMSG 2.2.2.1);
    * OP_FORWARD: "The server MUST forward the message to the recipients"; with flavor 0 no document says what the
      copy holds, so only its arrival is checked;
    * OP_REPLY: the server sends a reply made from the template and the message's sender, to the sender unless the
      flavor has NS (2.2.5.1.1);
    * no action but OP_MOVE, OP_DELETE and OP_BOUNCE takes the message out of the folder.
    Mail for a mailbox goes to its Inbox: a new mailbox's Receive folder table sends "", "IPM" and "Report.IPM" there
    (MS-OXCSTOR 3.2.1 and 3.2.3)."""
    def check(emu, built: Built) -> List[str]:
        from . import exstore
        from .o97corpus_r6d import PR_ASSOCIATED, _server

        server = _server(emu)
        problems = []
        got = [m.props.get(0x0037001E) for m in _public(server).messages if not m.props.get(PR_ASSOCIATED)]
        if got != list(folder_subjects):
            problems.append(f"Discussions holds {got}, not {list(folder_subjects)}")
        for alias, subjects in (inboxes or {}).items():
            mailbox = next(m for m in server.mailboxes if m.alias == alias)
            inbox = server.store(mailbox).special[exstore.SPECIAL.index("Inbox")]
            found = [m.props.get(0x0037001E) for m in inbox.messages]
            if any(subject not in found for subject in subjects):
                problems.append(f"{alias}'s Inbox holds {found}, not {subjects}")
        for alias, count in (arrived or {}).items():
            mailbox = next(m for m in server.mailboxes if m.alias == alias)
            inbox = server.store(mailbox).special[exstore.SPECIAL.index("Inbox")]
            if len(inbox.messages) != count:
                problems.append(f"{alias}'s Inbox holds {len(inbox.messages)} messages, not {count}")
        for alias, count in (replies or {}).items():
            sent = [r for r in server.replies if alias in str(r[2])]
            if len(sent) != count:
                problems.append(f"{len(sent)} rule replies to {alias}, not {count}")
        return problems
    return check


def fa_case(name: str, covers: str, steps: Sequence, check: Callable, after: Sequence = (),
            answers: Optional[dict] = None, server_setup: Optional[Callable] = None) -> Case:
    """A public folder case: Discussions (public_folder) opened with Go to Folder, File, Folder, Properties, its
    Administration page and Folder Assistant...; `steps` there, OK, the folder's rules remembered as "saved";
    `after` (posts and further steps, still in the property sheet); the sheet's OK; then the Rules Wizard, where rule
    A is made and saved."""
    def setup(server):
        public_folder(server)
        if server_setup is not None:
            server_setup(server)
    return Case(name, "Options", covers, [A], start=PUBLIC_PROPERTIES + [administration, page_button(FOLDER_ASSISTANT)]
                + flat(*steps) + [click(IDOK), remember_public("saved")] + flat(*after) + [click(IDOK)]
                + RULES_WIZARD, check=check, answers=answers or {}, server_setup=setup)


def mf_case(name: str, covers: str, steps: Sequence, check: Callable, after: Sequence = (),
            answers: Optional[dict] = None, server_setup: Optional[Callable] = None) -> Case:
    """As fa_case, with the Administration page's Moderated Folder... instead of Folder Assistant...: `steps` in the
    Moderated Folder dialog, its OK, the folder remembered as "saved", `after`, the sheet's OK, the Rules Wizard."""
    made = fa_case(name, covers, [], check, after, answers, server_setup)
    start = PUBLIC_PROPERTIES + [administration, page_button(MODERATED_FOLDER)] + flat(*steps) + [
        ok_button, remember_public("saved")] + flat(*after) + [click(IDOK)] + RULES_WIZARD
    made.start = start
    return made


def flat(*steps) -> List[Callable]:
    return [s for step in steps for s in (step if isinstance(step, list) else [step])]


def folder_rule(condition, acts, state: int = 0x11, sequence: int = 100) -> Rule:
    """A Folder Assistant rule as the server should hold it: provider "MSFT:TDX Rules" (no profile GUID)."""
    return Rule(condition, acts, sequence=sequence, state=state, provider=FOLDER_PROVIDER)


def deleted(server, seen) -> bytes:
    return actions(action(OP_DELETE))


def bounced(server, seen) -> bytes:
    return actions(action(OP_BOUNCE, struct.pack("<I", BOUNCE_DENIED)))


def moderated(forward: str, moderators: Sequence[str], reply_flavor: Optional[int] = 2, dl: Sequence[str] = ()):
    """A check of the "saved" rules: the Moderated Folder dialog's two rules, provider "MSFT:MR", sequences 1 and 2,
    ST_ENABLED. "Sent by a moderator" is a RES_OR of RES_PROPERTY on PR_ACTIVE_USER_ENTRYID (`0x66520102`) with a
    PR_ENTRYID value, one per moderator (RELOP_EQ, or RELOP_MEMBER_OF_DL for a distribution list in `dl`). Rule 1 is
    its RES_NOT with OP_FORWARD (flavor 3) to `forward`, OP_REPLY (with `reply_flavor`; none when None) naming the
    reply template, and OP_DELETE; rule 2 is the test itself with OP_TAG PR_INTERNET_APPROVED the forward
    address's SMTP address."""
    def check(emu, built: Built) -> List[str]:
        from . import exstore
        from .o97corpus_r6d import PR_RULE_ACTIONS, PR_RULE_CONDITION, PR_RULE_PROVIDER, PR_RULE_SEQUENCE, \
            PR_RULE_STATE, _server, entry

        server = _server(emu)
        seen = emu.state.get("r6d", {}).get("saved")
        if seen is None:
            return ["nothing was remembered"]
        rules = seen["rules"]
        head = [(r.get(PR_RULE_SEQUENCE), r.get(PR_RULE_PROVIDER), r.get(PR_RULE_STATE)) for r in rules]
        if head != [(1, MODERATOR_PROVIDER, 1), (2, MODERATOR_PROVIDER, 1)]:
            return [f"rules {head}"]
        test = {"rt": 1, "list": [{"rt": 4, "op": 100 if m in dl else 4, "tag": PR_ACTIVE_USER_ENTRYID,
                                   "prop": (0x0FFF0102, entry(server, m)[0x0FFF0102])} for m in moderators]}
        problems = []
        if rules[0][PR_RULE_CONDITION].decoded != {"rt": 2, "res": test}:
            problems.append(f"rule 1's condition {rules[0][PR_RULE_CONDITION].decoded}")
        if rules[1][PR_RULE_CONDITION].decoded != test:
            problems.append(f"rule 2's condition {rules[1][PR_RULE_CONDITION].decoded}")
        acts = rules[0][PR_RULE_ACTIONS].decoded
        want = [(7, 3)] + ([] if reply_flavor is None else [(3, reply_flavor)]) + [(10, 0)]
        if [(a["type"], a["flavor"]) for a in acts] != want:
            problems.append(f"rule 1's actions {[(a['type'], a['flavor']) for a in acts]}, not {want}")
        elif entry(server, forward)[0x0FFF0102] not in acts[0]["data"]:
            problems.append("rule 1 doesn't forward to " + forward)
        elif reply_flavor is not None:
            templates = seen["templates"]
            if len(templates) != 1 or acts[1]["data"][8:16] != struct.pack("<Q", templates[0]["mid"]):
                problems.append(f"the reply doesn't name the one reply template ({len(templates)} templates)")
        smtp = entry(server, forward).get(0x39FE001E) or next(
            m.address for m in server.mailboxes if m.display_name == forward)
        tag = rules[1][PR_RULE_ACTIONS].decoded
        if [(a["type"], a["data"]) for a in tag] != [(OP_TAG, struct.pack("<I", PR_INTERNET_APPROVED)
                                                      + smtp.encode() + b"\0")]:
            problems.append(f"rule 2's actions {tag}")
        return problems
    return check


def _folder_cases() -> List[Case]:
    from .o97corpus_r6d import (BODY_BOX, CC_ME, CC_ME_TEST, DELETE_RULE, MOVE_DOWN, REPLY, TO_ME, TO_ME_TEST,
                                IDYES, typed_text as typed, LOOSE)

    hello = fill(SUBJECT_BOX, "hello")

    def rule(*steps):
        return edit_rule(*steps)

    def one(name, covers, steps, *want, after=(), more=(), messages=None, answers=None, server_setup=None):
        return fa_case(name, covers, steps, checks(holds("saved", *want, kept_to_end=False, messages=messages),
                                                   *more), after=after, answers=answers, server_setup=server_setup)

    return [
        one("R7E_Folder_Subject_Delete", "Folder Assistant on Discussions: Subject hello and Delete. Delete ticks and "
            "greys \"Do not process subsequent rules\": state ST_ENABLED | ST_EXIT_LEVEL, provider MSFT:TDX Rules, "
            "OP_DELETE. Mail from Bob \"hello\" is deleted and \"other\" stays (MS-OXORULE 3.2.5.1)",
            [rule(hello, check_box(DELETE))], folder_rule(subject("hello"), deleted),
            after=[post("bob", "hello"), post("bob", "other")], more=[mail_was(["other"])]),
        one("R7E_Folder_Return", "Subject hello and Return to Sender: OP_BOUNCE with BounceCode 0x26; Bob's "
            "\"hello\" is returned to him as a non-delivery report, \"Undeliverable: hello\" (MS-OXORULE "
            "3.2.5.1, MS-OXOMSG 2.2.1.60)",
            [rule(hello, check_box(RETURN_TO_SENDER))], folder_rule(subject("hello"), bounced, state=0x1),
            after=[post("bob", "hello"), post("bob", "other")],
            more=[mail_was(["other"], inboxes={"bob": ["Undeliverable: hello"]})]),
        one("R7E_Folder_Forward_Pick", "Subject hello, Forward, To..., Bob picked: OP_FORWARD (flavor 0) to Bob; "
            "Zoë's \"hello\" stays in the folder and a forward reaches Bob (MS-OXORULE 3.2.5.1)",
            [rule(hello, check_box(FORWARD), pick(FORWARD_TO_BUTTON, BOB))],
            folder_rule(subject("hello"), forward_to(["Bob Jones"], 0), state=0x1),
            after=[post("zoe", "hello")], more=[mail_was(["hello"], arrived={"bob": 1})]),
        one("R7E_Folder_Reply", "Subject hello, Reply with, Template... (Away / Back soon), closed and saved: "
            "OP_REPLY naming a reply template in the folder; Bob's \"hello\" stays and Bob gets one reply (MS-OXORULE "
            "3.2.5.1 and 2.2.5.1.1)",
            [rule(hello, check_box(REPLY), keys(ALT, ord("M")), keys(ALT, ord("J")), typed("Away"), keys(0x09),
                  typed("Back soon"), keys(0x1B))],
            folder_rule(subject("hello"), ActionCheck(_reply_one), state=0x1),
            after=[post("bob", "hello")], more=[mail_was(["hello"], replies={"bob": 1})],
            answers={"save changes": IDYES}),
        one("R7E_Folder_From_Pick", "From..., Bob picked, and Delete: Bob's \"one\" is deleted and Zoë's \"two\" "
            "stays (MS-OXORULE 3.2.5.1; the post's PidTagSenderSearchKey is Bob's, MS-OXOMSG 3.3.5.1.3.2)",
            [rule(pick(FROM_BUTTON, BOB), check_box(DELETE))],
            folder_rule(sender("Bob Jones"), deleted),
            after=[post("bob", "one"), post("zoe", "two")], more=[mail_was(["two"])]),
        one("R7E_Folder_SentTo_Team", "Sent To..., the Sales Team picked, and Delete",
            [rule(pick(SENT_TO_BUTTON, TEAM), check_box(DELETE))], folder_rule(sent_to("Sales Team"), deleted)),
        one("R7E_Folder_To_Cc", "\"Sent directly to\" and \"Copied (Cc) to\" ticked, and Delete: a RES_OR of "
            "the cc test and then the to test", [rule(check_box(TO_ME), check_box(CC_ME), check_box(DELETE))],
            folder_rule(("OR", [CC_ME_TEST, TO_ME_TEST]), deleted)),
        one("R7E_Folder_Body", "Message body \"text\", and Delete",
            [rule(fill(BODY_BOX, "text"), check_box(DELETE))],
            folder_rule(("CONTENT", LOOSE, 0x1000001E, "text"), deleted)),
        one("R7E_Folder_Advanced_Size", "Advanced..., At least 5 K, and Delete",
            [rule(click(ADVANCED), fill(AT_LEAST, "5"), click(IDOK), check_box(DELETE))],
            folder_rule(advanced(("PROPERTY", RELOP_GE, PR_MESSAGE_SIZE, 5 * 1024 - 1023), SELECTED_FORMS),
                        deleted)),
        one("R7E_Folder_Two_Rules_Down", "alpha then beta (Delete), Move Down on the top rule: alpha 100, beta 105",
            [rule(fill(SUBJECT_BOX, "alpha"), check_box(DELETE)), rule(fill(SUBJECT_BOX, "beta"), check_box(DELETE)),
             select_rule(0), click(MOVE_DOWN)],
            folder_rule(subject("alpha"), deleted), folder_rule(subject("beta"), deleted, sequence=105)),
        one("R7E_Folder_Edit", "a rule added, then Edit Rule... and its subject changed to gamma",
            [rule(hello, check_box(DELETE)), select_rule(0), click(EDIT_RULE), fill(SUBJECT_BOX, "gamma"),
             click(IDOK)], folder_rule(subject("gamma"), deleted)),
        one("R7E_Folder_Delete_Rule", "two rules, Delete Rule on the top one, Yes",
            [rule(fill(SUBJECT_BOX, "alpha"), check_box(DELETE)), rule(fill(SUBJECT_BOX, "beta"), check_box(DELETE)),
             select_rule(0), click(DELETE_RULE)], folder_rule(subject("alpha"), deleted, sequence=105),
            messages=["Are you sure you wish to delete the rule?"]),
        one("R7E_Folder_Other_Complex", "another client's rule on Discussions testing PR_DISPLAY_TO: the assistant "
            "says it can't show it; the rule is left", [],
            folder_rule(("CONTENT", LOOSE, PR_DISPLAY_TO, "Zoe"), deleted),
            messages=[FOLDER_TOO_COMPLEX],
            server_setup=folder_rules(("CONTENT", LOOSE, PR_DISPLAY_TO, "Zoe"))),
    ]


FOLDER_TOO_COMPLEX = "The Folder Assistant could not be displayed. The rule is too complex to be implemented."


def folder_rules(*conditions):
    """A server_setup: rules on Discussions as another client wrote them (provider MSFT:TDX Rules, state
    ST_ENABLED | ST_EXIT_LEVEL, OP_DELETE), added as a client's RopModifyRules adds them."""
    def setup(server):
        from . import exstore
        from .o97corpus_r6d import res, resolved

        rows = []
        for i, condition in enumerate(conditions):
            raw, acts = res(resolved(condition, server)), actions(action(OP_DELETE))
            rows.append({0x66760003: 100 + 5 * i, 0x66770003: 0x11, 0x66780003: 0, 0x66830003: 0,
                         0x6681001E: FOLDER_PROVIDER,
                         0x667900FD: exstore.Encoded(raw, exstore.read_restriction(exstore.In(raw))),
                         0x668000FE: exstore.Encoded(acts, exstore.read_actions(exstore.In(acts)))})
        server.public_store().add_rules(_public(server), rows)
    return setup


def _reply_one(server, seen, got) -> List[str]:
    """OP_REPLY flavor 0 naming the one reply template remembered with the folder (its FID and MID)."""
    decoded = got.decoded
    if [(a["type"], a["flavor"]) for a in decoded] != [(3, 0)]:
        return [f"{[(a['type'], a['flavor']) for a in decoded]}, not one OP_REPLY"]
    templates = seen["templates"]
    if len(templates) != 1 or decoded[0]["data"][8:16] != struct.pack("<Q", templates[0]["mid"]):
        return [f"the reply doesn't name the one template ({len(templates)})"]
    return []


def _moderated_cases() -> List[Case]:
    from .o97corpus_r6d import DELETE_RULE

    set_up = keys(ALT, ord("S"))
    forward_bob = [keys(ALT, ord("O"))] + pick_named("Bob")
    standard = keys(ALT, ord("N"))
    kim_moderates = [keys(ALT, ord("D"))] + pick_named("Kim")

    def fa_list_then(*steps):
        """Steps after the Moderated Folder dialog: Folder Assistant..., `steps`, its OK."""
        return [page_button(FOLDER_ASSISTANT)] + flat(*steps) + [click(IDOK)]

    return [
        mf_case("R7E_Moderated_On", "Moderated Folder...: Set folder up as a moderated folder, forward to Bob "
                "(To...), Reply to new items with (Standard Response), Kim as moderator, OK: two MSFT:MR rules and a "
                "reply template. What the server does with a post isn't checked: the rules test PR_ACTIVE_USER_ENTRYID "
                "(0x66520102), and no document says what a posted message holds in it",
                [set_up, forward_bob, standard, kim_moderates], moderated("Bob Jones", ["Kim Ellis"])),
        mf_case("R7E_Moderated_No_Reply", "the same without Reply to new items: no OP_REPLY and no template",
                [set_up, forward_bob, kim_moderates], moderated("Bob Jones", ["Kim Ellis"], reply_flavor=None)),
        mf_case("R7E_Moderated_Team", "the Sales Team (Bob and Kim) as moderator: RELOP_MEMBER_OF_DL on the list",
                [set_up, forward_bob, standard, keys(ALT, ord("D"))] + pick_named("Sales"),
                moderated("Bob Jones", ["Sales Team"], dl=["Sales Team"])),
        mf_case("R7E_Moderated_Off", "moderated on, then Moderated Folder... again and Set folder up unticked: the "
                "rules and the template are removed", [set_up, forward_bob, standard, kim_moderates],
                lambda emu, built: nothing_saved_at(emu, "off"),
                after=[page_button(MODERATED_FOLDER), set_up, ok_button, remember_public("off")]),
        mf_case("R7E_Moderated_No_Moderators", "Set up, forward to Bob, OK with no moderators: \"Unable to save the "
                "Moderated Folder changes. You must specify moderators for this folder.\"; Kim added and OK",
                [set_up, forward_bob, ok_button, kim_moderates], checks(moderated("Bob Jones", ["Kim Ellis"],
                                                                               reply_flavor=None),
                                                                     said([NO_MODERATORS]))),
        mf_case("R7E_Moderated_No_Location", "Set up and Kim as moderator, OK with nowhere to forward: \"Unable to "
                "save the Moderated Folder changes. You must specify a location for new items.\"; Bob and OK",
                [set_up, kim_moderates, ok_button, forward_bob],
                checks(moderated("Bob Jones", ["Kim Ellis"], reply_flavor=None), said([NO_LOCATION]))),
        mf_case("R7E_Moderated_Edit_In_Assistant", "moderated on; Folder Assistant... lists the two MSFT:MR rules; "
                "Edit Rule... on one: \"To edit this rule, select 'Moderated Folder...' on the Administration "
                "tab.\"", [set_up, forward_bob, kim_moderates],
                checks(moderated("Bob Jones", ["Kim Ellis"], reply_flavor=None), said([EDIT_MODERATED])),
                after=fa_list_then(select_rule(0), click(EDIT_RULE))),
        mf_case("R7E_Moderated_Delete_In_Assistant", "moderated on; Folder Assistant..., Delete Rule on one: \"To "
                "remove this rule, select 'Moderated Folder...'...\"; the rules stay",
                [set_up, forward_bob, kim_moderates],
                checks(moderated("Bob Jones", ["Kim Ellis"], reply_flavor=None), said([DELETE_MODERATED])),
                after=fa_list_then(select_rule(0), click(DELETE_RULE))),
        mf_case("R7E_Moderated_Then_Folder_Rule", "moderated on; Folder Assistant..., a rule added with nothing "
                "selected (Subject hello, Delete), OK: the new rule goes at the top of the list with sequence 2, and "
                "the two MSFT:MR rules below it are numbered on in fives, 7 and 12",
                [set_up, forward_bob, kim_moderates], rows_were("after", ROWS_AFTER_ADD),
                after=fa_list_then(edit_rule(fill(SUBJECT_BOX, "hello"), check_box(DELETE)))
                + [remember_public("after")]),
        posted_in_folder(mf_case(
            "R7E_Moderated_Post", "moderated on (Kim as moderator); then Compose, New Post in This Folder "
            "(Ctrl+Shift+S), subject \"from kim\", Post (Alt+S). Outlook makes the post in Discussions "
            "(RopCreateMessage, RopSetProperties, RopSaveChangesMessage; no RopSubmitMessage). It sets the actual "
            "and represented sender to Kim and the class IPM.Post, and doesn't set PR_ACTIVE_USER_ENTRYID "
            "(0x66520102), the property the moderator rules test", [set_up, forward_bob, standard, kim_moderates],
            checks(moderated("Bob Jones", ["Kim Ellis"]), post_is("from kim"))),
            [keys(CTRL, SHIFT_KEY, ord("S")), typed_text("from kim"), keys(ALT, ord("S"))]),
    ]


SHIFT_KEY = 0x10


def posted_in_folder(case: Case, steps: list) -> Case:
    """`case` (an mf_case) with `steps` taken after the property sheet's OK, in Discussions, before the Rules
    Wizard."""
    wizard = len(RULES_WIZARD)
    case.start = case.start[:-wizard] + steps + case.start[-wizard:]
    return case


def post_is(subject: str):
    """A check: Outlook 97 saved one post with this subject in Discussions, with PR_MESSAGE_CLASS "IPM.Post",
    PidTagSender* and PidTagSentRepresenting* Kim's address type, entry ID, display name and search key (EMSMDB32
    sends them in RopSetProperties, without the email address), and no PR_ACTIVE_USER_ENTRYID. The post is taken
    from the server's log of saved posts, as Outlook saved it. Whether it then stays in the folder is left out: the
    folder's moderator rules test PR_ACTIVE_USER_ENTRYID, which the post doesn't have, and a restriction on a
    property the message doesn't have has an undefined result (MS-OXCDATA 2.12.9.1)."""
    def check(emu, built: Built) -> List[str]:
        from . import exstore
        from .o97corpus_r6d import _server

        server = _server(emu)
        posts = [entry[2] for entry in server.log if entry and entry[0] == "post"
                 and entry[1] == _public(server).name and (entry[2].props.get(0x0070001E) == subject
                                                           or entry[2].props.get(0x0E1D001E) == subject)]
        if len(posts) != 1:
            return [f"{len(posts)} posts with {subject!r} saved in Discussions"]
        props = posts[0].props
        kim = server.sender(next(m for m in server.mailboxes if m.alias == "kim"))
        kim = {key: kim[key] for key in ("ADDRTYPE", "ENTRYID", "NAME", "SEARCH_KEY")}  # Outlook sends no address
        problems = []
        if props.get(0x001A001E) != "IPM.Post":
            problems.append(f"class {props.get(0x001A001E)!r}")
        for names in (exstore.SENDER, exstore.SENT_REPRESENTING):
            got = {key: props.get(names[key]) for key in kim}
            if got != kim:
                problems.append(f"{got} isn't Kim's {kim}")
        if PR_ACTIVE_USER_ENTRYID in props:
            problems.append("the post has PR_ACTIVE_USER_ENTRYID")
        return problems
    return check


ROWS_AFTER_ADD = [(2, FOLDER_PROVIDER, 0x11), (7, MODERATOR_PROVIDER, 1), (12, MODERATOR_PROVIDER, 1)]


def rows_were(key: str, rows: list):
    """A check: the rules remembered at `key`, as (sequence, provider, state), are `rows`."""
    def check(emu, built: Built) -> List[str]:
        seen = emu.state.get("r6d", {}).get(key)
        got = [(r.get(0x66760003), r.get(0x6681001E), r.get(0x66770003)) for r in (seen or {}).get("rules", [])]
        return [] if got == rows else [f"rows {got}, not {rows}"]
    return check


def nothing_saved_at(emu, key: str) -> List[str]:
    seen = emu.state.get("r6d", {}).get(key)
    return [] if seen is not None and not seen["rules"] and not seen["templates"] else [f"{key}: {seen}"]


def said(messages: list):
    def check(emu, built: Built) -> List[str]:
        return [] if built.messages == messages else [f"Outlook showed {built.messages}, not {messages}"]
    return check


# ----- the address book from Tools -----------------------------------------------------------------------------------

def _address_book_window(emu):
    """A step: the active window's title and whether it has a menu, kept in emu.state["r7e_book"]."""
    hwnd = user32.GetActiveWindow(emu)
    emu.state["r7e_book"] = (user32.windows(emu)[hwnd].text, bool(user32.GetMenu(emu, hwnd)))


def _book_was(emu, built: Built) -> List[str]:
    got = emu.state.get("r7e_book")
    return [] if got == (b"Address Book", True) else [f"the address book window was {got}"]


def _book_cases() -> List[Case]:
    return [Case("R7E_Address_Book_Menu", "Options", "Tools, Address Book: WMSUI32's address book window (its dialog "
                 "1006, whose template names menu 1500) opens with its menu, and Esc closes it",
                 [A], start=[keys(ALT), keys(ord("T")), keys(ord("B")), _address_book_window, keys(0x1B)]
                 + RULES_WIZARD, check=_book_was)]


def cases() -> List[Case]:
    return (_picker_cases() + _pdl_cases() + _advanced_cases() + _alert_cases() + _book_cases() + _other_cases()
            + _folder_cases() + _moderated_cases())
