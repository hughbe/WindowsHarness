"""Outlook 97's Rules Wizard uploading its rules to the Exchange server, run inside Outlook 97 on Windows Messaging's
own MAPI and the CD's Exchange client (EMSMDB32, EMSABP32) against exchange.py's server. These are the claims
test_ruleswiz.py first made with RULESWIZ.DLL on the MAPI stand-ins (mapi.py), run again on the real DLLs: what
reaches the server is what EMSMDB32 sends, read back from the ROPs (exstore.read_restriction / read_actions) and put
in the stand-ins' tuple form so the same expectations apply."""

import datetime
import struct

import pytest

from test_exchange import ALT, DOWN, ENTER, ESC, HOME, SPACE, _exchange, pytestmark  # noqa: F401 (skip marker)

TAB = 0x09
RWZ = "C:\\WINDOWS\\OUTLOOK.RWZ"
OK_AFTER_A_CHANGE = [HOME, (ALT, ord("W")), (ALT, ord("U")), ENTER]  # Move Down, Move Up, OK
EVERY_MESSAGE = "This rule will be applied to every message you receive. Is this correct?"


def standin(res):
    """A restriction as exstore reads it from the ROP buffer, in the tuple form of mapi.py's stand-in."""
    from windowsharness import exstore as x

    if res is None:
        return None
    rt = res["rt"]
    if rt in (x.RES_AND, x.RES_OR):
        return ("AND" if rt == x.RES_AND else "OR", [standin(r) for r in res["list"]])
    if rt == x.RES_NOT:
        return ("NOT", standin(res["res"]))
    if rt == x.RES_CONTENT:
        return ("CONTENT", res["fuzzy"], res["tag"], res["prop"][1])
    if rt == x.RES_PROPERTY:
        return ("PROPERTY", res["op"], res["tag"], res["prop"][1])
    if rt == x.RES_BITMASK:
        return ("BITMASK", res["op"], res["tag"], res["mask"])
    if rt == x.RES_EXIST:
        return ("EXIST", res["tag"])
    if rt == x.RES_SUB:
        return ("SUBRESTRICTION", res["tag"], standin(res["res"]))
    if rt == x.RES_COMMENT:
        return ("COMMENT", standin(res["res"]), [tuple(v) for v in res["values"]])
    return (rt, res)


OPS = {1: "OP_MOVE", 2: "OP_COPY", 3: "OP_REPLY", 4: "OP_OOF_REPLY", 5: "OP_DEFER_ACTION", 6: "OP_BOUNCE",
       7: "OP_FORWARD", 8: "OP_DELEGATE", 9: "OP_TAG", 10: "OP_DELETE", 11: "OP_MARK_AS_READ"}


def actions(rule):
    """The rule's actions as (count, [{"type", "flavor", "flags", "data"}]), as test_ruleswiz.py writes them."""
    from windowsharness import exstore

    decoded = rule[exstore.PR_RULE_ACTIONS].decoded
    return (len(decoded), [{"type": OPS[a["type"]], "flavor": a["flavor"], "flags": a["flags"], "data": a["data"]}
                           for a in decoded])


def condition(rule):
    from windowsharness import exstore

    return standin(rule[exstore.PR_RULE_CONDITION].decoded)


def rule_fields(rwz, bodies):
    """(Enabled, RunError, ServerRule) of each rule in a G1 rules file, found by each G0 rule body's name."""
    out, at = [], 38
    for body in bodies:
        name = body[: 1 + body[0]]
        at = rwz.index(name, at) + len(name)
        out.append(struct.unpack_from("<III", rwz, at))
    return out


def upload(rwz, keys=OK_AFTER_A_CHANGE, before=None, others=(), pst=False, messages=None):
    """Outlook 97 on Exchange with `rwz` as its rules file; `before(server, inbox)` changes the server first; the
    Rules Wizard opened and `keys`. Returns the Inbox's server rules, the rules file and Outlook's messages."""
    from windowsharness import exstore, outlook97

    emu, server = _exchange(rules=rwz, others=others, pst=pst)
    inbox = server.store(server.mailboxes[0]).special[exstore.SPECIAL.index("Inbox")]
    if before:
        before(server, inbox)
    steps = outlook97.drive(emu, [ALT, ord("T"), ord("Z")] + list(keys))
    assert outlook97.start(emu).kind == "idle" and not steps
    if messages is not None:
        assert emu.messages == messages
    return inbox.rules, bytes(emu.files[RWZ]), emu.messages, server


def saved_at(rwz):
    """The rules file's footer Timestamp, as the 8 bytes of its OLE date."""
    return rwz[-12:-4]


def version_1(rule, rwz):
    """Provider data version 1, 0, and the time of the save: 0x18 bytes, nothing for Outlook to finish."""
    from windowsharness import exstore

    data = rule[exstore.PR_RULE_PROVIDER_DATA]
    return len(data) == 0x18 and data[:8] == struct.pack("<II", 1, 0) and data[8:16] == saved_at(rwz) \
        and data[16:] == bytes(8)


def _params(test):
    """The argument values of a test_ruleswiz.py test's parametrize mark."""
    return test.pytestmark[0].args[1]


# ----- the server form of each element ----------------------------------------------------------------------------

def _dated():
    from test_ruleswiz import sample

    g0 = sample("ReceivedInSpecificDateSpan")
    p = g0.find(struct.pack("<III", 0xE1, 1, 0)) + 12
    return g0[:p] + struct.pack("<IIdIId", 1, 0, 44232.0, 1, 0, 44235.0) + g0[p + 32:]  # 2021-02-05, 2021-02-08


def _batch():
    """The rules of test_ruleswiz.py's server-form tests, in one rules file: (label, G0 body) in order."""
    from test_ruleswiz import sample, test_server_form

    bodies = [(name, sample(name)[2:]) for name, _ in _params(test_server_form)]
    bodies += [("From", sample("From")[2:]), ("SentTo", sample("SentTo")[2:]), ("Flagged", sample("Flagged")[2:]),
               ("DateSpan", _dated()[2:]),
               ("Exception", sample("SubjectContains").replace(struct.pack("<III", 0xCD, 1, 0),
                                                               struct.pack("<III", 0x1F9, 1, 0))[2:]),
               ("WithSelectedPropertiesOfDocumentsOrForms", sample("WithSelectedPropertiesOfDocumentsOrForms")[2:]),
               ("MarkAsSensitivity", sample("MarkAsSensitivity")[2:]),
               ("Hidden0x0140", sample("ClearFlag").replace(struct.pack("<II", 0x132, 0),
                                                            struct.pack("<II", 0x140, 0))[2:]),
               ("AssignToCategory", sample("AssignToCategory")[2:]), ("Delete", sample("Delete")[2:]),
               ("Forward", sample("Forward")[2:])]
    return bodies


_BATCH = []


def _uploaded_batch():
    """_batch()'s rules uploaded by OK after a change (made once): {label: server rule}, the rules file, messages."""
    from windowsharness import exstore
    from windowsharness.ruleswiz import profile_stream
    from test_ruleswiz import PROMPT_OFF, rule_set

    if not _BATCH:
        bodies = _batch()
        rules, rwz, messages, server = upload(profile_stream(rule_set(*(b for _, b in bodies)), header=PROMPT_OFF))
        by_sequence = {rule[exstore.PR_RULE_SEQUENCE]: rule for rule in rules}
        _BATCH.append(({label: by_sequence.get(i) for i, (label, _) in enumerate(bodies)}, rwz, messages, bodies,
                       server))
    return _BATCH[0]


@pytest.mark.timeout(900)
def test_every_rule_of_the_batch_is_uploaded_in_order_and_recorded():
    """Every rule is on, for arriving mail, and is uploaded: PR_RULE_SEQUENCE numbers them from 0 in file order,
    each named as in the file, provider RuleOrganizer, level 0; ServerRule is 1 in the saved file."""
    from windowsharness import exstore

    rows, rwz, messages, bodies, _ = _uploaded_batch()
    assert messages == []
    assert all(rows[label] is not None for label, _ in bodies), [label for label, _ in bodies if rows[label] is None]
    for label, body in bodies:
        rule = rows[label]
        assert rule[exstore.PR_RULE_PROVIDER] == "RuleOrganizer" and rule[exstore.PR_RULE_LEVEL] == 0
        assert rule[exstore.PR_RULE_NAME].encode("cp1252") == body[1:1 + body[0]].split(b"\t")[0]
    assert [f[2] for f in rule_fields(rwz, [b for _, b in bodies])] == [1] * len(bodies)


@pytest.mark.timeout(900)
@pytest.mark.parametrize("name, expected", _params(__import__("test_ruleswiz").test_server_form))
def test_server_form(name, expected):
    rows, *_ = _uploaded_batch()
    assert condition(rows[name]) == expected


@pytest.mark.timeout(900)
@pytest.mark.parametrize("name, wrap", _params(__import__("test_ruleswiz").test_people_server_form))
def test_people_server_form_of_a_one_off_address(name, wrap):
    """The sample's address is a one-off entry ID, which MAPI opens: the test of its search key inside a RES_COMMENT
    carrying the address as the address book gives it (a count of 1, the entry ID, the display name and
    PR_DISPLAY_TYPE)."""
    from windowsharness.mapisys import MAPI_ONE_OFF_UID, parse_one_off
    from test_ruleswiz import sample

    g0 = sample(name)
    at = g0.find(MAPI_ONE_OFF_UID) - 4
    display, addrtype, address, _ = parse_one_off(g0[at:])
    entry_id = g0[at:at + 24 + sum(len(t) + 1 for t in (display, addrtype, address))]
    key = f"{addrtype}:{address}".upper().encode() + b"\0"
    tested = 0x0C1D0102 if name == "From" else 0x300B0102
    # Windows Messaging's MAPI opens the one-off and gives back its own PR_ENTRYID for it, with the flags 0x1000
    # where the file's has 0 (and PR_SEND_RICH_INFO true): the RES_COMMENT carries that entry ID.
    entry_id = entry_id[:22] + struct.pack("<H", 0x1000) + entry_id[24:]
    rows, *_ = _uploaded_batch()
    assert condition(rows[name]) == wrap(("COMMENT", ("PROPERTY", 4, tested, key),
                                          [(0x60000003, 1), (0x00010102, entry_id), (0x0001001E, display),
                                           (0x39000003, 0)]))


@pytest.mark.timeout(900)
def test_flagged_server_form():
    """PR_FLAG_STATUS 2 and the flag text, PidLidFlagRequest, a named property EMSMDB32 maps to an ID."""
    rows, *_ = _uploaded_batch()
    kind, (status, text) = condition(rows["Flagged"])
    assert kind == "AND" and status == ("PROPERTY", 4, 0x10900003, 2)
    assert text[:2] == ("PROPERTY", 4) and text[2] >> 16 >= 0x8000 and text[3] == "Do not Forward"


@pytest.mark.timeout(900)
def test_date_span_server_form():
    """After the end of the After day, and before the start of the Before day (the emulator's clock is UTC)."""
    rows, *_ = _uploaded_batch()
    kind, (after, before) = condition(rows["DateSpan"])
    when = lambda ft: datetime.datetime(1601, 1, 1) + datetime.timedelta(microseconds=ft // 10)
    assert kind == "AND"
    assert after[:3] == ("PROPERTY", 2, 0x0E060040) and when(after[3]) == datetime.datetime(2021, 2, 5, 23, 59, 59)
    assert before[:3] == ("PROPERTY", 0, 0x0E060040) and when(before[3]) == datetime.datetime(2021, 2, 8)


@pytest.mark.timeout(900)
def test_exception_server_form():
    from test_ruleswiz import SUBJECT

    rows, *_ = _uploaded_batch()
    assert condition(rows["Exception"]) == ("NOT", ("CONTENT", 0x10001, SUBJECT, "word"))


@pytest.mark.timeout(900)
def test_client_only_elements_are_handed_back_with_the_whole_rule():
    """Document properties (0x00DF), "mark it as sensitivity" (0x0138), a category condition or action, and words in
    the recipient's address: every message (PR_MESSAGE_CLASS exists, or the restriction of the rule's other
    conditions), one OP_DEFER_ACTION "1", and provider data version 2 with the rule as in an export and 8 zero
    bytes."""
    from windowsharness import exstore
    from test_ruleswiz import CLASS, DEFER_TO_CLIENT, one_rule

    rows, rwz, *_ = _uploaded_batch()
    for name in ("WithSelectedPropertiesOfDocumentsOrForms", "MarkAsSensitivity", "AssignToCategory",
                 "AssignedToCategory", "RecipientAddressContains", "SubjectContains"):
        rule = rows[name]
        assert actions(rule) == DEFER_TO_CLIENT, name
        data = rule[exstore.PR_RULE_PROVIDER_DATA]
        assert data[:8] == struct.pack("<II", 2, 0) and data[8:16] == saved_at(rwz)
        assert data[16:-8] == one_rule(name) and data[-8:] == bytes(8)
    for name in ("WithSelectedPropertiesOfDocumentsOrForms", "MarkAsSensitivity"):
        assert condition(rows[name]) == ("EXIST", CLASS)


@pytest.mark.timeout(900)
def test_hidden_action_0x0140_is_a_deferred_action_of_its_own():
    from windowsharness import exstore

    rows, rwz, *_ = _uploaded_batch()
    rule = rows["Hidden0x0140"]
    assert actions(rule) == (1, [{"type": "OP_DEFER_ACTION", "flavor": 0, "flags": 0, "data": b"0"}])
    assert version_1(rule, rwz)


@pytest.mark.timeout(900)
def test_delete_is_a_move_to_deleted_items_that_ends_the_rules():
    from windowsharness import exstore
    from test_ruleswiz import CLASS

    rows, rwz, *_, server = _uploaded_batch()
    rule = rows["Delete"]
    assert rule[exstore.PR_RULE_STATE] == 0x11 and condition(rule) == ("EXIST", CLASS)
    (action,) = rule[exstore.PR_RULE_ACTIONS].decoded
    deleted = server.store(server.mailboxes[0]).special[exstore.SPECIAL.index("Deleted Items")]
    assert action["type"] == exstore.OP_MOVE and action["in_this_store"] == 1 and action["folder"] == deleted.fid
    assert version_1(rule, rwz)


@pytest.mark.timeout(900)
def test_forward_is_an_op_forward():
    from windowsharness import exstore

    rows, rwz, *_ = _uploaded_batch()
    (action,) = rows["Forward"][exstore.PR_RULE_ACTIONS].decoded
    assert action["type"] == exstore.OP_FORWARD
    assert version_1(rows["Forward"], rwz)


@pytest.mark.timeout(900)
def test_the_exceptions_sample_uploads_22_rules():
    """Every exception is RES_NOT around its condition's form, except the size range's, which negates a strict
    range."""
    from windowsharness.ruleswiz import profile_stream
    from test_ruleswiz import CLASS, PROMPT_OFF, SUBJECT, sample

    rules, *_ = upload(profile_stream(sample("Exceptions"), header=PROMPT_OFF))
    rows = {r[0x6682001E]: condition(r) for r in rules}
    assert len(rows) == 22
    assert rows["except 0x01F9"] == ("NOT", ("CONTENT", 0x10001, SUBJECT, "word"))
    assert rows["except 0x0203"] == ("EXIST", CLASS)
    assert rows["except 0x020C"] == ("NOT", ("AND", [("PROPERTY", 2, 0x0E080003, 10240),
                                                      ("PROPERTY", 0, 0x0E080003, 20480)]))


# ----- which rules are uploaded -----------------------------------------------------------------------------------

@pytest.mark.timeout(900)
def test_event_flags_and_upload():
    """A rule isn't uploaded only when its 0x0190 flags have 0x4 without 0x1; the others are numbered in order."""
    from windowsharness import exstore
    from windowsharness.ruleswiz import profile_stream
    from test_ruleswiz import PROMPT_OFF, event_flags, rule_set, sample

    flags = (1, 4, 5, 8, 9, 0xC, 0, 2, 0xFFFFFFFF)
    bodies = [event_flags(sample("Delete"), f)[2:] for f in flags]
    rules, rwz, messages, _ = upload(profile_stream(rule_set(*bodies), header=PROMPT_OFF))
    uploaded = [f for f in flags if not (f & 4 and not f & 1)]
    assert [r[exstore.PR_RULE_SEQUENCE] for r in rules] == list(range(len(uploaded)))
    assert [f[2] for f in rule_fields(rwz, bodies)] == [int(not (f & 4 and not f & 1)) for f in flags]


@pytest.mark.timeout(900)
def test_what_is_not_uploaded():
    """Disabled rules, and rules for sent messages, aren't uploaded; the others are numbered in order."""
    from windowsharness import exstore
    from windowsharness.ruleswiz import profile_stream
    from test_ruleswiz import PROMPT_OFF, one_rule, rule_set

    n = one_rule("Importance")[0]
    disabled = one_rule("Importance")[: 1 + n] + struct.pack("<I", 0) + one_rule("Importance")[1 + n + 4:]
    bodies = [one_rule("SubjectContains"), disabled, one_rule("NotifyRead"), one_rule("Delete")]
    rules, rwz, messages, _ = upload(profile_stream(rule_set(*bodies), header=PROMPT_OFF))
    assert [(r[exstore.PR_RULE_SEQUENCE], r[exstore.PR_RULE_NAME]) for r in rules] == [(0, "word"), (1, "delete it")]
    assert [f[2] for f in rule_fields(rwz, bodies)] == [1, 0, 0, 1]


@pytest.mark.timeout(900)
def test_for_each_message_adds_nothing_to_the_server_condition():
    """0x0064 with ItemTypes 0, 1 or 2, and "with word in the subject": the same restriction each time."""
    from windowsharness.ruleswiz import profile_stream
    from test_ruleswiz import PROMPT_OFF, SUBJECT, item_types, rule_set, sample

    bodies = [item_types(sample("SubjectContains"), v)[2:] for v in (0, 1, 2)]
    rules, *_ = upload(profile_stream(rule_set(*bodies), header=PROMPT_OFF))
    assert [condition(r) for r in rules] == [("CONTENT", 0x10001, SUBJECT, "word")] * 3


# ----- people picked in the address book --------------------------------------------------------------------------

LEE = ("lee", "Lee Park", "lee@example.com")
PEOPLE_BUTTON = {0xCB: (ALT, ord("F")), 0xCC: (ALT, ord("O"))}  # From ->, To ->


def _look(seen, key):
    from windowsharness import user32

    def step(emu):
        ws = user32.windows(emu)
        dialog = ws[user32.GetActiveWindow(emu)]
        seen[key] = (dialog.text, [(ws[c].menu, ws[c].text) for c in dialog.children if ws[c].text])
    return step


def _people_rule(element, name, between=()):
    """Steps: a new rule for arriving mail, `element` (0xCB from, 0xCC sent to) with `name` typed in the address
    book and added, then `between`, "delete it", and Finish and OK."""
    from windowsharness import outlook97
    from test_realmapi import _typed

    N = ord("N")
    return [(ALT, N), (ALT, ord("T")), HOME, DOWN, (ALT, N), outlook97.tick(element), outlook97.click_value(1),
            _typed(name), PEOPLE_BUTTON[element], ENTER, *between, (ALT, N), outlook97.tick(0x12D), (ALT, N),
            (ALT, N), ENTER, ENTER]


@pytest.mark.timeout(900)
@pytest.mark.parametrize("element", [0xCB, 0xCC])
@pytest.mark.parametrize("dist_list", [False, True])
def test_exchange_people_server_form(element, dist_list):
    """An Exchange mail user (Lee) or distribution list (Team, whose member is Lee) picked in the address book
    (EMSABP32): the test of the search key in the RES_COMMENT that carries the address; for a list in "from", a
    RES_OR with PR_SENDER_ENTRYID RELOP_MEMBER_OF_DL the list's entry ID."""
    from windowsharness import exchange
    from windowsharness.ruleswiz import profile_stream
    from test_ruleswiz import PROMPT_OFF

    def before(server, inbox):
        if dist_list:
            lee = next(m for m in server.mailboxes if m.alias == "lee")
            server.directory.add_distribution_list("team", "Team", [lee])

    rules, rwz, messages, server = upload(profile_stream(b"\0\0", header=PROMPT_OFF),
                                          _people_rule(element, "Team" if dist_list else "Lee"), before, (LEE,))
    (rule,) = rules
    entry = next(e for e in server.directory.entries
                 if e.props.get(exchange.PR_DISPLAY_NAME) == ("Team" if dist_list else "Lee Park"))
    got = condition(rule)
    comment = got if element == 0xCB else got[2]
    if element == 0xCC:
        assert got[:2] == ("SUBRESTRICTION", 0x0E12000D)
    assert comment[0] == "COMMENT"
    values = dict(comment[2])
    entry_id = values[0x00010102]
    assert values[0x60000003] == 1 and values[0x0001001E] == ("Team" if dist_list else "Lee Park")
    assert values[0x39000003] == int(dist_list)
    assert entry.dn.encode() in entry_id
    tested = 0x0C1D0102 if element == 0xCB else 0x300B0102
    person = ("PROPERTY", 4, tested, b"EX:" + entry.dn.upper().encode() + b"\0")
    if element == 0xCB and dist_list:
        assert comment[1] == ("OR", [("PROPERTY", 100, 0x0C190102, entry_id), person])
    else:
        assert comment[1] == person


@pytest.mark.timeout(900)
def test_people_the_address_book_cannot_open_are_uploaded_by_name():
    """The From and SentTo samples with their one-off entry ID's provider UID changed to one no address book in
    the profile has, so MAPI can't open it: the test is of the display name (PR_SENDER_NAME, or a recipient's
    PR_DISPLAY_NAME), substring, ignoring case, loose."""
    from windowsharness.mapisys import MAPI_ONE_OFF_UID
    from windowsharness.ruleswiz import profile_stream
    from test_ruleswiz import PROMPT_OFF, rule_set, sample

    unknown = bytes(range(0x10, 0x20))
    bodies = [sample(n).replace(MAPI_ONE_OFF_UID, unknown)[2:] for n in ("From", "SentTo")]
    rules, rwz, messages, _ = upload(profile_stream(rule_set(*bodies), header=PROMPT_OFF))
    assert [condition(r) for r in rules] == [("CONTENT", 0x50001, 0x0C1A001E, "Display"),
                                             ("SUBRESTRICTION", 0x0E12000D, ("CONTENT", 0x50001, 0x3001001E, "Display"))]


@pytest.mark.timeout(900)
@pytest.mark.parametrize("element", [0xCB, 0xCC])
def test_an_exchange_entry_gone_from_the_directory_still_opens(element):
    """Lee picked in the address book, then deleted from the directory before the rule is uploaded. The server
    gives Lee's DN the Minimal Entry ID 0 (NspiDNToMId, MS-OXNSPI 3.1.4.1.13), but EMSABP32 opens the entry ID all
    the same, as an object whose PR_DISPLAY_NAME and PR_SEARCH_KEY are the DN as the entry ID has it. So the rule
    is uploaded as for an entry it opened: the RES_COMMENT, with the rule's own display name, around a test of that
    search key."""
    from windowsharness import exchange
    from windowsharness.ruleswiz import profile_stream
    from test_ruleswiz import PROMPT_OFF

    seen = {}

    def gone(emu):
        server = seen["server"]
        lee = next(e for e in server.directory.entries if e.props.get(exchange.PR_DISPLAY_NAME) == "Lee Park")
        server.directory.entries.remove(lee)  # deleted from the directory: no longer listed, nor found by DN
        server.directory.objects.remove(lee)

    def before(server, inbox):
        seen["server"] = server

    rules, rwz, messages, server = upload(profile_stream(b"\0\0", header=PROMPT_OFF),
                                          _people_rule(element, "Lee", [gone]), before, (LEE,))
    (rule,) = rules
    dn = b"/o=Example/ou=Site/cn=Recipients/cn=lee\0"
    got = condition(rule)
    comment = got if element == 0xCB else got[2]
    assert comment[0] == "COMMENT" and dict(comment[2])[0x0001001E] == "Lee Park"
    assert comment[1] == ("PROPERTY", 4, 0x0C1D0102 if element == 0xCB else 0x300B0102, dn)


# ----- server actions ---------------------------------------------------------------------------------------------

def _folder_rule(element, seen):
    """Steps: a new rule for every arriving message with `element` (0x012C move, 0x0139 copy) to a folder made in
    the folder chooser with New... (Projects, under the Inbox), Finish and OK."""
    from windowsharness import outlook97, treeview, user32
    from test_realmapi import _typed

    def answer(emu):
        from windowsharness import outlook97

        # The Office Assistant's balloon, its heading the question
        seen["asked"] = outlook97.balloon_text(emu, user32.GetActiveWindow(emu))[0].encode("cp1252")
        user32.press(emu, ENTER)

    def chooser(emu):
        tree = user32.windows(emu)[user32.GetFocus(emu)]
        seen["chosen"] = treeview.text_of(emu, tree, treeview._tree(emu, tree)["caret"])
        user32.press(emu, ENTER)

    N = ord("N")
    return [(ALT, N), (ALT, ord("T")), HOME, DOWN, (ALT, N), (ALT, N), outlook97.tick(element), TAB, ENTER,
            (ALT, N), _typed("Projects"), ENTER, answer, outlook97.selected_in_tree(b"Projects"), chooser, (ALT, N),
            (ALT, N), ENTER, ENTER]


@pytest.mark.timeout(900)
@pytest.mark.parametrize("element, op", [(0x012C, "OP_MOVE"), (0x0139, "OP_COPY")])
def test_move_and_copy_go_to_the_folder_picked_in_the_chooser(element, op):
    """The rule's action is OP_MOVE or OP_COPY with FolderInThisStore 1, the mailbox's store entry ID (EMSMDB.DLL's
    wrapped entry ID, ending in the mailbox's DN), and the folder as a 21-byte ServerEid with the folder's ID, as
    EMSMDB32 sends a folder in the mailbox the rules are in."""
    from windowsharness import exstore
    from windowsharness.ruleswiz import profile_stream
    from test_ruleswiz import PROMPT_OFF

    seen = {}
    rules, rwz, messages, server = upload(profile_stream(b"\0\0", header=PROMPT_OFF), _folder_rule(element, seen),
                                          messages=[EVERY_MESSAGE])
    assert seen == {"asked": b"Add shortcut to Outlook Bar?", "chosen": b"Projects"}
    store = server.store(server.mailboxes[0])
    (projects,) = [f for f in store.folders.values() if f.name == "Projects"]
    (rule,) = rules
    (action,) = rule[exstore.PR_RULE_ACTIONS].decoded
    assert OPS[action["type"]] == op and rule[exstore.PR_RULE_STATE] == 1
    assert action["in_this_store"] == 1 and action["folder"] == projects.fid and len(action["folder_eid"]) == 21
    assert b"EMSMDB.DLL\0" in action["store_eid"] and action["store_eid"].endswith(b"/cn=kim\0")
    assert version_1(rule, rwz)


@pytest.mark.timeout(900)
def test_forward_sends_the_parameter_s_recipients_as_the_address_book_gives_them():
    """OP_FORWARD's data (MS-OXORULE 2.2.5.1.2.2) is the sample's one recipient with eleven properties: those of the
    one-off as MAPI opens it (its entry ID with the flags 0x1000, PR_TRANSMITABLE_DISPLAY_NAME in quotes,
    PR_SEND_RICH_INFO, PR_SEND_INTERNET_ENCODING), then PR_RECIPIENT_TYPE (MAPI_TO) and PR_SEARCH_KEY."""
    from windowsharness import exstore
    from windowsharness.mapisys import MAPI_ONE_OFF_UID

    rows, *_ = _uploaded_batch()
    (action,) = rows["Forward"][exstore.PR_RULE_ACTIONS].decoded
    assert (action["flavor"], action["flags"]) == (0, 0)
    r = exstore.In(action["data"])
    assert r.u16() == 1
    r.u8()  # Reserved
    props = [r.tagged() for _ in range(r.u16())]
    entry_id = b"\0" * 4 + MAPI_ONE_OFF_UID + struct.pack("<HH", 0, 0x1000) + b"Display\0SMTP\0email@gmail.com\0"
    assert props == [(0x0FFF0102, entry_id), (0x3001001E, "Display"), (0x0FFE0003, 6), (0x39000003, 0),
                     (0x3A20001E, "'Display'"), (0x3003001E, "email@gmail.com"), (0x3002001E, "SMTP"),
                     (0x3A40000B, True), (0x3A710003, 0), (0x0C150003, 1), (0x300B0102, b"SMTP:EMAIL@GMAIL.COM\0")]


# ----- when, and to which rules, Outlook 97 uploads ---------------------------------------------------------------

def header_of(rwz):
    """The eight header fields of a G1 rules file."""
    return struct.unpack_from("<8I", rwz, 4)


@pytest.mark.timeout(900)
def test_only_its_own_server_rules_are_replaced():
    """Server rules whose provider is RuleOrganizer, ignoring case, are removed; RuleOrganizer2's stays."""
    from windowsharness import exstore
    from windowsharness.ruleswiz import profile_stream
    from test_ruleswiz import PROMPT_OFF, one_rule, rule_set

    template = _uploaded_batch()[0]["Delete"]

    def before(server, inbox):
        store = server.store(server.mailboxes[0])
        store.add_rules(inbox, [{**template, exstore.PR_RULE_PROVIDER: "ruleorganizer", exstore.PR_RULE_NAME: "old"},
                                {**template, exstore.PR_RULE_PROVIDER: "RuleOrganizer2",
                                 exstore.PR_RULE_NAME: "other"}])

    rules, *_ = upload(profile_stream(rule_set(one_rule("SubjectContains"), one_rule("Delete")), header=PROMPT_OFF),
                       before=before)
    assert [(r[exstore.PR_RULE_PROVIDER], r[exstore.PR_RULE_NAME]) for r in rules] == [
        ("RuleOrganizer2", "other"), ("RuleOrganizer", "word"), ("RuleOrganizer", "delete it")]


def _two():
    """Two "delete it" rules: Move Down and Move Up on the first is a change."""
    from test_ruleswiz import one_rule

    return [one_rule("Delete"), one_rule("Delete")]


@pytest.mark.timeout(900)
@pytest.mark.parametrize("mode, keys, uploads, saved", [
    (2, "change, OK", 2, True),  # updates automatic: upload, then save
    (1, "change, OK", 0, True),  # Manually: save only
    (0, "change, OK", 0, True),  # not set: save only
    (2, "OK", 0, False),  # nothing changed: neither
    (2, "change, Cancel", 0, False),  # Cancel: neither
])
def test_when_the_window_uploads(mode, keys, uploads, saved):
    from windowsharness.ruleswiz import profile_stream
    from test_ruleswiz import rule_set

    rwz = profile_stream(rule_set(*_two()), header=(0, 0, 0, 0, 0, mode, 0, 1))
    steps = {"change, OK": OK_AFTER_A_CHANGE, "OK": [ENTER],
             "change, Cancel": OK_AFTER_A_CHANGE[:-1] + [ESC]}[keys]
    rules, after, messages, _ = upload(rwz, steps)
    assert len(rules) == uploads and messages == []
    assert (after != rwz) == saved
    if saved:
        assert [f[2] for f in rule_fields(after, _two())] == [int(bool(uploads))] * 2


@pytest.mark.timeout(900)
@pytest.mark.parametrize("out_of_date, mode, uploads", [(1, 2, 1), (1, 1, 0), (0, 2, 0)])
def test_opening_the_window_updates_an_out_of_date_server(out_of_date, mode, uploads):
    """ServerRulesOutOfDate is read when the Rules Wizard window opens: set, with updates automatic, the window
    uploads at once (closed with Cancel)."""
    from windowsharness.ruleswiz import profile_stream
    from test_ruleswiz import sample

    rules, *_ = upload(profile_stream(sample("Delete"), header=(0, 0, 0, 0, out_of_date, mode, 0, 1)), [ESC])
    assert len(rules) == uploads


@pytest.mark.timeout(900)
def test_an_update_that_reaches_the_mailbox_clears_server_rules_out_of_date():
    """ServerRulesOutOfDate set, updates automatic: the window uploads when it opens, and the file saved by OK
    after a change has it cleared."""
    from windowsharness.ruleswiz import profile_stream
    from test_ruleswiz import sample

    from test_ruleswiz import rule_set

    rules, rwz, *_ = upload(profile_stream(rule_set(*_two()), header=(0, 0, 0, 0, 1, 2, 0, 1)))
    # Opening uploads both; OK uploads them again, and removes only the first old one (Outlook bugs §14)
    assert len(rules) == 3 and header_of(rwz)[4] == 0


@pytest.mark.timeout(900)
def test_a_rule_the_server_refuses_is_turned_off_unless_handed_back():
    """The server allows no rules (MS-OXORULE 3.2.5.2's limit, ecNotEnoughMemory): a rule the server would have run
    by itself is turned off, rules handed back to Outlook stay on, none is marked as uploaded; then a message.
    ServerRulesOutOfDate is cleared all the same."""
    from windowsharness.ruleswiz import profile_stream
    from test_ruleswiz import PROMPT_OFF, one_rule, rule_set

    def before(server, inbox):
        server.rules_size_limit = 0

    bodies = [one_rule("Delete"), one_rule("AssignToCategory"), one_rule("SubjectContains")]
    rules, rwz, messages, _ = upload(profile_stream(rule_set(*bodies), header=(0, 0, 0, 0, 1, 2, 0, 1)),
                                     before=before)
    assert rules == []
    assert rule_fields(rwz, bodies) == [(0, 0, 0), (1, 0, 0), (1, 0, 0)]
    # once when the window opens (ServerRulesOutOfDate set), once on OK
    assert messages == ["There is not enough space on the Microsoft Exchange Server to store all of your "
                        "rules. The rules that failed to upload have been deactivated."] * 2
    assert header_of(rwz)[4] == 0


@pytest.mark.timeout(900)
def test_without_an_exchange_mailbox_nothing_is_uploaded_and_the_server_is_marked_out_of_date():
    """Personal Folders and Internet Mail only: OK after a change saves the rules, with ServerRule 0 and
    ServerRulesOutOfDate set."""
    from windowsharness import outlook97
    from test_realmapi import _with_rules
    from test_ruleswiz import rule_set

    emu, _ = _with_rules(None, g0=rule_set(*_two()))
    steps = outlook97.drive(emu, [ALT, ord("T"), ord("Z")] + OK_AFTER_A_CHANGE)
    assert outlook97.start(emu).kind == "idle" and not steps and emu.messages == []
    rwz = bytes(emu.files[RWZ])
    assert header_of(rwz)[4] == 1 and rule_fields(rwz, _two()) == [(1, 0, 0)] * 2


@pytest.mark.timeout(900)
@pytest.mark.parametrize("exchange", [True, False])
def test_a_rules_file_it_refuses_takes_its_rules_off_the_server(exchange):
    """A rules file Outlook 97 can't read ("has a bad format", when Outlook starts): it updates the Exchange
    mailbox with no rules, so its own server rules go and the others stay. Without an Exchange mailbox only the
    message."""
    from windowsharness import exstore, outlook97
    from windowsharness.ruleswiz import profile_stream
    from test_realmapi import _with_rules
    from test_ruleswiz import BAD_FORMAT, put, subject_contains

    g0, _, _, first, _ = subject_contains()
    bad = profile_stream(put(g0, first, "<I", 0x7777))
    if exchange:
        emu, server = _exchange(rules=bad)
        template = _uploaded_batch()[0]["Delete"]
        store = server.store(server.mailboxes[0])
        inbox = store.special[exstore.SPECIAL.index("Inbox")]
        store.add_rules(inbox, [{**template, exstore.PR_RULE_NAME: "old"},
                                {**template, exstore.PR_RULE_PROVIDER: "MSFT:MR", exstore.PR_RULE_NAME: "other"}])
    else:
        emu, _ = _with_rules(None, g0=put(g0, first, "<I", 0x7777))
    steps = outlook97.drive(emu, [])
    assert outlook97.start(emu).kind == "idle" and not steps
    assert emu.messages == [BAD_FORMAT]
    if exchange:
        assert [r[exstore.PR_RULE_NAME] for r in inbox.rules] == ["other"]


@pytest.mark.timeout(900)
def test_the_first_upload_goes_to_the_mailbox_and_gives_the_profile_a_guid():
    """Personal Folders the default store, the Exchange mailbox second: the rules go to the mailbox. The rules'
    profile section had no profile GUID; after the upload it has one (0x60020048, 16 bytes) and "show rules for all
    profiles" (0x6001000B) true."""
    from windowsharness import exstore, outlook97
    from windowsharness.ruleswiz import profile_stream
    from test_exchange import _section
    from test_realmapi import RULES_SECTION
    from test_ruleswiz import PROMPT_OFF, rule_set

    emu, server = _exchange(rules=profile_stream(rule_set(*_two()), header=PROMPT_OFF), pst=True)
    inbox = server.store(server.mailboxes[0]).special[exstore.SPECIAL.index("Inbox")]
    assert 0x00486002 not in _section(emu, RULES_SECTION.hex())  # the registry names a value type first
    steps = outlook97.drive(emu, [ALT, ord("T"), ord("Z")] + OK_AFTER_A_CHANGE)
    assert outlook97.start(emu).kind == "idle" and not steps and emu.messages == []
    assert len(inbox.rules) == 2
    section = _section(emu, RULES_SECTION.hex())
    assert len(section[0x00486002]) == 16 and section[0x000B6001] == b"\x01\x00"


def _rules_now(counts, inbox_of):
    """A step: record how many rules the Inbox has on the server now."""
    return lambda emu: counts.append(len(inbox_of()))


@pytest.mark.timeout(900)
@pytest.mark.parametrize("keys, expected", [
    ("Automatically", [0, 0, 2]),  # no upload until the window opens again
    ("Update Now", [2, 2, 2]),  # uploads there and then
    ("OK", [0, 0, 0]),
])
def test_the_options_dialog(keys, expected):
    """Updates set to Manually; the Rules Wizard window's Options...: Update Now uploads there and then, before the
    dialog's OK. "Automatically" clicked and OK doesn't upload; nor does the window's Cancel. But OK in the Options
    dialog sets ServerRulesOutOfDate, so with updates now automatic the window uploads when it next opens."""
    from windowsharness import exstore, outlook97
    from windowsharness.ruleswiz import profile_stream
    from test_ruleswiz import rule_set

    emu, server = _exchange(rules=profile_stream(rule_set(*_two()), header=(0, 0, 0, 0, 0, 1, 0, 1)))
    inbox = server.store(server.mailboxes[0]).special[exstore.SPECIAL.index("Inbox")]
    counts = []
    now = _rules_now(counts, lambda: inbox.rules)
    press = {"Automatically": [(ALT, ord("A"))], "Update Now": [(ALT, ord("U"))], "OK": []}[keys]
    steps = outlook97.drive(emu, [ALT, ord("T"), ord("Z"), (ALT, ord("O")), *press, now, ENTER, ESC, now,
                                  ALT, ord("T"), ord("Z"), now, ESC])
    assert outlook97.start(emu).kind == "idle" and not steps and emu.messages == []
    assert counts == expected


@pytest.mark.timeout(900)
def test_ok_in_the_options_dialog_sets_server_rules_out_of_date():
    from windowsharness import outlook97
    from windowsharness.ruleswiz import profile_stream
    from test_ruleswiz import rule_set

    emu, server = _exchange(rules=profile_stream(rule_set(*_two()), header=(0, 0, 0, 0, 0, 1, 0, 1)))
    steps = outlook97.drive(emu, [ALT, ord("T"), ord("Z"), (ALT, ord("O")), ENTER] + OK_AFTER_A_CHANGE)
    assert outlook97.start(emu).kind == "idle" and not steps and emu.messages == []
    assert header_of(bytes(emu.files[RWZ]))[4:6] == (1, 1)


TOO_MANY = ("There is not enough space on the Microsoft Exchange Server to store your rules. To store more rules, "
            "unload the Rules Wizard and delete any inactive rules with the Inbox Assistant. Re-enable the Rules "
            "Wizard and activate the rules you wish to keep. The new rules will be added provided there is enough "
            "space on the server.  For more information about deleting inactive rules, see Outlook Help.")  # its closing line break isn't drawn


@pytest.mark.timeout(900)
@pytest.mark.parametrize("refused", [False, True])
def test_create_rule_uploads_its_rule(refused):
    """A message in the Inbox opened, Tools, Create Rule: "with Hello in the subject" and "delete it", Finish.
    Updates are automatic in a new profile, so the rule goes to the server at once, and the saved file has its
    ServerRule 1. When the server refuses it, the longer message, and the file has ServerRule 0, the rule still on,
    and ServerRulesOutOfDate set."""
    from windowsharness import exstore, outlook97
    from test_exchange import MAIL, RECIPIENTS
    from test_ruleswiz import SUBJECT

    emu, server = _exchange()
    server.deliver("kim", MAIL, RECIPIENTS)
    if refused:
        server.rules_size_limit = 0
    inbox = server.store(server.mailboxes[0]).special[exstore.SPECIAL.index("Inbox")]
    steps = outlook97.drive(emu, [HOME, ENTER, ALT, ord("T"), ord("C"), HOME, DOWN, DOWN, SPACE, (ALT, ord("N")),
                                  DOWN, DOWN, SPACE, (ALT, ord("N")), (ALT, ord("N")), ENTER])
    assert outlook97.start(emu).kind == "idle" and not steps
    rwz = bytes(emu.files[RWZ])
    (fields,) = rule_fields(rwz, [b"\x06Hello\t"])
    if refused:
        assert emu.messages == [TOO_MANY] and inbox.rules == []
        assert fields == (1, 0, 0) and header_of(rwz)[4] == 1
    else:
        assert emu.messages == [] and [condition(r) for r in inbox.rules] == [("CONTENT", 0x10001, SUBJECT, "Hello")]
        assert fields == (1, 0, 1) and header_of(rwz)[4] == 0


CLIENT_ACTIONS = ["ReplyUsingTemplate", "NotifyMe", "FlagForFollowUp", "ClearFlag", "AssignToCategory", "PlaySound",
                  "MarkAsImportance", "MarkAsSensitivity", "PerformCustomAction"]  # 0x012F-0x0133, 0x0136-0x0138, 0x013F
SEND_ACTIONS = ["NotifyRead", "NotifyDelivered", "Cc", "DeferDelivery", "FlagForAction"]  # 0x013A-0x013C, 0x013E, 0x0131


@pytest.mark.timeout(900)
def test_client_only_actions_are_handed_back_and_send_rules_are_not_uploaded():
    """The samples of each client-only action, uploaded: every message (PR_MESSAGE_CLASS exists), one
    OP_DEFER_ACTION "1", provider data version 2 with the rule. The samples for sent mail aren't uploaded and keep
    ServerRule 0."""
    from windowsharness import exstore
    from windowsharness.ruleswiz import profile_stream
    from test_ruleswiz import CLASS, DEFER_TO_CLIENT, PROMPT_OFF, one_rule, rule_set

    bodies = [one_rule(n) for n in CLIENT_ACTIONS + SEND_ACTIONS]
    rules, rwz, messages, _ = upload(profile_stream(rule_set(*bodies), header=PROMPT_OFF))
    assert messages == []
    assert [r[exstore.PR_RULE_SEQUENCE] for r in rules] == list(range(len(CLIENT_ACTIONS)))
    for name, rule in zip(CLIENT_ACTIONS, rules):
        assert condition(rule) == ("EXIST", CLASS) and actions(rule) == DEFER_TO_CLIENT, name
        data = rule[exstore.PR_RULE_PROVIDER_DATA]
        assert data[:8] == struct.pack("<II", 2, 0) and data[16:-8] == one_rule(name), name
    assert [f[2] for f in rule_fields(rwz, bodies)] == [1] * len(CLIENT_ACTIONS) + [0] * len(SEND_ACTIONS)


@pytest.mark.timeout(900)
def test_the_other_samples():
    """DocumentPropertyPair (0x00DF), ElementOrder (two conditions and their two exceptions, with a client-only
    action), EmptyRule (no action) and CreateRuleCategories (0x00D7): all handed back. ElementOrder's restriction is
    RES_AND of each condition and each negated exception; a rule with only client-only conditions, or none, gets
    PR_MESSAGE_CLASS exists."""
    from windowsharness import exstore
    from windowsharness.ruleswiz import profile_stream
    from test_ruleswiz import CLASS, DEFER_TO_CLIENT, PROMPT_OFF, TO_ME, one_rule, rule_set

    names = ["DocumentPropertyPair", "ElementOrder", "EmptyRule", "CreateRuleCategories"]
    rules, rwz, messages, _ = upload(profile_stream(rule_set(*[one_rule(n) for n in names]), header=PROMPT_OFF))
    assert messages == [] and len(rules) == 4
    assert all(actions(r) == DEFER_TO_CLIENT and r[exstore.PR_RULE_PROVIDER_DATA][:4] == struct.pack("<I", 2)
               for r in rules)
    only = ("AND", [("PROPERTY", 4, TO_ME, True), ("NOT", ("CONTENT", 0x10001, 0x0E04001E, ";")),
                    ("PROPERTY", 4, 0x0E03001E, "")])
    assert [condition(r) for r in rules] == [
        ("EXIST", CLASS),
        ("AND", [("PROPERTY", 4, TO_ME, True), only, ("NOT", ("PROPERTY", 4, TO_ME, True)), ("NOT", only)]),
        ("EXIST", CLASS), ("EXIST", CLASS)]
