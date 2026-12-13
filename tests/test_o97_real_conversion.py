"""Outlook 97's Rules Wizard converting Inbox Assistant rules, run in real Outlook 97 on real MAPI with the CD's
Exchange client (EMSMDB32) against exchange.py's server: the claims tests/test_ruleswiz.py made on the Python MAPI
stand-ins, again with rows as they reach Outlook through EMSMDB32.

The real Inbox Assistant writes neither PR_RULE_PROVIDER_DATA nor PR_RULE_NAME (test_exchange.py), and Outlook 97
converts none of its rules. The rows here have both, so they are rules another client wrote, put on the server
directly (store.add_rules); each restriction and action is written in the ROP format of MS-OXCDATA 2.12 and
MS-OXORULE 2.2.5 by this file. One row ("assistant") is the real Inbox Assistant's own rule given provider data
and a name."""

import os
import struct

import pytest

from windowsharness import binary

pytestmark = pytest.mark.skipif(
    not os.path.exists(os.path.join(binary.CACHE_DIR, "EMSMDB32.DLL")) and not os.path.exists(binary.OUTLOOK97_ISO),
    reason="needs the Outlook 97 CD image (OUTLOOK97_ISO)")

ESC, ENTER, ALT = 0x1B, 0x0D, 0x12
RULES = "C:\\WINDOWS\\OUTLOOK.RWZ"
CLASS, SUBJECT, BODY = 0x001A001E, 0x0037001E, 0x1000001E
TO_ME, CC_ME, RECIP_ME = 0x0057000B, 0x0058000B, 0x0059000B
PR_SENDER_SEARCH_KEY, PR_SENDER_ENTRYID, PR_SENDER_NAME = 0x0C1D0102, 0x0C190102, 0x0C1A001E
PR_SEARCH_KEY, PR_DISPLAY_NAME, PR_MESSAGE_RECIPIENTS = 0x300B0102, 0x3001001E, 0x0E12000D
PR_MESSAGE_SIZE, PR_MESSAGE_DELIVERY_TIME, PR_MESSAGE_FLAGS = 0x0E080003, 0x0E060040, 0x0E070003
PR_IMPORTANCE, PR_SENSITIVITY, PR_FLAG_STATUS = 0x00170003, 0x00360003, 0x10900003
LOOSE = 0x50001  # FL_SUBSTRING | FL_IGNORECASE | FL_LOOSE
PSETID_COMMON = bytes.fromhex("0820060000000000c000000000000046")
FP_TEXT, FP_NUMBER, FP_YES_NO, FP_DECIMAL, FP_DATE = 0x8501001E, 0x85020003, 0x8503000B, 0x85040005, 0x85050040
NOT_SUPPORTED = "Inbox Assistant rule #{} failed to import; its type is not supported."
TOO_COMPLEX = "Inbox Assistant rule #{} failed to import; it is too complex."
FORM_CONDITIONS = "Inbox Assistant rule #{} failed to import; it contains form conditions whose import is not yet supported."


# ----- writing restrictions and actions as a ROP buffer carries them ---------------------------------------------------
def _tagged(tag, value) -> bytes:
    """A TaggedPropertyValue (MS-OXCDATA 2.11.4)."""
    from windowsharness import exstore

    if tag & 0xFFFF == 0x0005:  # PT_DOUBLE
        return struct.pack("<Id", tag, value)
    w = exstore.Out()
    w.u32(tag)
    w.value(tag & 0xFFFF, value)
    return bytes(w.data)


def _res(spec) -> bytes:
    """A restriction (MS-OXCDATA 2.12, 2-byte counts), from test_ruleswiz.py's tuples."""
    kind = spec[0]
    if kind in ("AND", "OR"):
        return struct.pack("<BH", 0 if kind == "AND" else 1, len(spec[1])) + b"".join(map(_res, spec[1]))
    if kind == "NOT":
        return b"\x02" + _res(spec[1])
    if kind == "CONTENT":
        return struct.pack("<BII", 3, spec[1], spec[2]) + _tagged(spec[2], spec[3])
    if kind == "PROPERTY":
        return struct.pack("<BBI", 4, spec[1], spec[2]) + _tagged(spec[2], spec[3])
    if kind == "BITMASK":
        return struct.pack("<BBII", 6, spec[1], spec[2], spec[3])
    if kind == "EXIST":
        return struct.pack("<BI", 8, spec[1])
    if kind == "SUBRESTRICTION":
        return struct.pack("<BI", 9, spec[1]) + _res(spec[2])
    if kind == "COMMENT":
        inner, values = spec[1], spec[2]
        return (struct.pack("<BB", 10, len(values)) + b"".join(_tagged(t, v) for t, v in values)
                + (b"\x01" + _res(inner) if inner is not None else b"\x00"))
    raise ValueError(kind)


def _encoded(raw, read):
    from windowsharness import exstore

    try:
        decoded = read(exstore.In(raw))
    except NotImplementedError:  # a PT_DOUBLE, which the model doesn't read
        decoded = None
    return exstore.Encoded(raw, decoded)


def condition(spec):
    from windowsharness import exstore

    return _encoded(_res(spec), exstore.read_restriction)


def actions(*blocks):
    """A RuleAction: NoOfActions and the ActionBlocks, each (type, flavor, flags, data) (MS-OXORULE 2.2.5)."""
    from windowsharness import exstore

    raw = struct.pack("<H", len(blocks))
    for kind, flavor, flags, data in blocks:
        raw += struct.pack("<HBII", 9 + len(data), kind, flavor, flags) + data
    return _encoded(raw, exstore.read_actions)


def recipients(*people):
    """OP_FORWARD's ActionData: RecipientCount and each RecipientBlockData (Reserved 1, as Exchange 2003 sets it,
    and its TaggedPropertyValues), 2-byte counts in a standard rule (MS-OXORULE 2.2.5.1.2.4)."""
    out = struct.pack("<H", len(people))
    for props in people:
        out += struct.pack("<BH", 1, len(props)) + b"".join(_tagged(t, v) for t, v in props.items())
    return out


def person_comment(test, name="Someone", entry_id=b"EID-SOMEONE"):
    """The RES_COMMENT the assistants put around a test of one person (Exchange assistants §4)."""
    return ("COMMENT", test, [(0x60000003, 1), (0x00010102, entry_id), (0x0001001E, name), (0x39000003, 0)])


def advanced_comment(test, show=2):
    return ("COMMENT", test, [(0x60000003, 2), (0x68010003, show)])


def form_properties(test, more=False):
    return advanced_comment(("COMMENT", test, [(0x60000003, 4), (0x6001000B, int(more))]))


def has_property(tag, test):
    return ("AND", [("EXIST", tag), test])


# ----- running the Rules Wizard on them ------------------------------------------------------------------------------
def header(prompt=1, convert=1):
    """An empty OUTLOOK.RWZ (970102) with ServerUpdateMode 2 and the two Inbox Assistant settings."""
    from test_outlook97 import NO_RULES_PROMPT_ON

    return NO_RULES_PROMPT_ON[:28] + struct.pack("<II", prompt, convert) + NO_RULES_PROMPT_ON[36:]


def _real_assistant_rule():
    from test_exchange import _assistant_rules

    (rule,), _ = _assistant_rules()
    return rule


class Mailbox:
    """What a run gives the rows: the Inbox, an Archive folder beside it, and a move to it as the real Inbox
    Assistant writes a move (its Delete's action with the folder changed)."""

    def __init__(self, server):
        from windowsharness import exstore

        self.store = server.store(server.mailboxes[0])
        self.inbox = self.store.special[exstore.SPECIAL.index("Inbox")]
        self.deleted = self.store.special[exstore.SPECIAL.index("Deleted Items")]
        self.archive = self.store.folder("Archive", self.inbox.parent)
        (move,) = _real_assistant_rule()[exstore.PR_RULE_ACTIONS].decoded
        self.store_eid = move["store_eid"]
        self.real_move = move

    def folder_action(self, kind, folder=None, flags=0):
        from windowsharness import exstore

        folder_eid = b"\x01" + struct.pack("<QQI", (folder or self.archive).fid, 0, 0)  # a ServerEid
        data = struct.pack("<BH", 1, len(self.store_eid)) + self.store_eid + struct.pack("<H", 21) + folder_eid
        return (kind, 0, flags, data)

    def move(self):
        from windowsharness import exstore

        return actions(self.folder_action(exstore.OP_MOVE))


def row(name, cond, acts, provider="MSFT:TDX Rules", state=1, sequence=0):
    from windowsharness import exstore

    return {exstore.PR_RULE_PROVIDER: provider, exstore.PR_RULE_NAME: name, exstore.PR_RULE_STATE: state,
            exstore.PR_RULE_SEQUENCE: sequence, exstore.PR_RULE_LEVEL: 0, exstore.PR_RULE_CONDITION: cond,
            exstore.PR_RULE_ACTIONS: acts, exstore.PR_RULE_PROVIDER_DATA: bytes(8)}


class Run:
    pass


def run(make_rows, rwz=None, keys=(ENTER, "look", ENTER), limit=False):
    """Outlook 97 with the Rules Wizard, `rwz` (default: no rules, prompt on, last answer Yes) as its rules file,
    and the rows `make_rows(mailbox)` gives as the Inbox's server rules: Tools, Rules Wizard, then `keys` ("look"
    records the active window's title and its controls' texts). With `limit`, the server allows no more than the
    rules' size before the run (MS-OXORULE 3.2.5.2). Returns what happened."""
    from windowsharness import exstore, outlook97, user32
    from test_exchange import _exchange

    rule = _real_assistant_rule()  # before _exchange: it makes its own Outlook
    emu, server = _exchange(rules=rwz if rwz is not None else header())
    box = Mailbox(server)
    box.real_rule = rule
    rows = make_rows(box)
    for i, r in enumerate(rows):
        r[exstore.PR_RULE_SEQUENCE] = i
    box.store.add_rules(box.inbox, rows)
    if limit:
        server.rules_size_limit = exstore.rules_size(box.inbox.rules)
    out = Run()
    out.seen, out.prompted = [], False

    def look(emu):
        windows = user32.windows(emu)
        active = windows[user32.GetActiveWindow(emu)]
        out.seen.append((active.text, [windows[c].text for c in active.children]))

    outlook97.drive(emu, [ESC, ALT, ord("T"), ord("Z"), look] + [look if k == "look" else k for k in keys])
    out.stopped = outlook97.start(emu)
    out.emu, out.server, out.box = emu, server, box
    out.messages = list(emu.messages)
    out.rwz = bytes(emu.files[RULES])
    out.rules = [dict(r) for r in box.inbox.rules]
    out.states = {r.get(exstore.PR_RULE_NAME): r[exstore.PR_RULE_STATE] for r in out.rules
                  if r[exstore.PR_RULE_PROVIDER] != "RuleOrganizer"}
    out.prompted = bool(out.seen) and out.seen[0][1][:1] == [_convert_prompt()]
    return out


def _convert_prompt():
    from test_outlook97 import CONVERT_PROMPT

    return CONVERT_PROMPT


def rules_in(rwz):
    """{rule name: (Enabled, element IDs)} of a 970102 rules file, the name being the part before the tab."""
    from test_ruleswiz import DESCRIPTOR

    count = struct.unpack_from("<H", rwz, 36)[0]
    found, at = {}, 38
    # Each rule: Name (a String8: length byte, then the text), Enabled, RunError, ServerRule, NumberOfElements, ...
    starts = []
    import re

    for m in re.finditer(rb"([\x01-\xfe])([ -~]+?\t[ -~]*)(?=[\x00-\x01])", rwz):
        if ord(m.group(1)) == len(m.group(2)):
            starts.append((m.start(), m.group(2), m.end()))
    for i, (start, text, end) in enumerate(starts):
        stop = starts[i + 1][0] if i + 1 < len(starts) else len(rwz)
        segment = rwz[end:stop]
        enabled = struct.unpack_from("<I", segment)[0]
        ids, p = [], 0
        while True:
            a, b = segment.find(DESCRIPTOR, p), segment.find(b"\x01\x80", p)
            hits = [(x, n) for x, n in ((a, len(DESCRIPTOR)), (b, 2)) if x >= 0]
            if not hits:
                break
            x, n = min(hits)
            ids.append(struct.unpack_from("<I", segment, x + n)[0])
            p = x + n + 4
        found[text.split(b"\t")[0].decode()] = (enabled, ids)
    assert len(found) == count, (count, found)
    return found


def conditions_of(ids):
    return [e for e in ids if 0xC8 <= e < 0x12C or 0x1F4 <= e < 0x214]


def actions_of(ids):
    return [e for e in ids if 0x12C <= e < 0x190]


# ----- the conversion of each restriction ---------------------------------------------------------------------------
CONDITIONS = [  # (name, restriction, the conditions it becomes, or None: not converted, and its message)
    ("body", ("CONTENT", 0x10001, BODY, "alpha"), [0xCE], None),
    ("subject or body", ("OR", [("CONTENT", 0x10001, SUBJECT, "alpha"), ("CONTENT", 0x10001, BODY, "alpha")]),
     [0xCF], None),
    ("not to me", ("PROPERTY", 4, TO_ME, 0), [0xC8], None),
    ("recip me", ("PROPERTY", 4, RECIP_ME, 1), [0xE3], None),
    ("attachment", ("BITMASK", 1, PR_MESSAGE_FLAGS, 0x10), [0xDE], None),
    ("no attachment", ("BITMASK", 0, PR_MESSAGE_FLAGS, 0x10), [0x20A], None),
    ("except subject", ("NOT", ("CONTENT", 0x10001, SUBJECT, "alpha")), [0x1F9], None),
    ("from person", person_comment(("PROPERTY", 4, PR_SENDER_SEARCH_KEY, b"SMTP:K\0")), [0xCB], None),
    ("from team", person_comment(("OR", [("PROPERTY", 100, PR_SENDER_ENTRYID, b"EID-TEAM"),
                                         ("PROPERTY", 4, PR_SENDER_SEARCH_KEY, b"EX:TEAM\0")]), "Team", b"EID-TEAM"),
     [0xCB], None),
    ("from two", ("OR", [person_comment(("PROPERTY", 4, PR_SENDER_SEARCH_KEY, b"K1\0")),
                         person_comment(("PROPERTY", 4, PR_SENDER_SEARCH_KEY, b"K2\0"), "Boss")]), [0xCB], None),
    ("sender name", ("CONTENT", LOOSE, PR_SENDER_NAME, "Someone"), [0xCB], None),
    ("sent to person", ("SUBRESTRICTION", PR_MESSAGE_RECIPIENTS,
                        person_comment(("PROPERTY", 4, PR_SEARCH_KEY, b"SMTP:K\0"))), [0xCC], None),
    ("sent to name", ("SUBRESTRICTION", PR_MESSAGE_RECIPIENTS, ("CONTENT", LOOSE, PR_DISPLAY_NAME, "Someone")),
     [0xCC], None),
    ("cc me", ("PROPERTY", 5, CC_ME, 0), [0xE2], None),
    ("cc or to me", ("OR", [("PROPERTY", 5, CC_ME, 0), ("PROPERTY", 5, TO_ME, 0)]), [0xE3], None),
    ("size", advanced_comment(("AND", [("PROPERTY", 3, PR_MESSAGE_SIZE, 4 * 1024 + 1),
                                       ("PROPERTY", 1, PR_MESSAGE_SIZE, 10 * 1024)])), [0xE0], None),
    ("adv attachment", advanced_comment(("BITMASK", 1, PR_MESSAGE_FLAGS, 0x10)), [0xDE], None),
    ("importance", advanced_comment(("PROPERTY", 4, PR_IMPORTANCE, 2)), [0xD2], None),
    ("sensitivity", advanced_comment(("PROPERTY", 4, PR_SENSITIVITY, 3)), [0xD3], None),
    ("received", advanced_comment(("AND", [("PROPERTY", 3, PR_MESSAGE_DELIVERY_TIME, 125000000000000000),
                                           ("PROPERTY", 0, PR_MESSAGE_DELIVERY_TIME, 125100000000000000)])),
     [0xE1], None),
    ("two words", ("OR", [("CONTENT", LOOSE, SUBJECT, "hello"), ("CONTENT", LOOSE, SUBJECT, " world")]), [], None),
    ("two body words and to me", ("AND", [("OR", [("CONTENT", LOOSE, BODY, "a"), ("CONTENT", LOOSE, BODY, "b")]),
                                          ("PROPERTY", 5, TO_ME, 0)]), [0xC8], None),
    ("exist", ("EXIST", SUBJECT), [], None),
    ("flag status", ("PROPERTY", 4, PR_FLAG_STATUS, 2), [0xD0], None),
    ("class", ("PROPERTY", 4, CLASS, "IPM.Contact"), None, FORM_CONDITIONS),
    ("forms", advanced_comment(("COMMENT", ("OR", [("CONTENT", 0x40002, CLASS, "IPM.Note.A")]),
                                [(0x60000003, 3), (0x0001001E, "A")]), 0), None, TOO_COMPLEX),
    ("two nots", ("AND", [("NOT", ("CONTENT", 0x10001, SUBJECT, "a")), ("NOT", ("CONTENT", 0x10001, BODY, "b"))]),
     None, NOT_SUPPORTED),
]


def _condition_rows(box):
    return [row(name, condition(cond), box.move()) for name, cond, _, _ in CONDITIONS]


@pytest.fixture(scope="module")
def converted_conditions():
    return run(_condition_rows)


def test_the_conditions_are_offered_converted_and_switched_off(converted_conditions):
    """Every row is read and turned off on the server (PR_RULE_STATE 0), converted or not; the converted rules are
    added turned on, with a move to Archive (0x012C)."""
    out = converted_conditions
    assert out.stopped.kind == "idle" and out.prompted
    assert set(out.states.values()) == {0}, out.states
    got = rules_in(out.rwz)
    for name, _, elements, message in CONDITIONS:
        if elements is None:
            assert name not in got
        else:
            assert got[name][0] == 1 and actions_of(got[name][1]) == [0x12C], (name, got[name])


@pytest.mark.parametrize("name, elements", [(n, e) for n, _, e, _ in CONDITIONS if e is not None])
def test_each_condition_converts(converted_conditions, name, elements):
    assert conditions_of(rules_in(converted_conditions.rwz)[name][1]) == elements


def test_the_rules_that_aren_t_converted_are_reported(converted_conditions):
    """One message for each rule that isn't converted, numbered by its place among the rows read."""
    expected = [message.format(i + 1) for i, (_, _, elements, message) in enumerate(CONDITIONS) if elements is None]
    assert converted_conditions.messages == expected


def test_the_person_s_address_comes_from_the_comment(converted_conditions):
    """The display name, search key and entry ID from the person's RES_COMMENT are in the converted rule."""
    rwz = converted_conditions.rwz
    for text in (b"Someone", b"SMTP:K", b"EID-SOMEONE", b"Team", b"EX:TEAM", b"EID-TEAM", b"Boss"):
        assert text in rwz


def test_the_size_is_in_kilobytes_rounded_up(converted_conditions):
    assert struct.pack("<II", 5, 10) in converted_conditions.rwz


# ----- flags, actions and form properties ----------------------------------------------------------------------------
def test_a_flag_test_converts_to_one_flagged_condition():
    """PR_FLAG_STATUS 2 alone gives "Any"; the flag text (PidLidFlagRequest, a named property of the store), alone
    or with it, gives that text."""
    from windowsharness import exstore

    def rows(box):
        lid = exstore.named_id(box.store.names, (PSETID_COMMON, 0, 0x8530)) << 16 | 0x001E
        status, text = ("PROPERTY", 4, PR_FLAG_STATUS, 2), ("PROPERTY", 4, lid, "Follow up")
        return [row("status", condition(status), box.move()), row("text", condition(text), box.move()),
                row("both", condition(("AND", [status, text])), box.move())]

    out = run(rows)
    got = rules_in(out.rwz)
    assert out.stopped.kind == "idle" and out.messages == []
    assert {n: conditions_of(ids) for n, (_, ids) in got.items()} == {"status": [0xD0], "text": [0xD0], "both": [0xD0]}
    assert out.rwz.count(b"\x09Follow up") == 2 and b"\x03Any" in out.rwz


ACTIONS = [  # (name, the action block, the actions it becomes)
    ("copy", lambda box: box.folder_action(2), [0x139]),
    ("assistant delete", lambda box: box.folder_action(1, box.deleted, flags=1), [0x12C]),
    ("redirect", lambda box: (7, 3, 0, recipients({PR_DISPLAY_NAME: "Someone", 0x0C150003: 1,
                                                   0x3003001E: "someone@example.com", 0x3002001E: "SMTP"})), [0x12E]),
    ("forward attached", lambda box: (7, 4, 0, recipients({PR_DISPLAY_NAME: "Someone", 0x0C150003: 1,
                                                           0x3003001E: "someone@example.com",
                                                           0x3002001E: "SMTP"})), [0x12E]),
    ("reply", lambda box: (3, 0, 0, struct.pack("<QQ", box.inbox.fid, 0) + bytes(16)), [0x12F]),
    ("alert and sound", lambda box: (5, 0, 0, b"nT=     8ding.wav;Hello\0"), [0x136, 0x130]),  # sound first
    ("alert", lambda box: (5, 0, 0, b"nT=     0;Hello\0"), [0x130]),
    ("sound", lambda box: (5, 0, 0, b"nF=     8ding.wav;\0"), [0x136]),
    ("bare alert", lambda box: (5, 0, 0, b"nT0000"), [0x130]),
    ("custom", lambda box: (5, 0, 0, b"p=       3Act;xyz\0"), []),
    ("deferred 1", lambda box: (5, 0, 0, b"1"), []),
    ("delete", lambda box: (10, 0, 0, b""), [0x12D]),
    ("tag", lambda box: (9, 0, 0, _tagged(PR_IMPORTANCE, 2)), [0x131]),
    ("delegate", lambda box: (8, 0, 0, recipients({PR_DISPLAY_NAME: "Someone", 0x0C150003: 1,
                                                   0x3003001E: "someone@example.com", 0x3002001E: "SMTP"})), []),
]


@pytest.fixture(scope="module")
def converted_actions():
    return run(lambda box: [row(name, condition(("CONTENT", 0x10001, SUBJECT, "alpha")), actions(make(box)))
                            for name, make, _ in ACTIONS])


@pytest.mark.parametrize("name, elements", [(n, e) for n, _, e in ACTIONS])
def test_each_action_converts(converted_actions, name, elements):
    out = converted_actions
    assert out.stopped.kind == "idle" and out.messages == []
    assert actions_of(rules_in(out.rwz)[name][1]) == elements


def test_the_alert_and_sound_texts_are_kept(converted_actions):
    assert b"ding.wav" in converted_actions.rwz and b"Hello" in converted_actions.rwz


FORM_PROPERTIES = [  # (name, restriction, conditions it becomes; None: refused)
    ("text", form_properties(has_property(FP_TEXT, ("CONTENT", 0x50001, FP_TEXT, "Smith"))), None),
    ("number", form_properties(has_property(FP_NUMBER, ("PROPERTY", 4, FP_NUMBER, 12))), None),
    ("number less", form_properties(has_property(FP_NUMBER, ("PROPERTY", 0, FP_NUMBER, 12))), None),
    ("yes no", form_properties(has_property(FP_YES_NO, ("PROPERTY", 5, FP_YES_NO, 0))), None),
    ("date", form_properties(has_property(FP_DATE, ("PROPERTY", 3, FP_DATE, 125028576000000000))), None),
    ("decimal", form_properties(has_property(FP_DECIMAL, ("COMMENT", ("PROPERTY", 0, FP_DECIMAL, 1.5),
                                                          [(FP_DECIMAL, 1.5), (0x68030003, 0)]))), None),
    ("text and number", form_properties(("AND", [has_property(FP_TEXT, ("CONTENT", 0x50001, FP_TEXT, "Smith")),
                                                 has_property(FP_NUMBER, ("PROPERTY", 4, FP_NUMBER, 3))]), True), None),
    ("bare text", ("CONTENT", 0x50001, FP_TEXT, "Smith"), None),
    ("two texts", form_properties(has_property(FP_TEXT, ("OR", [("CONTENT", 0x50001, FP_TEXT, "Smith"),
                                                                ("CONTENT", 0x50001, FP_TEXT, " Jones")]))), []),
    ("two numbers", form_properties(has_property(FP_NUMBER, ("OR", [("PROPERTY", 4, FP_NUMBER, 10),
                                                                    ("PROPERTY", 4, FP_NUMBER, 30)]))), []),
    ("two choices", form_properties(has_property(FP_TEXT, ("OR", [("CONTENT", 0, FP_TEXT, "Red"),
                                                                  ("CONTENT", 0, FP_TEXT, " Green")]))), []),
    ("two texts and subject", ("AND", [form_properties(has_property(FP_TEXT, ("OR", [
        ("CONTENT", 0x50001, FP_TEXT, "Smith"), ("CONTENT", 0x50001, FP_TEXT, " Jones")]))),
        ("CONTENT", 0x50001, SUBJECT, "hi")]), [0xCD]),
]


def test_the_form_properties_convert_only_with_several_values():
    """A test of one value of a form property is refused ("its type is not supported"); a property with several
    values is dropped without a message. Every row is turned off."""
    out = run(lambda box: [row(name, condition(cond), box.move()) for name, cond, _ in FORM_PROPERTIES])
    assert out.stopped.kind == "idle" and set(out.states.values()) == {0}
    got = rules_in(out.rwz)
    assert {n: conditions_of(got[n][1]) for n, _, e in FORM_PROPERTIES if e is not None} == {
        n: e for n, _, e in FORM_PROPERTIES if e is not None}
    assert not [n for n, _, e in FORM_PROPERTIES if e is None and n in got]
    assert out.messages == [NOT_SUPPORTED.format(i + 1) for i, (_, _, e) in enumerate(FORM_PROPERTIES) if e is None]


# ----- the ones that end Outlook ----------------------------------------------------------------------------------------
@pytest.mark.parametrize("name, make", [
    ("oof reply", lambda box: actions((4, 0, 0, struct.pack("<QQ", box.inbox.fid, 0) + bytes(16)))),
    ("bounce", lambda box: actions((6, 0, 0, struct.pack("<I", 0x3F)))),
    ("mark as read", lambda box: actions((11, 0, 0, b""))),
])
def test_an_action_without_an_element_ends_outlook(name, make):
    """OP_OOF_REPLY, OP_BOUNCE and OP_MARK_AS_READ become 0x013D, which Outlook 97's table doesn't have: an access
    violation in RULESWIZ.DLL ends Outlook. Nothing is saved; the rule read before it is already off."""
    from windowsharness import exstore

    out = run(lambda box: [row("first", condition(("CONTENT", 0x10001, SUBJECT, "alpha")), box.move()),
                           row(name, condition(("CONTENT", 0x10001, SUBJECT, "beta")), make(box))], keys=(ENTER,))
    assert out.stopped.kind == "exit" and out.emu.exit_code == 0xC0000005
    fault = out.emu.module_named("RULESWIZ.DLL").base + 0x3B7CB
    assert [e for e in out.emu.events if e[0] == "AccessViolation"] == [("AccessViolation", fault, 0x10, 0)]
    assert out.rwz == header() and out.states == {"first": 0, name: 1}


@pytest.mark.parametrize("cond", [
    advanced_comment(("BITMASK", 0, PR_MESSAGE_FLAGS, 0x1)),  # "Only unread items"
    ("BITMASK", 1, PR_MESSAGE_FLAGS, 0x1),
    ("NOT", ("BITMASK", 0, PR_MESSAGE_FLAGS, 0x1)),
])
def test_a_bitmask_other_than_the_attachment_ends_outlook(cond):
    out = run(lambda box: [row("unread", condition(cond), box.move())], keys=(ENTER,))
    assert out.stopped.kind == "exit" and out.emu.exit_code == 0xC0000005
    fault = out.emu.module_named("RULESWIZ.DLL").base + 0x3B7CB
    assert [e for e in out.emu.events if e[0] == "AccessViolation"] == [("AccessViolation", fault, 0x10, 0)]
    assert out.rwz == header()


# ----- the prompt and which rules it counts ----------------------------------------------------------------------------
def _ok():
    from test_exchange import _click_ok

    return _click_ok(b"Rules Wizard")  # with no rules in the list, Enter is New...


def _one(box):
    return [row("move", condition(("CONTENT", 0x10001, SUBJECT, "alpha")), box.move())]


def test_yes_converts_and_keeps_the_settings():
    """Yes (the default, from ConvertInboxAssistantRules 1): the rule is converted, the Assistant's turned off, and
    the file is saved with both settings still 1. The converted rule is uploaded as a RuleOrganizer rule."""
    from windowsharness import exstore

    out = run(_one)
    assert out.stopped.kind == "idle" and out.prompted and out.messages == []
    assert out.seen[0][1] == [_convert_prompt(), b"&Yes", b"&No", b"&Do not prompt me again", b"OK"]
    assert struct.unpack_from("<II", out.rwz, 28) == (1, 1)
    assert list(rules_in(out.rwz)) == ["move"] and out.states == {"move": 0}
    assert [(r[exstore.PR_RULE_PROVIDER], r[exstore.PR_RULE_NAME]) for r in out.rules
            if r[exstore.PR_RULE_PROVIDER] == "RuleOrganizer"] == [("RuleOrganizer", "move")]


@pytest.mark.parametrize("keys, name", [
    (((ALT, ord("N")), ENTER), "no"),
    (((ALT, ord("N")), (ALT, ord("D")), ENTER), "no, do not prompt"),
    ((ESC,), "closed"),
])
def test_declining_converts_nothing(keys, name):
    """No, No with "Do not prompt me again", or the prompt closed: nothing converted or turned off, and the
    window's OK, with nothing changed, doesn't write the rules file. The answer is kept for the next time the
    window opens in the same Outlook: after No it asks again with No chosen, so Enter converts nothing; after "Do
    not prompt me again" it doesn't ask; after closing it asks with Yes chosen, and Enter converts."""
    from test_exchange import _click_ok

    ok = _click_ok(b"Rules Wizard")  # with no rules in the list, Enter is New...
    second = ["look", ENTER, "look", ok] if name != "no, do not prompt" else ["look", ok]
    out = run(_one, keys=list(keys) + ["look", ok, ALT, ord("T"), ord("Z")] + second)
    assert out.stopped.kind == "idle" and out.prompted and out.messages == []
    prompted_again = out.seen[2][1][:1] == [_convert_prompt()]
    assert prompted_again == (name != "no, do not prompt")
    converted = name == "closed"
    assert out.states == {"move": 0 if converted else 1}
    assert struct.unpack_from("<H", out.rwz, 36)[0] == int(converted)
    if not converted:
        assert out.rwz == header()


def test_with_the_prompt_off_nothing_is_converted():
    from test_exchange import _click_ok

    out = run(_one, rwz=header(0, 1), keys=("look", _click_ok(b"Rules Wizard")))
    assert out.stopped.kind == "idle" and not out.prompted and out.states == {"move": 1}
    assert struct.unpack_from("<H", out.rwz, 36)[0] == 0


def test_a_switched_off_rule_brings_no_prompt():
    out = run(lambda box: [row("move", condition(("CONTENT", 0x10001, SUBJECT, "alpha")), box.move(), state=0)],
              keys=("look", _ok()))
    assert out.stopped.kind == "idle" and not out.prompted and struct.unpack_from("<H", out.rwz, 36)[0] == 0


def _others(box):
    subject = condition(("CONTENT", 0x10001, SUBJECT, "gamma"))
    return [row("oof", subject, box.move(), provider="MSFT:TDX OOF Rules"),
            row("lower", subject, box.move(), provider="msft:tdx rules")]


def test_out_of_office_and_lower_case_rules_alone_bring_no_prompt():
    out = run(_others, keys=("look", _ok()))
    assert out.stopped.kind == "idle" and not out.prompted
    assert out.states == {"oof": 1, "lower": 1}


def test_with_an_assistant_rule_a_lower_case_rule_is_converted_but_stays_on():
    """Out of Office rules are neither counted nor converted. A provider in lower case isn't counted, but once
    the prompt is up it is converted and isn't turned off. The upload leaves both."""
    out = run(lambda box: _others(box) + _one(box))
    assert out.stopped.kind == "idle" and out.prompted and out.messages == []
    assert out.states == {"oof": 1, "lower": 1, "move": 0}
    assert sorted(rules_in(out.rwz)) == ["lower", "move"]


def test_the_real_assistant_s_rule_with_a_name_and_provider_data_converts():
    """The Inbox Assistant's own row ("Hello" in the subject, Delete) given a name and provider data: it converts
    to "with specific words in the subject" and a move to Deleted Items, and is turned off."""
    from windowsharness import exstore

    out = run(lambda box: [{**{k: v for k, v in box.real_rule.items() if k != exstore.PR_RULE_ID},
                            exstore.PR_RULE_NAME: "assistant", exstore.PR_RULE_PROVIDER_DATA: bytes(8)}])
    assert out.stopped.kind == "idle" and out.prompted and out.messages == []
    (enabled, ids), = rules_in(out.rwz).values()
    assert (enabled, conditions_of(ids), actions_of(ids)) == (1, [0xCD], [0x12C]) and b"Hello" in out.rwz
    assert out.states == {"assistant": 0x10}  # ST_ENABLED cleared; ST_EXIT_LEVEL kept


def test_an_empty_comment_stops_the_conversion():
    """A rule whose condition is a RES_COMMENT with no properties. EMSMDB32 gives the comment cValues 0 and a
    lpProp that isn't NULL; the Rules Wizard's row reader (0x10035DD3) copies the condition (0x1001A030, 0x10019D9A),
    and its count of the comment's properties (0x10019201) refuses cValues 0 with a non-NULL array
    (0x80070057 at 0x100195E6). The reader turns any failed copy into E_OUTOFMEMORY (0x8007000E, 0x10035FEF), and
    Outlook stops converting there, with no message, as for a rule with no provider data. The rules before it are
    converted and turned off; it and the rules after it stay on, unconverted."""
    third = ("CONTENT", 0x10001, SUBJECT, "c")
    out = run(lambda box: _one(box) + [
        row("empty comment", condition(("COMMENT", ("CONTENT", 0x10001, SUBJECT, "a"), [])), box.move()),
        row("third", condition(third), box.move())])
    assert out.stopped.kind == "idle" and out.prompted and out.messages == []
    assert out.states == {"move": 0, "empty comment": 1, "third": 1} and list(rules_in(out.rwz)) == ["move"]


def test_a_failed_upload_after_converting():
    """The server refuses the upload (ecNotEnoughMemory, MS-OXORULE 3.2.5.2): Outlook's message asks to delete
    inactive Inbox Assistant rules, and the converted rule is saved turned off."""
    out = run(_one, limit=True)
    assert out.stopped.kind == "idle" and out.prompted
    assert out.messages[0].startswith(
        "There is not enough space on the Microsoft Exchange Server to store your rules. To store more rules, unload "
        "the Rules Wizard and delete any inactive rules with the Inbox Assistant."), out.messages
    assert rules_in(out.rwz)["move"][0] == 0


def test_after_the_crash_outlook_asks_again_and_fails_on_the_same_rule():
    """Three rules, the second an OP_BOUNCE: Yes ends Outlook with only the first rule turned off and nothing saved;
    no top-level exception filter of Outlook's catches it, and Windows' error box is left on. Started again on the
    rules as the server then has them, Outlook asks again, fails at the same place, and turns nothing more off."""
    from windowsharness import exstore

    def rows(box):
        subject = lambda word: condition(("CONTENT", 0x10001, SUBJECT, word))
        return [row("first", subject("alpha"), box.move()),
                row("bounce", subject("beta"), actions((6, 0, 0, struct.pack("<I", 0x3F)))),
                row("third", subject("gamma"), box.move())]

    out = run(rows, keys=(ENTER,))
    fault = out.emu.module_named("RULESWIZ.DLL").base + 0x3B7CB
    assert out.stopped.kind == "exit" and out.emu.exit_code == 0xC0000005
    assert [e for e in out.emu.events if e[0] in ("AccessViolation", "UnhandledExceptionFilter",
                                                  "ApplicationErrorBox")] == [
        ("AccessViolation", fault, 0x10, 0), ("UnhandledExceptionFilter", 0xC0000005, fault),
        ("ApplicationErrorBox", 0xC0000005, fault)]
    assert out.rwz == header() and out.states == {"first": 0, "bounce": 1, "third": 1}
    left = [{k: v for k, v in r.items() if k != exstore.PR_RULE_ID} for r in out.rules]

    def again(box):  # the same rows, the moves pointed at this run's Archive
        made = rows(box)
        return [{**r, exstore.PR_RULE_STATE: old[exstore.PR_RULE_STATE]} for r, old in zip(made, left)]

    second = run(again, keys=(ENTER,))
    assert second.prompted and second.stopped.kind == "exit" and second.emu.exit_code == 0xC0000005
    assert second.states == {"first": 0, "bounce": 1, "third": 1} and 0x41 not in [r for _, r in second.server.rops]
