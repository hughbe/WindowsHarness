"""Outlook 97 reading its server rules back, on real MAPI and the CD's Exchange client (EMSMDB32) against
exchange.py's server: rules made from the Outlook 97 samples are uploaded by Outlook's own Rules Wizard, then a
second Outlook, whose rules file has none of them uploaded, is told to keep the server's rules (the conflict
dialog's Server). What the client sends and rebuilds is its own; what the server answers is the model's."""

import struct

import pytest

from test_exchange import ALT, CONFLICT, ENTER, ESC, HOME, SPECIAL_INBOX, _click_ok, _exchange

RWZ = "C:\\WINDOWS\\OUTLOOK.RWZ"
DESCRIPTOR = b"\xff\xff\x00\x00\x0c\x00CRuleElement"
PR_RULE_CONDITION, PR_RULE_NAME, PR_RULE_PROVIDER_DATA = 0x667900FD, 0x6682001E, 0x66840102
PR_STORE_ENTRYID, PR_RULE_SEQUENCE = 0x0FFB0102, 0x66760003
PR_MESSAGE_TO_ME, PR_MESSAGE_CLASS = 0x0057000B, 0x001A001E
NO_RULES = "There are no rules in your current selection. Do you wish to proceed?"  # its closing line break isn't drawn

# Each rule: (name, sample, what is done to it). "delete" adds "delete it", as the stand-in runs made their rules
# with it, so that a rule the server can run whole is uploaded with version-1 provider data and read back from its
# restriction and actions.
CONDITIONS = ["SentDirectlyToMe", "SentOnlyToMe", "NameNotInToBox", "SubjectContains", "BodyContains",
              "SubjectOrBodyContains", "Flagged", "Importance", "Sensitivity", "HasAttachment", "SizeInSpecificRange",
              "ReceivedInSpecificDateSpan", "NameInCcBox", "NameInToOrCcBox", "UsesForm", "SenderAddressContains",
              "OutOfOffice", "From", "SentTo", "AssignedToCategory", "RecipientAddressContains"]
AFTER_DAY, BEFORE_DAY = 44232.0, 44235.0  # 2021-02-05 and 2021-02-08, as OLE dates
UNKNOWN_UID = bytes(range(0x10, 0x20))  # a provider UID no address book in the profile has


def _with_delete(g0):
    """A one-rule G0 stream with "delete it" (0x012D, which has no parameter) added."""
    at = 3 + g0[2] + 12
    count = struct.unpack_from("<H", g0, at)[0]
    return g0[:at] + struct.pack("<H", count + 1) + g0[at + 2:] + struct.pack("<HII", 0x8001, 0x012D, 0)


def _renamed(g0, name):
    """A one-rule G0 stream with its rule named `name`, keeping the template after the tab."""
    old = g0[3:3 + g0[2]]
    new = name.encode() + old[old.index(b"\t"):]
    return g0[:2] + bytes([len(new)]) + new + g0[3 + g0[2]:]


def _dated(g0):
    p = g0.find(struct.pack("<III", 0xE1, 1, 0)) + 12
    return g0[:p] + struct.pack("<IIdIId", 1, 0, AFTER_DAY, 1, 0, BEFORE_DAY) + g0[p + 32:]


def _foldered(g0, folder_eid, store_eid, name="Projects"):
    """The sample's move or copy with the folder parameter pointing at `folder_eid` in `store_eid`."""
    from test_ruleswiz import folder_of

    old_folder, old_store, old_name = folder_of(g0)
    old = (struct.pack("<I", len(old_folder)) + old_folder + struct.pack("<I", len(old_store)) + old_store
           + bytes([len(old_name)]) + old_name.encode("cp1252"))
    new = (struct.pack("<I", len(folder_eid)) + folder_eid + struct.pack("<I", len(store_eid)) + store_eid
           + bytes([len(name)]) + name.encode())
    assert g0.count(old) == 1
    return g0.replace(old, new)


def _unknown_one_off(g0):
    """From with its one-off entry ID's provider UID changed to one nobody in the profile handles."""
    from windowsharness.mapisys import MAPI_ONE_OFF_UID

    assert g0.count(MAPI_ONE_OFF_UID) == 1
    return g0.replace(MAPI_ONE_OFF_UID, UNKNOWN_UID)


def _rules(folder_eid, store_eid):
    """(name, one-rule G0 stream) for every rule uploaded."""
    from test_ruleswiz import sample

    out = []
    for n in CONDITIONS:
        g0 = _with_delete(sample(n))
        if n == "ReceivedInSpecificDateSpan":
            g0 = _dated(g0)
        out.append((n, g0))
    out.append(("FromUnknown", _with_delete(_unknown_one_off(sample("From")))))
    out.append(("MoveToFolder", _foldered(sample("MoveToFolder"), folder_eid, store_eid)))
    out.append(("MoveCopyToFolder", _foldered(sample("MoveCopyToFolder"), folder_eid, store_eid)))
    for n in ("Forward", "AssignToCategory", "Delete"):
        out.append((n, sample(n)))
    return [(n, _renamed(g0, n)) for n, g0 in out]


def _rule_set(g0s):
    from test_ruleswiz import rule_set

    return rule_set(*[g0[2:] for g0 in g0s])


def _projects(server):
    """Kim's mailbox with a folder "Projects" in its Top of Information Store, made the same way each time."""
    from windowsharness import exstore

    store = server.store(server.mailboxes[0])
    top = store.special[exstore.SPECIAL.index("Top of Information Store")]
    existing = [f for f in top.children if f.name == "Projects"]
    return store, existing[0] if existing else store.folder("Projects", top)


def _store_entry_id(emu):
    """The mailbox's long-term store entry ID, PR_STORE_ENTRYID of the store real MAPI opens (MAPI's wrapper
    around EMSMDB32's own ID), as a folder chosen in it would give."""
    from windowsharness import realmapi as rm

    rm.initialize(emu)
    session = rm.logon(emu, "Outlook")
    (row,) = [r for r in rm.stores(emu, session) if r[rm.PR_DISPLAY_NAME] == "Mailbox - kim"]
    entry_id = rm.get_prop(emu, rm.open_store(emu, session, row[rm.PR_ENTRYID]), PR_STORE_ENTRYID)
    rm.logoff(emu, session)
    rm.uninitialize(emu)
    return entry_id


_UPLOADED = []


def _placeholder():
    from windowsharness.ruleswiz import profile_stream
    from test_ruleswiz import sample

    return profile_stream(sample("Delete"))


def _uploaded():
    """Outlook 97 with every rule of _rules() in its rules file, the Rules Wizard opened, the first rule moved down
    and up, and OK, which uploads them. Returns (the rules uploaded, the server's rows, the rules file written)."""
    from windowsharness import outlook97
    from windowsharness.ruleswiz import profile_stream

    if not _UPLOADED:
        emu, server = _exchange(rules=_placeholder())
        store, projects = _projects(server)
        rules = _rules(store.folder_entry_id(projects), _store_entry_id(emu))
        emu.files[RWZ] = bytearray(profile_stream(_rule_set([g0 for _, g0 in rules])))
        steps = outlook97.drive(emu, [ALT, ord("T"), ord("Z"), HOME, (ALT, ord("W")), (ALT, ord("U")), ENTER])
        assert outlook97.start(emu).kind == "idle" and not steps, emu.messages
        inbox = store.special[SPECIAL_INBOX]
        _UPLOADED.append((rules, [dict(r) for r in inbox.rules], bytes(emu.files[RWZ]), list(emu.messages)))
    return _UPLOADED[0]


def _restriction(raw):
    from windowsharness import exstore

    return exstore.Encoded(raw, exstore.read_restriction(exstore.In(raw)))


def _read_back(server_rules, local=b"\0\0", keys=("look", (ALT, ord("S")), ENTER), others=()):
    """A second Outlook 97 whose rules file holds `local` (none uploaded, a footer Timestamp the server's doesn't
    match) and whose Inbox has `server_rules`: the Rules Wizard opened, then `keys` (by default Server and OK).
    Returns the rules file, the server's rules after, Outlook's messages and what each "look" step saw."""
    from windowsharness import outlook97, user32
    from windowsharness.ruleswiz import profile_stream

    emu, server = _exchange(rules=_placeholder(), others=others)
    store, _ = _projects(server)
    inbox = store.special[SPECIAL_INBOX]
    store.add_rules(inbox, server_rules)
    emu.files[RWZ] = bytearray(profile_stream(local, timestamp_status=0, timestamp=30000.0))
    seen = []

    def look(emu):
        windows = user32.windows(emu)
        seen.append([windows[c].text for c in windows[user32.GetActiveWindow(emu)].children])
    steps = outlook97.drive(emu, [ALT, ord("T"), ord("Z")] + [look if k == "look" else k for k in keys])
    assert outlook97.start(emu).kind == "idle" and not steps
    return bytes(emu.files[RWZ]), [dict(r) for r in inbox.rules], list(emu.messages), seen


def _parse(rwz, names):
    """{rule name: (template, [element IDs], the rule's bytes, (Enabled, RunError, ServerRule))} for the rules of a
    970102 rules file whose names are among `names`, each name once."""
    found = _rules_in(rwz, names)
    out = {name: tuple(rest) for name, *rest in found}
    assert len(out) == len(found)
    return out


def _rules_in(rwz, names):
    """[(rule name, template, [element IDs], the rule's bytes, (Enabled, RunError, ServerRule))] in file order, for
    the rules of a 970102 rules file whose names are among `names`."""
    found = []
    for name in names:
        at = 0
        while (at := rwz.find(name.encode() + b"\t", at)) >= 0:
            after = at + rwz[at - 1] + 12 + 2  # the string, Enabled, RunError, ServerRule, NumberOfElements
            if rwz[after:after + len(DESCRIPTOR)] == DESCRIPTOR or rwz[after:after + 2] == b"\x01\x80":
                found.append((at - 1, name))
            at += 1
    found.sort()
    out = []
    for i, (at, name) in enumerate(found):
        end = found[i + 1][0] if i + 1 < len(found) else len(rwz)
        text = rwz[at + 1:at + 1 + rwz[at]]
        header = struct.unpack_from("<III", rwz, at + 1 + rwz[at])
        body = rwz[at + 1 + rwz[at] + 12:end]
        ids, p = [], 0
        while True:
            hits = [(body.find(t, p), t) for t in (DESCRIPTOR, b"\x01\x80")]
            hits = [(q, t) for q, t in hits if q >= 0]
            if not hits:
                break
            q, t = min(hits)
            ids.append(struct.unpack_from("<I", body, q + len(t))[0])
            p = q + len(t) + 4
        out.append((name, text[text.index(b"\t") + 1:].decode("cp1252"), ids, body, header))
    return out


def _address(body, element):
    """{tag: value} of the first address of `element`'s parameter in a rule's bytes, in the parameter's order: its
    SPropValue block, with each pointer turned into an offset from the block (ScRelocProps)."""
    at = body.index(b"\x01\x80" + struct.pack("<I", element)) + 2 + 4 + 4 + 4  # tag, ID, 1, Reserved
    count, _, values, size = struct.unpack_from("<IIII", body, at)
    assert count == 1
    block, out = body[at + 16:at + 16 + size], {}
    for k in range(values):
        tag, _, low, high = struct.unpack_from("<IIII", block, 16 * k)
        if tag & 0xFFFF == 0x001E:
            out[tag] = block[low:block.index(b"\0", low)].decode("cp1252")
        elif tag & 0xFFFF == 0x0102:
            out[tag] = block[high:high + low]
        else:
            out[tag] = low
    return out


def _property_test(relop, tag, value):
    """A RES_PROPERTY in a ROP buffer (MS-OXCDATA 2.12.5): RestrictType, RelOp, PropTag, TaggedValue."""
    data = bytes([value]) if tag & 0xFFFF == 0x000B else value.encode() + b"\0"
    return _restriction(bytes([4, relop]) + struct.pack("<II", tag, tag) + data)


RELOP_EQ, RELOP_NE = 4, 5
# Rows added beside the uploaded ones: copies of the uploaded "not in the To box" rule with other restrictions.
OTHER_RESTRICTIONS = {"ToMeTrue": (RELOP_EQ, PR_MESSAGE_TO_ME, 1), "ToMeNotTrue": (RELOP_NE, PR_MESSAGE_TO_ME, 1),
                      "ClassOnly": (RELOP_EQ, PR_MESSAGE_CLASS, "IPM.Note.Other")}
BACK_WHOLE = {"AssignedToCategory", "RecipientAddressContains", "AssignToCategory"}  # version-2 provider data
DROPPED = {"OutOfOffice", "ClassOnly"}


@pytest.mark.timeout(900)
def test_rules_outlook_97_uploaded_are_read_back_when_server_is_picked():
    """Twenty-seven rules made from the Outlook 97 samples (each condition with "delete it", the date span with
    After and Before set, "from" with a one-off address no address book in the profile opens, the move and copy to
    a folder of the mailbox, forward, a category and "delete it"), uploaded by Outlook 97, are on the server; the
    rules file has one other rule, never uploaded, and an older Timestamp. Opening the Rules Wizard shows the
    conflict dialog; Server and OK. The rules whose provider data has version 2 (a client-only part) come back
    whole, with their template and "delete it". Every other comes back rebuilt from its restriction and actions,
    with an empty template: "delete it" as "move it to the Deleted Items folder", the date span with After at
    23:59:59 of its day, "uses the form" with its form's name, and the addresses with the properties the server
    form holds. A test of PR_MESSAGE_TO_ME gives 0x00C8 for RELOP_EQ 1 and for RELOP_NE 1. The rules that test
    only the message class (0x00DC's RES_CONTENT, and a RES_PROPERTY equal to a class) don't come back, with no
    message."""
    from test_ruleswiz import sample

    rules, uploaded, _, messages = _uploaded()
    assert messages == [] and len(uploaded) == len(rules)
    by_name = {row[PR_RULE_NAME]: row for row in uploaded}
    others = [{**by_name["NameNotInToBox"], PR_RULE_NAME: name, PR_RULE_CONDITION: _property_test(*test)}
              for name, test in OTHER_RESTRICTIONS.items()]
    local = _renamed(sample("Delete"), "Local")
    rwz, _, messages, seen = _read_back(uploaded + others, local)
    assert CONFLICT in seen[0] and messages == []
    names = [n for n, _ in rules] + list(OTHER_RESTRICTIONS) + ["Local"]
    back = _parse(rwz, names)
    assert set(names) - set(back) == DROPPED
    assert back["Local"][:2] == ("Build as I go", [0x190, 0x64, 0x12D])  # never uploaded: kept

    sent = _parse(_rule_set([g0 for _, g0 in rules]), [n for n, _ in rules])
    for name, (template, ids, body, _) in back.items():
        if name in BACK_WHOLE:
            assert (template, ids) == sent[name][:2], name
        elif name in OTHER_RESTRICTIONS:
            assert (template, ids) == ("", [0x190, 0x64, 0xC8, 0x12C]), name
        elif name != "Local":
            expected = [0x12C if i == 0x12D else i for i in sent[name][1]]
            assert (template, ids) == ("", expected), name
            if 0x12D in sent[name][1]:
                assert body.endswith(b"\rDeleted Items"), name

    body = back["ReceivedInSpecificDateSpan"][2]
    at = body.find(struct.pack("<II", 0xE1, 1)) + 12
    assert struct.unpack_from("<IIdIId", body, at) == (1, 0, AFTER_DAY + 86399 / 86400, 1, 0, BEFORE_DAY)
    assert b"\x07Contact\x0bIPM.Contact" in back["UsesForm"][2]
    for name in ("MoveToFolder", "MoveCopyToFolder"):
        assert back[name][2].endswith(b"\x08Projects"), name

    # "from" and "sent to": the one-off address, opened by MAPI, was uploaded as the comment form; it comes back
    # with six properties, PR_ADDRTYPE holding the display name, and no PR_EMAIL_ADDRESS.
    one_off = sample("From")
    for name, element in (("From", 0xCB), ("SentTo", 0xCC)):
        props = _address(back[name][2], element)
        assert list(props) == [0x3001001E, 0x0C150003, 0x300B0102, 0x3002001E, 0x0FFF0102, 0x39000003]
        assert props[0x3001001E] == props[0x3002001E] == "Display" and props[0x0C150003] == 1  # MAPI_TO
        assert props[0x300B0102].startswith(b"SMTP:") and props[0x39000003] == 0
        comment = by_name[name][PR_RULE_CONDITION].decoded
        comment = comment if element == 0xCB else comment["res"]
        assert props[0x0FFF0102] == comment["values"][1][1]  # the entry ID the server form carries
        # That is MAPI's own entry ID for the one-off it opened: the sample's, with 0x10 in the second flags byte.
        sent_id = props[0x0FFF0102][:23] + b"\0" + props[0x0FFF0102][24:]
        assert props[0x0FFF0102][23] == 0x10 and sent_id in one_off
    # The address nobody could open went up as a test of the display name, and comes back with only that.
    props = _address(back["FromUnknown"][2], 0xCB)
    assert props == {0x3001001E: "Display", 0x0C150003: 1, 0x3002001E: "Display", 0x0FFF0102: b""}


@pytest.mark.timeout(900)
@pytest.mark.parametrize("answer, rules, uploaded, messages, again", [
    ((ALT, ord("C")), 1, 1, [], False),  # Client: the local rule is uploaded at once, with the file's Timestamp
    ((ALT, ord("S")), 0, 0, [NO_RULES], False),  # Server, which has none: asked (Yes), and the local rule goes
    (ESC, None, 0, [], True),  # Cancel: the Rules Wizard window doesn't open
])
def test_an_uploaded_rule_and_an_empty_server_ask_which_to_keep(answer, rules, uploaded, messages, again):
    """The rules file holds one rule with ServerRule 1 and a Timestamp; the server has no rules. Opening the Rules
    Wizard shows the conflict dialog. Client uploads the rule at once; OK with nothing changed then writes no file.
    Server asks, removes the rule, and OK writes a file with no rules and an invalid Timestamp (status 1). Either
    way, opening the window again in the same Outlook doesn't ask: after Client both sides have the rule with the
    same Timestamp, after Server neither has a rule."""
    from windowsharness import user32
    from windowsharness.ruleswiz import profile_stream
    from test_ruleswiz import sample

    g0 = _renamed(sample("Delete"), "Local")
    at = 3 + g0[2] + 8  # ServerRule
    g0 = g0[:at] + struct.pack("<I", 1) + g0[at + 4:]
    counts = []

    def count(emu):
        windows = user32.windows(emu)
        lists = [windows[c] for c in windows[user32.GetActiveWindow(emu)].children if windows[c].menu == 1000]
        counts.append(len(lists[0].control["items"]) if lists else None)
    reopen = [_click_ok(b"Rules Wizard"), ALT, ord("T"), ord("Z"), "look", ESC]  # OK (Enter would be New with none)
    keys = ["look", answer, count] + (reopen if rules is not None else [])
    rwz, after, shown, seen = _read_back([], g0, keys)
    assert CONFLICT in seen[0] and shown == messages
    assert counts == [rules] and len(after) == uploaded
    if rules is not None:
        assert (CONFLICT in seen[1]) == again
    if answer == (ALT, ord("S")):  # OK saves: no rules, and the server's Timestamp, which with no rules is invalid
        assert rwz == profile_stream(b"\0\0", timestamp_status=1, timestamp=0.0)
    else:
        assert rwz == profile_stream(g0, timestamp_status=0, timestamp=30000.0)  # nothing saved


LEE = ("lee", "Lee Park", "lee@example.com")
MUIDEMSAB = bytes.fromhex("dca740c8c042101ab4b908002b2fe182")  # Exchange's directory


def _people_rule(element, name, button):
    """Steps in the Rules Wizard window: New, "Build as I go", `element` ticked and its value clicked, `name` typed
    in the address book dialog and added with `button`, OK, then "delete it" and Finish."""
    from windowsharness import outlook97, user32

    N = ord("N")
    return [(ALT, N), (ALT, ord("T")), HOME, 0x28, (ALT, N), outlook97.tick(element), outlook97.click_value(1),
            lambda emu: user32.type_text(emu, name), (ALT, ord(button)), ENTER, (ALT, N), outlook97.tick(0x12D),
            (ALT, N), (ALT, N), ENTER]


@pytest.mark.timeout(900)
def test_exchange_people_picked_in_the_address_book_are_uploaded_and_read_back():
    """Three rules made in the Rules Wizard on the Exchange profile, each with "delete it": "from" Lee Park, "from"
    the distribution list Moderators, and "sent to" Lee Park, picked in MAPI's address book from Exchange's
    directory (EMSABP32). OK uploads them: each person's test is of the entry's search key (PR_SENDER_SEARCH_KEY, or
    a recipient's PR_SEARCH_KEY in PR_MESSAGE_RECIPIENTS), inside the RES_COMMENT that carries the entry ID, the
    display name and PR_DISPLAY_TYPE; for the list in "from", a RES_OR adds PR_SENDER_ENTRYID RELOP_MEMBER_OF_DL.
    Read back with Server, each rule has its address again, from the comment: the entry ID, the display name (also
    as PR_ADDRTYPE), the search key, MAPI_TO and the display type."""
    from windowsharness import exchange, exstore, outlook97

    emu, server = _exchange(others=(LEE,))
    lee = next(m for m in server.mailboxes if m.alias == "lee")
    moderators = server.directory.add_distribution_list("moderators", "Moderators", [lee])
    steps = outlook97.drive(emu, [ALT, ord("T"), ord("Z"), *_people_rule(0xCB, "Lee", "F"),
                                  *_people_rule(0xCB, "Moderators", "F"), *_people_rule(0xCC, "Lee", "O"), ENTER])
    assert outlook97.start(emu).kind == "idle" and not steps and emu.messages == []
    uploaded = [dict(r) for r in server.store(server.mailboxes[0]).special[SPECIAL_INBOX].rules]
    uploaded.sort(key=lambda r: r[PR_RULE_SEQUENCE])  # the window puts each new rule first
    made = [(0xCC, "Lee Park"), (0xCB, "Moderators"), (0xCB, "Lee Park")]
    assert [r[PR_RULE_NAME] for r in uploaded] == [who for _, who in made]  # named after the person

    entries = {"Lee Park": next(e for e in server.directory.entries if e.props.get(exchange.PR_ENTRYID)
                                and e.props.get(0x3001001E) == "Lee Park"),
               "Moderators": moderators}
    for row, (element, who) in zip(uploaded, made):
        entry_id = entries[who].props[exchange.PR_ENTRYID]
        condition = row[PR_RULE_CONDITION].decoded
        comment = condition if element == 0xCB else condition["res"]
        if element == 0xCC:
            assert (condition["rt"], condition["tag"]) == (exstore.RES_SUB, 0x0E12000D)
        assert comment["rt"] == exstore.RES_COMMENT
        assert comment["values"] == [(0x60000003, 1), (0x00010102, entry_id), (0x0001001E, who),
                                     (0x39000003, int(who == "Moderators"))]
        test = comment["res"]
        if who == "Moderators":
            member, test = test["list"]
            assert (member["op"], member["tag"], member["prop"][1]) == (100, 0x0C190102, entry_id)
        assert test["tag"] == (0x0C1D0102 if element == 0xCB else 0x300B0102) and test["op"] == RELOP_EQ
        assert test["prop"][1].startswith(b"EX:") and entry_id[4:20] == MUIDEMSAB

    rwz, _, messages, seen = _read_back(uploaded, others=(LEE,))
    assert CONFLICT in seen[0] and messages == []
    back = _rules_in(rwz, ["Lee Park", "Moderators"])
    assert [name for name, *_ in back] == [who for _, who in made]  # in the server's order
    for row, (name, template, ids, body, _), (element, _) in zip(uploaded, back, made):
        assert (template, ids) == ("", [0x190, 0x64, element, 0x12C])
        condition = row[PR_RULE_CONDITION].decoded
        comment = condition if element == 0xCB else condition["res"]
        test = comment["res"]["list"][1] if comment["res"]["rt"] == exstore.RES_OR else comment["res"]
        props = _address(body, element)
        assert props == {0x3001001E: comment["values"][2][1], 0x0C150003: 1, 0x300B0102: test["prop"][1],
                         0x3002001E: comment["values"][2][1], 0x0FFF0102: comment["values"][1][1],
                         0x39000003: comment["values"][3][1]}
