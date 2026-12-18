"""Outlook 97 corpus cases from the sixth coverage round, group d: Exchange's Inbox Assistant and Out of Office
Assistant (EMSUIX32.DLL 5.0.1457.3 from the Outlook 97 CD, the NT copy that setup installs on Windows NT)
(windowsharness.o97corpus).

The assistants write server rules, so each case checks what the server holds once the assistant's OK has saved: the
Inbox's rules table rows (PR_RULE_SEQUENCE, PR_RULE_STATE, PR_RULE_USER_FLAGS, PR_RULE_PROVIDER and no other
property but the server's PR_RULE_ID), the bytes of each rule's PR_RULE_CONDITION and PR_RULE_ACTIONS as the client
sent them (the ROP formats of MS-OXCDATA 2.12 and MS-OXORULE 2.2.5), and the template messages the rules name. The
expected values come from the spec's Exchange assistants document; what it doesn't say is taken from the EMSUIX32 code
that writes it, and each case says which.

* The Out of Office Assistant is on the Tools menu of the corpus's Outlook (Tools, Out of Office Assistant...), which
  has the Rules Wizard. Its Edit Rule dialog is the Inbox Assistant's (template 201) and its Advanced dialog the same,
  so the conditions, actions and advanced conditions are run there, with the rule list's Add, Edit, Delete, Move Up,
  Move Down and the Space key that turns a rule on and off, and the window's Out of the Office state and AutoReply
  text.
* The Inbox Assistant isn't on the Tools menu once the Rules Wizard is installed (its RemoveDupInboxAsst command takes
  it off). Its cases run it as Kim does on another computer that has Outlook 97 without the Rules Wizard, logged on
  to the same mailbox (server_setup: a second Outlook 97 on the same server); the corpus's Outlook then starts with
  what it left on the server.
* Rules another client wrote are put on the server first (server_setup) and read, edited and saved by the assistant.

Every case ends as corpus cases do, in the Rules Wizard, where it makes round 3's rule A so that OK saves a rules file.
The Out of Office Assistant's rules (provider MSFT:TDX OOF Rules) aren't Inbox Assistant rules to Outlook 97, and the
Inbox Assistant's own rules, which have no provider data, aren't converted (ServerRules §7), so the Rules Wizard's
prompt to convert them is answered No.

The server keeps each rule as the client's RopModifyRules gave it, with the defaults MS-OXORULE gives a missing
property: PR_RULE_LEVEL 0 (2.2.1.3.1.6: "MUST be set to 0x00000000"), and the PR_RULE_ID it assigns.
"""

from __future__ import annotations

import struct
from typing import Callable, List, Optional, Sequence

from . import user32
from .o97corpus import (ALT, ENTER, RULES_WIZARD, Built, Case, _click_at, _click_list_item, _control, click, keys,
                        replace_text)
from .o97corpus_r3a import A

IDOK, IDCANCEL, IDYES, IDNO = 1, 2, 6, 7
DOWN, UP, DELETE_KEY, SPACE = 0x28, 0x26, 0x2E, 0x20

# ----- the windows' controls (EMSUIX32 dialog templates) -----------------------------------------------------------

# The Inbox Assistant (205) and Out of Office Assistant (206) windows
IN_OFFICE, OUT_OF_OFFICE, REPLY_TEXT = 2100, 2101, 2103
RULE_LIST, MOVE_UP, MOVE_DOWN, DELETE_RULE, EDIT_RULE, ADD_RULE, ALL_PROFILES = 2108, 2109, 2110, 2111, 2112, 2113, 2114
# The Edit Rule dialog (201)
FROM_BOX, SENT_TO_BOX, TO_ME, CC_ME, SUBJECT_BOX, BODY_BOX = 2003, 2006, 2007, 2008, 2009, 2010
EXIT, ALERT, ALERT_ACTION, DELETE, MOVE, MOVE_FOLDER, COPY, COPY_FOLDER = 2128, 2018, 2019, 2076, 2013, 2015, 2031, 2032
FORWARD, FORWARD_BOX, METHOD, REPLY, CUSTOM, CUSTOM_LIST, CUSTOM_BOX = 2028, 2033, 2166, 2025, 2043, 2088, 2044
ADVANCED = 2080
CHECK_NAMES = keys(ALT, ord("K"))
# The Advanced dialog (203)
AT_LEAST, AT_MOST, UNREAD, ATTACHMENTS, NOT_MATCH = 2045, 2046, 2081, 2049, 2082
IMPORTANCE, IMPORTANCE_LIST, SENSITIVITY, SENSITIVITY_LIST = 2157, 2004, 2161, 2160
# The Alert Actions dialog (204)
NOTIFY, ALERT_TEXT, PLAY, SOUND_FILE = 2057, 2077, 2058, 2070

# Tools, Out of Office Assistant... (O&ut of Office Assistant on the corpus Outlook's Tools menu)
OOF_ASSISTANT = [keys(ALT), keys(ord("T")), keys(ord("U"))]

# ----- the server's properties --------------------------------------------------------------------------------------

PR_SUBJECT, PR_BODY, PR_MESSAGE_CLASS = 0x0037001E, 0x1000001E, 0x001A001E
PR_IMPORTANCE, PR_SENSITIVITY = 0x00170003, 0x00360003
PR_MESSAGE_TO_ME, PR_MESSAGE_CC_ME, PR_MESSAGE_RECIPIENTS = 0x0057000B, 0x0058000B, 0x0E12000D
PR_SENDER_SEARCH_KEY, PR_SENDER_ENTRYID, PR_SEARCH_KEY, PR_ENTRYID = 0x0C1D0102, 0x0C190102, 0x300B0102, 0x0FFF0102
PR_DISPLAY_NAME, PR_DISPLAY_TYPE, PR_SENDER_NAME = 0x3001001E, 0x39000003, 0x0C1A001E
PR_MESSAGE_SIZE, PR_MESSAGE_DELIVERY_TIME, PR_MESSAGE_FLAGS = 0x0E080003, 0x0E060040, 0x0E070003
PR_ASSOCIATED, PR_OOF_STATE = 0x67AA000B, 0x661D000B
RELOP_LT, RELOP_LE, RELOP_GT, RELOP_GE, RELOP_EQ, RELOP_NE, RELOP_MEMBER_OF_DL = 0, 1, 2, 3, 4, 5, 100
BMR_EQZ, BMR_NEZ, MSGFLAG_READ, MSGFLAG_HASATTACH = 0, 1, 0x1, 0x10
LOOSE = 0x50001  # FL_SUBSTRING | FL_IGNORECASE | FL_LOOSE: the assistants' text tests
ST_ENABLED, ST_ERROR, ST_ONLY_WHEN_OOF, ST_KEEP_OOF_HIST, ST_EXIT_LEVEL = 0x1, 0x2, 0x4, 0x8, 0x10
OP_MOVE, OP_COPY, OP_REPLY, OP_OOF_REPLY, OP_DEFER_ACTION = 1, 2, 3, 4, 5
OP_FORWARD, OP_TAG, OP_DELETE = 7, 9, 10

INBOX_PROVIDER, OOF_PROVIDER = "MSFT:TDX Rules", "MSFT:TDX OOF Rules"
OOF_TEMPLATE_CLASS = "IPM.Note.Rules.OofTemplate.Microsoft"
REPLY_TEMPLATE_CLASS = "IPM.Note.Rules.ReplyTemplate.Microsoft"
PR_RULE_ID, PR_RULE_SEQUENCE, PR_RULE_STATE, PR_RULE_USER_FLAGS = 0x66740014, 0x66760003, 0x66770003, 0x66780003
PR_RULE_CONDITION, PR_RULE_ACTIONS, PR_RULE_PROVIDER, PR_RULE_NAME = 0x667900FD, 0x668000FE, 0x6681001E, 0x6682001E
PR_RULE_LEVEL, PR_RULE_PROVIDER_DATA = 0x66830003, 0x66840102
# The six properties the assistants write (Exchange assistants §3), and the two the server adds: PR_RULE_ID, and
# PR_RULE_LEVEL, which no client sent, as 0
ROW_TAGS = {PR_RULE_ID, PR_RULE_SEQUENCE, PR_RULE_STATE, PR_RULE_USER_FLAGS, PR_RULE_CONDITION, PR_RULE_ACTIONS,
            PR_RULE_PROVIDER, PR_RULE_LEVEL}


# ----- restrictions and actions as bytes ----------------------------------------------------------------------------

def tagged(tag: int, value) -> bytes:
    """A TaggedPropertyValue (MS-OXCDATA 2.11.4)."""
    from . import exstore

    w = exstore.Out()
    w.u32(tag)
    w.value(tag & 0xFFFF, value)
    return bytes(w.data)


def res(spec) -> bytes:
    """A restriction in the ROP format (MS-OXCDATA 2.12, 2-byte counts), from a spec: ("AND"/"OR", [...]),
    ("NOT", r), ("CONTENT", fuzzy, tag, value), ("PROPERTY", relop, tag, value), ("BITMASK", relop, tag, mask),
    ("EXIST", tag), ("SIZE", relop, tag, size), ("COMPAREPROPS", relop, tag1, tag2), ("SUB", tag, r),
    ("COMMENT", r or None, [(tag, value)...]), ("NONE",) (the one byte 0xFF EMSMDB32 sends for no restriction),
    ("RAW", bytes).
    A value's tag in CONTENT and PROPERTY is the assistants' own: the property's type with ID 0x0001."""
    kind = spec[0]
    if kind in ("AND", "OR"):
        return struct.pack("<BH", 0 if kind == "AND" else 1, len(spec[1])) + b"".join(map(res, spec[1]))
    if kind == "NOT":
        return b"\x02" + res(spec[1])
    if kind == "CONTENT":
        return struct.pack("<BII", 3, spec[1], spec[2]) + tagged(0x00010000 | spec[2] & 0xFFFF, spec[3])
    if kind == "PROPERTY":
        return struct.pack("<BBI", 4, spec[1], spec[2]) + tagged(0x00010000 | spec[2] & 0xFFFF, spec[3])
    if kind == "COMPAREPROPS":
        return struct.pack("<BBII", 5, spec[1], spec[2], spec[3])
    if kind == "BITMASK":
        return struct.pack("<BBII", 6, spec[1], spec[2], spec[3])
    if kind == "SIZE":
        return struct.pack("<BBII", 7, spec[1], spec[2], spec[3])
    if kind == "EXIST":
        return struct.pack("<BI", 8, spec[1])
    if kind == "SUB":
        return struct.pack("<BI", 9, spec[1]) + res(spec[2])
    if kind == "COMMENT":
        inner, values = spec[1], spec[2]
        return (struct.pack("<BB", 10, len(values)) + b"".join(tagged(t, v) for t, v in values)
                + (b"\x01" + res(inner) if inner is not None else b"\x00"))
    if kind == "NONE":
        return b"\xff"
    if kind == "RAW":
        return spec[1]
    raise ValueError(kind)


def action(kind: int, data: bytes = b"", flavor: int = 0, flags: int = 0) -> bytes:
    """One ActionBlock (MS-OXORULE 2.2.5.1): ActionLength, ActionType, ActionFlavor, ActionFlags, ActionData."""
    return struct.pack("<HBII", 9 + len(data), kind, flavor, flags) + data


def actions(*blocks: bytes) -> bytes:
    return struct.pack("<H", len(blocks)) + b"".join(blocks)


def store_eid(server, alias: str = "kim") -> bytes:
    """The mailbox's Store Object EntryID (MS-OXCDATA 2.2.4.3): flags 0, the provider UID of EMSMDB.DLL, version 0,
    flag 0, "EMSMDB.DLL" padded to 14 bytes, wrapped flags 0, the private store's wrapped provider UID, wrapped type
    0x0C, the server's short name and the mailbox's DN."""
    dn = next(e.props for e in server.directory.entries if e.props.get(0x3A00001E) == alias)[0x3003001E]
    return (bytes(4) + bytes.fromhex("38a1bb1005e5101aa1bb08002b2a56c2") + b"\0\0" + b"EMSMDB.DLL".ljust(14, b"\0")
            + bytes(4) + bytes.fromhex("1b55fa20aa6611cd9bc800aa002fc45a") + struct.pack("<I", 0x0C)
            + server.name.encode() + b"\0" + dn.encode() + b"\0")


def to_folder(server, kind: int, folder_id: int, flags: int = 0) -> bytes:
    """OP_MOVE or OP_COPY to a folder of the mailbox, as EMSMDB32 sends it (MS-OXORULE 2.2.5.1.2.1): FolderInThisStore
    1, the mailbox's store entry ID, and the folder's ServerEid (MS-OXCDATA 2.2.4.3: Ours 1, the FID, MID 0,
    instance 0)."""
    store = store_eid(server)
    return action(kind, b"\x01" + struct.pack("<H", len(store)) + store + struct.pack("<H", 21)
                  + struct.pack("<BQQI", 1, folder_id, 0, 0), flags=flags)


def template_data(folder_id: int, message_id: int) -> bytes:
    """OP_REPLY's and OP_OOF_REPLY's ActionData for a standard rule (MS-OXORULE 2.2.5.1.2.2): the template's FID and
    MID, and a ReplyTemplateGUID of all zeros."""
    return struct.pack("<QQ", folder_id, message_id) + bytes(16)


def alert_data(notify: bool, sound: str, text: str) -> bytes:
    """An alert's OP_DEFER_ACTION data (Exchange assistants §6): n, T or F, =, the sound's length in 6 characters,
    the sound, ;, the text, and a NUL."""
    return (b"n" + (b"T" if notify else b"F") + b"=" + b"%6d" % len(sound) + sound.encode() + b";" + text.encode()
            + b"\0")


def custom_data(name: bytes, command: bytes = b"") -> bytes:
    """A custom action's OP_DEFER_ACTION data: p=, the name's length in 8 characters, the name, ;, the command."""
    return b"p=" + b"%8d" % len(name) + name + b";" + command + b"\0"


# ----- the server ---------------------------------------------------------------------------------------------------

def _server(emu):
    from .o97corpus_srv import _server as found

    return found(emu)


def _store(server, alias: str = "kim"):
    return server.store(next(m for m in server.mailboxes if m.alias == alias))


def _special(server, name: str):
    from . import exstore

    return _store(server).special[exstore.SPECIAL.index(name)]


def _folder(server, name: str):
    from . import exstore

    top = _store(server).special[exstore.SPECIAL.index("Top of Information Store")]
    return next(f for f in top.children if f.name == name)


def entry(server, display_name: str) -> dict:
    """The server's directory entry with this display name (a mailbox, or the Sales Team list)."""
    return next(e.props for e in server.directory.entries if e.props.get(PR_DISPLAY_NAME) == display_name)


def person(test_tag: int, display_name: str, dl_member: bool = False):
    """A person's RES_COMMENT (Exchange assistants §4, kind 1: entry ID, display name, display type) around the test
    of their search key on `test_tag`; with `dl_member`, From an Exchange distribution list: a RES_OR of
    PR_SENDER_ENTRYID RELOP_MEMBER_OF_DL the list and the search key test."""
    def make(server):
        props = entry(server, display_name)
        test = ("PROPERTY", RELOP_EQ, test_tag, props[PR_SEARCH_KEY])
        if dl_member:
            test = ("OR", [("PROPERTY", RELOP_MEMBER_OF_DL, PR_SENDER_ENTRYID, props[PR_ENTRYID]), test])
        return ("COMMENT", test, [(0x60000003, 1), (0x00010102, props[PR_ENTRYID]), (0x0001001E, display_name),
                                  (PR_DISPLAY_TYPE, props[PR_DISPLAY_TYPE])])
    return make


def sender(display_name: str, dl_member: bool = False):
    return person(PR_SENDER_SEARCH_KEY, display_name, dl_member)


def sent_to(display_name: str):
    test = person(PR_SEARCH_KEY, display_name)
    return lambda server: ("SUB", PR_MESSAGE_RECIPIENTS, test(server))


def resolved(spec, server):
    """A spec with each function in it (a person, say) called with the server."""
    if callable(spec):
        return resolved(spec(server), server)
    if isinstance(spec, tuple):
        return tuple(resolved(s, server) for s in spec)
    if isinstance(spec, list):
        return [resolved(s, server) for s in spec]
    return spec


def subject(*words: str):
    """Subject's words: one RES_CONTENT, or a RES_OR of one for each word separated by ;, each as typed."""
    tests = [("CONTENT", LOOSE, PR_SUBJECT, w) for w in words]
    return tests[0] if len(tests) == 1 else ("OR", tests)


TO_ME_TEST = ("PROPERTY", RELOP_NE, PR_MESSAGE_TO_ME, False)
CC_ME_TEST = ("PROPERTY", RELOP_NE, PR_MESSAGE_CC_ME, False)


def advanced(test, show: int = 2):
    """The Advanced dialog's restriction in its RES_COMMENT (kind 2, "Show properties of": 2 Folder)."""
    return ("COMMENT", test, [(0x60000003, 2), (0x68010003, show)])


def rows_now(server, provider_start: str) -> List[dict]:
    """The Inbox's rules whose provider starts with `provider_start` (with case), by sequence, as copies."""
    rules = [dict(r) for r in _special(server, "Inbox").rules
             if str(r.get(PR_RULE_PROVIDER, "")).startswith(provider_start)]
    return sorted(rules, key=lambda r: (r.get(PR_RULE_SEQUENCE, 0), r.get(PR_RULE_ID, 0)))


def remember(key: str, provider_start: str = OOF_PROVIDER):
    """A step: the Inbox's rules (rows_now), its associated messages and PR_OOF_STATE as they are now, kept in
    emu.state["r6d"][key]."""
    def step(emu):
        server = _server(emu)
        inbox = _special(server, "Inbox")
        templates = [dict(m.props, mid=m.mid) for m in inbox.messages if m.props.get(PR_ASSOCIATED)]
        emu.state.setdefault("r6d", {})[key] = {"rules": rows_now(server, provider_start), "templates": templates,
                                                "oof": _store(server).__dict__.get("props", {}).get(PR_OOF_STATE)}
    return step


class Rule:
    """A rule the server should hold: its sequence, state, user flags and provider (followed by this profile's GUID
    when `client`), its condition (a spec, resolved with the server) and its actions' bytes (or a function of the
    server and what was remembered, giving them). `extra` are other properties it should have (another client's)."""

    def __init__(self, condition, acts, sequence: int = 100, state: int = ST_ENABLED | ST_ONLY_WHEN_OOF,
                 user_flags: int = 0, provider: str = OOF_PROVIDER, client: bool = False,
                 extra: Optional[dict] = None):
        self.condition, self.acts, self.sequence, self.state = condition, acts, sequence, state
        self.user_flags, self.provider, self.client, self.extra = user_flags, provider, client, extra or {}

    def but(self, **changes) -> "Rule":
        made = Rule(self.condition, self.acts)
        made.__dict__.update(self.__dict__)
        made.__dict__.update(changes)
        return made


class ActionCheck:
    """Actions whose bytes hold what the case can't make itself (another store's entry IDs, the address book's
    recipient properties): check(server, seen, the Encoded actions) gives the problems."""

    def __init__(self, check: Callable):
        self.check = check


def forward_to(display_names: Sequence[str], flavor: int):
    """One OP_FORWARD with this flavor (the Method), to these people: each recipient block (MS-OXORULE 2.2.5.1.2.4)
    has the person's directory PR_ENTRYID and PR_DISPLAY_NAME and PR_RECIPIENT_TYPE MAPI_TO."""
    def check(server, seen, got) -> List[str]:
        from . import exstore

        decoded = got.decoded
        if [(a["type"], a["flavor"], a["flags"]) for a in decoded] != [(OP_FORWARD, flavor, 0)]:
            return [f"{[(a['type'], a['flavor'], a['flags']) for a in decoded]}, not one OP_FORWARD flavor {flavor}"]
        recipients = exstore.forward_recipients(decoded[0]["data"])
        found = [(r.get(PR_ENTRYID), r.get(PR_DISPLAY_NAME), r.get(0x0C150003)) for r in recipients]
        wanted = [(entry(server, n)[PR_ENTRYID], n, 1) for n in display_names]
        return [] if found == wanted else [f"recipients {found}, not {wanted}"]
    return ActionCheck(check)


def to_personal_folder(kind: int):
    """One OP_MOVE or OP_COPY to a folder of Personal Folders: FolderInThisStore 0, the PST's store entry ID (MSPST's,
    naming mspst.dll) and the folder's entry ID, as MAPI gave them."""
    def check(server, seen, got) -> List[str]:
        decoded = got.decoded
        if [(a["type"], a["flavor"], a["flags"], a.get("in_this_store")) for a in decoded] != [(kind, 0, 0, 0)]:
            return [f"{decoded}, not one action {kind} outside this store"]
        a = decoded[0]
        if b"mspst.dll" not in a["store_eid"].lower() or len(a["folder_eid"]) < 20:
            return [f"store entry ID {a['store_eid']!r} or folder entry ID {a['folder_eid']!r} isn't Personal Folders'"]
        return []
    return ActionCheck(check)


def rule_problems(server, got: dict, want: Rule, seen: dict) -> List[str]:
    problems = []
    tags = set(got) - set(want.extra)
    if tags != ROW_TAGS:
        problems.append(f"the row's properties differ by {sorted(hex(t) for t in tags ^ ROW_TAGS)}")
    for tag, value in [(PR_RULE_LEVEL, 0)] + list(want.extra.items()) + [
            (PR_RULE_SEQUENCE, want.sequence), (PR_RULE_STATE, want.state), (PR_RULE_USER_FLAGS, want.user_flags)]:
        if got.get(tag) != value:
            problems.append(f"{tag:#010x} is {got.get(tag)!r}, not {value!r}")
    provider = str(got.get(PR_RULE_PROVIDER))
    if want.client:
        if not (provider.startswith(want.provider) and len(provider) == len(want.provider) + 32):
            problems.append(f"provider {provider!r} isn't {want.provider!r} with the profile's GUID")
    elif provider != want.provider:
        problems.append(f"provider {provider!r}, not {want.provider!r}")
    condition = res(resolved(want.condition, server))
    if got[PR_RULE_CONDITION].raw != condition:
        problems.append(f"condition {got[PR_RULE_CONDITION].raw.hex()}, not {condition.hex()} "
                        f"({got[PR_RULE_CONDITION].decoded})")
    if isinstance(want.acts, ActionCheck):
        return problems + [f"actions: {p}" for p in want.acts.check(server, seen, got[PR_RULE_ACTIONS])]
    acts = want.acts(server, seen) if callable(want.acts) else want.acts
    if got[PR_RULE_ACTIONS].raw != acts:
        problems.append(f"actions {got[PR_RULE_ACTIONS].raw.hex()}, not {acts.hex()} ({got[PR_RULE_ACTIONS].decoded})")
    return problems


def holds(key: str, *want: Rule, oof: Optional[bool] = None, templates: Optional[Callable] = None,
          kept_to_end: bool = True, provider_start: str = OOF_PROVIDER, messages: Optional[list] = None):
    """A check: the rules remembered at `key` (remember) are `want`, in sequence order, each checked by
    rule_problems; with `oof`, PR_OOF_STATE then; with `templates(server, seen)`, its problems with the associated
    messages; with `messages`, the messages Outlook showed. With `kept_to_end`, the same rules are still on the server
    when the case is done (the Rules Wizard's OK leaves another provider's rules alone)."""
    def check(emu, built: Built) -> List[str]:
        seen = emu.state.get("r6d", {}).get(key)
        if seen is None:
            return [f"nothing was remembered at {key!r}"]
        server = _server(emu)
        got = seen["rules"]
        problems = []
        if len(got) != len(want):
            problems.append(f"{len(got)} rules, not {len(want)}: " + "; ".join(
                f"{r.get(PR_RULE_SEQUENCE)} {r.get(PR_RULE_STATE):#x} {r.get(PR_RULE_PROVIDER)} "
                f"{r[PR_RULE_CONDITION].decoded} {r[PR_RULE_ACTIONS].decoded}" for r in got))
        else:
            for i, (g, w) in enumerate(zip(got, want)):
                problems += [f"rule {i + 1}: {p}" for p in rule_problems(server, g, w, seen)]
        if oof is not None and bool(seen["oof"]) != oof:
            problems.append(f"PR_OOF_STATE is {seen['oof']!r}, not {oof}")
        if templates is not None:
            problems += templates(server, seen)
        if messages is not None and built.messages != messages:
            problems.append(f"Outlook showed {built.messages}, not {messages}")
        if kept_to_end and rows_now(server, provider_start) != got:
            problems.append("the rules changed after the assistant saved them")
        return problems
    return check


def template_of(seen: dict, message_class: str) -> Optional[dict]:
    found = [t for t in seen["templates"] if t.get(PR_MESSAGE_CLASS) == message_class]
    return found[-1] if found else None


# ----- steps --------------------------------------------------------------------------------------------------------

def check_box(ident: int):
    """A step: click a check box or radio button of the active window, on its box."""
    return lambda emu: _click_at(emu, _control(emu, ident), 4, 4)


def fill(ident: int, text: str) -> List[Callable]:
    """Steps: click into a box and type over what it holds."""
    return replace_text(ident, text)


def pick(ident: int, index: int):
    """A step: choose item `index` of the active window's combo box, as the user's click does (CBN_SELCHANGE)."""
    def step(emu):
        box = _control(emu, ident)
        user32.send(emu, box, 0x014E, index, 0)  # CB_SETCURSEL
        parent = user32.windows(emu)[box].parent
        user32.send(emu, parent, 0x0111, (1 << 16) | ident, box)  # WM_COMMAND, CBN_SELCHANGE
    return step


def select_rule(index: int):
    """A step: click rule `index` of the assistant's rule list, on its conditions."""
    return lambda emu: _click_list_item(emu, _control(emu, RULE_LIST), index, x=60)


def flat(*steps) -> List[Callable]:
    return [s for step in steps for s in (step if isinstance(step, list) else [step])]


def edit_rule(*steps) -> List[Callable]:
    """Steps: Add Rule..., `steps` in the Edit Rule dialog, and its OK."""
    return [click(ADD_RULE)] + flat(*steps) + [click(IDOK)]


def subject_rule(word: str, *more) -> List[Callable]:
    """Add Rule... with Subject `word`, Delete, and `more` steps before its OK."""
    return edit_rule(fill(SUBJECT_BOX, word), check_box(DELETE), *more)


CONVERT_NO = [click(3302), click(IDOK)]  # the Rules Wizard's prompt to convert Inbox Assistant rules: No, OK


def oof_case(name: str, covers: str, steps: Sequence, check: Callable, answers: Optional[dict] = None,
             server_setup: Optional[Callable] = None, before: Sequence = (), after: Sequence = (),
             convert: bool = False, provider_start: str = OOF_PROVIDER) -> Case:
    """Tools, Out of Office Assistant..., `steps` in its window, OK, and the server's rules remembered as "saved";
    `after` (steps back in Outlook); then the Rules Wizard (with `convert`, answering No to converting Inbox
    Assistant rules), where rule A is made and saved."""
    return Case(name, "Options", covers, [A], start=list(before) + OOF_ASSISTANT + flat(*steps) + [
        click(IDOK), remember("saved", provider_start)] + list(after) + RULES_WIZARD + (CONVERT_NO if convert else []),
        check=check, answers=answers or {}, server_setup=server_setup)


def to_wastebasket(server, seen) -> bytes:
    """Delete in the Inbox and Out of Office Assistants: OP_MOVE to Deleted Items with flags 1 (§6)."""
    return actions(to_folder(server, OP_MOVE, _special(server, "Deleted Items").fid, flags=1))


OOF_DELETE_STATE = ST_ENABLED | ST_ONLY_WHEN_OOF | ST_EXIT_LEVEL


# ----- the Out of Office state and the AutoReply rule -----------------------------------------------------------------

def _autoreply(server, seen) -> bytes:
    template = template_of(seen, OOF_TEMPLATE_CLASS)
    return actions(action(OP_OOF_REPLY, template_data(_special(server, "Inbox").fid, template["mid"])))


def text_is(text: str):
    def problems(server, seen):
        template = template_of(seen, OOF_TEMPLATE_CLASS)
        if template is None:
            return ["no AutoReply template"]
        return [] if template.get(PR_BODY) == text else [f"the template's PR_BODY is {template.get(PR_BODY)!r}"]
    return problems


AUTOREPLY = Rule(("NONE",), _autoreply, sequence=50, state=ST_ENABLED | ST_ONLY_WHEN_OOF | ST_KEEP_OOF_HIST,
                 user_flags=2)


def _oof_state_cases() -> List[Case]:
    return [
        oof_case("R6D_Oof_OutOfOffice_Reply", "the Out of Office Assistant: \"I am currently Out of the Office\" and "
                 "the AutoReply text; OK sets PR_OOF_STATE and saves the AutoReply rule (sequence 50, state 0xD, user "
                 "flags 2, no condition, OP_OOF_REPLY naming an IPM.Note.Rules.OofTemplate.Microsoft template whose "
                 "PR_BODY is the text: Exchange assistants §7)",
                 [check_box(OUT_OF_OFFICE)] + fill(REPLY_TEXT, "I am away until Monday"),
                 holds("saved", AUTOREPLY, oof=True, templates=text_is("I am away until Monday"))),
    ]


# ----- the Edit Rule dialog's conditions ---------------------------------------------------------------------------

def _condition_cases() -> List[Case]:
    def one(name, covers, steps, condition):
        return oof_case(name, covers, [edit_rule(*steps, check_box(DELETE))],
                        holds("saved", Rule(condition, to_wastebasket, state=OOF_DELETE_STATE)))

    return [
        one("R6D_Oof_Subject", "Subject \"hello\" and Delete: RES_CONTENT 0x50001 on PR_SUBJECT (§4); Delete is "
            "OP_MOVE to Deleted Items with flags 1, and the state ST_ENABLED, ST_ONLY_WHEN_OOF and ST_EXIT_LEVEL "
            "(§3, §7)",
            [fill(SUBJECT_BOX, "hello")], subject("hello")),
        one("R6D_Oof_Subject_Words", "Subject \"hello; world\": a RES_OR of one RES_CONTENT for each word, as typed",
            [fill(SUBJECT_BOX, "hello; world")], subject("hello", " world")),
        one("R6D_Oof_Body", "Message body \"text\": RES_CONTENT 0x50001 on PR_BODY", [fill(BODY_BOX, "text")],
            ("CONTENT", LOOSE, PR_BODY, "text")),
        one("R6D_Oof_ToMe", "Sent directly to me: PR_MESSAGE_TO_ME RELOP_NE false", [check_box(TO_ME)], TO_ME_TEST),
        one("R6D_Oof_CcMe", "Copied (Cc) to me: PR_MESSAGE_CC_ME RELOP_NE false", [check_box(CC_ME)], CC_ME_TEST),
        one("R6D_Oof_ToAndCcMe", "both: a RES_OR of the Cc test and then the To test", [check_box(TO_ME),
            check_box(CC_ME)], ("OR", [CC_ME_TEST, TO_ME_TEST])),
        one("R6D_Oof_From", "From Bob (Check Names): the person comment (kind 1) around PR_SENDER_SEARCH_KEY RELOP_EQ "
            "his search key", [fill(FROM_BOX, "Bob"), CHECK_NAMES], sender("Bob Jones")),
        one("R6D_Oof_From_List", "From the Sales Team, an Exchange distribution list: the comment around a RES_OR of "
            "PR_SENDER_ENTRYID RELOP_MEMBER_OF_DL the list and the search key test",
            [fill(FROM_BOX, "Sales"), CHECK_NAMES], sender("Sales Team", dl_member=True)),
        one("R6D_Oof_From_Two", "From Bob and the Sales Team: a RES_OR of the two people's comments",
            [fill(FROM_BOX, "Bob; Sales"), CHECK_NAMES],
            lambda server: ("OR", [sender("Bob Jones")(server), sender("Sales Team", dl_member=True)(server)])),
        one("R6D_Oof_SentTo", "Sent To Bob: RES_SUB on PR_MESSAGE_RECIPIENTS around his comment and PR_SEARCH_KEY",
            [fill(SENT_TO_BOX, "Bob"), CHECK_NAMES], sent_to("Bob Jones")),
        one("R6D_Oof_SentTo_List", "Sent To the Sales Team: the list's search key, with no membership test",
            [fill(SENT_TO_BOX, "Sales"), CHECK_NAMES], sent_to("Sales Team")),
        one("R6D_Oof_SentTo_Or_ToMe", "Sent To Bob or Sent directly to me: a RES_OR of the To test and then the "
            "recipient test", [fill(SENT_TO_BOX, "Bob"), CHECK_NAMES, check_box(TO_ME)],
            lambda server: ("OR", [TO_ME_TEST, sent_to("Bob Jones")(server)])),
        one("R6D_Oof_Anded", "Subject, From and Sent directly to me: a RES_AND in that order",
            [fill(SUBJECT_BOX, "hello"), fill(FROM_BOX, "Bob"), CHECK_NAMES, check_box(TO_ME)],
            lambda server: ("AND", [subject("hello"), sender("Bob Jones")(server), TO_ME_TEST])),
    ]


# ----- the Edit Rule dialog's actions ------------------------------------------------------------------------------

WAVE = "C:\\DING.WAV"


def _wave(emu):
    """A step: a wave file, C:\\DING.WAV, as the Alert Actions dialog's sound (OK refuses a file it can't play)."""
    emu.files[WAVE] = bytearray(b"RIFF\x24\0\0\0WAVEfmt ")


def choose_folder(*path: str):
    """A step: in the extension's folder dialog (its tree, 3612), open each folder of `path` (an item whose name
    starts with it), select the last, and OK, as the user's clicks do."""
    def step(emu):
        from . import treeview

        win = user32.windows(emu)[_control(emu, 3612)]
        tree = treeview._tree(emu, win)
        handles, handle = tree["top"], 0
        for name in path:
            found = [h for h in handles if treeview.text_of(emu, win, h).startswith(name.encode("latin-1"))]
            if not found:
                raise LookupError(f"{name!r} isn't in {[treeview.text_of(emu, win, h) for h in handles]}")
            handle = found[0]
            treeview.expand(emu, win, handle, treeview.TVE_EXPAND, user=True)
            handles = tree["items"][handle].children
        treeview.select(emu, win, treeview.TVGN_CARET, handle, treeview.TVC_BYMOUSE)
        _click_at(emu, _control(emu, IDOK), 2, 2)
    return step


MAILBOX = ("Microsoft Exchange", "Mailbox - ")


def _reply_check(server, seen, got) -> List[str]:
    """One OP_REPLY, flavor 0, naming the reply template by the Inbox's FID and its MID, then 16 bytes of
    ReplyTemplateGUID (MS-OXORULE 2.2.5.1.2.2), which aren't checked here."""
    template = template_of(seen, REPLY_TEMPLATE_CLASS)
    if template is None:
        return ["no reply template"]
    raw = got.raw
    head = actions(action(OP_REPLY, template_data(_special(server, "Inbox").fid, template["mid"])))
    if len(raw) != len(head) or raw[:len(head) - 16] != head[:len(head) - 16]:
        return [f"{raw.hex()}, not {head[:len(head) - 16].hex()} and a GUID"]
    return []


_reply_template = ActionCheck(_reply_check)


def _action_cases() -> List[Case]:
    hello = fill(SUBJECT_BOX, "hello")
    forward = [check_box(FORWARD)] + fill(FORWARD_BOX, "Bob") + [CHECK_NAMES]

    def one(name, covers, steps, acts, state=ST_ENABLED | ST_ONLY_WHEN_OOF, client=False, answers=None, **more):
        return oof_case(name, covers, [edit_rule(hello, *steps)],
                        holds("saved", Rule(subject("hello"), acts, state=state, client=client), **more),
                        answers=answers)

    return [
        one("R6D_Oof_Move_Projects", "Move to Projects in the mailbox: OP_MOVE with the mailbox's store entry ID and "
            "the folder's ServerEid, flags 0; a move doesn't end the rules (no ST_EXIT_LEVEL)",
            [check_box(MOVE), click(MOVE_FOLDER), choose_folder(*MAILBOX, "Projects")],
            lambda server, seen: actions(to_folder(server, OP_MOVE, _folder(server, "Projects").fid))),
        one("R6D_Oof_Copy_Projects", "Copy to Projects: OP_COPY, flags 0",
            [check_box(COPY), click(COPY_FOLDER), choose_folder(*MAILBOX, "Projects")],
            lambda server, seen: actions(to_folder(server, OP_COPY, _folder(server, "Projects").fid))),
        one("R6D_Oof_Move_Personal", "Move to Personal Folders' Archive: OP_MOVE outside the store, with MSPST's store "
            "and folder entry IDs; the rule needs this computer, so the provider has the profile's GUID",
            [check_box(MOVE), click(MOVE_FOLDER), choose_folder("Microsoft Exchange", "Personal Folders", "Archive")],
            to_personal_folder(OP_MOVE), client=True),
        one("R6D_Oof_Forward_Standard", "Forward to Bob, Method Standard: OP_FORWARD flavor 0 with Bob's recipient "
            "block", forward + [pick(METHOD, 0)], forward_to(["Bob Jones"], 0)),
        one("R6D_Oof_Forward_Intact", "Method Leave message intact: OP_FORWARD flavor 3 (FWD_PRESERVE_SENDER | "
            "FWD_DO_NOT_MUNGE_MSG)", forward + [pick(METHOD, 1)], forward_to(["Bob Jones"], 3)),
        one("R6D_Oof_Forward_Attachment", "Method Insert message as an attachment: OP_FORWARD flavor 4 "
            "(FWD_AS_ATTACHMENT)", forward + [pick(METHOD, 2)], forward_to(["Bob Jones"], 4)),
        one("R6D_Oof_Forward_Exit", "Forward and \"Do not process subsequent rules\": ST_EXIT_LEVEL added",
            forward + [check_box(EXIT)], forward_to(["Bob Jones"], 0),
            state=ST_ENABLED | ST_ONLY_WHEN_OOF | ST_EXIT_LEVEL),
        one("R6D_Oof_Alert_Text", "Alert with, Action..., text \"Hello\": OP_DEFER_ACTION nT=, a sound of length 0, "
            "and the text; the provider has the profile's GUID",
            [check_box(ALERT), click(ALERT_ACTION)] + fill(ALERT_TEXT, "Hello") + [click(IDOK)],
            actions(action(OP_DEFER_ACTION, alert_data(True, "", "Hello"))), client=True),
        one("R6D_Oof_Alert_Sound", "Alert with a sound and no notification: nF=, the sound's path, and no text",
            [_wave, check_box(ALERT), click(ALERT_ACTION), check_box(NOTIFY), check_box(PLAY)]
            + fill(SOUND_FILE, WAVE) + [click(IDOK)],
            actions(action(OP_DEFER_ACTION, alert_data(False, WAVE, ""))), client=True),
        one("R6D_Oof_Custom", "Custom, AdContac's action: OP_DEFER_ACTION p=, the length in 8 characters of its name "
            "under the Custom Actions key (AddSenderToContacts), the name and ;",
            [check_box(CUSTOM), pick(CUSTOM_LIST, 0)],
            actions(action(OP_DEFER_ACTION, custom_data(b"AddSenderToContacts"))), client=True),
        one("R6D_Oof_Reply_Template", "Reply with, Template...: an IPM.Note.Rules.ReplyTemplate.Microsoft message in "
            "the Inbox, written in Outlook's message window and saved, and OP_REPLY naming it",
            [check_box(REPLY), keys(ALT, ord("M")), keys(ALT, ord("J")), typed_text("Away"), keys(0x09),
             typed_text("Back soon"), keys(0x1B)], _reply_template, answers={"save changes": IDYES},
            templates=lambda server, seen: [] if (template_of(seen, REPLY_TEMPLATE_CLASS) or {}).get(0x0E1D001E)
            == "Away" else [f"the reply template is {template_of(seen, REPLY_TEMPLATE_CLASS)}"]),
    ]


def typed_text(text: str):
    return lambda emu: user32.type_text(emu, text)


# ----- the rule list: order, on and off, delete, edit, cancel -------------------------------------------------------

def gone(word: str) -> Rule:
    """"Subject <word>, Delete" as the Out of Office Assistant saves it."""
    return Rule(subject(word), to_wastebasket, state=OOF_DELETE_STATE)


def _list_cases() -> List[Case]:
    alpha, beta = subject_rule("alpha"), subject_rule("beta")
    return [
        oof_case("R6D_Oof_Two_Rules", "two rules added, alpha then beta: a new rule goes at the top of the list, and "
                 "OK numbers the list from the top, 100 and then 105", [alpha, beta],
                 holds("saved", gone("beta"), gone("alpha").but(sequence=105))),
        oof_case("R6D_Oof_Move_Down", "Move Down on the top rule (beta): alpha 100, beta 105",
                 [alpha, beta, select_rule(0), click(MOVE_DOWN)],
                 holds("saved", gone("alpha"), gone("beta").but(sequence=105))),
        oof_case("R6D_Oof_Move_Up", "Move Up on the second rule (alpha): alpha 100, beta 105",
                 [alpha, beta, select_rule(1), click(MOVE_UP)],
                 holds("saved", gone("alpha"), gone("beta").but(sequence=105))),
        oof_case("R6D_Oof_Space_Off", "Space on a rule turns it off: ST_ENABLED cleared",
                 [alpha, select_rule(0), keys(SPACE)], holds("saved", gone("alpha").but(state=OOF_DELETE_STATE & ~1))),
        oof_case("R6D_Oof_Space_Twice", "Space twice turns it back on",
                 [alpha, select_rule(0), keys(SPACE), keys(SPACE)],
                 holds("saved", gone("alpha"))),
        oof_case("R6D_Oof_Delete_Key", "the Delete key on the top rule: \"Are you sure you wish to delete the rule?\" "
                 "Yes; alpha is left with the sequence it had, 105 (a delete doesn't number the list again)",
                 [alpha, beta, select_rule(0), keys(DELETE_KEY)],
                 holds("saved", gone("alpha").but(sequence=105),
                       messages=["Are you sure you wish to delete the rule?"])),
        oof_case("R6D_Oof_Delete_Rule", "Delete Rule on the second rule, Yes: beta is left",
                 [alpha, beta, select_rule(1), click(DELETE_RULE)],
                 holds("saved", gone("beta"), messages=["Are you sure you wish to delete the rule?"])),
        oof_case("R6D_Oof_Delete_Rule_No", "Delete Rule, No: both rules saved",
                 [alpha, beta, select_rule(1), click(DELETE_RULE)],
                 holds("saved", gone("beta"), gone("alpha").but(sequence=105)),
                 answers={"delete the rule": IDNO}),
        oof_case("R6D_Oof_Edit_Rule", "Edit Rule... on a rule just added, its subject changed to gamma",
                 [alpha, select_rule(0), click(EDIT_RULE)] + fill(SUBJECT_BOX, "gamma") + [click(IDOK)],
                 holds("saved", gone("gamma"))),
        oof_case("R6D_Oof_No_Condition", "a rule with Delete and no condition: \"This rule will fire for all incoming "
                 "messages.  Is this what you want?\" Yes", [edit_rule(check_box(DELETE))],
                 holds("saved", Rule(("NONE",), to_wastebasket, state=OOF_DELETE_STATE),
                       messages=["This rule will fire for all incoming messages.  Is this what you want?"])),
        Case("R6D_Oof_Cancel", "Options", "a rule added and the Out of Office Assistant's Cancel: \"Some rules have "
             "been modified, but have not yet been saved, do you really wish to discard your changes?\" Yes; the "
             "server has no rules", [A], start=OOF_ASSISTANT + subject_rule("alpha") + [
                 click(IDCANCEL), remember("saved")] + RULES_WIZARD, check=holds("saved")),
        oof_case("R6D_Oof_Saved_Then_Edited", "a rule saved with OK; the assistant opened again, the rule edited "
                 "(subject gamma) and turned off with Space, OK: the row is changed in place, keeping its sequence",
                 [alpha, click(IDOK)] + OOF_ASSISTANT + [select_rule(0), click(EDIT_RULE)]
                 + fill(SUBJECT_BOX, "gamma") + [click(IDOK), select_rule(0), keys(SPACE)],
                 holds("saved", gone("gamma").but(state=OOF_DELETE_STATE & ~1))),
        oof_case("R6D_Oof_Saved_Then_Deleted", "two rules saved; the assistant opened again and the top one deleted: "
                 "alpha is left with sequence 105", [alpha, beta, click(IDOK)] + OOF_ASSISTANT
                 + [select_rule(0), click(DELETE_RULE)], holds("saved", gone("alpha").but(sequence=105))),
    ]


# ----- the Advanced dialog --------------------------------------------------------------------------------------------

SELECTED_FORMS, FOLDER, DOCUMENT = 1, 2, 3  # "Show properties of" (0x68010003)
FL_PREFIX_LOOSE = 0x00040002


def _in_active(cls: str, x: int = 4, y: int = 4):
    """A step: click the active window's first control of class `cls`."""
    def step(emu):
        windows = user32.windows(emu)
        dialog = windows[user32.GetActiveWindow(emu)]
        control = next(c for c in dialog.children if windows[c].cls.name.upper() == cls)
        _click_at(emu, control, x, y)
    return step


def _library(name: bytes):
    """A step: choose the forms library `name` in Select Forms' combo box, as the user's click does."""
    def step(emu):
        windows = user32.windows(emu)
        dialog = windows[user32.GetActiveWindow(emu)]
        combo = next(c for c in dialog.children if windows[c].cls.name.upper() == "COMBOBOX")
        items = [item[0] for item in windows[combo].control["items"]]
        if name not in items:
            raise LookupError(f"{name!r} isn't in {items}")
        user32.send(emu, combo, 0x014E, items.index(name), 0)  # CB_SETCURSEL
        user32.send(emu, windows[combo].parent, 0x0111, (1 << 16) | windows[combo].menu, combo)  # CBN_SELCHANGE
    return step


def _close(emu):
    """A step: the Select Forms dialog's Close button."""
    windows = user32.windows(emu)
    dialog = user32.GetActiveWindow(emu)
    _click_at(emu, next(h for h, w in windows.items() if w.parent == dialog and w.text == b"Close"), 2, 2)


def forms_of(names: str, *classes: str):
    """The selected forms' comment (kind 3) with their names, around a FL_PREFIX_LOOSE test of each class."""
    tests = [("CONTENT", FL_PREFIX_LOOSE, PR_MESSAGE_CLASS, c) for c in classes]
    return ("COMMENT", tests[0] if len(tests) == 1 else ("OR", tests), [(0x60000003, 3), (0x0001001E, names)])


def _advanced_cases() -> List[Case]:
    def one(name, covers, steps, test, before=(), show=SELECTED_FORMS):
        return oof_case(name, covers, [edit_rule(*before, click(ADVANCED), *steps, click(IDOK), check_box(DELETE))],
                        holds("saved", Rule(test(advanced) if callable(test) else advanced(test, show),
                                            to_wastebasket, state=OOF_DELETE_STATE)))

    size = lambda op, kb: ("PROPERTY", op, PR_MESSAGE_SIZE, kb)
    attachments = ("BITMASK", BMR_NEZ, PR_MESSAGE_FLAGS, MSGFLAG_HASATTACH)
    return [
        one("R6D_Oof_Advanced_AtLeast", "Advanced, Size At least 5 K: PR_MESSAGE_SIZE RELOP_GE 5 * 1024 - 1023, in the "
            "Advanced comment (kind 2) with \"Show properties of\" Selected forms (1)", fill(AT_LEAST, "5"),
            size(RELOP_GE, 5 * 1024 - 1023)),
        one("R6D_Oof_Advanced_AtMost", "Size At most 5 K: RELOP_LE 5 * 1024", fill(AT_MOST, "5"),
            size(RELOP_LE, 5 * 1024)),
        one("R6D_Oof_Advanced_Attachments", "Only items with attachments: RES_BITMASK BMR_NEZ MSGFLAG_HASATTACH on "
            "PR_MESSAGE_FLAGS", [check_box(ATTACHMENTS)], attachments),
        one("R6D_Oof_Advanced_Range", "both sizes and attachments: a RES_AND in that order",
            fill(AT_LEAST, "5") + fill(AT_MOST, "9") + [check_box(ATTACHMENTS)],
            ("AND", [size(RELOP_GE, 5 * 1024 - 1023), size(RELOP_LE, 9 * 1024), attachments])),
        one("R6D_Oof_Advanced_Importance_High", "Importance, High (the list's first choice): PR_IMPORTANCE RELOP_EQ 2",
            [check_box(IMPORTANCE)], ("PROPERTY", RELOP_EQ, PR_IMPORTANCE, 2)),
        one("R6D_Oof_Advanced_Importance_Low", "Importance, Low: RELOP_EQ 0",
            [check_box(IMPORTANCE), pick(IMPORTANCE_LIST, 2)], ("PROPERTY", RELOP_EQ, PR_IMPORTANCE, 0)),
        one("R6D_Oof_Advanced_Importance_Normal", "Importance, Normal: RELOP_EQ 1",
            [check_box(IMPORTANCE), pick(IMPORTANCE_LIST, 1)], ("PROPERTY", RELOP_EQ, PR_IMPORTANCE, 1)),
        one("R6D_Oof_Advanced_Sensitivity", "Sensitivity, Confidential (the fourth choice): PR_SENSITIVITY RELOP_EQ 3",
            [check_box(SENSITIVITY), pick(SENSITIVITY_LIST, 3)], ("PROPERTY", RELOP_EQ, PR_SENSITIVITY, 3)),
        one("R6D_Oof_Advanced_Sensitivity_Personal", "Sensitivity, Personal: RELOP_EQ 1",
            [check_box(SENSITIVITY), pick(SENSITIVITY_LIST, 1)], ("PROPERTY", RELOP_EQ, PR_SENSITIVITY, 1)),
        one("R6D_Oof_Advanced_Not_Match", "Subject hello and, in the Advanced dialog, attachments and \"Only items "
            "that do not match these conditions\": RES_NOT around the RES_AND of the subject and the Advanced comment",
            [check_box(ATTACHMENTS), check_box(NOT_MATCH)],
            lambda adv: ("NOT", ("AND", [subject("hello"), adv(attachments, SELECTED_FORMS)])),
            before=fill(SUBJECT_BOX, "hello")),
        one("R6D_Oof_Advanced_Document", "\"Show properties of\" Document: the extension's own forms, Document and "
            "Post, in the selected forms' comment, and 3", [keys(ALT, ord("D"))],
            lambda adv: adv(forms_of("Document;Post", "IPM.Document", "IPM.POST"), DOCUMENT)),
        one("R6D_Oof_Advanced_Form", "Forms..., Application Forms, its first form, Add, Close: the selected forms' "
            "comment around a prefix test of its class. The local forms registry also holds Outlook's own forms, and "
            "the first by name is Accept Meeting Response (IPM.Schedule.Meeting.Resp.Pos)",
            [keys(ALT, ord("F")), _library(b"Application Forms"), _in_active("WMSUIVLB"), keys(ALT, ord("A")), _close],
            lambda adv: adv(forms_of("Accept Meeting Response", "IPM.Schedule.Meeting.Resp.Pos"), SELECTED_FORMS)),
    ]


# ----- the Out of Office state, again ---------------------------------------------------------------------------------

def _oof_on(server) -> None:
    """A server_setup: Kim's mailbox Out of the Office (PR_OOF_STATE true), as another client set it."""
    _store(server).__dict__.setdefault("props", {})[PR_OOF_STATE] = True


def _templates_of(message_class: str, *bodies: str):
    def problems(server, seen):
        found = [t.get(PR_BODY) for t in seen["templates"] if t.get(PR_MESSAGE_CLASS) == message_class]
        return [] if found == list(bodies) else [f"the {message_class} templates' PR_BODY are {found}"]
    return problems


def _answer(fragment: str, answer: int):
    """A profile_setup that changes nothing in the profile but starts Outlook afresh, with this answer to a message
    it shows as it starts (the case's own answers are given only after the start)."""
    def setup(emu):
        emu.message_answers[fragment] = answer
    return setup


def _more_oof_cases() -> List[Case]:
    away = [check_box(OUT_OF_OFFICE)] + fill(REPLY_TEXT, "Away")
    return [
        oof_case("R6D_Oof_Back_In_Office", "Out of the Office with a text, OK; opened again, \"I am currently In the "
                 "Office\", OK: PR_OOF_STATE false, and the AutoReply rule and its template left as they were",
                 away + [click(IDOK)] + OOF_ASSISTANT + [check_box(IN_OFFICE)],
                 holds("saved", AUTOREPLY, oof=False, templates=_templates_of(OOF_TEMPLATE_CLASS, "Away"))),
        oof_case("R6D_Oof_Text_Changed", "the AutoReply text changed on a second visit: the same template, its PR_BODY "
                 "the new text, and the rule unchanged",
                 away + [click(IDOK)] + OOF_ASSISTANT + fill(REPLY_TEXT, "Back on Monday"),
                 holds("saved", AUTOREPLY, oof=True, templates=_templates_of(OOF_TEMPLATE_CLASS, "Back on Monday"))),
        oof_case("R6D_Oof_No_Text", "Out of the Office with no AutoReply text: PR_OOF_STATE true, and the AutoReply "
                 "rule still saved, its template's PR_BODY empty", [check_box(OUT_OF_OFFICE)],
                 holds("saved", AUTOREPLY, oof=True, templates=_templates_of(OOF_TEMPLATE_CLASS, ""))),
        oof_case("R6D_Oof_In_Office_Text", "a text typed but \"In the Office\" left: PR_OOF_STATE stays false and "
                 "the AutoReply rule is saved", fill(REPLY_TEXT, "Away"),
                 holds("saved", AUTOREPLY, oof=False, templates=_templates_of(OOF_TEMPLATE_CLASS, "Away"))),
        oof_case("R6D_Oof_Rule_And_Reply", "a rule and the AutoReply text: the AutoReply rule (50) before the rule "
                 "(100)", away + subject_rule("alpha"),
                 holds("saved", AUTOREPLY, gone("alpha"), oof=True)),
        Case("R6D_Oof_On_At_Start_Yes", "Options", "Outlook started with the mailbox Out of the Office: \"Out of "
             "Office is currently on.  Would you like to turn it off?\" Yes clears PR_OOF_STATE", [A],
             start=[remember("saved")] + RULES_WIZARD, server_setup=_oof_on,
             profile_setup=_answer("turn it off", IDYES),
             check=holds("saved", oof=False,
                         messages=["Out of Office is currently on.  Would you like to turn it off?"])),
        Case("R6D_Oof_On_At_Start_No", "Options", "the same, No: PR_OOF_STATE stays true", [A],
             start=[remember("saved")] + RULES_WIZARD, server_setup=_oof_on,
             profile_setup=_answer("turn it off", IDNO),
             check=holds("saved", oof=True)),
    ]


# ----- rules another client wrote -----------------------------------------------------------------------------------

OTHER_GUID = "0123456789ABCDEF0123456789ABCDEF"


def other_rules(*made: Callable):
    """A server_setup: rules in Kim's Inbox as another client wrote them, each made by a function of the server
    giving (condition bytes, actions bytes, other properties)."""
    def setup(server):
        from . import exstore

        rows = []
        for make in made:
            condition, acts, props = make(server)
            try:
                decoded = exstore.read_restriction(exstore.In(condition))
            except Exception:
                decoded = None
            try:
                acted = exstore.read_actions(exstore.In(acts))
            except Exception:
                acted = None
            rows.append({PR_RULE_SEQUENCE: 100, PR_RULE_STATE: OOF_DELETE_STATE, PR_RULE_USER_FLAGS: 0,
                         PR_RULE_LEVEL: 0, PR_RULE_PROVIDER: OOF_PROVIDER,
                         PR_RULE_CONDITION: exstore.Encoded(condition, decoded),
                         PR_RULE_ACTIONS: exstore.Encoded(acts, acted), **props})
        _store(server).add_rules(_special(server, "Inbox"), rows)
    return setup


def row(condition, acts=to_wastebasket, props: Optional[dict] = None):
    """A rule for other_rules: a condition spec, actions (bytes or a function of the server and {}), and other
    properties."""
    return lambda server: (res(resolved(condition, server)), acts(server, {}) if callable(acts) else acts,
                           dict(props or {}))


NAMED = {PR_RULE_NAME: "Away rule", PR_RULE_PROVIDER_DATA: b"\x01\x00\x00\x00"}


def _other_cases() -> List[Case]:
    hello = row(subject("hello"), props=NAMED)
    kept = gone("hello").but(extra=NAMED)
    return [
        oof_case("R6D_Oof_Other_Kept", "another client's rule with PR_RULE_NAME and PR_RULE_PROVIDER_DATA, the "
                 "assistant opened and OK with nothing changed: the row is left as it was", [],
                 holds("saved", kept), server_setup=other_rules(hello)),
        oof_case("R6D_Oof_Other_Edited", "the same rule edited (subject gamma): what is sent for it, and whether its "
                 "name and provider data stay", [select_rule(0), click(EDIT_RULE)] + fill(SUBJECT_BOX, "gamma")
                 + [click(IDOK)], holds("saved", gone("gamma").but(extra=NAMED)), server_setup=other_rules(hello)),
        oof_case("R6D_Oof_Other_Off_On", "another client's rule that is off (state 0x14): Space turns it on",
                 [select_rule(0), keys(SPACE)], holds("saved", gone("hello")),
                 server_setup=other_rules(row(subject("hello"), props={PR_RULE_STATE: OOF_DELETE_STATE & ~1}))),
        oof_case("R6D_Oof_Other_Error", "a rule in error (ST_ERROR): Space doesn't turn it off, and OK leaves it",
                 [select_rule(0), keys(SPACE)], holds("saved", gone("hello").but(state=OOF_DELETE_STATE | ST_ERROR)),
                 server_setup=other_rules(row(subject("hello"), props={PR_RULE_STATE: OOF_DELETE_STATE | ST_ERROR}))),
        oof_case("R6D_Oof_Other_Op_Delete", "a rule whose action is OP_DELETE, which the assistant doesn't offer: "
                 "listed, and left as it was when the assistant's OK saves nothing new", [],
                 holds("saved", gone("hello").but(acts=actions(action(OP_DELETE))), messages=[]),
                 server_setup=other_rules(row(subject("hello"), actions(action(OP_DELETE))))),
        oof_case("R6D_Oof_Other_Op_Delete_Edit", "the same rule opened with Edit Rule...: \"This rule contains "
                 "invalid actions. Do you wish to clear the actions?\" Yes; the dialog has no action ticked, so Delete "
                 "is ticked and OK: the row's actions are the Delete move", [select_rule(0), click(EDIT_RULE),
                 check_box(DELETE), click(IDOK)], holds("saved", gone("hello"), messages=[
                     "This rule contains invalid actions. Do you wish to clear the actions?"]),
                 answers={"clear the actions": IDYES},
                 server_setup=other_rules(row(subject("hello"), actions(action(OP_DELETE))))),
        oof_case("R6D_Oof_Other_Op_Delete_Edit_No", "the same, No: the Edit Rule dialog isn't opened, and the rule is "
                 "left", [select_rule(0), click(EDIT_RULE)],
                 holds("saved", gone("hello").but(acts=actions(action(OP_DELETE))), messages=[
                     "This rule contains invalid actions. Do you wish to clear the actions?"]),
                 answers={"clear the actions": IDNO},
                 server_setup=other_rules(row(subject("hello"), actions(action(OP_DELETE))))),
        oof_case("R6D_Oof_Other_Exist", "a rule whose condition is RES_EXIST on PR_SUBJECT, which the Edit Rule "
                 "dialog has no box for: opened and OK", [],
                 holds("saved", Rule(("EXIST", PR_SUBJECT), to_wastebasket, state=OOF_DELETE_STATE)),
                 server_setup=other_rules(row(("EXIST", PR_SUBJECT)))),
        oof_case("R6D_Oof_Other_Size", "a rule whose condition is RES_SIZE on PR_SUBJECT, which the Edit Rule dialog "
                 "has no box for: opened and OK", [],
                 holds("saved", Rule(("SIZE", RELOP_GT, PR_SUBJECT, 10), to_wastebasket, state=OOF_DELETE_STATE)),
                 server_setup=other_rules(row(("SIZE", RELOP_GT, PR_SUBJECT, 10)))),
        oof_case("R6D_Oof_Other_CompareProps", "a rule whose condition is RES_COMPAREPROPS (PR_SENDER_NAME RELOP_EQ "
                 "PR_DISPLAY_NAME): opened and OK", [],
                 holds("saved", Rule(("COMPAREPROPS", RELOP_EQ, PR_SENDER_NAME, PR_DISPLAY_NAME), to_wastebasket,
                                     state=OOF_DELETE_STATE)),
                 server_setup=other_rules(row(("COMPAREPROPS", RELOP_EQ, PR_SENDER_NAME, PR_DISPLAY_NAME)))),
        oof_case("R6D_Oof_Other_Exist_Edited", "the RES_EXIST rule opened with Edit Rule... and OK: the dialog has "
                 "no box for the condition and shows none, so OK asks \"This rule will fire for all incoming "
                 "messages.  Is this what you want?\" and, Yes, saves the rule with no restriction (0xFF)",
                 [select_rule(0), click(EDIT_RULE), click(IDOK)],
                 holds("saved", Rule(("NONE",), to_wastebasket, state=OOF_DELETE_STATE),
                       messages=["This rule will fire for all incoming messages.  Is this what you want?"]),
                 server_setup=other_rules(row(("EXIST", PR_SUBJECT)))),
        oof_case("R6D_Oof_Other_Profile", "an Out of Office rule whose provider has another profile's GUID (it needs "
                 "that computer): listed, as \"Show rules for all profiles\" is on when the assistant opens; opened "
                 "with Edit Rule... and OK: it stays the other profile's",
                 [select_rule(0), click(EDIT_RULE), click(IDOK)],
                 holds("saved", gone("hello").but(provider=OOF_PROVIDER + OTHER_GUID)),
                 server_setup=other_rules(row(subject("hello"), props={PR_RULE_PROVIDER: OOF_PROVIDER + OTHER_GUID}))),
        oof_case("R6D_Oof_Other_Profile_Hidden", "the same rule, and \"Show rules for all profiles\" clicked (off): "
                 "the rule leaves the list, and OK leaves it on the server",
                 [click(ALL_PROFILES)], holds("saved", gone("hello").but(provider=OOF_PROVIDER + OTHER_GUID)),
                 server_setup=other_rules(row(subject("hello"), props={PR_RULE_PROVIDER: OOF_PROVIDER + OTHER_GUID}))),
        oof_case("R6D_Oof_Other_Order", "two rules with sequences 7 and 3: listed by sequence (three, seven); Move "
                 "Down on the first swaps the two rules' sequences: seven 3, three 7",
                 [select_rule(0), click(MOVE_DOWN)],
                 holds("saved", gone("seven").but(sequence=3), gone("three").but(sequence=7)),
                 server_setup=other_rules(row(subject("seven"), props={PR_RULE_SEQUENCE: 7}),
                                          row(subject("three"), props={PR_RULE_SEQUENCE: 3}))),
        oof_case("R6D_Oof_Other_Inbox_Rule", "an Inbox Assistant rule (MSFT:TDX Rules) is not the Out of Office "
                 "Assistant's: not listed, and left", [select_rule(0), keys(SPACE)],
                 holds("saved", Rule(subject("hello"), to_wastebasket, state=ST_ENABLED, provider=INBOX_PROVIDER),
                       provider_start=INBOX_PROVIDER), convert=True, provider_start=INBOX_PROVIDER,
                 server_setup=other_rules(row(subject("hello"), props={PR_RULE_PROVIDER: INBOX_PROVIDER,
                                                                   PR_RULE_STATE: ST_ENABLED}))),
    ]


# ----- numbering, reading back, and more actions --------------------------------------------------------------------

def same_as(first: str, then: str):
    """A check: the rules remembered at `then` have the same sequences, states, conditions and actions as those at
    `first` (a rule read back and saved unchanged), and there are some."""
    def check(emu, built: Built) -> List[str]:
        seen = emu.state.get("r6d", {})
        if first not in seen or then not in seen:
            return [f"nothing was remembered at {first!r} or {then!r}"]

        def key(rules):
            return [(r.get(PR_RULE_SEQUENCE), r.get(PR_RULE_STATE), r[PR_RULE_CONDITION].raw, r[PR_RULE_ACTIONS].raw)
                    for r in rules]
        a, b = key(seen[first]["rules"]), key(seen[then]["rules"])
        if not a:
            return ["no rules were saved"]
        if a == b:
            return []
        return [f"first {[(x[0], x[1], x[2].hex()) for x in a]}, then {[(x[0], x[1], x[2].hex()) for x in b]}"]
    return check


def _copy_forward_alert(server, seen, got) -> List[str]:
    """OP_COPY to Projects, then OP_FORWARD to Bob (flavor 0), then the alert's OP_DEFER_ACTION."""
    decoded = got.decoded
    kinds = [a["type"] for a in decoded]
    if kinds != [OP_COPY, OP_FORWARD, OP_DEFER_ACTION]:
        return [f"actions {kinds}"]
    problems = []
    copy = to_folder(server, OP_COPY, _folder(server, "Projects").fid)
    if not got.raw[2:].startswith(copy):
        problems.append("the copy isn't to Projects")
    problems += forward_to(["Bob Jones"], 0).check(server, seen, type(got)(b"", [decoded[1]]))
    if decoded[2]["data"] != alert_data(True, "", "Hi"):
        problems.append(f"the alert's data is {decoded[2]['data']!r}")
    return problems


def click_box(index: int):
    """A step: click the box drawn at the left of rule `index` in the assistant's rule list (x 10)."""
    return lambda emu: _click_list_item(emu, _control(emu, RULE_LIST), index, x=10)


def right_click_rule(index: int, choose: str):
    """A step: the right mouse button clicked on rule `index` of the assistant's rule list, choosing the popup
    menu's item whose text starts with `choose`; the menu's items are kept in emu.state["r6d_popup"]."""
    def step(emu):
        box = _control(emu, RULE_LIST)
        height = max(1, user32.send(emu, box, 0x01A1, 0))  # LB_GETITEMHEIGHT
        top = user32.send(emu, box, 0x018E)  # LB_GETTOPINDEX
        x, y = 60, (index - top) * height + height // 2

        def pick(items):
            emu.state["r6d_popup"] = [(i["id"], i["text"]) for i in items]
            found = [i["id"] for i in items if (i["text"] or b"").replace(b"&", b"").startswith(choose.encode())]
            return found[0] if found else None
        emu.state["popup_menu_choice"] = pick
        ox, oy = user32._screen_origin(emu, box)
        emu.state["cursor"] = (ox + x, oy + y)
        where = (y << 16) | x
        # WM_MOUSEMOVE, WM_RBUTTONDOWN (MK_RBUTTON) and WM_RBUTTONUP through the thread's queue, as user32.click
        # sends the left button's
        user32._state(emu)["queue"].extend([(box, 0x0200, 0, where), (box, 0x0204, 0x2, where),
                                            (box, 0x0205, 0, where)])
    return step


def popup_was(*texts: bytes):
    """A check: the popup menu's items had these texts."""
    def check(emu, built: Built) -> List[str]:
        got = [t for _i, t in emu.state.get("r6d_popup", [])]
        return [] if got == list(texts) else [f"the popup menu had {got}"]
    return check


def checks(*made: Callable):
    def check(emu, built: Built) -> List[str]:
        return [p for c in made for p in c(emu, built)]
    return check


def provider_not(key: str, suffix: str):
    """A check: no rule remembered at `key` has a provider ending with `suffix`."""
    def check(emu, built: Built) -> List[str]:
        rules = emu.state.get("r6d", {}).get(key, {}).get("rules", [])
        return [f"provider {r[PR_RULE_PROVIDER]!r}" for r in rules if str(r[PR_RULE_PROVIDER]).endswith(suffix)]
    return check


def _more_cases() -> List[Case]:
    alpha, beta = subject_rule("alpha"), subject_rule("beta")
    every_box = edit_rule(fill(SUBJECT_BOX, "hello"), fill(BODY_BOX, "text"), fill(FROM_BOX, "Bob"), CHECK_NAMES,
                          fill(SENT_TO_BOX, "Zoe"), CHECK_NAMES, check_box(TO_ME), check_box(CC_ME), check_box(DELETE))
    return [
        oof_case("R6D_Oof_Insert_Between", "alpha and beta added (beta 100 at the top, alpha 105), alpha selected "
                 "and a rule added: it goes above the selected rule, numbered halfway between its neighbours, "
                 "105 - (105 - 100) / 2 = 103", [alpha, beta, select_rule(1), subject_rule("gamma")],
                 holds("saved", gone("beta"), gone("gamma").but(sequence=103), gone("alpha").but(sequence=105))),
        oof_case("R6D_Oof_Insert_Renumber", "another client's rules numbered 3 and 4; the second selected and a rule "
                 "added above it: with no room between 3 and 4, the new rule takes 4 and the rules below it are "
                 "numbered on from it in fives (four 9)", [select_rule(1), subject_rule("new")],
                 holds("saved", gone("three").but(sequence=3), gone("new").but(sequence=4),
                       gone("four").but(sequence=9)),
                 server_setup=other_rules(row(subject("three"), props={PR_RULE_SEQUENCE: 3}),
                                          row(subject("four"), props={PR_RULE_SEQUENCE: 4}))),
        oof_case("R6D_Oof_Add_Unselected", "another client's rule numbered 7, nothing selected, and a rule added",
                 [subject_rule("new")], holds("saved", gone("new").but(sequence=7), gone("seven").but(sequence=12)),
                 server_setup=other_rules(row(subject("seven"), props={PR_RULE_SEQUENCE: 7}))),
        Case("R6D_Oof_Every_Box_Read_Back", "Options", "a rule with every box of the Edit Rule dialog (Subject, "
             "Message body, From Bob, Sent To Zoe, to me, cc me) and Delete, saved; the assistant opened again and the "
             "rule "
             "opened with Edit Rule... and OK: the condition the dialog reads back is saved with the same bytes", [A],
             start=OOF_ASSISTANT + every_box + [click(IDOK), remember("first")] + OOF_ASSISTANT + [
                 select_rule(0), click(EDIT_RULE), click(IDOK), click(IDOK), remember("saved")] + RULES_WIZARD,
             check=same_as("first", "saved")),
        oof_case("R6D_Oof_Other_ToMe_True", "another client's rule testing PR_MESSAGE_TO_ME RELOP_EQ true (not the "
                 "dialog's RELOP_NE false): opening the assistant says it can't show the rule; the rule is then "
                 "selected and Edit Rule... clicked, and the server's rule is left",
                 [select_rule(0), click(EDIT_RULE)],
                 holds("saved", Rule(("PROPERTY", RELOP_EQ, PR_MESSAGE_TO_ME, True), to_wastebasket,
                                     state=OOF_DELETE_STATE),
                       messages=["The Out Of Office Assistant could not be displayed. The rule is too complex to be "
                                 "implemented."]),
                 server_setup=other_rules(row(("PROPERTY", RELOP_EQ, PR_MESSAGE_TO_ME, True)))),
        oof_case("R6D_Oof_Other_ToMe_True_Listed", "the same rule, the assistant only opened and OK: the same message "
                 "as it opens, and the rule left", [],
                 holds("saved", Rule(("PROPERTY", RELOP_EQ, PR_MESSAGE_TO_ME, True), to_wastebasket,
                                     state=OOF_DELETE_STATE),
                       messages=["The Out Of Office Assistant could not be displayed. The rule is too complex to be "
                                 "implemented."]),
                 server_setup=other_rules(row(("PROPERTY", RELOP_EQ, PR_MESSAGE_TO_ME, True)))),
        oof_case("R6D_Oof_Other_Sender_Name", "another client's rule with RES_CONTENT on PR_SENDER_NAME (the form the "
                 "dialog reads into From as text), opened with Edit Rule... and OK",
                 [select_rule(0), click(EDIT_RULE), click(IDOK)],
                 holds("saved", Rule(("CONTENT", LOOSE, PR_SENDER_NAME, "Bob"), to_wastebasket,
                                     state=OOF_DELETE_STATE)),
                 server_setup=other_rules(row(("CONTENT", LOOSE, PR_SENDER_NAME, "Bob")))),
        oof_case("R6D_Oof_Other_Op_Tag", "another client's rule whose action is OP_TAG (PR_IMPORTANCE 2), opened with "
                 "Edit Rule...: the same question as for OP_DELETE, Yes; Delete ticked and OK",
                 [select_rule(0), click(EDIT_RULE), check_box(DELETE), click(IDOK)],
                 holds("saved", gone("hello"), messages=["This rule contains invalid actions. Do you wish to clear "
                                                         "the actions?"]), answers={"clear the actions": IDYES},
                 server_setup=other_rules(row(subject("hello"), actions(action(OP_TAG, tagged(PR_IMPORTANCE, 2)))))),
        oof_case("R6D_Oof_Several_Actions", "Copy to Projects, Forward to Bob and Alert with a text ticked together: "
                 "the actions in the order the dialog writes them",
                 [edit_rule(fill(SUBJECT_BOX, "hello"), check_box(COPY), click(COPY_FOLDER),
                            choose_folder(*MAILBOX, "Projects"), check_box(FORWARD), *fill(FORWARD_BOX, "Bob"),
                            CHECK_NAMES, check_box(ALERT), click(ALERT_ACTION), *fill(ALERT_TEXT, "Hi"),
                            click(IDOK))],
                 holds("saved", Rule(subject("hello"), ActionCheck(_copy_forward_alert), client=True))),
        oof_case("R6D_Oof_Click_Box_Off", "a click on the box at the left of a rule (x 10) turns it off, as Space "
                 "does", [alpha, click_box(0)], holds("saved", gone("alpha").but(state=OOF_DELETE_STATE & ~1))),
        oof_case("R6D_Oof_Move_To_Profile", "another profile's rule, listed with \"Show rules for all profiles\" (on "
                 "when the assistant opens), right-clicked: a popup menu with \"Move Rule to this profile\", chosen; "
                 "the rule's provider then has "
                 "this profile's GUID", [right_click_rule(0, "Move Rule")],
                 checks(holds("saved", gone("hello").but(client=True)), popup_was(b"Move Rule to this profile"),
                        provider_not("saved", OTHER_GUID)),
                 server_setup=other_rules(row(subject("hello"), props={PR_RULE_PROVIDER: OOF_PROVIDER + OTHER_GUID}))),
        oof_case("R6D_Oof_Right_Click_Own", "a right-click on a rule of this profile's: no popup menu",
                 [alpha, right_click_rule(0, "Move Rule")], checks(holds("saved", gone("alpha")), popup_was())),
        oof_case("R6D_Oof_Reply_Reopened", "a Reply with rule saved; the assistant opened again, the rule opened with "
                 "Edit Rule... and OK: the reply template read back from the server and written again",
                 [edit_rule(fill(SUBJECT_BOX, "hello"), check_box(REPLY), keys(ALT, ord("M")), keys(ALT, ord("J")),
                            typed_text("Away"), keys(0x09), typed_text("Back soon"), keys(0x1B)), click(IDOK)]
                 + OOF_ASSISTANT + [select_rule(0), click(EDIT_RULE), click(IDOK)],
                 holds("saved", Rule(subject("hello"), _reply_template)), answers={"save changes": IDYES}),
        oof_case("R6D_Oof_Alert_No_Action", "Alert with, Action..., \"Notify with the text\" unticked and no sound: "
                 "OK says \"You must take an alert action or press cancel\"; Cancel, then Delete in place of the alert",
                 [edit_rule(fill(SUBJECT_BOX, "hello"), check_box(ALERT), click(ALERT_ACTION), check_box(NOTIFY),
                            click(IDOK), click(IDCANCEL), check_box(ALERT), check_box(DELETE))],
                 holds("saved", gone("hello"), messages=["You must take an alert action or press cancel"])),
        oof_case("R6D_Oof_From_Unresolved", "From \"Nobody\", a name the address book doesn't have, and OK without "
                 "Check Names: kept as text, RES_CONTENT 0x50001 on PR_SENDER_NAME, with no person comment",
                 [edit_rule(fill(FROM_BOX, "Nobody"), check_box(DELETE))],
                 holds("saved", Rule(("CONTENT", LOOSE, PR_SENDER_NAME, "Nobody"), to_wastebasket,
                                     state=OOF_DELETE_STATE))),
        oof_case("R6D_Oof_SentTo_Unresolved", "Sent To \"Nobody\" and OK without Check Names",
                 [edit_rule(fill(SENT_TO_BOX, "Nobody"), check_box(DELETE))],
                 holds("saved", Rule(("SUB", PR_MESSAGE_RECIPIENTS, ("CONTENT", LOOSE, PR_DISPLAY_NAME, "Nobody")),
                                     to_wastebasket, state=OOF_DELETE_STATE))),
    ]


# ----- the Inbox Assistant, on another computer ---------------------------------------------------------------------

INBOX_ASSISTANT = [ALT, ord("T")] + [DOWN] * 6 + [ENTER]  # Tools, the seventh item, without the Rules Wizard


def on_another_computer(*steps, answers: Optional[dict] = None):
    """A server_setup: Kim runs Tools, Inbox Assistant... in Outlook 97 on another computer, which has no Rules
    Wizard, logged on to the same mailbox: `steps` in its window, then OK. The second machine is real Outlook on
    real MAPI as the corpus's is, made as tests/test_exchange.py's _outlook_as makes one."""
    def setup(server):
        from . import exchange, outlook97, realmapi

        main = server.emu
        emu = outlook97.emulator(profile=None, real_mapi=True)
        outlook97.install_exchange_client(emu)
        exchange.install(emu, server)
        try:
            realmapi.initialize(emu)
            realmapi.create_empty_profile(emu, "Outlook")
            realmapi.add_exchange(emu, "Outlook", "EXCHANGE1", "kim")
            realmapi.uninitialize(emu)
            emu.message_answers = dict(answers or {})
            left = outlook97.drive(emu, INBOX_ASSISTANT + flat(*steps) + [click(IDOK)])
            stopped = outlook97.start(emu)
            if stopped.kind != "idle" or left:
                raise RuntimeError(f"the Inbox Assistant didn't finish: {stopped}, {len(left)} steps left, "
                                   f"{emu.messages}")
            main.state.setdefault("r6d_other", []).extend(emu.messages)
            if "r6d_popup" in emu.state:
                main.state["r6d_popup"] = emu.state["r6d_popup"]
        finally:
            server.emu = main
    return setup


def both(*setups: Callable) -> Callable:
    """A server_setup doing each of these in turn."""
    def setup(server):
        for made in setups:
            made(server)
    return setup


def ia_case(name: str, covers: str, steps: Sequence, *want: Rule, answers: Optional[dict] = None,
            convert: bool = True, before: Optional[Callable] = None, also: Sequence[Callable] = ()) -> Case:
    """The Inbox Assistant on another computer (on_another_computer) with `steps`; then, here, the server's rules
    remembered and the Rules Wizard, whose prompt to convert Inbox Assistant rules is answered No (`convert`: the
    Rules Wizard prompts only for rules that are on)."""
    return Case(name, "Options", covers, [A], start=[remember("saved", INBOX_PROVIDER)] + RULES_WIZARD + (
        CONVERT_NO if convert else []),
        server_setup=both(*([before] if before else []), on_another_computer(*steps, answers=answers)),
        check=checks(holds("saved", *want, provider_start=INBOX_PROVIDER), *also))


def ia(rule: Rule) -> Rule:
    return rule.but(provider=INBOX_PROVIDER, state=rule.state & ~ST_ONLY_WHEN_OOF)


INBOX_NAMED = {**NAMED, PR_RULE_PROVIDER: INBOX_PROVIDER, PR_RULE_STATE: OOF_DELETE_STATE & ~ST_ONLY_WHEN_OOF}


def _inbox_assistant_cases() -> List[Case]:
    return [
        ia_case("R6D_Inbox_Subject_Delete", "the Inbox Assistant: Subject hello and Delete, saved under MSFT:TDX Rules "
                "with no ST_ONLY_WHEN_OOF", [subject_rule("hello")], ia(gone("hello"))),
        ia_case("R6D_Inbox_Two_Ordered", "two rules and Move Down: the same numbering as the Out of Office Assistant",
                [subject_rule("alpha"), subject_rule("beta"), select_rule(0), click(MOVE_DOWN)],
                ia(gone("alpha")), ia(gone("beta").but(sequence=105))),
        ia_case("R6D_Inbox_Off", "a rule turned off with Space; the Rules Wizard doesn't offer to convert it",
                [subject_rule("alpha"), select_rule(0), keys(SPACE)],
                ia(gone("alpha")).but(state=(OOF_DELETE_STATE & ~ST_ONLY_WHEN_OOF) & ~ST_ENABLED), convert=False),
        ia_case("R6D_Inbox_Advanced_Size", "Advanced, At least 5 K, with Delete",
                [edit_rule(click(ADVANCED), *fill(AT_LEAST, "5"), click(IDOK), check_box(DELETE))],
                ia(Rule(advanced(("PROPERTY", RELOP_GE, PR_MESSAGE_SIZE, 5 * 1024 - 1023), 1), to_wastebasket,
                        state=OOF_DELETE_STATE))),
        ia_case("R6D_Inbox_Alert", "Alert with a text: OP_DEFER_ACTION, and the provider has the second computer's "
                "profile GUID; the Rules Wizard here still offers to convert it",
                [edit_rule(fill(SUBJECT_BOX, "hello"), check_box(ALERT), click(ALERT_ACTION), *fill(ALERT_TEXT, "Hi"),
                           click(IDOK))],
                ia(Rule(subject("hello"), actions(action(OP_DEFER_ACTION, alert_data(True, "", "Hi"))),
                        client=True))),
        ia_case("R6D_Inbox_Other_Kept", "another client's Inbox Assistant rule with PR_RULE_NAME and "
                "PR_RULE_PROVIDER_DATA: read by the Inbox Assistant, OK with nothing changed, and left",
                [], ia(gone("hello")).but(extra=NAMED),
                before=other_rules(row(subject("hello"), props=INBOX_NAMED))),
        ia_case("R6D_Inbox_Other_Edited", "the same rule edited in the Inbox Assistant (subject gamma)",
                [select_rule(0), click(EDIT_RULE), *fill(SUBJECT_BOX, "gamma"), click(IDOK)],
                ia(gone("gamma")).but(extra=NAMED),
                before=other_rules(row(subject("hello"), props=INBOX_NAMED))),
        ia_case("R6D_Inbox_Move_To_Profile", "another profile's Inbox Assistant rule, listed with \"Show rules for "
                "all profiles\" (on when the assistant opens) and right-clicked: \"Move Rule to this profile\" chosen; "
                "the provider then has this profile's GUID",
                [right_click_rule(0, "Move Rule")], ia(gone("hello")).but(client=True),
                also=[popup_was(b"Move Rule to this profile"), provider_not("saved", OTHER_GUID)],
                before=other_rules(row(subject("hello"), props={
                    PR_RULE_PROVIDER: INBOX_PROVIDER + OTHER_GUID,
                    PR_RULE_STATE: OOF_DELETE_STATE & ~ST_ONLY_WHEN_OOF}))),
        ia_case("R6D_Inbox_Leaves_Oof", "an Out of Office rule on the server is not the Inbox Assistant's: a rule "
                "added in the Inbox Assistant is numbered 100 beside it, and the Out of Office rule is left",
                [subject_rule("alpha")], ia(gone("alpha")),
                before=other_rules(row(subject("hello")))),
    ]


def cases() -> List[Case]:
    return (_oof_state_cases() + _condition_cases() + _action_cases() + _list_cases() + _advanced_cases()
            + _more_oof_cases() + _other_cases() + _more_cases() + _inbox_assistant_cases())
