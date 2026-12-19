"""Outlook 97 corpus cases from the third coverage round, group d (windowsharness.o97corpus): see
out/o97-coverage-round3/targets-d.json for the RULESWIZ.DLL branch sides they aim at (0x10040000-0x1004FFFF).

* Exceptions whose value has no bounds, imported and uploaded: a size of 0 to 0 KB, and a date span with neither
  bound.
* Two client-only rules that Outlook uploaded (each whole in its provider data) read back from the server.
* Create Rule on a message with no sender properties, as a program that saves mail into a folder leaves one.
* Import of rules files with element identifiers Outlook 97 doesn't define: Outlook 98's 0x00E8 and 0x0213, and
  0x00D4, which only Outlook 97's evaluator knows (Rules §7.6).
* Client forward rules (0x012E) forwarding rich-text mail: RULESWIZ.DLL's own RTF reader (0x1004AE33) puts the
  "-----Original Message-----" header into the forward's PR_RTF_COMPRESSED. The mail here has RTF as other programs
  write it: Word 97's (font table out of order, \\*\\panose in a font entry, \\*\\pnseclvl1, a paragraph before any
  text, upper-case \\'hh), attachments placed otherwise than o97corpus_fwd's, RTF that ends early or breaks the RTF
  syntax, and long RTF whose control words fall where the reader's window of decompressed bytes runs out.

Each case is a user's steps in Outlook 97's own windows, as o97corpus's cases are; see that module for the world the
cases run in. The forward cases are o97corpus_fwd's: mail delivered to Kim while Outlook isn't running, forwarded to
Bob as Outlook starts, and the forward's RTF read from Bob's Inbox on the server.
"""

from __future__ import annotations

import json
import os
import struct
from typing import Callable, Dict, List, Optional, Tuple

from .o97corpus import (CONFLICT_SERVER, DELETE, DELETE_IT, DELIVERED, PR_MESSAGE_TO_ME, PR_SUBJECT, RULES_WIZARD,
                        SENT_DIRECTLY, Built, Case, RuleSpec, Value, categories, click, dates, expected,
                        export_to, import_from, press, size, words)
from .o97corpus_bc import AFTER_CREATE_RULE, FINISH, NEXT, messages_shown, rule, ticks
from .o97corpus_fwd import (ATTACH_BY_VALUE, PR_ATTACH_DATA_BIN, PR_ATTACH_EXTENSION, PR_ATTACH_FILENAME,
                            PR_ATTACH_LONG_FILENAME, PR_ATTACH_METHOD, PR_ATTACH_SIZE, PR_BODY, PR_DISPLAY_NAME,
                            PR_HASATTACH, PR_RENDERING_POSITION, PR_RTF_COMPRESSED, PR_RTF_IN_SYNC, STARTS_WITH, inbox,
                            rtf_message, subject_of)

DUMPS = os.path.join("out", "o97-coverage-round3", "d", "dumps")


# ----- exceptions with no bounds, uploaded (range3 F) ---------------------------------------------------------------
# The wizard won't make these: it takes a size of 0 to 0 KB, or a date span with neither box ticked, as a value not
# set ("A value in the Rule Description box has not been set."). So the rule is made with bounds, exported, and the
# export's bounds cleared, as another program would write the file; then imported in place of the rule and uploaded.

NO_BOUNDS = "C:\\R3DBOUND.RWZ"


def patched(source: str, target: str, *changes: Tuple[bytes, bytes, int]):
    """A step: a copy of the file `source` saved as `target`, with each (find, put, offset): the bytes `put` written
    `offset` bytes from where the bytes `find` are (there once)."""
    def step(emu):
        data = bytearray(emu.files[source.upper()])
        for find, put, offset in changes:
            at = data.find(find)
            if at < 0 or data.find(find, at + 1) >= 0:
                raise RuntimeError(f"{find.hex()} isn't in {source} once")
            data[at + offset:at + offset + len(put)] = put
        emu.files[target.upper()] = data
    return step


def server_dump(name: str, count: int):
    """A check: the Inbox has `count` RuleOrganizer server rules once the case is done; each rule's properties are
    kept in DUMPS/<name>.json."""
    def check(emu, built: Built) -> List[str]:
        from .o97corpus_srv import server_rules

        found = server_rules()(emu)
        os.makedirs(DUMPS, exist_ok=True)
        with open(os.path.join(DUMPS, name + ".json"), "w") as f:
            json.dump([{f"0x{t:08X}": repr(v) for t, v in r.items()} for r in found], f, indent=1)
        return [] if len(found) == count else [f"the server has {len(found)} rules, not {count}"]
    return check


def _upload_cases() -> List[Case]:
    def upload(name, covers, element, made, value, *changes):
        target = NO_BOUNDS.replace(".RWZ", f"{element:X}.RWZ")
        steps = export_to(NO_BOUNDS) + press(0, DELETE) + [patched(NO_BOUNDS, target, *changes)] + import_from(target)
        return Case(name, "Options", covers, [RuleSpec([SENT_DIRECTLY], [DELETE_IT], [(element, made)], name="Upload")],
                    steps, expect=[expected(RuleSpec([SENT_DIRECTLY], [DELETE_IT], [(element, value)], name="Upload"))],
                    check=server_dump(name, 1))

    zero = struct.pack("<I", 0)
    after, before = struct.pack("<d", 35431.0), struct.pack("<d", 35795.0)
    return [
        # SizeParameter: Reserved, Minimum, Maximum
        upload("ExceptSize_Zero_Import", "uploaded: except if the size is at least 0 and at most 0 KB (a "
               "SizeParameter of 0 and 0, imported)", 0x20C, size(7, 9), Value([], {"minimum": 0, "maximum": 0}),
               (struct.pack("<III", 0, 7, 9), struct.pack("<III", 0, 0, 0), 0)),
        # TimeParameter: Reserved, HasAfter, After (an OleDateTime: Status, then the date), HasBefore, Before. The dates are moved too (to
        # 2/1/97 and 11/30/97): with only the flags changed, Outlook takes the imported rule as the one on the server
        # and doesn't upload it again
        upload("ExceptDates_None_Import", "uploaded: except if received in a date span with neither bound (a "
               "TimeParameter with HasAfter and HasBefore 0, imported)", 0x20D,
               dates(("1/1/97", 35431.0), ("12/31/97", 35795.0)),
               Value([], {"hasAfter": False, "hasBefore": False, "after": 35462.0, "before": 35765.0}),
               (after, zero * 2 + struct.pack("<d", 35462.0), -8), (before, zero * 2 + struct.pack("<d", 35765.0), -8)),
    ]


# ----- two client-only rules read back from the server (range3 C) ---------------------------------------------------

LOCAL = "CreateRule_From"  # the read-back cases' profile, as o97corpus_srv's
TWO_CLIENT_ONLY = [
    RuleSpec([SENT_DIRECTLY], [(0x133, categories("Business", "Business"))], name="Business"),
    RuleSpec([(0xCD, words("report"))], [(0x133, categories("Personal", "Personal"))], name="Personal"),
]


def _read_back_cases() -> List[Case]:
    made = [expected(r) for r in reversed(TWO_CLIENT_ONLY)]
    return [
        Case("Upload_TwoClientOnly", "Options", "uploaded: two client-only rules (\"assign it to a category\"), each "
             "whole in its rule's provider data", list(TWO_CLIENT_ONLY)),
        Case("Server_Conflict_Server_TwoEmbedded", "Options", "the profile's rule (CreateRule_From's, uploaded) and a "
             "server with Upload_TwoClientOnly's two client-only rules: Server, which drops the profile's rule and "
             "reads both back from their provider data", [], start=RULES_WIZARD + [click(CONFLICT_SERVER)],
             expect=made, starts_with=LOCAL, server_from="Upload_TwoClientOnly"),
    ]


# ----- Create Rule on a message with no sender (range3 E) -----------------------------------------------------------

SUBJECT = "No sender"


def deliver_without_sender(subject: str = SUBJECT):
    """A step: a message in Kim's Inbox with a subject, a body and Kim as its To recipient but none of PR_SENDER_*
    or PR_SENT_REPRESENTING_*, as a MAPI program that saves a message into a folder leaves one; then time for
    Outlook to show it."""
    def step(emu):
        from . import exchange, rpcrt4

        server = next(s for s in rpcrt4._servers(emu).values() if isinstance(s, exchange.ExchangeServer))
        kim = next(m for m in server.mailboxes if m.alias == "kim")
        server.deliver("kim", {PR_SUBJECT: subject, PR_BODY: "Saved here by a program."},
                       [{0x3001001E: kim.display_name, 0x3002001E: "EX", 0x3003001E: server.dn(kim),
                         0x0C150003: 1}])
        from .o97corpus import settled

        return settled()
    return step


def _create_rule_cases() -> List[Case]:
    from .o97corpus import ALT, ENTER, HOME, keys

    start = ([deliver_without_sender(), keys(HOME), keys(ENTER), keys(ALT), keys(ord("T")), keys(ord("C"))]
             + ticks(0xCD) + [NEXT] + ticks(0x12D) + [NEXT, NEXT, FINISH] + AFTER_CREATE_RULE)
    return [
        Case("CreateRule_NoSender", "Rules", "Create Rule on a message with no sender properties (none of "
             "PR_SENDER_ADDRTYPE, _NAME, _EMAIL_ADDRESS, _ENTRYID or _SEARCH_KEY): \"from\" gets an address of "
             "PT_ERROR values; \"with No sender in the subject\" ticked and \"delete it\"", [], start=start,
             expect=[rule([(0xCD, Value([], {"value": SUBJECT}))], [DELETE_IT], name=SUBJECT)]),
    ]


# ----- element identifiers Outlook 97 doesn't define, imported (range3 class 2) -------------------------------------

EXPORTED, PATCHED = "C:\\R3D.RWZ", "C:\\R3D_{:04X}.RWZ"
IMPROPER = "The file you are trying to import has an improper format. No rules were added."


def with_element(source: str, old: int, new: int, target: str):
    """A step: a copy of the rules file `source` with its element `old` (an element with no parameter: its
    identifier, then NumberOfParameters 0, Rules §5.3) given the identifier `new`, saved as `target`, as another
    program would write it."""
    def step(emu):
        data = bytes(emu.files[source.upper()])
        pattern = struct.pack("<II", old, 0)
        at = data.find(pattern)
        if at < 0 or data.find(pattern, at + 1) >= 0:
            raise RuntimeError(f"element 0x{old:04X} isn't in {source} once")
        emu.files[target.upper()] = bytearray(data[:at] + struct.pack("<I", new) + data[at + 4:])
    return step


def _import_cases() -> List[Case]:
    a = RuleSpec([SENT_DIRECTLY], [DELETE_IT], name="First")
    # 0x00E8 and 0x0213 are Outlook 98's ("with specific words in the message header" and its exception); 0x00D4 is
    # in Outlook 97's range of conditions but not in its table (Rules §7.6)
    steps = export_to(EXPORTED)
    for new in (0x00E8, 0x0213, 0x00D4):
        steps += [with_element(EXPORTED, 0xC8, new, PATCHED.format(new))] + import_from(PATCHED.format(new))
    return [
        Case("Import_UnknownElements", "Loaded", "a rule exported, and three copies of the export with \"sent "
             "directly to me\" (0x00C8) made 0x00E8 and 0x0213 (Outlook 98's) and 0x00D4 (not in Outlook 97's "
             "table) imported: each is refused (\"The file you are trying to import has an improper format. No rules were "
             "added.\"), and the rule is kept", [a], steps,
             expect=[expected(a)], check=messages_shown(IMPROPER, IMPROPER, IMPROPER)),
    ]


# ----- forwarding rich text (range3 J, range4 A) --------------------------------------------------------------------

def deliver_each(*messages: Tuple[Dict[int, object], list]):
    """A server_setup: each (properties, attachments) delivered to Kim."""
    def setup(server):
        for props, attachments in messages:
            server.deliver("kim", props, (), attachments=attachments)
    return setup


def forwards(name: str, expect: Dict[str, Optional[bytes]], more: Optional[Callable] = None):
    """A check: Bob's Inbox holds one forward for each subject in `expect` ("FW: <subject>"), whose PR_RTF_COMPRESSED
    decompresses to that RTF (None: anything; the RTF is kept in DUMPS/<name>.json either way). `more(forwards)`
    (subject to forward) gives any other problems."""
    def check(emu, built: Built) -> List[str]:
        from . import rtfcomp

        got, dump, problems = {}, {}, []
        for message in inbox(emu, "bob"):
            prefix, normalized = subject_of(message.props)
            subject = (prefix or "") + (normalized or "")
            got[subject] = message
            packed = message.props.get(PR_RTF_COMPRESSED)
            try:
                text = rtfcomp.decompress(bytes(packed)) if packed is not None else None
            except rtfcomp.RtfError as exc:
                text = f"not compressed RTF ({exc}): {len(packed)} bytes {bytes(packed[:64]).hex()}".encode()
            dump[subject] = {"rtf": None if text is None else text.decode("latin-1"),
                             "props": sorted(f"0x{t:08X}" for t in message.props),
                             "body": message.props.get(PR_BODY),
                             "positions": [a.props.get(PR_RENDERING_POSITION) for a in message.attachments]}
            want = expect.get(subject[4:]) if subject.startswith("FW: ") else None
            if want is not None and text != want:
                problems.append(f"{subject!r}'s RTF is {text!r}")
        os.makedirs(DUMPS, exist_ok=True)
        with open(os.path.join(DUMPS, name + ".json"), "w") as f:
            json.dump(dump, f, indent=1)
        wanted = {"FW: " + s for s in expect}
        problems += [f"no forward of {s!r} (Bob has {sorted(got)})" for s in sorted(wanted - set(got))]
        problems += [f"a forward not asked for: {s!r}" for s in sorted(set(got) - wanted)]
        return problems + (more(got) if more else [])
    return check


def attachment(position: Optional[int]) -> object:
    """notes.txt, by value, at `position` in the body (None: with no PR_RENDERING_POSITION, as a client that
    deleted it leaves one)."""
    from . import exstore

    props = {PR_ATTACH_METHOD: ATTACH_BY_VALUE, PR_ATTACH_DATA_BIN: b"notes\r\n", PR_ATTACH_FILENAME: "NOTES.TXT",
             PR_ATTACH_LONG_FILENAME: "notes.txt", PR_ATTACH_EXTENSION: ".txt", PR_DISPLAY_NAME: "notes.txt",
             PR_ATTACH_SIZE: 7}
    if position is not None:
        props[PR_RENDERING_POSITION] = position
    return exstore.Attachment(0, None, props)


def packed_message(packed: bytes, subject: str, body: str, **props) -> Dict[int, object]:
    """Mail whose PR_RTF_COMPRESSED is `packed` as it is, with PR_RTF_IN_SYNC and PR_BODY `body`."""
    return {**DELIVERED, PR_MESSAGE_TO_ME: True, PR_SUBJECT: subject, PR_BODY: body, PR_RTF_COMPRESSED: packed,
            PR_RTF_IN_SYNC: True, **props}


def without_end(rtf_text: bytes) -> bytes:
    """`rtf_text` compressed ([MS-OXRTFCP]) with its last reference, the one to the write position that ends the
    data, cut off: the stream simply ends. CompSize and the CRC are made to fit."""
    from . import rtfcomp

    packed = rtfcomp.compress(rtf_text)
    body = packed[16:-2]
    _, raw, kind, _ = struct.unpack_from("<IIII", packed)
    return struct.pack("<IIII", len(body) + 12, raw, kind, rtfcomp.crc(body)) + body


# RTF as Word 97 writes it (its header trimmed): \*\panose in each font entry, the fonts not in number order,
# \*\pnseclvl1 (a destination with a parameter), a paragraph mark before the first text, and \'E9 in upper case
WORD97 = (b"{\\rtf1\\ansi\\ansicpg1252\\uc1 \\deff0\\deflang1033\\deflangfe1033"
          b"{\\fonttbl{\\f1\\fswiss\\fcharset0\\fprq2{\\*\\panose 020b0604020202020204}Arial;}"
          b"{\\f0\\froman\\fcharset0\\fprq2{\\*\\panose 02020603050405020304}Times New Roman;}}"
          b"{\\colortbl;\\red0\\green0\\blue0;}{\\stylesheet{\\widctlpar\\adjustright \\fs20\\cgrid \\snext0 Normal;}}"
          b"{\\*\\pnseclvl1\\pnucrm\\pnstart1\\pnindent720\\pnhang{\\pntxta .}}"
          b"\\pard\\plain \\widctlpar\\adjustright \\fs20\\cgrid {\\par Caf\\'E9 au lait\\par }}")
PLAIN_HEAD = (b"{\\rtf1\\ansi\\ansicpg1252\\deff0\\deftab720{\\fonttbl{\\f0\\fswiss MS Sans Serif;}}\r\n"
              b"{\\colortbl\\red0\\green0\\blue0;}\r\n\\pard\\plain\\f0\\fs20 ")
# RTF whose only font is Arial as RULESWIZ writes it for the header
ARIAL = (b"{\\rtf1\\ansi\\ansicpg1252\\deff0\\deftab720{\\fonttbl{\\f0\\fswiss\\fcharset0 Arial;}}\r\n"
         b"{\\colortbl\\red0\\green0\\blue0;}\r\n\\pard\\plain\\f0\\fs20 Hi there\\par\r\n}")
# RTF that breaks the syntax, each at a different place in the reader: (the RTF, its text)
MALFORMED = {
    "StarFirst": (b"\\*x{\\rtf1 Hi there\\par }", "Hi there"),  # "\*" first, not followed by "\"
    "StarDigit": (PLAIN_HEAD + b"{\\*\\1x}Hi there\\par }", "Hi there"),  # "\*\" then a digit
    "StarBrace": (PLAIN_HEAD + b"{\\*\\{x}Hi there\\par }", "Hi there"),  # "\*\" then "{", past "z"
    "HexTilde": (PLAIN_HEAD + b"Hi \\'~there\\par }", "Hi there"),  # "\'" then "~", not a hex digit
    "ParParameter": (PLAIN_HEAD + b"Hi there\\par0 again\\par }", "Hi there\r\nagain"),  # \par with a parameter
}


# Probes for the reader's refills (0x1004D627): RTF whose first refill of its window of decompressed bytes comes at
# the probe's byte `at`, that is between two bytes of one token: (the probe, the index in it of the byte read after
# the refill)
PROBES = {
    "Star": (b"{\\*\\qxz skipped}", 3),  # the refill right after "\*"
    "StarSlash": (b"{\\*\\qxz skipped}", 4),  # right after "\*\"
    "Minus": (b"\\li-180 ", 4),  # right after the "-" of a negative parameter
    "Hex": (b"caf\\'e9 ", 5),  # right after "\'"
    "HexDigit": (b"caf\\'e9 ", 6),  # between the two hex digits
}
FILLER = (b"alpha bravo charlie delta echo foxtrot golf hotel india juliet kilo lima mike november oscar papa quebec "
          b"romeo sierra tango uniform victor whiskey xray yankee zulu").split()


def filler(n: int, seed: int) -> bytes:
    """n bytes of words, picked by a simple generator from `seed`."""
    out, x = [], seed
    while len(out) < n:
        x = (x * 1103515245 + 12345) & 0x7FFFFFFF
        out += FILLER[(x >> 16) % len(FILLER)] + b" "
    return bytes(out[:n])


# (filler length, seed) that put each probe at the reader's first refill, found with a model of the reader's input
# (out/o97-coverage-round3/d/s_lzsim.py, s_refill_search.py)
AT_REFILL = {"Star": (3961, 1), "StarSlash": (3960, 1), "Minus": (3960, 1), "Hex": (3959, 1), "HexDigit": (3958, 1)}
# RTF with no last "}" whose compressed form ends with the reference that ends the data in the reader's second read
# of 4096 bytes: a refill finds only the end of the data; and filler long enough that its compressed form passes 4096 bytes, the reader's first read of it ending
# inside a reference
END_AT_REFILL = (17886, 7)
LONG = (18000, 7)


def probe_rtf(probe: bytes, n: int, seed: int, end: bytes = b" done\\par\r\n}") -> bytes:
    """RTF: PLAIN_HEAD, n bytes of filler, a space, `probe`, then `end`."""
    return PLAIN_HEAD + filler(n, seed) + b" " + probe + end


def _forward_cases() -> List[Case]:
    from . import rtf, rtfcomp
    from .o97corpus_fwd import _expect

    def case(name, covers, setup, check):
        return Case(name, "Options", covers, [], starts_with=STARTS_WITH, server_setup=setup, check=check,
                    expect=_expect())

    see_this = rtf.from_text(b"See this: ")
    first = PLAIN_HEAD + b"{\\objattph  } See this\\par\r\n}"
    hi_there = rtf.from_text(b"Hi there")
    unclosed = hi_there[:hi_there.rindex(b"}")]  # RICHED20's RTF up to its last "}"
    malformed = [(packed_message(rtfcomp.compress(text), f"Bad {key}", body), []) for key, (text, body) in
                 MALFORMED.items()]
    refills = []
    for key, (probe, _) in PROBES.items():
        n, seed = AT_REFILL[key]
        text = probe_rtf(probe, n, seed)
        refills.append((packed_message(rtfcomp.compress(text), f"Refill {key}", rtf.to_text(text).decode("cp1252")),
                        []))
    text = probe_rtf(b"Hi there\\par", *END_AT_REFILL, end=b"")
    refills.append((packed_message(rtfcomp.compress(text), "Refill End", rtf.to_text(text).decode("cp1252")), []))
    text = probe_rtf(b"", *LONG)
    refills.append((packed_message(rtfcomp.compress(text), "Refill Long", rtf.to_text(text).decode("cp1252")), []))
    refill_subjects = [props[PR_SUBJECT] for props, _ in refills]
    return [
        case("Forward_Word97Rtf", "a message with Word 97's RTF (the font table not in number order, \\*\\panose in "
             "each font entry, \\*\\pnseclvl1, \\par before any text, \\'E9) forwarded",
             deliver_each((rtf_message(WORD97, {PR_SUBJECT: "Word"}), [])),
             forwards("Forward_Word97Rtf", {"Word": None})),
        case("Forward_AttachmentFirst", "a message whose attachment comes first (rendering position 0, \\objattph "
             "before any text) forwarded",
             deliver_each((rtf_message(first, {PR_SUBJECT: "First", PR_HASATTACH: True}), [attachment(0)])),
             forwards("Forward_AttachmentFirst", {"First": None})),
        case("Forward_AttachmentNoPlaceholder", "a message with an attachment at rendering position 9 whose RTF has "
             "no \\objattph for it forwarded",
             deliver_each((rtf_message(see_this, {PR_SUBJECT: "Unplaced", PR_HASATTACH: True}), [attachment(9)])),
             forwards("Forward_AttachmentNoPlaceholder", {"Unplaced": None})),
        case("Forward_AttachmentNoPosition", "a message with an attachment that has no PR_RENDERING_POSITION, and "
             "\\objattph in its RTF, forwarded",
             deliver_each((rtf_message(see_this.replace(b"this: ", b"this:{\\objattph  }"),
                                       {PR_SUBJECT: "Unpositioned", PR_HASATTACH: True}), [attachment(None)])),
             forwards("Forward_AttachmentNoPosition", {"Unpositioned": None})),
        case("Forward_AttachmentNegativePosition", "a message with an attachment at rendering position -5 "
             "(0xFFFFFFFB, as only another client stores one) and no \\objattph for it forwarded: moved past the "
             "header, the position falls inside it",
             deliver_each((rtf_message(see_this, {PR_SUBJECT: "Negative", PR_HASATTACH: True}),
                           [attachment(0xFFFFFFFB)])),
             forwards("Forward_AttachmentNegativePosition", {"Negative": None})),
        case("Forward_RtfUnclosed", "two messages whose RTF lacks its last \"}\" forwarded: one whose compressed "
             "stream also lacks the reference that ends the data (the reader runs out of input), one with it",
             deliver_each((packed_message(without_end(unclosed), "Unclosed", "Hi there\r\n"), []),
                          (packed_message(rtfcomp.compress(unclosed), "Unclosed ended", "Hi there\r\n"), [])),
             forwards("Forward_RtfUnclosed", {"Unclosed": None, "Unclosed ended": None})),
        case("Forward_RtfRefills", "messages forwarded whose RTF has a token cut by the reader's refill of its "
             "4096-byte window of decompressed bytes: after \"\\*\", after \"\\*\\\", after the \"-\" of "
             "\\li-180, after \"\\'\", between its hex digits; one whose RTF, with no last \"}\", ends as the "
             "window fills; and one whose compressed RTF passes 4096 bytes, the reader's first read ending inside a "
             "reference",
             deliver_each(*refills), forwards("Forward_RtfRefills", {subject: None for subject in refill_subjects})),
        case("Forward_ArialFontTable", "a message whose RTF's font table is just {\\f0\\fswiss\\fcharset0 Arial;}, "
             "the font the header is written in, forwarded",
             deliver_each((rtf_message(ARIAL, {PR_SUBJECT: "Arial"}), [])),
             forwards("Forward_ArialFontTable", {"Arial": None})),
        case("Forward_RtfMalformed", "five messages with RTF that breaks the syntax (\"\\*\" without \"\\\", "
             "\"\\*\\\" then a digit or \"{\", \"\\'~\", \\par0) forwarded",
             deliver_each(*malformed), forwards("Forward_RtfMalformed", {f"Bad {k}": None for k in MALFORMED})),
    ]


def cases() -> List[Case]:
    return _upload_cases() + _read_back_cases() + _create_rule_cases() + _import_cases() + _forward_cases()
