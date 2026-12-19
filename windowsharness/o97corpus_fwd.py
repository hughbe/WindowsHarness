"""More Outlook 97 corpus cases (windowsharness.o97corpus): a client forward rule (0x012C, "forward it to") forwarding
differently shaped messages.

RULESWIZ.DLL links its own copy of MAPI's compressed-RTF code ([MS-OXRTFCP]) and an RTF scanner, which it uses
only here: the forward is a copy of the message, into whose PR_RTF_COMPRESSED it writes the "-----Original
Message-----" header (From, Sent, To, Cc, Subject) before the original's text. Each case delivers mail to Kim's
mailbox while Outlook isn't running, as Forward_ShortSubject does, and Outlook forwards it to Bob as it starts.
Its `check` finds the forward in Bob's Inbox on the server and decompresses its RTF.
"""

from __future__ import annotations

from typing import Callable, Dict, List, Optional

from .o97corpus import DELIVERED, PR_MESSAGE_TO_ME, PR_SUBJECT, Case

# Every message the cases deliver goes to ForwardCategory_Upload's rule: sent directly to me, forward it to Bob
# and assign it to the Business category.
STARTS_WITH = "ForwardCategory_Upload"

PR_BODY, PR_RTF_COMPRESSED, PR_RTF_IN_SYNC, PR_HASATTACH = 0x1000001E, 0x10090102, 0x0E1F000B, 0x0E1B000B
PR_MESSAGE_CLASS, PR_SENT_REPRESENTING_NAME, PR_SENDER_NAME = 0x001A001E, 0x0042001E, 0x0C1A001E
PR_ATTACH_METHOD, PR_ATTACH_DATA_BIN, PR_ATTACH_FILENAME = 0x37050003, 0x37010102, 0x3704001E
PR_ATTACH_LONG_FILENAME, PR_ATTACH_EXTENSION, PR_RENDERING_POSITION = 0x3707001E, 0x3703001E, 0x370B0003
PR_ATTACH_SIZE, PR_DISPLAY_NAME = 0x0E200003, 0x3001001E
PR_ADDRTYPE, PR_EMAIL_ADDRESS, PR_RECIPIENT_TYPE = 0x3002001E, 0x3003001E, 0x0C150003
ATTACH_BY_VALUE = 1


def server_of(emu):
    """The Exchange server model the emulator's network has."""
    from . import exchange, rpcrt4

    return next(s for s in rpcrt4._servers(emu).values() if isinstance(s, exchange.ExchangeServer))


def inbox(emu, alias: str) -> list:
    """The messages in a mailbox's Inbox on the server."""
    from . import exstore

    server = server_of(emu)
    mailbox = next(m for m in server.mailboxes if m.alias == alias)
    return list(server.store(mailbox).special[exstore.SPECIAL.index("Inbox")].messages)


def rtf_message(rtf_text: bytes, props: Dict[int, object], form: str = "LZFu") -> Dict[int, object]:
    """Mail whose body is `rtf_text`, as a client that writes RTF saves it: PR_RTF_COMPRESSED (LZFu, or "MELA",
    [MS-OXRTFCP] 2.1.3.1.1), PR_RTF_IN_SYNC, and PR_BODY its text (rtf.to_text, CR as CR LF)."""
    from . import rtf, rtfcomp

    packed = rtfcomp.compress(rtf_text) if form == "LZFu" else rtfcomp.store_uncompressed(rtf_text)
    body = rtf.to_text(rtf_text).replace(b"\r", b"\r\n").decode("cp1252")
    return {**DELIVERED, PR_MESSAGE_TO_ME: True, PR_BODY: body, PR_RTF_COMPRESSED: packed, PR_RTF_IN_SYNC: True,
            **props}


def deliver(*messages: Dict[int, object], attachments: Optional[list] = None, recipients=()):
    """A server_setup: each message delivered to Kim, with `recipients` (rows of the recipient table) and
    `attachments` (exstore.Attachment)."""
    def setup(server):
        for props in messages:
            server.deliver("kim", props, recipients, attachments=attachments or ())
    return setup


def subject_of(props: Dict[int, object]) -> tuple:
    """A message's PR_SUBJECT_PREFIX and PR_NORMALIZED_SUBJECT, of whichever string type they were set with."""
    def get(ident):
        return next((v for t, v in props.items() if t >> 16 == ident), None)
    return get(0x003D), get(0x0E1D)


# Where header() leaves the original message's sent time for the check to fill in (sent_text)
SENT = b"<sent>"


def sent_text(filetime: int) -> bytes:
    """A time as RULESWIZ writes it on the "Sent:" line: the short date (M/D/YY), then the time (h:mm:ss AM/PM)
    unless it is midnight, as VarBstrFromDate formats a date with no time part."""
    import datetime

    t = datetime.datetime(1601, 1, 1) + datetime.timedelta(microseconds=filetime // 10)
    text = f"{t.month}/{t.day}/{t.year % 100:02d}"
    if (t.hour, t.minute, t.second) != (0, 0, 0):
        text += f" {(t.hour + 11) % 12 + 1}:{t.minute:02d}:{t.second:02d} {'AM' if t.hour < 12 else 'PM'}"
    return text.encode()


def _original_sent(emu, forward) -> Optional[int]:
    """The PR_CLIENT_SUBMIT_TIME of the message the forward was made from: the one in Kim's mailbox with the same
    PR_NORMALIZED_SUBJECT."""
    from . import exstore

    server = server_of(emu)
    kim = next(m for m in server.mailboxes if m.alias == "kim")
    subject = forward.props.get(0x0E1D001E)
    for folder in server.store(kim).folders.values():
        for message in folder.messages:
            if message.props.get(0x0E1D001E) == subject and exstore.PR_CLIENT_SUBMIT_TIME in message.props:
                return message.props[exstore.PR_CLIENT_SUBMIT_TIME]
    return None


def header(subject: bytes, sender: bytes = b"Lee Park", font: int = 1, to: bytes = b"", cc: bytes = b"") -> bytes:
    """The group RULESWIZ writes into the forward's RTF: two empty paragraphs, "-----Original Message-----"
    (string 59226) and the From, Sent, To, Cc and Subject lines, each label followed by three tabs, in its own font
    (`font`, the one it adds to the font table); then CR LF. "Sent:" is the original message's PR_CLIENT_SUBMIT_TIME
    (sent_text), which the check puts in place of SENT."""
    return ((b"{\\pard\\plain\\f%d\\fs20 \\par\\par -----Original Message-----\\par From:\\tab\\tab\\tab %s\\par "
            b"Sent:\\tab\\tab\\tab " + SENT + b"\\par To:\\tab\\tab\\tab%s\\par Cc:\\tab\\tab\\tab%s\\par "
            b"Subject:\\tab\\tab\\tab %s\\par\\par\\par\\par}\r\n")
            % (font, sender, b" " + to if to else b"", b" " + cc if cc else b"", subject))


# The start of the RTF the harness's store makes of a plain-text body (rtf.from_text: RICHED20.DLL's RTF, in the font
# a Rich Edit control starts with), as RULESWIZ writes it again: its font table with the font RULESWIZ adds for its
# header, Arial, as \f1, and the CR LF it writes in place of the space that ended "\fs20".
PLAIN_START = (b"{\\rtf1\\ansi\\ansicpg1252\\deff0\\deflang1033{\\fonttbl{\\f0\\fnil\\fcharset0 System;}"
               b"{\\f1\\fswiss\\fcharset0 Arial;}}\r\n\\uc1\\pard\\f0\\fs20\r\n")


def rich_edit_text(rtf_text: bytes) -> bytes:
    """The part of RICHED20's RTF that RULESWIZ keeps as it was after its header: from after the space that ends
    "\\fs20" to the closing "}", without the CR LF and NUL RICHED20 writes after it."""
    start = rtf_text.index(b"\\fs20 ") + len(b"\\fs20 ")
    return rtf_text[start:rtf_text.rindex(b"}") + 1]


def forwarded(rtf_text: Optional[bytes], subject: tuple, more: Optional[Callable] = None,
              raw: Optional[bytes] = None):
    """A check: Bob's Inbox holds one message, the forward, whose PR_SUBJECT_PREFIX and PR_NORMALIZED_SUBJECT are
    `subject` and whose PR_RTF_COMPRESSED decompresses to `rtf_text` ([MS-OXRTFCP]); None: it has no
    PR_RTF_COMPRESSED. With `raw`, PR_RTF_COMPRESSED is those bytes as they are. `more(emu, forward)` gives any other
    problems."""
    def check(emu, built) -> List[str]:
        from . import rtfcomp

        got = inbox(emu, "bob")
        if len(got) != 1:
            return [f"Bob's Inbox holds {len(got)} messages, not the forward alone"]
        forward = got[0]
        problems = []
        if subject_of(forward.props) != subject:
            problems.append(f"the forward's subject prefix and normalized subject are {subject_of(forward.props)}")
        packed = forward.props.get(PR_RTF_COMPRESSED)
        if raw is not None:
            if packed is None or bytes(packed) != raw:
                problems.append(f"the forward's PR_RTF_COMPRESSED is {packed!r}")
        elif rtf_text is None or packed is None:
            if packed != rtf_text:
                problems.append(f"the forward's PR_RTF_COMPRESSED is {packed!r}")
        else:
            try:
                text = rtfcomp.decompress(bytes(packed))
            except rtfcomp.RtfError as exc:
                text = f"not compressed RTF ({exc}): {bytes(packed[:32])!r}"
            want = rtf_text
            if SENT in want:
                sent = _original_sent(emu, forward)
                if sent is None:
                    problems.append("no message in Kim's mailbox with the forward's subject, to take its sent time from")
                else:
                    want = want.replace(SENT, sent_text(sent))
            if text != want:
                problems.append(f"the forward's RTF is {text!r}")
        return problems + (more(emu, forward) if more else [])
    return check


def not_forwarded(classes: List[str]):
    """A check: Bob's Inbox is empty, and each message in Kim's Inbox (of `classes`) has the rule's category."""
    def check(emu, built) -> List[str]:
        problems = [f"forwarded: {m.props.get(PR_SUBJECT)!r}" for m in inbox(emu, "bob")]
        kept = {m.props.get(PR_MESSAGE_CLASS): m for m in inbox(emu, "kim")}
        for cls in classes:
            message = kept.get(cls)
            if message is None:
                problems.append(f"no {cls} in Kim's Inbox")
            elif next((v for t, v in message.props.items() if t >> 16 >= 0x8000 and v == ["Business"]), None) is None:
                problems.append(f"{cls} isn't in the Business category")
        return problems
    return check


WORDS = (b"alpha bravo charlie delta echo foxtrot golf hotel india juliet kilo lima mike november oscar papa quebec "
         b"romeo sierra tango uniform victor whiskey xray yankee zulu").split()


def long_text(lines: int = 400) -> bytes:
    """Numbered lines of twelve words each (from a linear congruential generator, so the text compresses little),
    each followed by a line of forty "=": about 50 KB of RTF, about 11 KB compressed."""
    out, x = [], 7
    for i in range(lines):
        words = []
        for _ in range(12):
            x = (x * 1103515245 + 12345) & 0x7FFFFFFF
            words.append(WORDS[(x >> 16) % len(WORDS)])
        out.append(b"%d: " % i + b" ".join(words) + b"\r" + b"=" * 40 + b"\r")
    return b"".join(out)


RICH = (b"{\\rtf1\\ansi\\ansicpg1252\\deff0\\deflang1033{\\fonttbl{\\f0\\froman\\fprq2\\fcharset0 Times New Roman;}"
        b"{\\f1\\fswiss\\fprq2\\fcharset0 Arial;}}\r\n{\\colortbl ;\\red255\\green0\\blue0;}\r\n"
        b"{\\*\\generator Msftedit 5.41.15.1503;}{\\info{\\author Lee Park}}\\viewkind4\\uc1"
        b"\\pard\\fi-360\\li720\\f0\\fs24 caf\\'e9 \\{draft\\} c:\\\\temp\\~now\\par\r\n"
        b"{\\pard\\b\\cf1 bold red\\par}\r\n\\pard\\f1\\fs20 last line\\par\r\n}\r\n\0")


def _rtf_charset(charset: bytes, face: bytes, text: bytes) -> bytes:
    """RTF in a character set other than \\ansi (\\mac or \\pc), as a Macintosh or MS-DOS program writes it: the
    text's bytes in that set, as \\'hh."""
    escaped = b"".join(b"\\'%02x" % b if b >= 0x80 else bytes([b]) for b in text)
    return (b"{\\rtf1\\%s\\deff0{\\fonttbl{\\f0\\fswiss %s;}}\r\n{\\colortbl\\red0\\green0\\blue0;}\r\n"
            b"\\pard\\plain\\f0\\fs20 %s\\par\r\n}" % (charset, face, escaped))


def _charset_start(charset: bytes, face: bytes) -> bytes:
    """The start of a forward of _rtf_charset's RTF: Arial added as \\f1, and CR LF for the space after "\\fs20"."""
    return (b"{\\rtf1\\%s\\deff0{\\fonttbl{\\f0\\fswiss %s;}{\\f1\\fswiss\\fcharset0 Arial;}}\r\n"
            b"{\\colortbl\\red0\\green0\\blue0;}\r\n\\pard\\plain\\f0\\fs20\r\n" % (charset, face))


def _rtf_cp(codepage: int, charset: int, face: bytes, text: bytes) -> bytes:
    """RTF as Rich Edit writes it on a system whose code page is `codepage`: \\ansicpg, the font's \\fcharset, and
    the text's bytes as \\'hh."""
    escaped = b"".join(b"\\'%02x" % b if b >= 0x80 else bytes([b]) for b in text)
    return (b"{\\rtf1\\ansi\\ansicpg%d\\deff0\\deftab720{\\fonttbl{\\f0\\fswiss\\fcharset%d %s;}}\r\n"
            b"{\\colortbl\\red0\\green0\\blue0;}\r\n\\pard\\plain\\f0\\fs20 %s\\par\r\n}" % (codepage, charset, face,
                                                                                            escaped))


JAPANESE_FACE = b"\\'82\\'6c\\'82\\'72 \\'82\\'6f\\'83\\'53\\'83\\'56\\'83\\'62\\'83\\'4e"  # "ＭＳ Ｐゴシック"


def _cp_start(codepage: int, font: bytes) -> bytes:
    """The start of a forward of _rtf_cp's RTF, whose font table entry RULESWIZ writes again as `font`."""
    return (b"{\\rtf1\\ansi\\ansicpg%d\\deff0\\deftab720{\\fonttbl{\\f0\\fswiss%s;}{\\f1\\fswiss\\fcharset0 Arial;}}"
            b"\r\n{\\colortbl\\red0\\green0\\blue0;}\r\n\\pard\\plain\\f0\\fs20\r\n" % (codepage, font))


# What RULESWIZ wrote into each forward's RTF, as it ran. RICH's "{\\colortbl ;" lost its space, the space after
# "\\~" became a space of text, the CR LF NUL after the last "}" went, and the space that ended "\\fs24" became CR
# LF. The Japanese font's name lost the space after "\\fcharset128", and its first character (two bytes) is
# written as bytes, not \\'hh: the harness's system is US English, with no double-byte code page
# (IsDBCSLeadByteEx is FALSE).
RICH_FORWARDED = (b"{\\rtf1\\ansi\\ansicpg1252\\deff0\\deflang1033{\\fonttbl{\\f0\\froman\\fprq2\\fcharset0 Times New "
                  b"Roman;}{\\f1\\fswiss\\fprq2\\fcharset0 Arial;}{\\f2\\fswiss\\fcharset0 Arial;}}\r\n"
                  b"{\\colortbl;\\red255\\green0\\blue0;}\r\n{\\*\\generator Msftedit 5.41.15.1503;}"
                  b"{\\info{\\author Lee Park}}\\viewkind4\\uc1\\pard\\fi-360\\li720\\f0\\fs24\r\n"
                  + header(b"Rich", font=2)
                  + b"caf\\'e9 \\{draft\\} c:\\\\temp\\~ now\\par\r\n{\\pard\\b\\cf1 bold red\\par}\r\n"
                  b"\\pard\\f1\\fs20 last line\\par\r\n}")
CYRILLIC_FORWARDED = (_cp_start(1251, b"\\fcharset204 Arial Cyr") + header(b"Cyrillic")
                      + b"\\'cf\\'f0\\'e8\\'e2\\'e5\\'f2\\par\r\n}")
JAPANESE_FORWARDED = (_cp_start(932, b"\\fcharset128\x82l\x82r \\'82o\\'83S\\'83V\\'83b\\'83N") + header(b"Japanese")
                      + b"\\'82\\'b1\\'82\\'f1\\'82\\'c9\\'82\\'bf\\'82\\'cd\\par\r\n}")


def cases() -> List[Case]:
    from . import exstore, rtf

    def plain(props):
        return {**DELIVERED, PR_MESSAGE_TO_ME: True, **props}

    def case(name, covers, setup, check):
        return Case(name, "Options", covers, [], starts_with=STARTS_WITH, server_setup=setup, check=check,
                    expect=_expect())

    # [MS-OXRTFEX] 2.1.3.1: \objattph marks where an attachment is drawn; PR_RENDERING_POSITION is its place in
    # PR_BODY, "See this:" being 9 characters
    attachment = exstore.Attachment(0, None, {
        PR_ATTACH_METHOD: ATTACH_BY_VALUE, PR_ATTACH_DATA_BIN: b"notes\r\n", PR_ATTACH_FILENAME: "NOTES.TXT",
        PR_ATTACH_LONG_FILENAME: "notes.txt", PR_ATTACH_EXTENSION: ".txt", PR_DISPLAY_NAME: "notes.txt",
        PR_RENDERING_POSITION: 9, PR_ATTACH_SIZE: 7})
    with_attachment = rtf.from_text(b"See this: ").replace(b"this: ", b"this:{\\objattph  }")

    def moved(emu, forward):
        """The attachment moved past the header RULESWIZ puts first: 100 characters of PR_BODY, and the Sent time's"""
        sent = _original_sent(emu, forward)
        want = [100 + len(sent_text(sent))] if sent is not None else None
        found = [a.props.get(PR_RENDERING_POSITION) for a in forward.attachments]
        return [] if found == want else [f"the forward's attachments are at {found}, not {want}"]

    def no_body(emu, forward):
        return [f"the forward has PR_BODY {forward.props[PR_BODY]!r}"] if PR_BODY in forward.props else []

    def body_kept(emu, forward):
        return [] if forward.props.get(PR_BODY) == "Hi there\r\n" else [f"PR_BODY is {forward.props.get(PR_BODY)!r}"]

    specials = "budget {draft} c:\\temp é\tx\r\ny"
    people = [{PR_DISPLAY_NAME: "Kim Ellis", PR_ADDRTYPE: "SMTP", PR_EMAIL_ADDRESS: "kim@example.com",
               PR_RECIPIENT_TYPE: 1},
              {PR_DISPLAY_NAME: "Zoë Ångström", PR_ADDRTYPE: "SMTP", PR_EMAIL_ADDRESS: "zoe@example.com",
               PR_RECIPIENT_TYPE: 2}]
    reports = [f"REPORT.IPM.Note.{c}" for c in ("DR", "NDR", "IPNRN", "IPNNRN")]
    return [
        case("Forward_LongBody", "a message with about 50 KB of RTF (11 KB compressed, so the store gives "
             "PR_RTF_COMPRESSED and PR_BODY as NotEnoughMemory and they are read as streams) forwarded: the "
             "header is put in, and the rest of the RTF is as it was",
             deliver(rtf_message(rtf.from_text(long_text()), {PR_SUBJECT: "Long"})),
             forwarded(PLAIN_START + header(b"Long") + rich_edit_text(rtf.from_text(long_text())),
                       ("", "FW: Long"))),
        case("Forward_Attachment", "a message with an attachment (\\objattph in its RTF, rendering position 9) "
             "forwarded: the header is put in before it, and the forward's attachment is moved to 106",
             deliver(rtf_message(with_attachment, {PR_SUBJECT: "Attached", PR_HASATTACH: True}),
                     attachments=[attachment]),
             forwarded(PLAIN_START + header(b"Attached") + b"See this:{\\objattph  }\\par\r\n}",
                       ("", "FW: Attached"), moved)),
        case("Forward_SubjectSpecials", "a message whose subject and sender start with a small letter and hold "
             "\\, {, }, é, a tab and CR LF forwarded: the header escapes them (\\\\, \\{, \\}, \\'e9, \\tab, "
             "and LF as \\par, the CR dropped)",
             deliver(plain({PR_SUBJECT: specials, PR_SENT_REPRESENTING_NAME: "lee {p}\\é",
                            PR_SENDER_NAME: "lee {p}\\é"})),
             forwarded(PLAIN_START + header(b"budget \\{draft\\} c:\\\\temp \\'e9\\tab x\\par y",
                                            b"lee \\{p\\}\\\\\\'e9") + b"Hi there\\par\r\n}",
                       ("", "FW: " + specials))),
        case("Forward_RichBody", "a message with Rich Edit 3.0's RTF (\\*\\generator, \\info, \\'e9, escaped "
             "braces and backslash, \\~, \\fi-360, a group after the text) forwarded: the header goes before the "
             "text, with Arial added to the font table as \\f2; the RTF is written again as RULESWIZ reads it",
             deliver(rtf_message(RICH, {PR_SUBJECT: "Rich"})),
             forwarded(RICH_FORWARDED, ("", "FW: Rich"))),
        case("Forward_Codepage1251", "a message whose RTF is \\ansicpg1251 (a Cyrillic font, \\fcharset204) "
             "forwarded: the header's font is still Arial, \\fcharset0 (RULESWIZ's RTF code takes the system's code "
             "page, 1252, as its own)",
             deliver(rtf_message(_rtf_cp(1251, 204, b"Arial Cyr", "Привет".encode("cp1251")),
                                 {PR_SUBJECT: "Cyrillic"})),
             forwarded(CYRILLIC_FORWARDED, ("", "FW: Cyrillic"))),
        case("Forward_Codepage932", "a message whose RTF is \\ansicpg932 (a Japanese font, \\fcharset128, its "
             "name in \\'hh) forwarded: the header's font is still Arial, \\fcharset0",
             deliver(rtf_message(_rtf_cp(932, 128, JAPANESE_FACE, "こんにちは".encode("cp932")),
                                 {PR_SUBJECT: "Japanese"})),
             forwarded(JAPANESE_FORWARDED, ("", "FW: Japanese"))),
        case("Forward_MacCharset", "a message whose RTF is in the Macintosh character set (\\mac, é as \\'8e) "
             "forwarded, its subject \"Café\": the header's é is still Windows' \\'e9",
             deliver(rtf_message(_rtf_charset(b"mac", b"Geneva", "Café".encode("mac_roman")),
                                 {PR_SUBJECT: "Café", PR_BODY: "Café\r\n"})),
             forwarded(_charset_start(b"mac", b"Geneva") + header(b"Caf\\'e9") + b"Caf\\'8e\\par\r\n}",
                       ("", "FW: Café"))),
        case("Forward_PcCharset", "a message whose RTF is in the IBM PC character set (\\pc, code page 437, é as "
             "\\'82) forwarded, its subject \"Café\": the header's é is still Windows' \\'e9",
             deliver(rtf_message(_rtf_charset(b"pc", b"Courier", "Café".encode("cp437")),
                                 {PR_SUBJECT: "Café", PR_BODY: "Café\r\n"})),
             forwarded(_charset_start(b"pc", b"Courier") + header(b"Caf\\'e9") + b"Caf\\'82\\par\r\n}",
                       ("", "FW: Café"))),
        case("Forward_NoBody", "a message with neither PR_BODY nor PR_RTF_COMPRESSED forwarded: the forward has "
             "neither, so no header",
             deliver({k: v for k, v in plain({PR_SUBJECT: "Nothing"}).items() if k != PR_BODY}),
             forwarded(None, ("", "FW: Nothing"), no_body)),
        case("Forward_UncompressedRtf", "a message whose PR_RTF_COMPRESSED is uncompressed (\"MELA\") forwarded: "
             "RULESWIZ's own RTF code doesn't read it, and the forward's PR_RTF_COMPRESSED is left as 16 bytes of 0 "
             "(the header it writes first); its PR_BODY is the original's",
             deliver(rtf_message(rtf.from_text(b"Hi there"), {PR_SUBJECT: "Mela"}, "MELA")),
             forwarded(None, ("", "FW: Mela"), body_kept, raw=bytes(16))),
        case("Forward_RePrefix", "a message with the subject \"RE: FW: Hi\", to Kim and Cc Zoë, forwarded: the "
             "forward's subject is \"FW: \" (PR_SUBJECT_PREFIX) and \"RE: FW: Hi\"; the header's To and Cc name "
             "them. The store's normalized subject, \"FW: Hi\", is what RULESWIZ strips its own prefixes from",
             deliver(plain({PR_SUBJECT: "RE: FW: Hi"}), recipients=people),
             forwarded(PLAIN_START + header(b"RE: FW: Hi", to=b"Kim Ellis", cc=b"Zo\\'eb \\'c5ngstr\\'f6m")
                       + b"Hi there\\par\r\n}", ("FW: ", "RE: FW: Hi"))),
        case("Forward_Report", "a delivery report, a non-delivery report and the two read reports "
             "(REPORT.IPM.Note.DR, .NDR, .IPNRN, .IPNNRN) arrive at the forward rule: none is forwarded, and each "
             "is put in the category", deliver(*(plain({PR_SUBJECT: f"Report {c[16:]}", PR_MESSAGE_CLASS: c})
                                                 for c in reports)),
             not_forwarded(reports)),
    ]


def _expect():
    from . import o97corpus

    return next(c for c in o97corpus._server_cases() if c.name == "Forward_ShortSubject").expect
