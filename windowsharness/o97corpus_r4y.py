"""Outlook 97 corpus cases from the fourth coverage round, group y (windowsharness.o97corpus): see
out/o97-coverage-round4/targets-y.json for the RULESWIZ.DLL branch sides they aim at (0x10030000 and up: the alert
window, the rule description's keys, the wizard's set-up for Modify, the reply-once check of "reply using a specific
template", CArchive's string reading at the end of its buffer, the start-up load's error message, and strtod).

Each case is a user's steps in Outlook 97's own windows, as o97corpus's cases are; see that module for the world the
cases run in and how they are written out. Some start Outlook with a rules file changed by hand (profile_setup) or
import one made by hand (o97corpus_r3c.g0, Outlook 97's export layout). Where a case saves no rules file of its own,
its `check` says what Outlook did.
"""

from __future__ import annotations

import struct
from typing import List, Sequence

from .o97corpus import (DELETE, DELETE_IT, ESC, MAILBOX_PATH, MODIFY, SENT_DIRECTLY, SHIFT, TAB, Built, Case,
                        RuleSpec, click, expected, file_path, folder, import_from, keys, message, press, toggle, words)
from .o97corpus_bc import NEXT, new, ticks
from .o97corpus_r3c import (DELETE_ELEMENT, HAND_MADE, MESSAGES, RECEIVED_EVENT, TO_ME, _string, description_line,
                            dword_string, every, g0, note_messages, note_rows, note_selection, note_window, put_file)
from .o97corpus_ui import A, _note

PAGE_UP, PAGE_DOWN, END, HOME = 0x21, 0x22, 0x23, 0x24
SUFFIX = "\tBuild as I go"  # after a rule's name in the file: the wizard's template it was made from


# ----- the rule description's keys (0x1003C960, WM_KEYDOWN) ---------------------------------------------------------

def _description_cases() -> List[Case]:
    many = (0xC8, 0xC9, 0xCA, 0xCB, 0xCC, 0xCD, 0xCE, 0xCF, 0xD0, 0xD2, 0xD3, 0xD7, 0xDC, 0xDE)
    name = "Y_Description_PageKeys"
    return [
        Case(name, "Rules", "fourteen conditions ticked, so the page's rule description holds more lines than it "
             "shows; its first line clicked, then Page Down twice, Page Up twice, End, Home and \"x\" (keys its "
             "WM_KEYDOWN handler passes on to the list box), Shift+Tab back to the list of conditions, Tab into the "
             "description again and Tab out of it (WM_NEXTDLGCTL), and Escape, which cancels the wizard; then rule A",
             [RuleSpec(steps=new() + [NEXT] + ticks(*many)
                       + [description_line(0), note_selection(f"{name} start"), keys(PAGE_DOWN),
                          note_selection(f"{name} PageDown"), keys(PAGE_DOWN), note_selection(f"{name} PageDown 2"),
                          keys(PAGE_UP), note_selection(f"{name} PageUp"), keys(PAGE_UP), keys(END), keys(HOME),
                          keys(ord("X")), keys(SHIFT, TAB), keys(TAB), keys(TAB), keys(ESC)]), A],
             expect=[expected(A)], check=note_messages(name)),
    ]


# ----- the number box of the Document or Form Properties dialog (strtod's exponent) --------------------------------

def _number_cases() -> List[Case]:
    from .o97corpus_eg import INVALID_NUMBER, PAGES, _one, properties_dialog, refused_then
    from .o97corpus_ui import _pages_number

    return [Case(f"Y_Property_Number_Syntax_{label}", "Values", f"Document properties: Pages \"{text}\" (an exponent "
                 "letter with no digit after it: strtod backs up to before the letter)",
                 [_one(properties_dialog(refused_then(PAGES, 0, text, INVALID_NUMBER, "7")))],
                 check=_pages_number(text, kept))
            for label, text, kept in [("1e", "1e", 1)]]


# ----- client rules on arriving mail ---------------------------------------------------------------------------------

TEMPLATE_PATH = "C:\\TEMPLATES\\Reply.oft"


def template_saved(path: str, body: str = "Thanks, I'll read it soon."):
    """A step while Outlook runs: an .oft saved by Outlook's own object model, as a user saves one from a message
    window (File > Save As, Outlook Template): CreateItem(olMailItem), Body, SaveAs(path, olTemplate), Close."""
    def step(emu):
        from . import com

        item = com.create_object(emu, "Outlook.Application").call("CreateItem", 0)  # olMailItem
        item.put("Body", body)
        item.call("SaveAs", path, 2)  # olTemplate
        item.call("Close", 1)  # olDiscard
    return step


def replies(*wanted: str):
    """A check: the replies Outlook sent, out through the server's SMTP connector (with their subjects as the server
    makes them from PR_NORMALIZED_SUBJECT and PR_SUBJECT_PREFIX), are these subjects, in any order."""
    def check(emu, built: Built) -> List[str]:
        from . import exstore
        from .o97corpus_ui import _server_mail

        server = _server_mail(emu)
        got = [(exstore.with_subject(p).get(0x0037001E), [r.get(0x3003001E) for r in table])
               for p, table, _ in server.connectors.get("SMTP", [])]
        _note("Y_ReplyTemplate", replies=got, messages=built.messages)
        return [] if sorted(s for s, _ in got) == sorted(wanted) else [f"replies {got}, not {sorted(wanted)}"]
    return check


LEE = {"NAME": "Lee Park", "ADDRTYPE": "SMTP", "EMAIL": "lee@example.com"}


def from_lee(server) -> dict:
    """An arrive() extra: the message from Lee Park, someone outside, as Internet mail reaches the server: sender and
    represented sender SMTP lee@example.com, with a one-off entry ID (MS-OXCDATA 2.2.5.1) and the search key made as
    ExchangeServer.sender makes a mailbox's: the address type, a colon and the address, upper case, NUL-ended."""
    from . import exchange, exstore

    values = dict(LEE, ENTRYID=exchange.one_off_entry_id(LEE["NAME"], LEE["ADDRTYPE"], LEE["EMAIL"]),
                  SEARCH_KEY=f"{LEE['ADDRTYPE']}:{LEE['EMAIL']}".upper().encode() + b"\0")
    return {names[k]: v for names in (exstore.SENDER, exstore.SENT_REPRESENTING) for k, v in values.items()}


def both_of(*setups):
    """A server_setup: each of `setups` in turn."""
    def setup(server):
        for one in setups:
            one(server)
    return setup


def _running_cases() -> List[Case]:
    from .o97corpus import idle
    from .o97corpus_r3c import in_folder, note_rows_now
    from .o97corpus_run import NEW_MESSAGES, after_ok, arrive, click_main_window, remember
    from .o97corpus import RULES_WIZARD
    from .o97corpus_ui import delivered

    alert = RuleSpec([(0xCD, words("Alert"))], [(0x130, message("New alert"))], name="Alert")
    move = RuleSpec([(0xCD, words("Alert"))], [(0x12C, folder(MAILBOX_PATH + ["Projects"]))],
                    name="Alert to Projects")
    both = RuleSpec([(0xCD, words("Alert"))], [(0x12C, folder(MAILBOX_PATH + ["Projects"])),
                                               (0x130, message("New alert"))], name="Alert and move")
    reply = RuleSpec([(0xCD, words("Hello"))], [(0x12F, file_path(TEMPLATE_PATH))], name="Reply")
    return [
        # New puts each rule at the top of the list: made move, then alert, the alert rule runs first
        Case("Y_Run_AlertThenMove_SameMessage", "Options", "\"with Alert in the subject, notify me using New alert\" "
             "and, after it in the list, \"with Alert in the subject, move it to Projects\"; Update server Manually, "
             "OK; Alert mail arrives: the first rule lists it in New Messages of Interest, the second moves it, and "
             "the alert window is told of the move of a message it lists",
             [move, alert], after_ok(arrive("Alert one"), idle(30), click_main_window, idle(5), remember,
                                     note_rows_now("Y_Run_AlertThenMove_SameMessage"), manually=True),
             check=every(in_folder("Projects", "Alert one"),
                         note_rows("Y_Run_AlertThenMove_SameMessage", NEW_MESSAGES))),
        Case("Y_Run_AlertAndMove_Upload", "Options", "one rule, \"with Alert in the subject, notify me using New "
             "alert and move it to Projects\" (client-only, for the notice), OK uploads it: the server's rule only "
             "leaves a deferred action message (OP_DEFER_ACTION)", [both], after_ok()),
        Case("Y_DAM_AlertAndMove", "Options", "Y_Run_AlertAndMove_Upload's world; two Alert mails delivered while "
             "Outlook isn't running leave a deferred action message each, which Outlook takes as it starts (its "
             "rule's actions on the message in the Inbox, the store's receive folder): it moves each to Projects and "
             "lists it in New Messages of Interest; the second move is told to the window, which already lists the "
             "first mail", [], start=[idle(120), click_main_window, idle(5), remember,
                                      note_rows_now("Y_DAM_AlertAndMove")] + list(RULES_WIZARD),
             starts_with="Y_Run_AlertAndMove_Upload", server_setup=both_of(delivered(subject="Alert one"),
                                                                        delivered(subject="Alert two")),
             expect=[expected(both)],
             check=every(in_folder("Projects", "Alert one"), in_folder("Projects", "Alert two"),
                         note_rows("Y_DAM_AlertAndMove", NEW_MESSAGES))),
        Case("Y_Run_ReplyTemplate_SameSubject", "Options", "\"with Hello in the subject, reply using C:\\TEMPLATES\\"
             "Reply.oft\" (client-only), Update server Manually, OK; the template saved from Outlook's own message "
             "(its object model's SaveAs, Outlook Template); Internet mail from Lee Park (SMTP) \"Hello\", then "
             "\"RE: Hello\", then \"Hello again\" arrives: Outlook replies to the first and the third, and not to "
             "the second, whose subject without its prefix it has already replied to with this template",
             [reply], after_ok(template_saved(TEMPLATE_PATH), arrive("Hello", extra=from_lee, wait=120),
                               arrive("RE: Hello", extra=from_lee, wait=120),
                               arrive("Hello again", extra=from_lee, wait=120), manually=True),
             check=replies("RE: Hello", "RE: Hello again")),
    ]


# ----- rules made by hand, imported, then Modify (the wizard's set-up, 0x1003F552) ----------------------------------

def _hand_made_cases() -> List[Case]:
    report = (0x00CD, struct.pack("<I", 0) + _string("report"))  # "with report in the subject" (WordParameter)
    name = "Y_Import_NoEventFirstNoParameter_Modify"
    return [
        Case(name, "Options", "Import Rules from a file made by hand whose rule has no event (0x0190) and no item "
             "type (0x0064): \"sent directly to me\" (no parameter), \"with report in the subject\" and \"delete "
             "it\"; Modify, then Cancel; the rule deleted", [],
             [put_file(HAND_MADE, g0([("Made by hand" + SUFFIX, [TO_ME, report, DELETE_ELEMENT])])),
              *import_from(HAND_MADE), note_window(name), *press(0, MODIFY), note_window(f"{name} after"), click(2),
              *press(0, DELETE)],
             expect=[], check=note_messages(name)),
    ]


# ----- CArchive's string length at the end of Import's 0x1000-byte read buffer ---------------------------------------

PLAIN = [RECEIVED_EVENT, MESSAGES, TO_ME, DELETE_ELEMENT]  # "sent directly to me", "delete it"
IMPORT_BUFFER = 0x1000  # Import's CArchive: CArchive(file, load, 0x1000) (0x1003A587)


def _rule_length(k: int, first: bool) -> int:
    """The bytes g0 writes for a PLAIN rule named "P" * k + SUFFIX: the name (a length byte and the bytes), Enabled,
    RunError, ServerRule, the element count, and the elements (the first rule's first carries the class name)."""
    return 1 + k + len(SUFFIX) + 14 + (72 if first else 56)


def padded(last: bytes, at: int) -> bytes:
    """A G0 file of PLAIN rules whose last rule's name is the CArchive string `last`, with the rules before it named
    "PPP..." (at most 200 characters each, so that every read before `last` is a small one) so that `last` starts at
    offset `at`."""
    names: List[str] = []
    while True:
        gap = at - (len(g0([(n, PLAIN) for n in names])) if names else 2)
        if gap == 0:
            return g0([(n, PLAIN) for n in names] + [(last, PLAIN)])
        first = not names
        k = gap - _rule_length(0, first)
        if 1 <= k <= 200:
            names.append("P" * k + SUFFIX)
        elif k > 200:
            names.append("P" * min(200, gap - _rule_length(0, first) - _rule_length(1, False)) + SUFFIX)
        else:
            raise ValueError(f"no rules fill {gap} bytes")


def names_of(data: bytes) -> List[str]:
    """The rule names (before the tab) of a G0 file made by g0 from PLAIN rules, in file order."""
    count, p, names = struct.unpack_from("<H", data, 0)[0], 2, []
    for i in range(count):
        n, head = data[p], 1
        if n == 0xFF:
            n, head = struct.unpack_from("<H", data, p + 1)[0], 3
            if n == 0xFFFF:
                n, head = struct.unpack_from("<I", data, p + 3)[0], 7
        names.append(data[p + head:p + head + n].decode("cp1252").split("\t")[0])
        p += head + n + 14 + (72 if i == 0 else 56)
    return names


def _string_boundary_cases() -> List[Case]:
    word_name = "Boundary WordLength " + "-" * 280  # 255 bytes or more: 0xFF, a WORD length, the bytes
    files = {
        # 0xFF, 0xFFFF, then the DWORD length: its first two bytes the buffer's last
        "DwordLength": padded(dword_string("Boundary DwordLength" + SUFFIX), IMPORT_BUFFER - 5),
        # 0xFF the buffer's last byte, the WORD length after it
        "WordLength": padded(_string(word_name + SUFFIX), IMPORT_BUFFER - 1),
    }
    cases = []
    for label, data in files.items():
        name = f"Y_Import_String{label}_AtBufferEnd"
        cases.append(Case(name, "Options", "Import Rules from a file made by hand of rules \"sent directly to me, "
                          "delete it\", the last named with a CArchive string placed so that its length is read across "
                          f"the end of Import's 0x1000-byte read buffer ({label}): it loads, and Export writes every "
                          "rule back", [], [put_file(HAND_MADE, data), *import_from(HAND_MADE), note_window(name)],
                          expect=[expected(RuleSpec([SENT_DIRECTLY], [DELETE_IT], name=n))
                                  for n in reversed(names_of(data))],
                          check=note_messages(name)))
    return cases


# ----- the start-up load ------------------------------------------------------------------------------------------

def _startup_cases() -> List[Case]:
    from . import o97corpus_eg
    from .o97corpus_r3a import READ_ERROR, note, rules_file, shown
    from .o97corpus_r3c import note_footer

    made = next(c for c in o97corpus_eg.cases() if c.name == "Template_Reopen")
    renamed = [dict(r) for r in (made.expect if made.expect is not None else [expected(r) for r in made.rules])]
    for r in renamed:
        r["name"] = LONG_V

    def unknown_element(data: bytes) -> bytes:
        old = struct.pack("<II", 0x00C8, 0)  # "sent directly to me", no parameter
        if data.count(old) != 1:
            raise RuntimeError(f"Window_Three's own copy has {data.count(old)} 0x00C8 elements, not 1")
        return data.replace(old, struct.pack("<II", 0x0213, 0))

    return [
        Case("Y_Startup_UnknownElement", "Window", "Outlook started with Window_Three's own copy whose rule \"First\" "
             "has the element ID 0x0213 (a later version's) in place of 0x00C8: the start-up load stops with "
             "CArchiveException badIndex, which names no file; \"There was an error reading your rules:\" and its "
             "message, the file is deleted and the window opens with no rules; a rule made and OK", [A],
             starts_with="Three", server_from="", profile_setup=rules_file(unknown_element),
             check=every(shown(READ_ERROR), note("Y_Startup_UnknownElement"))),
        Case("Y_Startup_TemplateFolder_CRAtBufferEnd", "Window", "Outlook started with Template_Reopen's own copy, "
             "its rule renamed with a longer name and its template folder made \"C:\\TEMPLATES\\r\\n\" (length 14), "
             "so that the CR is the last byte of the start-up load's 0x200-byte read buffer: the LF after it is read "
             "after a refill, and the string ends at the line break; the rule turned off and on again, and OK saves "
             "the folder", [], toggle(0) + toggle(0), starts_with="Template_Reopen",
             profile_setup=rules_file(cr_at_buffer_end), expect=renamed,
             check=note_footer("Y_Startup_TemplateFolder_CRAtBufferEnd")),
    ]


# The rule's new name: Template_Reopen's own copy has its template folder's CR at offset 187; a name 324 bytes
# longer in the file (this many characters, and the WORD form's two more bytes) moves it to offset 0x1FF
LONG_V = "V" * 327
STARTUP_BUFFER = 0x200  # the start-up load's CArchive: CArchive(memory file, load, 0x200, buffer) (0x1000C7CA)


def cr_at_buffer_end(data: bytes) -> bytes:
    """Template_Reopen's own copy with its rule renamed (a longer name, in the 0xFF-and-WORD form) and its template
    folder made "C:\\TEMPLATES\\r\\n", so that the CR is the last byte of the start-up load's first 0x200-byte
    buffer and the LF comes only after a refill. The whole file is the load's memory file, read from its start."""
    old_name, old_folder = _string("Value" + SUFFIX), struct.pack("<I", 12) + b"C:\\TEMPLATES"
    if data.count(old_name) != 1 or data.count(old_folder) != 1:
        raise RuntimeError("Template_Reopen's own copy isn't as expected")
    data = data.replace(old_folder, struct.pack("<I", 14) + b"C:\\TEMPLATES\r\n")
    cr = data.index(b"C:\\TEMPLATES\r\n") + 12
    grow = STARTUP_BUFFER - 1 - cr  # the CR moved to the buffer's last byte
    length = len("Value" + SUFFIX) + grow - 2  # the WORD form's two more bytes
    if length - len(SUFFIX) != len(LONG_V):
        raise RuntimeError(f"the name would be {length - len(SUFFIX)} characters, not {len(LONG_V)}")
    return data.replace(old_name, _string(LONG_V + SUFFIX))


# Attachments on Y_Forward_ManyAttachments' message: the attachment table's rows (PR_ATTACH_NUM and
# PR_RENDERING_POSITION, 9 bytes each) must not all fit in one RopQueryRows reply
MANY_ATTACHMENTS = 300


def _forward_cases() -> List[Case]:
    from . import rtf
    from .o97corpus import PR_SUBJECT
    from .o97corpus_fwd import PR_HASATTACH, STARTS_WITH, _expect, rtf_message
    from .o97corpus_r3d import attachment, deliver_each, forwards

    see_this = rtf.from_text(b"See this: \r")
    return [
        Case("Y_Forward_ManyAttachments", "Options", f"ForwardCategory_Upload's world; a message with "
             f"{MANY_ATTACHMENTS} attachments (none placed in its RTF) delivered while Outlook isn't running, and "
             "forwarded as Outlook starts: the attachment table, read for the attachments' rendering positions, "
             "comes back in more than one batch", [], starts_with=STARTS_WITH,
             server_setup=deliver_each((rtf_message(see_this, {PR_SUBJECT: "Many", PR_HASATTACH: True}),
                                        [attachment(None) for _ in range(MANY_ATTACHMENTS)])),
             expect=_expect(), check=forwards("Y_Forward_ManyAttachments", {"Many": None})),
    ]


def arrive_all(subjects: Sequence[str], wait: int):
    """A step: Internet mail from Lee Park with each of `subjects` reaching the server at once, while Outlook runs,
    then `wait` seconds of Outlook's clock for it to run its rules on them all."""
    def step(emu):
        from . import clock
        from .o97corpus_run import arrive

        for subject in subjects:
            arrive(subject, extra=from_lee, wait=0)(emu)
        clock.allow_idle(emu, wait)
    return step


def note_replies(name: str):
    """A check that only records the replies Outlook sent, by subject, in the notes."""
    def check(emu, built: Built) -> List[str]:
        from . import exstore
        from .o97corpus_ui import _server_mail

        got = [exstore.with_subject(p).get(0x0037001E) for p, _, _ in _server_mail(emu).connectors.get("SMTP", [])]
        _note(name, replies=got, count=len(got), messages=built.messages)
        return []
    return check


def _many_replies_cases() -> List[Case]:
    from .o97corpus_run import after_ok

    reply = RuleSpec([(0xCD, words("Hello"))], [(0x12F, file_path(TEMPLATE_PATH))], name="Reply")
    first = [f"Hello {i:04d}" for i in range(1002)]
    # The key table (0x1003ED46): past 800 keys every new key also goes into a second table, and past 1000 the
    # first is dropped and the second takes its place. After the 1,002 keys only "Hello 0801" to "Hello 1001" are
    # remembered, so of these four only "Hello 1001" gets no second reply.
    again = ["Hello 0000", "Hello 0799", "Hello 0800", "Hello 1001"]
    return [
        Case("Y_Run_ReplyTemplate_ManySubjects", "Options", "Y_Run_ReplyTemplate_SameSubject's rule; 1,002 Internet "
             "mails from Lee Park with different subjects, \"Hello 0000\" to \"Hello 1001\", arrive at once, then "
             "four of them again: Outlook keeps the keys it has replied to in two sets, starting the second past 800 "
             "and dropping the first past 1000, so it replies again to Hello 0000, 0799 and 0800 but not 1001",
             [reply], after_ok(template_saved(TEMPLATE_PATH), arrive_all(first, 3600), arrive_all(again, 120),
                               manually=True),
             check=every(note_replies("Y_Run_ReplyTemplate_ManySubjects"),
                         replies(*[f"RE: {x}" for x in first + ["Hello 0000", "Hello 0799", "Hello 0800"]]))),
    ]


def cases() -> List[Case]:
    return (_description_cases() + _number_cases() + _running_cases() + _hand_made_cases()
            + _string_boundary_cases() + _startup_cases() + _forward_cases() + _many_replies_cases())
