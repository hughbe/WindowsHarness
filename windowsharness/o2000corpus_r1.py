"""Outlook 2000's first round of corpus cases (o2000corpus): every element its new-rule wizard offers, alone with a
typical value, for received and for sent messages; the types of rule on its first page; a rule with no conditions;
"stop processing more rules"; Export then Import; Outlook's own rules file read back when Outlook starts; files of
Outlook 97 and Outlook 98 imported; and the version stamp each file gets, with what Outlook 2000 leaves out of a file
for Outlook 98.

The Outlook 97 and Outlook 98 files are from their corpora (o98corpus_r1.outlook97_corpus).
"""

from __future__ import annotations

import json
import os
import struct
from typing import Callable, List, Optional

from . import o97corpus as c, o98corpus, o98corpus_r1 as r1, o98corpus_r3a
from .o97corpus_bc import messages_shown
from .o97corpus_r3c import every, put_file

# The elements the new-rule wizard offers, page by page, for each event, read from the wizard's check lists: Outlook
# 98's, with the six actions Outlook 2000 adds.
NEW_ACTIONS = [0x14A, 0x147, 0x148, 0x144, 0x146, 0x149]
RECEIVED = (r1.RECEIVED[0], [0x12C, 0x139, 0x12D, 0x14A, 0x12E, 0x147, 0x148, 0x144, 0x12F, 0x146, 0x130, 0x131, 0x132,
                             0x133, 0x136, 0x149, 0x137, 0x13F, 0x142], r1.RECEIVED[2])
SENT = r1.SENT


# Outlook 2000's own "Select a Reply Template" dialog, before Office's file dialog
LOOK_IN, TEMPLATE_FILE = 4480, 4097


def reply_template(path: str) -> c.Value:
    """Outlook 2000's own dialog of templates: User Templates in File System picked from Look In, the path typed into
    File name, and Open."""
    def ready(emu):
        emu.files[path.upper()] = bytearray(b"x")
    return c.Value([c.pick_library(LOOK_IN, b"User Templates in File System")] + c.replace_text(TEMPLATE_FILE, path)
                   + [c.click(c.IDOK)], {"path": path}, [ready])


def form(spec: c.FormSpec) -> c.Value:
    """Outlook 2000's "uses the form name form" opens MAPI's Choose Forms dialog, which takes several forms."""
    return c.Value(c.choose_forms([spec]), {"name": spec.name, "messageClass": spec.message_class})


def server_reply(subject: str, body: str) -> c.Value:
    """The message window Outlook opens for "have server reply using a specific message": the subject (Alt+J), Tab to
    the body, and Esc, which asks to save the changes."""
    return c.Value([c.keys(c.ALT, ord("J")), c.typed(subject), c.keys(0x09), c.typed(body), c.keys(0x1B)],
                   {"subject": subject})


def plain(element: int) -> Optional[c.Value]:
    if element in (0x147, 0x144):
        return c.people(c.ALICE)
    if element in (0xE4, 0x210):
        return form(c.VACATION)
    if element == 0x12F:
        return reply_template("C:\\TEMPLATES\\REPLY.oft")
    if element == 0x146:
        return server_reply("Away", "Back soon")
    if element == 0x149:
        return o98corpus.office_file("C:\\WINDOWS\\NOTEPAD.EXE")
    return r1.plain(element)


# ----- the version stamp, and files for and from Outlook 98 ----------------------------------------------------------

IDNO = 7
OLD, NEW = 970812, 980413  # the stamp of Outlook 98's files, and the one a rule only Outlook 2000 has needs
PRINT = (0x148, None)
INCOMPATIBLE = "incompatible with versions of Outlook earlier than Outlook 2000"  # as the action is ticked, and on Import
SEVERAL = "multiple words or phrases"
LATER = "The rules were created with a later version"
FOR_98, SAVED = "C:\\FOR98.RWZ", "C:\\SAVED.RWZ"
DOWN = 0x28


def stamps(export: int, own: int):
    """A check: the version stamps the export and Outlook's own copy start with (Rules §4.1)."""
    def check(_emu, built) -> List[str]:
        return [f"{name} is stamped {struct.unpack('<I', data[:4])[0]}, not {wanted}"
                for name, data, wanted in (("the export", built.export, export), ("the own copy", built.own, own))
                if data and struct.unpack("<I", data[:4])[0] != wanted]
    return check


def holds(*words: str):
    """A check: each of these strings is in the export, as a String8."""
    def check(_emu, built) -> List[str]:
        return [f"the export lacks {w!r}" for w in words if bytes([len(w)]) + w.encode("ascii") not in built.export]
    return check


def repeated(word: str):
    """A check: the export holds this string, as a String8, more than once."""
    def check(_emu, built) -> List[str]:
        count = built.export.count(bytes([len(word)]) + word.encode("ascii"))
        return [] if count > 1 else [f"the export has {word!r} {count} times"]
    return check


def export_for_98(path: str) -> List[Callable]:
    """Options, Export Rules, "Outlook 98 Compatible Rules Wizard rules (*.rwz)" picked from Save as type (Alt+T and
    the Down arrow), the path typed, Enter, and Cancel."""
    return ([c.click(c.OPTIONS), c.click(c.EXPORT_RULES), c.keys(c.ALT, ord("T")), c.keys(DOWN)]
            + c.replace_text(o98corpus.file_name_box, path) + [c.keys(c.ENTER), c.click(c.IDCANCEL)])


def file_kept(path: str, stamp: int, rules: int, *absent: str):
    """A check: the file `path` holds this stamp and this many rules (the u16 after the header's eight fields, Rules
    §4), without these strings."""
    def check(emu, built) -> List[str]:
        data = bytes(emu.files.get(path.upper(), b""))
        if not data:
            return [f"{path} wasn't written"]
        got = struct.unpack("<I", data[:4])[0], struct.unpack_from("<H", data, 36)[0]
        return ([] if got == (stamp, rules) else [f"{path} has the stamp and the number of rules {got}"]) + [
            f"{path} holds {text!r}" for text in absent if text.encode("ascii") in data]
    return check


def edited(path: str, change: Callable[[bytes], bytes]):
    """A step: the file `path` with its bytes changed."""
    def step(emu):
        emu.files[path.upper()] = bytearray(change(bytes(emu.files[path.upper()])))
    return step


def replaced(old: bytes, new: bytes, stamp: Optional[int] = None):
    """A change to a file: `old`, which is in it once, replaced with `new`; and its version stamp."""
    def change(data: bytes) -> bytes:
        assert data.count(old) == 1, data.count(old)
        data = data.replace(old, new)
        return data if stamp is None else struct.pack("<I", stamp) + data[4:]
    return change


def element(identifier: int, *strings: str) -> bytes:
    """An element after the first in a file: its object tag, its identifier, and one parameter of strings (Rules §5.3
    and §8), or no parameter."""
    data = struct.pack("<HI", 0x8001, identifier)
    if not strings:
        return data + struct.pack("<I", 0)
    return data + struct.pack("<II", 1, 0) + b"".join(bytes([len(t)]) + t.encode("ascii") for t in strings)


def outlook98_file(name: str) -> bytes:
    folder = os.path.join(os.path.dirname(r1.outlook97_corpus()), "Outlook98Corpus")
    with open(os.path.join(folder, *name.split("/")), "rb") as f:
        return f.read()


def outlook98_rules(name: str) -> list:
    folder = os.path.join(os.path.dirname(r1.outlook97_corpus()), "Outlook98Corpus")
    with open(os.path.join(folder, "Outlook98Corpus.json"), encoding="utf-8") as f:
        return json.load(f)[os.path.splitext(os.path.basename(name))[0]]["rules"]


# Exports of Outlook 98 that hold what it adds to Outlook 97: words in the message header, the junk-mail conditions,
# and "stop processing more rules"
OUTLOOK98_FILES = ["Conditions/Outlook98_Conditions_0x00E8.rwz", "Conditions/Outlook98_Conditions_0x00EB.rwz",
                   "Conditions/Outlook98_Conditions_0x00EC.rwz", "Exceptions/Outlook98_Exceptions_0x0213.rwz",
                   "Rules/Outlook98_Rules_StopProcessing.rwz"]


def shown_as(*wanted: str):
    """A step: the window's description of the first rule, kept, with each of these lines in it."""
    def step(emu):
        c.describe_rules(emu)
        lines = [line.strip() for line in emu.state["descriptions"][0]]
        emu.state["o2000_missing"] = [w for w in wanted if w not in lines]
    return step


def was_shown(emu, _built) -> List[str]:
    """A check: shown_as found its lines."""
    missing = emu.state.get("o2000_missing", ["the description wasn't read"])
    return [f"the description lacks {m!r}" for m in missing]


def version_cases() -> List[c.Case]:
    cases: List[c.Case] = []
    plain_rule = c.RuleSpec([c.SENT_DIRECTLY], [c.DELETE_IT], name="Plain")
    printed = c.RuleSpec([c.SENT_DIRECTLY], [PRINT], name="Print")
    two_words = c.RuleSpec([(0xCD, c.words("alpha", "beta"))], [c.DELETE_IT], name="Two words")
    expected = c.expected

    def add(name, covers, rules, window=None, expect=None, answers=None, check=None, own=None):
        cases.append(c.Case(name, "Versions", covers, rules, window or [], expect=expect, answers=answers or {},
                            check=check, expect_own=own))

    for ident in (0xCD, 0xCE, 0xCF, 0x1F9, 0x1FA, 0x1FB):
        value = (ident, c.words("alpha", "beta"))
        spec = (c.RuleSpec([c.SENT_DIRECTLY], [c.DELETE_IT], [value], name="Words") if ident >= 0x1F4
                else c.RuleSpec([value], [c.DELETE_IT], name="Words"))
        add(f"Words_0x{ident:04X}", "two words in one element, and Yes to the question about earlier versions", [spec],
            check=every(messages_shown(SEVERAL), stamps(NEW, NEW), holds("alpha", "beta")))
    # The question comes when OK closes the dialog of words, and No leaves the condition without a value
    steps = o98corpus_r3a.new() + [o98corpus_r3a.NEXT] + o98corpus_r3a.ticks((0xCD, c.words("alpha", "beta")))
    add("Words_No", "two words given for one condition, and No to the question about earlier versions; then Cancel",
        [plain_rule, c.RuleSpec(steps=steps + [c.click(c.IDCANCEL)])], expect=[expected(plain_rule)],
        answers={SEVERAL: IDNO}, check=every(messages_shown(SEVERAL), stamps(OLD, OLD)))
    add("Kept_After_Delete", "a rule only Outlook 2000 has made and deleted: the stamp stays 980413",
        [plain_rule, printed], c.press(0, c.DELETE), expect=[expected(plain_rule)], check=stamps(NEW, NEW))
    add("Export_For98", "three rules exported as \"Outlook 98 Compatible Rules Wizard rules (*.rwz)\": \"print it\" is "
        "left out, and the first of two words is kept", [plain_rule, printed, two_words], export_for_98(FOR_98),
        check=every(stamps(NEW, NEW), file_kept(FOR_98, OLD, 2, "beta", "Print")))
    add("Export_For98_None", "a rule only Outlook 2000 has exported for Outlook 98: the file has no rules", [printed],
        export_for_98(FOR_98), check=every(stamps(NEW, NEW), file_kept(FOR_98, OLD, 0)))
    add("Import_Outlook98", "five of Outlook 98's exports imported: " + ", ".join(OUTLOOK98_FILES), [],
        [step for name in OUTLOOK98_FILES for step in [put_file(SAVED, outlook98_file(name))] + c.import_from(SAVED)],
        expect=[rule for name in OUTLOOK98_FILES for rule in outlook98_rules(name)], check=stamps(OLD, OLD))

    # Outlook 2000 adds the list's name to the element again and again while the rule is made. A file stamped 980413
    # holds every copy; one stamped 970812 holds the first alone, as the Conditions cases do
    for ident, name in ((0xEB, "Junk Senders"), (0xEC, "Adult Content Senders")):
        add(f"Repeated_0x{ident:04X}", f"`0x{ident:04X}` and \"print it\", which needs the stamp 980413: the element "
            f"holds the name \"{name}\" several times",
            [c.RuleSpec([(ident, None)], [PRINT], name=f"Repeated 0x{ident:04X}")],
            check=every(stamps(NEW, NEW), repeated(name)))

    # The rule exported by Outlook 2000 itself, then changed on the disk, deleted in the window, and imported
    save = c.export_to(SAVED)
    clear = c.press(0, c.DELETE)
    delete_it = element(0x12D)

    def imported(name, covers, change, expect, answers=None, check=None, own=None):
        add(name, covers, [plain_rule], save + [edited(SAVED, change)] + clear + c.import_from(SAVED), expect,
            answers, check, own)

    print_file = replaced(delete_it, element(0x148), NEW)
    print_rule = [dict(expected(plain_rule), elements=["0x00C8", "0x0148"])]
    # The import keeps the file's stamp aside when it is higher than the save version, and OK makes it the save version
    # (0x3A885DB5, 0x3A885560), so an export before OK is still an Outlook 98 file, without the rule
    imported("Import_2000_Yes", "a file with \"print it\", stamped 980413, imported where the stamp is 970812: "
             "Yes. The export, made before OK, is stamped 970812 and has no rules, and Outlook's own copy, saved by OK, "
             "has the rule", print_file, [],
             check=every(messages_shown("If you import this rule"), stamps(OLD, NEW)), own=print_rule)
    imported("Import_2000_No", "the same file imported, and No: nothing is imported", print_file, [],
             answers={"If you import this rule": IDNO}, check=messages_shown("If you import this rule"))
    add("Import_98_After_2000", "a file stamped 970812 imported where a rule only Outlook 2000 has is held", [printed],
        [put_file(SAVED, outlook98_file(OUTLOOK98_FILES[0]))] + c.import_from(SAVED),
        expect=[expected(printed)] + outlook98_rules(OUTLOOK98_FILES[0]), check=stamps(NEW, NEW))
    for stamp, message, rules, own in (
            (980412, "will update your rules", [expected(plain_rule)], 980412),
            (980413, "If you import this rule", [expected(plain_rule)], 980413),
            (980414, "will update your rules", [expected(plain_rule)], 980414), (1000000, LATER, [], OLD)):
        imported(f"Import_Stamp{stamp}", f"a rule's file with its version stamp changed to {stamp}, imported",
                 lambda data, stamp=stamp: struct.pack("<I", stamp) + data[4:], rules,
                 check=every(messages_shown(message), stamps(OLD, own)))

    # "through the specified account" (0x00EE, 0x0214), which the wizard doesn't offer with this mail support. Once it
    # has read the two strings, Outlook looks the account up by the second, its ID in the Internet Account Manager, and
    # clears both when there is none (0x3A883D65), so the rule comes in with a value that isn't set, and OK refuses it
    account = ("kim@example.com", "1285009305")
    count = struct.pack("<HH", 4, 0xFFFF)  # the rule's number of elements, before the first element's object tag
    for ident, change, line in (
            (0xEE, replaced(element(0xC8), element(0xEE, *account), NEW), "when received through the specified account"),
            (0x214, lambda data: replaced(count, struct.pack("<HH", 5, 0xFFFF), NEW)(
                replaced(delete_it, delete_it + element(0x214, *account))(data)),
             "except when received through the specified account")):
        add(f"Import_0x{ident:04X}", f"a file with 0x{ident:04X} (\"through the specified account\"), an account "
            "parameter of two strings, stamped 980413, imported: Yes. The account's value isn't set, OK refuses the "
            "rule, and it is deleted", [plain_rule], save + [edited(SAVED, change)] + clear + c.import_from(SAVED)
            + [shown_as(line), c.click(c.IDOK)] + clear, [],
            check=every(messages_shown("If you import this rule", "has not been set"), was_shown))
    return cases


def cases() -> List[c.Case]:
    elements = c._element_cases(RECEIVED, SENT, plain)
    for case in elements:
        if case.name == "0x0146":
            case.answers = {"save changes": c.IDYES}
    return elements + o98corpus_r3a.type_cases() + r1._rule_cases() + r1._option_cases() + version_cases()
