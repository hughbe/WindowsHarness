"""Outlook 97's Rules Wizard (RULESWIZ.DLL) reading and writing rules streams.

The samples are the Outlook 97 exports in the OutlookRulesReader repository, next to this one. The tests
are skipped if it, or the Rules Wizard installer in it, isn't there.
"""

import glob
import os

import pytest

from windowsharness import binary

RULES_REPO = os.path.join(os.path.dirname(binary.REPO_DIR), "OutlookRulesReader")
RESOURCES = os.path.join(RULES_REPO, "Tests", "OutlookRulesReaderTests", "Resources")
# Not Outlook97Corpus: Outlook made those files in the harness itself, and they include its own copies, which aren't
# exports, and rules on folders of a message store, which the session here doesn't have.
SAMPLES = sorted(path for path in glob.glob(os.path.join(RESOURCES, "**", "Outlook97_*.rwz"), recursive=True)
                 if "Outlook97Corpus" not in path)

pytestmark = pytest.mark.skipif(not SAMPLES or not os.path.exists(binary.RULESWIZ_INSTALLER),
                                reason="needs the OutlookRulesReader repository next to this one")

REFUSED = "There was an error reading your rules:  your rules contains an incorrect schema."


def read(path):
    with open(path, "rb") as f:
        return f.read()


@pytest.fixture(scope="module")
def wizard():
    from windowsharness.ruleswiz import RulesWizard

    return RulesWizard()


def empty_rule():
    return read(next(s for s in SAMPLES if s.endswith("Outlook97_EmptyRule.rwz")))


@pytest.mark.parametrize("version, accepted", [(960705, False), (960706, True), (970102, True), (970103, False),
                                               (970812, False)])
def test_version_range(wizard, version, accepted):
    """Outlook 97 reads its own copy at versions 960706-970102 (Decompilation §3.5). Any other version is
    refused with a message, and the rules file is deleted."""
    from windowsharness.ruleswiz import profile_stream

    verdict = wizard.load(profile_stream(empty_rule(), version))
    assert verdict.error is None
    assert verdict.opened[0].upper() == wizard.rules_path()
    if accepted:
        assert verdict.messages == [] and verdict.deleted == []
    else:
        assert verdict.messages == [REFUSED]
        assert [p.upper() for p in verdict.deleted] == [wizard.rules_path()]


def test_export_is_not_a_profile_stream(wizard):
    """A G0 export starts with its rule count, which reads as a version far outside the range."""
    verdict = wizard.load(empty_rule())
    assert verdict.messages == [REFUSED]


def test_reads_the_profile_when_there_is_no_file(wizard):
    from windowsharness.ruleswiz import profile_stream

    data = profile_stream(empty_rule())
    verdict = wizard.load(data, where="profile")
    assert verdict.error is None and verdict.messages == []
    assert wizard.save() == data  # and saves to the file, never to the profile
    assert [e for e in wizard.emu.events if e[0] == "IProfSect::SetProps"] == []


@pytest.mark.parametrize("path", SAMPLES, ids=os.path.basename)
def test_round_trip(wizard, path):
    """Every Outlook 97 sample, as Outlook 97's own copy, loads without a message and saves back unchanged."""
    from windowsharness.ruleswiz import profile_stream

    data = profile_stream(read(path))
    verdict = wizard.load(data)
    assert verdict.error is None and verdict.messages == []
    assert wizard.save() == data


# ----- odd and malformed streams (OutlookRulesReader spec/Decompilation.md §3.6) --------------------------

import struct

from windowsharness.ruleswiz import profile_stream

BAD_FORMAT = "There was an error reading your rules:   has a bad format."


def subject_contains():
    """Outlook97_SubjectContains.rwz and the offsets of its first rule's fields."""
    g0 = read(next(s for s in SAMPLES if s.endswith("Outlook97_SubjectContains.rwz")))
    header = 3 + g0[2]  # count (2), then the name's length byte and the name: Enabled follows
    elements = header + 12  # after Enabled, RunError, ServerRule: the element count
    first = elements + 2 + 2 + 2 + 2 + 12  # after the new-class tag and "CRuleElement": the first element's ID
    second_tag = g0.find(b"\x01\x80", first)  # the second element's class reference
    return g0, header, elements, first, second_tag


def put(data, at, fmt, value):
    out = bytearray(data)
    struct.pack_into(fmt, out, at, value)
    return bytes(out)


def stream_at(g0, version, directory=b"C:\\TEMPLATES"):
    """A G1 stream with only the footer fields `version` has: TemplateDirectory from 960723, Timestamp from
    960820, Unknown from 960925."""
    from windowsharness.ruleswiz import NEW_PROFILE_HEADER

    out = struct.pack("<I8I", version, *NEW_PROFILE_HEADER) + g0
    if version >= 960723:
        out += struct.pack("<I", len(directory)) + directory
    if version >= 960820:
        out += struct.pack("<Id", 0, 35000.5)
    if version >= 960925:
        out += struct.pack("<I", 7)
    return out


@pytest.mark.parametrize("version", [960706, 960722, 960723, 960819, 960820, 960924, 960925, 970101])
def test_footer_fields_by_version(wizard, version):
    """Each footer field is read only from its version on; a field the stream doesn't have is saved with its
    default, and a missing Timestamp as a valid 0.0."""
    g0 = empty_rule()
    verdict = wizard.load(stream_at(g0, version))
    assert verdict.error is None and verdict.messages == []
    footer = wizard.save()[36 + len(g0):]
    directory = b"C:\\TEMPLATES" if version >= 960723 else b""
    expected = struct.pack("<I", len(directory)) + directory
    expected += struct.pack("<Id", 0, 35000.5 if version >= 960820 else 0.0)
    expected += struct.pack("<I", 7 if version >= 960925 else 0)
    assert footer == expected


def test_template_directory_limit(wizard):
    """Outlook 97 keeps 259 characters of a longer directory and reads the Timestamp and Unknown from the
    rest, without a message."""
    g0 = empty_rule()
    for length in (258, 259):
        data = profile_stream(g0, template_directory=b"D" * length)
        assert wizard.load(data).messages == [] and wizard.save() == data
    verdict = wizard.load(profile_stream(g0, template_directory=b"D" * 300))
    assert verdict.messages == [] and verdict.error is None
    footer = wizard.save()[36 + len(g0):]
    assert footer == struct.pack("<I", 259) + b"D" * 259 + b"D" * 16


def test_match_if_missing(wizard):
    """MatchIfMissing is read and written from 970102 on, and any value is kept. Built from Outlook 98's sample
    of 0x00DF, without its rule Flags (970812 only), and with the tab Outlook 97 adds to a rule name."""
    path = os.path.join(RESOURCES, "Conditions", "WithSelectedPropertiesOfDocumentsOrForms",
                        "Outlook98_WithSelectedPropertiesOfDocumentsOrForms.rwz")
    body = bytearray(read(path)[36:-20])  # the rule count and the rule
    del body[3 + body[2] + 12 : 3 + body[2] + 16]  # the rule's Flags
    assert read(path)[36:-20].startswith(bytes(body[:3 + body[2]]))
    untabbed = bytes(body)
    body[2] += 1
    body[3 + body[2] - 1 : 3 + body[2] - 1] = b"\t"
    g0 = bytes(body)

    def string_end(p):
        return p + 1 + g0[p]

    p = g0.find(b"\x03\x00\x05Title") + 2
    ends = []
    for _ in range(3):  # Field, PropTag, StringMatch, StringValue, six u32, DateValue, then MatchIfMissing
        p = string_end(string_end(p) + 8) + 24 + 12
        ends.append(p)
        p += 4
    without = bytearray(g0)
    for e in reversed(ends):
        del without[e : e + 4]

    data = profile_stream(g0)
    assert wizard.load(data).messages == [] and wizard.save() == data
    assert wizard.load(profile_stream(bytes(without), 970101)).messages == [] and wizard.save() == data
    verdict = wizard.load(profile_stream(g0, 970101))
    assert verdict.messages == ["There was an error reading your rules:  An attempt was made to access  past its end."]
    for value in (1, 0x12345678):
        changed = g0
        for e in ends:
            changed = put(changed, e, "<I", value)
        data = profile_stream(changed)
        assert wizard.load(data).messages == [] and wizard.save() == data
    # Outlook 97 writes a rule name as name, tab, template name: a name without a tab gains one
    assert wizard.load(profile_stream(untabbed)).messages == [] and wizard.save() == profile_stream(g0)


@pytest.mark.parametrize("field", [0, 4, 8], ids=["Enabled", "RunError", "ServerRule"])
@pytest.mark.parametrize("value", [2, 0xFFFFFFFF])
def test_rule_header_values_are_kept(wizard, field, value):
    g0, header, _, _, _ = subject_contains()
    data = profile_stream(put(g0, header + field, "<I", value))
    assert wizard.load(data).messages == [] and wizard.save() == data


def test_long_counts(wizard):
    """A count written as 0xFFFF and a u32 is read, and saved in the 2-byte form."""
    g0, _, elements, _, _ = subject_contains()
    for long_form in (b"\xff\xff" + struct.pack("<I", 1) + g0[2:],
                      g0[:elements] + b"\xff\xff" + struct.pack("<I", 3) + g0[elements + 2:]):
        assert wizard.load(profile_stream(long_form)).messages == []
        assert wizard.save() == profile_stream(g0)


def test_number_of_parameters(wizard):
    """Any non-zero NumberOfParameters means "has a parameter", and is saved as 1."""
    g0, _, _, first, _ = subject_contains()
    for value in (2, 0xFFFFFFFF):
        assert wizard.load(profile_stream(put(g0, first + 4, "<I", value))).messages == []
        assert wizard.save() == profile_stream(g0)
    # 0 makes the parameter's first bytes a null object tag: an empty slot the next step fails on
    verdict = wizard.load(profile_stream(put(g0, first + 4, "<I", 0)))
    assert verdict.error is not None and verdict.error.kind == "exception" and "unhandled exception 0xC0000005" in str(verdict.error)


@pytest.mark.parametrize("element", [0x7777, 0x0191, 0x00C7, 0])
def test_unknown_element_is_refused(wizard, element):
    g0, _, _, first, _ = subject_contains()
    verdict = wizard.load(profile_stream(put(g0, first, "<I", element)))
    assert verdict.messages == [BAD_FORMAT]
    assert [p.upper() for p in verdict.deleted] == [wizard.rules_path()]


@pytest.mark.parametrize("tag, message", [
    (0x8005, BAD_FORMAT),
    (0x0000, BAD_FORMAT),
    (0x8002, "There was an error reading your rules:  Out of memory."),
])
def test_bad_object_tag_is_refused(wizard, tag, message):
    g0, _, _, _, second_tag = subject_contains()
    assert wizard.load(profile_stream(put(g0, second_tag, "<H", tag))).messages == [message]


def test_refusal_resets_the_settings(wizard):
    """After a refusal, the next save writes the default header fields and no rules."""
    from windowsharness.ruleswiz import NEW_PROFILE_HEADER

    g0, _, _, first, _ = subject_contains()
    wizard.load(profile_stream(put(g0, first, "<I", 0x7777)))
    saved = wizard.save()
    assert struct.unpack_from("<9I", saved) == (970102, *NEW_PROFILE_HEADER)
    assert saved[36:38] == b"\x00\x00"


def test_refusal_takes_outlook_s_rules_off_the_server(wizard):
    """After a refusal Outlook 97 updates the first Exchange mailbox it finds, default store or not, with no rules:
    its own server rules (PR_RULE_PROVIDER "RuleOrganizer") go and the others stay. With no Exchange mailbox
    nothing is updated."""
    from windowsharness import mapi
    from windowsharness.mapi import StoreSpec

    g0, _, _, first, _ = subject_contains()
    bad = profile_stream(put(g0, first, "<I", 0x7777))
    own = {RULE_ID: 7, PROVIDER: "RuleOrganizer", NAME: "old", STATE: 1}
    other = {RULE_ID: 9, PROVIDER: "MSFT:MR", NAME: "other", STATE: 1}
    personal = StoreSpec(b"STORE-2", "Personal Folders", default=True)
    exchange = StoreSpec(STORE, "Mailbox", exchange=True, server_rules=[own, other])
    shown = {}
    try:
        for name, stores in (("personal", [personal]), ("exchange", [personal, exchange])):
            wizard.stores = stores
            mapi.server_rule_changes(wizard.emu).clear()
            start = len(wizard.emu.events)
            assert wizard.load(bad).messages == [BAD_FORMAT]
            shown[name] = [e[2] for e in wizard.emu.events[start:] if e[0] == "CreateDialogIndirectParamA"]
            if name == "personal":
                assert list(mapi.server_rule_changes(wizard.emu)) == []
    finally:
        wizard.stores = []
    assert shown == {"personal": [], "exchange": ["Updating the server"]}
    assert [r[NAME] for r in exchange.server_rules] == ["other"]


def test_stream_cut_short_gives_the_same_result_whatever_is_in_memory(wizard):
    """A stream that ends early is refused, accepted or crashes according to where it ends. Filling the heap, the
    stack and the memory after the stream's buffer with other bytes changes nothing."""
    from windowsharness import emu as emu_module

    emu, data = wizard.emu, profile_stream(sample("BodyContains"))
    heap_alloc, more_name = emu.handlers["HeapAlloc"], "MAPI32#15"
    more = emu.handlers[more_name]
    restore = emu.restore
    fill = [b""]

    def filled(size):
        return (fill[0] * (size // len(fill[0]) + 1))[:size] if fill[0] else bytes(size)

    def new_heap_block(e, heap, flags, size):
        p = e.alloc(size)
        if not flags & 8:  # HEAP_ZERO_MEMORY
            e.write(p, filled(size))
        return p

    def new_mapi_block(e, size, base, p_out):  # with 256 bytes after it that a read past its end would see
        p = e.alloc(size + 256)
        e.write(p, filled(size + 256))
        e.put_u32(p_out, p)
        return 0

    def restore_and_fill(snapshot):
        restore(snapshot)
        emu.write(emu.stack_base, filled(emu_module.STACK_SIZE - 0x200))

    def result(cut):
        verdict = wizard.load(data[:cut])
        if verdict.error is not None:
            return verdict.error.kind
        return verdict.messages[0].rsplit(":", 1)[1].strip() if verdict.messages else "accepted"

    cuts = (30, 32, 63, 74, 95, 99, 127)
    seen = {}
    emu.handlers["HeapAlloc"], emu.handlers[more_name] = (new_heap_block, 3), (new_mapi_block, more[1])
    emu.restore = restore_and_fill
    try:
        for pattern in (b"", b"\xcd", b"\xff\x00"):
            fill[0] = pattern
            seen[pattern] = [result(cut) for cut in cuts]
    finally:
        emu.handlers["HeapAlloc"], emu.handlers[more_name] = heap_alloc, more
        del emu.restore
    assert seen[b""] == ["has a bad format.", "An attempt was made to access  past its end.", "accepted",
                         "contained an unexpected object.", "exception", "exception", "has a bad format."]
    assert seen[b"\xcd"] == seen[b""] and seen[b"\xff\x00"] == seen[b""]


# ----- Import Rules and Export Rules, through the Rules Wizard dialog ---------------------------------------

IMPROPER_FORMAT = "The file you are trying to import has an improper format. No rules were added."
FOLDER_SAMPLES = ("Outlook97_MoveToFolder.rwz", "Outlook97_MoveCopyToFolder.rwz")


def open_empty_dialog(wizard):
    wizard.load(profile_stream(b"\x00\x00"))
    wizard.open_dialog()
    assert wizard.dialog_rule_count() == 0


@pytest.mark.parametrize("path", [s for s in SAMPLES if not s.endswith(FOLDER_SAMPLES)], ids=os.path.basename)
def test_import_export_round_trip(wizard, path):
    """An Outlook 97 export imported by Outlook 97's Import Rules and exported by its Export Rules comes back
    byte for byte."""
    data = read(path)
    open_empty_dialog(wizard)
    verdict = wizard.import_rules(data)
    assert verdict.error is None and verdict.messages == []
    assert wizard.dialog_rule_count() == struct.unpack_from("<H", data)[0]
    assert wizard.export_rules() == data
    assert wizard.last_export.messages == []


@pytest.mark.parametrize("name", FOLDER_SAMPLES)
def test_import_folder_not_in_profile(wizard, name):
    """When the folder's message store isn't in the profile, Outlook 97 empties the folder, disables the rule and
    marks it as failed. (The harness's session has no message stores.)"""
    data = read(next(s for s in SAMPLES if s.endswith(name)))
    open_empty_dialog(wizard)
    assert wizard.import_rules(data).messages == []
    out = wizard.export_rules()
    header = 3 + data[2]
    assert struct.unpack_from("<II", data, header) == (1, 0)  # Enabled, RunError
    assert struct.unpack_from("<II", out, header) == (0, 1)
    assert b"outlook.pst" in data and b"outlook.pst" not in out
    assert len(out) < len(data)


@pytest.mark.parametrize("label", ["profile copy", "Outlook 98", "garbage", "one byte"])
def test_import_accepts_only_exports(wizard, label):
    """Import Rules reads only G0 exports: a stream with a version stamp is refused like garbage."""
    g0, _, _, _, _ = subject_contains()
    outlook98 = read(os.path.join(RESOURCES, "Conditions", "BodyContainsCondition", "Outlook98_BodyContains.rwz"))
    data = {"profile copy": profile_stream(g0), "Outlook 98": outlook98, "garbage": b"\x05\x00hello world",
            "one byte": b"\x01"}[label]
    open_empty_dialog(wizard)
    verdict = wizard.import_rules(data)
    assert verdict.messages == [IMPROPER_FORMAT]
    assert wizard.dialog_rule_count() == 0


def test_export_with_no_rules(wizard):
    open_empty_dialog(wizard)
    assert wizard.export_rules() is None
    assert wizard.last_export.messages == ["There are no rules defined for export."]


# ----- folders, against the message stores in the profile ---------------------------------------------------


def folder_of(g0):
    """(folder entry ID, store entry ID, folder name) of the first move or copy action in a G0 stream."""
    for ident in (0x012C, 0x0139):
        p = g0.find(struct.pack("<III", ident, 1, 0))  # identifier, one parameter, Reserved
        if p >= 0:
            p += 12
            n = struct.unpack_from("<I", g0, p)[0]
            folder, p = g0[p + 4 : p + 4 + n], p + 4 + n
            n = struct.unpack_from("<I", g0, p)[0]
            store, p = g0[p + 4 : p + 4 + n], p + 4 + n
            return folder, store, g0[p + 1 : p + 1 + g0[p]].decode("cp1252")
    return None


def import_with_stores(wizard, data, stores):
    wizard.stores = stores
    try:
        open_empty_dialog(wizard)
        assert wizard.import_rules(data).messages == []
        return wizard.export_rules()
    finally:
        wizard.stores = []


@pytest.mark.parametrize("name", FOLDER_SAMPLES)
def test_folder_resolves(wizard, name):
    """A folder in a store of the profile is kept, with the name the store gives it."""
    from windowsharness.mapi import StoreSpec

    data = read(next(s for s in SAMPLES if s.endswith(name)))
    folder, store, folder_name = folder_of(data)
    assert import_with_stores(wizard, data, [StoreSpec(store, "Personal Folders", {folder: folder_name})]) == data

    renamed = import_with_stores(wizard, data, [StoreSpec(store, "Personal Folders", {folder: "Renamed"})])
    assert folder_of(renamed) == (folder, store, "Renamed")
    header = 3 + renamed[2]
    assert struct.unpack_from("<II", renamed, header) == (1, 0)  # still enabled, no error

    # the top of the store's folders is named after the store
    top = import_with_stores(wizard, data, [StoreSpec(store, "My Store", {folder: "Top"}, subtree=folder)])
    assert folder_of(top) == (folder, store, "My Store")


def test_read_only_folder_counts_as_missing(wizard):
    from windowsharness.mapi import StoreSpec

    data = read(next(s for s in SAMPLES if s.endswith("Outlook97_MoveToFolder.rwz")))
    folder, store, folder_name = folder_of(data)
    out = import_with_stores(wizard, data, [StoreSpec(store, "Personal Folders", {folder: folder_name},
                                                      read_only=(folder,))])
    assert struct.unpack_from("<II", out, 3 + out[2]) == (0, 1)
    assert folder_of(out)[2] == ""


def test_folders_are_checked_by_the_dialog_not_the_load(wizard):
    """Loading Outlook 97's own copy keeps a folder whose store is gone; opening the dialog checks it."""
    from windowsharness.mapi import StoreSpec

    data = read(next(s for s in SAMPLES if s.endswith("Outlook97_MoveToFolder.rwz")))
    folder, store, folder_name = folder_of(data)
    assert wizard.load(profile_stream(data)).messages == [] and wizard.save() == profile_stream(data)
    wizard.load(profile_stream(data))
    wizard.open_dialog()
    out = wizard.export_rules()
    assert struct.unpack_from("<II", out, 3 + out[2]) == (0, 1)

    wizard.stores = [StoreSpec(store, "Personal Folders", {folder: folder_name})]
    try:
        wizard.load(profile_stream(data))
        wizard.open_dialog()
        assert wizard.export_rules() == data
    finally:
        wizard.stores = []


# ----- running rules on messages ---------------------------------------------------------------------------
# Each condition sample gets a "move a copy to the specified folder" action, so a match shows up as a copy.

STORE, COPIES = b"STORE-0001", b"FOLDER-COPIES"
SUBJECT, BODY, CLASS = 0x0037001E, 0x1000001E, 0x001A001E


def with_copy(g0):
    """A one-rule G0 stream with "move a copy to the specified folder" (0x0139) added."""
    n = g0[2]
    at = 3 + n + 12
    count = struct.unpack_from("<H", g0, at)[0]
    name = b"Copies"
    param = (struct.pack("<I", 0) + struct.pack("<I", len(COPIES)) + COPIES + struct.pack("<I", len(STORE)) + STORE
             + bytes([len(name)]) + name)
    return g0[:at] + struct.pack("<H", count + 1) + g0[at + 2 :] + struct.pack("<HII", 0x8001, 0x0139, 1) + param


PSETID_COMMON = bytes.fromhex("0820060000000000c000000000000046")


def named(wizard, name, kind: int) -> int:
    """The tag of a named property of type `kind`: a string name in PS_PUBLIC_STRINGS, or a number in PSETID_Common
    (0x8530 is PidLidFlagRequest, 0x8503 PidLidReminderSet). The store gives IDs from 0x8000 in the order names are
    first asked for, so earlier runs decide them; a name not asked for yet gets the next one, as it would."""
    from windowsharness.mapi import PS_PUBLIC_STRINGS

    key = (PS_PUBLIC_STRINGS, 1, name) if isinstance(name, str) else (PSETID_COMMON, 0, name)
    names = wizard.emu.__dict__.setdefault("_named_props", {})
    return (names.setdefault(key, 0x8000 + len(names)) << 16) | kind


def matches(wizard, sample, props, recipients=(), g0=None):
    from windowsharness.mapi import StoreSpec

    g0 = g0 if g0 is not None else read(next(s for s in SAMPLES if s.endswith(f"Outlook97_{sample}.rwz")))
    wizard.stores = [StoreSpec(STORE, "Mailbox", {COPIES: "Copies"}, default=True)]
    try:
        assert wizard.load(profile_stream(with_copy(g0))).messages == []
        run = wizard.run_rules({CLASS: "IPM.Note", SUBJECT: "", **props}, recipients=list(recipients))
        assert run.error is None, run.error
        return run.copied_to == ["Copies"]
    finally:
        wizard.stores = []


def test_words_are_substrings_ignoring_case(wizard):
    assert matches(wizard, "SubjectContains", {SUBJECT: "HELLO WORD"})
    assert matches(wizard, "SubjectContains", {SUBJECT: "swordfish"})
    assert not matches(wizard, "SubjectContains", {SUBJECT: "world"})
    assert not matches(wizard, "SubjectContains", {SUBJECT: "x", BODY: "word"})
    assert matches(wizard, "BodyContains", {BODY: "a WORD"})
    assert not matches(wizard, "BodyContains", {SUBJECT: "word"})
    assert matches(wizard, "SubjectOrBodyContains", {SUBJECT: "x", BODY: "sword"})


def test_flagged_needs_flag_status_2_and_the_same_text(wizard):
    """The sample's flag is "Do not Forward": PR_FLAG_STATUS must be 2 and the text equal, ignoring case."""
    status, text = 0x10900003, named(wizard, 0x8530, 0x001E)  # PR_FLAG_STATUS, PidLidFlagRequest
    assert matches(wizard, "Flagged", {status: 2, text: "Do not Forward"})
    assert matches(wizard, "Flagged", {status: 2, text: "DO NOT FORWARD"})
    assert not matches(wizard, "Flagged", {status: 2, text: "Do not Forward please"})
    assert not matches(wizard, "Flagged", {status: 2, text: "Forward"})
    assert not matches(wizard, "Flagged", {status: 2})
    for other in (None, 1, 3):
        props = {text: "Do not Forward"} if other is None else {status: other, text: "Do not Forward"}
        assert not matches(wizard, "Flagged", props)


def test_size_is_rounded_up_to_kilobytes(wizard):
    """The sample's range is 10 to 20 KB: sizes are rounded up to whole kilobytes, and both ends are included."""
    results = {n: matches(wizard, "SizeInSpecificRange", {0x0E080003: n}) for n in (9216, 9217, 10240, 20480, 20481)}
    assert results == {9216: False, 9217: True, 10240: True, 20480: True, 20481: False}


def test_has_attachment_reads_message_flags(wizard):
    assert matches(wizard, "HasAttachment", {0x0E070003: 0x10})  # PR_MESSAGE_FLAGS, MSGFLAG_HASATTACH
    assert not matches(wizard, "HasAttachment", {0x0E1B000B: 1})  # PR_HASATTACH is not read


def test_to_and_cc_me(wizard):
    to_me, cc_me, recip_me = 0x0057000B, 0x0058000B, 0x0059000B
    assert matches(wizard, "SentDirectlyToMe", {to_me: 1})
    assert matches(wizard, "NameNotInToBox", {})
    assert not matches(wizard, "NameNotInToBox", {to_me: 1})
    assert matches(wizard, "NameInCcBox", {cc_me: 1})
    assert matches(wizard, "NameInToOrCcBox", {cc_me: 1})
    assert not matches(wizard, "NameInToOrCcBox", {recip_me: 1})


def test_sent_only_to_me(wizard):
    """PR_MESSAGE_TO_ME, one name in PR_DISPLAY_TO and nothing in PR_DISPLAY_CC."""
    to_me, display_to, display_cc = 0x0057000B, 0x0E04001E, 0x0E03001E
    assert matches(wizard, "SentOnlyToMe", {to_me: 1, display_to: "Me", display_cc: ""})
    assert not matches(wizard, "SentOnlyToMe", {to_me: 1, display_to: "Me; Other", display_cc: ""})
    assert not matches(wizard, "SentOnlyToMe", {to_me: 1, display_to: "Me", display_cc: "Other"})


def test_message_classes(wizard):
    assert matches(wizard, "OutOfOffice", {CLASS: "ipm.note.rules.ooftemplate.microsoft"})
    assert matches(wizard, "UsesForm", {CLASS: "ipm.contact"})
    assert not matches(wizard, "UsesForm", {CLASS: "IPM.Contact.Sub"})


def test_importance_sensitivity_and_category(wizard):
    assert matches(wizard, "Importance", {0x00170003: 2}) and not matches(wizard, "Importance", {0x00170003: 1})
    assert matches(wizard, "Sensitivity", {0x00360003: 1}) and not matches(wizard, "Sensitivity", {})
    keywords = keywords_tag(wizard)
    assert matches(wizard, "AssignedToCategory", {keywords: ["x", "Category"]})
    assert not matches(wizard, "AssignedToCategory", {keywords: ["categoryx"]})


def test_addresses_are_matched_by_search_key(wizard):
    """The sender's and recipients' words are looked for in search keys, upper-cased, and only for SMTP senders;
    "from" and "sent to" compare search keys exactly (To and Cc recipients, not Bcc)."""
    sender_type, sender_key = 0x0C1E001E, 0x0C1D0102
    assert matches(wizard, "SenderAddressContains", {sender_type: "smtp", sender_key: b"SMTP:SWORD@X.COM"})
    assert not matches(wizard, "SenderAddressContains", {sender_type: "EX", sender_key: b"EX:/O=ORG/CN=SWORD"})
    assert not matches(wizard, "SenderAddressContains", {0x0C1F001E: "sword@x.com", sender_type: "SMTP"})
    assert matches(wizard, "RecipientAddressContains", {},
                   [{0x300B0102: b"SMTP:SWORD@X", 0x3002001E: "SMTP", 0x3003001E: "a@b", 0x0C150003: 1}])

    g0 = read(next(s for s in SAMPLES if s.endswith("Outlook97_From.rwz")))
    start = g0.find(b"SMTP:")
    key = g0[start : g0.index(b"\x00", start) + 1]  # the sample's own address, with its NUL
    assert matches(wizard, "From", {sender_type: "SMTP", sender_key: key})
    assert not matches(wizard, "From", {sender_type: "SMTP", sender_key: key[:-1]})
    for kind, expected in ((1, True), (2, True), (3, False)):
        assert matches(wizard, "SentTo", {}, [{0x300B0102: key, 0x3002001E: "SMTP", 0x0C150003: kind}]) == expected


def test_date_span(wizard):
    """After a day means after its last second; before a day means up to its first second (local time, which
    is UTC here)."""
    import calendar

    src = read(next(s for s in SAMPLES if s.endswith("Outlook97_ReceivedInSpecificDateSpan.rwz")))
    at = src.find(b"\xe1\x00\x00\x00\x01\x00\x00\x00") + 12
    g0 = src[:at] + struct.pack("<IIdIId", 1, 0, 34700.0, 1, 0, 35431.0) + src[at + 32 :]  # 1995-01-01, 1997-01-01

    def received(*when):
        return {0x0E060040: (calendar.timegm(when + (0,) * (6 - len(when)) + (0, 0, 0)) + 11644473600) * 10**7}

    assert not matches(wizard, None, received(1995, 1, 1, 23, 59), g0=g0)
    assert matches(wizard, None, received(1995, 1, 2, 0, 1), g0=g0)
    assert matches(wizard, None, received(1997, 1, 1, 0, 0), g0=g0)
    assert not matches(wizard, None, received(1997, 1, 1, 12), g0=g0)


def test_delete_moves_to_deleted_items(wizard):
    from windowsharness.mapi import StoreSpec

    wizard.stores = [StoreSpec(STORE, "Mailbox", {}, default=True)]
    try:
        wizard.load(profile_stream(read(next(s for s in SAMPLES if s.endswith("Outlook97_Delete.rwz")))))
        run = wizard.run_rules({CLASS: "IPM.Note", SUBJECT: "x"})
    finally:
        wizard.stores = []
    kinds = [a[0] for a in run.actions]
    assert kinds == ["CopyMessages", "SetReadFlag", "DeleteMessages"]
    assert run.actions[0][1:3] == ("Inbox", "Deleted Items") and run.actions[2][1] == "Inbox"


# ----- actions, and how the rules are processed --------------------------------------------------------------

NOW = 124649280000000000  # the harness's clock, 1996-01-01 00:00 UTC, as a FILETIME
DAY = 864000000000
DESCRIPTOR = b"\xff\xff\x00\x00\x0c\x00CRuleElement"


def sample(name):
    return read(next(s for s in SAMPLES if s.endswith(f"Outlook97_{name}.rwz")))


def one_rule(name):
    return sample(name)[2:]


def rule_set(*bodies):
    """A G0 stream of several rules: only the first element of the stream declares the class."""
    out = struct.pack("<H", len(bodies))
    for i, body in enumerate(bodies):
        out += body if i == 0 else body.replace(DESCRIPTOR, b"\x01\x80", 1)
    return out


def run_on(wizard, g0, props=None, mode=0, stores=None, recipients=()):
    from windowsharness.mapi import StoreSpec

    wizard.stores = stores or [StoreSpec(STORE, "Mailbox", {}, default=True)]
    try:
        assert wizard.load(profile_stream(g0)).messages == []
        run = wizard.run_rules(props or {CLASS: "IPM.Note", SUBJECT: "x"}, recipients=list(recipients), mode=mode)
        assert run.error is None, run.error
        return run
    finally:
        wizard.stores = []


def set_props(run):
    return {a[1]: a[2] for a in run.actions if a[0] == "SetProps"}


def test_message_changing_actions(wizard):
    keywords = keywords_tag(wizard)
    assert set_props(run_on(wizard, sample("AssignToCategory"))) == {keywords: ["category"]}
    assert set_props(run_on(wizard, sample("MarkAsImportance"))) == {0x00170003: 2}
    assert set_props(run_on(wizard, sample("NotifyRead"), mode=2)) == {0x0029000B: 1}
    assert set_props(run_on(wizard, sample("NotifyDelivered"), mode=2)) == {0x0023000B: 1}
    assert set_props(run_on(wizard, sample("DeferDelivery"), mode=2)) == {0x000F0040: NOW + 60 * 10**7}


def test_flags(wizard):
    flag = set_props(run_on(wizard, sample("FlagForFollowUp")))
    due = NOW + DAY  # Days is 1
    request, reminder = named(wizard, 0x8530, 0x001E), named(wizard, 0x8503, 0x000B)
    assert flag[request] == "Follow up" and flag[0x00300040] == due and flag[0x10900003] == 2
    assert flag[0x0C17000B] == 1 and flag[0x0063000B] == 1 and flag[reminder] == 1
    assert set_props(run_on(wizard, sample("FlagForAction"), mode=2))[0x00300040] == NOW + 20 * DAY
    cleared = run_on(wizard, sample("ClearFlag"))
    assert set_props(cleared) == {reminder: 0}
    removed = {a[1] >> 16 for a in cleared.actions if a[0] == "DeleteProps"}
    flags = {named(wizard, n, 0) >> 16 for n in (0x8530, 0x8531, 0x8560, 0x8502)}
    assert {0x0030, 0x0C17, 0x0063, 0x1090} | flags <= removed


def test_categories_are_added_once(wizard):
    keywords = keywords_tag(wizard)
    g0 = sample("AssignToCategory")
    assert set_props(run_on(wizard, g0, {CLASS: "IPM.Note", keywords: ["Old"]})) == {keywords: ["Old", "category"]}
    assert set_props(run_on(wizard, g0, {CLASS: "IPM.Note", keywords: ["CATEGORY"]})) == {}


def test_delete_forward_and_cc(wizard):
    deleted = run_on(wizard, sample("Delete"))
    assert [a for a in deleted.actions if a[0] == "CopyMessages"][0][2:] == ("Deleted Items", [b"MESSAGE-0001"], 1)

    forward = run_on(wizard, sample("Forward"), {CLASS: "IPM.Note", SUBJECT: "subject"})
    sent = [a for a in forward.actions if a[0] == "SubmitMessage"]
    assert len(sent) == 1 and sent[0][1] == "Outbox"
    assert sent[0][2][SUBJECT] == "FW: subject" and sent[0][2][0x0005000B] == 1  # PR_AUTO_FORWARDED
    assert sent[0][2][0x0E0A0102] == b"FOLDER-SENT"  # PR_SENTMAIL_ENTRYID
    assert sent[0][3]  # the forward-to recipients

    cc = run_on(wizard, sample("Cc"), mode=2)
    added = [a for a in cc.actions if a[0] == "ModifyRecipients"]
    assert added and added[0][2] == 2 and all(r.get(0x0C150003) == 2 for r in added[0][3])  # MAPI_CC


def test_play_sound(wizard):
    g0 = sample("PlaySound")
    wizard.emu.state.pop("sounds_played", None)
    run_on(wizard, g0)
    assert wizard.emu.state.get("sounds_played") is None  # the file isn't there: nothing is played
    from windowsharness.mapi import StoreSpec

    wizard.stores = [StoreSpec(STORE, "Mailbox", {}, default=True)]
    try:
        wizard.load(profile_stream(g0))
        wizard.emu.files["C:\\WINDOWS\\MEDIA\\CHIMES.WAV"] = bytearray(b"RIFF")
        wizard.run_rules({CLASS: "IPM.Note"})
        assert wizard.emu.state["sounds_played"] == [("C:\\WINDOWS\\Media\\chimes.wav", 0x20000)]  # SND_FILENAME
    finally:
        wizard.stores = []


def test_processing(wizard):
    keywords = keywords_tag(wizard)
    category = one_rule("AssignToCategory")
    assert set_props(run_on(wizard, rule_set(category), mode=2)) == {}  # a rule for arriving messages
    assert set_props(run_on(wizard, sample("NotifyRead"), mode=0)) == {}  # a rule for sent messages
    n = category[0]
    disabled = category[: 1 + n] + struct.pack("<I", 0) + category[1 + n + 4 :]
    enabled_2 = category[: 1 + n] + struct.pack("<I", 2) + category[1 + n + 4 :]
    assert set_props(run_on(wizard, rule_set(disabled))) == {}
    assert set_props(run_on(wizard, rule_set(enabled_2))) == {keywords: ["category"]}
    # delete ends the run; the rules before it still run
    assert set_props(run_on(wizard, rule_set(one_rule("Delete"), category))) == {}
    assert set_props(run_on(wizard, rule_set(category, one_rule("Delete")))) == {keywords: ["category"]}


def event_flags(g0, flags):
    """A stream's first 0x0190 ("apply this rule after the message arrives") with these flags."""
    return put(g0, g0.find(b"\x90\x01\x00\x00") + 12, "<I", flags)


def item_types(g0, value):
    """A stream's first 0x0064 ("for each message") with this ItemTypes."""
    return put(g0, g0.find(b"\x01\x80\x64\x00\x00\x00") + 14, "<I", value)


def test_event_flags_in_each_mode(wizard):
    """Flag 0x1 matches only in mode 0 (new mail), and 0x4 only in mode 2 (a message being sent). Other bits and
    other modes match nothing."""
    for name in ("AssignToCategory", "NotifyRead"):
        for flags in (0, 1, 2, 4, 5, 8, 0xFFFFFFFF):
            for mode in (0, 1, 2, 3, 4, 6):
                ran = bool(set_props(run_on(wizard, event_flags(sample(name), flags), mode=mode)))
                assert ran == bool((mode == 0 and flags & 1) or (mode == 2 and flags & 4)), (name, flags, mode)


@pytest.mark.parametrize("flags, text", [
    (1, "after the message arrives"),
    (4, "after I send the message"),
    (5, "after the message arrives or after I send the message"),
    (8, "after the server receives the message"),
    (0xD, "after the message arrives or after I send the message or after the server receives the message"),
    (0xFFFFFFFF, "after the message arrives or after I send the message or after the server receives the message"),
    (2, "after arrival"),  # the placeholder: no bit with a text
    (0, "after arrival"),
])
def test_event_text_in_the_window(wizard, flags, text):
    """The window's description names bits 0x1, 0x4 and 0x8, joined by " or "; ItemTypes changes nothing."""
    try:
        for value in (1, 0, 2):
            open_window(wizard, item_types(event_flags(sample("AssignToCategory"), flags), value))
            assert wizard.window_description(0) == ["Apply this rule " + text, "assign it to the ", "category",
                                                    " category"]
    finally:
        wizard.stores = []


@pytest.mark.parametrize("flags, event, saved", [
    (1, "received", 1), (4, "sent", 4), (5, "received", 1), (9, "received", 1), (0xD, "received", 1),
    (0xFFFFFFFF, "received", 1), (0xC, "sent", 4),
])
def test_modify_keeps_one_event(wizard, flags, event, saved):
    """Modify shows "received" when the flags have 0x1, else "sent" when they have 0x4; finishing saves 1 or 4.
    (With neither bit the start page's choice is never set, so what it shows depends on leftover memory.)"""
    out = {}

    def script(rule):
        out["event"] = rule.event()
        rule.next()
        out["offered"] = len(rule.offered())
        rule.next()
        rule.next()
        rule.next()
        rule.draw()
        out["finished"] = rule.finish()

    try:
        open_window(wizard, event_flags(sample("AssignToCategory"), flags))
        wizard.modify_rule(0, script)
        data = wizard.close_dialog()
    finally:
        wizard.stores = []
    assert out["event"] == event and out["finished"] and out["offered"] > 0
    assert struct.unpack_from("<I", data, data.find(b"\x90\x01\x00\x00") + 12)[0] == saved


@pytest.mark.parametrize("flags, uploaded", [(1, True), (4, False), (5, True), (8, True), (9, True), (0xC, False),
                                             (0, True), (2, True), (0xFFFFFFFF, True)])
def test_event_flags_and_upload(wizard, flags, uploaded):
    """A rule isn't uploaded only when its flags have 0x4 without 0x1."""
    update, _ = upload(wizard, event_flags(sample("Delete"), flags))
    assert bool(update.added) == uploaded


def test_item_type_is_never_shown(wizard):
    """0x0064's text, placeholder and prompt (strings 3100, 4100, 5100) are never loaded: no description shows it,
    whatever its ItemTypes. Load and save keep ItemTypes; Modify saves 1."""
    loaded = []
    wizard.emu.call_observers.append(lambda name, args, caller, esp: name == "LoadStringA" and loaded.append(args[1]))
    try:
        for value in (1, 0, 2, 4, 0xFFFFFFFF):
            g0 = item_types(sample("SubjectContains"), value)
            assert wizard.load(profile_stream(g0)).messages == [] and wizard.save() == profile_stream(g0)
            open_window(wizard, g0)
            assert wizard.window_description(0) == ["Apply this rule after the message arrives", "with ", "word",
                                                    " in the subject"]
            texts = []

            def script(rule):
                for _ in range(4):
                    rule.next()
                rule.draw()
                texts.extend(c[2][1] for c in wizard.emu.gdi_log if c[0] == "Text" and c[2][1].strip())
                rule.finish()

            wizard.emu.gdi_log.clear()
            wizard.modify_rule(0, lambda rule: script(rule))
            data = wizard.close_dialog()
            assert not any(b"each" in t for t in texts)
            assert struct.unpack_from("<I", data, data.find(b"\x01\x80\x64\x00\x00\x00") + 14)[0] == 1
            wizard.stores = []
        new_rule(wizard, lambda rule: (make(rule, [0xC8], [0x12D]), rule.draw(), rule.next(), rule.finish()))
    finally:
        wizard.stores = []
    assert not {3100, 4100, 5100} & set(loaded) and 3400 in loaded


def test_exceptions_invert_their_condition(wizard):
    subject = one_rule("SubjectContains")
    category = one_rule("AssignToCategory")
    action = category[category.index(b"\x01\x803\x01\x00\x00") :]
    n = subject[0]
    at = 1 + n + 12
    count = struct.unpack_from("<H", subject, at)[0]
    condition = subject[:at] + struct.pack("<H", count + 1) + subject[at + 2 :] + action
    exception = condition.replace(b"\xcd\x00\x00\x00\x01\x00\x00\x00", b"\xf9\x01\x00\x00\x01\x00\x00\x00", 1)
    for body, word, expected in ((condition, "a word", True), (condition, "x", False),
                                 (exception, "a word", False), (exception, "x", True)):
        run = run_on(wizard, rule_set(body), {CLASS: "IPM.Note", SUBJECT: word})
        assert bool(set_props(run)) == expected


# ----- the Exchange server: uploading the rules, and converting the Inbox Assistant's -------------------------------
SEQUENCE, STATE, CONDITION, ACTIONS = 0x66760003, 0x66770003, 0x667900FD, 0x668000FE
PROVIDER, NAME, LEVEL, PROVIDER_DATA, RULE_ID = 0x6681001E, 0x6682001E, 0x66830003, 0x66840102, 0x66740014
TO_ME, CC_ME, RECIP_ME = 0x0057000B, 0x0058000B, 0x0059000B
DEFER_TO_CLIENT = (1, [{"type": "OP_DEFER_ACTION", "flavor": 0, "flags": 0, "data": b"1"}])
NO_ROOM = 0x8004010D  # MAPI_E_NOT_ENOUGH_DISK
PROMPT_OFF = (0, 0, 0, 0, 0, 2, 0, 1)  # "Prompt to convert Inbox Assistant rules" cleared


def mailbox(**kw):
    from windowsharness.mapi import StoreSpec

    return StoreSpec(b"STORE-1", "Mailbox", default=True, exchange=True, **kw)


def upload(wizard, g0, store=None, header=None):
    """Load the rules, open the dialog and update the server. Returns (the update, the mailbox)."""
    store = store or mailbox()
    wizard.stores = [store]
    try:
        wizard.load(profile_stream(g0, header=header or PROMPT_OFF))
        wizard.open_dialog()
        return wizard.update_server(), store
    finally:
        wizard.stores = []


def test_upload_needs_an_exchange_mailbox(wizard):
    """Only a store whose provider is Exchange's private store gets the rules."""
    from windowsharness.mapi import StoreSpec

    update, _ = upload(wizard, sample("Delete"), StoreSpec(b"STORE-1", "Personal Folders", default=True))
    assert update.changes == [] and update.rules == [{"enabled": 1, "run_error": 0, "server_rule": 0}]


def test_upload_writes_one_server_rule(wizard):
    update, store = upload(wizard, sample("Delete"))
    assert update.rules == [{"enabled": 1, "run_error": 0, "server_rule": 1}]
    (row,) = update.added
    assert row[PROVIDER] == "RuleOrganizer" and row[SEQUENCE] == 0 and row[LEVEL] == 0
    assert row[STATE] == 0x11  # ST_ENABLED | ST_EXIT_LEVEL: deleting stops the rules
    assert row[CONDITION] == ("EXIST", CLASS)  # no condition: every message
    (action,) = row[ACTIONS][1]
    assert action["type"] == "OP_MOVE" and action["folder"] == store.standard["Deleted Items"]
    assert row[PROVIDER_DATA] == struct.pack("<I", 1) + bytes(20)  # version 1: nothing for Outlook to finish


def test_client_parts_are_handed_back(wizard):
    """A rule with a client-only element, or no action the server can take, is still uploaded: the server's action
    is a deferred action, and the provider data holds the whole rule, at version 2."""
    for name in ("AssignToCategory", "SubjectContains"):
        update, _ = upload(wizard, sample(name))
        (row,) = update.added
        assert row[ACTIONS] == DEFER_TO_CLIENT
        data = row[PROVIDER_DATA]
        assert data[:16] == struct.pack("<I", 2) + bytes(12)
        assert data[16:-8] == one_rule(name) and data[-8:] == bytes(8)


@pytest.mark.parametrize("name, condition", [
    ("SentDirectlyToMe", ("PROPERTY", 4, TO_ME, 1)),
    ("NameNotInToBox", ("PROPERTY", 4, TO_ME, 0)),
    ("NameInCcBox", ("AND", [("PROPERTY", 4, CC_ME, 1), ("PROPERTY", 4, RECIP_ME, 1), ("PROPERTY", 4, TO_ME, 0)])),
    ("NameInToOrCcBox", ("PROPERTY", 4, RECIP_ME, 1)),
    ("SentOnlyToMe", ("AND", [("PROPERTY", 4, TO_ME, 1), ("NOT", ("CONTENT", 0x10001, 0x0E04001E, ";")),
                              ("PROPERTY", 4, 0x0E03001E, "")])),
    ("SubjectContains", ("CONTENT", 0x10001, SUBJECT, "word")),
    ("BodyContains", ("CONTENT", 0x10001, BODY, "word")),
    ("SubjectOrBodyContains", ("OR", [("CONTENT", 0x10001, SUBJECT, "word"), ("CONTENT", 0x10001, BODY, "word")])),
    ("Importance", ("PROPERTY", 4, 0x00170003, 2)),
    ("Sensitivity", ("PROPERTY", 4, 0x00360003, 1)),
    ("OutOfOffice", ("CONTENT", 0x10000, CLASS, "IPM.Note.Rules.OofTemplate.Microsoft")),
    ("HasAttachment", ("BITMASK", 1, 0x0E070003, 0x10)),
    ("SizeInSpecificRange", ("AND", [("PROPERTY", 3, 0x0E080003, 10240), ("PROPERTY", 1, 0x0E080003, 20480)])),
    ("UsesForm", ("OR", [("PROPERTY", 4, CLASS, "IPM.Contact"), ("PROPERTY", 4, CLASS, "__FormName=Contact")])),
    ("SenderAddressContains", ("AND", [("PROPERTY", 4, 0x0C1E001E, "SMTP"), ("CONTENT", 1, 0x0C1D0102, b"WORD")])),
    ("AssignedToCategory", ("EXIST", CLASS)),  # client-only: the client tests it
    ("RecipientAddressContains", ("EXIST", CLASS)),
])
def test_server_form(wizard, name, condition):
    update, _ = upload(wizard, sample(name))
    (row,) = update.added
    assert row[CONDITION] == condition


@pytest.mark.parametrize("name, wrap", [
    ("From", lambda comment: comment),
    ("SentTo", lambda comment: ("SUBRESTRICTION", 0x0E12000D, comment)),  # PR_MESSAGE_RECIPIENTS
])
def test_people_server_form(wizard, name, wrap):
    """The sample's address is a one-off entry ID, which the address book opens (MAPI opens one-offs itself), so
    the test is its search key (PR_SENDER_SEARCH_KEY, or a recipient's PR_SEARCH_KEY), RELOP_EQ, inside a
    RES_COMMENT that carries the address: a count of 1, the entry ID, the display name and PR_DISPLAY_TYPE."""
    from windowsharness.mapisys import MAPI_ONE_OFF_UID, parse_one_off

    g0 = sample(name)
    at = g0.find(MAPI_ONE_OFF_UID) - 4
    display, addrtype, address, _ = parse_one_off(g0[at:])
    entry_id = g0[at:at + 24 + sum(len(t) + 1 for t in (display, addrtype, address))]
    key = f"{addrtype}:{address}".upper().encode() + b"\0"
    tested = 0x0C1D0102 if name == "From" else 0x300B0102
    update, _ = upload(wizard, g0)
    (row,) = update.added
    assert row[CONDITION] == wrap(("COMMENT", ("PROPERTY", 4, tested, key),
                                   [(0x60000003, 1), (0x00010102, entry_id), (0x0001001E, display), (0x39000003, 0)]))


def test_flagged_server_form(wizard):
    update, _ = upload(wizard, sample("Flagged"))
    (row,) = update.added
    kind, (status, text) = row[CONDITION]
    assert kind == "AND" and status == ("PROPERTY", 4, 0x10900003, 2)  # PR_FLAG_STATUS: flagged
    assert text[:2] == ("PROPERTY", 4) and text[3] == "Do not Forward"  # PidLidFlagRequest, a named property
    named = [e for e in wizard.emu.events if e[0] == "GetIDsFromNames"][-1][1]
    assert ("0820060000000000c000000000000046", 0x8530, hex(text[2] >> 16)) in named


def test_date_span_server_form(wizard):
    """After the end of the After day, and before the start of the Before day."""
    import datetime

    g0 = sample("ReceivedInSpecificDateSpan")
    p = g0.find(struct.pack("<III", 0xE1, 1, 0)) + 12
    dated = g0[:p] + struct.pack("<IIdIId", 1, 0, 44232.0, 1, 0, 44235.0) + g0[p + 32:]  # 2021-02-05, 2021-02-08
    update, _ = upload(wizard, dated)
    (row,) = update.added
    kind, (after, before) = row[CONDITION]
    when = lambda ft: datetime.datetime(1601, 1, 1) + datetime.timedelta(microseconds=ft // 10)
    assert after[:3] == ("PROPERTY", 2, 0x0E060040) and when(after[3]) == datetime.datetime(2021, 2, 5, 23, 59, 59)
    assert before[:3] == ("PROPERTY", 0, 0x0E060040) and when(before[3]) == datetime.datetime(2021, 2, 8)


def test_exception_server_form(wizard):
    g0 = sample("SubjectContains").replace(struct.pack("<III", 0xCD, 1, 0), struct.pack("<III", 0x1F9, 1, 0))
    update, _ = upload(wizard, g0)
    assert update.added[0][CONDITION] == ("NOT", ("CONTENT", 0x10001, SUBJECT, "word"))


@pytest.mark.parametrize("name, kind", [("Forward", "OP_FORWARD"), ("MoveToFolder", "OP_MOVE"),
                                        ("MoveCopyToFolder", "OP_COPY")])
def test_server_actions(wizard, name, kind):
    g0 = sample(name)
    found = folder_of(g0)
    store = mailbox() if not found else mailbox(folders={found[0]: found[2]})
    if found:
        store.entry_id = found[1]
    update, _ = upload(wizard, g0, store)
    (row,) = update.added
    (action,) = row[ACTIONS][1]
    assert action["type"] == kind and row[PROVIDER_DATA] == struct.pack("<I", 1) + bytes(20)
    if found:
        assert action["store"] == found[1] and action["folder"] == found[0]


def test_what_is_not_uploaded(wizard):
    """Disabled rules, and rules for sent messages, aren't uploaded; the others are numbered in order."""
    n = one_rule("Importance")[0]
    disabled = one_rule("Importance")[: 1 + n] + struct.pack("<I", 0) + one_rule("Importance")[1 + n + 4:]
    g0 = rule_set(one_rule("SubjectContains"), disabled, one_rule("NotifyRead"), one_rule("Delete"))
    update, _ = upload(wizard, g0)
    assert [r["server_rule"] for r in update.rules] == [1, 0, 0, 1]
    assert [row[SEQUENCE] for row in update.added] == [0, 1] and update.added[0][NAME] == "word"
    assert [len(rows) for _, rows in update.changes] == [1, 1]  # one change per rule


def test_only_its_own_server_rules_are_replaced(wizard):
    own = {RULE_ID: 7, PROVIDER: "ruleorganizer", NAME: "old", STATE: 1}
    other = {RULE_ID: 9, PROVIDER: "RuleOrganizer2", NAME: "other", STATE: 1}
    update, store = upload(wizard, sample("SubjectContains"), mailbox(server_rules=[own, other]))
    assert update.changes[0] == (0, [("remove", {RULE_ID: 7})])
    assert [r[NAME] for r in store.server_rules] == ["other", "word"]


def test_no_update_when_update_mode_is_not_set(wizard):
    update, _ = upload(wizard, sample("Delete"), header=(0, 0, 0, 0, 0, 0, 0, 1))
    assert update.changes == [] and update.rules[0]["server_rule"] == 0


def test_failed_upload(wizard):
    """A rule the server refuses isn't marked as uploaded, and is turned off if the server would have run it by
    itself; then a message."""
    g0 = rule_set(one_rule("Delete"), one_rule("AssignToCategory"), one_rule("SubjectContains"))
    update, _ = upload(wizard, g0, mailbox(add_error=NO_ROOM))
    assert update.rules == [{"enabled": 0, "run_error": 0, "server_rule": 0},
                            {"enabled": 1, "run_error": 0, "server_rule": 0},
                            {"enabled": 1, "run_error": 0, "server_rule": 0}]
    assert update.messages == ["There is not enough space on the Microsoft Exchange Server to store all of your rules. "
                               "The rules that failed to upload have been deactivated."]
    assert wizard.emu.u32(wizard.app + 0xDC) == 0  # ServerRulesOutOfDate is cleared all the same


# Inbox Assistant rules, as the server has them. Their provider data is the Assistant's; only a leading 2 matters.
def assistant_rule(rule_id, name, condition, actions, state=1):
    return {RULE_ID: rule_id, PROVIDER: "MSFT:TDX Rules", NAME: name, STATE: state, SEQUENCE: rule_id,
            CONDITION: condition, ACTIONS: (1, actions), PROVIDER_DATA: bytes(8)}


MOVE_TO_X = {"type": "OP_MOVE", "store": b"STORE-1", "folder": b"FOLDER-X"}


def open_with_assistant_rules(wizard, rows, answers, header=(0, 0, 0, 0, 0, 2, 1, 1)):
    from windowsharness.ruleswiz import IDOK

    store = mailbox(server_rules=rows, folders={b"FOLDER-X": "Archive"})
    wizard.stores = [store]
    wizard.load(profile_stream(b"\x00\x00", header=header))
    wizard.modal_answers = list(answers)
    wizard.modal_dialogs = []
    wizard.open_dialog()
    return store


def test_prompt_converts_on_yes(wizard):
    from windowsharness.ruleswiz import ASSISTANT_PROMPT, IDOK

    rows = [assistant_rule(1, "move", ("CONTENT", 0x10001, SUBJECT, "alpha"), [MOVE_TO_X]),
            assistant_rule(2, "delete", ("CONTENT", 0x10001, SUBJECT, "beta"), [{"type": "OP_DELETE"}])]
    store = open_with_assistant_rules(wizard, rows, [(IDOK, {})])
    try:
        assert wizard.modal_dialogs == [ASSISTANT_PROMPT]
        assert wizard.dialog_rules() == [{"enabled": 1, "run_error": 0, "server_rule": 0}] * 2
        assert [r[STATE] for r in store.server_rules] == [0, 0]  # the Assistant's rules are switched off
        data = wizard.export_rules()
        assert b"\x05alpha" in data and struct.pack("<II", 0x12C, 1) in data and struct.pack("<II", 0x12D, 0) in data
        header = struct.unpack_from("<9I", wizard.save(), 0)[1:]
        assert header[6:] == (1, 1)  # still prompting; the answer was Yes
    finally:
        wizard.stores = []


@pytest.mark.parametrize("answers, prompt, convert", [
    ([(1, {0xB0: 1})], 1, 0),  # No
    ([(1, {0xB0: 1, 0xAC: 1})], 0, 0),  # No, and do not prompt me again
    ([], 1, 1),  # closed: nothing changes
])
def test_prompt_declined(wizard, answers, prompt, convert):
    rows = [assistant_rule(1, "move", ("CONTENT", 0x10001, SUBJECT, "alpha"), [MOVE_TO_X])]
    store = open_with_assistant_rules(wizard, rows, answers)
    try:
        assert wizard.dialog_rule_count() == 0 and store.server_rules[0][STATE] == 1
        assert struct.unpack_from("<9I", wizard.save(), 0)[7:] == (prompt, convert)
    finally:
        wizard.stores = []


def test_no_prompt_no_conversion(wizard):
    """With the prompt turned off, Outlook 97 never converts, whatever the last answer was."""
    rows = [assistant_rule(1, "move", ("CONTENT", 0x10001, SUBJECT, "alpha"), [MOVE_TO_X])]
    store = open_with_assistant_rules(wizard, rows, [], header=PROMPT_OFF)
    try:
        assert wizard.modal_dialogs == [] and wizard.dialog_rule_count() == 0 and store.server_rules[0][STATE] == 1
    finally:
        wizard.stores = []


def test_switched_off_assistant_rules_are_not_offered(wizard):
    rows = [assistant_rule(1, "move", ("CONTENT", 0x10001, SUBJECT, "alpha"), [MOVE_TO_X], state=0)]
    open_with_assistant_rules(wizard, rows, [(1, {})])
    try:
        assert wizard.modal_dialogs == [] and wizard.dialog_rule_count() == 0
    finally:
        wizard.stores = []


@pytest.mark.parametrize("condition, element", [
    (("CONTENT", 0x10001, BODY, "alpha"), 0xCE),
    (("PROPERTY", 4, TO_ME, 0), 0xC8),  # "not to me" comes back as "to me"
    (("PROPERTY", 4, RECIP_ME, 1), 0xE3),
    (("BITMASK", 1, 0x0E070003, 0x10), 0xDE),
    (("NOT", ("CONTENT", 0x10001, SUBJECT, "alpha")), 0x1F9),
])
def test_conversion_of_conditions(wizard, condition, element):
    rows = [assistant_rule(1, "r", condition, [MOVE_TO_X])]
    open_with_assistant_rules(wizard, rows, [(1, {})])
    try:
        assert struct.pack("<I", element) in wizard.export_rules()
    finally:
        wizard.stores = []


def test_unconverted_rule_is_still_switched_off(wizard):
    """A test on the message class has no element: the rule isn't converted, but the Assistant's is turned off."""
    rows = [assistant_rule(1, "r", ("PROPERTY", 4, CLASS, "IPM.Contact"), [MOVE_TO_X])]
    store = open_with_assistant_rules(wizard, rows, [(1, {})])
    try:
        assert wizard.dialog_rule_count() == 0 and store.server_rules[0][STATE] == 0
    finally:
        wizard.stores = []


@pytest.mark.parametrize("action, element", [
    ({"type": "OP_COPY", "store": b"STORE-1", "folder": b"FOLDER-X"}, 0x139),
    ({"type": "OP_FORWARD", "flavor": 3, "recipients": [{0x3001001E: "Someone", 0x0C150003: 1}]}, 0x12E),  # redirect
    ({"type": "OP_REPLY", "entry_id": b"TEMPLATE-1"}, 0x12F),
    ({"type": "OP_DEFER_ACTION", "data": b"nT0000"}, 0x130),
    ({"type": "OP_TAG", "tag": (0x00170003, 2)}, 0x131),  # any tag becomes "flag message"
])
def test_conversion_of_actions(wizard, action, element):
    rows = [assistant_rule(1, "r", ("CONTENT", 0x10001, SUBJECT, "alpha"), [action])]
    open_with_assistant_rules(wizard, rows, [(1, {})])
    try:
        assert struct.pack("<I", element) in wizard.export_rules()
    finally:
        wizard.stores = []


@pytest.mark.parametrize("action", [{"type": "OP_OOF_REPLY", "entry_id": b"T"}, {"type": "OP_BOUNCE", "code": 0x3F},
                                    {"type": "OP_MARK_AS_READ"}])
def test_conversion_crashes_on_some_actions(wizard, action):
    """These actions become 0x013D, which has no definition. Adding it to the rule reads the definition through a
    null pointer, and no exception handler in RULESWIZ.DLL takes the access violation."""
    from windowsharness.emu import EmuError

    rows = [assistant_rule(1, "r", ("CONTENT", 0x10001, SUBJECT, "alpha"), [action])]
    wizard.emu.events.clear()
    with pytest.raises(EmuError, match="unhandled exception 0xC0000005"):
        open_with_assistant_rules(wizard, rows, [(1, {})])
    assert [e for e in wizard.emu.events if e[0] == "AccessViolation"] == [("AccessViolation", 0x1003B7CB, 0x10, 0)]
    wizard.stores = []


def test_failed_upload_after_converting(wizard):
    from windowsharness.ruleswiz import IDOK

    rows = [assistant_rule(1, "move", ("CONTENT", 0x10001, SUBJECT, "alpha"), [MOVE_TO_X])]
    store = open_with_assistant_rules(wizard, rows, [(IDOK, {})])
    store.add_error = NO_ROOM
    try:
        update = wizard.update_server()
        assert update.rules == [{"enabled": 0, "run_error": 0, "server_rule": 0}]
        assert update.messages[0].startswith("There is not enough space on the Microsoft Exchange Server to store your "
                                             "rules. To store more rules, unload the Rules Wizard and delete any inactive "
                                             "rules with the Inbox Assistant.")
    finally:
        wizard.stores = []


# ----- more of the server: the samples Outlook 97 lacked, and when it updates the server -------------------------------
def test_new_samples_server_forms(wizard):
    """Document properties (0x00DF) and "mark it as sensitivity" (0x0138) are client-only: handed back."""
    for name in ("WithSelectedPropertiesOfDocumentsOrForms", "MarkAsSensitivity"):
        update, _ = upload(wizard, sample(name))
        (row,) = update.added
        assert row[CONDITION] == ("EXIST", CLASS) and row[ACTIONS] == DEFER_TO_CLIENT


def test_hidden_action_0x0140(wizard):
    """The hidden action becomes a deferred action of its own, "0", and the rule isn't embedded."""
    g0 = sample("ClearFlag").replace(struct.pack("<II", 0x132, 0), struct.pack("<II", 0x140, 0))
    update, _ = upload(wizard, g0)
    (row,) = update.added
    assert row[ACTIONS] == (1, [{"type": "OP_DEFER_ACTION", "flavor": 0, "flags": 0, "data": b"0"}])
    assert row[PROVIDER_DATA] == struct.pack("<I", 1) + bytes(20)


def test_exceptions_server_forms(wizard):
    """Every exception is RES_NOT around its condition's form, except the size range: the condition is at least the
    minimum and at most the maximum, but the exception negates more than the minimum and less than the maximum."""
    update, _ = upload(wizard, sample("Exceptions"))
    rows = {row[NAME]: row[CONDITION] for row in update.added}
    assert len(rows) == 22
    assert rows["except 0x01F9"] == ("NOT", ("CONTENT", 0x10001, SUBJECT, "word"))
    assert rows["except 0x0203"] == ("EXIST", CLASS)  # client-only
    assert rows["except 0x020C"] == ("NOT", ("AND", [("PROPERTY", 2, 0x0E080003, 10240), ("PROPERTY", 0, 0x0E080003, 20480)]))
    condition, _ = upload(wizard, sample("SizeInSpecificRange"))
    assert condition.added[0][CONDITION] == ("AND", [("PROPERTY", 3, 0x0E080003, 10240), ("PROPERTY", 1, 0x0E080003, 20480)])


def test_opening_the_window_updates_an_out_of_date_server(wizard):
    """ServerRulesOutOfDate is read only when the Rules Wizard window opens: with updates automatic, it updates."""
    store = mailbox()
    wizard.stores = [store]
    try:
        for header, uploads in (((0, 0, 0, 0, 1, 2, 0, 1), 1), ((0, 0, 0, 0, 1, 1, 0, 1), 0), ((0, 0, 0, 0, 0, 2, 0, 1), 0)):
            from windowsharness import mapi

            mapi.server_rule_changes(wizard.emu).clear()
            wizard.load(profile_stream(sample("Delete"), header=header))
            wizard.open_dialog()
            assert len(mapi.server_rule_changes(wizard.emu)) == uploads, header
    finally:
        wizard.stores = []


def test_no_mailbox_marks_the_server_out_of_date(wizard):
    from windowsharness.mapi import StoreSpec
    from windowsharness.ruleswiz import APP_SERVER_OUT_OF_DATE

    update, _ = upload(wizard, sample("Delete"), StoreSpec(b"STORE-1", "Personal Folders", default=True))
    assert update.changes == [] and wizard.emu.u32(wizard.app + APP_SERVER_OUT_OF_DATE) == 1
    update, _ = upload(wizard, sample("Delete"))
    assert wizard.emu.u32(wizard.app + APP_SERVER_OUT_OF_DATE) == 0


@pytest.mark.parametrize("mode, changed, button, uploads, saved", [
    (2, True, 1, 1, True),  # OK after a change, updates automatic: upload, then save
    (1, True, 1, 0, True),  # Manually: save only
    (2, False, 1, 0, False),  # nothing changed: neither
    (2, True, 2, 0, False),  # Cancel: neither
])
def test_rules_wizard_command(wizard, mode, changed, button, uploads, saved):
    from windowsharness.ruleswiz import DIALOG_CHANGED, RULES_WINDOW

    wizard.stores = [mailbox()]
    try:
        wizard.load(profile_stream(sample("Delete"), header=(0, 0, 0, 0, 0, mode, 0, 1)))
        path = wizard.rules_path()
        wizard.emu.files.pop(path, None)
        answer = {"run": True, "after_init": {DIALOG_CHANGED: 1} if changed else {}}
        update = wizard.rules_wizard_command([(button, answer)])
        assert update.error is None and wizard.modal_dialogs == [RULES_WINDOW]
        assert len(update.added) == uploads
        assert (path in wizard.emu.files) == saved
    finally:
        wizard.stores = []


def test_callback_refuses_other_interfaces(wizard):
    """The fake callback is IExchExtCallback only: the Rules Wizard's request for IOutlookExtCallback is refused."""
    wizard.stores = [mailbox()]
    try:
        wizard.load(profile_stream(sample("Delete")))
        wizard.emu.events.clear()
        wizard.rules_wizard_command([(2, {})])
        assert ("IExchExtCallback::QueryInterface", "0d72060000000000c000000000000046") in wizard.emu.events
    finally:
        wizard.stores = []


# ----- deferred action messages: the server hands a message back to Outlook 97 -------------------------------------
PR_DAM_ORIGINAL_ENTRYID, PR_DAM_BACK_PATCHED, PR_RULE_IDS = 0x66460102, 0x6647000B, 0x66750102
DEFERRED_ACTION = "IPC.Microsoft Exchange 4.0.Deferred Action"


def deferred_action(wizard, store, n, provider="RuleOrganizer", message_class=DEFERRED_ACTION, data=b"1", subject="hello"):
    """Put an original message in the Inbox and a deferred action message for it in the Deferred Action Folder, as
    Exchange does when a rule it was given hands a message back. Returns (the original, the folder's row)."""
    from windowsharness import mapi

    emu = wizard.emu
    original_id, dam_id = f"MESSAGE-{n}".encode(), f"DAM-{n}".encode()
    original = mapi.Message(emu, {CLASS: "IPM.Note", SUBJECT: subject, mapi.PR_ENTRYID: original_id, 0x0FF70003: 1,
                                  0x0E090102: b"FOLDER-INBOX"})
    original.folder_entry_id = b"FOLDER-INBOX"
    mapi.messages(emu)[original_id] = original
    row = {CLASS: message_class, mapi.PR_ENTRYID: dam_id, PR_DAM_ORIGINAL_ENTRYID: original_id, 0x66510102: b"FOLDER-INBOX",
           RULE_ID: 1, 0x66480003: 0, PROVIDER: provider, PR_DAM_BACK_PATCHED: 0, 0x30070040: 0, PR_RULE_IDS: struct.pack("<Q", 1)}
    mapi.messages(emu)[dam_id] = mapi.Message(emu, {**row, mapi.PR_CLIENT_ACTIONS: (1, [{"type": "OP_DEFER_ACTION", "data": data}])})
    store.deferred_actions.append(row)
    return original, row


def start_with_deferred_actions(wizard, g0, messages):
    """Load the rules, put the deferred action messages in the folder, and open Outlook's main window."""
    from windowsharness import mapi
    from windowsharness.ruleswiz import DEFERRED_ACTION_HANDLER

    store = mailbox()
    wizard.stores = [store]
    wizard.load(profile_stream(g0))
    originals = [deferred_action(wizard, store, k, **kw)[0] for k, kw in enumerate(messages)]
    wizard.emu.put_u32(DEFERRED_ACTION_HANDLER, 0)  # one handler per process: start a fresh one
    mapi.actions(wizard.emu).clear()
    wizard.open_main_window()
    return store, originals



PR_PROFILE_TRANSPORT_FLAGS, TRANSPORT_DOWNLOAD = 0x66050003, 0x1


@pytest.mark.parametrize("download, mailbox_default, back_patched_only", [
    (False, True, False), (True, True, False), (False, False, False), (True, False, True)])
@pytest.mark.parametrize("when", ["start", "added", "modified"])
@pytest.mark.parametrize("back_patched", [False, True])
def test_deferred_actions_back_patched_only(wizard, download, mailbox_default, back_patched_only, when, back_patched):
    """With TRANSPORT_DOWNLOAD in MAPI's global profile section and the mailbox not the default store, a deferred
    action message whose PR_DAM_BACK_PATCHED is false is left in the folder, at start-up too, and a modified row is
    handled. The rules run only at start-up, as always."""
    from windowsharness import mapi
    from windowsharness.mapi import PB_GLOBAL_PROFILE_SECTION_GUID, StoreSpec
    from windowsharness.ruleswiz import DEFERRED_ACTION_HANDLER

    emu = wizard.emu
    store = mailbox()
    store.default = mailbox_default
    wizard.stores = [store, StoreSpec(bytes(20) + b"PST", "Personal", {}, default=not mailbox_default)]
    try:
        wizard.load(profile_stream(sample("AssignToCategory")))
        if download:
            wizard.session.section(PB_GLOBAL_PROFILE_SECTION_GUID).props[PR_PROFILE_TRANSPORT_FLAGS] = TRANSPORT_DOWNLOAD
        emu.put_u32(DEFERRED_ACTION_HANDLER, 0)
        if when == "start":
            original, row = deferred_action(wizard, store, 0)
            row[PR_DAM_BACK_PATCHED] = back_patched
        mapi.actions(emu).clear()
        wizard.open_main_window()
        if when != "start":
            table = [t for t in mapi.tables(emu) if getattr(t, "folder", "") == "Deferred Action" and getattr(t, "sinks", None)][-1]
            original, row = deferred_action(wizard, store, 0)
            row[PR_DAM_BACK_PATCHED] = back_patched
            mapi.actions(emu).clear()
            if when == "added":
                table.notify_row_added(emu, dict(row))
            else:
                table.rows.append(dict(row))
                table.notify(emu, mapi.TABLE_ROW_MODIFIED, dict(row))
    finally:
        wizard.stores = []
    handled = (back_patched or not back_patched_only) and (when != "modified" or back_patched_only)
    assert deleted_deferred_actions(wizard) == ([b"DAM-0"] if handled else [])
    assert (keywords_tag(wizard) in original.props) == (handled and when == "start")

def deleted_deferred_actions(wizard):
    from windowsharness import mapi

    return [i for a in mapi.actions(wizard.emu) if a[0] == "DeleteMessages" and a[1] == "Deferred Action" for i in a[2]]


def test_deferred_actions_run_every_rule_at_start(wizard):
    """A waiting deferred action message makes Outlook 97 run all its rules on the original message, whatever rule
    the message names, then delete the deferred action message."""
    category2 = one_rule("AssignToCategory").replace(b"\x08category", b"\x09category2")
    try:
        store, (original,) = start_with_deferred_actions(wizard, rule_set(one_rule("AssignToCategory"), category2), [{}])
        assert original.props[keywords_tag(wizard)] == ["category", "category2"]
        assert deleted_deferred_actions(wizard) == [b"DAM-0"]
    finally:
        wizard.stores = []


def test_deferred_actions_retest_conditions(wizard):
    subject = one_rule("SubjectContains")
    action = one_rule("AssignToCategory")
    action = action[action.index(b"\x01\x803\x01\x00\x00"):]
    n = subject[0]
    at = 1 + n + 12
    rule = subject[:at] + struct.pack("<H", struct.unpack_from("<H", subject, at)[0] + 1) + subject[at + 2:] + action
    try:
        _, (miss, hit) = start_with_deferred_actions(wizard, rule_set(rule), [{"subject": "hello"}, {"subject": "a word"}])
        assert keywords_tag(wizard) not in miss.props and hit.props[keywords_tag(wizard)] == ["category"]
    finally:
        wizard.stores = []


def test_deferred_actions_repeat_server_actions(wizard):
    """A forward the server already did is done again: the message is forwarded twice."""
    from windowsharness import mapi

    try:
        start_with_deferred_actions(wizard, rule_set(one_rule("Forward"), one_rule("AssignToCategory")), [{}])
        assert [a[0] for a in mapi.actions(wizard.emu)].count("SubmitMessage") == 1  # Outlook's own forward
    finally:
        wizard.stores = []


@pytest.mark.parametrize("provider, handled", [
    ("RuleOrganizer", True),
    ("RuleOrganizer01000000000000408000484152484E53", True),  # this profile's GUID (the harness makes this one)
    ("RuleOrganizer" + "AB" * 16, False),  # another profile's
    ("ruleorganizer", False),  # compared with case
    ("MSFT:TDX Rules", False),
])
def test_deferred_action_providers(wizard, provider, handled):
    try:
        _, (original,) = start_with_deferred_actions(wizard, sample("AssignToCategory"), [{"provider": provider}])
        assert (keywords_tag(wizard) in original.props) == handled
        assert deleted_deferred_actions(wizard) == ([b"DAM-0"] if handled else [])
    finally:
        wizard.stores = []


def test_deferred_error_is_deleted(wizard):
    try:
        _, (original,) = start_with_deferred_actions(wizard, sample("AssignToCategory"),
                                                     [{"message_class": "IPC.Microsoft Exchange 4.0.Deferred Error"}])
        assert keywords_tag(wizard) not in original.props and deleted_deferred_actions(wizard) == [b"DAM-0"]
    finally:
        wizard.stores = []


def test_deferred_action_arriving_later_is_deleted_unrun(wizard):
    """After the start, the handler watches the folder; a deferred action message that arrives then is deleted
    without running the rules (Outlook ran them when the message itself arrived)."""
    from windowsharness import mapi

    try:
        store, _ = start_with_deferred_actions(wizard, sample("AssignToCategory"), [])
        table = [t for t in mapi.tables(wizard.emu) if getattr(t, "folder", "") == "Deferred Action" and getattr(t, "sinks", None)][-1]
        original, row = deferred_action(wizard, store, 9)
        mapi.actions(wizard.emu).clear()
        table.notify_row_added(wizard.emu, row)
        assert keywords_tag(wizard) not in original.props and deleted_deferred_actions(wizard) == [b"DAM-9"]
    finally:
        wizard.stores = []


# ----- making a rule with the new-rule wizard -----------------------------------------------------------------

TEMPLATES = ["Move new messages from someone", "Build as I go", "Move messages sent to a distribution list",
             "Notify me when important messages arrive", "Move messages based on content", "Delete a conversation",
             "Flag messages from someone", "Assign categories to sent messages", "Assign categories based on content",
             "Move messages I send to someone", "Notify me when private messages arrive"]
NOT_SET = ("A value in the Rule Description box has not been set.\nTo set a value, click underlined words at the "
           "bottom of the Rules Wizard.")


def open_window(wizard, g0=b"\0\0"):
    from windowsharness.mapi import StoreSpec

    wizard.stores = [StoreSpec(STORE, "Mailbox", {}, default=True, exchange=True)]
    assert wizard.load(profile_stream(g0)).messages == []
    wizard.open_dialog()


def new_rule(wizard, script):
    """Open the Rules Wizard window, make a rule with `script`, and return what script returned, the messages
    and the rules file OK saved."""
    out = []
    try:
        open_window(wizard)
        verdict = wizard.new_rule(lambda rule: out.append(script(rule)))
        assert verdict.error is None, verdict.error
        return out[0], verdict.messages, wizard.close_dialog()
    finally:
        wizard.stores = []


def element_ids(data):
    """The IDs of a stream's elements, in order (for rules whose parameters hold no 0x8001)."""
    ids, at = [], data.find(DESCRIPTOR)
    if at >= 0:
        ids.append(struct.unpack_from("<I", data, at + len(DESCRIPTOR))[0])
        at += len(DESCRIPTOR)
        while (at := data.find(b"\x01\x80", at)) >= 0:
            ids.append(struct.unpack_from("<I", data, at + 2)[0])
            at += 6
    return ids


from windowsharness.ruleswiz import make_rule as make, next_page  # noqa: E402


def test_new_rule_templates(wizard):
    def script(rule):
        names = rule.templates()
        rule.choose_template(3)
        event = rule.event()
        rule.next()
        conditions = [e for e in rule.offered() if e in (0xC8, 0xD2)]
        return names, event, conditions

    (names, event, conditions), _, _ = new_rule(wizard, script)
    assert names == TEMPLATES and event == "received" and conditions == [0xC8, 0xD2]


@pytest.mark.parametrize("event, counts, offered, missing", [
    ("received", (22, 12, 22), 0x00C8, 0x013A),  # "sent directly to me" is only for received messages
    ("sent", (12, 10, 12), 0x013A, 0x00C8),  # "notify me when it is read" is only for sent ones
])
def test_new_rule_offers_what_the_masks_allow(wizard, event, counts, offered, missing):
    def script(rule):
        rule.choose_template(1)
        rule.choose_event(event)
        lists = []
        for _ in range(3):
            rule.next()
            lists.append(rule.offered())
        return lists

    lists, _, _ = new_rule(wizard, script)
    everything = sum(lists, [])
    assert tuple(map(len, lists)) == counts and offered in everything and missing not in everything


@pytest.mark.parametrize("answer, template, links", [(None, 1, []), (7, 7, [1, 2])])
def test_changing_the_event_asks_then_empties_the_rule(wizard, answer, template, links):
    """After a template is chosen, changing the event asks first. Unless the answer is No (7), the rule becomes
    "Build as I go" with the new event and nothing else."""
    def script(rule):
        rule.choose_template(7)  # "Assign categories to sent messages": sent to ..., assign it to the ... category
        rule.choose_event("received")
        chosen = rule._send(1101, 0x0147)  # CB_GETCURSEL
        rule.next()
        return chosen, rule.links()

    wizard.emu.message_answers = {"Changing the event type": answer} if answer else {}
    try:
        (chosen, shown), messages, _ = new_rule(wizard, script)
    finally:
        wizard.emu.message_answers = {}
    assert (chosen, shown) == (template, links)
    assert messages == ["Changing the event type will remove all conditions, actions and exceptions. Are you sure "
                        "you wish this to happen?"]


def test_new_rule_elements_are_kept_in_a_fixed_order(wizard):
    """Ticked in reverse, the elements are written in the definitions' order: client-only actions first."""
    def script(rule):
        make(rule, [0xC9, 0xC8], [0x12D, 0x132], [0x1F5, 0x1F4])
        return rule.name, rule.turned_on(), rule.finish()

    (name, on, finished), messages, data = new_rule(wizard, script)
    assert finished and on and name == "sent directly to me"
    assert element_ids(data) == [0x190, 0x64, 0xC8, 0xC9, 0x132, 0x12D, 0x1F4, 0x1F5]
    assert b"sent directly to me\tBuild as I go" in data
    assert messages == ['This rule, "sent directly to me," is a client-only rule, and will process only when Outlook '
                        'is running. There may be rules on the server that will run before it.']


def test_loading_sorts_the_elements(wizard):
    def tag(i):
        return b"\x01\x80" + struct.pack("<I", i) + b"\0" * 4

    (_, _, _), _, data = new_rule(wizard, lambda rule: (make(rule, [0xC8], [0x132, 0x12D]), rule.finish(), None))
    swapped = data.replace(tag(0x132) + tag(0x12D), tag(0x12D) + tag(0x132))
    assert swapped != data
    assert wizard.load(swapped).messages == []
    saved = wizard.save()
    assert element_ids(saved) == [0x190, 0x64, 0xC8, 0x132, 0x12D]


def test_new_rule_default_name_is_the_first_condition_value(wizard):
    """The name is filled in when the last page is first shown, from the first condition's value. It isn't changed
    afterwards."""
    from windowsharness.ruleswiz import set_text

    def script(rule):
        rule.choose_template(1)
        rule.next()
        rule.tick(0xD2)
        rule.tick(0xCD)
        rule.edit(1, lambda h: set_text(wizard.emu, h, 2701, "Quarterly report"))  # the first line: 0x00CD sorts first
        rule.edit(2)  # 0x00D2's importance, as the dialog starts
        rule.next()
        rule.tick(0x12D)
        rule.next()
        rule.next()
        first = rule.name
        rule.edit(1, lambda h: set_text(wizard.emu, h, 2701, "Budget"))
        rule.back()
        rule.next()
        return first, rule.name

    names, _, _ = new_rule(wizard, script)
    assert names == ("Quarterly report", "Quarterly report")


@pytest.mark.parametrize("actions, exceptions, event, name", [
    ([0x12D], [0x1F4], None, "delete it"),  # the first element's text, when it has no value
    ([], [], "sent", "after I send the message"),  # with no element, the event's
])
def test_new_rule_default_name_without_a_condition(wizard, actions, exceptions, event, name):
    named, _, _ = new_rule(wizard, lambda rule: (make(rule, [], actions, exceptions, event=event), rule.name)[1])
    assert named == name


def test_words_are_kept_as_typed(wizard):
    from windowsharness.ruleswiz import set_text

    def script(rule):
        make(rule, [0xCF], [0x12D], values=[(1, lambda h: set_text(wizard.emu, h, 2701, 'alpha; beta, "gamma"'))])
        return rule.finish()

    finished, _, data = new_rule(wizard, script)
    assert finished and b'alpha; beta, "gamma"' in data


def test_categories_are_tidied(wizard):
    from windowsharness.ruleswiz import set_text

    def script(rule):
        make(rule, [0xD7], [0x12D], values=[(1, lambda h: set_text(wizard.emu, h, 1801, "  Alpha ;; Beta, Gamma;  "))])
        return rule.finish()

    finished, _, data = new_rule(wizard, script)
    assert finished and b"Alpha;Beta, Gamma\x00" not in data  # strings have a length, not a NUL
    assert struct.pack("<B", len("Alpha;Beta, Gamma")) + b"Alpha;Beta, Gamma" in data


@pytest.mark.parametrize("condition, control, text", [(0xCD, 2701, ""), (0xD7, 1801, " ; ")])
def test_empty_value_is_not_set(wizard, condition, control, text):
    """An empty Search Text or Categories counts as not set: Next stays on the page."""
    from windowsharness.ruleswiz import set_text

    def script(rule):
        return make(rule, [condition], [0x12D], values=[(1, lambda h: set_text(wizard.emu, h, control, text))])

    moved, messages, data = new_rule(wizard, script)
    assert not moved and messages == [NOT_SET] and data is None  # no rule was made, so OK saves nothing


def test_next_checks_this_page_and_earlier(wizard):
    """Next refuses while a value of this page or an earlier one isn't set, but not one of a later page: "Move new
    messages from someone" has "from *people*" and "move it to *folder*"; with only the person set, Next leaves the
    conditions page and is refused on the actions page."""
    def script(rule):
        wizard.emu.state["address_book"] = [person("Alice Example", "alice@example.com")]
        rule.choose_template(0)
        moved = [next_page(rule)]
        rule.edit(rule.links()[0])  # the person
        moved += [next_page(rule), next_page(rule)]
        return moved

    moved, messages, _ = new_rule(wizard, script)
    assert moved == [True, True, False] and messages == [NOT_SET]


def test_size_range_must_not_be_reversed(wizard):
    from windowsharness.ruleswiz import set_text

    def script(rule):
        def fill(h):
            set_text(wizard.emu, h, 2502, "100")
            set_text(wizard.emu, h, 2505, "10")

        moved = make(rule, [0xE0], [0x12D], values=[(1, fill)])
        return wizard.modal_refused[:], moved

    (refused, moved), messages, _ = new_rule(wizard, script)
    assert refused == [0x90B] and not moved
    assert messages == ["Please enter an integer between 100 and 999999.", NOT_SET]


def test_parameter_dialogs(wizard):
    """Each value opens its own dialog (template IDs 2307-2318)."""
    def script(conditions, actions):
        def run(rule):
            make(rule, conditions, actions, stay=True)
            return [rule.edit(line, button=2) for line in rule.links()]
        return run

    conditions, _, _ = new_rule(wizard, script([0xCD, 0xD0, 0xD2, 0xD3, 0xD7, 0xE0, 0xE1], []))
    actions, _, _ = new_rule(wizard, script([], [0x130, 0x131]))
    assert conditions == [[0x90D], [0x903], [0x908], [0x90A], [0x904], [0x90B], [0x90E]]
    assert actions == [[0x909], [0x90C]]


# ----- values chosen with Outlook's own dialogs: files, folders, people and forms -------------------------------

EVERY_MESSAGE = "This rule will be applied to every message you receive. Is this correct?"


def edit_last(rule, actions=(), conditions=(), exceptions=()):
    """Make a rule, clicking the last description line's value (the element under test is there) on its page."""
    return make(rule, conditions, actions, exceptions, values=[(-1, None)])


def test_reply_template_and_its_directory(wizard):
    emu = wizard.emu

    def script(rule):
        emu.files["C:\\TEMPLATES\\REPLY.OFT"] = bytearray(b"x")
        emu.state["file_dialog_paths"] = ["C:\\TEMPLATES\\Reply.oft"]
        edit_last(rule, [0x12F])
        events = [e for e in emu.events if e[0] == "GetOpenFileNameA"]
        return rule.finish(), len(events)

    (finished, dialogs), messages, data = new_rule(wizard, script)
    assert finished and dialogs == 1 and EVERY_MESSAGE in messages
    assert b"\x16C:\\TEMPLATES\\Reply.oft" in data  # the path, as typed
    assert data.endswith(struct.pack("<I", 12) + b"C:\\TEMPLATES" + data[-16:])  # the footer's TemplateDirectory


def test_template_dialog_starts_in_the_last_directory(wizard):
    from windowsharness import winapi

    emu, starts = wizard.emu, []

    def watch(name, args, caller, esp):
        if name == "GetOpenFileNameA":
            directory, file = emu.u32(args[0] + 0x2C), emu.u32(args[0] + 0x1C)
            starts.append((emu.cstr(directory).decode() if directory else None, emu.cstr(file).decode()))

    def script(rule):
        emu.files["C:\\TEMPLATES\\REPLY.OFT"] = bytearray(b"x")
        emu.files["D:\\OTHER\\TWO.OFT"] = bytearray(b"x")
        emu.state["file_dialog_paths"] = ["C:\\TEMPLATES\\Reply.oft", "D:\\OTHER\\Two.oft"]
        edit_last(rule, [0x12F])
        rule.edit(rule.links()[-1])

    emu.call_observers.append(watch)
    try:
        new_rule(wizard, script)
    finally:
        emu.call_observers.remove(watch)
    assert winapi and starts == [("..\\templates\\outlook", ""), ("C:\\TEMPLATES", "Reply.oft")]


FOLDERS = {b"FOLDER-PROJECTS": "Projects", b"FOLDER-RO": "Shared", b"FOLDER-TOP": "Top of Information Store"}


def folder_rule(wizard, folder, action=0x12C):
    from windowsharness.mapi import StoreSpec

    def script(rule):
        wizard.emu.state["choose_folder"] = (STORE, folder) if folder else None
        return edit_last(rule, [action], [0xC8]) and rule.finish()

    out = []
    try:
        wizard.stores = [StoreSpec(STORE, "Mailbox", dict(FOLDERS), default=True, exchange=True,
                                   read_only=(b"FOLDER-RO",), subtree=b"FOLDER-TOP")]
        assert wizard.load(profile_stream(b"\0\0")).messages == []
        wizard.open_dialog()
        verdict = wizard.new_rule(lambda rule: out.append(script(rule)))
        assert verdict.error is None, verdict.error
        return out[0], verdict.messages, wizard.close_dialog()
    finally:
        wizard.stores = []


@pytest.mark.parametrize("folder, action, name", [(b"FOLDER-PROJECTS", 0x12C, b"Projects"),
                                                  (b"FOLDER-PROJECTS", 0x139, b"Projects"),
                                                  (b"FOLDER-TOP", 0x12C, b"Mailbox")])  # the top: the store's name
def test_chosen_folder(wizard, folder, action, name):
    finished, messages, data = folder_rule(wizard, folder, action)
    assert finished and messages == []
    assert struct.pack("<I", len(folder)) + folder in data and struct.pack("<I", len(STORE)) + STORE in data
    assert bytes([len(name)]) + name in data
    events = [e for e in wizard.emu.events if e[0] == "IExchExtCallback::ChooseFolder"]
    assert events == [("IExchExtCallback::ChooseFolder", "Rules Wizard", "&Choose a folder:", 5, None)]


@pytest.mark.parametrize("folder, refused", [(b"FOLDER-RO", ["You don't have appropriate permissions for this folder."]),
                                             (None, [])])  # cancelled
def test_folder_not_chosen(wizard, folder, refused):
    finished, messages, data = folder_rule(wizard, folder)
    assert not finished and messages == refused + [NOT_SET] and data is None


def person(name, address):
    return {0x3001001E: name, 0x3002001E: "SMTP", 0x3003001E: address, 0x0FFF0102: b"EID:" + address.encode(),
            0x300B0102: b"SMTP:" + address.upper().encode(), 0x0FFE0003: 6, 0x39000003: 0}


@pytest.mark.parametrize("element, well", [(0xCB, "&From"), (0xCC, "T&o"), (0x1F7, "&From")])
def test_address_book_wells(wizard, element, well):
    emu = wizard.emu

    def script(rule):
        emu.state["address_book"] = [person("Alice Example", "alice@example.com")]
        if element >= 0x1F4:
            edit_last(rule, [0x12D], [0xC8], [element])
        else:
            edit_last(rule, [0x12D], [element])
        return rule.finish()

    finished, _, data = new_rule(wizard, script)
    (event,) = [e[1] for e in emu.events if e[0] == "IAddrBook::Address"]
    assert finished and b"alice@example.com" in data
    assert (event["caption"], event["flags"], event["wells"], event["titles"], event["shown"]) == (
        "Rule Address", 1, 1, [well], [])


def test_recipients_are_kept_as_the_address_book_gives_them(wizard):
    """Every property of every recipient is kept, nothing added: an extra one, and a recipient with only a name."""
    emu = wizard.emu
    people = [{**person("Alice Example", "alice@example.com"), 0x39FE001E: "extra@example.com"},
              {0x3001001E: "Just A Name"}]

    def script(rule):
        emu.state["address_book"] = people
        edit_last(rule, [0x12D], [0xCB])
        rule.edit(rule.links()[-1])  # again: the dialog shows the recipients chosen
        return rule.finish()

    finished, _, data = new_rule(wizard, script)
    first, second = [e[1] for e in emu.events if e[0] == "IAddrBook::Address"]
    assert finished and first["shown"] == [] and [r[0x3001001E] for r in second["shown"]] == ["Alice Example", "Just A Name"]
    assert b"extra@example.com" in data and b"Just A Name" in data


def test_uses_the_form(wizard):
    from windowsharness.mapi import FormSpec

    def script(rule):
        wizard.emu.state["choose_form"] = FormSpec("Vacation Request", "IPM.Note.Vacation")
        edit_last(rule, [0x12D], [0xE4])
        return rule.finish()

    finished, _, data = new_rule(wizard, script)
    assert finished and b"\x10Vacation Request\x11IPM.Note.Vacation" in data
    assert [e[1:] for e in wizard.emu.events if e[0] == "IMAPIFormMgr::SelectForm"] == [("Rules Wizard", 0, 0)]


def doc_properties(data, names):
    """The DocumentProperty records whose Field is one of `names`, decoded."""
    out, at = [], 0
    while True:
        found = [(data.find(bytes([len(n)]) + n.encode(), at), n) for n in names]
        found = [(p, n) for p, n in found if p >= 0]
        if not found:
            return out
        at, name = min(found)
        p = at + 1 + len(name)
        tag, string_match = struct.unpack_from("<Ii", data, p)
        p += 8
        value = data[p + 1:p + 1 + data[p]].decode()
        p += 1 + data[p]
        number_match, n1, n2, bool_match, unknown, date_match, _, date, missing = struct.unpack_from("<6iIdI", data, p)
        out.append({"field": name, "tag": tag, "string": (string_match, value), "number": (number_match, n1, n2),
                    "bool": bool_match, "unknown": unknown, "date": (date_match, date), "missing": missing})
        at = p + 40


def properties_rule(wizard, picks, condition=None, value=None, forms=()):
    """Make a "with selected properties of documents or forms" rule: pick each field from the Field menu (a path
    of menu texts), choose the condition and type the value, Add to List, then OK."""
    from windowsharness import user32
    from windowsharness.ruleswiz import choose, set_text

    emu = wizard.emu

    def fill(dialog):
        for path in picks:
            def pick(items, parts=path.split("/")):
                for part in parts[:-1]:
                    items = user32.menus(emu)[next(i["sub"] for i in items if i["text"].decode() == part)]
                return next(i["id"] for i in items if i["text"].decode() == parts[-1])

            emu.state["popup_menu_choice"] = pick
            user32.send(emu, dialog, 0x0111, 2104, user32.GetDlgItem(emu, dialog, 2104))  # Field
        if condition is not None:
            choose(emu, dialog, 2107, condition)
        if value is not None:
            ws = user32.windows(emu)
            shown = next(i for i in (2109, 2110, 2111, 2113) if ws[user32.GetDlgItem(emu, dialog, i)].visible)
            set_text(emu, dialog, shown, value)
        user32.send(emu, dialog, 0x0111, 2114, user32.GetDlgItem(emu, dialog, 2114))  # Add to List

    def script(rule):
        emu.state["choose_forms"] = list(forms)
        return make(rule, [0xDF], [0x12D], values=[(-1, fill)]) and rule.finish()  # "delete it" has no value

    finished, _, data = new_rule(wizard, script)
    assert finished
    return data


def test_document_property_is_written_twice(wizard):
    """An Office document property from the menu becomes a pair: MatchIfMissing 1, then the same record with 0."""
    data = properties_rule(wizard, ["Document fields/Author"], 1, "Smith")
    records = doc_properties(data, ["Author"])
    assert [r["missing"] for r in records] == [1, 0]
    assert records[0] | {"missing": 0} == records[1]
    assert records[0]["tag"] & 0xFFFF == 0x001E and records[0]["string"] == (1, "Smith")


def test_document_property_pair_needs_the_property(wizard):
    """The pair Outlook 97 writes for a document property (MatchIfMissing 1, then the same record with 0) behaves
    like the second record alone: a message without the property doesn't match, and one with it matches only on
    its value."""
    from windowsharness.mapi import StoreSpec

    data = properties_rule(wizard, ["Document fields/Author"], 1, "Smith")
    assert [r["missing"] for r in doc_properties(data, ["Author"])] == [1, 0]
    author = named(wizard, "Author", 0x001E)
    wizard.stores = [StoreSpec(STORE, "Mailbox", {}, default=True)]
    try:
        assert wizard.load(data).messages == []
        deleted = {}
        for name, props in (("missing", {}), ("Smith", {author: "Smith"}), ("Jones", {author: "Jones"})):
            run = wizard.run_rules({CLASS: "IPM.Note", SUBJECT: "x", **props})
            assert run.error is None, run.error
            deleted[name] = "DeleteMessages" in [a[0] for a in run.actions]
    finally:
        wizard.stores = []
    assert deleted == {"missing": False, "Smith": True, "Jones": False}


@pytest.mark.parametrize("field, condition, value, expect", [
    ("Bytes", 3, "1234", ("number", (3, 0, 1234))),  # PT_LONG: NumberValue2
    ("Creation Time", 1, "3/15/97", ("date", (1, 35504.0))),  # at midnight
])
def test_document_property_values(wizard, field, condition, value, expect):
    records = doc_properties(properties_rule(wizard, [f"Document fields/{field}"], condition, value), [field])
    assert [r[expect[0]] for r in records] == [expect[1], expect[1]]


def test_form_fields(wizard):
    """A form's field is one record, under its own name and type; the forms' names and classes are listed."""
    from windowsharness.mapi import FormSpec

    forms = [FormSpec("Vacation Request", "IPM.Note.Vacation", [(0x0002, "Days")]),
             FormSpec("Expense Report", "IPM.Note.Expense", [(0x0003, "Total")])]
    data = properties_rule(wizard, ["Forms...", "Vacation Request/Days"], 3, "5", forms)
    (record,) = doc_properties(data, ["Days"])
    assert record["tag"] & 0xFFFF == 0x0002 and record["number"] == (3, 5, 0) and record["missing"] == 0
    assert b"\x20Vacation Request; Expense Report" in data
    assert b"\x11IPM.Note.Vacation\x10IPM.Note.Expense" in data


def test_form_field_types_offered(wizard):
    from windowsharness import user32
    from windowsharness.mapi import FormSpec

    kinds = (0x2, 0x3, 0x4, 0x5, 0x6, 0x7, 0xB, 0x14, 0x1E, 0x1F, 0x40, 0x48, 0x102, 0x1003, 0x101E)
    form = FormSpec("Every Type", "IPM.Note.Types", [(k, f"T{k:04X}") for k in kinds])
    emu, offered = wizard.emu, []

    def fill(dialog):
        for step in range(2):
            def pick(items, step=step):
                if step == 0:
                    return next(i["id"] for i in items if i["text"] == b"Forms...")
                sub = next(i["sub"] for i in items if i["text"] == b"Every Type")
                offered.extend(i["text"].decode() for i in user32.menus(emu)[sub])
                return None

            emu.state["popup_menu_choice"] = pick
            user32.send(emu, dialog, 0x0111, 2104, user32.GetDlgItem(emu, dialog, 2104))

    def script(rule):
        emu.state["choose_forms"] = [form]
        make(rule, [0xDF], stay=True)
        rule.edit(rule.links()[-1], fill, button=2)

    new_rule(wizard, script)
    assert offered == ["T0002", "T0003", "T000B", "T001E", "T001F", "T0040", "T1003", "T101E"]


@pytest.mark.parametrize("kind, value, string", [(0x1003, None, (-1, "")),  # no condition to choose
                                                 (0x001F, "uni", (0, ""))])  # the text is dropped
def test_form_fields_outlook_97_mishandles(wizard, kind, value, string):
    from windowsharness.mapi import FormSpec

    form = FormSpec("Odd", "IPM.Note.Odd", [(kind, "Field")])
    data = properties_rule(wizard, ["Forms...", "Odd/Field"], 0 if value else None, value, [form])
    (record,) = doc_properties(data, ["Field"])
    assert record["tag"] & 0xFFFF == kind and record["string"] == string


# ----- renaming, and the values left: defer delivery, Cc, custom actions, exceptions -----------------------------

CLIENT_ONLY = ('This rule, "{}," is a client-only rule, and will process only when Outlook is running. There may be '
               'rules on the server that will run before it.')


def rename(wizard, name):
    """Make one rule, select it in the Rules Wizard window and rename it; return the messages and the file."""
    from windowsharness import user32
    from windowsharness.ruleswiz import set_text

    emu = wizard.emu
    try:
        open_window(wizard)
        assert wizard.new_rule(lambda rule: (make(rule, [0xC8], [0x12D]), rule.finish())).error is None
        window, rules = emu.u32(wizard.dialog + 0x1C), emu.u32(wizard.dialog + 0x124)
        user32.send(emu, rules, 0x0186, 0)  # LB_SETCURSEL
        user32.send(emu, window, 0x0111, (1 << 16) | 1000, rules)  # LBN_SELCHANGE
        wizard.modal_answers, wizard.modal_dialogs, wizard.modal_refused = [
            (1, {"run": True, "script": lambda dialog: set_text(emu, dialog, 3401, name)})], [], []
        emu.messages.clear()
        user32.send(emu, window, 0x0111, 1007, 0)  # Rename...
        messages = list(emu.messages)
        assert wizard.modal_dialogs == [0x914]
        return messages, wizard.close_dialog()
    finally:
        wizard.stores = []


@pytest.mark.parametrize("name, saved, message", [
    ("Renamed rule", b"Renamed rule", None),
    ("Tab\tinside", b"Tab\tinside", None),  # kept: later versions split the name at the first tab
    ("x" * 256, b"x" * 256, None),
    ("", b"sent directly to me", 'The rule must have a name.   Please type one in the "New name of rule" box, or click Cancel.'),
    ("x" * 257, b"sent directly to me", "Please enter no more than 256 characters."),
])
def test_rename(wizard, name, saved, message):
    messages, data = rename(wizard, name)
    assert (messages[0] if messages else None) == message
    assert saved + b"\tBuild as I go" in data


def test_new_rule_needs_a_name(wizard):
    from windowsharness.ruleswiz import set_text

    def script(rule):
        make(rule, [0xC8], [0x12D])
        set_text(wizard.emu, rule.page, 1601, "")
        return rule.finish()

    finished, messages, _ = new_rule(wizard, script)
    assert not finished and messages == ["This rule must have a name.   Please specify a name for this rule."]


@pytest.mark.parametrize("minutes, saved", [("30", 30), ("120", 120), ("0", None), ("121", None)])
def test_defer_delivery_and_cc(wizard, minutes, saved):
    from windowsharness.ruleswiz import set_text

    emu = wizard.emu

    def script(rule):
        emu.state["address_book"] = [person("Carol Example", "carol@example.com")]
        make(rule, [], [0x13E, 0x13C], event="sent")
        dialogs = rule.edit(rule.links()[0], lambda dialog: set_text(emu, dialog, 2001, minutes))
        rule.edit(rule.links()[1])
        return dialogs, rule.finish()

    (dialogs, finished), messages, data = new_rule(wizard, script)
    assert dialogs == [0x906] and finished == (saved is not None)
    if saved is None:
        assert "Please enter an integer between 1 and 120." in messages
    else:
        assert b"\x3e\x01\x00\x00\x01\x00\x00\x00\x00\x00\x00\x00" + struct.pack("<I", saved) in data
        assert data.count(b"Carol Example") == 1 and struct.pack("<II", 0, 1) in data  # MatchAny 0, IsCc 1
        events = [e[1]["titles"] for e in emu.events if e[0] == "IAddrBook::Address"]
        assert events == [["T&o"]]


def test_custom_actions_come_from_the_registry(wizard):
    from windowsharness.ruleswiz import choose

    emu = wizard.emu
    key = (0x80000002, "SOFTWARE\\Microsoft\\Exchange\\Client\\Custom Actions")  # HKEY_LOCAL_MACHINE

    def script(rule):
        emu.state["registry"] = {key: {"Print it": (1, b"C:\\EXCHANGE\\PRNACT.DLL;1\0"),
                                       "Archive it": (1, b"C:\\TOOLS\\ARCH.DLL;3\0")}}
        make(rule, [0xC8], [0x13F])
        rule.edit(rule.links()[0], lambda dialog: choose(emu, dialog, 1901, 1))
        return rule.finish()

    finished, _, data = new_rule(wizard, script)
    assert finished and b"\x13C:\\TOOLS\\ARCH.DLL;3\x0aArchive it\x00\x00" in data  # Location, Name, empty Options and Value


def test_exceptions_use_their_conditions_dialogs(wizard):
    exceptions = [0x1F9, 0x1FA, 0x1FB, 0x1FC, 0x1FE, 0x1FF, 0x203, 0x20B, 0x20C, 0x20D]

    def script(rule):
        make(rule, [0xC8], [0x12D], exceptions)
        return [rule.edit(line, button=2) for line in rule.links()]

    dialogs, _, _ = new_rule(wizard, script)
    assert dialogs == [[0x90D], [0x90D], [0x90D], [0x903], [0x908], [0x90A], [0x904], [0x907], [0x90B], [0x90E]]


@pytest.mark.parametrize("tick, warned", [(True, True), (False, False)])
def test_event_warning_needs_a_change(wizard, tick, warned):
    def script(rule):
        rule.next()
        if tick:
            rule.tick(0xC9)
        rule.back()
        rule.choose_event("sent")

    _, messages, _ = new_rule(wizard, script)
    assert bool(messages) == warned


@pytest.mark.parametrize("stores", ["exchange", "personal", "none"])
def test_client_only_message_without_exchange(wizard, stores):
    from windowsharness.mapi import StoreSpec

    try:
        wizard.stores = {"exchange": [StoreSpec(STORE, "Mailbox", {}, default=True, exchange=True)],
                         "personal": [StoreSpec(STORE, "Personal Folders", {}, default=True)], "none": []}[stores]
        assert wizard.load(profile_stream(b"\0\0")).messages == []
        wizard.open_dialog()
        verdict = wizard.new_rule(lambda rule: (make(rule, [0xC8], [0x132]), rule.finish()))
        wizard.close_dialog()
    finally:
        wizard.stores = []
    assert verdict.messages == [CLIENT_ONLY.format("sent directly to me")]


def test_client_only_message_shortens_the_name(wizard):
    def script(rule):
        wizard.emu.state["address_book"] = [person("Alexandra Montgomery-Smith", "alex@example.com")]
        return make(rule, [0xCB], [0x132], values=[(-1, None)]) and rule.finish()

    _, messages, _ = new_rule(wizard, script)
    assert CLIENT_ONLY.format("Alexandra Montgomery-...") in messages


# ----- reopening the window: the server's rules, then Modify -----------------------------------------------------

CONFLICT = 0xEA  # "Rules created in this profile conflict with rules on the Microsoft Exchange Server." Client/Server
NO_RULES = "There are no rules in your current selection. Do you wish to proceed?\n"


def saved_with_server(wizard, script=lambda rule: (make(rule, [0xC8], [0x12D]), rule.finish())):
    """Make a rule in the window and click OK: the file, and the mailbox it was uploaded to."""
    from windowsharness.mapi import StoreSpec

    mailbox = StoreSpec(STORE, "Mailbox", {}, default=True, exchange=True)
    wizard.stores = [mailbox]
    assert wizard.load(profile_stream(b"\0\0")).messages == []
    wizard.open_dialog()
    assert wizard.new_rule(script).error is None
    data = wizard.close_dialog()
    assert len(mailbox.server_rules) == 1
    return data, mailbox


@pytest.mark.parametrize("server, answer, opened, rules, uploaded, messages", [
    ("same", None, True, 1, 1, []),  # the footer Timestamp matches the server's: no question
    ("empty", 2, False, None, 0, []),  # Cancel: the window doesn't open
    ("empty", 1, True, 1, 1, []),  # Client: the local rules are uploaded
    ("empty", 3, True, 0, 0, [NO_RULES]),  # Server, which has no rules: asked, then the local rules go
])
def test_window_compares_with_the_server(wizard, server, answer, opened, rules, uploaded, messages):
    from windowsharness.emu import EmuError
    from windowsharness.mapi import StoreSpec

    try:
        data, mailbox = saved_with_server(wizard)
        if server == "empty":
            mailbox = StoreSpec(STORE, "Mailbox", {}, default=True, exchange=True)
        wizard.stores = [mailbox]
        assert wizard.load(data).messages == []
        wizard.modal_answers, wizard.modal_dialogs = ([(answer, {})] if answer else []), []
        wizard.emu.messages.clear()
        try:
            wizard.open_dialog()
            shown = True
        except EmuError:
            shown = False
        assert wizard.modal_dialogs == ([CONFLICT] if answer else [])
        assert shown == opened and wizard.emu.messages == messages and len(mailbox.server_rules) == uploaded
        if shown:
            assert len(wizard.dialog_rules()) == rules
            wizard.close_dialog(IDCANCEL_BUTTON)
    finally:
        wizard.stores = []


IDCANCEL_BUTTON = 2


def test_modify_opens_on_the_rule(wizard):
    from windowsharness.ruleswiz import choose, set_text

    emu = wizard.emu

    def make_it(rule):
        # "Delete a conversation": 0x00CD and "delete it", plus two more
        return make(rule, [0xD2], [0x133], template=5, values=[
            (1, lambda h: set_text(emu, h, 2701, "Budget")), (2, lambda h: choose(emu, h, 2201, 2)),
            (3, lambda h: set_text(emu, h, 1801, "Work"))]) and rule.finish()

    seen = {}

    def modify(rule):
        seen["start"] = (rule.sheet.current, rule._send(1101, 0x0147), rule.event())  # CB_GETCURSEL
        ticked = []
        for _ in range(3):
            rule.next()
            ticked.append([e for e, d in zip(rule.offered(), rule._data(1000)) if emu.u32(d + 4)])
        rule.next()
        seen["ticked"], seen["name"] = ticked, rule.name
        rule.edit(rule.links()[0], lambda h: set_text(emu, h, 2701, "Forecast"))
        seen["finished"] = rule.finish()

    try:
        data, mailbox = saved_with_server(wizard, make_it)
        wizard.stores = [mailbox]
        assert wizard.load(data).messages == []
        wizard.open_dialog()
        assert wizard.modify_rule(0, modify).error is None
        changed = wizard.close_dialog()
    finally:
        wizard.stores = []
    assert seen["start"] == (0, 5, "received") and seen["name"] == "Budget" and seen["finished"]
    assert seen["ticked"] == [[0xCD, 0xD2], [0x12D, 0x133], []]
    assert b"\x08Forecast" in changed and b"\x06Budget" not in changed and b"\x04Work" in changed
    assert b"Budget\tDelete a conversation" in changed  # the name keeps the first value it was given


# ----- the server's rules read back; the window's other buttons; Rules in Error; Create Rule ------------------------

SERVER_ANSWER = 3


def server_has(wizard, *scripts):
    """Rules made in the window and uploaded to a new mailbox: the mailbox."""
    from windowsharness.mapi import StoreSpec

    mailbox = StoreSpec(STORE, "Mailbox", {b"FOLDER-PROJECTS": "Projects"}, default=True, exchange=True)
    wizard.stores = [mailbox]
    assert wizard.load(profile_stream(b"\0\0")).messages == []
    wizard.open_dialog()
    for script in scripts:
        assert wizard.new_rule(script).error is None
    wizard.close_dialog()
    return mailbox


def read_back(wizard, mailbox, local=b"\0\0"):
    """Open the window on an older local file against the mailbox, answer Server, and save."""
    wizard.stores = [mailbox]
    assert wizard.load(profile_stream(local, timestamp_status=0, timestamp=30000.0)).messages == []
    wizard.modal_answers, wizard.modal_dialogs = [(SERVER_ANSWER, {})], []
    wizard.open_dialog()
    assert wizard.modal_dialogs == [CONFLICT]
    return wizard.close_dialog()


def test_server_rules_are_read_back(wizard):
    from windowsharness.ruleswiz import set_text

    emu = wizard.emu

    def words_delete(rule):
        return make(rule, [0xCD], [0x12D], values=[(1, lambda h: set_text(emu, h, 2701, "Spam"))]) and rule.finish()

    def from_category(rule):  # has a client-only part, so the whole rule goes in its provider data
        emu.state["address_book"] = [person("Bob Example", "bob@example.com")]
        return make(rule, [0xCB], [0x133], values=[(1, None), (2, lambda h: set_text(emu, h, 1801, "Work"))]) \
            and rule.finish()

    try:
        mailbox = server_has(wizard, words_delete, from_category)
        local = sample("Delete")  # a rule of its own, with ServerRule 0: it stays
        data = read_back(wizard, mailbox, local)
    finally:
        wizard.stores = []
    ids = element_ids(data)
    assert ids.count(0x190) == 3
    assert b"\x05Spam\t\x01" in data  # rebuilt from the server form: no template
    assert b"Bob Example\tBuild as I go" in data  # from its provider data: whole
    assert b"Deleted Items" in data and b"bob@example.com" in data  # "delete it" became a move to Deleted Items


@pytest.mark.parametrize("restriction, element", [
    (("PROPERTY", 4, TO_ME, 0), 0xCA),  # Outlook 97's own "not to me" survives, unlike the Inbox Assistant's
    (("PROPERTY", 4, TO_ME, 1), 0xC8),
    (("PROPERTY", 5, TO_ME, 1), 0xC8),  # RELOP_NE: the relation is ignored
    (("PROPERTY", 4, 0x001A001E, "IPM.Note.Rules.OofTemplate.Microsoft"), None),  # the 0x00DC rule is dropped
])
def test_read_back_conditions(wizard, restriction, element):
    try:
        mailbox = server_has(wizard, lambda rule: (make(rule, [0xCA], [0x12C]),
                                                   wizard.emu.state.__setitem__("choose_folder", (STORE, b"FOLDER-PROJECTS")),
                                                   rule.edit(rule.links()[0]), rule.finish()))
        mailbox.server_rules[0] = {**mailbox.server_rules[0], 0x667900FD: restriction}
        data = read_back(wizard, mailbox)
    finally:
        wizard.stores = []
    assert element_ids(data) == ([0x190, 0x64, element, 0x12C] if element else [])


def test_client_answer_replaces_the_server_rules(wizard):
    try:
        mailbox = server_has(wizard, lambda rule: (make(rule, [0xC8], [0x12D]), rule.finish()),
                             lambda rule: (make(rule, [0xC9], [0x12D]), rule.finish()))
        wizard.stores = [mailbox]
        wizard.load(profile_stream(sample("Delete"), timestamp_status=0, timestamp=30000.0))
        wizard.modal_answers, wizard.modal_dialogs = [(1, {})], []
        wizard.emu.messages.clear()
        wizard.open_dialog()
        messages = list(wizard.emu.messages)
        wizard.close_dialog(2)
    finally:
        wizard.stores = []
    assert messages == [NO_RULES]  # no local rule had been uploaded
    assert [r.get(0x6682001E) for r in mailbox.server_rules] == ["delete it"]


def test_window_buttons(wizard):
    """New rules go first; Copy adds "Copy of <name>" last, turned off; Delete asks; Move Down moves."""
    try:
        open_window(wizard)
        for condition in (0xC8, 0xC9, 0xE2):
            assert wizard.new_rule(lambda rule: (make(rule, [condition], [0x12D]), rule.finish())).error is None
        copy = wizard.window_button(0, 1005)
        wizard.emu.message_answers = {"Delete rule": 7}
        kept = wizard.window_button(1, 1008)
        wizard.emu.message_answers = {"Delete rule": 6}
        deleted = wizard.window_button(1, 1008)
        wizard.emu.message_answers = {}
        wizard.window_button(0, 1010)
        rules = wizard.dialog_rules()
        data = wizard.close_dialog()
    finally:
        wizard.stores = []
    assert copy == [] and kept == deleted == ['Delete rule "sent only to me"?']
    names = [b"sent directly to me\tBuild", b"\x26my name is in the Cc box\tBuild", b"Copy of my name is in the Cc box\tBuild"]
    assert all(n in data for n in names) and b"sent only to me" not in data
    assert data.find(names[0]) < data.find(names[1]) < data.find(names[2])
    assert [r["enabled"] for r in rules] == [1, 1, 0]


def test_failed_action_goes_to_rules_in_error(wizard):
    from windowsharness import user32
    from windowsharness.mapi import StoreSpec

    try:
        wizard.stores = [StoreSpec(STORE, "Mailbox", {}, default=True, exchange=True)]
        wizard.load(profile_stream(sample("MoveToFolder")))  # its folder isn't in the store
        wizard.open_main_window()
        window = next(w for w in user32.windows(wizard.emu).values() if w.text == b"Rules in Error")
        hidden = window.visible
        run = wizard.run_rules({CLASS: "IPM.Note", SUBJECT: "x"})
        data = wizard.save()
    finally:
        wizard.stores = []
    assert run.error is None and not hidden and window.visible
    at = data.find(b"\tBuild as I go") + len(b"\tBuild as I go")
    assert struct.unpack_from("<II", data, at) == (0, 1)  # Enabled 0, RunError 1


def create_rule(wizard, ticks, item_props=None):
    """Install the extension in a read note (context 7), then choose Create Rule... on a message and tick
    `ticks` on the conditions page. Returns the name and whether Finish closed the wizard (None and False when Next
    is refused), and the saved file."""
    from windowsharness import mapi
    from windowsharness.mapi import StoreSpec
    from windowsharness.ruleswiz import IID_IEXCHEXTCOMMANDS, NewRule

    emu = wizard.emu
    wizard.stores = [StoreSpec(STORE, "Mailbox", {}, default=True, exchange=True)]
    try:
        wizard.load(profile_stream(b"\0\0"))
        props = {CLASS: "IPM.Note", SUBJECT: "Quarterly figures", 0x00170003: 2, 0x00360003: 2,
                 0x0C1A001E: "Alice Example", 0x0C1E001E: "SMTP", 0x0C1F001E: "alice@example.com",
                 0x0C190102: b"EID:alice", 0x0C1D0102: b"SMTP:ALICE@EXAMPLE.COM\0", **(item_props or {})}
        emu.state["current_item"] = mapi.Message(emu, props, [
            {0x3001001E: "Me", 0x3002001E: "SMTP", 0x3003001E: "me@example.com", 0x0FFF0102: b"EID:me", 0x0C150003: 1}])
        emu.state["address_entries"] = {b"EID:alice": {0x3001001E: "Alice Example", 0x3002001E: "SMTP",
                                                       0x3003001E: "alice@example.com", 0x0FFF0102: b"EID:alice",
                                                       0x300B0102: b"SMTP:ALICE@EXAMPLE.COM\0"}}
        entry = next(emu.base + e.address for e in emu.pe.DIRECTORY_ENTRY_EXPORT.symbols if e.name == b"ExchEntryPoint")
        extension = emu.call(entry)
        callback = mapi.ExchExtCallback(emu, wizard.session)
        assert emu.call(emu.u32(emu.u32(extension) + 12), extension, callback.address, 7, 0) == 0  # Install
        out = emu.alloc(4)
        emu.call(emu.u32(emu.u32(extension)), extension, emu.alloc_bytes(IID_IEXCHEXTCOMMANDS), out)
        commands, base = emu.u32(out), emu.alloc(4)
        emu.put_u32(base, 0x5000)
        emu.call(emu.u32(emu.u32(commands) + 12), commands, callback.address, 0, 0, base, 0, 0, 0)  # InstallCommands
        menu = [i["text"] for i in __import__("windowsharness.user32", fromlist=["menus"]).menus(emu)[callback.menu]]
        seen = {}

        def script(sheet):
            rule = NewRule(wizard, sheet)
            seen["page"] = sheet.current
            for element in ticks:
                rule.tick(element)
            seen["name"], seen["finished"] = None, False
            if not next_page(rule):
                return
            rule.tick(0x12D)
            rule.next()
            rule.next()
            seen["name"], seen["finished"] = rule.name, rule.finish()

        emu.state["property_sheet_script"] = script
        path = wizard.rules_path()
        emu.files.pop(path, None)
        assert emu.call(emu.u32(emu.u32(commands) + 4 * 5), commands, callback.address, 0x5000) == 0  # DoCommand
        data = emu.files.get(path)
        return menu, seen, bytes(data) if data is not None else None
    finally:
        wizard.stores = []
        emu.state.pop("current_item", None)


@pytest.mark.parametrize("ticks, name, saved", [
    ([0xCB], "Alice Example", b"alice@example.com"),  # the sender
    ([0xCD], "Quarterly figures", b"\x11Quarterly figures"),  # the subject
    ([0xD2], "high importance", None),
    ([0xD7], "Work and  Home", b"\x0aWork; Home"),  # the message's categories, joined with "; "
    ([0xCE], None, None),  # not filled in: Next refuses
])
def test_create_rule_from_a_message(wizard, ticks, name, saved):
    from windowsharness.mapi import PS_PUBLIC_STRINGS

    names = wizard.emu.__dict__.setdefault("_named_props", {})  # the IDs GetIDsFromNames gives, as one store would
    keywords = names.setdefault((PS_PUBLIC_STRINGS, 1, "Keywords"), 0x8000 + len(names))
    menu, seen, data = create_rule(wizard, ticks, {(keywords << 16) | 0x101E: ["Work", "Home"]})
    assert menu == [b"Create &Rule..."] and seen["page"] == 1 and seen["name"] == name
    if ticks == [0xCE]:
        assert not seen["finished"]
    else:
        assert seen["finished"] and b"\tBuild as I go" not in data and (saved is None or saved in data)


# ----- categories, more of the read-back, and the custom action interface -------------------------------------------

def with_categories(categories):
    """Outlook97_AssignedToCategory.rwz with its category list replaced."""
    g0 = sample("AssignedToCategory")
    return g0.replace(b"\x00\x08category", b"\x00" + bytes([len(categories)]) + categories.encode(), 1)


@pytest.mark.parametrize("categories, keywords, matched", [
    ("Work;Home", ["Work", "Home"], True),
    ("Work;Home", ["Home"], False),  # every category must be on the message
    ("Work;Home", ["Work"], False),
    ("A;B;C", ["D", "C", "b", "A"], True),
    ("A; B ;C", ["a", "b", "c"], True),  # spaces around the names don't count
    ("A;;B", ["A", "B"], True),  # nor do empty names
])
def test_category_condition_needs_every_category(wizard, categories, keywords, matched):
    assert matches(wizard, "AssignedToCategory", {keywords_tag(wizard): keywords},
                   g0=with_categories(categories)) == matched


def keywords_tag(wizard) -> int:
    return named(wizard, "Keywords", 0x101E)


@pytest.mark.parametrize("restriction", [
    ("CONTENT", 0x10000, CLASS, "IPM.Note.Rules.OofTemplate.Microsoft"),  # Outlook 97's own form of 0x00DC
    ("PROPERTY", 4, CLASS, "IPM.Note.Other"),
])
def test_read_back_drops_message_class_rules(wizard, restriction):
    try:
        mailbox = server_has(wizard, lambda rule: (make(rule, [0xDC], [0x12D]), rule.finish())[1])
        mailbox.server_rules[0] = {**mailbox.server_rules[0], 0x667900FD: restriction}
        data = read_back(wizard, mailbox)
    finally:
        wizard.stores = []
    assert element_ids(data) == []


def test_read_back_form_and_date(wizard):
    from windowsharness import user32
    from windowsharness.mapi import FormSpec
    from windowsharness.ruleswiz import set_text

    emu = wizard.emu

    def after(dialog):
        box = user32.GetDlgItem(emu, dialog, 2801)
        user32.send(emu, box, 0x00F1, 1)
        user32.send(emu, dialog, 0x0111, 2801, box)
        set_text(emu, dialog, 2803, "3/15/97")

    def rule(condition, fill):
        def script(r):
            emu.state["choose_form"] = FormSpec("Vacation Request", "IPM.Note.Vacation")
            return make(r, [condition], [0x12D], values=[(-1, fill)]) and r.finish()
        return script

    try:
        mailbox = server_has(wizard, rule(0xE4, None), rule(0xE1, after))
        data = read_back(wizard, mailbox)
    finally:
        wizard.stores = []
    assert b"\x10Vacation Request\x11IPM.Note.Vacation" in data
    at = data.find(b"\xe1\x00\x00\x00\x01\x00\x00\x00")
    has_after, status, after_day = struct.unpack_from("<IId", data, at + 12)
    assert (has_after, status) == (1, 0) and round(after_day * 86400) == round(35505 * 86400) - 1  # 23:59:59


def test_converter_flag_for_inbox_assistant_rules(wizard):
    """One converter: for the Inbox Assistant's rules every "to me" test is 0x00C8; for its own it reads the value."""
    from unicorn import UC_HOOK_CODE

    flags = []
    hook = wizard.emu.uc.hook_add(UC_HOOK_CODE, lambda uc, a, s, u: flags.append(wizard.emu.u32(wizard.emu.reg("esp") + 0x18)),
                                  begin=0x100278BC, end=0x100278BC)
    try:
        open_with_assistant_rules(wizard, [assistant_rule(1, "r", ("PROPERTY", 4, TO_ME, 0), [MOVE_TO_X])], [(1, {})])
        assistant = flags[:]
        flags.clear()
        wizard.stores = []
        mailbox = server_has(wizard, lambda rule: (make(rule, [0xCA], [0x12D]), rule.finish())[1])
        read_back(wizard, mailbox)
    finally:
        wizard.emu.uc.hook_del(hook)
        wizard.stores = []
    assert set(assistant) == {1} and set(flags) == {0}


CUSTOM_ACTIONS = (0x80000002, "SOFTWARE\\Microsoft\\Exchange\\Client\\Custom Actions")  # HKEY_LOCAL_MACHINE


def custom_action_rule(wizard, options="/copies=2", value="Print 2 copies"):
    """Choose the custom action "Print it" (export 3 of RULEACT.DLL) and click Change; the action gives options and
    value. Returns the saved file."""
    from windowsharness import mapi, user32
    from windowsharness.ruleswiz import choose

    emu = wizard.emu
    mapi.install_custom_action_dll("RULEACT.DLL", 3)

    def fill(dialog):
        choose(emu, dialog, 1901, 0)
        emu.state["custom_action_choice"] = (options, value)
        user32.send(emu, dialog, 0x0111, 1904, user32.GetDlgItem(emu, dialog, 1904))  # Change...

    def script(rule):
        emu.state["registry"] = {CUSTOM_ACTIONS: {"Print it": (1, b"4.0;C:\\EXCHANGE\\RULEACT.DLL;3\0")}}
        make(rule, [0xC8], [0x13F])
        rule.edit(rule.links()[0], fill)
        return rule.finish()

    finished, _, data = new_rule(wizard, script)
    assert finished
    return data


def custom_action_events(wizard):
    return [e for e in wizard.emu.events if str(e[0]).startswith(("CustomAction", "GetProcAddress"))]


def test_custom_action_change(wizard):
    data = custom_action_rule(wizard)
    events = custom_action_events(wizard)
    names = [e[0] for e in events]
    assert names == ["CustomActionDll", "CustomAction::QueryInterface", "CustomAction::Install",
                     "CustomAction::ChooseValue", "CustomAction::Uninstall"]
    _, mode, answers = events[2]
    assert mode == 1 and answers["GetVersion(1)"] == (0, "0xd0000") and answers["QueryInterface"][0] == 0
    assert events[3][2:] == (("", ""), 256, 256)
    # Options and Value come from the action; Location has lost its ";" to a NUL (OutlookBugs §9).
    assert b"\x1d4.0;C:\\EXCHANGE\\RULEACT.DLL\x003\x08Print it\x09/copies=2\x0ePrint 2 copies" in data


@pytest.mark.parametrize("location, export", [(b"RULEACT.DLL;3", 3), (b"RULEACT.DLL\x003", 1)])
def test_custom_action_run(wizard, location, export):
    from windowsharness.mapi import StoreSpec

    data = custom_action_rule(wizard).replace(b"RULEACT.DLL\x003", location)
    wizard.emu.events.clear()
    try:
        wizard.stores = [StoreSpec(STORE, "Mailbox", {}, default=True)]
        assert wizard.load(data).messages == []
        run = wizard.run_rules({CLASS: "IPM.Note", SUBJECT: "x", TO_ME: 1})
        saved = wizard.save()
    finally:
        wizard.stores = []
    events = custom_action_events(wizard)
    at = saved.find(b"\tBuild as I go") + len(b"\tBuild as I go")
    assert run.error is None and struct.unpack_from("<II", saved, at) == (1, 0)  # never an error for the rule
    if export == 3:
        assert [e[0] for e in events] == ["CustomActionDll", "CustomAction::QueryInterface", "CustomAction::Install",
                                          "CustomAction::Run", "CustomAction::Uninstall"]
        assert events[2][1] == 2 and events[3][2:] == ("/copies=2", 12, b"MESSAGE-0001")
        assert b"RULEACT.DLL\x003" in saved  # running it loses the export number too
    else:
        assert events == [("GetProcAddress", "RULEACT.DLL", 1, 0)]  # export 1 isn't there: skipped


# ----- the address book, the reply action, deferred-action rescans, Out of Office rules and the client extension -----

ADDRESS_TYPE, SEARCH_KEY, RECIPIENT_TYPE, RECIPIENT_ENTRYID = 0x3002001E, 0x300B0102, 0x0C150003, 0x0FFF0102


def sent_to_copies(wizard, recipients, book):
    """Run "sent to" (Outlook97_SentTo.rwz, plus a copy action) with this recipient table and address book.
    Returns whether the rule matched, or the error."""
    from windowsharness.mapi import StoreSpec

    g0 = sample("From")
    start = g0.find(b"SMTP:")
    key = g0[start:g0.index(b"\0", start) + 1]  # the parameter's search key, whatever the sample's address is
    try:
        wizard.stores = [StoreSpec(STORE, "Mailbox", {COPIES: "Copies"}, default=True)]
        assert wizard.load(profile_stream(with_copy(sample("SentTo")))).messages == []
        wizard.emu.state["address_entries"] = {eid: {k: (key if v is None else v) for k, v in entry.items()}
                                               for eid, entry in book.items()}
        recipients = [{k: (key if v is None else v) for k, v in r.items()} for r in recipients]
        run = wizard.run_rules({CLASS: "IPM.Note", SUBJECT: ""}, recipients=recipients)
    finally:
        wizard.stores = []
    return run.error or run.copied_to == ["Copies"]


def test_recipients_come_from_the_address_book(wizard):
    """The recipient table is filled in by IAddrBook::PrepareRecips: the search key and type can come from it."""
    assert sent_to_copies(wizard, [{RECIPIENT_ENTRYID: b"E1", RECIPIENT_TYPE: 1}],
                          {b"E1": {ADDRESS_TYPE: "SMTP", SEARCH_KEY: None}}) is True
    assert sent_to_copies(wizard, [{RECIPIENT_ENTRYID: b"E1", RECIPIENT_TYPE: 1, ADDRESS_TYPE: "SMTP"}],
                          {b"E1": {SEARCH_KEY: None}}) is True


def test_recipient_with_no_address_type_crashes(wizard):
    """OutlookBugs §10: neither the table nor the address book gives PR_ADDRTYPE."""
    error = sent_to_copies(wizard, [{RECIPIENT_ENTRYID: b"E2", RECIPIENT_TYPE: 1}],
                           {b"E1": {ADDRESS_TYPE: "SMTP", SEARCH_KEY: None}})
    assert error is not True and "0x10052E69" in str(error)


def test_reply_using_a_template(wizard):
    """0x012F goes through Outlook's object model: the template, the sender as recipient, then Send."""
    from windowsharness.mapi import StoreSpec

    try:
        wizard.stores = [StoreSpec(STORE, "Mailbox", {}, default=True)]
        assert wizard.load(profile_stream(sample("ReplyUsingTemplate"))).messages == []
        wizard.emu.state["outlook_application"] = {"template": {"Subject": "S", "Body": "B"}}
        run = wizard.run_rules({CLASS: "IPM.Note", 0x0C1F001E: "s@x.com", 0x0C1E001E: "SMTP"})
    finally:
        wizard.stores = []
    calls = [(e[2], e[3], e[4]) for e in wizard.emu.events if e[0] == "Automation"]
    assert run.error is None and [c[0] for c in calls] == [
        "CreateItemFromTemplate", "Recipients", "Add", "Resolve", "Subject", "Body", "Body", "DeleteAfterSubmit", "Send"]
    assert calls[2][2] == ["s@x.com"] and calls[6] == ("Body", 4, ["B"]) and calls[7][2] == [True]


def rescan(wizard, rows, event=1):
    """Start the deferred action handler, put `rows` (provider, creation time relative to the handler's limit,
    class) in the folder, and send the table notification `event`. Returns the deleted messages and whether
    each original had its rules run."""
    from windowsharness import mapi
    from windowsharness.ruleswiz import DEFERRED_ACTION_HANDLER

    emu = wizard.emu
    try:
        store, _ = start_with_deferred_actions(wizard, sample("AssignToCategory"), [])
        limit = struct.unpack("<Q", emu.read(emu.u32(DEFERRED_ACTION_HANDLER) + 0x34, 8))[0]
        table = [t for t in mapi.tables(emu) if getattr(t, "folder", "") == "Deferred Action" and getattr(t, "sinks", None)][-1]
        originals = []
        for n, (provider, created, message_class) in enumerate(rows):
            original, row = deferred_action(wizard, store, n, provider=provider, message_class=message_class)
            row[0x30070040] = limit + created  # PR_CREATION_TIME
            table.rows.append(dict(row))
            if table.all_rows is not table.rows:
                table.all_rows.append(dict(row))
            originals.append(original)
        mapi.actions(emu).clear()
        notification = emu.alloc(64)
        emu.write(notification, struct.pack("<IIII", 0x100, 0, event, 0) + bytes(48))
        for mask, sink in table.sinks:
            if mask & 0x100:
                emu.call(emu.u32(emu.u32(sink) + 12), sink, 1, notification)
        return deleted_deferred_actions(wizard), [keywords_tag(wizard) in o.props for o in originals]
    finally:
        wizard.stores = []


DEFERRED_ERROR = "IPC.Microsoft Exchange 4.0.Deferred Error"
DAY_100NS = 864000000000


@pytest.mark.parametrize("event", [1, 9])  # TABLE_CHANGED, TABLE_RELOAD
def test_rescan_deletes_old_messages_of_other_profiles(wizard, event):
    other = "RuleOrganizer" + "AB" * 16
    rows = [("RuleOrganizer", DAY_100NS, DEFERRED_ACTION), (other, 0, DEFERRED_ACTION), (other, 1, DEFERRED_ACTION),
            ("RuleOrganizerXYZ", -DAY_100NS, DEFERRED_ERROR), ("MSFT:TDX Rules", -DAY_100NS, DEFERRED_ACTION),
            ("ruleorganizer", -DAY_100NS, DEFERRED_ACTION)]
    deleted, ran = rescan(wizard, rows, event)
    assert deleted == [b"DAM-0", b"DAM-1", b"DAM-3"] and ran == [False] * 6


def test_other_table_events_do_nothing(wizard):
    deleted, _ = rescan(wizard, [("RuleOrganizer", 0, DEFERRED_ACTION), ("RuleOrganizerXYZ", 0, DEFERRED_ACTION)], 5)
    assert deleted == []


def out_of_office_rule(rule_id, provider="MSFT:TDX OOF Rules"):
    rule = assistant_rule(rule_id, "oof", ("CONTENT", 0x10001, SUBJECT, "gamma"), [MOVE_TO_X])
    rule[PROVIDER] = provider
    return rule


def test_out_of_office_rules_are_left_alone(wizard):
    from windowsharness.ruleswiz import IDOK

    try:
        store = open_with_assistant_rules(wizard, [out_of_office_rule(1)], [(IDOK, {})])
        assert wizard.modal_dialogs == [] and store.server_rules[0][STATE] == 1
        rows = [out_of_office_rule(1), assistant_rule(2, "move", ("CONTENT", 0x10001, SUBJECT, "alpha"), [MOVE_TO_X])]
        store = open_with_assistant_rules(wizard, rows, [(IDOK, {})])
        assert wizard.dialog_rule_count() == 1 and [r[STATE] for r in store.server_rules] == [1, 0]
    finally:
        wizard.stores = []
    update, store = upload(wizard, sample("SubjectContains"), mailbox(server_rules=[out_of_office_rule(9)]))
    assert [r[PROVIDER] for r in store.server_rules] == ["MSFT:TDX OOF Rules", "RuleOrganizer"]


def test_assistant_provider_case(wizard):
    """The count checks the provider again with case; switching off needs "MSFT" in capitals."""
    from windowsharness.ruleswiz import IDOK

    lower = out_of_office_rule(1, "msft:tdx rules")
    try:
        open_with_assistant_rules(wizard, [lower], [(IDOK, {})])
        assert wizard.modal_dialogs == []
        store = open_with_assistant_rules(
            wizard, [out_of_office_rule(1, "msft:tdx rules"),
                     assistant_rule(2, "move", ("CONTENT", 0x10001, SUBJECT, "alpha"), [MOVE_TO_X])], [(IDOK, {})])
        assert wizard.dialog_rule_count() == 2 and [r[STATE] for r in store.server_rules] == [1, 0]
    finally:
        wizard.stores = []


EXCHEXT_IID = "%02x0d020000000000c000000000000046"  # IExchExt is 0x11, IExchExtCommands 0x12, ...


def install_extension(wizard, context, g0=b"\0\0", standard=None):
    """Make the extension, install it in `context` and give back (its object, the callback, Install's result)."""
    from windowsharness import mapi
    from windowsharness.mapi import StoreSpec

    emu = wizard.emu
    wizard.stores = [StoreSpec(STORE, "Mailbox", standard or {}, default=True, exchange=True)]
    wizard.load(profile_stream(g0))
    entry = next(emu.base + e.address for e in emu.pe.DIRECTORY_ENTRY_EXPORT.symbols if e.name == b"ExchEntryPoint")
    extension = emu.call(entry)
    callback = mapi.ExchExtCallback(emu, wizard.session)
    return extension, callback, emu.call(emu.u32(emu.u32(extension) + 12), extension, callback.address, context, 0)


def interface(wizard, extension, n):
    emu = wizard.emu
    out = emu.alloc(4)
    emu.put_u32(out, 0)
    hr = emu.call(emu.u32(emu.u32(extension)), extension, emu.alloc_bytes(bytes.fromhex(EXCHEXT_IID % n)), out)
    return emu.u32(out) if hr == 0 else None


@pytest.mark.parametrize("context, installs, menu", [
    (1, True, []), (2, True, [b"&Rules Wizard..."]), (3, False, None), (5, False, None), (6, True, []),
    (7, True, [b"Create &Rule..."]), (11, True, []), (12, False, None), (14, False, None),
])
def test_extension_contexts(wizard, context, installs, menu):
    from windowsharness import user32

    emu = wizard.emu
    try:
        extension, callback, hr = install_extension(wizard, context)
        assert hr == (0 if installs else 1)
        assert [n for n in range(0x11, 0x19) if interface(wizard, extension, n)] == [0x11, 0x12, 0x14, 0x15]
        if installs:
            commands, base = interface(wizard, extension, 0x12), emu.alloc(4)
            emu.put_u32(base, 0x5000)
            emu.call(emu.u32(emu.u32(commands) + 12), commands, callback.address, 0, 0, base, 0, 0, 0)
            assert emu.u32(base) == 0x5002
            assert [i["text"] for i in user32.menus(emu).get(getattr(callback, "menu", 0), [])] == menu
    finally:
        wizard.stores = []


def test_extension_declines_other_versions(wizard):
    from windowsharness import mapi

    try:
        for version, hr in ((0x000C0000, 1), (0x000D1234, 0), (0x000E0000, 1)):
            mapi.ExchExtCallback.VERSION = version
            assert install_extension(wizard, 2)[2] == hr
    finally:
        mapi.ExchExtCallback.VERSION = 0x000D0000
        wizard.stores = []


def test_extension_help_texts(wizard):
    emu = wizard.emu
    try:
        extension, callback, _ = install_extension(wizard, 2)
        commands, base = interface(wizard, extension, 0x12), emu.alloc(4)
        emu.put_u32(base, 0x5000)
        method = lambda i, *args: emu.call(emu.u32(emu.u32(commands) + 4 * i), commands, *args)
        method(3, callback.address, 0, 0, base, 0, 0, 0)  # InstallCommands
        buffer = emu.alloc(256)
        assert method(7, 0x5000, 1, buffer, 256) == 0 and emu.cstr(buffer) == b"Rules Wizard QueryHelpText"
        assert method(7, 0x5000, 2, buffer, 256) == 0 and emu.cstr(buffer) == b"Rules Wizard"
        assert method(7, 0x5001, 1, buffer, 256) == 1
        button = emu.alloc(32)
        assert method(8, 1, 0, button, buffer, 256, 0) == 0  # QueryButtonInfo: button 0 of any toolbar
        assert struct.unpack("<IIBB", emu.read(button, 10)) == (0x90, 0x5000, 4, 0) and emu.cstr(buffer) == b"Rules Wizard"
        assert method(8, 1, 1, button, buffer, 256, 0) == 1
        emu.messages.clear()
        assert method(6, callback.address, 0x5000) == 0  # Help
        assert emu.messages == ["Called through CRuleWizardCommands::Help()\nContained in RULESWIZ.DLL\n\n"]
    finally:
        wizard.stores = []


def inbox_message(wizard, entry_id=b"MSG-1"):
    from windowsharness import mapi

    props = {mapi.PR_ENTRYID: entry_id, 0x0E090102: b"FOLDER-INBOX", 0x0FFB0102: STORE, 0x0FF70003: 1,
             CLASS: "IPM.Note", SUBJECT: "hello"}
    message = mapi.Message(wizard.emu, props, [], [])
    message.folder_entry_id = b"FOLDER-INBOX"
    mapi.messages(wizard.emu)[entry_id] = message
    return message


@pytest.mark.parametrize("name, parent, ran", [
    ("AssignToCategory", b"FOLDER-INBOX", True),
    ("AssignToCategory", b"FOLDER-OTHER", True),  # the folder isn't looked at
    ("NotifyRead", b"FOLDER-INBOX", False),  # no rule for received messages
])
def test_new_mail_notification_runs_the_rules(wizard, name, parent, ran):
    from windowsharness import mapi

    emu = wizard.emu
    try:
        mapi.store_sinks(emu).clear()
        emu.events.clear()
        _, _, hr = install_extension(wizard, 1, sample(name), {"Inbox": b"FOLDER-INBOX"})
        assert hr == 0 and ("IMsgStore::Advise", None, "0x2") in emu.events
        message = inbox_message(wizard)
        mapi.notify_new_mail(emu, b"MSG-1", parent)
        assert (keywords_tag(wizard) in message.props) == ran
    finally:
        mapi.store_sinks(emu).clear()
        wizard.stores = []


@pytest.mark.parametrize("name, context, ran", [("NotifyRead", 6, True), ("NotifyRead", 2, True),
                                                ("AssignToCategory", 6, False)])
def test_sent_message_rules_run_when_written(wizard, name, context, ran):
    emu = wizard.emu
    try:
        extension, callback, _ = install_extension(wizard, context, sample(name))
        message = inbox_message(wizard)
        emu.state["current_item"] = message
        events = interface(wizard, extension, 0x15)
        method = lambda i, *args: emu.call(emu.u32(emu.u32(events) + 4 * i), events, *args)
        assert method(9, callback.address) == 1  # OnSubmit: prepares the run
        assert (emu.u32(events + 4) != 0) == ran and 0x0029000B not in message.props
        method(5, callback.address)  # OnWrite
        method(6, callback.address, 0)  # OnWriteComplete: runs it
        assert (message.props.get(0x0029000B) == 1) == ran and emu.u32(events + 4) == 0
    finally:
        emu.state.pop("current_item", None)
        wizard.stores = []


@pytest.mark.parametrize("action, elements, texts", [
    ({"type": "OP_DEFER_ACTION", "data": b"nT=     8ding.wav;Hello\0"}, [0x130, 0x136], [b"ding.wav", b"Hello"]),
    ({"type": "OP_DEFER_ACTION", "data": b"nT=     0;Hello\0"}, [0x130], [b"Hello"]),
    ({"type": "OP_DEFER_ACTION", "data": b"nF=     8ding.wav;\0"}, [0x136], [b"ding.wav"]),
    ({"type": "OP_DEFER_ACTION", "data": b"p=       3Act;xyz\0"}, [], []),
    ({"type": "OP_MOVE", "flags": 1, "store": b"STORE-1", "folder": b"FOLDER-DELETED"}, [0x12C], []),
    ({"type": "OP_FORWARD", "flavor": 4, "recipients": [{0x3001001E: "Someone", 0x0C150003: 1}]}, [0x12E], []),
])
def test_conversion_of_inbox_assistant_actions(wizard, action, elements, texts):
    """The actions as Exchange's Inbox Assistant writes them (tests/test_emsuix.py). The alert's data is read:
    "T" gives the New Item Alert action with the text after the ";", and a length that isn't 0 gives "play a
    sound" with the file. A custom action's data is dropped, and "Delete" (a move to Deleted Items) stays a
    move. None of them crashes."""
    rows = [assistant_rule(1, "r", ("CONTENT", 0x10001, SUBJECT, "alpha"), [action])]
    open_with_assistant_rules(wizard, rows, [(1, {})])
    try:
        out = wizard.export_rules()
        assert wizard.dialog_rule_count() == 1
        assert [e for e in (0x12C, 0x12E, 0x130, 0x136) if struct.pack("<I", e) in out] == elements
        assert all(t in out for t in texts)
    finally:
        wizard.stores = []


PARAMETER_CLASSES = {  # vtable of the object the parameter factory makes → the elements that get it
    0x100702E0: [0x00CB, 0x00CC, 0x012E, 0x013C, 0x01F7, 0x01F8],  # addresses (kinds 1, 2, 0x10)
    0x100711C0: [0x012C, 0x0139],  # folder
    0x10074040: [0x012F],  # reply template
    0x100716A8: [0x00D2, 0x0137, 0x01FE],  # importance
    0x100737C0: [0x00D3, 0x0138, 0x01FF],  # sensitivity
    0x100706D8: [0x00D7, 0x0133, 0x0203],  # category
    0x100743E0: [0x00CD, 0x00CE, 0x00CF, 0x00E5, 0x00E6, 0x01F9, 0x01FA, 0x01FB, 0x0211, 0x0212],  # words
    0x10071F28: [0x0130],  # alert message
    0x10074008: [0x00D0, 0x0131, 0x01FC],  # flag (kinds 0x0C and 0x11)
    0x10071028: [0x0136],  # sound
    0x10071BC0: [0x0064], 0x10070EB8: [0x0190], 0x10070B48: [0x013E], 0x10071670: [0x00DF, 0x020B],
    0x10073C40: [0x00E0, 0x020C], 0x10074210: [0x00E1, 0x020D], 0x100709F8: [0x013F], 0x10074368: [0x00E4, 0x0210],
}


def test_parameter_classes(wizard):
    """The parameter factory (0x100492B6) makes one class for each group of elements, read by its vtable."""
    emu = wizard.emu
    tables = emu.call(0x1003DC79, this=wizard.app)
    found = {}
    for eid in [0x64, 0x190] + list(range(0xC8, 0xF0)) + list(range(0x12C, 0x141)) + list(range(0x1F4, 0x214)):
        definition = emu.call(0x1004A866, eid, this=tables)
        if definition and emu.u32(definition + 0xC):
            found.setdefault(emu.u32(emu.call(0x100492B6, this=definition)), []).append(eid)
    assert found == PARAMETER_CLASSES


SIMPLE_ELEMENTS = [0x00C8, 0x00C9, 0x00CA, 0x00DC, 0x00DE, 0x00E2, 0x00E3, 0x012D, 0x0132, 0x013A, 0x013B, 0x0140,
                   0x01F4, 0x01F5, 0x01F6, 0x0208, 0x020A, 0x020E, 0x020F]


def test_an_element_without_a_parameter_gets_the_plain_string_class(wizard):
    """The elements whose definition has kind 0 (no parameter) get the plain String class from the parameter factory
    (vtable 0x10070710, Reserved and one CString), so that is what Outlook 97 reads when their NumberOfParameters
    isn't zero."""
    emu = wizard.emu
    tables = emu.call(0x1003DC79, this=wizard.app)
    found = {}
    for eid in [0x64, 0x190] + list(range(0xC8, 0xF0)) + list(range(0x12C, 0x141)) + list(range(0x1F4, 0x214)):
        definition = emu.call(0x1004A866, eid, this=tables)
        if definition and not emu.u32(definition + 0xC):
            found.setdefault(emu.u32(emu.call(0x100492B6, this=definition)), []).append(eid)
    assert found == {0x10070710: SIMPLE_ELEMENTS}


HAS_ATTACHMENT_HEAD = struct.pack("<H", 1) + b"\x18attachment\tBuild as I go" + struct.pack("<IIIH", 1, 0, 0, 0)[:-2]
EVENT_ELEMENT = struct.pack("<IIII", 0x0190, 1, 0, 1)
ITEM_TYPE_ELEMENT = struct.pack("<IIII", 0x0064, 1, 0, 1)
DECLARATION = b"\xff\xff\x00\x00\x0c\x00CRuleElement"


def has_attachment_rule(*elements):
    """Outlook97_HasAttachment.rwz's rule with the given elements (identifier and data)."""
    out = HAS_ATTACHMENT_HEAD + struct.pack("<H", len(elements))
    for i, element in enumerate(elements):
        out += (DECLARATION if i == 0 else b"\x01\x80") + element
    return out


@pytest.mark.parametrize("elements", [(ITEM_TYPE_ELEMENT, struct.pack("<II", 0xDE, 0)), (struct.pack("<II", 0xDE, 0),), ()],
                         ids=["no 0x0190", "only 0x00DE", "no elements"])
def test_a_rule_without_its_event_element_loads_and_saves_unchanged(wizard, elements):
    """Outlook 97 doesn't need a rule's 0x0190 ("apply this rule after the message arrives"), or any element: it
    loads such a rule without a message and saves it as it was."""
    data = profile_stream(has_attachment_rule(*elements))
    verdict = wizard.load(data)
    assert verdict.error is None and verdict.messages == []
    assert wizard.save() == data


def test_a_parameter_on_an_element_without_one_is_reserved_and_a_string(wizard):
    """Given a non-zero NumberOfParameters on 0x00DE ("which has an attachment"), Outlook 97 reads Reserved and one
    CString, and saves them back with NumberOfParameters 1 and Reserved 0. A string length past the end is refused."""
    element = struct.pack("<III", 0xDE, 0x100, 7) + b"\x01x"
    saved_element = struct.pack("<III", 0xDE, 1, 0) + b"\x01x"
    verdict = wizard.load(profile_stream(has_attachment_rule(EVENT_ELEMENT, ITEM_TYPE_ELEMENT, element)))
    assert verdict.error is None and verdict.messages == []
    assert wizard.save() == profile_stream(has_attachment_rule(EVENT_ELEMENT, ITEM_TYPE_ELEMENT, saved_element))
    past_the_end = struct.pack("<III", 0xDE, 1, 0) + b"\xff\xff\xff\xff\xff\xff\xff"
    verdict = wizard.load(profile_stream(has_attachment_rule(EVENT_ELEMENT, ITEM_TYPE_ELEMENT, past_the_end)))
    assert verdict.messages == ["There was an error reading your rules:  An attempt was made to access  past its end."]


@pytest.mark.parametrize("schema", [0, 1, 2, 7, 0x7FFE, 0x7FFF, 0x8000, 0x8001, 0xFFFE, 0xFFFF])
def test_only_schema_0_is_read(wizard, schema):
    """MFC's CArchive::ReadClass refuses a CRuleElement class descriptor whose Schema isn't the class's own, 0
    (0x100642D2), with badSchema (7): "contains an incorrect schema."."""
    data = sample("HasAttachment")
    at = data.index(DECLARATION)
    verdict = wizard.load(profile_stream(data[:at + 2] + struct.pack("<H", schema) + data[at + 4:]))
    assert verdict.messages == ([] if schema == 0 else
                                ["There was an error reading your rules:   contains an incorrect schema."])


# ----- the samples of Outlook 97's bugs in the library's repository (spec/OutlookBugs.md) ---------------------
def bug_sample(name):
    from windowsharness import rwzparity

    path = os.path.join(rwzparity.RESOURCES, "Bugs", name)
    if not os.path.exists(path):
        pytest.skip(f"needs the OutlookRulesReader repository's {name}")
    with open(path, "rb") as f:
        return f.read()


def test_a_search_key_past_its_block_is_saved_from_whatever_follows(wizard):
    """OutlookBugs §16: Bug_Outlook97_SearchKeyPastItsBlock.rwz is Outlook97_SentTo.rwz with PR_SEARCH_KEY's offset
    0xF0 in place of 0xC8, in a block of 0xF9 bytes. Outlook 97 loads it with no message, and the save writes the
    offset back as 0xC8 with the key's 0x1B bytes copied from 0xF0, past the block's end."""
    data = profile_stream(bug_sample("Bug_Outlook97_SearchKeyPastItsBlock.rwz"))
    original = profile_stream(sample("SentTo"))
    verdict = wizard.load(data)
    assert verdict.error is None and verdict.messages == []
    saved = wizard.save()
    key = original.index(struct.pack("<I", 0x300B0102))
    block = key - 0x40  # the block starts with the SPropValue array; PR_SEARCH_KEY is its fifth entry
    assert struct.unpack_from("<I", original, block - 4)[0] == 0xF9
    changed = [i for i in range(len(saved)) if saved[i] != original[i]]
    assert len(saved) == len(original) and changed and min(changed) >= block + 0xC8 and max(changed) < block + 0xC8 + 0x1B
    assert saved[block + 0xC8:block + 0xF9 - 0xF0 + 0xC8] == original[block + 0xF0:block + 0xF9]


def test_an_address_property_mapi_refuses_makes_the_save_fail(wizard):
    """OutlookBugs §17: Bug_Outlook97_RecipientTypeUnspecified.rwz is Outlook97_SentTo.rwz with PR_RECIPIENT_TYPE's
    type PT_UNSPECIFIED (0). Outlook 97 loads it with no message, ignoring the failure of ScRelocProps and
    ScDupPropset. The save ignores them again and writes a block size and data it never set: here the size was
    0x10004800, the memory file grew to it, and copying that much from the pointer, an address in the stack, ran off
    the stack's end. Nothing caught the access violation, and the rules file was left as it was."""
    from windowsharness import mapi
    from windowsharness.emu import EmuError
    from windowsharness.ruleswiz import SAVE

    data = profile_stream(bug_sample("Bug_Outlook97_RecipientTypeUnspecified.rwz"))
    verdict = wizard.load(data)
    assert verdict.error is None and verdict.messages == []
    emu = wizard.emu
    emu.files[wizard.rules_path()] = bytearray(data)
    with pytest.raises(EmuError) as failed:
        emu.call(SAVE, mapi.ExchExtCallback(emu, wizard.session).address, 0, emu.alloc(16), this=wizard.app)
    assert failed.value.kind == "exception" and "0xC0000005" in str(failed.value)
    assert ("HeapReAlloc", 0x10004800) in [(c.name, c.args[3]) for c in emu.api_log if c.name == "HeapReAlloc"]
    assert bytes(emu.files[wizard.rules_path()]) == data


def test_an_address_pointing_at_missing_memory_makes_the_save_fail(wizard):
    """OutlookBugs §16 and §17: Bug_Outlook97_AddressPointsNowhere.rwz is Outlook97_From.rwz's own copy with 6 bytes
    of its address block repeated at 199, so one of the entry's strings points at memory that isn't there. MAPI's
    helpers refuse the entry (lstrlenA returns 0 for the string), Outlook 97 ignores that at load and at save, and
    the save faults copying from the pointer it never set."""
    from unicorn import UC_HOOK_CODE
    from unicorn.x86_const import UC_X86_REG_EAX, UC_X86_REG_ESP
    from windowsharness.emu import EmuError

    data = bug_sample("Bug_Outlook97_AddressPointsNowhere.rwz")
    emu = wizard.emu
    dup, results, hooks = emu.module_named("MAPI32.DLL").exports[174], [], []

    def on_return(uc, address, *_):
        results.append(uc.reg_read(UC_X86_REG_EAX))

    def on_dup(uc, *_):
        back = emu.u32(uc.reg_read(UC_X86_REG_ESP))
        hooks.append(uc.hook_add(UC_HOOK_CODE, on_return, begin=back, end=back))

    hooks.append(emu.uc.hook_add(UC_HOOK_CODE, on_dup, begin=dup, end=dup))  # ScDupPropset
    try:
        verdict = wizard.load(data)
        assert verdict.error is None and verdict.messages == []
        assert any(c.name == "lstrlenA" and c.ret == 0 and c.args[0] >= 0x80000000 for c in emu.api_log)
        assert results and results[0] == 0x80070057  # MAPI_E_INVALID_PARAMETER
        with pytest.raises(EmuError) as failed:
            wizard.save()
        assert "0x1006539C" in str(failed.value) and "0xC0000005" in str(failed.value)
    finally:
        for hook in hooks:
            emu.uc.hook_del(hook)


def test_a_stream_cut_inside_a_rule_keeps_the_rule(wizard):
    """OutlookBugs §18: Bug_Outlook97_CutShort.rwz is Outlook97_BodyContains.rwz's own copy cut after 63 bytes,
    inside its rule's header. Outlook 97 loads it with no message, and saves the rule with no elements and RunError,
    ServerRule and the footer made of bytes that aren't in the file."""
    data = bug_sample("Bug_Outlook97_CutShort.rwz")
    assert data == profile_stream(sample("BodyContains"))[:63]
    verdict = wizard.load(data)
    assert verdict.error is None and verdict.messages == []
    saved = wizard.save()
    assert saved[:61] == data[:61] and len(saved) == 91
    # Enabled, then RunError and ServerRule, each half from the file's last two bytes and half from past its end
    assert struct.unpack_from("<IIIH", saved, 57) == (1, 0x000E0000, 0x000E0000, 0)


def test_a_header_four_bytes_short_makes_tens_of_thousands_of_rules(wizard):
    """OutlookBugs §18: Bug_Outlook97_HeaderShifted.rwz is Outlook97_NotifyDelivered.rwz's own copy with 4 bytes of
    its header taken out, so the rule count is read from the rule's name: 0x6C65. Outlook 97 makes all 27,749 rules
    from bytes past the end of the file with no message, and saves them."""
    data = bug_sample("Bug_Outlook97_HeaderShifted.rwz")
    assert data[36:38] == b"el"
    verdict = wizard.load(data)
    assert verdict.error is None and verdict.messages == []
    saved = wizard.save()
    assert struct.unpack_from("<H", saved, 36)[0] == 0x6C65 and len(saved) == 444146


def test_a_string_count_from_past_the_end_reads_almost_a_million_strings():
    """OutlookBugs §18: Bug_Outlook97_CutInAStringList.rwz is Outlook97_FormFieldsNotTested.rwz's own copy cut at 157
    bytes, inside the form names of 0x00DF. The count of names is the file's last byte and three stale bytes of the
    buffer, the start of the version stamp: 0xECD01. Outlook 97 reads 970,497 names, about 1.3 billion instructions,
    then refuses the file with "has a bad format." and keeps no rules. Run uncounted, as the parity fuzzer runs it."""
    from windowsharness.ruleswiz import RulesWizard

    data = bug_sample("Bug_Outlook97_CutInAStringList.rwz")
    wizard = RulesWizard()
    wizard.emu.uncounted_over = 20_000_000
    counts = []
    from unicorn import UC_HOOK_CODE
    from unicorn.x86_const import UC_X86_REG_EAX

    wizard.emu.uc.hook_add(UC_HOOK_CODE, lambda uc, *_: counts.append(uc.reg_read(UC_X86_REG_EAX)),
                           begin=0x100261C8, end=0x100261C8)  # the count, before the names' array is allocated
    verdict = wizard.load(data)
    assert counts == [0xECD01] and data[-1] == 0x01
    assert verdict.messages == ["There was an error reading your rules:   has a bad format."]
    assert struct.unpack_from("<H", wizard.save(), 36)[0] == 0


# ----- the conditions Exchange's Inbox Assistant really makes (tests/test_emsuix.py) ------------------------
PR_SENDER_SEARCH_KEY, PR_SENDER_ENTRYID, PR_SENDER_NAME = 0x0C1D0102, 0x0C190102, 0x0C1A001E
PR_SEARCH_KEY, PR_DISPLAY_NAME, PR_MESSAGE_RECIPIENTS = 0x300B0102, 0x3001001E, 0x0E12000D
PR_MESSAGE_SIZE, PR_MESSAGE_DELIVERY_TIME, PR_MESSAGE_FLAGS = 0x0E080003, 0x0E060040, 0x0E070003
PR_IMPORTANCE, PR_SENSITIVITY = 0x00170003, 0x00360003
LOOSE = 0x50001  # FL_SUBSTRING | FL_IGNORECASE | FL_LOOSE


def person_comment(test, name="Someone", entry_id=b"EID-SOMEONE"):
    """The RES_COMMENT the assistants put around a test of one person."""
    return ("COMMENT", test, [(0x60000003, 1), (0x00010102, entry_id), (0x0001001E, name), (0x39000003, 0)])


def advanced_comment(test, show=2):
    return ("COMMENT", test, [(0x60000003, 2), (0x68010003, show)])


@pytest.mark.parametrize("condition, elements, texts", [
    (person_comment(("PROPERTY", 4, PR_SENDER_SEARCH_KEY, b"SMTP:K\0")), [0xCB], [b"Someone", b"SMTP:K", b"EID-SOMEONE"]),
    (person_comment(("OR", [("PROPERTY", 100, PR_SENDER_ENTRYID, b"EID-TEAM"),  # RELOP_MEMBER_OF_DL
                            ("PROPERTY", 4, PR_SENDER_SEARCH_KEY, b"EX:TEAM\0")]), "Team", b"EID-TEAM"),
     [0xCB], [b"Team", b"EX:TEAM", b"EID-TEAM"]),
    (("OR", [person_comment(("PROPERTY", 4, PR_SENDER_SEARCH_KEY, b"K1\0")),
             person_comment(("PROPERTY", 4, PR_SENDER_SEARCH_KEY, b"K2\0"), "Boss")]), [0xCB], [b"Someone", b"Boss"]),
    (("SUBRESTRICTION", PR_MESSAGE_RECIPIENTS, person_comment(("PROPERTY", 4, PR_SEARCH_KEY, b"SMTP:K\0"))),
     [0xCC], [b"Someone", b"SMTP:K", b"EID-SOMEONE"]),
    (("SUBRESTRICTION", PR_MESSAGE_RECIPIENTS, ("CONTENT", LOOSE, PR_DISPLAY_NAME, "Someone")), [0xCC], [b"Someone"]),
    (("PROPERTY", 5, CC_ME, 0), [0xE2], []),
    (("OR", [("PROPERTY", 5, CC_ME, 0), ("PROPERTY", 5, TO_ME, 0)]), [0xE3], []),
    (advanced_comment(("AND", [("PROPERTY", 3, PR_MESSAGE_SIZE, 4 * 1024 + 1), ("PROPERTY", 1, PR_MESSAGE_SIZE, 10 * 1024)])),
     [0xE0], [struct.pack("<II", 5, 10)]),
    (advanced_comment(("BITMASK", 1, PR_MESSAGE_FLAGS, 0x10)), [0xDE], []),
    (advanced_comment(("PROPERTY", 4, PR_IMPORTANCE, 2)), [0xD2], []),
    (advanced_comment(("PROPERTY", 4, PR_SENSITIVITY, 3)), [0xD3], []),
    (advanced_comment(("AND", [("PROPERTY", 3, PR_MESSAGE_DELIVERY_TIME, 125000000000000000),
                               ("PROPERTY", 0, PR_MESSAGE_DELIVERY_TIME, 125100000000000000)])), [0xE1], []),
    # Several words in one box: the OR is dropped without a word, and the rule converts without it
    (("OR", [("CONTENT", LOOSE, SUBJECT, "hello"), ("CONTENT", LOOSE, SUBJECT, " world")]), [], []),
    (("AND", [("OR", [("CONTENT", LOOSE, BODY, "a"), ("CONTENT", LOOSE, BODY, "b")]), ("PROPERTY", 5, TO_ME, 0)]),
     [0xC8], []),
])
def test_conversion_of_inbox_assistant_conditions(wizard, condition, elements, texts):
    """Outlook 97 converting the conditions as the Inbox Assistant writes them. A person's RES_COMMENT gives the
    address: its display name (also written as PR_ADDRTYPE), entry ID and display type, with the test's search key."""
    rows = [assistant_rule(1, "r", condition, [MOVE_TO_X])]
    store = open_with_assistant_rules(wizard, rows, [(1, {})])
    try:
        out = wizard.export_rules()
        assert wizard.dialog_rule_count() == 1 and store.server_rules[0][STATE] == 0
        assert [e for e in element_ids(out) if 0xC8 <= e < 0x12C] == elements
        assert all(t in out for t in texts)
    finally:
        wizard.stores = []


def test_conversion_of_inbox_assistant_forms(wizard):
    """The Advanced dialog's forms test the message class: the rule isn't converted, and is still turned off."""
    forms = ("COMMENT", ("OR", [("CONTENT", 0x40002, CLASS, "IPM.Note.A")]), [(0x60000003, 3), (0x0001001E, "A")])
    store = open_with_assistant_rules(wizard, [assistant_rule(1, "r", advanced_comment(forms, 0), [MOVE_TO_X])], [(1, {})])
    try:
        assert wizard.dialog_rule_count() == 0 and store.server_rules[0][STATE] == 0
    finally:
        wizard.stores = []


# Form properties as the Advanced dialog writes them (tags without 0x8001, which element_ids would misread)
FP_TEXT, FP_NUMBER, FP_YES_NO, FP_DECIMAL, FP_DATE = 0x8501001E, 0x85020003, 0x8503000B, 0x85040005, 0x85050040


def form_properties(test, more=False):
    return advanced_comment(("COMMENT", test, [(0x60000003, 4), (0x6001000B, int(more))]))


def has_property(tag, test):
    return ("AND", [("EXIST", tag), test])


TEXT_TEST = has_property(FP_TEXT, ("CONTENT", 0x50001, FP_TEXT, "Smith"))
TWO_TEXTS = has_property(FP_TEXT, ("OR", [("CONTENT", 0x50001, FP_TEXT, "Smith"), ("CONTENT", 0x50001, FP_TEXT, " Jones")]))


@pytest.mark.parametrize("condition, elements", [
    # One value: refused ("its type is not supported")
    (form_properties(TEXT_TEST), None),
    (form_properties(has_property(FP_NUMBER, ("PROPERTY", 4, FP_NUMBER, 12))), None),
    (form_properties(has_property(FP_NUMBER, ("PROPERTY", 0, FP_NUMBER, 12))), None),
    (form_properties(has_property(FP_YES_NO, ("PROPERTY", 5, FP_YES_NO, 0))), None),
    (form_properties(has_property(FP_DATE, ("PROPERTY", 3, FP_DATE, 125028576000000000))), None),
    (form_properties(has_property(FP_DECIMAL, ("COMMENT", ("PROPERTY", 0, FP_DECIMAL, 1.5),
                                               [(FP_DECIMAL, 1.5), (0x68030003, 0)]))), None),
    (form_properties(("AND", [TEXT_TEST, has_property(FP_NUMBER, ("PROPERTY", 4, FP_NUMBER, 3))]), True), None),
    (("CONTENT", 0x50001, FP_TEXT, "Smith"), None),  # without the comment or RES_EXIST, the same
    # Several values (a RES_OR of tests of the property): the whole test is dropped, and RES_EXIST with it
    (form_properties(TWO_TEXTS), []),
    (form_properties(has_property(FP_NUMBER, ("OR", [("PROPERTY", 4, FP_NUMBER, 10), ("PROPERTY", 4, FP_NUMBER, 30)]))),
     []),
    (form_properties(has_property(FP_TEXT, ("OR", [("CONTENT", 0, FP_TEXT, "Red"), ("CONTENT", 0, FP_TEXT, " Green")]))),
     []),
    (("AND", [form_properties(TWO_TEXTS), ("CONTENT", 0x50001, 0x0037001E, "hi")]), [0xCD]),  # PR_SUBJECT
    (("EXIST", FP_TEXT), []),  # RES_EXIST alone is dropped
])
def test_conversion_of_inbox_assistant_form_properties(wizard, condition, elements):
    """Outlook 97 converting the Advanced dialog's form properties. A test of one value is refused; a property with
    several values is dropped without a message, so with nothing else the rule is converted with no condition."""
    messages = len(wizard.emu.messages)
    store = open_with_assistant_rules(wizard, [assistant_rule(1, "r", condition, [MOVE_TO_X])], [(1, {})])
    try:
        assert store.server_rules[0][STATE] == 0
        if elements is None:
            assert wizard.dialog_rule_count() == 0
            assert wizard.emu.messages[messages:] in (
                [], ["Inbox Assistant rule #1 failed to import; its type is not supported."])
        else:
            assert wizard.dialog_rule_count() == 1 and wizard.emu.messages[messages:] == []
            assert [e for e in element_ids(wizard.export_rules()) if 0xC8 <= e < 0x12C] == elements
    finally:
        wizard.stores = []


@pytest.mark.parametrize("condition", [
    advanced_comment(("BITMASK", 0, PR_MESSAGE_FLAGS, 0x1)),  # "Only unread items": BMR_EQZ MSGFLAG_READ
    ("BITMASK", 1, PR_MESSAGE_FLAGS, 0x1),
    ("NOT", ("BITMASK", 0, PR_MESSAGE_FLAGS, 0x1)),
])
def test_conversion_crashes_on_unread(wizard, condition):
    """A RES_BITMASK whose mask hasn't MSGFLAG_HASATTACH becomes 0x00DD (0x0209 inside RES_NOT), which Outlook 97's
    table doesn't have: adding it reads the definition through a null pointer, as for 0x013D."""
    from windowsharness.emu import EmuError

    rows = [assistant_rule(1, "r", condition, [MOVE_TO_X])]
    try:
        with pytest.raises(EmuError, match="0x1003B7CB"):
            open_with_assistant_rules(wizard, rows, [(1, {})])
    finally:
        wizard.stores = []


@pytest.mark.parametrize("element", [0xCB, 0xCC])
def test_people_picked_in_the_address_book_are_uploaded_and_read_back_whole(wizard, element):
    """"from" or "sent to" with an address picked in the Address dialog, and "delete it": the address book opens the
    entry, so the server form is the person's RES_COMMENT around a test of the search key, and the rule read back
    from the server has the whole address again (display name, address and search key)."""
    emu = wizard.emu

    def script(rule):
        emu.state["address_book"] = [person("Bob Example", "bob@example.com")]
        return make(rule, [element], [0x12D], values=[(1, None)]) and rule.finish()

    try:
        mailbox = server_has(wizard, script)
        condition = mailbox.server_rules[0][0x667900FD]
        data = read_back(wizard, mailbox)
    finally:
        wizard.stores = []
    comment = condition if element == 0xCB else condition[2]
    assert comment[0] == "COMMENT" and comment[1][3] == b"SMTP:BOB@EXAMPLE.COM"
    assert element_ids(data) == [0x190, 0x64, element, 0x12C]
    assert b"bob@example.com" in data and b"SMTP:BOB@EXAMPLE.COM" in data


MUIDEMSAB = bytes.fromhex("dca740c8c042101ab4b908002b2fe182")  # Exchange's directory


def exchange_entry(name, dn, dist_list):
    """An Exchange directory entry: entry ID flags 0, MUIDEMSAB, version 1, type (0 mail user, 1 distribution list)
    and the X.500 name; address type EX; PR_DISPLAY_TYPE DT_DISTLIST (1) or DT_MAILUSER (0)."""
    entry_id = b"\0\0\0\0" + MUIDEMSAB + struct.pack("<II", 1, int(dist_list)) + dn.encode() + b"\0"
    return {0x3001001E: name, 0x3002001E: "EX", 0x3003001E: dn, 0x0FFF0102: entry_id,
            0x300B0102: b"EX:" + dn.upper().encode() + b"\0", 0x0FFE0003: 8 if dist_list else 6,
            0x39000003: int(dist_list)}


@pytest.mark.parametrize("element", [0xCB, 0xCC])
@pytest.mark.parametrize("dist_list", [False, True])
def test_exchange_people_server_form(wizard, element, dist_list):
    """"from" or "sent to" with an Exchange mail user or distribution list picked in the Address dialog, and
    "delete it": the server form, and the rule read back from the server."""
    emu = wizard.emu
    entry = exchange_entry("Team" if dist_list else "Carol", "/O=ORG/OU=SITE/CN=RECIPIENTS/CN=TEAM", dist_list)

    def script(rule):
        emu.state["address_book"] = [dict(entry)]
        return make(rule, [element], [0x12D], values=[(1, None)]) and rule.finish()

    try:
        mailbox = server_has(wizard, script)
        condition = mailbox.server_rules[0][0x667900FD]
        data = read_back(wizard, mailbox)
    finally:
        wizard.stores = []
    entry_id, key = entry[0x0FFF0102], entry[0x300B0102]
    person = ("PROPERTY", 4, 0x0C1D0102 if element == 0xCB else 0x300B0102, key)
    if element == 0xCB and dist_list:  # mail from any member of the list matches too
        person = ("OR", [("PROPERTY", 100, 0x0C190102, entry_id), person])  # PR_SENDER_ENTRYID RELOP_MEMBER_OF_DL
    comment = ("COMMENT", person, [(0x60000003, 1), (0x00010102, entry_id), (0x0001001E, entry[0x3001001E]),
                                   (0x39000003, int(dist_list))])
    assert condition == (comment if element == 0xCB else ("SUBRESTRICTION", 0x0E12000D, comment))
    assert element_ids(data) == [0x190, 0x64, element, 0x12C] and entry_id in data and key in data


@pytest.mark.parametrize("element", [0xCB, 0xCC])
def test_people_the_address_book_cannot_open_are_uploaded_by_name(wizard, element):
    """An address the address book can't open (here, one picked in the Address dialog that is gone from the address
    book before the rule is uploaded): the server form tests the display name, and read back, the rule has only the
    display name."""
    emu = wizard.emu
    gone = person("Dora Example", "dora@example.com")

    def script(rule):
        emu.state["address_book"] = [dict(gone)]
        made = make(rule, [element], [0x12D], values=[(1, None)])
        emu.state["address_book"] = []
        return made and rule.finish()

    try:
        mailbox = server_has(wizard, script)
        condition = mailbox.server_rules[0][0x667900FD]
        data = read_back(wizard, mailbox)
    finally:
        wizard.stores = []
    name = 0x0C1A001E if element == 0xCB else 0x3001001E  # PR_SENDER_NAME, or a recipient's PR_DISPLAY_NAME
    test = ("CONTENT", 0x50001, name, "Dora Example")
    assert condition == (test if element == 0xCB else ("SUBRESTRICTION", 0x0E12000D, test))
    assert element_ids(data) == [0x190, 0x64, element, 0x12C]
    assert b"Dora Example" in data and b"dora@example.com" not in data and gone[0x0FFF0102] not in data


@pytest.mark.parametrize("element", [0xCD, 0xCE, 0xCF])
def test_word_conditions_read_back(wizard, element):
    """Words in the subject, the body, or either, and "delete it", made in the window, uploaded and read back."""
    from windowsharness.ruleswiz import set_text

    emu = wizard.emu

    def script(rule):
        return make(rule, [element], [0x12D], values=[(1, lambda h: set_text(emu, h, 2701, "Spam"))]) \
            and rule.finish()

    try:
        mailbox = server_has(wizard, script)
        condition = mailbox.server_rules[0][0x667900FD]
        data = read_back(wizard, mailbox)
    finally:
        wizard.stores = []
    subject, body = ("CONTENT", 0x10001, 0x0037001E, "Spam"), ("CONTENT", 0x10001, 0x1000001E, "Spam")
    assert condition == {0xCD: subject, 0xCE: body, 0xCF: ("OR", [subject, body])}[element]
    assert element_ids(data) == [0x190, 0x64, element, 0x12C] and b"\x05Spam\t\x01" in data


@pytest.mark.parametrize("element, prompt", [
    (0xCD, "Specify a word or phrase to search for in the subject:"),
    (0xCE, "Specify word or phrase to search for in the body:"),
    (0xCF, "Specify word or phrase to search for in the subject or body:"),
    (0xE5, "Specify a word or phrase to search for in the recipient's address:"),
    (0xE6, "Specify a word or phrase to search for in the sender's address:")])
def test_search_text_prompts(wizard, element, prompt):
    from windowsharness.ruleswiz import set_text
    from windowsharness.user32 import windows

    emu, seen = wizard.emu, {}

    def fill(h):
        ws = windows(emu)
        seen["title"] = ws[h].text
        seen["prompt"] = [ws[c].text for c in ws[h].children if c in ws and ws[c].cls.name == "STATIC"]
        set_text(emu, h, 2701, "Spam")

    finished, _, data = new_rule(wizard, lambda rule: make(rule, [element], [0x12D], values=[(1, fill)])
                                 and rule.finish())
    assert finished and seen == {"title": b"Search Text", "prompt": [prompt.encode("cp1252")]} and b"Spam" in data


@pytest.mark.parametrize("which, text", [("status", b"\x03Any"), ("both", b"\x09Follow up"), ("text", b"\x09Follow up")])
def test_conversion_of_a_flag_test(wizard, which, text):
    """The Inbox Assistant writes no flag test, but a rule with one converts to 0x00D0: PR_FLAG_STATUS 2 alone gives
    "Any"; the flag text (PidLidFlagRequest), alone or with it, gives that text. Either way, one element."""
    status = ("PROPERTY", 4, 0x10900003, 2)
    request = ("PROPERTY", 4, named(wizard, 0x8530, 0x001E), "Follow up")
    condition = {"status": status, "text": request, "both": ("AND", [status, request])}[which]
    store = open_with_assistant_rules(wizard, [assistant_rule(1, "r", condition, [MOVE_TO_X])], [(1, {})])
    try:
        out = wizard.export_rules()
        assert wizard.dialog_rule_count() == 1 and store.server_rules[0][STATE] == 0
        assert element_ids(out) == [0x190, 0x64, 0xD0, 0x12C]
        assert struct.pack("<II", 0, 0) + text + struct.pack("<I", 1) in out  # Reserved, Days, the text, IsCondition
    finally:
        wizard.stores = []


EVALUATOR_SWITCH = 0x100122CF  # where the rule evaluator switches on the element's ID (in EAX)


@pytest.mark.parametrize("loaded, evaluated, matched", [
    (0xCC, 0xCC, [True, True, False]), (0xCC, 0xDA, [False, True, False]), (0xCC, 0xDB, [True, True, False]),
    (0x1F8, 0x1F8, [False, False, True]), (0x1F8, 0x206, [True, False, True]), (0x1F8, 0x207, [False, False, True])])
def test_the_evaluator_s_address_tests_outside_the_table(wizard, loaded, evaluated, matched):
    """0x00DA, 0x00DB and their exceptions 0x0206, 0x0207 aren't in the definition table, so no file with them
    loads. Their tests run on "sent to" (0x00CC) or "except if sent to" (0x01F8), loaded with the sample's address
    list, with the ID changed as the evaluator switches on it: 0x00DA matches the address only as a Cc recipient
    (PR_RECIPIENT_TYPE 2); 0x00DB as To or Cc, as "sent to" does; never Bcc. `matched` is whether the message was
    copied, for PR_RECIPIENT_TYPE 1, 2 and 3."""
    from unicorn import UC_HOOK_CODE
    from unicorn.x86_const import UC_X86_REG_EAX

    def swap(uc, address, size, user):
        if uc.reg_read(UC_X86_REG_EAX) == loaded:
            uc.reg_write(UC_X86_REG_EAX, evaluated)

    hook = wizard.emu.uc.hook_add(UC_HOOK_CODE, swap, begin=EVALUATOR_SWITCH, end=EVALUATOR_SWITCH)
    try:
        g0 = read(next(s for s in SAMPLES if s.endswith("Outlook97_SentTo.rwz")))
        start = g0.find(b"SMTP:")
        key = g0[start:g0.index(b"\x00", start) + 1]
        at = g0.find(struct.pack("<I", 0xCC))
        g0 = g0[:at] + struct.pack("<I", loaded) + g0[at + 4:]
        assert [matches(wizard, "SentTo", {}, [{0x300B0102: key, 0x3002001E: "SMTP", 0x0C150003: kind}], g0=g0)
                for kind in (1, 2, 3)] == matched
    finally:
        wizard.emu.uc.hook_del(hook)
