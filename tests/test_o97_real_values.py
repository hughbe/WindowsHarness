"""Outlook 97's Rules Wizard inside Outlook 97 on Windows Messaging's own MAPI (MAPI32, MSPST32, CONTAB32) and the
CD's Exchange client (EMSMDB32, EMSABP32): the values a rule takes from MAPI. The folders of "move" and "copy"
rules, checked when the window shows them and after Import Rules; the address book's recipients; the forms
registry's forms and their fields. Each was run before on the Python MAPI stand-ins (test_ruleswiz.py); these are
the same claims on the real DLLs."""

import os
import struct

import pytest

from windowsharness import binary

pytestmark = pytest.mark.skipif(
    not os.path.exists(os.path.join(binary.CACHE_DIR, "MAPI32.DLL")) and not os.path.exists(binary.OUTLOOK97_ISO),
    reason="needs the Outlook 97 CD image (OUTLOOK97_ISO)")

ESC, TAB, ENTER, ALT, SPACE, HOME, DOWN, CTRL, END, RIGHT = 0x1B, 0x09, 0x0D, 0x12, 0x20, 0x24, 0x28, 0x11, 0x23, 0x27
PR_ENTRYID, PR_STORE_ENTRYID = 0x0FFF0102, 0x0FFB0102
RULES = "C:\\WINDOWS\\OUTLOOK.RWZ"
MOVE = 0x012C


# ----- G0 streams -------------------------------------------------------------------------------------------------

def _renamed(body: bytes, name: str) -> bytes:
    """A rule body (as one_rule gives it) with another name: the name is the body's first MFC string."""
    return bytes([len(name)]) + name.encode() + body[1 + body[0]:]


def _with_folder(body: bytes, folder: bytes, store: bytes, name: str) -> bytes:
    """A rule body whose "move it to" folder is `folder` in `store`, with FolderName `name`."""
    p = body.find(struct.pack("<III", MOVE, 1, 0)) + 12
    end = p + 4 + struct.unpack_from("<I", body, p)[0]
    end += 4 + struct.unpack_from("<I", body, end)[0]
    end += 1 + body[end]
    value = struct.pack("<I", len(folder)) + folder + struct.pack("<I", len(store)) + store
    return body[:p] + value + bytes([len(name)]) + name.encode() + body[end:]


def _rule(g0: bytes, name: str):
    """(Enabled, RunError, (folder, store, FolderName)) of the rule named `name` in a G0 stream (its name, alone or
    followed by a tab and the template's name)."""
    import re

    at = next(m.end() for m in re.finditer(re.escape(name.encode()) + rb"(\t[^\x00]*?)?(?=[\x00\x01])", g0)
              if g0[m.start() - 1] == m.end() - m.start())
    enabled, run_error = struct.unpack_from("<II", g0, at)
    p = g0.index(struct.pack("<III", MOVE, 1, 0), at) + 12
    n = struct.unpack_from("<I", g0, p)[0]
    folder, p = g0[p + 4:p + 4 + n], p + 4 + n
    n = struct.unpack_from("<I", g0, p)[0]
    store, p = g0[p + 4:p + 4 + n], p + 4 + n
    return enabled, run_error, (folder, store, g0[p + 1:p + 1 + g0[p]].decode("cp1252"))


def _set_paths(*paths):
    """A step: the next file dialogs are answered with `paths` (comdlg32's stand-in types each in turn)."""
    def step(emu):
        emu.state["file_dialog_paths"] = list(paths)
    return step


def _rules_section(emu, profile="Outlook"):
    """Make the rules' profile section, as Outlook makes it the first time it saves rules: without it Outlook 97
    doesn't read OUTLOOK.RWZ (test_realmapi.py)."""
    from windowsharness import realmapi as rm
    from test_realmapi import MAPI_MODIFY, RULES_SECTION

    rm.initialize(emu)
    session = rm.logon(emu, profile)
    out = emu.alloc(4)
    rm.check("OpenProfileSection", rm.vcall(emu, session, 7, emu.alloc_bytes(RULES_SECTION), 0, MAPI_MODIFY, out))
    rm.vcall(emu, emu.u32(out), 2)
    rm.logoff(emu, session)
    rm.uninitialize(emu)


OPTIONS, IMPORT, EXPORT = (ALT, ord("O")), (ALT, ord("I")), (ALT, ord("E"))


# ----- folders on MSPST32 ----------------------------------------------------------------------------------------

@pytest.mark.timeout(900)
def test_the_window_checks_each_folder_against_the_personal_folders_file_and_import_rules_too():
    """Outlook 97 with Internet Mail and its Personal Folders file, whose IPM subtree has Projects. The rules file has
    three "move it to" rules, each with a FolderName that isn't the folder's: Projects, the top of the store's
    folders (the IPM subtree), and a folder entry ID of the same store that names no folder. The window opens,
    Options, Import Rules brings in Outlook97_MoveToFolder.rwz, whose folder is the root of another Personal Folders
    file, and Export Rules writes them all. Projects keeps its entry IDs with its own name; the top gets the store's
    name, "Personal Folders"; both stay turned on. The missing folder and the imported one have both entry IDs and
    FolderName emptied, Enabled 0 and RunError 1."""
    from windowsharness import outlook97, realmapi as rm
    from test_realmapi import _with_internet_mail
    from windowsharness.ruleswiz import profile_stream
    from test_ruleswiz import one_rule, rule_set, sample

    emu, server = _with_internet_mail()
    rm.initialize(emu)
    session = rm.logon(emu, "Outlook")
    store = rm.default_store(emu, session)
    top = rm.ipm_subtree(emu, store)
    projects = rm.create_folder(emu, top, "Projects")
    store_eid = rm.get_prop(emu, projects, PR_STORE_ENTRYID)
    projects_eid, top_eid = rm.get_prop(emu, projects, PR_ENTRYID), rm.get_prop(emu, top, PR_ENTRYID)
    rm.logoff(emu, session)
    rm.uninitialize(emu)
    missing_eid = projects_eid[:-4] + struct.pack("<I", struct.unpack_from("<I", projects_eid, len(projects_eid) - 4)[0] + 0x1000)
    move = one_rule("MoveToFolder")
    emu.files[RULES] = bytearray(profile_stream(rule_set(
        _with_folder(_renamed(move, "kept"), projects_eid, store_eid, "Old name"),
        _with_folder(_renamed(move, "top"), top_eid, store_eid, "Old top"),
        _with_folder(_renamed(move, "gone"), missing_eid, store_eid, "Gone"))))
    _rules_section(emu)
    imported = sample("MoveToFolder")
    emu.files["C:\\IMPORT.RWZ"] = bytearray(imported)
    steps = outlook97.drive(emu, [ALT, ord("T"), ord("Z"), OPTIONS, _set_paths("C:\\IMPORT.RWZ"), IMPORT,
                                  _set_paths("C:\\EXPORT.RWZ"), EXPORT, ENTER, ESC])
    assert outlook97.start(emu).kind == "idle" and not steps and emu.messages == []
    out = bytes(emu.files["C:\\EXPORT.RWZ"])
    assert _rule(out, "kept") == (1, 0, (projects_eid, store_eid, "Projects"))
    assert _rule(out, "top") == (1, 0, (top_eid, store_eid, "Personal Folders"))
    assert _rule(out, "gone") == (0, 1, (b"", b"", ""))
    name = imported[3:3 + imported[2]].decode("cp1252")
    assert _rule(imported, name)[:2] == (1, 0) and b"outlook.pst" in imported
    assert _rule(out, name) == (0, 1, (b"", b"", ""))


# ----- folders on Exchange: a public folder the user can't change ------------------------------------------------

# The Office Assistant shows the message's line break as a space
NOT_SET = ("A value in the Rule Description box has not been set. To set a value, click underlined words at the "
           "bottom of the Rules Wizard.")
EVERY_MESSAGE = "This rule will be applied to every message you receive. Is this correct?"
# Build as I go; Next to the actions; tick "move it to"; Tab and Enter open the folder chooser; in it, the last top
# item (Public Folders), open it, All Public Folders, open it, Projects, Enter.
TO_PROJECTS = [ALT, ord("T"), ord("Z"), (ALT, ord("N")), (ALT, ord("T")), HOME, DOWN, (ALT, ord("N")), (ALT, ord("N")),
               HOME, SPACE, TAB, ENTER, END, RIGHT, DOWN, DOWN, RIGHT, DOWN, ENTER]
READER = 0x401  # PidTagMemberRights ReadAny | FolderVisible (MS-OXCPERM 2.2.7): no FolderOwner


@pytest.mark.timeout(900)
def test_the_folder_chooser_refuses_a_public_folder_the_user_can_only_read():
    """Kim may read Projects but isn't its owner, so the server's PidTagAccess for it has Read and not Modify.
    (Next from the conditions page, with none ticked, asks about a rule for every message.) Chosen in the folder
    chooser, Outlook 97 refuses it ("You don't have appropriate permissions for this folder."),
    the value stays unset, and Next says so."""
    from test_exchange import _public

    _public(READER, TO_PROJECTS + [(ALT, ord("N")), ESC, ESC], rules_wizard=True,
            messages=[EVERY_MESSAGE, "You don't have appropriate permissions for this folder.", NOT_SET])


@pytest.mark.timeout(900)
def test_the_window_empties_a_public_folder_the_user_can_no_longer_change():
    """A rule moving every message to Projects, made while Kim owns it, and saved. Kim's rights then become
    ReadAny and FolderVisible. The window, opened again, empties the folder of the rule, turns it off and sets
    RunError, as Export Rules shows."""
    from test_exchange import _public

    holder = []

    def demote(emu):
        holder[0].permissions["kim"] = READER

    def exported(emu):
        holder.append(bytes(emu.files["C:\\EXPORT.RWZ"]))

    _public(0x7FB, TO_PROJECTS + [(ALT, ord("N")), (ALT, ord("N")), ENTER, ENTER, demote, ALT, ord("T"), ord("Z"),
                                  OPTIONS, _set_paths("C:\\EXPORT.RWZ"), EXPORT, ENTER, ESC, exported],
            rules_wizard=True, messages=[EVERY_MESSAGE], folder=holder)
    assert _rule(holder[1], "Projects") == (0, 1, (b"", b"", ""))


# ----- the address book on real MAPI -----------------------------------------------------------------------------

def _click_last_value():
    """A step: click the middle of the last line of the current page's rule description (outlook97.click_value's
    way)."""
    from windowsharness import outlook97, user32

    def step(emu):
        description = outlook97._page_control(emu, outlook97.DESCRIPTION)
        data = user32.send(emu, description, 0x0199, user32.send(emu, description, 0x018B, 0, 0) - 1)
        left, top, right, bottom = struct.unpack("<4i", emu.read(data + 0x2C, 16))
        user32.click(emu, description, (left + right) // 2, (top + bottom) // 2)
    return step


def _address_dialog(seen, key):
    """A step: the address book dialog's title, its box's button and label, and the text of its box of names (a
    recipient in it is an object, which reads as one space)."""
    from windowsharness import user32

    def step(emu):
        ws = user32.windows(emu)
        dialog = ws[user32.GetActiveWindow(emu)]
        by_id = {ws[c].menu: c for c in dialog.children}
        seen[key] = (dialog.text, ws[by_id[109]].text, ws[by_id[132]].text, user32.window_text(emu, by_id[113]))
    return step


RECEIVED = [(ALT, ord("N")), (ALT, ord("T")), HOME, DOWN]  # New, "Build as I go"
SENT = RECEIVED + [(ALT, ord("S"))]  # and "When I send a message"


@pytest.mark.timeout(900)
@pytest.mark.parametrize("element, start, pages, button, label", [
    (0x00CC, RECEIVED, 1, b"T&o ->", b"Specify the address sent to:"),
    (0x012E, RECEIVED, 2, b"T&o ->", b"Specify whom to forward messages to:"),
    (0x013C, SENT, 2, b"T&o ->", b"Specify the addresses to be Cc'ed:"),
    (0x01F7, RECEIVED, 3, b"&From ->", b"Specify the address of the sender:"),
], ids=["sent to", "forward it to", "Cc the message to", "except if from"])
def test_each_people_value_opens_mapi_s_address_book_with_one_box(element, start, pages, button, label):
    """With the Outlook Address Book in the profile and Bob Example in Contacts, the element's value opens MAPI's
    own address book, "Rule Address", with one box: "To" for "sent to", "forward it to" and "Cc the message to",
    "From" for "except if from". "Bob" typed, the box's button and OK; the value clicked again opens the dialog with
    Bob in the box."""
    from windowsharness import outlook97, realmapi as rm
    from test_realmapi import _click, _typed, _with_internet_mail

    emu, server = _with_internet_mail()
    rm.initialize(emu)
    rm.add_service(emu, "Outlook", "CONTAB", "Outlook Address Book", {})
    rm.uninitialize(emu)
    seen = {}

    def contact(emu):
        store = rm.default_store(emu, rm.shared_session(emu))
        rm.create_contact(emu, rm.folders_by_name(emu, store)["Contacts"], "Bob Example", "bob@example.com")

    steps = outlook97.drive(emu, [contact, ALT, ord("T"), ord("Z"), *start, *[(ALT, ord("N"))] * pages,
                                  outlook97.tick(element), _click_last_value(),
                                  _address_dialog(seen, "first"), _typed("Bob"), _click(109), _click(100),
                                  _click_last_value(), _address_dialog(seen, "again"), ESC, ESC, ESC])
    stopped = outlook97.start(emu)
    assert stopped.kind == "idle" and not steps, (stopped, len(steps), emu.messages)
    title, shown_button, shown_label, names = seen["first"]
    assert (title, shown_button, names) == (b"Rule Address", button, b"")
    assert shown_label == label
    assert seen["again"][3] == b" "  # Bob, as the address book's object


def _address_list(data: bytes, element: int):
    """The first address list of `element` in a rules file: (count, [(tag, value)] of its first recipient). A value
    is an integer, or for a string or binary the bytes the block holds (offsets made absolute, as Outlook 97 wrote
    them with ScRelocProps)."""
    at = data.index(b"\x01\x80" + struct.pack("<H", element)) + 2 + 4 + 4 + 4
    count, _, values, size = struct.unpack_from("<IIII", data, at)
    block = data[at + 16:at + 16 + size]
    found = []
    for k in range(values):
        tag, _, a, b = struct.unpack_from("<IIII", block, 16 * k)
        kind = tag & 0xFFFF
        if kind == 0x0102:
            found.append((tag, block[b:b + a]))
        elif kind == 0x001E:
            found.append((tag, block[a:block.index(b"\0", a)]))
        else:
            found.append((tag, a))
    return count, found


@pytest.mark.timeout(900)
def test_a_person_picked_in_the_global_address_list_is_kept_as_emsabp32_gives_it():
    """On the CD's Exchange client, "from" with Lee Park picked in the address book (Exchange's Global Address List,
    EMSABP32): the rule keeps Lee as the address book gives the entry, seven properties in this order:
    PR_RECIPIENT_TYPE (MAPI_TO), PR_DISPLAY_NAME, PR_ENTRYID (EMSABP32's permanent entry ID, with Lee's DN),
    PR_ADDRTYPE "EX", PR_SEARCH_KEY "EX:" and the DN in capitals, PR_OBJECT_TYPE (MAPI_MAILUSER) and
    PR_DISPLAY_TYPE (DT_MAILUSER). There is no PR_EMAIL_ADDRESS. The rule is named after Lee."""
    from windowsharness import outlook97
    from test_exchange import _exchange
    from test_realmapi import _typed

    emu, server = _exchange(others=[("lee", "Lee Park", "lee@example.com")])
    steps = outlook97.drive(emu, [ALT, ord("T"), ord("Z"), *RECEIVED, (ALT, ord("N")), outlook97.tick(0xCB),
                                  _click_last_value(), _typed("Lee"), (ALT, ord("F")), ENTER,
                                  (ALT, ord("N")), outlook97.tick(0x12D), (ALT, ord("N")), (ALT, ord("N")), ENTER,
                                  ENTER])
    assert outlook97.start(emu).kind == "idle" and not steps
    data = bytes(emu.files[RULES])
    count, props = _address_list(data, 0xCB)
    assert emu.messages == [] and b"\x16Lee Park\tBuild as I go" in data and count == 1
    dn = b"/o=Example/ou=Site/cn=Recipients/cn=lee\0"
    assert [tag for tag, _ in props] == [0x0C150003, 0x3001001E, 0x0FFF0102, 0x3002001E, 0x300B0102, 0x0FFE0003,
                                         0x39000003]
    values = dict(props)
    assert (values[0x0C150003], values[0x3001001E], values[0x3002001E]) == (1, b"Lee Park", b"EX")  # MAPI_TO
    assert values[0x0FFF0102][4:20] == bytes.fromhex("dca740c8c042101ab4b908002b2fe182") and values[0x0FFF0102].endswith(dn)
    assert values[0x300B0102] == b"EX:" + dn.upper()
    assert (values[0x0FFE0003], values[0x39000003]) == (6, 0)  # MAPI_MAILUSER, DT_MAILUSER


# ----- forms' fields from the forms registry ------------------------------------------------------------------------

KINDS = (0x2, 0x3, 0x4, 0x5, 0x6, 0x7, 0xB, 0x14, 0x1E, 0x1F, 0x40, 0x48, 0x102, 0x1003, 0x101E)


def _types_form(emu):
    """Install "Zeta Types" (IPM.Note.Types), a form with one field of each type in KINDS, named T and the type in
    hexadecimal, each a named property in PS_PUBLIC_STRINGS, as Vacation Request's Days is (test_realmapi.py)."""
    from windowsharness import outlook97, realmapi as rm
    from test_realmapi import VACATION_CFG

    properties = "".join(f"Property{n + 1}=T{k:04X}\r\n" for n, k in enumerate(KINDS))
    blocks = "".join(f"[Property.T{k:04X}]\r\nType={k}\r\nNmidPropset={{00020329-0000-0000-C000-000000000046}}\r\n"
                     f"NmidString=T{k:04X}\r\nDisplayName=T{k:04X}\r\nSpecialType=0\r\n\r\n" for k in KINDS)
    cfg = (VACATION_CFG.replace(b"IPM.Note.Vacation", b"IPM.Note.Types").replace(b"Vacation Request", b"Zeta Types")
           .replace(b"Property1=Days\r\n", properties.encode()))
    start = cfg.index(b"[Property.Days]")
    cfg = cfg[:start] + blocks.encode() + cfg[cfg.index(b"[Verbs]"):]
    folder = "C:\\FORMS\\TYPES\\"
    for name in ("ipml.ico", "ipms.ico"):
        emu.files[(folder + name).upper()] = bytearray(open(binary.path(name), "rb").read())
    emu.files[folder + "TYPES.CFG"] = bytearray(cfg)
    rm.initialize(emu)
    assert outlook97.install_forms(emu, [folder + "TYPES.CFG"]) == [("TYPES.CFG", 0)]
    rm.uninitialize(emu)


@pytest.mark.timeout(900)
def test_the_field_menu_offers_a_form_s_fields_of_eight_types_and_mishandles_two():
    """A form with a field of each of 15 types, picked in the forms registry's Select Forms dialog (the last form of
    Application Forms). Its submenu offers the fields of eight types: PT_I2, PT_LONG, PT_BOOLEAN, PT_STRING8,
    PT_UNICODE, PT_SYSTIME, PT_MV_LONG and PT_MV_STRING8. The PT_MV_LONG field offers no test, and its record has
    StringMatch -1. The PT_UNICODE field, "contains" "uni", keeps an empty StringValue."""
    from windowsharness import outlook97
    from test_realmapi import _click, _controls, _field, _typed
    from test_ruleswiz import doc_properties

    emu = outlook97.emulator(real_mapi=True)
    _types_form(emu)
    outlook97.install_rules_wizard(emu)
    seen, menus = {}, []
    steps = outlook97.drive(emu, [
        ALT, ord("T"), ord("Z"), *RECEIVED, (ALT, ord("N")), outlook97.tick(0xDF), outlook97.click_value(1),
        _field("Forms...", menus), DOWN, DOWN, TAB, END, (ALT, ord("A")), ENTER,
        _field("Zeta Types/T1003", menus), _controls(seen, "mv long"), (ALT, ord("D")),
        _field("Zeta Types/T001F", menus), _controls(seen, "unicode"), (ALT, ord("V")), _typed("uni"), (ALT, ord("D")),
        _click(1), (ALT, ord("N")), outlook97.tick(0x12D), (ALT, ord("N")), (ALT, ord("N")), ENTER, ENTER])
    assert outlook97.start(emu).kind == "idle" and not steps
    submenu = dict(menus[1])[b"Zeta Types"]
    data = bytes(emu.files[RULES])
    records = {r["field"]: r for r in doc_properties(data, ["T1003", "T001F"])}
    assert submenu == [b"T0002", b"T0003", b"T000B", b"T001E", b"T001F", b"T0040", b"T1003", b"T101E"]
    condition = 2107  # the Condition box
    assert seen["mv long"][1][condition][1:3] == (False, [])
    assert seen["unicode"][1][condition][2] == [b"contains", b"is (exactly)", b"doesn't contain"]
    mv_long, unicode = records["T1003"], records["T001F"]
    assert mv_long["tag"] & 0xFFFF == 0x1003 and mv_long["tag"] >> 16 >= 0x8000 and mv_long["string"] == (-1, "")
    assert unicode["tag"] & 0xFFFF == 0x001F and unicode["string"] == (0, "")
    assert mv_long["missing"] == unicode["missing"] == 0


# ----- Office document properties ---------------------------------------------------------------------------------

def _criterion(field, condition, value, menus):
    """Steps in the Document or Form Properties dialog: pick `field` from the Field menu, the condition that many
    places down its list, type `value` (if any) and Add to List."""
    from test_realmapi import _field, _typed

    return [_field(field, menus), (ALT, ord("C")), *[DOWN] * condition,
            *([(ALT, ord("V")), _typed(value)] if value is not None else []), (ALT, ord("D"))]


PS_PUBLIC_STRINGS = bytes.fromhex("2903020000000000c000000000000046")  # {00020329-0000-0000-C000-000000000046}


def _string_ids(emu, names):
    """IMAPIProp::GetIDsFromNames on the default store's Inbox for string names (MNID_STRING) in
    PS_PUBLIC_STRINGS, without MAPI_CREATE: each name's property ID (0 for one the store doesn't have)."""
    from windowsharness import realmapi as rm

    inbox = rm.folders_by_name(emu, rm.default_store(emu, rm.shared_session(emu)))["Inbox"]
    p_guid = emu.alloc_bytes(PS_PUBLIC_STRINGS)
    ids = [emu.alloc_bytes(struct.pack("<III", p_guid, 1, emu.alloc_bytes((n + "\0").encode("utf-16-le"))))
           for n in names]
    array, out = emu.alloc_bytes(struct.pack(f"<{len(ids)}I", *ids)), emu.alloc(4)
    rm.vcall(emu, inbox, 13, len(ids), array, 0, out)  # GetIDsFromNames; MAPI_W_ERRORS_RETURNED for missing names
    tags = emu.u32(out)
    return [emu.u32(tags + 4 + 4 * i) >> 16 for i in range(emu.u32(tags))]


@pytest.mark.timeout(900)
def test_an_office_document_property_is_written_twice_and_the_copy_s_tag_shifts_down_the_table():
    """In Outlook 97 on Windows Messaging's MAPI (MSPST32's named property IDs): "with selected properties of
    documents or forms", with four criteria from the Field menu's Document fields, in this order: Bytes "is at least"
    1234, Author "is (exactly)" Smith, Words "is at least" 7, and Creation Time "after" 3/15/97. The dialog asked the
    Inbox for the IDs of the 26 internal names and then the 26 display names (MSPST32 numbers new names in the order
    asked; the eight names that are both get one ID). Each criterion becomes a pair of records with the same Field,
    match fields and values, the first with MatchIfMissing 1 and the second with 0. The first has the internal
    name's ID and the property's type. The second has the tag of the entry as many places further down that list
    of 52 as the criterion's place in the list (from 0): Bytes, the first, keeps ByteCount's tag; Author's copy has
    ByteCount's (PT_LONG); Words' copy has the display name Bytes' (PT_LONG); Creation Time's has HiddenCount's
    (PT_LONG). A number goes in NumberValue2 with NumberMatch 3; a date at midnight with DateMatch 1."""
    from windowsharness import outlook97
    from test_realmapi import _click, _field, _typed
    from test_ruleswiz import doc_properties

    emu = outlook97.emulator(real_mapi=True)
    outlook97.install_rules_wizard(emu)
    menus = []
    steps = outlook97.drive(emu, [
        ALT, ord("T"), ord("Z"), *RECEIVED, (ALT, ord("N")), outlook97.tick(0xDF), outlook97.click_value(1),
        *_criterion("Document fields/Bytes", 3, "1234", menus), *_criterion("Document fields/Author", 1, "Smith", menus),
        *_criterion("Document fields/Words", 3, "7", menus),
        _field("Document fields/Creation Time", menus), (ALT, ord("C")), DOWN, DOWN, (ALT, ord("V")), _typed("3/15/97"),
        (ALT, ord("D")),  # a date's Condition box starts with nothing selected: Down twice is "after"
        _click(1), (ALT, ord("N")), outlook97.tick(0x12D), (ALT, ord("N")), (ALT, ord("N")), ENTER, ENTER])
    assert outlook97.start(emu).kind == "idle" and not steps
    records = doc_properties(bytes(emu.files[RULES]), ["Author", "Bytes", "Creation Time", "Words"])
    assert [(r["field"], r["missing"]) for r in records] == [
        ("Bytes", 1), ("Bytes", 0), ("Author", 1), ("Author", 0), ("Words", 1), ("Words", 0), ("Creation Time", 1),
        ("Creation Time", 0)]
    for first, second in zip(records[::2], records[1::2]):
        assert {k: v for k, v in first.items() if k not in ("tag", "missing")} == {
            k: v for k, v in second.items() if k not in ("tag", "missing")}
    names = ("Author ByteCount Category CharCount Comments Company CreateDtmRo Subject EditTime HiddenCount Keywords "
             "LastAuthor LastSaveDtm LineCount Manager MMClipCount NoteCount PageCount ParCount PresFormat LastPrinted "
             "RevNumber SlideCount Template Title WordCount Bytes").split()
    ids = dict(zip(names, _string_ids(emu, names)))
    assert [ids[n] for n in names] == list(range(0x8007, 0x8007 + 27))  # in the order asked
    assert [(r["tag"] >> 16, r["tag"] & 0xFFFF) for r in records] == [
        (ids["ByteCount"], 0x0003), (ids["ByteCount"], 0x0003), (ids["Author"], 0x001E), (ids["ByteCount"], 0x0003),
        (ids["WordCount"], 0x0003), (ids["Bytes"], 0x0003), (ids["CreateDtmRo"], 0x0040), (ids["HiddenCount"], 0x0003)]
    size, author, words, created = records[::2]
    assert author["string"] == (1, "Smith") and size["number"] == (3, 0, 1234) and words["number"] == (3, 0, 7)
    assert created["date"] == (1, 35504.0)


@pytest.mark.timeout(900)
def test_a_document_property_pair_needs_the_property_on_mail_delivered_by_exchange():
    """On the CD's Exchange client: Author "is (exactly)" Smith (the list's first criterion, so both records test
    Author) and "delete it". Three messages delivered while Outlook runs, one without Author (a named property in
    PS_PUBLIC_STRINGS, with the ID the mailbox gave the name), one by Smith and one by Jones. Only Smith's is
    deleted: a message without the property doesn't match."""
    from windowsharness import exstore, outlook97
    from test_exchange import MAIL, _exchange
    from test_realmapi import _click

    emu, server = _exchange()
    store = server.store(server.mailboxes[0])
    inbox, deleted = (store.special[exstore.SPECIAL.index(n)] for n in ("Inbox", "Deleted Items"))

    def deliver(emu):
        author = exstore.named_id(store.names, (PS_PUBLIC_STRINGS, 1, "Author")) << 16 | 0x001E
        for subject, extra in (("none", {}), ("Smith", {author: "Smith"}), ("Jones", {author: "Jones"})):
            server.deliver("kim", {**MAIL, 0x0037001E: subject, **extra})

    menus = []
    steps = outlook97.drive(emu, [
        ALT, ord("T"), ord("Z"), *RECEIVED, (ALT, ord("N")), outlook97.tick(0xDF), outlook97.click_value(1),
        *_criterion("Document fields/Author", 1, "Smith", menus), _click(1), (ALT, ord("N")), outlook97.tick(0x12D),
        (ALT, ord("N")), (ALT, ord("N")), ENTER, ENTER, deliver])
    assert outlook97.start(emu).kind == "idle" and not steps
    subject = lambda m: exstore.with_subject(m.props)[0x0037001E]
    assert sorted(map(subject, inbox.messages)) == ["Jones", "none"]
    assert [subject(m) for m in deleted.messages] == ["Smith"]


# ----- the evaluator's address tests on mail delivered by Exchange -------------------------------------------------

def _sent_to_address():
    """The display name, address type and address of Outlook97_SentTo.rwz's one-off entry."""
    from windowsharness.mapisys import MAPI_ONE_OFF_UID, parse_one_off
    from test_ruleswiz import sample

    g0 = sample("SentTo")
    display, addrtype, address, _ = parse_one_off(g0[g0.find(MAPI_ONE_OFF_UID) - 4:])
    return display, addrtype, address


def _swap_on_the_evaluator_s_switch(loaded, evaluated):
    """A step: hook RULESWIZ.DLL where its rule evaluator switches on an element's ID (EAX), wherever Outlook
    loaded it, so an element loaded as `loaded` is run as `evaluated` (test_ruleswiz.EVALUATOR_SWITCH)."""
    from unicorn import UC_HOOK_CODE
    from unicorn.x86_const import UC_X86_REG_EAX
    from test_ruleswiz import EVALUATOR_SWITCH

    def swap(uc, address, size, user):
        if uc.reg_read(UC_X86_REG_EAX) == loaded:
            uc.reg_write(UC_X86_REG_EAX, evaluated)

    def step(emu):
        at = EVALUATOR_SWITCH - 0x10000000 + emu.module_named("RULESWIZ.DLL").base
        emu.uc.hook_add(UC_HOOK_CODE, swap, begin=at, end=at)
    return step


@pytest.mark.timeout(900)
@pytest.mark.parametrize("loaded, evaluated, expected", [
    (0x00CC, 0x00CC, ["cc", "to"]), (0x00CC, 0x00DA, ["cc"]), (0x00CC, 0x00DB, ["cc", "to"]),
    (0x01F8, 0x01F8, ["bcc", "other"]), (0x01F8, 0x0206, ["bcc", "other", "to"]), (0x01F8, 0x0207, ["bcc", "other"]),
], ids=["sent to", "as 0x00DA", "as 0x00DB", "except if sent to", "as 0x0206", "as 0x0207"])
def test_sent_to_and_the_tests_outside_the_table_on_mail_delivered_by_exchange(loaded, evaluated, expected):
    """Outlook97_SentTo.rwz with "delete it" (or its condition made the exception "except if sent to", 0x01F8), on
    the CD's Exchange client. Four messages delivered while Outlook runs: the sample's address is a MAPI_TO,
    MAPI_CC or MAPI_BCC recipient, or not there (Kim alone). The server's recipient rows for an SMTP address carry no
    PR_SEARCH_KEY (MS-OXCDATA 2.8.3); the client finds it itself. "sent to" deletes the To and Cc messages, never Bcc.
    0x00DA, 0x00DB, 0x0206 and 0x0207 aren't in the definition table, so they are run by changing the ID where the
    evaluator switches on it: 0x00DA matches only Cc, 0x00DB To or Cc, and the exceptions invert them."""
    from windowsharness import exstore, outlook97
    from windowsharness.ruleswiz import profile_stream
    from test_exchange import MAIL, _exchange
    from test_realmapi import _with_delete
    from test_ruleswiz import sample

    display, addrtype, address = _sent_to_address()
    g0 = sample("SentTo")
    at = g0.find(struct.pack("<I", 0xCC))
    emu, server = _exchange(rules=profile_stream(_with_delete(g0[:at] + struct.pack("<I", loaded) + g0[at + 4:])))
    store = server.store(server.mailboxes[0])
    inbox, deleted = (store.special[exstore.SPECIAL.index(n)] for n in ("Inbox", "Deleted Items"))
    kim = {0x3001001E: "Kim Ellis", 0x3002001E: "SMTP", 0x3003001E: "kim@example.com", 0x0C150003: 1}

    def deliver(emu):
        for subject, kind in (("to", 1), ("cc", 2), ("bcc", 3), ("other", None)):
            rows = [kim] + ([{0x3001001E: display, 0x3002001E: addrtype, 0x3003001E: address, 0x0C150003: kind}]
                            if kind else [])
            server.deliver("kim", {**MAIL, 0x0037001E: subject}, recipients=rows)

    steps = outlook97.drive(emu, [_swap_on_the_evaluator_s_switch(loaded, evaluated), deliver])
    assert outlook97.start(emu).kind == "idle" and not steps and emu.messages == []
    subject = lambda m: exstore.with_subject(m.props)[0x0037001E]
    assert sorted(map(subject, deleted.messages)) == expected
    assert sorted(map(subject, inbox.messages)) == sorted({"to", "cc", "bcc", "other"} - set(expected))


@pytest.mark.timeout(900)
@pytest.mark.parametrize("search_key, matched_first", [(False, False), (True, False), (False, True)],
                         ids=["name only", "with a search key", "after a recipient that matched"])
def test_a_recipient_with_no_address_type_ends_outlook_97(search_key, matched_first):
    """Outlook97_SentTo.rwz with "delete it", on the CD's Exchange client. A message is delivered while Outlook runs
    with a recipient that has only a display name and MAPI_TO (and, in one run, a search key): no address type. The
    address book can't give one either. "sent to" reads MAPI's error value as the address of the type's string, and
    the access violation (at 0x10052E69 in RULESWIZ.DLL as linked) reaches Outlook's unhandled exception filter:
    Outlook 97 ends, with exit code 0xC0000005, and the message stays in the Inbox. In one run the sample's own
    address comes first, as a MAPI_TO recipient the condition matches: Outlook still reads the next recipient's
    type, and ends."""
    from windowsharness import exstore, outlook97
    from windowsharness.ruleswiz import profile_stream
    from test_exchange import MAIL, _exchange
    from test_realmapi import _with_delete
    from test_ruleswiz import sample

    emu, server = _exchange(rules=profile_stream(_with_delete(sample("SentTo"))))
    store = server.store(server.mailboxes[0])
    inbox = store.special[exstore.SPECIAL.index("Inbox")]
    row = {0x3001001E: "Nobody", 0x0C150003: 1}
    if search_key:
        row[0x300B0102] = b"SMTP:NOBODY@EXAMPLE.COM\0"

    display, addrtype, address = _sent_to_address()
    first = [{0x3001001E: display, 0x3002001E: addrtype, 0x3003001E: address, 0x0C150003: 1}] if matched_first else []

    def deliver(emu):
        server.deliver("kim", {**MAIL, 0x0037001E: "x"}, recipients=first + [row])

    steps = outlook97.drive(emu, [deliver])
    stopped = outlook97.start(emu)
    assert stopped.kind == "exit" and "ExitProcess(3221225477)" in str(stopped) and not steps
    (fault,) = [e for e in emu.events if e[0] == "UnhandledExceptionFilter"]
    assert fault[1:] == (0xC0000005, 0x10052E69 - 0x10000000 + emu.module_named("RULESWIZ.DLL").base)
    assert len(inbox.messages) == 1


@pytest.mark.timeout(900)
@pytest.mark.parametrize("unicode", [False, True], ids=["ANSI", "Unicode"])
def test_a_one_off_recipient_with_no_address_ends_outlook_97(unicode):
    """As above, with the recipient a MIME reader makes for an address with no address part (MS-OXCMAIL 2.2.3.1.1):
    a display name, MAPI_TO, no address type or e-mail address, and a one-off entry ID made from the display name
    and the empty address type and address, in 8-bit or (MAPI_ONE_OFF_UNICODE) UTF-16 strings. "sent to" still reads
    MAPI's error value as the type's string: the same access violation ends Outlook 97, and the message stays."""
    from windowsharness import exchange, exstore, outlook97
    from windowsharness.ruleswiz import profile_stream
    from test_exchange import MAIL, _exchange
    from test_realmapi import _with_delete
    from test_ruleswiz import sample

    emu, server = _exchange(rules=profile_stream(_with_delete(sample("SentTo"))))
    inbox = server.store(server.mailboxes[0]).special[exstore.SPECIAL.index("Inbox")]
    if unicode:  # flags MAPI_ONE_OFF_UNICODE (0x8000) | MAPI_SEND_NO_RICH_INFO (0x0001)
        entry = (bytes(4) + exchange.MAPI_ONE_OFF_UID + struct.pack("<HH", 0, 0x8001)
                 + "Nobody\0\0\0".encode("utf-16-le"))
    else:
        entry = exchange.one_off_entry_id("Nobody", "", "")
    row = {0x3001001E: "Nobody", 0x0C150003: 1, 0x0FFF0102: entry}

    def deliver(emu):
        server.deliver("kim", {**MAIL, 0x0037001E: "x"}, recipients=[row])

    steps = outlook97.drive(emu, [deliver])
    stopped = outlook97.start(emu)
    assert stopped.kind == "exit" and "ExitProcess(3221225477)" in str(stopped) and not steps
    (fault,) = [e for e in emu.events if e[0] == "UnhandledExceptionFilter"]
    assert fault[1:] == (0xC0000005, 0x10052E69 - 0x10000000 + emu.module_named("RULESWIZ.DLL").base)
    assert len(inbox.messages) == 1


@pytest.mark.timeout(900)
def test_sender_address_contains_tests_only_an_smtp_sender_s_search_key():
    """Outlook97_SenderAddressContains.rwz ("word") with "delete it", on the CD's Exchange client. Two messages
    delivered while Outlook runs: one from an SMTP sender whose search key has WORD, one from an Exchange sender
    (PR_SENDER_ADDRTYPE "EX") whose search key, the DN, has it too. Only the SMTP sender's is deleted."""
    from windowsharness import exstore, outlook97
    from windowsharness.ruleswiz import profile_stream
    from test_exchange import _exchange
    from test_realmapi import _with_delete
    from test_ruleswiz import sample

    emu, server = _exchange(rules=profile_stream(_with_delete(sample("SenderAddressContains"))))
    store = server.store(server.mailboxes[0])
    inbox, deleted = (store.special[exstore.SPECIAL.index(n)] for n in ("Inbox", "Deleted Items"))
    dn = "/o=Example/ou=Site/cn=Recipients/cn=sword"
    senders = {"smtp": ("SMTP", "sword@example.com", b"SMTP:SWORD@EXAMPLE.COM\0"),
               "ex": ("EX", dn, ("EX:" + dn.upper()).encode() + b"\0")}

    def deliver(emu):
        for subject, (kind, address, key) in senders.items():
            server.deliver("kim", {0x0037001E: subject, 0x1000001E: "Hi", 0x0C1A001E: "Sword", 0x0C1E001E: kind,
                                   0x0C1F001E: address, 0x0C1D0102: key, 0x0042001E: "Sword", 0x0064001E: kind,
                                   0x0065001E: address, 0x003B0102: key})
    steps = outlook97.drive(emu, [deliver])
    assert outlook97.start(emu).kind == "idle" and not steps and emu.messages == []
    subject = lambda m: exstore.with_subject(m.props)[0x0037001E]
    assert [subject(m) for m in deleted.messages] == ["smtp"] and [subject(m) for m in inbox.messages] == ["ex"]


@pytest.mark.timeout(900)
def test_the_copy_of_a_second_document_property_tests_another_property_on_mail_delivered_by_exchange():
    """On the CD's Exchange client: Author "is (exactly)" Smith, then Words "is at least" 7, and "delete it". Author
    is the list's first criterion, so its copy keeps Author's tag. Words is the second, so its copy has the tag of
    the entry one place after WordCount in the list of 52: the display name Author's, which is Author's own ID with
    PT_STRING8. Five messages are delivered while Outlook runs: one with neither property, one by Smith with no word
    count, one with 7 words and no Author, one by Smith with 7 words and one by Smith with 3 words. The two by Smith
    with no word count or 7 words are deleted. The one with 7 words and no Author isn't: Author's own pair needs
    Author. The one by Smith with no word count is: Words' first record has MatchIfMissing 1, and its copy finds
    Author. The one by Smith with 3 words isn't: Words' first record still tests a word count that is there."""
    from windowsharness import exstore, outlook97
    from test_exchange import MAIL, _exchange
    from test_realmapi import _click
    from test_ruleswiz import doc_properties

    emu, server = _exchange()
    store = server.store(server.mailboxes[0])
    inbox, deleted = (store.special[exstore.SPECIAL.index(n)] for n in ("Inbox", "Deleted Items"))
    named = lambda name: exstore.named_id(store.names, (PS_PUBLIC_STRINGS, 1, name))

    def deliver(emu):
        author, words = named("Author") << 16 | 0x001E, named("WordCount") << 16 | 0x0003
        for subject, extra in (("neither", {}), ("Smith", {author: "Smith"}), ("7 words", {words: 7}),
                               ("Smith, 7 words", {author: "Smith", words: 7}), ("Smith, 3 words", {author: "Smith", words: 3})):
            server.deliver("kim", {**MAIL, 0x0037001E: subject, **extra})

    menus = []
    steps = outlook97.drive(emu, [
        ALT, ord("T"), ord("Z"), *RECEIVED, (ALT, ord("N")), outlook97.tick(0xDF), outlook97.click_value(1),
        *_criterion("Document fields/Author", 1, "Smith", menus), *_criterion("Document fields/Words", 3, "7", menus),
        _click(1), (ALT, ord("N")), outlook97.tick(0x12D), (ALT, ord("N")), (ALT, ord("N")), ENTER, ENTER, deliver])
    assert outlook97.start(emu).kind == "idle" and not steps
    records = doc_properties(bytes(emu.files[RULES]), ["Author", "Words"])
    author, words = named("Author") << 16 | 0x001E, named("WordCount") << 16 | 0x0003
    assert [(r["field"], r["tag"], r["missing"]) for r in records] == [
        ("Author", author, 1), ("Author", author, 0), ("Words", words, 1), ("Words", author, 0)]
    assert records[3]["number"] == (3, 0, 7) and records[3]["string"] == (0, "")
    subject = lambda m: exstore.with_subject(m.props)[0x0037001E]
    assert sorted(map(subject, inbox.messages)) == ["7 words", "Smith, 3 words", "neither"]
    assert sorted(subject(m) for m in deleted.messages) == ["Smith", "Smith, 7 words"]


# ----- when the Rules Wizard asks about a rule for every message ---------------------------------------------------

EVERY_SENT = "This rule will be applied to every message you send. Is this correct?"


SHOW_MESSAGE = 0x1003E6DD  # RULESWIZ.DLL's own message routine: to the Office Assistant's balloon, or a message box


def _questions(seen):
    """A step, taken once the Rules Wizard is open (RULESWIZ.DLL loaded): from then on, record each message
    RULESWIZ.DLL shows through its own routine (SHOW_MESSAGE, which goes to the Office Assistant's balloon when
    Outlook has one), with its flags and the RULESWIZ.DLL return addresses on the stack (at its linked base),
    innermost first."""
    from unicorn import UC_HOOK_CODE
    from unicorn.x86_const import UC_X86_REG_ESP

    def step(emu):
        base = emu.module_named("RULESWIZ.DLL").base
        address = base + SHOW_MESSAGE - 0x10000000

        def hook(uc, _address, _size, _data):
            esp = uc.reg_read(UC_X86_REG_ESP)
            text, flags = struct.unpack("<II", bytes(uc.mem_read(esp + 4, 8)))
            stack = struct.unpack("<512I", bytes(uc.mem_read(esp, 2048)))
            seen.append((emu.cstr(text).decode("cp1252"), flags,
                         [x - base + 0x10000000 for x in stack if base <= x < base + 0x90000]))
        emu.uc.hook_add(UC_HOOK_CODE, hook, begin=address, end=address)
        emu.uc.ctl_remove_cache(address, address + 1)
    return step


@pytest.mark.timeout(900)
def test_next_on_an_empty_conditions_page_asks_about_a_rule_for_every_message(monkeypatch):
    """Outlook 97 on Windows Messaging's MAPI: New, "Build as I go", Next to the conditions page, Next with none
    ticked, tick "delete it", Next, Next and Finish. The question comes once, at the second Next (the conditions
    page's PSN_WIZNEXT in RULESWIZ.DLL's 0x10014B1E, shown by its call at 0x10014C51), with Yes and No (MB_YESNO |
    MB_ICONEXCLAMATION), in the Office Assistant's balloon, and not at Finish."""
    from windowsharness import outlook97

    seen, counts = [], []
    emu = outlook97.emulator(real_mapi=True)
    outlook97.install_rules_wizard(emu)
    count = lambda emu: counts.append(len(emu.messages))
    steps = outlook97.drive(emu, [
        ALT, ord("T"), ord("Z"), _questions(seen), *RECEIVED, count, (ALT, ord("N")), count, (ALT, ord("N")), count,
        outlook97.tick(0x12D), (ALT, ord("N")), count, (ALT, ord("N")), count, ENTER, count, ENTER])
    assert outlook97.start(emu).kind == "idle" and not steps
    assert counts == [0, 0, 1, 1, 1, 1] and emu.messages == [EVERY_MESSAGE]
    ((text, flags, callers),) = seen
    assert text == EVERY_MESSAGE and flags == 0x34 and 0x10014C56 in callers


@pytest.mark.timeout(900)
def test_next_on_an_empty_conditions_page_of_a_rule_for_sent_mail_asks_about_every_message_you_send(monkeypatch):
    """The same with "When I send a message" (which first asks about changing the event type): the question, with
    "send", comes at Next from the conditions page."""
    from windowsharness import outlook97

    seen, counts = [], []
    emu = outlook97.emulator(real_mapi=True)
    outlook97.install_rules_wizard(emu)
    count = lambda emu: counts.append(len(emu.messages))
    steps = outlook97.drive(emu, [ALT, ord("T"), ord("Z"), _questions(seen), *SENT, (ALT, ord("N")), count, (ALT, ord("N")), count,
                                  ESC, ESC])
    assert outlook97.start(emu).kind == "idle" and not steps
    assert counts == [1, 2] and emu.messages == [
        "Changing the event type will remove all conditions, actions and exceptions. Are you sure you wish this to "
        "happen?", EVERY_SENT]
    text, flags, callers = seen[-1]  # changing the event type asks through another routine
    assert text.split() == EVERY_SENT.split() and flags == 0x34 and 0x10014C56 in callers


@pytest.mark.timeout(900)
def test_no_to_the_every_message_question_stays_on_the_conditions_page(monkeypatch):
    """Answered No, the question keeps the wizard on the conditions page: Next there asks again."""
    from windowsharness import outlook97

    emu = outlook97.emulator(real_mapi=True)
    outlook97.install_rules_wizard(emu)
    emu.message_answers = {EVERY_MESSAGE: 7}  # IDNO
    counts = []
    count = lambda emu: counts.append(len(emu.messages))
    steps = outlook97.drive(emu, [ALT, ord("T"), ord("Z"), *RECEIVED, (ALT, ord("N")), (ALT, ord("N")), count,
                                  (ALT, ord("N")), count, ESC, ESC])
    assert outlook97.start(emu).kind == "idle" and not steps
    assert counts == [1, 2] and emu.messages == [EVERY_MESSAGE, EVERY_MESSAGE]


@pytest.mark.timeout(900)
@pytest.mark.parametrize("value, asked", [("1", False), ("0", True)], ids=["DontResolve=1", "DontResolve=0"])
def test_rulewiz_ini_s_dontresolve_skips_the_every_message_question(value, asked):
    """rulewiz.ini in Outlook's current directory, with [RulesWizard] DontResolve: the conditions page's Next with
    none ticked asks about a rule for every message only when the value is 0. With it skipped, the wizard goes on
    to the actions page at once."""
    from windowsharness import filesystem, outlook97

    emu = outlook97.emulator(real_mapi=True)
    outlook97.install_rules_wizard(emu)
    emu.files[filesystem.full_path(emu, ".\\rulewiz.ini").upper()] = bytearray(
        f"[RulesWizard]\r\nDontResolve={value}\r\n".encode())
    counts = []
    count = lambda emu: counts.append(len(emu.messages))
    steps = outlook97.drive(emu, [ALT, ord("T"), ord("Z"), *RECEIVED, (ALT, ord("N")), (ALT, ord("N")), count,
                                  ESC, ESC])
    stopped = outlook97.start(emu)
    assert stopped.kind == "idle" and not steps, (stopped, steps, emu.messages)
    assert emu.messages == ([EVERY_MESSAGE] if asked else []) and counts == [1 if asked else 0]


@pytest.mark.timeout(900)
@pytest.mark.parametrize("leftover", [None, 0, 1, 7], ids=["as left", "left 0", "left 1", "left 7"])
def test_modify_with_neither_event_bit_shows_whatever_was_left_in_memory(leftover):
    """Outlook97_AssignToCategory.rwz with its 0x0190 flags 0 (neither 0x1 nor 0x4), on the CD's Exchange client:
    Modify opens the wizard on it. The start page's choice is a field the dialog setup doesn't set for these flags,
    so MFC's DDX_Radio (0x10064A18 as linked) reads whatever the stack held there and ticks the button with that
    index: "received" (1103) for 0, "sent" (1105) for 1, and neither for anything else. Run once as Outlook left
    it (neither, here), and with 0, 1 and 7 put in the field just before it is read. Finish then saves 1 or 4, or,
    with neither, asks to change the event type and refuses the rule."""
    from unicorn.x86_const import UC_X86_REG_ESP

    from windowsharness import outlook97, user32
    from windowsharness.o97corpus import IDOK, MODIFY, RULES_FILE, click, select_rule
    from windowsharness.ruleswiz import profile_stream
    from test_exchange import _exchange
    from test_ruleswiz import event_flags, sample

    emu, server = _exchange(rules=profile_stream(event_flags(sample("AssignToCategory"), 0)))
    read = []

    def ddx_radio(emu):  # DDX_Radio(CDataExchange* pDX, int nIDC, int& value), stdcall
        sp = emu.uc.reg_read(UC_X86_REG_ESP)
        dx, ident, value = emu.u32(sp + 4), emu.u32(sp + 8), emu.u32(sp + 12)
        if ident == 0x44F and emu.u32(dx) == 0:  # loading the page, not reading it back
            if leftover is not None:
                emu.write(value, struct.pack("<I", leftover))
            read.append(emu.u32(value))

    def watch(emu):
        module = emu.module_named("RULESWIZ.DLL")
        emu.watch(module.base + 0x64A18, ddx_radio)

    ticked = {}

    def look(emu):
        page = user32.send(emu, user32.GetActiveWindow(emu), 0x0476, 0, 0)  # PSM_GETCURRENTPAGEHWND
        for ident in (1103, 1105):
            ticked[ident] = user32.send(emu, user32.GetDlgItem(emu, page, ident), 0x00F0, 0, 0)  # BM_GETCHECK

    def ok_if_saved(emu):  # the wizard has closed only if Finish took the rule: then OK saves the file
        if read and read[0] in (0, 1):
            click(IDOK)(emu)

    steps = outlook97.drive(emu, [ALT, ord("T"), ord("Z"), watch, select_rule(0), click(MODIFY), look,
                                  click(text=b"Finish"), ok_if_saved])
    assert outlook97.start(emu).kind == "idle" and not steps
    (index,) = read
    assert ticked == {1103: int(index == 0), 1105: int(index == 1)}
    if index in (0, 1):  # Finish saves the event ticked (the rule has no condition, so it asks about that first)
        event = ("receive", 1) if index == 0 else ("send", 4)
        assert emu.messages[0] == f"This rule will be applied to every message you {event[0]}. Is this correct?"
        assert len(emu.messages) == 2 and "is a client-only rule" in emu.messages[1]
        rwz = bytes(emu.files[RULES_FILE.upper()])
        assert struct.unpack_from("<I", rwz, rwz.find(b"\x90\x01\x00\x00") + 12)[0] == event[1]
    else:  # neither: it asks to change the event, then refuses, and the wizard stays open
        assert emu.messages == ["Changing the event type will remove all conditions, actions and exceptions. Are "
                                "you sure you wish this to happen?", "A value in the Rule Description box has not "
                                "been set. To set a value, click underlined words at the bottom of the Rules Wizard."]
        assert user32.send(emu, user32.GetActiveWindow(emu), 0x0476, 0, 0)  # PSM_GETCURRENTPAGEHWND: still open
