"""Exchange's Inbox Assistant and Out of Office Assistant (EMSUIX32.DLL, from the Outlook 97 CD): the MAPI
actions each check box of their Edit Rule dialog makes."""

import os

import pytest

from windowsharness import binary

pytestmark = pytest.mark.skipif(
    not os.path.exists(os.path.join(binary.CACHE_DIR, "EMSUIX32.DLL")) and not os.path.exists(binary.OUTLOOK97_ISO),
    reason="needs the Outlook 97 CD image (OUTLOOK97_ISO)")

INBOX, OUT_OF_OFFICE = 0, 1
PERSON = {0x3001001E: "Someone", 0x3003001E: "someone@example.com", 0x3002001E: "SMTP"}
SOMEONE_FORWARD = {0x3001001E: "Other", 0x3003001E: "other@example.com", 0x3002001E: "SMTP"}


@pytest.fixture(scope="module")
def assistant():
    from windowsharness.emsuix import Assistant

    return Assistant()


@pytest.mark.parametrize("window", [INBOX, OUT_OF_OFFICE])
@pytest.mark.parametrize("checked, kind", [("move", "OP_MOVE"), ("copy", "OP_COPY"), ("reply", "OP_REPLY")])
def test_move_copy_and_reply(assistant, window, checked, kind):
    (action,) = assistant.build_actions(window, [checked])
    assert action["type"] == kind and action["flags"] == 0


def test_inbox_delete_moves_to_deleted_items(assistant):
    from windowsharness.mapi import StoreSpec

    store = StoreSpec(entry_id=b"STORE-1", name="Mailbox", default=True, exchange=True)
    (action,) = assistant.build_actions(INBOX, ["delete"], store=store)
    assert action == {"type": "OP_MOVE", "flavor": 0, "flags": 1, "store": b"STORE-1",
                      "folder": store.standard["Deleted Items"]}


def test_out_of_office_delete_and_return_to_sender(assistant):
    assert assistant.build_actions(OUT_OF_OFFICE, ["delete"]) == [{"type": "OP_DELETE", "flavor": 0, "flags": 0}]
    assert assistant.build_actions(OUT_OF_OFFICE, ["return_to_sender"]) == [
        {"type": "OP_BOUNCE", "flavor": 0, "flags": 0, "code": 0x26}]


@pytest.mark.parametrize("sound, text, notify, data", [
    ("ding.wav", "Hello", True, b"nT=     8ding.wav;Hello\0"),
    ("", "Hello", True, b"nT=     0;Hello\0"),
    ("ding.wav", "", False, b"nF=     8ding.wav;\0"),
])
def test_alert(assistant, sound, text, notify, data):
    (action,) = assistant.build_actions(INBOX, ["alert"], sound=sound, text=text, notify=notify)
    assert action["type"] == "OP_DEFER_ACTION" and action["data"] == data


def test_custom(assistant):
    (action,) = assistant.build_actions(INBOX, ["custom"], custom_name="Act", custom_data="xyz")
    assert action["type"] == "OP_DEFER_ACTION" and action["data"] == b"p=       3Act;xyz\0"


@pytest.mark.parametrize("flavor", [0, 3, 4])  # Standard, Leave message intact, Insert message as an attachment
def test_forward(assistant, flavor):
    (action,) = assistant.build_actions(INBOX, ["forward"], forward_flavor=flavor, recipients=[PERSON])
    assert action["type"] == "OP_FORWARD" and action["flavor"] == flavor and len(action["recipients"]) == 1


@pytest.mark.parametrize("window, checked, settings, text", [
    (INBOX, ["alert"], {"sound": "ding.wav", "text": "Hello", "notify": True}, "ALERT:Sound, Hello"),
    (INBOX, ["alert"], {"sound": "", "text": "Hello", "notify": False}, "ALERT:Hello"),
    (INBOX, ["alert"], {"sound": "ding.wav", "text": "", "notify": False}, "ALERT:Sound"),
    (INBOX, ["alert"], {"sound": "", "text": "", "notify": True}, "ALERT:"),
    (OUT_OF_OFFICE, ["delete"], {}, "DELETE"),
    (INBOX, ["forward"], {"forward_flavor": 0, "recipients": [PERSON, SOMEONE_FORWARD]}, "FORWARD TO:Someone;Other"),
    (INBOX, ["forward"], {"forward_flavor": 4, "recipients": [PERSON]}, "FORWARD TO:Someone"),
    (INBOX, ["reply"], {}, "REPLY"),
    (OUT_OF_OFFICE, ["reply"], {}, "REPLY"),
    (INBOX, ["custom"], {"custom_name": "Act", "custom_data": "xyz"}, "CUSTOM:Act"),
    (OUT_OF_OFFICE, ["return_to_sender"], {}, "RETURN TO SENDER"),
    (INBOX, ["reply", "exit"], {}, "REPLY"),  # "Do not process subsequent rules" adds nothing
])
def test_action_text(assistant, window, checked, settings, text):
    assert assistant.build_actions(window, checked, description=True, **settings)[1] == text


def test_move_and_copy_text(assistant):
    """Move and Copy show the folder's PR_DISPLAY_NAME, or the store's when the folder is its PR_IPM_SUBTREE_ENTRYID."""
    from windowsharness.mapi import StoreSpec

    store = StoreSpec(entry_id=b"STORE-1", name="Mailbox", default=True, exchange=True,
                      folders={b"F-ARCH": "Archive", b"F-TOP": "Top"}, subtree=b"F-TOP")
    for checked, folder, text in (("move", b"F-ARCH", "MOVE TO:Archive"), ("copy", b"F-ARCH", "COPY TO:Archive"),
                                  ("move", b"FOLDER-INBOX", "MOVE TO:Inbox"), ("move", b"F-TOP", "MOVE TO:Mailbox")):
        assert assistant.build_actions(INBOX, [checked], description=True, target=(store, folder))[1] == text
    # All of them: joined with "; ", in this order
    _, text = assistant.build_actions(
        INBOX, ["alert", "delete", "copy", "move", "forward", "reply", "custom", "exit"], description=True,
        target=(store, b"F-ARCH"), store=store, sound="d.wav", text="T", notify=True, recipients=[PERSON],
        custom_name="Act")
    assert text == "REPLY; CUSTOM:Act; COPY TO:Archive; MOVE TO:Archive; FORWARD TO:Someone; ALERT:Sound, T; DELETE"


# ----- conditions -----------------------------------------------------------------------------------------
# Tags: PR_SUBJECT, PR_BODY, PR_SENDER_NAME, PR_DISPLAY_NAME, PR_MESSAGE_TO_ME, PR_MESSAGE_CC_ME,
# PR_MESSAGE_RECIPIENTS, PR_SENDER_SEARCH_KEY, PR_SEARCH_KEY, PR_SENDER_ENTRYID
PR_SUBJECT, PR_BODY, PR_SENDER_NAME, PR_DISPLAY_NAME = 0x0037001E, 0x1000001E, 0x0C1A001E, 0x3001001E
PR_MESSAGE_TO_ME, PR_MESSAGE_CC_ME, PR_MESSAGE_RECIPIENTS = 0x0057000B, 0x0058000B, 0x0E12000D
PR_SENDER_SEARCH_KEY, PR_SEARCH_KEY, PR_SENDER_ENTRYID = 0x0C1D0102, 0x300B0102, 0x0C190102
FL_SUBSTRING_IGNORECASE_LOOSE = 0x00050001
RELOP_LT, RELOP_LE, RELOP_GE, RELOP_EQ, RELOP_NE, RELOP_MEMBER_OF_DL = 0, 1, 3, 4, 5, 100
MUIDEMSAB = bytes.fromhex("dca740c8c042101ab4b908002b2fe182")  # Exchange's directory
SOMEONE = {0x3001001E: "Someone", 0x0FFF0102: b"EID-SOMEONE", 0x300B0102: b"SMTP:SOMEONE@EXAMPLE.COM",
           0x39000003: 0}
TEAM = {0x3001001E: "Team", 0x0FFF0102: b"\0\0\0\0" + MUIDEMSAB + b"\1\0\0\0TEAM", 0x300B0102: b"EX:/O=ORG/CN=TEAM",
        0x39000003: 1}  # an Exchange distribution list (PR_DISPLAY_TYPE DT_DISTLIST)
BOOK = {SOMEONE[0x0FFF0102]: dict(SOMEONE), TEAM[0x0FFF0102]: {**TEAM, 0x0FFE0003: 8}}


def comment(test, person):
    """The RES_COMMENT the assistants put around a test of one person."""
    return ("COMMENT", test, [(0x60000003, 1), (0x00010102, person[0x0FFF0102]), (0x0001001E, person[0x3001001E]),
                              (0x39000003, person[0x39000003])])


def test_subject_and_body(assistant):
    assert assistant.condition(subject="hello") == (
        ("CONTENT", FL_SUBSTRING_IGNORECASE_LOOSE, PR_SUBJECT, "hello"), "SUBJECT:hello")
    assert assistant.condition(body="text")[0] == ("CONTENT", FL_SUBSTRING_IGNORECASE_LOOSE, PR_BODY, "text")
    # Words split at ";", each kept as typed
    assert assistant.condition(subject="hello; world")[0] == ("OR", [
        ("CONTENT", FL_SUBSTRING_IGNORECASE_LOOSE, PR_SUBJECT, "hello"),
        ("CONTENT", FL_SUBSTRING_IGNORECASE_LOOSE, PR_SUBJECT, " world")])


def test_sent_directly_and_copied_to_me(assistant):
    assert assistant.condition(to_me=True) == (("PROPERTY", RELOP_NE, PR_MESSAGE_TO_ME, 0), "Sent Directly to Me")
    assert assistant.condition(cc_me=True) == (("PROPERTY", RELOP_NE, PR_MESSAGE_CC_ME, 0), "Copied to Me")
    assert assistant.condition(to_me=True, cc_me=True)[0] == ("OR", [
        ("PROPERTY", RELOP_NE, PR_MESSAGE_CC_ME, 0), ("PROPERTY", RELOP_NE, PR_MESSAGE_TO_ME, 0)])
    assert assistant.condition(to_me=True, mailbox=False)[1] == "Sent Directly to Folder"
    assert assistant.condition(cc_me=True, mailbox=False)[1] == "(CC) to Folder"


def test_from(assistant):
    assert assistant.condition(sender=[SOMEONE], address_book=BOOK) == (
        comment(("PROPERTY", RELOP_EQ, PR_SENDER_SEARCH_KEY, SOMEONE[0x300B0102]), SOMEONE), "FROM:Someone")
    # An Exchange distribution list also matches its members
    assert assistant.condition(sender=[TEAM], address_book=BOOK)[0] == comment(("OR", [
        ("PROPERTY", RELOP_MEMBER_OF_DL, PR_SENDER_ENTRYID, TEAM[0x0FFF0102]),
        ("PROPERTY", RELOP_EQ, PR_SENDER_SEARCH_KEY, TEAM[0x300B0102])]), TEAM)
    restriction, text = assistant.condition(sender=[SOMEONE, TEAM], address_book=BOOK)
    assert restriction[0] == "OR" and len(restriction[1]) == 2 and text == "FROM:Someone;Team"
    # An entry the address book can't open is matched by its display name
    assert assistant.condition(sender=[SOMEONE])[0] == (
        "CONTENT", FL_SUBSTRING_IGNORECASE_LOOSE, PR_SENDER_NAME, "Someone")


def test_sent_to(assistant):
    assert assistant.condition(sent_to=[SOMEONE], address_book=BOOK) == (
        ("SUBRESTRICTION", PR_MESSAGE_RECIPIENTS,
         comment(("PROPERTY", RELOP_EQ, PR_SEARCH_KEY, SOMEONE[0x300B0102]), SOMEONE)), "TO:Someone")
    # No membership test for a list among the recipients
    assert assistant.condition(sent_to=[TEAM], address_book=BOOK)[0] == (
        "SUBRESTRICTION", PR_MESSAGE_RECIPIENTS, comment(("PROPERTY", RELOP_EQ, PR_SEARCH_KEY, TEAM[0x300B0102]), TEAM))
    assert assistant.condition(sent_to=[SOMEONE])[0] == (
        "SUBRESTRICTION", PR_MESSAGE_RECIPIENTS, ("CONTENT", FL_SUBSTRING_IGNORECASE_LOOSE, PR_DISPLAY_NAME, "Someone"))
    # Sent To, Sent directly to me and Copied (Cc) to me are one OR
    assert assistant.condition(sent_to=[SOMEONE], to_me=True)[0][0] == "OR"


def test_conditions_are_anded_and_negated(assistant):
    restriction, text = assistant.condition(subject="hello", sender=[SOMEONE], to_me=True, address_book=BOOK)
    assert [r[0] for r in restriction[1]] == ["CONTENT", "COMMENT", "PROPERTY"] and restriction[0] == "AND"
    assert text == "SUBJECT:hello; FROM:Someone; Sent Directly to Me"
    assert assistant.condition(subject="hello", not_match=True) == (
        ("NOT", ("CONTENT", FL_SUBSTRING_IGNORECASE_LOOSE, PR_SUBJECT, "hello")), "NOT:SUBJECT:hello")


# ----- the Advanced dialog --------------------------------------------------------------------------------
PR_MESSAGE_SIZE, PR_MESSAGE_DELIVERY_TIME, PR_MESSAGE_FLAGS = 0x0E080003, 0x0E060040, 0x0E070003
PR_IMPORTANCE, PR_SENSITIVITY, PR_MESSAGE_CLASS = 0x00170003, 0x00360003, 0x001A001E


def advanced(test, show=2):
    """The RES_COMMENT around the Advanced dialog's restriction: 0x60000003 2, and 0x68010003 "Show properties of"."""
    return ("COMMENT", test, [(0x60000003, 2), (0x68010003, show)])


def filetime(*date):
    import datetime
    return int((datetime.datetime(*date) - datetime.datetime(1601, 1, 1)).total_seconds() * 10 ** 7)


@pytest.mark.parametrize("settings, test, text", [
    ({"has_at_least": 1, "at_least": "5"}, ("PROPERTY", RELOP_GE, PR_MESSAGE_SIZE, 5 * 1024 - 1023), "SIZE: >=5K; "),
    ({"has_at_most": 1, "at_most": "5"}, ("PROPERTY", RELOP_LE, PR_MESSAGE_SIZE, 5 * 1024), "SIZE: <5K; "),
    ({"unread": 1}, ("BITMASK", 0, PR_MESSAGE_FLAGS, 0x1), "UNREAD; "),  # BMR_EQZ, MSGFLAG_READ
    ({"attachments": 1}, ("BITMASK", 1, PR_MESSAGE_FLAGS, 0x10), "W/ATTS; "),  # BMR_NEZ, MSGFLAG_HASATTACH
    ({"has_importance": 1, "importance": 0}, ("PROPERTY", RELOP_EQ, PR_IMPORTANCE, 2), "IMPORTANCE:High; "),
    ({"has_importance": 1, "importance": 2}, ("PROPERTY", RELOP_EQ, PR_IMPORTANCE, 0), "IMPORTANCE:Low; "),
    ({"has_sensitivity": 1, "sensitivity": 3}, ("PROPERTY", RELOP_EQ, PR_SENSITIVITY, 3), "SENSITIVITY:Confidential; "),
])
def test_advanced(assistant, settings, test, text):
    assert assistant.advanced(**settings) == (advanced(test), 0, text)


def test_advanced_received(assistant):
    # The harness's local time is UTC
    restriction, _, text = assistant.advanced(has_from=1, **{"from": filetime(1997, 3, 1, 12)})
    assert restriction == advanced(("PROPERTY", RELOP_GE, PR_MESSAGE_DELIVERY_TIME, filetime(1997, 3, 1)))
    restriction, _, _ = assistant.advanced(has_to=1, to=filetime(1997, 3, 1, 12))
    assert restriction == advanced(("PROPERTY", RELOP_LT, PR_MESSAGE_DELIVERY_TIME, filetime(1997, 3, 1, 23, 59, 30)))


def test_advanced_forms_and_not_match(assistant):
    FL_PREFIX_LOOSE = 0x00040002
    restriction, _, _ = assistant.advanced(show=1, has_forms=1, forms=["IPM.Note.A", "IPM.Note.B"], forms_name="A")
    assert restriction == advanced(("COMMENT", ("OR", [("CONTENT", FL_PREFIX_LOOSE, PR_MESSAGE_CLASS, "IPM.Note.A"),
                                                       ("CONTENT", FL_PREFIX_LOOSE, PR_MESSAGE_CLASS, "IPM.Note.B")]),
                                    [(0x60000003, 3), (0x0001001E, "A")]), show=1)
    # "Folder" leaves the forms out
    assert assistant.advanced(show=2, has_forms=1, forms=["IPM.Note.A"], unread=1)[0] == advanced(
        ("BITMASK", 0, PR_MESSAGE_FLAGS, 0x1))
    # "Only items that do not match" is handed back, not applied here
    assert assistant.advanced(unread=1, not_match=1)[1] == 1


@pytest.mark.parametrize("name, fitted, text", [
    ("Expense", False, "FORM:Expense; "), ("ABCDEFGHI", True, "FORM:ABCDEFGHI; "),
    # 10 characters or more: FORMS: and the first 10, then string 50004 ("..."), which is empty until the
    # extension first fits a text into a box
    ("ABCDEFGHIJ", False, "FORMS:ABCDEFGHIJ; "), ("Vacation Request", False, "FORMS:Vacation R; "),
    ("ABCDEFGHIJ", True, "FORMS:ABCDEFGHIJ...; "), ("Vacation Request", True, "FORMS:Vacation R...; "),
])
def test_selected_forms_text(assistant, name, fitted, text):
    assert assistant.advanced(show=1, has_forms=1, forms=["IPM.Note.A"], forms_name=name, fitted=fitted)[2] == text
    # The number of forms makes no difference
    assert assistant.advanced(show=1, has_forms=1, forms=["IPM.Note.A", "IPM.Note.B"], forms_name=name,
                              fitted=fitted)[2] == text


# Form properties, with the property's type in its tag
AUTHOR, PAGES, COUNT, RATIO, SCALE, COST, DONE, DUE = (0x8001001E, 0x80020003, 0x80030002, 0x80040005, 0x80050004,
                                                       0x80060006, 0x8007000B, 0x80080040)
FL_FULLSTRING, FL_SUBSTRING_IGNORECASE_LOOSE = 0x0, 0x50001
RELOP_GT = 2


def form_property(test, more=False):
    """The RES_COMMENT around the form properties: 0x60000003 4, and 0x6001000B true when there is more than one."""
    return ("COMMENT", test, [(0x60000003, 4), (0x6001000B, int(more))])


def has(tag, test):
    return ("AND", [("EXIST", tag), test])


@pytest.mark.parametrize("prop, test, text", [
    (("Author", AUTHOR, "Smith", None, None), ("CONTENT", FL_SUBSTRING_IGNORECASE_LOOSE, AUTHOR, "Smith"), "Author=Smith"),
    # Split at ";" into a RES_OR, each part as typed
    (("Author", AUTHOR, "Smith; Jones", None, None),
     ("OR", [("CONTENT", FL_SUBSTRING_IGNORECASE_LOOSE, AUTHOR, "Smith"),
             ("CONTENT", FL_SUBSTRING_IGNORECASE_LOOSE, AUTHOR, " Jones")]), "Author=Smith; Jones"),
    (("Pages", PAGES, "12", 0, None), ("PROPERTY", RELOP_LT, PAGES, 12), "Pages Less Than 12"),
    (("Pages", PAGES, "12", 1, None), ("PROPERTY", RELOP_EQ, PAGES, 12), "Pages Equal To 12"),
    (("Pages", PAGES, "12", 2, None), ("PROPERTY", RELOP_GT, PAGES, 12), "Pages Greater Than 12"),
    (("Count", COUNT, "7", 1, None), ("PROPERTY", RELOP_EQ, COUNT, 7), "Count Equal To 7"),
    (("Cost", COST, "2.50", 0, None), ("PROPERTY", RELOP_LT, COST, 25000), "Cost Less Than 2.5"),
    (("Cost", COST, "2.50", 1, None), ("PROPERTY", RELOP_EQ, COST, 25000), "Cost Equal To 2.5"),
    (("Done", DONE, True, 0, None), ("PROPERTY", RELOP_NE, DONE, 0), "Done=Yes"),
    (("Done", DONE, True, 1, None), ("PROPERTY", RELOP_EQ, DONE, 0), "Done=No"),
    # A date is taken at local midnight (the harness's local time is UTC)
    (("Due", DUE, filetime(1997, 3, 15, 13, 45), 0, None), ("PROPERTY", RELOP_LT, DUE, filetime(1997, 3, 15)),
     "Due Before 3/15/97"),
    (("Due", DUE, filetime(1997, 3, 15, 13, 45), 1, None), ("PROPERTY", RELOP_GE, DUE, filetime(1997, 3, 15)),
     "Due After 3/15/97"),
    # A property with a list of values: text matches exactly; a number is found by its display name
    (("Colour", AUTHOR, "Red; Green", None, ()),
     ("OR", [("CONTENT", FL_FULLSTRING, AUTHOR, "Red"), ("CONTENT", FL_FULLSTRING, AUTHOR, " Green")]),
     "Colour=Red;  Green"),
    (("Level", PAGES, "high", None, (("Low", 10), ("High", 30))), ("PROPERTY", RELOP_EQ, PAGES, 30), "Level=High"),
    (("Level", PAGES, "Low; High", None, (("Low", 10), ("High", 30))),
     ("OR", [("PROPERTY", RELOP_EQ, PAGES, 10), ("PROPERTY", RELOP_EQ, PAGES, 30)]), "Level=Low; High"),
])
def test_form_property(assistant, prop, test, text):
    assert assistant.advanced(properties=[prop]) == (advanced(form_property(has(prop[1], test))), 0, text + "; ")


@pytest.mark.parametrize("tag, value, expected", [(RATIO, "1.5", 1.5), (SCALE, "0.25", 0.25)])
@pytest.mark.parametrize("choice", [0, 1, 2])
def test_form_property_decimal(assistant, tag, value, expected, choice):
    """A decimal is wrapped in a RES_COMMENT with the value typed and 0x68030003, the comparison's index. Equal To
    is a range of the value plus and minus its size times 0.0000005."""
    import struct

    restriction, _, text = assistant.advanced(properties=[("Ratio", tag, value, choice, None)])
    inner = restriction[1][1][1][1]
    assert inner[0] == "COMMENT" and inner[2] == [(tag, expected), (0x68030003, choice)]
    single = (lambda x: struct.unpack("<f", struct.pack("<f", x))[0]) if tag == SCALE else (lambda x: x)
    low, high = single(expected - expected * 5e-7), single(expected + expected * 5e-7)
    assert inner[1] == {0: ("PROPERTY", RELOP_LT, tag, expected), 2: ("PROPERTY", RELOP_GT, tag, expected),
                        1: ("AND", [("PROPERTY", RELOP_GT, tag, low), ("PROPERTY", RELOP_LT, tag, high)])}[choice]
    assert text == "Ratio %s %s; " % (("Less Than", "Equal To", "Greater Than")[choice], value)


@pytest.mark.parametrize("tag, value, low, high", [
    (RATIO, "0", 0.0, 0.0), (RATIO, "-2", -2.000001, -1.999999), (SCALE, "0", 0.0, 0.0),
    # PT_FLOAT multiplies by 0.9999995 and 1.0000005, so a negative value's limits are the wrong way round
    (SCALE, "-2", -1.9999990463256836, -2.0000009536743164)])
def test_form_property_decimal_zero_and_negative(assistant, tag, value, low, high):
    restriction, _, _ = assistant.advanced(properties=[("Ratio", tag, value, 1, None)])
    assert restriction[1][1][1][1][1] == ("AND", [("PROPERTY", RELOP_GT, tag, low), ("PROPERTY", RELOP_LT, tag, high)])


def test_form_properties_combined(assistant):
    author = ("Author", AUTHOR, "Smith", None, None)
    pages = ("Pages", PAGES, "3", 1, None)
    # Two or more: a RES_AND of each, in the form's order, and 0x6001000B true
    assert assistant.advanced(properties=[author, pages]) == (advanced(form_property(("AND", [
        has(AUTHOR, ("CONTENT", FL_SUBSTRING_IGNORECASE_LOOSE, AUTHOR, "Smith")),
        has(PAGES, ("PROPERTY", RELOP_EQ, PAGES, 3))]), more=True)), 0, "Author=Smith; Pages Equal To 3; ")
    # A property left off adds nothing; with none on there is no restriction
    assert assistant.advanced(properties=[author, pages[:2] + (None,) + pages[3:]])[0] == advanced(
        form_property(has(AUTHOR, ("CONTENT", FL_SUBSTRING_IGNORECASE_LOOSE, AUTHOR, "Smith"))))
    assert assistant.advanced(properties=[pages[:2] + (None,) + pages[3:]]) == (None, 0, "")
    # After the selected forms, before the other boxes; "Show properties of" makes no difference
    restriction, _, _ = assistant.advanced(show=1, has_forms=1, forms=["IPM.Note.A"], forms_name="A", unread=1,
                                           properties=[author])
    assert [part[0] for part in restriction[1][1]] == ["COMMENT", "COMMENT", "BITMASK"]
    assert restriction[1][1][1] == form_property(has(AUTHOR, ("CONTENT", FL_SUBSTRING_IGNORECASE_LOOSE, AUTHOR,
                                                                "Smith")))
    for show in (2, 3):
        assert assistant.advanced(show=show, properties=[author])[0] == advanced(
            form_property(has(AUTHOR, ("CONTENT", FL_SUBSTRING_IGNORECASE_LOOSE, AUTHOR, "Smith"))), show=show)


def test_form_property_value_not_in_its_list(assistant):
    """A number with a list of values whose text matches none of them: the restriction can't be made."""
    from windowsharness.emu import EmuError

    with pytest.raises(EmuError, match="0x80004005"):
        assistant.advanced(properties=[("Level", PAGES, "Huge", None, (("Low", 10), ("High", 30)))])


# ----- provider, profile and state --------------------------------------------------------------------------
EXCHANGE_PRIVATE = bytes.fromhex("5494a1c0297f101ba58708002b2a2517")
STORE_ID = bytes(20) + b"STORE"  # longer than 20 bytes


@pytest.mark.parametrize("actions, exchange, needed", [
    ([{"type": "OP_DEFER_ACTION", "data": b"x"}], False, True),
    ([{"type": "OP_MOVE", "store": STORE_ID, "folder": b"F"}], True, False),
    ([{"type": "OP_COPY", "store": STORE_ID, "folder": b"F"}], True, False),
    ([{"type": "OP_MOVE", "store": STORE_ID, "folder": b"F"}], False, True),  # a store that isn't a mailbox
    ([{"type": "OP_MOVE", "store": b"SHORT", "folder": b"F"}], True, True),  # 20 bytes or fewer
    ([{"type": "OP_REPLY"}, {"type": "OP_DELETE"}], True, False),
])
def test_client_only(assistant, actions, exchange, needed):
    from windowsharness.mapi import StoreSpec

    store = StoreSpec(entry_id=STORE_ID, name="S", exchange=exchange)
    assert assistant.client_only(actions, [store]) is needed


GUID = "0123456789ABCDEF0123456789ABCDEF"


@pytest.mark.parametrize("provider, expected", [
    ("MSFT:TDX Rules", (True, True, False)),
    ("MSFT:TDX Rules" + GUID, (True, True, True)),
    ("MSFT:TDX Rules" + "F" * 32, (False, True, True)),
    ("MSFT:TDX Rules" + GUID.lower(), (False, True, True)),
    ("MSFT:TDX Rules" + GUID + "X", (False, True, True)),
    ("msft:tdx rules", (False, False, False)),
    ("MSFT:TDX OOF Rules", (False, False, False)),
    ("RuleOrganizer", (False, False, False)),
])
def test_rule_belongs_to_profile(assistant, provider, expected):
    assert assistant.belongs(provider, "MSFT:TDX Rules", GUID) == expected


def test_suffix_exit_level_and_profile(assistant):
    assert assistant.suffix(bytes(range(0xA0, 0xB0))) == b"A0A1A2A3A4A5A6A7A8A9AAABACADAEAF\0"
    assert assistant.suffix(None) == b" " * 32 + b"\0"
    assert [assistant.exit_level(s, True) for s in (1, 0x11, 0x15)] == [0x11, 0x11, 0x15]
    assert [assistant.exit_level(s, False) for s in (1, 0x11, 0x15)] == [1, 1, 5]
    made = assistant.profile_guid({})
    assert len(made[0x60020048]) == 16 and made[0x6001000B]
    kept = {0x60020048: bytes(range(16)), 0x6001000B: False}
    assert {k: assistant.profile_guid(kept)[k] for k in kept} == kept


def test_saving_rules(assistant):
    from windowsharness.mapi import StoreSpec

    store = StoreSpec(entry_id=b"STORE", name="Mailbox", default=True, exchange=True)
    rules = assistant.open_rules(store, bytes.fromhex(GUID))
    assistant.add_rule(rules, 0x32, 0xD, 2, "MSFT:TDX OOF Rules", None, [{"type": "OP_OOF_REPLY", "entry_id": b"T"}])
    assistant.add_rule(rules, 7, 0x11, 0, "MSFT:TDX Rules", ("CONTENT", 0x50001, PR_SUBJECT, "x"), [{"type": "OP_DELETE"}])
    ((flags, rows),) = assistant.save_rules(rules)
    assert flags == 0 and [kind for kind, _ in rows] == ["add", "add"]
    # PR_RULE_SEQUENCE, PR_RULE_STATE, PR_RULE_USER_FLAGS, PR_RULE_CONDITION, PR_RULE_ACTIONS, PR_RULE_PROVIDER
    assert all(set(props) == {0x66760003, 0x66770003, 0x66780003, 0x667900FD, 0x668000FE, 0x6681001E} for _, props in rows)
    oof = next(props for _, props in rows if props[0x6681001E] == "MSFT:TDX OOF Rules")
    assert (oof[0x66760003], oof[0x66770003], oof[0x66780003], oof[0x667900FD]) == (0x32, 0xD, 2, None)


# ----- deferred actions -------------------------------------------------------------------------------------
OTHER = "F" * 32
DEFERRED_ACTION = "IPC.Microsoft Exchange 4.0.Deferred Action"
PR_RULE_ID, PR_RULE_STATE, PR_RULE_PROVIDER = 0x66740014, 0x66770003, 0x6681001E


def mailbox(*rules):
    from windowsharness.mapi import StoreSpec

    return StoreSpec(entry_id=b"STORE", name="Mailbox", default=True, exchange=True, server_rules=[
        {PR_RULE_ID: rule_id, PR_RULE_STATE: state, PR_RULE_PROVIDER: provider, 0x66760003: 10,
         0x667900FD: ("CONTENT", 0x50001, PR_SUBJECT, "x"), 0x668000FE: (1, [{"type": "OP_DELETE"}])}
        for rule_id, state, provider in rules])


def deferred_row(provider, days_before_limit, rule_ids, message_class=DEFERRED_ACTION):
    import struct
    return {0x001A001E: message_class, 0x66460102: b"ORIG", 0x0FFF0102: b"DAM", 0x66510102: b"FOLDER-INBOX",
            0x66740014: rule_ids[0], 0x6681001E: provider, 0x6647000B: True,
            0x30070040: filetime(1995, 11, 2) - days_before_limit * 864000000000,
            0x66750102: b"".join(struct.pack("<Q", i) for i in rule_ids)}


@pytest.mark.parametrize("provider, days, full_scan, turned_off", [
    ("MSFT:TDX Rules" + OTHER, 30, True, [5, 7]),  # another profile's, older than the limit
    ("MSFT:TDX OOF Rules" + OTHER, 30, True, [5, 7]),
    ("MSFT:TDX Rules" + OTHER, -30, True, []),  # newer
    ("MSFT:TDX Rules" + OTHER, 30, False, []),  # not a full scan
    ("RuleOrganizer", 30, True, []),
])
def test_another_profiles_old_deferred_actions(assistant, provider, days, full_scan, turned_off):
    from windowsharness import mapi

    store = mailbox((5, 1, "MSFT:TDX Rules" + OTHER), (6, 1, "MSFT:TDX Rules" + OTHER), (7, 3, "RuleOrganizer"))
    assert assistant.handle_deferred(store, bytes.fromhex(GUID), deferred_row(provider, days, [5, 7]), full_scan) == 0
    assert assistant.limit == filetime(1995, 11, 2)  # the harness's clock says 1996-01-01: 60 days before
    states = {r[PR_RULE_ID]: r[PR_RULE_STATE] for r in store.server_rules}
    # Only ST_ENABLED is cleared, whatever the listed rule's provider
    assert states == {5: 0 if 5 in turned_off else 1, 6: 1, 7: 2 if 7 in turned_off else 3}
    deleted = [a for a in mapi.actions(assistant.emu) if a[0] == "DeleteMessages"]
    assert deleted == ([("DeleteMessages", "Deferred Action", [b"DAM"], 0)] if turned_off else [])


@pytest.fixture
def personal_store():
    from windowsharness.mapi import StoreSpec
    return StoreSpec(entry_id=bytes(20) + b"PST", name="Personal", folders={b"PST-F": "Archive"})


def deferred(assistant, actions, stores=(), message_class=DEFERRED_ACTION, registry=None):
    """Handle this profile's deferred action message whose PR_CLIENT_ACTIONS are `actions`, each from rule 9.
    Returns rule 9's state, what was done to messages, and the error the run stopped with, if any."""
    from windowsharness import mapi

    store = mailbox((9, 1, "MSFT:TDX Rules" + GUID))
    messages = {b"DAM": {mapi.PR_CLIENT_ACTIONS: (1, [{**a, "rule_id": 9} for a in actions]), 0x0FFF0102: b"DAM"},
                b"ORIG": {0x0FFF0102: b"ORIG", PR_SUBJECT: "Hi", 0x0E090102: b"FOLDER-INBOX"}}
    error = None
    try:
        assistant.handle_deferred(store, bytes.fromhex(GUID), deferred_row("MSFT:TDX Rules" + GUID, -30, [9], message_class),
                                  messages=messages, stores=stores, registry=registry)
    except Exception as e:  # noqa: BLE001 - reported to the test
        error = e
    return store.server_rules[0][PR_RULE_STATE], mapi.actions(assistant.emu), error


def test_client_side_copy_and_move(assistant, personal_store):
    state, done, error = deferred(assistant, [{"type": "OP_COPY", "store": personal_store.entry_id, "folder": b"PST-F"}],
                                  [personal_store])
    assert error is None and state == 1
    assert [a[:2] for a in done] == [("copy", "Archive"), ("DeleteMessages", "Deferred Action")]
    state, done, error = deferred(assistant, [{"type": "OP_MOVE", "store": personal_store.entry_id, "folder": b"PST-F"}],
                                  [personal_store])
    assert error is None and state == 1
    # SetReadFlag(CLEAR_NRN_PENDING), then the original is deleted from its folder
    assert done[1:] == [("SetReadFlag", 0x40), ("DeleteMessages", "Inbox", [b"ORIG"], 0),
                        ("DeleteMessages", "Deferred Action", [b"DAM"], 0)]


def test_custom_action(assistant):
    from windowsharness import mapi

    mapi.install_custom_action_dll("RULEACT.DLL", 3)
    registry = {(0x80000002, "SOFTWARE\\Microsoft\\Exchange\\Client\\Custom Actions"):  # HKEY_LOCAL_MACHINE
                {"Print it": (1, b"4.0;C:\\EXCHANGE\\RULEACT.DLL;3\0")}}
    state, done, error = deferred(assistant, [{"type": "OP_DEFER_ACTION", "data": b"p=       8Print it;/copies=2\0"}],
                                  registry=registry)
    assert error is None and state == 1
    calls = [e for e in assistant.emu.events if str(e[0]).startswith("CustomAction::")]
    assert [c[0] for c in calls] == ["CustomAction::QueryInterface", "CustomAction::Install", "CustomAction::Run",
                                     "CustomAction::Uninstall"]
    assert calls[1][1] == 2 and calls[2][2:] == ("/copies=2", 4, b"ORIG")
    assert done == [("DeleteMessages", "Deferred Action", [b"DAM"], 0)]


@pytest.mark.parametrize("action", [{"type": "OP_REPLY"},
                                    {"type": "OP_DEFER_ACTION", "data": b"p=       7Missing;x\0"}])
def test_failed_client_action_marks_the_rule(assistant, action):
    from windowsharness import mapi

    state, done, error = deferred(assistant, [action])
    # ST_ERROR is added and saved at once as a ROW_MODIFY
    assert (state, error) == (0x3, None)
    assert mapi.server_rule_changes(assistant.emu) == [(0, [("modify", {PR_RULE_ID: 9, PR_RULE_STATE: 3})])]


def test_other_deferred_messages_are_left(assistant):
    state, done, error = deferred(assistant, [{"type": "OP_REPLY"}], message_class="IPC.Note")
    assert (state, done, error) == (1, [], None)


# ----- starting as Outlook starts it, and the two windows ---------------------------------------------------
DEFERRED_ERROR = "IPC.Microsoft Exchange 4.0.Deferred Error"
PR_RULE_ERROR, PR_DAM_BACK_PATCHED, PR_ENTRYID, PR_MESSAGE_FLAGS = 0x66480003, 0x6647000B, 0x0FFF0102, 0x0E070003
PR_PROFILE_TRANSPORT_FLAGS, TRANSPORT_DOWNLOAD = 0x66050003, 0x1
# The original message, with what an alert reads (PR_SENDER_NAME, PR_SUBJECT, PR_MESSAGE_DELIVERY_TIME,
# PR_STORE_ENTRYID, PR_ENTRYID) and what Read gives the form (PR_PARENT_ENTRYID, PR_MESSAGE_FLAGS, PR_MSG_STATUS,
# PR_ACCESS, PR_MESSAGE_CLASS)
ORIGINAL = {PR_ENTRYID: b"ORIG", 0x0C1A001E: "Someone", PR_SUBJECT: "Hi", 0x0E060040: filetime(1995, 12, 30, 14, 5),
            0x0FFB0102: b"STORE", 0x0E090102: b"FOLDER-INBOX", PR_MESSAGE_FLAGS: 1, 0x0E170003: 0, 0x0FF40003: 3,
            0x001A001E: "IPM.Note"}


def own_row(entry_id, rule_id=9, message_class=DEFERRED_ACTION, props=None):
    """A row of this profile's in the Deferred Action Folder."""
    return {**deferred_row("MSFT:TDX Rules" + GUID, -30, [rule_id], message_class), PR_ENTRYID: entry_id, **(props or {})}


def action_message(entry_id, actions):
    from windowsharness import mapi

    return {mapi.PR_CLIENT_ACTIONS: (1, [{**a, "rule_id": 9} for a in actions]), PR_ENTRYID: entry_id}


def start(assistant, rows=(), messages=None, rules=((9, 1, "MSFT:TDX Rules" + GUID),), stores=(), **kwargs):
    store = mailbox(*rules)
    store.deferred_actions = list(rows)
    assert assistant.start([store, *stores], bytes.fromhex(GUID), messages=messages, **kwargs) == 0
    return store


def test_start_up(assistant):
    from windowsharness import user32

    emu = assistant.emu
    start(assistant)
    events = [e for e in emu.events if e[0] not in ("GetProcAddress",)]
    # The stores table, with PR_MDB_PROVIDER, PR_INSTANCE_KEY, PR_ENTRYID and PR_DEFAULT_STORE, is watched
    assert ("IMAPITable::SetColumns", ["0x34140102", "0xff60102", "0xfff0102", "0x3400000b"]) in events
    # The mailbox (PR_MDB_PROVIDER is the Exchange private store) is opened, then its Deferred Action Folder
    assert ("IMAPISession::OpenMsgStore", b"STORE".hex(), 0x2D) in events
    assert ("IMsgStore::OpenEntry", b"FOLDER-DAF".hex()) in events
    # Two hidden modeless windows, each registered with Outlook
    assert [e[1] for e in events if e[0] == "CreateDialog"] == ["#209", "#210"]
    assert len([e for e in events if e[0] == "IExchExtCallback::RegisterModeless"]) == 2
    assert assistant.window(0) and assistant.window(1)
    assert not user32.windows(emu)[assistant.window(0)].visible and not user32.windows(emu)[assistant.window(1)].visible
    # The folder is read on a 750 ms timer of the hidden "DafProcessorClass" window
    assert list(user32._state(emu)["timers"].values()) == [750]


@pytest.mark.parametrize("count, ticks, reads", [(0, 1, 1), (1, 2, 2), (50, 51, 2), (51, 52, 3), (120, 121, 4)])
def test_start_up_handles_one_message_per_tick(assistant, count, ticks, reads):
    """One message per tick of the timer, reading the table 50 rows at a time, until a read gives none."""
    from windowsharness import mapi

    emu = assistant.emu
    rows = [own_row(b"D%d" % i) for i in range(count)]
    start(assistant, rows, {b"D%d" % i: action_message(b"D%d" % i, []) for i in range(count)})
    n = len(emu.api_log)
    assert assistant.pump(200) == ticks
    assert [c.args[1] for c in emu.api_log[n:] if c.name == "IMAPITable::QueryRows"] == [50] * reads
    assert len(mapi.actions(emu)) == count


def test_a_failed_action_is_listed_in_rules_in_error(assistant):
    from windowsharness import mapi

    emu = assistant.emu
    missing = {"type": "OP_DEFER_ACTION", "data": b"p=       7Missing;x\0"}
    store = start(assistant, [own_row(b"DAM")], {b"DAM": action_message(b"DAM", [missing])})
    assistant.pump()
    assert store.server_rules[0][PR_RULE_STATE] == 0x3
    assert mapi.server_rule_changes(emu) == [(0, [("modify", {PR_RULE_ID: 9, PR_RULE_STATE: 3})])]
    # The rule is listed by its description, selected, and the window is shown; no message box
    assert assistant.rules_in_error() == (["SUBJECT:x"], 0, "Failed to perform client side action", True)
    assert emu.messages == []


@pytest.mark.parametrize("code, text", [(6, "Folder to move/copy to does not exist"),
                                        (10, "Unable to locate reply template"), (15, "Changed"), (0, ""), (99, "")])
def test_deferred_error_is_listed(assistant, code, text):
    from windowsharness import mapi

    store = start(assistant, [own_row(b"DAM", message_class=DEFERRED_ERROR, props={PR_RULE_ERROR: code})])
    assistant.pump()
    assert assistant.rules_in_error() == (["SUBJECT:x"], 0, text, True)
    # The rule itself is left as it is, and the message is deleted
    assert store.server_rules[0][PR_RULE_STATE] == 1 and mapi.server_rule_changes(assistant.emu) == []
    assert mapi.actions(assistant.emu) == [("DeleteMessages", "Deferred Action", [b"DAM"], 0)]


def test_rules_in_error_lists_a_rule_once(assistant):
    from windowsharness import mapi

    errors = [own_row(b"A", 9, DEFERRED_ERROR, {PR_RULE_ERROR: 6}), own_row(b"B", 9, DEFERRED_ERROR, {PR_RULE_ERROR: 7})]
    start(assistant, errors)
    assistant.pump()
    assert assistant.rules_in_error() == (["SUBJECT:x"], 0, "Folder to move/copy to does not exist", True)
    # Two rules: the newest is selected
    errors = [own_row(b"A", 9, DEFERRED_ERROR, {PR_RULE_ERROR: 6}), own_row(b"B", 8, DEFERRED_ERROR, {PR_RULE_ERROR: 10})]
    start(assistant, errors, rules=((9, 1, "MSFT:TDX Rules" + GUID), (8, 1, "MSFT:TDX Rules" + GUID)))
    assistant.pump()
    assert assistant.rules_in_error() == (["SUBJECT:x", "SUBJECT:x"], 1, "Unable to locate reply template", True)
    # A rule that isn't in the rules table isn't listed, but its message is deleted
    start(assistant, [own_row(b"A", 4, DEFERRED_ERROR, {PR_RULE_ERROR: 6})])
    assistant.pump()
    assert assistant.rules_in_error() == ([], -1, "", False)
    assert mapi.actions(assistant.emu) == [("DeleteMessages", "Deferred Action", [b"A"], 0)]


@pytest.mark.parametrize("button, answer, listed, removed", [
    (1009, 6, ["SUBJECT:x"], True),  # Delete Rule, Yes
    (1009, 7, ["SUBJECT:x", "SUBJECT:x"], False),  # Delete Rule, No
    (2, None, [], False),  # Close
])
def test_rules_in_error_buttons(assistant, button, answer, listed, removed):
    from windowsharness import mapi, user32

    emu = assistant.emu
    errors = [own_row(b"A", 9, DEFERRED_ERROR, {PR_RULE_ERROR: 6}), own_row(b"B", 8, DEFERRED_ERROR, {PR_RULE_ERROR: 10})]
    start(assistant, errors, rules=((9, 1, "MSFT:TDX Rules" + GUID), (8, 1, "MSFT:TDX Rules" + GUID)))
    assistant.pump()
    emu.message_answers = {"delete the rule": answer} if answer else {}
    try:
        window = assistant.window(1)
        user32.send(emu, window, 0x0111, button, user32.GetDlgItem(emu, window, button))  # WM_COMMAND
    finally:
        emu.message_answers = {}
    assert assistant.listed(1, 0x3F0)[0] == listed
    assert user32.windows(emu)[window].visible == (button != 2)
    # Delete Rule removes the selected rule (8) from the server
    assert mapi.server_rule_changes(emu) == ([(0, [("remove", {PR_RULE_ID: 8})])] if removed else [])
    if button == 1009:
        assert emu.messages[-1] == "Are you sure you wish to delete the rule?"


ALERT = {"type": "OP_DEFER_ACTION", "data": b"nT=     8ding.wav;Hello\0"}


def sounds(emu):
    return emu.state.get("sounds_played", [])


@pytest.mark.parametrize("data, listed", [(b"nT=     8ding.wav;Hello\0", True), (b"nT=     0;Hello\0", True),
                                          (b"nF=     8ding.wav;Hello\0", False)])
def test_alert_at_start_up(assistant, data, listed):
    from windowsharness import mapi, user32

    emu = assistant.emu
    alert = {"type": "OP_DEFER_ACTION", "data": data}
    start(assistant, [own_row(b"DAM")], {b"DAM": action_message(b"DAM", [alert]), b"ORIG": ORIGINAL})
    assistant.pump()
    # Found at start-up: no sound. With T, the sender is listed (cut to fit its column, which "Someone" does in the list box's font) and the text shown
    assert sounds(emu) == []
    assert assistant.listed(0, 0x3EB) == ((["Someone"], 0) if listed else ([], -1))
    window = assistant.window(0)
    assert user32.windows(emu)[user32.GetDlgItem(emu, window, 1004)].text == (b"Hello" if listed else b"")
    assert user32.windows(emu)[window].visible == listed
    assert mapi.actions(emu) == [("DeleteMessages", "Deferred Action", [b"DAM"], 0)]


def test_alert_when_a_message_arrives(assistant):
    from windowsharness import mapi

    emu = assistant.emu
    start(assistant, messages={b"DAM": action_message(b"DAM", [ALERT]), b"ORIG": ORIGINAL})
    assistant.pump()
    assert sounds(emu) == []
    assistant.deferred_table().notify_row_added(emu, own_row(b"DAM"))
    # Handled at once: the sound is played asynchronously (SND_ASYNC)
    assert sounds(emu) == [("ding.wav", 1)]
    assert assistant.listed(0, 0x3EB) == (["Someone"], 0)
    assert mapi.actions(emu) == [("DeleteMessages", "Deferred Action", [b"DAM"], 0)]


@pytest.mark.parametrize("version, played", [(0x030A, True), (1, True), (0, False)])
def test_alert_sound_needs_a_winmm_version(assistant, version, played):
    """The sound is played only when winmm.dll's mmsystemGetVersion isn't 0. The message is listed either way."""
    emu = assistant.emu
    start(assistant, messages={b"DAM": action_message(b"DAM", [ALERT]), b"ORIG": ORIGINAL})
    assistant.pump()
    emu.state["winmm_version"] = version
    try:
        assistant.deferred_table().notify_row_added(emu, own_row(b"DAM"))
        assistant.pump()
    finally:
        emu.state.pop("winmm_version")
    assert sounds(emu) == ([("ding.wav", 1)] if played else [])
    assert assistant.listed(0, 0x3EB)[0] == ["Someone"]


def test_alert_without_its_original(assistant):
    start(assistant, [own_row(b"DAM")], {b"DAM": action_message(b"DAM", [ALERT])})
    assistant.pump()
    assert assistant.listed(0, 0x3EB) == ([], -1) and assistant.rules_in_error()[0] == []


def test_alerts_for_the_same_message_are_both_listed(assistant):
    second = {"type": "OP_DEFER_ACTION", "data": b"nT=     0;Again\0"}
    start(assistant, [own_row(b"A"), own_row(b"B")],
          {b"A": action_message(b"A", [ALERT]), b"B": action_message(b"B", [second]), b"ORIG": ORIGINAL})
    assistant.pump()
    assert assistant.listed(0, 0x3EB) == (["Someone", "Someone"], 1)


@pytest.mark.parametrize("event, entry_id, kept", [(0x8, b"ORIG", False), (0x20, b"ORIG", False), (0x8, b"OTHER", True)])
def test_new_item_leaves_when_its_message_is_deleted_or_moved(assistant, event, entry_id, kept):
    import struct

    from windowsharness import mapi

    emu = assistant.emu
    start(assistant, [own_row(b"DAM")], {b"DAM": action_message(b"DAM", [ALERT]), b"ORIG": ORIGINAL})
    assistant.pump()
    advised = [e for e in emu.events if e[0] == "IMsgStore::Advise"]
    assert advised[-1][1:] == (b"ORIG", "0x28")  # fnevObjectDeleted | fnevObjectMoved, on the original
    # An OBJECT_NOTIFICATION: for a move, the new entry ID and parent, then the old ones
    eid, parent, new = emu.alloc_bytes(entry_id), emu.alloc_bytes(b"FOLDER-INBOX"), emu.alloc_bytes(b"MOVED")
    body = (struct.pack("<9I", 5, new, 5, 12, parent, len(entry_id), eid, 12, parent) if event == 0x20
            else struct.pack("<5I", len(entry_id), eid, 5, 12, parent))
    n = emu.alloc(64)
    emu.write(n, struct.pack("<II", event, 0) + body + bytes(56 - len(body)))
    for _, mask, sink in list(mapi.store_sinks(emu)):
        if mask & event:
            emu.call(emu.u32(emu.u32(sink) + 12), sink, 1, n)
    assert assistant.listed(0, 0x3EB)[0] == (["Someone"] if kept else [])


@pytest.mark.parametrize("event", ["added", "changed", "reload"])
def test_later_reads(assistant, event):
    """TABLE_ROW_ADDED handles the new row; TABLE_CHANGED and TABLE_RELOAD read the whole folder again, at once.
    Only a whole-folder read gives up on another profile's old rules."""
    from windowsharness import mapi

    emu = assistant.emu
    store = start(assistant, rules=((5, 1, "MSFT:TDX Rules" + OTHER), (9, 1, "MSFT:TDX Rules" + GUID)),
                  messages={b"DAM": action_message(b"DAM", [ALERT]), b"ORIG": ORIGINAL})
    assistant.pump()
    table = assistant.deferred_table()
    rows = [own_row(b"DAM"), {**deferred_row("MSFT:TDX Rules" + OTHER, 30, [5]), PR_ENTRYID: b"OLD"}]
    if event == "added":
        for row in rows:
            table.notify_row_added(emu, row)
    else:
        table.rows.extend(rows)
        table.notify(emu, mapi.TABLE_CHANGED if event == "changed" else mapi.TABLE_RELOAD)
    assert assistant.pump() == 0
    assert sounds(emu) == [("ding.wav", 1)]
    assert {r[PR_RULE_ID]: r[PR_RULE_STATE] for r in store.server_rules} == {5: 1 if event == "added" else 0, 9: 1}


@pytest.mark.parametrize("dropped", [None, 0x66750102, 0x30070040, 0x001A001E])  # PR_RULE_IDS, PR_CREATION_TIME
def test_a_new_row_needs_all_ten_columns(assistant, dropped):
    """A TABLE_ROW_ADDED whose row hasn't all ten columns is ignored."""
    from windowsharness import mapi

    emu = assistant.emu
    start(assistant, messages={b"DAM": action_message(b"DAM", [ALERT]), b"ORIG": ORIGINAL})
    assistant.pump()
    table = assistant.deferred_table()
    columns = table.columns
    table.columns = [c for c in columns if c != dropped]
    try:
        table.notify_row_added(emu, own_row(b"DAM"))
    finally:
        table.columns = columns
    assistant.pump()
    assert sounds(emu) == ([] if dropped else [("ding.wav", 1)])
    assert mapi.actions(emu) == ([] if dropped else [("DeleteMessages", "Deferred Action", [b"DAM"], 0)])


@pytest.mark.parametrize("message_class, forms", [("IPM.Note", True), ("IPM.Note.Custom", True),
                                                  ("IPM.Note", False), ("IPM.Note.Custom", False)])
def test_read_opens_the_message_in_its_form(assistant, message_class, forms):
    """Read: IMAPIFormMgr::LoadForm for the message's class, then IMAPIForm::DoVerb with verb 0 (open). With no
    form for the class, IPM is tried, and then a message is shown."""
    from windowsharness import user32

    emu = assistant.emu
    start(assistant, [own_row(b"DAM")], {b"DAM": action_message(b"DAM", [ALERT]),
                                         b"ORIG": {**ORIGINAL, PR_MESSAGE_CLASS: message_class}})
    assistant.pump()
    emu.state["no_forms"] = not forms
    window = assistant.window(0)
    n, messages = len(emu.events), len(emu.messages)
    try:
        user32.send(emu, window, 0x0111, 1002, user32.GetDlgItem(emu, window, 1002))  # WM_COMMAND, Read
    finally:
        emu.state.pop("no_forms", None)
    events = [e for e in emu.events[n:] if "Form" in e[0] or e[0] in ("IMsgStore::Advise", "IMsgStore::Unadvise")]
    IID_IMAPIForm = "2703020000000000c000000000000046"
    # flags 8, status 0, PR_MESSAGE_FLAGS 1 (read), with a message site, the message and a view context
    load = ("IMAPIFormMgr::LoadForm", message_class, 8, 0, 1, True, True, True, IID_IMAPIForm)
    if forms:
        assert events == [load, ("IMAPIForm::QueryInterface", "2a030200" + IID_IMAPIForm[8:]), ("IMAPIForm::Advise",),
                          ("IMsgStore::Advise", b"ORIG", "0x28"), ("IMAPIForm::DoVerb", 0, False, window),
                          ("IMAPIForm::Unadvise", 1), ("IMsgStore::Unadvise", 2)]
        assert len(emu.messages) == messages
    else:
        assert [e[1] for e in events if e[0] == "IMAPIFormMgr::LoadForm"] == [message_class, "IPM"]
        assert emu.messages[messages:] == ["The action could not be completed."]
    assert assistant.listed(0, 0x3EB)[0] == ["Someone"]  # the item stays listed


PR_INSTANCE_KEY, PR_DEFAULT_STORE, PR_MDB_PROVIDER = 0x0FF60102, 0x3400000B, 0x34140102
MSPST_UID_PROVIDER = bytes.fromhex("4e495441f9bfb80100aa0037d96e0000")
MAILBOX_ROW = {PR_ENTRYID: b"STORE", PR_INSTANCE_KEY: b"STORE", PR_DEFAULT_STORE: 1,
               PR_MDB_PROVIDER: bytes.fromhex("5494a1c0297f101ba58708002b2a2517")}
PST_ROW = {PR_ENTRYID: b"PST", PR_INSTANCE_KEY: b"PST", PR_DEFAULT_STORE: 1, PR_MDB_PROVIDER: MSPST_UID_PROVIDER}


def test_stores_table_changes(assistant):
    """The stores table's TABLE_ROW_ADDED, TABLE_ROW_DELETED and TABLE_ROW_MODIFIED update the extension's store
    list. The mailbox (private store, flag 2) or the default store (8) tells the watcher, which re-reads "back-patched
    only" and, for the mailbox, stops or starts watching its Deferred Action Folder."""
    from windowsharness import mapi
    from windowsharness.mapi import StoreSpec

    emu = assistant.emu
    store = start(assistant, messages={b"DAM": action_message(b"DAM", [ALERT]), b"ORIG": ORIGINAL},
                  stores=[StoreSpec(entry_id=b"PST", name="Personal", folders={})])
    assistant.pump()
    stores, folder = assistant.stores_table(), assistant.deferred_table()
    assert assistant.store_list() == [(b"STORE", 0xA)]
    # Removed: no longer listed, and its folder's new rows are ignored
    n = len(emu.events)
    stores.notify(emu, mapi.TABLE_ROW_DELETED, MAILBOX_ROW)
    assert assistant.store_list() == []
    assert [e[0] for e in emu.events[n:]] == ["IMAPISession::OpenProfileSection"]
    folder.notify_row_added(emu, own_row(b"DAM"))
    assistant.pump()
    assert sounds(emu) == [] and mapi.actions(emu) == []
    # Added again: the folder is read again, one message per tick, as at start-up, so the alert is quiet
    store.deferred_actions = [own_row(b"DAM")]
    stores.notify(emu, mapi.TABLE_ROW_ADDED, MAILBOX_ROW)
    assert assistant.store_list() == [(b"STORE", 0xA)]
    assert assistant.pump() == 2
    assert sounds(emu) == [] and assistant.listed(0, 0x3EB)[0] == ["Someone"]
    assert mapi.actions(emu) == [("DeleteMessages", "Deferred Action", [b"DAM"], 0)]
    # No longer the default store: flag 8 is cleared
    stores.notify(emu, mapi.TABLE_ROW_MODIFIED, {**MAILBOX_ROW, PR_DEFAULT_STORE: 0})
    assert assistant.store_list() == [(b"STORE", 0x2)]
    # Personal folders added as the default store are listed, but not watched as a mailbox
    n = len(emu.events)
    stores.notify(emu, mapi.TABLE_ROW_ADDED, PST_ROW)
    assert assistant.store_list() == [(b"PST", 0x28), (b"STORE", 0x2)]
    assert [e[0] for e in emu.events[n:] if e[0] != "GetProcAddress"] == [
        "IMAPISession::OpenMsgStore", "IMAPISession::OpenProfileSection"]
    # TABLE_CHANGED is ignored
    n = len(emu.events)
    stores.notify(emu, mapi.TABLE_CHANGED)
    assert assistant.store_list() == [(b"PST", 0x28), (b"STORE", 0x2)] and emu.events[n:] == []


COPY = {"type": "OP_COPY", "store": bytes(20) + b"PST", "folder": b"PST-F"}
MOVE = {"type": "OP_MOVE", "store": bytes(20) + b"PST", "folder": b"PST-F"}


@pytest.mark.parametrize("download, mailbox_default, back_patched_only", [
    (False, True, False), (True, True, False), (False, False, False), (True, False, True)])
@pytest.mark.parametrize("when", ["start", "added", "modified"])
@pytest.mark.parametrize("back_patched", [False, True])
@pytest.mark.parametrize("action", ["copy", "move"])
def test_back_patched_only(assistant, download, mailbox_default, back_patched_only, when, back_patched, action):
    """With TRANSPORT_DOWNLOAD in the profile and the mailbox not the default store, only messages whose
    PR_DAM_BACK_PATCHED is true are run, TABLE_ROW_MODIFIED is handled, and OP_MOVE is skipped."""
    from windowsharness import mapi
    from windowsharness.mapi import StoreSpec

    emu = assistant.emu
    personal = StoreSpec(entry_id=bytes(20) + b"PST", name="Personal", folders={b"PST-F": "Archive"},
                         default=not mailbox_default)
    row = own_row(b"DAM", props={PR_DAM_BACK_PATCHED: back_patched})
    store = mailbox((9, 1, "MSFT:TDX Rules" + GUID))
    store.default = mailbox_default
    store.deferred_actions = [row] if when == "start" else []
    profile = {PR_PROFILE_TRANSPORT_FLAGS: TRANSPORT_DOWNLOAD} if download else {}
    assert assistant.start([store, personal], bytes.fromhex(GUID), profile=profile, messages={
        b"DAM": action_message(b"DAM", [COPY if action == "copy" else MOVE]), b"ORIG": ORIGINAL}) == 0
    assistant.pump()
    table = assistant.deferred_table()
    if when == "added":
        table.notify_row_added(emu, row)
    elif when == "modified":
        table.rows.append(row)
        table.notify(emu, mapi.TABLE_ROW_MODIFIED, row)
    done = [a[:2] for a in mapi.actions(emu)]
    runs = (back_patched or not back_patched_only) and (when != "modified" or back_patched_only)
    if not runs:
        assert done == []
    elif action == "move" and back_patched_only:
        assert done == [("DeleteMessages", "Deferred Action")]
    elif action == "move":
        assert done == [("SetProps", PR_MESSAGE_FLAGS), ("copy", "Archive"), ("SetReadFlag", 0x40),
                        ("DeleteMessages", "Inbox"), ("DeleteMessages", "Deferred Action")]
    else:
        assert done == [("SetProps", PR_MESSAGE_FLAGS), ("copy", "Archive"), ("DeleteMessages", "Deferred Action")]


@pytest.mark.parametrize("flags, copied", [(0x1, 0x1), (0x211, 0x11), (0x200, 0)])
def test_copy_keeps_the_message_flags_but_not_a_read_receipt(assistant, flags, copied):
    """The copy is a new message in the target folder that the original is copied to (CopyTo). Its
    PR_MESSAGE_FLAGS are then the original's without MSGFLAG_RN_PENDING."""
    from windowsharness import mapi
    from windowsharness.mapi import StoreSpec

    personal = StoreSpec(entry_id=bytes(20) + b"PST", name="Personal", folders={b"PST-F": "Archive"})
    start(assistant, [own_row(b"DAM")], {b"DAM": action_message(b"DAM", [COPY]),
                                         b"ORIG": {**ORIGINAL, PR_MESSAGE_FLAGS: flags}}, stores=[personal])
    assistant.pump()
    names = [c.name for c in assistant.emu.api_log if c.name.split("::")[-1] in
             ("CreateMessage", "CopyTo", "SetProps", "SaveChanges")]
    assert names == ["IMAPIFolder::CreateMessage", "IMessage::CopyTo", "IMessage::SetProps", "IMessage::SaveChanges"]
    assert mapi.actions(assistant.emu)[0] == ("SetProps", PR_MESSAGE_FLAGS, copied)
