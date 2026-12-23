"""Outlook's import of Outlook Express mail rules (outlookexpress.py): Outlook 2002's own, and Outlook 2002's IMPMAIL.DLL
with the functions of Outlook 2003, 2007 and 2010 that make the rules."""
import importlib
import os

import pytest

from windowsharness import binary, forks, messaging, outlook2002_rules, outlookexpress, realmapi

TABLES = {"2002": 0, "2003": 0x305FF821, "2007": 0x304DDF31, "2010": 0x309E5D21}
RULES_OF_HRIMPORTRULES = 0x34AA2F5F  # where Outlook 2002 has made its list of rules: [ebp-8]
SUBJECT, SENDER, IMPORTANCE = 8, 7, 13  # criteria of Outlook Express 5
DELETE = [(7, 0, None)]
NAMES = {"2002": "Outlook Express rule # 1", "2003": "Outlook Express rule # 1",
         "2007": "Outlook Express or Windows Mail rule # 1", "2010": "Outlook Express or Windows Mail rule # 1"}


@pytest.fixture(scope="module", params=TABLES)
def outlook(request):
    module = importlib.import_module(f"windowsharness.outlook{request.param}_run")
    emu = module.emulator()
    box = module.Mailbox(emu)
    emu.libraries.setdefault("MSVCRT.DLL", messaging.path("2003", "MSVCRT.DLL"))
    emu.libraries["IMPMAIL.DLL"] = os.path.join(binary.CACHE_DIR, "OL2002", "IMPMAIL.DLL")
    contacts = realmapi.create_folder(emu, realmapi.ipm_subtree(emu, box.store), "Contacts", "IPF.Contact")
    return request.param, module, box, contacts


def imported(outlook, rules5=None, rules4=None):
    """The result, Outlook's message, how many contacts were made, and the rules file."""
    version, module, box, contacts = outlook
    emu, table = box.emu, TABLES[version]

    def work(_):
        rules, made = module.Rules(emu), []
        if rules4:
            outlookexpress.rules4(emu, rules4)
        if not table:
            emu.watch(RULES_OF_HRIMPORTRULES, lambda emu: made.append(emu.ptr(emu.reg("ebp") - 8)))
        result, message, folders = outlookexpress.import_rules(
            emu, box.session, {}, contacts, rules5, table, rules.address)
        if made:
            rules = object.__new__(outlook2002_rules.Rules)
            rules.emu, rules.address = emu, made[0]
        return result, message, len(folders.made), rules.save(1000000, outlook2002_rules.EXPORT)[1]

    [(_, found)] = forks.each([0], work, workers=1)
    if isinstance(found, forks.ChildError):
        raise found
    return found


def test_outlook_express_5s_rules_keep_every_word(outlook):
    result, message, contacts, data = imported(outlook, [
        ("Words", [(SUBJECT, 0, outlookexpress.texts("one", "two words"))], DELETE)])
    assert result < 0x80000000 and message.startswith("Rules and Filters were successfully imported.")
    assert not contacts
    assert all(text.encode("utf-16-le") in data for text in ("Words", "one", "two words"))


def test_a_sender_is_made_a_contact(outlook):
    assert imported(outlook, [("From", [(SENDER, 0, "ann@example.com")], DELETE)])[2] == 1


def test_one_unknown_importance_ends_the_import(outlook):
    result, message, _, _ = imported(outlook, [("Importance", [(IMPORTANCE, 0, 3)], DELETE)])
    assert result & 0x80004005 == 0x80004005 and message == "Rules and Filters were not successfully imported."


def test_outlook_express_4s_rules_come_from_the_registry(outlook):
    result, _, _, data = imported(outlook, rules4=[{"Subject": "one two", "Actions": outlookexpress.DELETE}])
    assert result < 0x80000000
    assert all(text.encode("utf-16-le") in data for text in (NAMES[outlook[0]], "one two"))


def test_each_person_in_to_is_made_a_contact(outlook):
    """In Outlook 2010 the first thread waits here for a lock that a thread of its mail store holds."""
    rule = {"To": '"Ann Jones" bob@example.com, carl@example.com', "Actions": outlookexpress.DELETE}
    result, _, contacts, data = imported(outlook, rules4=[rule])
    assert result < 0x80000000 and contacts == 3
    assert all(text.encode("utf-16-le") in data for text in ("Ann Jones", "bob@example.com", "carl@example.com"))
