"""The hidden message Outlook 2002 and later keep their rules in (rulesmessage.py), Outlook 2002's junk filter, and what
Outlook 2003 does with the messages that wait in Cached Exchange Mode.
"""
import importlib
import struct

import pytest
from unicorn import x86_const

from windowsharness import deferredactions, forks, mapi, outlook2002_run, realmapi, registry, rulemessages, serverrules
from windowsharness.rulesmessage import RulesMessage

OWN, IMPORT = 0, 2
STAMPS = {"2002": 1000000, "2003": 1100000, "2007": 1200000, "2010": 0x140000}
# Two rules in the format of Outlook 98: "where my name is in the Cc box" and "sent only to me", with no actions.
OLD = bytes.fromhex(
    "3cd00e00000000000000000000000000000000000100000002000000010000000100000002001e7768657265206d7920"
    "6e616d6520697320696e2074686520436320626f78010000000000000000000000000000000300ffff00000c00435275"
    "6c65456c656d656e74900100000100000000000000010000000180640000000100000000000000010000000180e20000"
    "00000000000f73656e74206f6e6c7920746f206d65010000000000000000000000000000000300018090010000010000"
    "0000000000010000000180640000000100000000000000010000000180c9000000000000000000000000000000943ee9"
    "7300d423c100000000")
# With junk words in the message: mark it as read.
JUNK = bytes.fromhex(
    "40420f000000140300000000000000000000000000000000000000000000000001000000010000000000000001004042"
    "0f00044a0075006e006b000100000000000000000000000000000000000000670000000400ffff00000c004352756c65"
    "456c656d656e74900100000100000000000000010000000180640000000100000000000000010000000180eb00000001"
    "000000000000000c4a0075006e006b002000530065006e00640065007200730001804c01000000000000000000000200"
    "0000000000000000000000000000")


@pytest.fixture(scope="module", params=("2002", "2003", "2007", "2010"))
def storage(request):
    module = importlib.import_module(f"windowsharness.outlook{request.param}_run")
    return RulesMessage(module.Mailbox(module.emulator()), request.param)


def alone(work):
    """The result of `work` in a copy of the process."""
    [(_, result)] = forks.each([0], lambda _: work(), workers=1)
    assert not isinstance(result, forks.ChildError), result
    return result


def own_copy(storage, data=OLD, writer=None):
    rules = storage.rules.Rules(storage.emu)
    assert rules.load(data, IMPORT)[0] == 0
    storage.emu.put_u32(rules.address + 0x4C, writer or STAMPS[storage.version])
    return rules.save(STAMPS[storage.version], OWN)[1]


def only(storage, *versions):
    if storage.version not in versions:
        pytest.skip("not in this version")


def test_without_a_message_there_are_no_rules_and_none_is_made(storage):
    only(storage, "2002", "2003")
    error, count, messages = alone(lambda: (lambda e, r: (e, r.count, storage.streams()))(*storage.load()))
    assert (error, count, messages) == (1, 0, [])


def test_the_rules_of_an_older_version_go_into_a_new_message(storage):
    """Outlook 2010 no longer looks for them. Outlook 2007 doesn't add its own rule to them."""
    def work():
        storage.put_old_file(OLD)
        error, rules = storage.load()
        first = error, rules.count, [struct.unpack_from("<I", stream)[0] for stream in storage.streams()]
        return first, storage.load()[1].count
    (error, count, stamps), again = alone(work)
    if storage.version == "2010":
        assert (count, again) == (1, 1)  # its own rule alone
    else:
        assert (error, count, stamps, again) == (0, 2, [STAMPS[storage.version]], 2)


@pytest.mark.parametrize("cut, elements", [
    (0, [0x190, 0x64, 0xC9, 0x14C, 0x1F5]), (10, [0x190, 0x64, 0xC9, 0x14C]), (20, [0x190, 0x64, 0xC9])])
def test_an_older_file_that_ends_early(storage, cut, elements):
    """The rule keeps what was read of it: without its exception, it still has its action."""
    only(storage, "2002", "2003", "2007")
    end = OLD.index(b"\x01\x80\xc9\x00") + 10
    first = OLD.rindex(b"\x01\x80\x90\x01")
    more = b"".join(b"\x01\x80" + struct.pack("<II", element, 0) for element in (0x14C, 0x1F5))
    old = OLD[:first - 2] + struct.pack("<H", 5) + OLD[first:end] + more
    old = old[:len(old) - cut] if cut else old + OLD[end:]

    def work():
        storage.put_old_file(old)
        error, rules = storage.load()
        saved = rules.save(STAMPS[storage.version], 4)[1]
        rule = saved[saved.rindex(b"\x01\x80\x90\x01"):]
        found = [element for element in (0x190, 0x64, 0xC9, 0x14C, 0x1F5)
                 if b"\x01\x80" + struct.pack("<I", element) in rule]
        return error, rules.count, len(storage.streams()), found
    written = not cut or storage.version == "2007"
    assert alone(work) == (0 if written else 1, 2, 1 if written else 0, elements)


def test_which_of_two_messages_is_used(storage):
    """Outlook 2002 takes the first, and later versions the one changed last."""
    only(storage, "2002", "2003")

    def work():
        one = storage.rules.Rules(storage.emu)
        assert one.load(JUNK, IMPORT)[0] == 0
        storage.add(one.save(STAMPS[storage.version], OWN)[1])
        storage.add(own_copy(storage))
        return storage.load()[1].count
    assert alone(work) == {"2002": 1, "2003": 2}[storage.version]


def test_a_save_that_fails_leaves_the_old_rules(storage):
    only(storage, "2002")

    def work():
        emu = storage.emu
        old = own_copy(storage, JUNK)
        storage.add(old)
        _, rules = storage.load()
        fresh = storage.rules.Rules(emu)
        assert fresh.load(OLD, IMPORT)[0] == 0
        emu.write(fresh.address + 0x34, emu.read(rules.address + 0x34, 8))  # the message it was loaded from
        message = realmapi.open_entry(emu, storage.box.store, storage.messages()[0][realmapi.PR_ENTRYID])
        function, tries = emu.ptr(emu.ptr(message) + 4 * realmapi.PROP_SAVE_CHANGES), []

        def refuse(emu):
            tries.append(1)
            if len(tries) == 1:
                stack = emu.reg("esp")
                emu.uc.reg_write(x86_const.UC_X86_REG_EAX, 0x80040109)  # MAPI_E_OBJECT_CHANGED
                emu.uc.reg_write(x86_const.UC_X86_REG_ESP, stack + 12)
                emu.uc.reg_write(x86_const.UC_X86_REG_EIP, emu.u32(stack))
        emu.watch(function, refuse)
        errors, kept = [storage.save(fresh)], storage.streams() == [old]
        errors.append(storage.save(fresh))
        return errors, kept, len(storage.streams()), storage.streams() == [old]
    (first, second), kept, count, still = alone(work)
    assert first & 0x80000000 and kept and second == 0 and count == 1 and not still


@pytest.mark.parametrize("accept, writer, count", [(None, None, 3), (1, None, 2), (None, 980413, 2)])
def test_the_clear_categories_rule(storage, accept, writer, count):
    """It is added first, once, unless AcceptCategories is set or the rules were last saved by Outlook 2000 or earlier."""
    only(storage, "2007", "2010")

    def work():
        if accept:
            storage.accept_categories(accept)
        storage.add(own_copy(storage, writer=writer))
        error, rules = storage.load()
        return error, rules.count, [len(stream) for stream in storage.streams()], storage.load()[1].count
    error, found, lengths, again = alone(work)
    assert (error, found, len(lengths), again) == (1 if accept else 0, count, 1, count)


@pytest.fixture(scope="module")
def junk_filter():
    emu = outlook2002_run.emulator()
    outlook2002_run.start_junk_filter(emu)
    return outlook2002_run.Mailbox(emu)


@pytest.mark.parametrize("body, sender, disabled, mark", [
    ("order today", "bob@example.com", 0, 1), ("over 18", "bob@example.com", 0, 2), ("Lunch", "bob@example.com", 0, None),
    ("order today", "bob@example.com", 1, None), ("Lunch", "12345678@example.com", 0, None), ("Lunch", "", 0, 1),
    ("order today", None, 0, 1), ("Lunch", None, 0, None)])
def test_outlook_2002s_junk_filter(junk_filter, body, sender, disabled, mark):
    """OUTLAS.DLL marks the message in 0x10830003: 1 for junk and 2 for adult content."""
    emu = junk_filter.emu

    def work():
        key = "Software\\Microsoft\\Office\\10.0\\Outlook\\JunkEmail"
        registry.table(emu)[(0x80000001, key)] = {"Disable": (4, struct.pack("<I", disabled))}
        message = {0x0037001E: "Hello", 0x1000001E: body}
        if sender is not None:
            message[0x0C1F001E] = sender
        rulemessages.MESSAGES["Junk"] = message
        made = rulemessages.make(emu, junk_filter.folder, "Junk")
        rules = outlook2002_run.Rules(emu)
        assert rules.load(JUNK, IMPORT)[0] == 0
        assert junk_filter.run(rules, made) == 0
        try:
            return realmapi.get_prop(emu, made, 0x10830003)
        except realmapi.MapiError:
            return None
    assert alone(work) == mark


def test_outlook_2003_runs_the_rules_of_every_waiting_message(storage):
    only(storage, "2003")

    def work():
        emu, box = storage.emu, storage.box
        server = serverrules.Server(box, "2003")
        rules = storage.rules.Rules(emu)
        assert rules.load(JUNK, IMPORT)[0] == 0 and server.upload(rules) == 0
        [(_, [(_, row)])] = server.table.changes
        waiting = [(dict(row), rulemessages.make(emu, box.folder, "Plain")) for _ in range(3)]
        waiting[1][0][deferredactions.PR_RULE_PROVIDER] = "Other"
        mapi.actions(emu).clear()
        error = deferredactions.DeferredActions(box, "2003").run_waiting(waiting)
        return error, sum("DeleteMessages" in repr(action) for action in mapi.actions(emu))
    assert alone(work) == (0, 2)


def test_the_computers_id_for_the_exchange_provider(storage):
    """HrGetRulesMachineID gives the same 32 digits each time, and wants room for 33 characters."""
    only(storage, "2003")

    def work():
        emu, answers = storage.emu, []
        for size in (33, 40, 32):
            text = emu.alloc_bytes(bytes(48))
            error = storage.box._call(0x30600CF3, 0, storage.session, text, size) & 0xFFFFFFFF
            answers.append((error, emu.read(text, 34)))
        return answers
    first, second, short = alone(work)
    assert first == second and first[0] == 0 and len(first[1].rstrip(b"\0")) == 32
    assert short == (0x80070057, bytes(34))
