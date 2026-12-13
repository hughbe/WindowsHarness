"""The message store stand-in, as a MAPI store provider behaves: advise connections, what a folder may change, and
notifications that wait for the program to pump messages."""

import struct

import pytest

from windowsharness import mapi, mapistore as ms, user32
from windowsharness.emu import Emulator


class Recorder(mapi.MapiObject):
    """An advise sink that keeps each notification's event type."""

    interface = "IMAPIAdviseSink"

    def __init__(self, emu):
        super().__init__(emu)
        self.events = []

    def OnNotify(self, emu, count, p_notifications):
        self.events += [emu.u32(p_notifications + 64 * i) for i in range(count)]
        return 0


@pytest.fixture
def emu():
    emu = Emulator()
    mapi.install(emu)
    return emu


@pytest.fixture
def store(emu):
    data = ms.create_store(emu, "Personal Folders")
    for name in ("Inbox", "Deleted Items"):
        folder = data.new_node("folder", data.root, {ms.PR_DISPLAY_NAME: name})
        data.nodes[data.root].folders.append(folder.nid)
    data.receive[""] = folder_named(data, "Inbox").nid
    return data


def folder_named(data, name):
    return next(n for n in data.nodes.values() if n.kind == "folder" and n.props.get(ms.PR_DISPLAY_NAME) == name)


def advise(emu, store, sink, mask=ms.fnevObjectCreated | ms.fnevNewMail):
    out = emu.alloc(4)
    assert ms.StoreObject(emu, store).Advise(emu, 0, 0, mask, sink.address, out) == 0
    return emu.u32(out)


def entry_list(emu, *entry_ids):
    blobs = b"".join(struct.pack("<II", len(e), emu.alloc_bytes(e)) for e in entry_ids)
    return emu.alloc_bytes(struct.pack("<II", len(entry_ids), emu.alloc_bytes(blobs)))


def pump(emu):
    """The program's message loop: everything waiting is dispatched."""
    msg = emu.alloc(28)
    while user32.PeekMessageA(emu, msg, 0, 0, 0, 1):  # PM_REMOVE
        user32.DispatchMessageA(emu, msg)


def test_connections_are_never_given_twice_and_unadvise_releases_the_sink(emu, store):
    sinks = [Recorder(emu) for _ in range(3)]
    first, second = advise(emu, store, sinks[0]), advise(emu, store, sinks[1])
    assert sinks[0].refs == 2  # the store holds the sink
    assert ms.StoreObject(emu, store).Unadvise(emu, first) == 0 and sinks[0].refs == 1
    third = advise(emu, store, sinks[2])
    assert len({first, second, third}) == 3 and 0 not in (first, second, third)
    assert ms.StoreObject(emu, store).Unadvise(emu, first) == mapi.MAPI_E_NOT_FOUND


def test_a_folder_moves_and_deletes_only_its_own_messages(emu, store):
    inbox, deleted = folder_named(store, "Inbox"), folder_named(store, "Deleted Items")
    message = ms.receive_message(emu, {ms.PR_SUBJECT: "Hello"}, data=store)
    eid = store.entry_id(message.nid)
    opened_inbox = ms.open_node(emu, store, inbox, True)
    opened_deleted = ms.open_node(emu, store, deleted, True)
    assert opened_inbox.CopyMessages(emu, entry_list(emu, eid), 0, opened_deleted.address, 0, 0, ms.MESSAGE_MOVE) == 0
    assert deleted.contents == [message.nid] and inbox.contents == []
    # The message is no longer in the Inbox, so deleting it from there does nothing.
    assert opened_inbox.DeleteMessages(emu, entry_list(emu, eid), 0, 0, 0) == ms.MAPI_W_PARTIAL_COMPLETION
    assert deleted.contents == [message.nid] and message.nid in store.nodes
    assert opened_deleted.DeleteMessages(emu, entry_list(emu, eid), 0, 0, 0) == 0
    assert deleted.contents == [] and message.nid not in store.nodes


def test_an_arriving_message_is_heard_when_the_program_pumps_messages(emu, store):
    sink = Recorder(emu)
    advise(emu, store, sink)
    message = ms.receive_message(emu, {ms.PR_SUBJECT: "RE: Hello"}, data=store)
    assert folder_named(store, "Inbox").contents == [message.nid]
    assert ms.get(message.props, ms.PR_NORMALIZED_SUBJECT) == "Hello"
    assert ms.get(message.props, ms.PR_MESSAGE_FLAGS) == 0  # unread
    assert sink.events == []  # nothing until the program pumps messages
    pump(emu)
    assert sink.events == [ms.fnevObjectCreated, ms.fnevNewMail] and not ms.pending(emu)


def test_a_sink_that_is_unadvised_hears_nothing_still_queued(emu, store):
    sink = Recorder(emu)
    connection = advise(emu, store, sink)
    ms.receive_message(emu, {ms.PR_SUBJECT: "Hello"}, data=store)
    ms.StoreObject(emu, store).Unadvise(emu, connection)
    pump(emu)
    assert sink.events == []


def test_copying_a_message_copies_its_recipients_unless_excluded(emu, store):
    inbox = folder_named(store, "Inbox")
    message = ms.receive_message(emu, {ms.PR_SUBJECT: "Hello"}, recipients=[{0x3001001E: "Kim Ellis", 0x0C150003: 1}],
                                 data=store)
    source = ms.open_node(emu, store, message, False)
    opened = ms.open_node(emu, store, inbox, True)
    copies = []
    for exclude in (0, emu.alloc_bytes(struct.pack("<II", 1, ms.PR_MESSAGE_RECIPIENTS))):
        out = emu.alloc(4)
        opened.CreateMessage(emu, 0, 0, out)
        copy = mapi.objects(emu)[emu.u32(out)]
        assert source.CopyTo(emu, 0, 0, exclude, 0, 0, 0, copy.address, 0, 0) == 0
        copies.append(copy)
    assert [r[0x3001001E] for r in copies[0].work.recipients] == ["Kim Ellis"]
    assert copies[1].work.recipients == [] and ms.get(copies[1].work.props, ms.PR_SUBJECT) == "Hello"


def test_saving_new_rtf_gives_the_message_its_plain_text(emu, store):
    """The store says STORE_RTF_OK, so it keeps PR_BODY in step with PR_RTF_COMPRESSED."""
    from windowsharness import rtf, rtfcomp

    out = emu.alloc(4)
    ms.open_node(emu, store, folder_named(store, "Inbox"), True).CreateMessage(emu, 0, 0, out)
    message = mapi.objects(emu)[emu.u32(out)]
    packed = rtfcomp.compress(rtf.from_text(b"Hi there\rBye", "Arial", 20))
    message.work.props[ms.PR_RTF_COMPRESSED] = packed
    assert message.SaveChanges(emu, 0) == 0
    props = message.node.props
    assert ms.get(props, ms.PR_BODY) == "Hi there\r\nBye\r\n" and props[ms.PR_RTF_IN_SYNC] == 1


def test_a_message_saved_or_delivered_with_only_plain_text_gets_rtf_and_its_display_lines(emu, store):
    """PR_BODY alone becomes PR_RTF_COMPRESSED too (STORE_RTF_OK), and PR_DISPLAY_TO / _CC / _BCC are the recipients'
    display names of each PR_RECIPIENT_TYPE, joined with "; ", whether the message is saved or delivered."""
    from windowsharness import rtf, rtfcomp

    recipients = [{0x3001001E: "Kim Ellis", 0x0C150003: 1}, {0x3001001E: "Sam Lee", 0x0C150003: 1},
                  {0x3001001E: "Pat Kay", 0x0C150003: 2}]
    delivered = ms.receive_message(emu, {ms.PR_SUBJECT: "Hello", ms.PR_BODY: "Hi there\r\nBye"},
                                   recipients=recipients, data=store)
    out = emu.alloc(4)
    ms.open_node(emu, store, folder_named(store, "Inbox"), True).CreateMessage(emu, 0, 0, out)
    message = mapi.objects(emu)[emu.u32(out)]
    message.work.props[ms.PR_BODY] = "Hi there\r\nBye"
    message.work.recipients = [dict(r) for r in recipients]
    assert message.SaveChanges(emu, 0) == 0
    for props in (delivered.props, message.node.props):
        assert rtf.to_text(rtfcomp.decompress(bytes(props[ms.PR_RTF_COMPRESSED]))) == b"Hi there\rBye\r"
        assert props[ms.PR_RTF_IN_SYNC] == 1
        assert (ms.get(props, ms.PR_DISPLAY_TO), ms.get(props, ms.PR_DISPLAY_CC), ms.get(props, ms.PR_DISPLAY_BCC)) \
            == ("Kim Ellis; Sam Lee", "Pat Kay", "")
