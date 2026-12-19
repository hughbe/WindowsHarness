"""Incremental Change Synchronization in exchange.py's store model (exstore.py, MS-OXCFXICS): the IDSET encoding,
a hierarchy and a content synchronization download and what a second one with the final ICS state leaves out, and
a message imported through an upload context. Outlook 98's EMSMDB32 (Exchange 5.5) keeps an offline folder file
in step with the mailbox this way."""

import struct

from windowsharness import exstore


class _Server:
    """What a Session asks of its server here: the clock's emulator, the ROP log and the other sessions."""

    def __init__(self, emu):
        self.emu, self.rops = emu, []

    def all_sessions(self):
        return []


class _Mailbox:
    alias = "kim"


def _session(emulator):
    store = exstore.MailboxStore("kim")
    session = exstore.Session(_Server(emulator), _Mailbox())
    session.logons[0] = exstore.Logon(store, 0)
    return store, session


def _elements(stream):
    """The stream's markers and property tags, in order: each atom that starts a propValue or is a marker."""
    out, atoms = [], [atom for atom, _ in stream.atoms]
    data = b"".join(atoms)
    at = 0
    while at < len(data):
        tag = struct.unpack_from("<I", data, at)[0]
        at += 4
        out.append(tag)
        kind = tag & 0xFFFF
        if tag in (exstore.INCR_SYNC_CHG, exstore.INCR_SYNC_DEL, exstore.INCR_SYNC_END, exstore.INCR_SYNC_STATE_BEGIN,
                   exstore.INCR_SYNC_STATE_END, exstore.INCR_SYNC_MESSAGE, exstore.INCR_SYNC_READ,
                   exstore.FX_START_RECIP, exstore.FX_END_TO_RECIP, exstore.FX_NEW_ATTACH, exstore.FX_END_ATTACH):
            continue
        if tag == exstore.META_IDSET_GIVEN or kind in (0x0102, 0x001E, 0x001F):
            at += 4 + struct.unpack_from("<I", data, at)[0]
        else:
            at += exstore.FIXED_SIZES[kind]
    return out


def _values(stream, tag):
    data = b"".join(atom for atom, _ in stream.atoms)
    out, at = [], 0
    for element in _elements(stream):
        at = data.index(struct.pack("<I", element), at) + 4
        if element == tag:
            size = struct.unpack_from("<I", data, at)[0]
            out.append(data[at + 4:at + 4 + size])
    return out


def test_a_globset_decodes_each_command_and_encodes_runs_and_single_values():
    """MS-OXCFXICS 2.2.2.6 and 3.1.5.4.3: the Bitmask example of 3.1.5.4.3.1.3 (StartingValue 0x01, Bitmask 0xEB
    under five pushed bytes gives 0x01-0x03, 0x05 and 0x07-0x09), a Range under one pushed byte, a 6-byte Push for
    one value; and a set encoded here reads back the same."""
    data = (b"\x05\x00\x00\x00\x00\x01" + b"\x42\x01\xeb" + b"\x50" + b"\x01\x00" + b"\x52\x00\x01\x10\x00\x01\x00\x01\x10\x00\x02"
            + b"\x50" + b"\x06\x00\x00\x00\x00\x02\x00" + b"\x00")
    counters, end = exstore.read_globset(data, 0)
    assert end == len(data)
    assert counters == {0x101, 0x102, 0x103, 0x105, 0x107, 0x108, 0x109, 0x1100001, 0x1100002, 0x200}
    sets = {b"\x02" * 16: {5, 6, 7, 9, 0x10000}, b"\x01" * 16: {3}}
    data = exstore.idset(sets)
    assert data[:16] == b"\x01" * 16  # REPLGUIDs in ascending order (2.2.2.4.2)
    assert exstore.read_idset(data) == sets
    assert exstore.read_idset(b"") == {}


def _hierarchy(session, folder, state=None, flags=exstore.SYNC_NO_FOREIGN_IDENTIFIERS):
    context = exstore.SyncContext(folder, exstore.SYNC_HIERARCHY, 0x01, flags, 0, [])
    for tag, value in (state or {}).items():
        context.state[tag] = bytearray(value)
    return context, session.sync_download(context).stream


def test_a_hierarchy_synchronization_sends_each_folder_once_then_only_what_changed(emulator):
    """A first hierarchy synchronization of the IPM subtree, with empty ICS state, has a folderChange for each
    folder under it, parents first, each with the properties 2.2.4.3.5 requires; the parent source key of a folder
    right under the subtree is empty. Given the final state back, a second one has none; after a folder is renamed
    and another deleted, a third has the renamed folder and the deleted folder's ID in MetaTagIdsetDeleted."""
    store, session = _session(emulator)
    subtree = store.special[exstore.SPECIAL.index("Top of Information Store")]
    inbox = store.special[exstore.SPECIAL.index("Inbox")]
    child = store.folder("Projects", inbox)
    folders = []
    todo = list(reversed(subtree.children))
    while todo:
        folder = todo.pop()
        folders.append(folder)
        todo.extend(reversed(folder.children))
    context, stream = _hierarchy(session, subtree)
    elements = _elements(stream)
    assert elements.count(exstore.INCR_SYNC_CHG) == len(folders)
    assert elements[1:8] == [exstore.PR_PARENT_SOURCE_KEY, exstore.PR_SOURCE_KEY, exstore.PR_LAST_MODIFICATION_TIME,
                             exstore.PR_CHANGE_KEY, exstore.PR_PREDECESSOR_CHANGE_LIST, exstore.PR_DISPLAY_NAME,
                             exstore.PR_PARENT_FID]
    assert elements[-5:] == [exstore.INCR_SYNC_STATE_BEGIN, exstore.META_IDSET_GIVEN, exstore.META_CNSET_SEEN,
                             exstore.INCR_SYNC_STATE_END, exstore.INCR_SYNC_END]
    keys = _values(stream, exstore.PR_SOURCE_KEY)
    parents = _values(stream, exstore.PR_PARENT_SOURCE_KEY)
    assert keys == [exstore.xid(store.repl_guid, exstore.globcnt(f.fid)) for f in folders]
    assert parents[keys.index(exstore.xid(store.repl_guid, exstore.globcnt(inbox.fid)))] == b""
    assert parents[keys.index(exstore.xid(store.repl_guid, exstore.globcnt(child.fid)))] == keys[folders.index(inbox)]
    given = exstore.read_idset(context.final[exstore.META_IDSET_GIVEN])
    assert given == {store.repl_guid: {exstore.globcnt(f.fid) for f in folders}}

    _, again = _hierarchy(session, subtree, context.final)
    assert exstore.INCR_SYNC_CHG not in _elements(again)

    child.props[exstore.PR_DISPLAY_NAME] = child.name = "Old projects"
    sent = store.special[exstore.SPECIAL.index("Sent Items")]
    subtree.children.remove(sent)
    context2, changed = _hierarchy(session, subtree, context.final)
    assert _elements(changed).count(exstore.INCR_SYNC_CHG) == 1
    assert _values(changed, exstore.PR_SOURCE_KEY) == [exstore.xid(store.repl_guid, exstore.globcnt(child.fid))]
    (deleted,) = _values(changed, exstore.META_IDSET_DELETED)
    assert deleted[:2] == struct.pack("<H", store.REPL)  # REPLID-based (2.2.1.3.1)
    assert exstore.read_globset(deleted, 2)[0] == {exstore.globcnt(sent.fid)}


def _contents(session, folder, state=None, flags=exstore.SYNC_NORMAL | exstore.SYNC_READ_STATE, extra=0):
    context = exstore.SyncContext(folder, exstore.SYNC_CONTENTS, 0x01, flags, extra, [])
    for tag, value in (state or {}).items():
        context.state[tag] = bytearray(value)
    return context, session.sync_download(context).stream


def test_a_content_synchronization_sends_new_messages_then_read_state_and_deletions(emulator):
    """A content synchronization of the Inbox with the Normal flag has a messageChangeFull for its normal message
    and none for its FAI message. Given the final state back: marking the message read is a readStateChanges
    element with its ID in MetaTagIdsetRead, not a message change; deleting it is MetaTagIdsetDeleted."""
    store, session = _session(emulator)
    inbox = store.special[exstore.SPECIAL.index("Inbox")]
    message = store.add_message(inbox, {0x0037001F: "Hello", exstore.PR_MESSAGE_FLAGS: 0})
    store.add_message(inbox, {0x0037001F: "View", exstore.PR_ASSOCIATED: True})
    context, stream = _contents(session, inbox, extra=exstore.SYNC_EXTRA_EID | exstore.SYNC_EXTRA_CN)
    elements = _elements(stream)
    assert elements.count(exstore.INCR_SYNC_CHG) == 1
    header = elements[elements.index(exstore.INCR_SYNC_CHG) + 1:elements.index(exstore.INCR_SYNC_MESSAGE)]
    assert header == [exstore.PR_SOURCE_KEY, exstore.PR_LAST_MODIFICATION_TIME, exstore.PR_CHANGE_KEY,
                      exstore.PR_PREDECESSOR_CHANGE_LIST, exstore.PR_ASSOCIATED, exstore.PR_MID,
                      exstore.PR_CHANGE_NUMBER]
    assert 0x0037001F in elements and exstore.INCR_SYNC_READ not in elements
    assert set(context.final) == {exstore.META_IDSET_GIVEN, exstore.META_CNSET_SEEN, exstore.META_CNSET_SEEN_FAI,
                                  exstore.META_CNSET_READ}

    message.props[exstore.PR_MESSAGE_FLAGS] = 0x01
    context2, read = _contents(session, inbox, context.final)
    elements = _elements(read)
    assert exstore.INCR_SYNC_CHG not in elements and exstore.INCR_SYNC_READ in elements
    (ids,) = _values(read, exstore.META_IDSET_READ)
    assert exstore.read_globset(ids, 2)[0] == {exstore.globcnt(message.mid)}

    inbox.messages.remove(message)
    _, gone = _contents(session, inbox, context2.final)
    (ids,) = _values(gone, exstore.META_IDSET_DELETED)
    assert exstore.read_globset(ids, 2)[0] == {exstore.globcnt(message.mid)}


def test_a_message_imported_through_a_collector_keeps_its_change_key_and_joins_the_upload_state(emulator):
    """RopSynchronizationOpenCollector, then RopSynchronizationImportMessageChange with the four header values
    (MS-OXCFXICS 2.2.3.2.4.2) gives an empty message that is kept only on RopSaveChangesMessage, with the client's
    source key, change key and PCL (3.1.5.3), its new change number in the context's MetaTagCnsetSeen; a later
    download gives the client's change key back."""
    store, session = _session(emulator)
    deleted = store.special[exstore.SPECIAL.index("Deleted Items")]
    handles = [session.add(deleted), 0]
    w = exstore.Out()
    session.rop_7E(exstore.In(bytes([0, 0, 1, 1])), w, handles)
    assert w.data == bytes([0x7E, 1, 0, 0, 0, 0])
    collector = session.objects[handles[1]]
    source = store.repl_guid + (0x112).to_bytes(6, "big")
    change = b"\x1e" * 16 + b"\x00\x00\x04\x01"
    request = exstore.Out()
    for tag, value in ((exstore.PR_SOURCE_KEY, source), (exstore.PR_LAST_MODIFICATION_TIME, 5),
                       (exstore.PR_CHANGE_KEY, change), (exstore.PR_PREDECESSOR_CHANGE_LIST, bytes([20]) + change)):
        request.tagged(tag, value)
    handles.append(0)
    w = exstore.Out()
    session.rop_72(exstore.In(bytes([0, 1, 2, 0]) + struct.pack("<H", 4) + bytes(request.data)), w, handles)
    assert w.data == bytes([0x72, 2, 0, 0, 0, 0]) + bytes(8)
    message = session.objects[handles[2]]
    assert message not in deleted.messages
    message.props[0x0037001E] = "Synchronization Log"
    w = exstore.Out()
    session.rop_0C(exstore.In(bytes([0, 2, 2, 0])), w, handles)
    assert deleted.messages == [message] and message.props[exstore.PR_CHANGE_KEY] == change
    seen = exstore.read_idset(bytes(collector.state[exstore.META_CNSET_SEEN]))
    assert seen == {store.repl_guid: {message.change[0]}}

    _, stream = _contents(session, deleted)
    assert _values(stream, exstore.PR_SOURCE_KEY) == [source]
    assert _values(stream, exstore.PR_CHANGE_KEY) == [change]
