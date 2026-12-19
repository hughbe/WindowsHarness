"""The Exchange server model's transport ROPs (exstore.py, MS-OXOMSG 3.2.4.8): a client transport, such as Outlook
98's EMSMDB32 sending mail from a Personal Folders outbox, gets the transport folder (RopGetTransportFolder), makes
the message there and has the server send it (RopTransportSend)."""

import struct

from windowsharness import exstore

PR_DISPLAY_NAME = 0x3001001E


class _Server:
    """What a Session asks of its server here: the clock's emulator, the ROP log, and its transport, which keeps
    what it was asked to send and says every recipient was reached."""

    def __init__(self):
        self.emu, self.rops, self.sent = None, [], []

    def all_sessions(self):
        return []

    def send(self, mailbox, props, recipients, attachments=(), source=None):
        self.sent.append((mailbox.alias, dict(props), [dict(r) for r in recipients], source))
        return list(recipients)


class _Mailbox:
    alias = "kim"


def _session():
    store = exstore.MailboxStore("kim")
    session = exstore.Session(_Server(), _Mailbox())
    session.logons[0] = exstore.Logon(store, 0)
    return store, session, [session.add(session.logons[0])]


def _run(session, rop: int, request: bytes, handles: list) -> bytes:
    w = exstore.Out()
    getattr(session, f"rop_{rop:02X}")(exstore.In(request), w, handles)
    return bytes(w.data)


def _in_hierarchy(store, folder) -> bool:
    return any(folder in f.children for f in store.folders.values())


def test_the_transport_folder_is_one_folder_outside_the_hierarchy():
    """MS-OXOMSG 3.3.5.5: the server returns the FID of a folder the client can keep messages to be sent in. The
    same folder each time, so a client that caches it (3.2.4.8) keeps using it; MS-OXOMSG gives it no place in the
    hierarchy, so no folder lists it."""
    store, session, handles = _session()
    reply = _run(session, 0x6D, bytes([0, 0]), handles)
    assert reply[:6] == bytes([0x6D, 0]) + struct.pack("<I", exstore.ecNone)
    fid = struct.unpack_from("<Q", reply, 6)[0]
    folder = store.find_folder(fid)
    assert folder is not None and not _in_hierarchy(store, folder)
    assert _run(session, 0x6D, bytes([0, 0]), handles) == reply


def test_the_transport_folder_needs_a_logon():
    store, session, handles = _session()
    handles.append(session.add(store.special[exstore.SPECIAL.index("Inbox")]))
    assert _run(session, 0x6D, bytes([0, 1]), handles) == bytes([0x6D, 1]) + struct.pack("<I", exstore.ecNullObject)


def test_transport_send_sends_the_message_and_marks_its_recipients():
    """MS-OXOMSG 3.3.5.1.2: the server sends the message to its recipients and sets the R flag
    (PR_RESPONSIBILITY) on each it could send to. The reply returns no properties (NoPropertiesReturned 1,
    2.2.5.4.2)."""
    store, session, handles = _session()
    fid = struct.unpack_from("<Q", _run(session, 0x6D, bytes([0, 0]), handles), 6)[0]
    message = store.add_message(store.find_folder(fid), {exstore.PR_SUBJECT: "FW: Budget review"},
                                [{PR_DISPLAY_NAME: "lee@example.com"}])
    handles.append(session.add(message))
    reply = _run(session, 0x4A, bytes([0, 1]), handles)
    assert reply == bytes([0x4A, 1]) + struct.pack("<I", exstore.ecNone) + b"\x01"
    (alias, props, recipients, _), = session.server.sent
    assert alias == "kim" and props[exstore.PR_SUBJECT] == "FW: Budget review"
    assert recipients == [{PR_DISPLAY_NAME: "lee@example.com"}]
    assert message.recipients[0][exstore.PR_RESPONSIBILITY] is True


def test_transport_send_of_something_other_than_a_message_is_not_supported():
    store, session, handles = _session()
    handles.append(session.add(store.special[exstore.SPECIAL.index("Inbox")]))
    assert _run(session, 0x4A, bytes([0, 1]), handles) == bytes([0x4A, 1]) + struct.pack("<I", exstore.ecNotSupported)
    assert not session.server.sent
