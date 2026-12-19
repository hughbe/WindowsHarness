"""The Exchange server model's rule conditions (exstore.matches on exstore.rule_row): the subobject restrictions on a
message's recipients and attachments (MS-OXCDATA 2.12.8), and the properties the server keeps for a message."""

from windowsharness import exstore

PR_SEARCH_KEY, PR_RECIPIENT_TYPE, PR_ATTACH_FILENAME = 0x300B0102, 0x0C150003, 0x3704001E
BOB_KEY = b"EX:/O=EXAMPLE/OU=SITE/CN=RECIPIENTS/CN=BOB\0"


def _message(recipients=(), attachments=()):
    message = exstore.Message(1, None, {exstore.PR_SUBJECT: "Budget", exstore.PR_MESSAGE_FLAGS: 0},
                              [dict(r) for r in recipients])
    message.attachments = [exstore.Attachment(n, message, dict(a)) for n, a in enumerate(attachments)]
    return message


def _sent_to(key: bytes) -> dict:
    """"Sent to" as Outlook 98 uploads it: a RES_SUBRESTRICTION on the recipients testing PR_SEARCH_KEY."""
    return {"rt": exstore.RES_SUB, "tag": exstore.PR_MESSAGE_RECIPIENTS,
            "res": {"rt": exstore.RES_PROPERTY, "op": 4, "tag": PR_SEARCH_KEY, "prop": [PR_SEARCH_KEY, key]}}


def test_a_recipient_subrestriction_passes_when_one_recipient_row_passes():
    to_bob = _message([{PR_RECIPIENT_TYPE: 1, PR_SEARCH_KEY: b"EX:/O=EXAMPLE/OU=SITE/CN=RECIPIENTS/CN=KIM\0"},
                       {PR_RECIPIENT_TYPE: 1, PR_SEARCH_KEY: BOB_KEY}])
    to_kim = _message([{PR_RECIPIENT_TYPE: 1, PR_SEARCH_KEY: b"EX:/O=EXAMPLE/OU=SITE/CN=RECIPIENTS/CN=KIM\0"}])
    assert exstore.matches(_sent_to(BOB_KEY), exstore.rule_row(to_bob))
    assert not exstore.matches(_sent_to(BOB_KEY), exstore.rule_row(to_kim))
    assert not exstore.matches(_sent_to(BOB_KEY), exstore.rule_row(_message()))


def test_an_attachment_subrestriction_tests_the_attachment_rows():
    res = {"rt": exstore.RES_SUB, "tag": exstore.PR_MESSAGE_ATTACHMENTS,
           "res": {"rt": exstore.RES_EXIST, "tag": PR_ATTACH_FILENAME}}
    assert exstore.matches(res, exstore.rule_row(_message(attachments=[{PR_ATTACH_FILENAME: "NOTES.TXT"}])))
    assert not exstore.matches(res, exstore.rule_row(_message()))


def test_a_subrestriction_on_a_row_without_the_table_is_false():
    assert not exstore.matches(_sent_to(BOB_KEY), {exstore.PR_SUBJECT: "Budget"})


def test_has_attachment_is_tested_with_the_flag_the_server_keeps():
    """Outlook 98's "which has an attachment" uploads a RES_BITMASK on PR_MESSAGE_FLAGS for mfHasAttach (0x10),
    which the server sets from the message's attachments, not from what the client sent."""
    res = {"rt": exstore.RES_BITMASK, "op": 1, "tag": exstore.PR_MESSAGE_FLAGS, "mask": exstore.MSGFLAG_HASATTACH}
    attached = _message(attachments=[{PR_ATTACH_FILENAME: "NOTES.TXT"}])
    assert exstore.matches(res, exstore.rule_row(attached))
    assert exstore.rule_row(attached)[exstore.PR_HASATTACH] is True
    assert not exstore.matches(res, exstore.rule_row(_message()))
