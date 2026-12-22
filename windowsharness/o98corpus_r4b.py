"""Server rules with an out-of-office reply or a bounce as Outlook 98 reads them: the Inbox Assistant conversion, and the
read-back after Server in the conflict dialog. The cases of o98corpus_r4's ServerActions section."""

from __future__ import annotations

import struct
from typing import Callable, List

from . import o97corpus_srv as srv
from .o97corpus import CONFLICT_SERVER, CONVERT_NO, Case, DELETE_IT, IDOK, RuleSpec, SENT_DIRECTLY, click
from .o97corpus_r5c import assistant_left, ends_outlook
from .o97corpus_r6c import ruleorganizer_row
from .o97corpus_r6d import OOF_TEMPLATE_CLASS, OP_OOF_REPLY, PR_ASSOCIATED, PR_BODY, PR_MESSAGE_CLASS, action, actions, template_data
from .o97corpus_srv import assistant, ia_row, plain, subject_has
from .o98corpus_r3 import W
from .o98corpus_r3c import NO_DEFINITION, OUTLLIB_BASE, YES

SECTION = "ServerActions"
OP_BOUNCE = 6
BOUNCES = (("TooLarge", 0x0D, "the message is too large"), ("NoDisplay", 0x1F, "it can't be displayed to the user"),
           ("Denied", 0x26, "delivery is denied for other reasons"))  # MS-OXORULE 2.2.5.1.2.5
OUTLLIB = dict(module="OUTLLIB.DLL", preferred=OUTLLIB_BASE)


def bounce(code: int) -> Callable:
    return lambda server: actions(action(OP_BOUNCE, struct.pack("<I", code)))


def oof_reply(server) -> bytes:
    """OP_OOF_REPLY (MS-OXORULE 2.2.5.1.2.2) naming a reply template, a message like the Out of Office Assistant's in the
    Inbox's associated contents."""
    inbox = srv._inbox(server)
    template = server.store(server.mailboxes[0]).add_message(inbox, {PR_ASSOCIATED: True, PR_MESSAGE_CLASS: OOF_TEMPLATE_CLASS,
                                                                     PR_BODY: "Away"})
    return actions(action(OP_OOF_REPLY, template_data(inbox.fid, template.mid)))


def rows_of(make: Callable, bytes_of: Callable) -> Callable:
    """The second row, made when the server is there (its action holds the Inbox's folder ID)."""
    return lambda server: make("Second", subject_has("beta"), bytes_of(server))


def cases() -> List[Case]:
    kinds = [("OofReply", "OP_OOF_REPLY", oof_reply)] + [
        (f"Bounce_{name}", f"OP_BOUNCE with the code 0x{code:02X} ({what})", bounce(code)) for name, code, what in BOUNCES]
    first = RuleSpec([SENT_DIRECTLY], [DELETE_IT], name="First")
    out: List[Case] = []
    for name, what, bytes_of in kinds:
        convert, read_back = f"Convert_{name}_Ends", f"ReadBack_{name}_Ends"

        def setup(server, make=rows_of(ia_row, bytes_of)):
            assistant(plain("alpha"), plain("filler", name="filler"), make(server))(server)

        def add_row(emu, make=rows_of(ruleorganizer_row, bytes_of)):
            server = srv._server(emu)
            assistant(make(server))(server)
        out.append(Case(convert, SECTION, f"three Inbox Assistant rules, the last with {what}: No to converting them, a rule "
                        "made and saved; the Rules Wizard again and Yes: Outlook ends with an access violation (the second rule "
                        "is one Outlook 98 passes over, as it deletes the first from the table it reads)",
                        [first], start=W + [click(CONVERT_NO), click(IDOK)], server_setup=setup,
                        check=ends_outlook(convert, YES, NO_DEFINITION, 0x10,
                                           more=assistant_left({"filler": 1, "Second": 1}, 2), **OUTLLIB)))
        out.append(Case(read_back, SECTION, f"a rule made and saved; another client adds a rule under Outlook's provider with "
                        f"{what}; the window again and Server: Outlook ends with an access violation", [first],
                        check=ends_outlook(read_back, [add_row] + W + [click(CONFLICT_SERVER)], NO_DEFINITION, 0x10, **OUTLLIB)))
    return out
