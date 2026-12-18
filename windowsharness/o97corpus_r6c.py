"""Outlook 97 corpus cases from the sixth coverage round, group c: data from other clients and servers (windowsharness.o97corpus).

What Outlook 97 does with server data it never writes itself:

* Server rules another MAPI client wrote, read through the code that converts the Inbox Assistant's rules and reads
  the server's rules back. That code reads each row (RULESWIZ.DLL 0x10035DD3) and copies its restriction and actions
  with its own copies of the EDK's copiers (0x1001A030, 0x10019D9A and 0x100199E4) before it converts them; a copy
  that fails ends the reading there. The rows are written as o97corpus_srv.ia_row writes them: another client's
  RopModifyRules, with a name and provider data, each restriction and action in the ROP format of MS-OXCDATA 2.12
  and MS-OXORULE 2.2.5. Each is one those documents allow: an AndRestriction or OrRestriction with a RestrictCount
  of 0 (2.12.1, 2.12.2 set no lower bound), a CommentRestriction whose RestrictionPresent is FALSE (2.12.11), a
  CountRestriction (2.12.12), a PtypServerId value in a restriction (2.11.1.4), an OP_MOVE outside the mailbox whose
  FolderEID is empty ("any value that the client finds useful", MS-OXORULE 2.2.5.1.2.1), an OP_DEFER_ACTION with no
  data, and no condition at all.
* Rules under Outlook 97's own provider ("RuleOrganizer") that another client wrote, read back when the user picks
  Server in the conflict dialog, and what the next upload does with them.
* Deferred action messages for the 0x0133 case's rule that another client changed or deleted (RopDeleteProperties
  and RopSaveChangesMessage, MS-OXCPRPT 3.2.5.5; RopDeleteMessages) before Outlook handled them, a server that
  doesn't set PidTagRuleIds, which MS-OXORULE 2.2.6.7 describes without requiring it, and an original that another
  client moved to Deleted Items.
"""

from __future__ import annotations

import struct
from typing import Callable, List, Optional

from .o97corpus import Case


# ----- server rules another client wrote ----------------------------------------------------------------------------

def _every(*checks: Callable):
    def check(emu, built) -> List[str]:
        return [p for c in checks for p in c(emu, built)]
    return check


def no_messages(emu, built) -> List[str]:
    """A check: Outlook showed no message box."""
    return [f"messages shown: {built.messages}"] if built.messages else []


def raw_row(name: str, condition: bytes) -> dict:
    """An Inbox Assistant row as o97corpus_srv.ia_row makes one ("delete it"), with this restriction, already in the
    ROP format (for the restrictions o97corpus_srv.res doesn't make)."""
    from . import exstore
    from .o97corpus_srv import ia_row

    row = ia_row(name, ("AND", []))
    row[exstore.PR_RULE_CONDITION] = exstore.Encoded(condition, exstore.read_restriction(exstore.In(condition)))
    return row


def move_action(in_this_store: int, store_eid: bytes, folder_eid: bytes) -> bytes:
    """A RuleAction of one OP_MOVE (MS-OXORULE 2.2.5.1.2.1): FolderInThisStore, StoreEIDSize, StoreEID,
    FolderEIDSize, FolderEID."""
    from . import exstore

    data = struct.pack("<BH", in_this_store, len(store_eid)) + store_eid + struct.pack("<H", len(folder_eid)) \
        + folder_eid
    return struct.pack("<H", 1) + struct.pack("<HBII", 9 + len(data), exstore.OP_MOVE, 0, 0) + data


def _convert_cases() -> List[Case]:
    from . import exstore
    from .o97corpus import converted
    from .o97corpus_srv import (_convert_start, assistant, assistant_states, defer_action, ia_row, plain, res,
                                subject_has)

    alpha = converted("alpha")
    no_condition = {"name": "No condition", "enabled": True, "event": "received", "elements": ["0x012D"]}

    def stops(name: str, covers: str, row: dict, row_name: str) -> Case:
        """Three rows, the second this one: Yes converts the first and stops at the second, whose copy fails."""
        return Case(name, "Options", f"three Inbox Assistant rules another client wrote, the second {covers}: Yes "
                    "converts the first and turns it off, then stops at the second with no message, leaving it and "
                    "the third on the server, turned on", [], start=_convert_start(), expect=[alpha],
                    server_setup=assistant(plain("alpha"), row, plain("gamma")),
                    check=_every(no_messages,
                                 assistant_states({"Delete alpha": 0, row_name: 1, "Delete gamma": 1})))

    beta = subject_has("beta")
    # A store entry ID for the move's StoreEID (MS-OXCDATA 2.2.4.3): Flags, ProviderUID (the store EntryID's
    # MUIDStoreWrap), Version, Flag and DLLFileName
    other_store = bytes(4) + bytes.fromhex("38a1bb1005e5101aa1bb08002b2a56c2") + bytes(2) + b"emsmdb.dll\0"
    return [
        stops("R6c_Convert_EmptyOr", "with a condition of an OrRestriction with no restrictions (RestrictCount 0)",
              ia_row("Empty or", ("OR", [])), "Empty or"),
        stops("R6c_Convert_AndEmptyOr", "with an AndRestriction of the subject test and an empty OrRestriction",
              ia_row("And empty or", ("AND", [beta, ("OR", [])])), "And empty or"),
        stops("R6c_Convert_OrEmptyOr", "with an OrRestriction of the subject test and an empty OrRestriction",
              ia_row("Or empty or", ("OR", [beta, ("OR", [])])), "Or empty or"),
        stops("R6c_Convert_NotEmptyOr", "with a NotRestriction of an empty OrRestriction",
              ia_row("Not empty or", ("NOT", ("OR", []))), "Not empty or"),
        stops("R6c_Convert_CommentNoRestriction", "with a CommentRestriction holding the subject as a value and "
              "no restriction (RestrictionPresent FALSE, which matches every message)",
              ia_row("Comment only", ("COMMENT", None, [(0x0037001E, "beta")])), "Comment only"),
        stops("R6c_Convert_Count", "with a CountRestriction (RES_COUNT, 0x0B, Count 1) of the subject test",
              raw_row("Count", struct.pack("<BI", 0x0B, 1) + res(beta)), "Count"),
        stops("R6c_Convert_DeferNoData", "with the subject test and an OP_DEFER_ACTION with no data",
              ia_row("Defer nothing", beta, defer_action(b"")), "Defer nothing"),
        stops("R6c_Convert_MoveNoFolder", "with the subject test and an OP_MOVE to a folder outside the mailbox "
              "(FolderInThisStore 0) whose FolderEID is empty",
              ia_row("Move nowhere", beta, move_action(0, other_store, b"")), "Move nowhere"),
        stops("R6c_Convert_ServerIdValue", "with a PropertyRestriction (RELOP_EQ) on PidTagSentMailSvrEid, a "
              "PtypServerId property, and a ServerId value",
              ia_row("Server id", ("PROPERTY", 4, 0x674000FB, exstore.server_id(1, 2))), "Server id"),
        stops("R6c_Convert_ServerIdContent", "with a ContentRestriction (FL_PREFIX) on PidTagSentMailSvrEid and a "
              "ServerId value",
              ia_row("Server id prefix", ("CONTENT", 2, 0x674000FB, exstore.server_id(1, 2))), "Server id prefix"),
        Case("R6c_Convert_NoCondition", "Options", "three Inbox Assistant rules another client wrote, the second "
             "with no condition (a NULL PR_RULE_CONDITION, which EMSMDB32 sends as the byte 0xFF) and \"delete it\": "
             "Yes", [], start=_convert_start(), expect=[alpha, no_condition, converted("gamma")],
             server_setup=assistant(plain("alpha"), raw_row("No condition", bytes([exstore.RES_NONE])),
                                    plain("gamma")),
             check=_every(no_messages, assistant_states({"Delete alpha": 0, "No condition": 0, "Delete gamma": 0}))),
    ]


# ----- rules under Outlook 97's own provider that another client wrote --------------------------------------------

def ruleorganizer_row(name: str, condition, actions: Optional[bytes] = None) -> dict:
    """A row under Outlook 97's provider ("RuleOrganizer") that another client wrote, as o97corpus_srv.ia_row
    writes one, with provider data version 1 (no rule follows) whose timestamp (an OLE date, 1 July 2009) is later
    than any of the corpus's rules files' (Server rules §2.1)."""
    from . import exstore
    from .o97corpus_srv import ia_row

    row = ia_row(name, condition, actions, provider="RuleOrganizer")
    row[exstore.PR_RULE_PROVIDER_DATA] = struct.pack("<IId", 1, 0, 40000.0) + bytes(8)
    return row


def server_rows(case: str):
    """A check that prints the Inbox's server rules once the case is done (name, provider, state, provider data
    version); never a problem."""
    def check(emu, built) -> List[str]:
        from . import exstore
        from .o97corpus_srv import _inbox, _server

        rows = [(r.get(exstore.PR_RULE_NAME), r.get(exstore.PR_RULE_PROVIDER), r.get(exstore.PR_RULE_STATE),
                 struct.unpack_from("<I", r[exstore.PR_RULE_PROVIDER_DATA])[0]
                 if len(r.get(exstore.PR_RULE_PROVIDER_DATA, b"")) >= 4 else None)
                for r in _inbox(_server(emu)).rules]
        print(f"NOTE {case}: server rules {rows}; messages {built.messages}", flush=True)
        return []
    return check


def server_names(names: List[str]):
    """A check: the Inbox's server rules are these, by PR_RULE_NAME, in the table's order."""
    def check(emu, built) -> List[str]:
        from . import exstore
        from .o97corpus_srv import _inbox, _server

        found = [r.get(exstore.PR_RULE_NAME) for r in _inbox(_server(emu)).rules]
        return [] if found == names else [f"the server's rules are {found}, not {names}"]
    return check


def _read_back_cases() -> List[Case]:
    from .o97corpus import CONFLICT_SERVER, RULES_WIZARD, click
    from .o97corpus_bc import rule
    from .o97corpus_srv import BOB, LOCAL, TO_DELETED_ITEMS, assistant, subject_has

    beta = subject_has("beta")
    return [
        Case("R6c_ReadBack_EmptyOr", "Options", "the profile's rule (CreateRule_From's, uploaded) and, on the "
             "server, two rules under Outlook 97's provider that another client wrote with a later provider-data "
             "timestamp: the first with an empty OrRestriction as its condition, the second with the subject test; "
             "Server, which drops the profile's rule and reads the server's rules back in the table's order: the "
             "profile's own uploaded rule comes back, and reading stops at \"Empty or\", whose copy fails, with no "
             "message. OK's upload then removes the old rows one at a time (Outlook bugs §14), which takes away "
             "the uploaded rule and \"Beta\" and leaves \"Empty or\", and adds the read-back rule again", [],
             start=RULES_WIZARD + [click(CONFLICT_SERVER)], starts_with=LOCAL,
             server_setup=assistant(ruleorganizer_row("Empty or", ("OR", [])), ruleorganizer_row("Beta", beta)),
             expect=[rule([(0xCB, BOB)], [TO_DELETED_ITEMS], name="Bob Jones")],
             check=_every(no_messages, server_rows("R6c_ReadBack_EmptyOr"),
                          server_names(["Empty or", "Bob Jones"]))),
    ]


# ----- deferred action messages another client changed ---------------------------------------------------------------

def dam_props_deleted(*tags: int):
    """A server_setup: mail sent directly to Kim delivered while Outlook isn't running, so that the server's copy of
    the 0x0133 case's rule leaves a deferred action message; then another client deletes these properties of that
    message (RopDeleteProperties and RopSaveChangesMessage, MS-OXCPRPT 3.2.5.5): each property with the tag's ID is
    gone."""
    def setup(server):
        from .o97corpus_ui import DIRECT, _deferred

        server.deliver("kim", dict(DIRECT))
        for dam in _deferred(server):
            for tag in tags:
                for old in [t for t in dam.props if t >> 16 == tag >> 16]:
                    del dam.props[old]
    return setup


def dam_deleted_on_arrival(emu) -> None:
    """A step: mail sent directly to Kim arrives while Outlook runs, and another client of the mailbox (another
    Outlook 97 handling the same deferred action messages) deletes the deferred action message the server made
    before this Outlook has handled the server's notifications."""
    from .o97corpus_run import deleted_by_another_client, server_of
    from .o97corpus_ui import DIRECT, _deferred

    server = server_of(emu)
    server.deliver("kim", dict(DIRECT))
    for dam in _deferred(server):
        deleted_by_another_client(server, dam)


def original_moved(subject: str, to: str = "Deleted Items"):
    """A server_setup: Kim's message with `subject` moved from the Inbox to another folder by another client
    (RopMoveCopyMessages, as the Exchange client's Delete moves mail to Deleted Items): it keeps its message ID,
    in the other folder (exstore's RopMoveCopyMessages)."""
    def setup(server):
        from . import exstore
        from .o97corpus_ui import _kim_store

        store = _kim_store(server)
        inbox, target = (store.special[exstore.SPECIAL.index(name)] for name in ("Inbox", to))
        message = next(m for m in inbox.messages if m.props.get(0x0037001E) == subject)
        inbox.messages.remove(message)
        message.folder = target
        target.messages.append(message)
    return setup


def _dam_cases() -> List[Case]:
    from . import exstore
    from .o97corpus import RULES_WIZARD, _element_cases, _value_cases, click, expected, settled
    from .o97corpus_r3a import deferred_left
    from .o97corpus_run import RULES_IN_ERROR, remember, remembered
    from .o97corpus_ui import both, delivered, mail_state

    category = [expected(next(c for c in _element_cases() if c.name == "0x0133").rules[0])]
    personal = [expected(next(c for c in _value_cases() if c.name == "Move_Personal").rules[0])]

    def dam(name: str, covers: str, *tags: int) -> Case:
        return Case(name, "Options", "DAM_Waiting (the 0x0133 case's rule, uploaded as a client-only server rule, "
                    f"and mail delivered while Outlook wasn't running) with {covers}", [], starts_with="0x0133",
                    server_setup=dam_props_deleted(*tags), expect=category,
                    check=_every(deferred_left, mail_state(name, 0, [("Inbox", "Hello", None)])))

    return [
        dam("R6c_DAM_NoRuleIds", "no PR_RULE_IDS on the deferred action message (a server that doesn't set it, or "
            "another client that deleted it): Outlook deletes it without running the rule, so the mail gets no "
            "category", exstore.PR_RULE_IDS),
        dam("R6c_DAM_NoClientActions", "the deferred action message's PR_CLIENT_ACTIONS deleted by another client: "
            "opening it fails, and Outlook deletes the message without running the rule", exstore.PR_CLIENT_ACTIONS),
        Case("R6c_DAM_DeletedFirst", "Options", "Outlook started with the 0x0133 case's rule; mail sent directly "
             "to Kim arrives while it runs, and another client deletes the deferred action message before Outlook "
             "handles the server's notifications: the row Outlook is told of names a message that is gone, whose "
             "PR_CLIENT_ACTIONS can't be opened. The rule has run on the mail as new mail (its category set)", [],
             start=[dam_deleted_on_arrival, settled()] + RULES_WIZARD, starts_with="0x0133", expect=category,
             check=_every(deferred_left, mail_state("R6c_DAM_DeletedFirst", 0, [("Inbox", "Hello", ["Business"])]))),
        Case("R6c_DAM_OriginalMoved", "Options", "DAM_MoveToPersonal (Move_Personal's rule: sent directly to me, "
             "move it to Archive in Personal Folders) with the delivered mail moved from the Inbox to Deleted Items "
             "by another client before Outlook starts, its deferred action message left: as for a deleted original "
             "(R3a_DAM_OriginalGone), the open with MAPI_DEFERRED_ERRORS succeeds and the copy to Archive fails; "
             "Rules in Error lists \"Server-Requested Client Action\", \"  MoveCopy, Unable to create dest msg.\", "
             "the mail stays in Deleted Items, and the deferred action message is deleted", [],
             starts_with="Move_Personal", server_setup=both(delivered(), original_moved("Hello")), expect=personal,
             start=[settled(), remember, click(text=b"&Close")] + RULES_WIZARD,
             check=_every(deferred_left, mail_state("R6c_DAM_OriginalMoved", 0, [("Deleted Items", "Hello", None)],
                                                      {"Archive": []}),
                          remembered(RULES_IN_ERROR, rows=[["Server-Requested Client Action",
                                                            "  MoveCopy, Unable to create dest msg."]]))),
    ]


def cases() -> List[Case]:
    return _convert_cases() + _read_back_cases() + _dam_cases()
