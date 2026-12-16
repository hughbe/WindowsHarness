"""Exchange's Inbox Assistant (EMSUIX32.DLL, from the Outlook 97 CD) run in real Outlook 97 on real MAPI, with the
CD's Exchange client (EMSUI32, EMSABP32, EMSMDB32) against exchange.py's server: the rules its Edit Rule and Advanced
dialogs write, the rule list's texts, and the deferred action messages it handles. The same claims ran first on the
mapi.py stand-ins in test_emsuix.py; these runs check them on real DLLs. What the client sends is its own; what the
server answers is the model's."""

import os
import struct

import pytest

from windowsharness import binary

pytestmark = pytest.mark.skipif(
    not os.path.exists(os.path.join(binary.CACHE_DIR, "EMSMDB32.DLL")) and not os.path.exists(binary.OUTLOOK97_ISO),
    reason="needs the Outlook 97 CD image (OUTLOOK97_ISO)")

ESC, ENTER, ALT, SPACE, TAB, HOME, DOWN, UP = 0x1B, 0x0D, 0x12, 0x20, 0x09, 0x24, 0x28, 0x26
PR_SUBJECT, PR_BODY, PR_SENDER_NAME, PR_DISPLAY_NAME = 0x0037001E, 0x1000001E, 0x0C1A001E, 0x3001001E
PR_MESSAGE_TO_ME, PR_MESSAGE_CC_ME, PR_MESSAGE_RECIPIENTS = 0x0057000B, 0x0058000B, 0x0E12000D
PR_SENDER_SEARCH_KEY, PR_SEARCH_KEY, PR_SENDER_ENTRYID = 0x0C1D0102, 0x300B0102, 0x0C190102
PR_MESSAGE_SIZE, PR_MESSAGE_FLAGS, PR_IMPORTANCE, PR_SENSITIVITY = 0x0E080003, 0x0E070003, 0x00170003, 0x00360003
RES_AND, RES_OR, RES_NOT, RES_CONTENT, RES_PROPERTY, RES_BITMASK, RES_EXIST, RES_SUB, RES_COMMENT = 0, 1, 2, 3, 4, 6, 8, 9, 10
RELOP_LT, RELOP_LE, RELOP_GT, RELOP_GE, RELOP_EQ, RELOP_NE, RELOP_MEMBER_OF_DL = 0, 1, 2, 3, 4, 5, 100
LOOSE = 0x50001  # FL_SUBSTRING | FL_IGNORECASE | FL_LOOSE
LEE = ("lee", "Lee Park", "lee@example.com")

# The Edit Rule dialog's controls (template 201)
FROM_BOX, SENT_TO_BOX, TO_ME, CC_ME, SUBJECT_BOX, BODY_BOX = 2003, 2006, 2007, 2008, 2009, 2010
EXIT, ALERT, ALERT_ACTION, DELETE, MOVE, MOVE_FOLDER, COPY, COPY_FOLDER = 2128, 2018, 2019, 2076, 2013, 2015, 2031, 2032
FORWARD, FORWARD_BOX, METHOD, REPLY, CUSTOM, CUSTOM_LIST, CUSTOM_BOX = 2028, 2033, 2166, 2025, 2043, 2088, 2044
ADVANCED, CHECK_NAMES = 2080, 2090
# The Advanced dialog's
AT_LEAST, AT_MOST, UNREAD, ATTACHMENTS, NOT_MATCH = 2045, 2046, 2081, 2049, 2082
IMPORTANCE, IMPORTANCE_LIST, SENSITIVITY, SENSITIVITY_LIST = 2157, 2004, 2161, 2160


def _find(emu, control_id, window=None):
    from windowsharness import user32

    windows = user32.windows(emu)
    active = window or user32.GetActiveWindow(emu)
    todo = list(windows[active].children)
    while todo:
        h = todo.pop()
        if windows[h].menu == control_id:
            return h
        todo += windows[h].children
    raise LookupError((control_id, windows[active].text))


def click(control_id):
    """A step: click the active window's control whose ID is `control_id`."""
    from windowsharness import user32

    return lambda emu: user32.click(emu, _find(emu, control_id), 2, 2)


def typed(control_id, text):
    """A step: click into the active window's control `control_id` and type `text`."""
    from windowsharness import user32

    def step(emu):
        user32.set_focus(emu, _find(emu, control_id))
        user32.type_text(emu, text)
    return step


def ok(title):
    """A step: click the OK button of the window titled `title`."""
    from windowsharness import user32

    def step(emu):
        windows = user32.windows(emu)
        window = max(h for h, w in windows.items() if w.text == title)
        user32.click(emu, next(h for h, w in windows.items() if w.parent == window and w.text == b"OK"), 2, 2)
    return step


def pick(control_id, index):
    """A step: choose item `index` of the active window's combo box `control_id`, as the user's click does."""
    from windowsharness import user32

    def step(emu):
        box = _find(emu, control_id)
        user32.send(emu, box, 0x014E, index, 0)  # CB_SETCURSEL
        parent = user32.windows(emu)[box].parent
        user32.send(emu, parent, 0x0111, (1 << 16) | control_id, box)  # WM_COMMAND, CBN_SELCHANGE
    return step


def listed(seen, key="list"):
    """A step: the Inbox Assistant's rule list (2108), as its items."""
    from windowsharness import user32

    def step(emu):
        seen[key] = drawn(emu, _find(emu, 2108))
    return step


def shows(drawn_texts, *texts):
    """Whether the rule list drew `texts`, each whole or cut to fit its column and ended with "..."."""
    return len(drawn_texts) == len(texts) and all(
        d == t or (d.endswith(b"...") and t.startswith(d[:-3])) for d, t in zip(drawn_texts, texts))


def drawn(emu, hwnd):
    """The texts a window draws when it is painted again (an owner-drawn list's are drawn by its dialog)."""
    from windowsharness import user32

    emu.gdi_log.clear()
    user32.invalidate(emu, hwnd, None, True, False)
    user32.UpdateWindow(emu, hwnd)
    return [args[1] for name, _, args, _ in emu.gdi_log if name == "Text" and args[1]]


INBOX_ASSISTANT_KEYS = [ALT, ord("T")] + [DOWN] * 6 + [ENTER]  # Tools, the seventh item: "Inbox Assistant..."


def assistant_rule(keys, setup=None, others=(), pst=False, messages=()):
    """Outlook 97 without the Rules Wizard: Tools, Inbox Assistant, Add Rule, `keys` in the Edit Rule dialog, its
    OK, and the Inbox Assistant's OK. Returns the Inbox's rules, the server and what the steps saw (the rule list
    as "list")."""
    from windowsharness import exstore, outlook97

    from test_exchange import _exchange

    emu, server = _exchange(rules_wizard=False, others=others, pst=pst)
    seen = {"server": server, "emu": emu}
    if setup:
        setup(emu, server, seen)
    steps = outlook97.drive(emu, INBOX_ASSISTANT_KEYS + [(ALT, ord("A"))] + [
        k(seen) if getattr(k, "wants_seen", False) else k for k in keys] + [
        ok(b"Edit Rule"), listed(seen), ok(b"Inbox Assistant")])
    stopped = outlook97.start(emu)
    assert stopped.kind == "idle" and not steps, (stopped, steps, emu.messages)
    assert emu.messages == list(messages)
    inbox = server.store(server.mailboxes[0]).special[exstore.SPECIAL.index("Inbox")]
    return inbox.rules, server, seen


def condition(rule):
    from windowsharness import exstore

    return rule[exstore.PR_RULE_CONDITION].decoded


def actions(rule):
    from windowsharness import exstore

    return rule[exstore.PR_RULE_ACTIONS].decoded


def content(tag, text, fuzzy=LOOSE):
    """A RES_CONTENT as the assistants write it: its value's tag is the property's type with ID 0x0001."""
    return {"rt": RES_CONTENT, "fuzzy": fuzzy, "tag": tag, "prop": (0x00010000 | tag & 0xFFFF, text)}


def prop(op, tag, value):
    """A RES_PROPERTY, its value's tag again the property's type with ID 0x0001."""
    return {"rt": RES_PROPERTY, "op": op, "tag": tag, "prop": (0x00010000 | tag & 0xFFFF, value)}


DELETE_KEYS = [click(DELETE)]


# ----- conditions -----------------------------------------------------------------------------------------------

def _entry(server, alias):
    return next(e for e in server.directory.entries if e.props.get(0x3A00001E) == alias)


def team(emu, server, seen):
    """Set-up: a distribution list "Team" (alias team) in the directory, with Lee in it."""
    server.directory.add_distribution_list("team", "Team", [server.mailboxes[1]])


def _show(rule):
    print(condition(rule), actions(rule))


def person(server, alias, test):
    """The RES_COMMENT the assistants put around a test of one person (kind 1): the directory's entry ID, display
    name and PR_DISPLAY_TYPE for it."""
    entry = _entry(server, alias)
    return {"rt": RES_COMMENT, "values": [(0x60000003, 1), (0x00010102, entry.props[0x0FFF0102]),
                                          (0x0001001E, entry.props[0x3001001E]), (0x39000003, entry.props[0x39000003])],
            "res": test}


def sender_is(server, alias):
    return prop(RELOP_EQ, PR_SENDER_SEARCH_KEY, _entry(server, alias).props[PR_SEARCH_KEY])


def recipient_is(server, alias):
    return {"rt": RES_SUB, "tag": PR_MESSAGE_RECIPIENTS, "res": person(server, alias, prop(
        RELOP_EQ, PR_SEARCH_KEY, _entry(server, alias).props[PR_SEARCH_KEY]))}


def to_me():
    return prop(RELOP_NE, PR_MESSAGE_TO_ME, False)


def cc_me():
    return prop(RELOP_NE, PR_MESSAGE_CC_ME, False)


CHECK = (ALT, ord("K"))  # Check Names: EMSABP32 resolves the From and Sent To boxes


CONDITIONS = {
    "body": ([typed(BODY_BOX, "text")], lambda server: content(PR_BODY, "text"), [b"BODY:text"]),
    "to me": ([click(TO_ME)], lambda server: to_me(), [b"Sent Directly to Me"]),
    "cc me": ([click(CC_ME)], lambda server: cc_me(), [b"Copied to Me"]),
    "to and cc me": ([click(TO_ME), click(CC_ME)], lambda server: {"rt": RES_OR, "list": [cc_me(), to_me()]},
                     [b"Sent Directly to Me; Copied to Me"]),
    "from": ([typed(FROM_BOX, "Lee"), CHECK], lambda server: person(server, "lee", sender_is(server, "lee")),
             [b"FROM:Lee Park"]),
    "from a list": ([typed(FROM_BOX, "Team"), CHECK], lambda server: person(server, "team", {"rt": RES_OR, "list": [
        prop(RELOP_MEMBER_OF_DL, PR_SENDER_ENTRYID, _entry(server, "team").props[0x0FFF0102]),
        sender_is(server, "team")]}), [b"FROM:Team"]),
    "from two": ([typed(FROM_BOX, "Lee; Team"), CHECK], lambda server: {"rt": RES_OR, "list": [
        person(server, "lee", sender_is(server, "lee")), person(server, "team", {"rt": RES_OR, "list": [
            prop(RELOP_MEMBER_OF_DL, PR_SENDER_ENTRYID, _entry(server, "team").props[0x0FFF0102]),
            sender_is(server, "team")]})]}, [b"FROM:Lee Park;Team"]),
    "sent to": ([typed(SENT_TO_BOX, "Lee"), CHECK], lambda server: recipient_is(server, "lee"), [b"TO:Lee Park"]),
    "sent to a list": ([typed(SENT_TO_BOX, "Team"), CHECK], lambda server: recipient_is(server, "team"),
                       [b"TO:Team"]),
    "sent to or to me": ([typed(SENT_TO_BOX, "Lee"), CHECK, click(TO_ME)], lambda server: {"rt": RES_OR, "list": [
        to_me(), recipient_is(server, "lee")]}, None),
    "anded": ([typed(SUBJECT_BOX, "hello"), typed(FROM_BOX, "Lee"), CHECK, click(TO_ME)],
              lambda server: {"rt": RES_AND, "list": [content(PR_SUBJECT, "hello"),
                                                      person(server, "lee", sender_is(server, "lee")), to_me()]},
              [b"SUBJECT:hello; FROM:Lee Park; Sent Directly to Me"]),
}


@pytest.mark.timeout(900)
@pytest.mark.parametrize("name", list(CONDITIONS))
def test_a_condition_box_makes_its_restriction_and_text(name):
    """Each condition box of the Edit Rule dialog, with Delete as the action: the restriction the rule reaches the
    server with, and the rule list's condition text. People are typed and resolved with Check Names, so they are
    the directory's entries as EMSABP32 gives them: Lee (a mailbox) and Team (a distribution list holding Lee)."""
    keys, expected, text = CONDITIONS[name]
    (rule,), server, seen = assistant_rule(keys + DELETE_KEYS, setup=team, others=[LEE])
    assert condition(rule) == expected(server)
    if text is not None:  # cut to fit its column, ending with "..."
        assert seen["list"] == text + [b"DELETE"] or (seen["list"][1:] == [b"DELETE"] and seen["list"][0].endswith(
            b"...") and text[0].startswith(seen["list"][0][:-3]))


@pytest.mark.timeout(900)
def test_subject_words_split_at_semicolons_and_kept_as_typed():
    """Several words separated by ";" give a RES_OR with one test for each, each word as typed (" world")."""
    (rule,), _, seen = assistant_rule([typed(SUBJECT_BOX, "hello; world")] + DELETE_KEYS)
    assert condition(rule) == {"rt": RES_OR, "list": [content(PR_SUBJECT, "hello"), content(PR_SUBJECT, " world")]}
    assert seen["list"] == [b"SUBJECT:hello; world", b"DELETE"]


# ----- the Advanced dialog ------------------------------------------------------------------------------------------

SELECTED_FORMS, FOLDER, DOCUMENT = 1, 2, 3  # "Show properties of" (0x68010003)


def advanced(test, show=SELECTED_FORMS):
    """The RES_COMMENT around the Advanced dialog's restriction (kind 2), with "Show properties of" (0x68010003)."""
    return {"rt": RES_COMMENT, "values": [(0x60000003, 2), (0x68010003, show)], "res": test}


def bitmask(op, tag, mask):
    return {"rt": RES_BITMASK, "op": op, "tag": tag, "mask": mask}


ADVANCED_BOXES = {
    "at least 5": ([typed(AT_LEAST, "5")], prop(RELOP_GE, PR_MESSAGE_SIZE, 5 * 1024 - 1023), b"SIZE: >=5K"),
    "at most 5": ([typed(AT_MOST, "5")], prop(RELOP_LE, PR_MESSAGE_SIZE, 5 * 1024), b"SIZE: <5K"),
    "attachments": ([click(ATTACHMENTS)], bitmask(1, PR_MESSAGE_FLAGS, 0x10), b"W/ATTS"),
    "importance high": ([click(IMPORTANCE)], prop(RELOP_EQ, PR_IMPORTANCE, 2), b"IMPORTANCE:High"),
    "importance low": ([click(IMPORTANCE), pick(IMPORTANCE_LIST, 2)], prop(RELOP_EQ, PR_IMPORTANCE, 0),
                       b"IMPORTANCE:Low"),
    "sensitivity confidential": ([click(SENSITIVITY), pick(SENSITIVITY_LIST, 3)], prop(RELOP_EQ, PR_SENSITIVITY, 3),
                                 b"SENSITIVITY:Confidential"),
    "size range and attachments": ([typed(AT_LEAST, "5"), typed(AT_MOST, "9"), click(ATTACHMENTS)],
                                   {"rt": RES_AND, "list": [prop(RELOP_GE, PR_MESSAGE_SIZE, 5 * 1024 - 1023),
                                                            prop(RELOP_LE, PR_MESSAGE_SIZE, 9 * 1024),
                                                            bitmask(1, PR_MESSAGE_FLAGS, 0x10)]}, None),
}


@pytest.mark.timeout(900)
@pytest.mark.parametrize("name", list(ADVANCED_BOXES))
def test_an_advanced_box_makes_its_restriction_and_text(name):
    """Each box of the Advanced dialog, with Delete: the restriction, inside the Advanced comment with "Show
    properties of" Folder (2), and the rule list's text."""
    keys, test, text = ADVANCED_BOXES[name]
    (rule,), _, seen = assistant_rule([click(ADVANCED)] + keys + [ok(b"Advanced")] + DELETE_KEYS)
    print(condition(rule), seen["list"])
    assert condition(rule) == advanced(test)
    if text is not None:
        assert seen["list"] == [text + b"; ", b"DELETE"] or seen["list"] == [text, b"DELETE"]


@pytest.mark.timeout(900)
def test_only_items_that_do_not_match_wraps_the_whole_condition_in_res_not():
    """Subject "hello" and, in the Advanced dialog, attachments and "Only items that do not match": RES_NOT around
    the RES_AND of the subject test and the Advanced comment."""
    (rule,), _, seen = assistant_rule([typed(SUBJECT_BOX, "hello"), click(ADVANCED), click(ATTACHMENTS),
                                       click(NOT_MATCH), ok(b"Advanced")] + DELETE_KEYS)
    print(condition(rule), seen["list"])
    assert condition(rule) == {"rt": RES_NOT, "res": {"rt": RES_AND, "list": [
        content(PR_SUBJECT, "hello"), advanced(bitmask(1, PR_MESSAGE_FLAGS, 0x10))]}}
    assert seen["list"][0].startswith(b"NOT:SUBJECT:hello")


@pytest.mark.timeout(900)
@pytest.mark.parametrize("setup", [None, "expense"], ids=["no forms", "a form in the Inbox's library"])
def test_the_inbox_assistant_s_advanced_dialog_opens_on_selected_forms_with_folder_and_unread_greyed_out(setup):
    """The Inbox Assistant's Advanced dialog, opened on a new rule: "Show properties of" is on Selected forms, and
    Folder and "Only unread items" are greyed out, with or without a form (Expense Report) in the Inbox's forms
    library."""
    if setup == "expense":
        def setup(emu, server, seen):
            from windowsharness import exstore

            from test_exchange import _form_description

            store = server.store(server.mailboxes[0])
            store.add_message(store.special[exstore.SPECIAL.index("Inbox")],
                              _form_description("IPM.Note.Expense", "Expense Report", "Claim travel expenses", ()))
    from windowsharness import user32

    seen = {}

    def look(emu):
        windows = user32.windows(emu)
        for name, ident in (("selected forms", 2083), ("folder", 2084), ("document", 2087), ("unread", UNREAD)):
            h = _find(emu, ident)
            seen[name] = (user32.IsWindowEnabled(emu, h), windows[h].control.get("check"))
    assistant_rule([typed(SUBJECT_BOX, "hello"), click(ADVANCED), look, ok(b"Advanced")] + DELETE_KEYS,
                   setup=setup)
    assert seen == {"selected forms": (1, 1), "folder": (0, 0), "document": (1, 0), "unread": (0, 0)}


# ----- actions ------------------------------------------------------------------------------------------------------

def choose_folder(*path):
    """A step: in the folder dialog (its tree, 3612), open each folder of `path` by its name, select the last,
    and OK, as the user's clicks do."""
    from windowsharness import treeview, user32

    def step(emu):
        tree_window = _find(emu, 3612)
        win = user32.windows(emu)[tree_window]
        tree = treeview._tree(emu, win)
        handles = tree["top"]
        handle = 0
        for name in path:
            handle = next(h for h in handles if treeview.text_of(emu, win, h) == name)
            treeview.expand(emu, win, handle, treeview.TVE_EXPAND, user=True)
            handles = tree["items"][handle].children
        treeview.select(emu, win, treeview.TVGN_CARET, handle, treeview.TVC_BYMOUSE)
        user32.click(emu, _find(emu, 1), 2, 2)
    return step


def folder_names(seen):
    """A step: the folder dialog's tree, as (depth, name) of each item, opened as far as it goes."""
    from windowsharness import treeview, user32

    def step(emu):
        win = user32.windows(emu)[_find(emu, 3612)]
        tree = treeview._tree(emu, win)
        out = []

        def walk(handles, depth):
            for h in handles:
                out.append((depth, treeview.text_of(emu, win, h)))
                treeview.expand(emu, win, h, treeview.TVE_EXPAND, user=True)
                walk(tree["items"][h].children, depth + 1)
        walk(list(tree["top"]), 0)
        seen["tree"] = out
    return step


def archive(emu, server, seen):
    """Set-up: a folder "Archive" in Kim's mailbox, under the top of the information store."""
    from windowsharness import exstore

    store = server.store(server.mailboxes[0])
    seen["archive"] = store.folder("Archive", store.special[exstore.SPECIAL.index("Top of Information Store")])
    team(emu, server, seen)


MAILBOX = (b"Microsoft Exchange", b"Mailbox - kim")  # the folder dialog's tree


def _folder_action(kind, folder):
    def check(rule, server, seen):
        (action,) = actions(rule)
        assert (action["type"], action["flavor"], action["flags"]) == (kind, 0, 0)
        assert action["folder"] == seen[folder].fid
    return check


@pytest.mark.timeout(900)
@pytest.mark.parametrize("keys, check, provider, text", [
    ([click(MOVE), click(MOVE_FOLDER), choose_folder(*MAILBOX, b"Archive")], _folder_action(1, "archive"),
     "MSFT:TDX Rules", b"MOVE TO:Archive"),
    ([click(COPY), click(COPY_FOLDER), choose_folder(*MAILBOX, b"Archive")], _folder_action(2, "archive"),
     "MSFT:TDX Rules", b"COPY TO:Archive"),
], ids=["move", "copy"])
def test_move_and_copy_to_a_folder_of_the_mailbox(keys, check, provider, text):
    """Move to and Copy to a folder of Kim's mailbox, picked in the extension's folder dialog: OP_MOVE or OP_COPY
    naming the folder, in this store. The mailbox is the Exchange private store, so the rule doesn't need this
    computer: its provider has no GUID. The rule list shows the folder's name."""
    seen = {}
    rules, server, seen = assistant_rule([typed(SUBJECT_BOX, "hello")] + keys, setup=archive, others=[LEE])
    (rule,) = rules
    print(actions(rule), seen["list"])
    check(rule, server, seen)
    from windowsharness import exstore
    assert rule[exstore.PR_RULE_PROVIDER] == provider
    assert shows(seen["list"], b"SUBJECT:hello", text)


@pytest.mark.timeout(900)
def test_move_to_the_top_of_the_mailbox_shows_the_store_s_name():
    """Move to the top of the mailbox's folders (its PR_IPM_SUBTREE_ENTRYID): the rule list shows the store's
    name."""
    from windowsharness import exstore

    (rule,), server, seen = assistant_rule([typed(SUBJECT_BOX, "hello"), click(MOVE), click(MOVE_FOLDER),
                                            choose_folder(*MAILBOX)], setup=archive, others=[LEE])
    print(actions(rule), seen["list"])
    store = server.store(server.mailboxes[0])
    assert actions(rule)[0]["folder"] == store.special[exstore.SPECIAL.index("Top of Information Store")].fid
    assert shows(seen["list"], b"SUBJECT:hello", b"MOVE TO:Mailbox - kim")


@pytest.mark.timeout(900)
def test_the_folder_dialog_lists_the_profile_s_stores():
    seen = {}

    def keep(emu, server, s):
        archive(emu, server, s)
        seen.update(s)
    assistant_rule([typed(SUBJECT_BOX, "hello"), click(MOVE), click(MOVE_FOLDER), lambda emu: folder_names(seen)(emu),
                    choose_folder(*MAILBOX, b"Archive")], setup=keep, others=[LEE])
    print(seen["tree"])


@pytest.mark.timeout(900)
@pytest.mark.parametrize("method, flavor", [(0, 0), (1, 3), (2, 4)])
def test_forward_s_method_is_its_flavor(method, flavor):
    """Forward to Lee (Check Names), with Method Standard, Leave message intact or Insert message as an attachment:
    OP_FORWARD with flavor 0, 3 or 4 and Lee as its recipient. The rule list shows "FORWARD TO:" and the name."""
    (rule,), server, seen = assistant_rule([typed(SUBJECT_BOX, "hello"), click(FORWARD), typed(FORWARD_BOX, "Lee"),
                                            CHECK, pick(METHOD, method)], others=[LEE])
    (action,) = actions(rule)
    print(action, seen["list"])
    assert (action["type"], action["flavor"]) == (7, flavor)  # OP_FORWARD
    assert _entry(server, "lee").props[0x0FFF0102] in action["data"]
    assert seen["list"] == [b"SUBJECT:hello", b"FORWARD TO:..."]  # "Lee Park" cut to fit the column


WAVE = "C:\\DING.WAV"


def wave(emu, server, seen):
    """Set-up: a wave file, C:\\DING.WAV."""
    emu.files[WAVE] = bytearray(b"RIFF\x24\0\0\0WAVEfmt ")


@pytest.mark.timeout(900)
@pytest.mark.parametrize("keys, data, text", [
    ([typed(2077, "Hello")], b"nT=     0;Hello\0", b"ALERT:Hello"),
    ([typed(2077, "Hello"), click(2058), typed(2070, WAVE)], b"nT=    11C:\\DING.WAV;Hello\0", b"ALERT:Sound, Hello"),
    ([click(2057), click(2058), typed(2070, WAVE)], b"nF=    11C:\\DING.WAV;\0", b"ALERT:Sound"),
    ([], b"nT=     0;\0", b"ALERT:"),
], ids=["text", "sound and text", "sound", "neither"])
def test_alert_with_writes_its_data_and_text(keys, data, text):
    """Alert with, Action...: "Notify with the text" (2057, on), its text (2077), Play (2058) and the sound's
    file (2070), a wave file that is there (OK refuses one that can't be played). OP_DEFER_ACTION with the
    alert's data, and the rule's provider gets the profile's GUID."""
    from windowsharness import exstore

    (rule,), _, seen = assistant_rule([typed(SUBJECT_BOX, "hello"), click(ALERT), click(ALERT_ACTION)] + keys +
                                      [ok(b"Alert Actions")], setup=wave)
    (action,) = actions(rule)
    print(action, seen["list"])
    assert (action["type"], action["data"]) == (exstore.OP_DEFER_ACTION, data)
    provider = rule[exstore.PR_RULE_PROVIDER]
    assert provider.startswith("MSFT:TDX Rules") and len(provider) == len("MSFT:TDX Rules") + 32
    assert shows(seen["list"], b"SUBJECT:hello", text)


@pytest.mark.timeout(900)
def test_do_not_process_subsequent_rules_adds_st_exit_level_and_no_text():
    """Forward to Lee and "Do not process subsequent rules": the state is ST_ENABLED | ST_EXIT_LEVEL, and the rule
    list shows only the forward."""
    from windowsharness import exstore

    (rule,), _, seen = assistant_rule([typed(SUBJECT_BOX, "hello"), click(FORWARD), typed(FORWARD_BOX, "Lee"), CHECK,
                                       click(EXIT)], others=[LEE])
    assert rule[exstore.PR_RULE_STATE] == 0x11 and shows(seen["list"], b"SUBJECT:hello", b"FORWARD TO:Lee Park")


@pytest.mark.timeout(900)
def test_reply_with_needs_a_template():
    """Reply with ticked and no template made: the Edit Rule dialog's OK refuses the rule."""
    from windowsharness import outlook97

    from test_exchange import _exchange

    emu, server = _exchange(rules_wizard=False)
    steps = outlook97.drive(emu, INBOX_ASSISTANT_KEYS + [(ALT, ord("A")), typed(SUBJECT_BOX, "hello"), click(REPLY),
                                                         ok(b"Edit Rule"), ESC, ESC])
    assert outlook97.start(emu).kind == "idle" and not steps
    assert emu.messages == ["The rule could not be added. You must create a reply template. In the Edit Rule dialog "
                            "box, select Reply With and then choose Template."]


def adcontac(emu, server, seen):
    """Set-up: Exchange 5.5's sample custom action, AdContac.dll, installed as its read-me says."""
    from windowsharness import outlook97

    outlook97.install_custom_action(emu, "AdContac.DLL", "ADCONTAC.REG", "D:\\WINNT\\SYSTEM32")


def custom_items(seen):
    from windowsharness import user32

    def step(emu):
        seen["custom"] = [text for text, _ in user32.windows(emu)[_find(emu, CUSTOM_LIST)].control["items"]]
    return step


@pytest.mark.timeout(900)
def test_custom_lists_the_registry_s_custom_actions_and_writes_their_name_and_command():
    """Custom: the list holds the names under HKLM\\SOFTWARE\\Microsoft\\Exchange\\Client\\Custom Actions, here
    AdContac's. The box beside it (2044) is read-only, so typing in it changes nothing. Picking the action gives
    OP_DEFER_ACTION "p=", the name's length in 8 characters, the name, ";" and its command, here none. The rule
    needs this computer: its provider has the profile's GUID. The rule list shows "CUSTOM:" and the name."""
    from windowsharness import exstore

    got = {}

    def keep(emu, server, seen):
        adcontac(emu, server, seen)
        got.update(seen)

    (rule,), _, seen = assistant_rule([typed(SUBJECT_BOX, "hello"), click(CUSTOM),
                                       lambda emu: custom_items(got)(emu), pick(CUSTOM_LIST, 0),
                                       typed(CUSTOM_BOX, "xyz")], setup=keep)
    (action,) = actions(rule)
    print(got.get("custom"), action, seen["list"])
    (name,) = got["custom"]
    assert (action["type"], action["data"]) == (exstore.OP_DEFER_ACTION,
                                                b"p=%8d" % len(name) + name + b";\0")
    assert len(rule[exstore.PR_RULE_PROVIDER]) == len("MSFT:TDX Rules") + 32
    assert shows(seen["list"], b"SUBJECT:hello", b"CUSTOM:" + name)


# ----- which rules are the assistant's, and saving ------------------------------------------------------------------

def _count(seen, key):
    from windowsharness import user32

    def step(emu):
        seen.setdefault(key, []).append(len(user32.windows(emu)[_find(emu, 2108)].control["items"]))
    return step


GUID = "0123456789ABCDEF0123456789ABCDEF"


@pytest.mark.timeout(900)
@pytest.mark.parametrize("provider, listed", [
    ("MSFT:TDX Rules", [1, 1]),
    ("MSFT:TDX Rules" + GUID, [1, 0]),  # another profile's
    ("MSFT:TDX Rules" + "F" * 32, [1, 0]),
    ("MSFT:TDX Rules" + GUID.lower(), [1, 0]),
    ("MSFT:TDX Rules" + GUID + "X", [1, 0]),
    ("msft:tdx rules", [0, 0]),  # compared with case
    ("MSFT:TDX OOF Rules", [0, 0]),
    ("RuleOrganizer", [0, 0]),
])
def test_the_inbox_assistant_lists_rules_by_their_provider(provider, listed):
    """A rule on the Inbox with `provider`: listed with "Show rules for all profiles" on, as it is when the
    profile's GUID is first made, and then off. The rule is left on the server either way."""
    from windowsharness import exstore, outlook97

    from test_exchange import _exchange

    rule = base_rule()
    emu, server = _exchange(rules_wizard=False)
    store = server.store(server.mailboxes[0])
    inbox = store.special[exstore.SPECIAL.index("Inbox")]
    store.add_rules(inbox, [{**{k: v for k, v in rule.items() if k != exstore.PR_RULE_ID},
                             exstore.PR_RULE_PROVIDER: provider}])
    seen = {}
    steps = outlook97.drive(emu, INBOX_ASSISTANT_KEYS + [_count(seen, "n"), click(2114), _count(seen, "n"),
                                                         ok(b"Inbox Assistant")])
    assert outlook97.start(emu).kind == "idle" and not steps and emu.messages == []
    assert seen["n"] == listed
    assert [r[exstore.PR_RULE_PROVIDER] for r in inbox.rules] == [provider]


def _modify_rules(seen):
    """Set-up: record each RopModifyRules the server gets, as (flags, [(RuleDataFlags, the property tags sent)])."""
    from windowsharness import exstore

    def setup(emu, server, s):
        session = exstore.Session
        original = session.rop_41
        seen["restore"] = lambda: setattr(session, "rop_41", original)

        def rop_41(self, r, w, handles):
            copy = exstore.In(r.data)
            copy.at = r.at
            copy.u8()
            copy.u8()
            flags = copy.u8()
            rows = []
            for _ in range(copy.u16()):
                row_flags = copy.u8()
                rows.append((row_flags, [copy.tagged()[0] for _ in range(copy.u16())]))
            seen.setdefault("modify", []).append((flags, rows))
            return original(self, r, w, handles)
        session.rop_41 = rop_41
    return setup


@pytest.mark.timeout(900)
def test_a_new_rule_is_saved_with_six_properties():
    """OK in the Inbox Assistant saves with one RopModifyRules, flags 0: a new rule is a ROW_ADD with exactly
    PR_RULE_SEQUENCE, PR_RULE_STATE, PR_RULE_CONDITION, PR_RULE_ACTIONS, PR_RULE_USER_FLAGS and PR_RULE_PROVIDER, in
    that order. No PR_RULE_NAME, PR_RULE_LEVEL or PR_RULE_PROVIDER_DATA."""
    seen = {}
    try:
        assistant_rule([typed(SUBJECT_BOX, "hello")] + DELETE_KEYS, setup=_modify_rules(seen))
    finally:
        seen["restore"]()
    assert seen["modify"] == [(0, [(1, [0x66760003, 0x66770003, 0x667900FD, 0x668000FE, 0x66780003, 0x6681001E])])]


# ----- deferred action messages -------------------------------------------------------------------------------------

DEFERRED_ACTION, DEFERRED_ERROR = "IPC.Microsoft Exchange 4.0.Deferred Action", "IPC.Microsoft Exchange 4.0.Deferred Error"
MAIL = {0x0037001E: "Hello", 0x1000001E: "Hi there", 0x0042001E: "Lee Park", 0x0C1A001E: "Lee Park",
        0x0C1E001E: "SMTP", 0x0C1F001E: "lee@example.com"}


def base_rule():
    """The Inbox Assistant's own rule, "Hello" in Subject and Delete, as it saved it (test_exchange's, made once).
    Call it before _exchange(): making it the first time runs an Outlook of its own on the same reused emulator."""
    from test_exchange import _assistant_rules

    (rule,), _ = _assistant_rules()
    return rule


def defer_rule(store, rule, data, provider="MSFT:TDX Rules", sequence=100):
    """`rule` (base_rule()) with one action, OP_DEFER_ACTION with `data`, added to the Inbox of `store`. Its
    provider is the name alone unless given, which is this profile's. Returns it."""
    from windowsharness import exstore

    raw = struct.pack("<HHBII", 1, 9 + len(data), exstore.OP_DEFER_ACTION, 0, 0) + data
    inbox = store.special[exstore.SPECIAL.index("Inbox")]
    store.add_rules(inbox, [{**{k: v for k, v in rule.items() if k != exstore.PR_RULE_ID},
                             exstore.PR_RULE_SEQUENCE: sequence, exstore.PR_RULE_STATE: 1,
                             exstore.PR_RULE_PROVIDER: provider,
                             exstore.PR_RULE_ACTIONS: exstore.Encoded(raw, exstore.read_actions(exstore.In(raw)))}])
    return inbox.rules[-1]


def new_items(seen, key="new items"):
    """A step: the windows shown, and New Items of Interest's text (1004) and list (1003), when it is shown."""
    from windowsharness import user32

    def step(emu):
        windows = user32.windows(emu)
        shown = {w.text: h for h, w in windows.items() if not w.parent and user32.IsWindowVisible(emu, h)}
        window = shown.get(b"New Items of Interest")
        if window is None:
            seen[key] = None
            return
        controls = {windows[c].menu: windows[c] for c in windows[window].children}
        seen[key] = (controls[1004].text, [text for text, _ in controls[1003].control["items"]],
                     {k: (c.cls.name, c.text) for k, c in controls.items()})
    return step


def _daf(server):
    from windowsharness import exstore

    return server.store(server.mailboxes[0]).special[exstore.SPECIAL.index("Deferred Action")]


def run_outlook(emu, keys):
    from windowsharness import outlook97

    steps = outlook97.drive(emu, keys)
    stopped = outlook97.start(emu)
    assert stopped.kind == "idle" and not steps, (stopped, steps, emu.messages)


@pytest.mark.timeout(900)
@pytest.mark.parametrize("data, sound, listed", [
    (b"nT=    11C:\\DING.WAV;Hello\0", True, True),
    (b"nF=    11C:\\DING.WAV;Hello\0", True, False),
    (b"nT=     0;Hello\0", False, True),
], ids=["sound and text", "sound", "text"])
def test_an_alert_for_mail_that_arrives_plays_its_sound_and_lists_the_message(data, sound, listed):
    """An alert rule, and mail that matches arriving while Outlook runs: the server leaves a deferred action
    message, which the extension handles at once. It plays the sound asynchronously (sndPlaySound with
    SND_ASYNC) and, with T, lists the message in New Items of Interest with the alert's text. The deferred action
    message is deleted."""
    from windowsharness import exstore

    from test_exchange import _exchange

    rule = base_rule()
    emu, server = _exchange(rules_wizard=False)
    emu.files[WAVE] = bytearray(b"RIFF\x24\0\0\0WAVEfmt ")
    defer_rule(server.store(server.mailboxes[0]), rule, data)
    seen = {}
    run_outlook(emu, [*arrives(server), new_items(seen)])
    sounds = _played(emu)
    assert sounds == ([(WAVE, 1)] if sound else [])  # SND_ASYNC
    if listed:
        assert seen["new items"][:2] == (b"Hello", [b"Lee Park"]) or seen["new items"][0] == b"Hello"
    else:
        assert seen["new items"] is None
    assert _daf(server).messages == []


@pytest.mark.timeout(900)
def test_an_alert_found_at_start_up_makes_no_sound():
    """Mail that matches an alert rule with a sound arrives while Outlook isn't running, so the deferred action
    message is in the Deferred Action Folder when Outlook starts. The extension, on the timer of its hidden
    DafProcessorClass window, lists the message in New Items of Interest but plays no sound, and deletes the
    deferred action message."""
    from windowsharness import user32

    from test_exchange import _exchange

    rule = base_rule()
    emu, server = _exchange(rules_wizard=False)
    emu.files[WAVE] = bytearray(b"RIFF\x24\0\0\0WAVEfmt ")
    defer_rule(server.store(server.mailboxes[0]), rule, b"nT=    11C:\\DING.WAV;Hello\0")
    server.deliver("kim", MAIL)
    assert len(_daf(server).messages) == 1
    seen = {}

    def classes(emu):
        seen["classes"] = {w.cls.name for w in user32.windows(emu).values()}
    run_outlook(emu, [new_items(seen, "at once"), emptied(server), new_items(seen), classes])
    assert seen["at once"] is None  # not yet at the first idle: the start-up read is on a timer
    sounds = [s for s in emu.state.get("sounds_played", []) if isinstance(s[0], str) and s[0] != "MailBeep"]  # files, not the Assistant's own
    assert sounds == [] and seen["new items"][0] == b"Hello" and _daf(server).messages == []
    assert "DAFPROCESSORCLASS" in seen["classes"]  # names upper-cased by the harness


@pytest.mark.timeout(900)
def test_two_alerts_for_one_message_are_both_listed():
    """Two alert rules match one message: the server packs both alerts into one deferred action message (MS-OXORULE
    3.2.5.1.2, the rules having one provider), and New Items of Interest lists the message twice. The newest is
    selected, and the box shows its text."""
    from windowsharness import user32

    from test_exchange import _exchange

    rule = base_rule()
    emu, server = _exchange(rules_wizard=False)
    store = server.store(server.mailboxes[0])
    defer_rule(store, rule, b"nT=     0;First\0", sequence=100)
    defer_rule(store, rule, b"nT=     0;Again\0", sequence=101)
    seen = {}
    run_outlook(emu, [*arrives(server), new_items(seen)])
    text, items, _ = seen["new items"]
    assert len(items) == 2 and text == b"Again"
    assert _daf(server).messages == []


@pytest.mark.timeout(900)
def test_an_alert_whose_message_is_gone_is_skipped():
    """The message an alert's deferred action message names was deleted before Outlook started: the alert is
    skipped without an error, and the deferred action message is deleted."""
    from windowsharness import exstore, outlook97

    from test_exchange import _exchange

    rule = base_rule()
    emu, server = _exchange(rules_wizard=False)
    store = server.store(server.mailboxes[0])
    defer_rule(store, rule, b"nT=     0;Hello\0")
    message = server.deliver("kim", MAIL)
    store.special[exstore.SPECIAL.index("Inbox")].messages.remove(message)
    seen = {}
    run_outlook(emu, [outlook97.started_up(), new_items(seen),
                      lambda emu: seen.update(errors=_shown(emu, b"Rules in Error"))])
    assert seen["new items"] is None and not seen["errors"] and _daf(server).messages == []
    assert emu.messages == []


def arrives(server, message=None):
    """Steps: the extension's start-up read over (outlook97.started_up), then `message` (MAIL) delivered to Kim while
    Outlook runs, and the extension done with the deferred action messages it leaves (emptied)."""
    from windowsharness import outlook97

    def deliver(emu):
        server.deliver("kim", MAIL if message is None else message)
        return emptied(server)
    return [outlook97.started_up(), deliver]


def emptied(server):
    """A step: wait until the extension has handled every deferred action message (the folder is empty)."""
    from windowsharness import outlook97

    return outlook97.until(lambda emu: not _daf(server).messages, "the Deferred Action Folder emptied")


def listed_items(count):
    """A step: wait until New Items of Interest lists `count` items."""
    from windowsharness import outlook97, user32

    def listed(emu):
        windows = user32.windows(emu)
        for h, w in windows.items():
            if w.text == b"New Items of Interest":
                (box,) = [windows[c] for c in w.children if windows[c].menu == 1003]
                return len(box.control["items"]) == count
        return False
    return outlook97.until(listed, f"New Items of Interest listing {count} items")


def shown_window(title):
    """A step: wait until a top-level window titled `title` is shown."""
    from windowsharness import outlook97

    return outlook97.shown(title)


def _shown(emu, title):
    from windowsharness import user32

    return any(w.text == title and user32.IsWindowVisible(emu, h) for h, w in user32.windows(emu).items())


@pytest.mark.timeout(900)
def test_other_classes_in_the_deferred_action_folder_are_left():
    """A message of another class (IPC.Note) in the Deferred Action Folder, with this profile's provider, is left
    there."""
    from windowsharness import exstore

    from test_exchange import _exchange

    emu, server = _exchange(rules_wizard=False)
    store = server.store(server.mailboxes[0])
    inbox = store.special[exstore.SPECIAL.index("Inbox")]
    message = server.deliver("kim", MAIL)
    store.add_message(_daf(server), {exstore.PR_MESSAGE_CLASS: "IPC.Note", exstore.PR_RULE_PROVIDER: "MSFT:TDX Rules",
                                     exstore.PR_DAM_ORIGINAL_ENTRYID: store.message_entry_id(message),
                                     exstore.PR_RULE_FOLDER_ENTRYID: store.folder_entry_id(inbox),
                                     exstore.PR_DAM_BACK_PATCHED: False, exstore.PR_RULE_IDS: bytes(8),
                                     exstore.PR_DAM_ORIGINAL_SERVER_ID: exstore.server_id(inbox.fid, message.mid),
                                     exstore.PR_RULE_FOLDER_FID: inbox.fid})
    run_outlook(emu, [])
    assert [m.props[exstore.PR_MESSAGE_CLASS] for m in _daf(server).messages] == ["IPC.Note"]


def filetime(*date):
    import datetime

    return (datetime.datetime(*date) - datetime.datetime(1601, 1, 1)) // datetime.timedelta(microseconds=1) * 10


OTHER = "F" * 32


@pytest.mark.timeout(900)
@pytest.mark.parametrize("provider, made, turned_off", [
    ("MSFT:TDX Rules" + OTHER, (1995, 10, 1), True),  # another profile's, more than 60 days old
    ("MSFT:TDX OOF Rules" + OTHER, (1995, 10, 1), True),
    ("MSFT:TDX Rules" + OTHER, (1995, 12, 15), False),  # newer
    ("RuleOrganizer", (1995, 10, 1), False),
])
def test_another_profile_s_old_deferred_action_message_turns_off_its_rules(provider, made, turned_off):
    """Three rules on the Inbox: two of another profile (MSFT:TDX Rules and another GUID), enabled, and one of
    Outlook's (RuleOrganizer, ST_ENABLED | ST_ERROR). A deferred action message with `provider`, made at `made`,
    lists the first and the third in PR_RULE_IDS. The clock is at 1 January 1996, so 60 days back is 2 November
    1995. When Outlook starts, the extension's whole-folder read gives up on an old message of another profile:
    it clears ST_ENABLED in each rule listed, whatever its provider, and deletes the message. Others are left."""
    from windowsharness import exstore, outlook97

    from test_exchange import _exchange

    rule = base_rule()
    emu, server = _exchange(rules_wizard=False)
    store = server.store(server.mailboxes[0])
    inbox = store.special[exstore.SPECIAL.index("Inbox")]
    base = {k: v for k, v in rule.items() if k != exstore.PR_RULE_ID}
    store.add_rules(inbox, [{**base, exstore.PR_RULE_PROVIDER: "MSFT:TDX Rules" + OTHER, exstore.PR_RULE_STATE: 1},
                            {**base, exstore.PR_RULE_PROVIDER: "MSFT:TDX Rules" + OTHER, exstore.PR_RULE_STATE: 1},
                            {**base, exstore.PR_RULE_PROVIDER: "RuleOrganizer", exstore.PR_RULE_STATE: 3}])
    first, second, third = inbox.rules
    message = server.deliver("kim", {**MAIL, 0x0037001E: "Other"})
    dam = store.add_message(_daf(server), {
        exstore.PR_MESSAGE_CLASS: DEFERRED_ACTION, exstore.PR_RULE_PROVIDER: provider,
        exstore.PR_DAM_ORIGINAL_ENTRYID: store.message_entry_id(message),
        exstore.PR_RULE_FOLDER_ENTRYID: store.folder_entry_id(inbox), exstore.PR_DAM_BACK_PATCHED: False,
        exstore.PR_CLIENT_ACTIONS: struct.pack("<HHBII", 1, 9 + 6, exstore.OP_DEFER_ACTION, 0, 0) + b"nT=  \0",
        exstore.PR_RULE_IDS: struct.pack("<QQ", first[exstore.PR_RULE_ID], third[exstore.PR_RULE_ID])})
    # As the server makes them: the entry IDs also as the server's IDs, which EMSMDB32 asks for in their place
    dam.props[exstore.PR_DAM_ORIGINAL_SERVER_ID] = exstore.server_id(inbox.fid, message.mid)
    dam.props[exstore.PR_RULE_FOLDER_FID] = inbox.fid
    dam.props[exstore.PR_CREATION_TIME] = filetime(*made)
    run_outlook(emu, [outlook97.started_up()])
    states = [r[exstore.PR_RULE_STATE] for r in inbox.rules]
    assert states == ([0, 1, 2] if turned_off else [1, 1, 3])
    assert (dam in _daf(server).messages) is not turned_off


def rules_in_error(seen, key="errors"):
    """A step: Rules in Error, when shown: its list (1008), the selected row and the Error box (1011)."""
    from windowsharness import user32

    def step(emu):
        windows = user32.windows(emu)
        shown = [h for h, w in windows.items() if w.text == b"Rules in Error" and user32.IsWindowVisible(emu, h)]
        if not shown:
            seen[key] = None
            return
        controls = {windows[c].menu: windows[c] for c in windows[shown[0]].children}
        seen[key] = ([text for text, _ in controls[1008].control["items"]], controls[1008].control["cursel"],
                     controls[1011].text)
    return step


def errors_at_start(codes, keep=(True,)):
    """Outlook 97 with Inbox Assistant rules ("Hello" in Subject, Delete) on the server, one for each of `codes`,
    and for each a deferred error message with that PR_RULE_ERROR, made as the server makes them; a rule whose
    `keep` is false is then taken off the server. Returns the emulator, the server and the rules."""
    from windowsharness import exstore

    from test_exchange import _exchange

    rule = base_rule()
    emu, server = _exchange(rules_wizard=False)
    store = server.store(server.mailboxes[0])
    inbox = store.special[exstore.SPECIAL.index("Inbox")]
    message = server.deliver("kim", {**MAIL, 0x0037001E: "Other"})
    base = {k: v for k, v in rule.items() if k != exstore.PR_RULE_ID}
    made = []
    for i, code in enumerate(codes):
        store.add_rules(inbox, [{**base, exstore.PR_RULE_SEQUENCE: 100 + i, exstore.PR_RULE_STATE: 1}])
        made.append(inbox.rules[-1])
        store.deferred_error(message, inbox.rules[-1], code, exstore.OP_MOVE, 0)
    for r, kept in zip(made, list(keep) * len(codes)):
        if not kept:
            inbox.rules.remove(r)
    return emu, server, made


@pytest.mark.timeout(900)
@pytest.mark.parametrize("code, text", [(10, b"Unable to locate reply template"), (15, b"Changed"), (0, b""),
                                        (99, b""), (1, b"Unknown Cause"), (13, b"Number of recipients exceeds "
                                                                             b"maximum specified by administrator")])
def test_a_deferred_error_at_start_up_is_listed_in_rules_in_error(code, text):
    """A deferred error message with PR_RULE_ERROR `code` in the Deferred Action Folder when Outlook starts: Rules
    in Error lists the rule by its description, selected, with the code's text in the Error box. The message is
    deleted; the rule is left as the server left it (ST_ENABLED | ST_ERROR)."""
    from windowsharness import exstore

    emu, server, (rule,) = errors_at_start([code])
    seen = {}
    run_outlook(emu, [emptied(server), rules_in_error(seen)])
    assert seen["errors"] == ([b"SUBJECT:Hello"], 0, text)
    assert _daf(server).messages == [] and rule[exstore.PR_RULE_STATE] == 3


@pytest.mark.timeout(900)
def test_rules_in_error_lists_each_rule_once_and_selects_the_newest():
    """Two rules, each with a deferred error (6, then 10), and one deferred error for a rule no longer on the
    server: the two are listed, the newest selected with its text; the third isn't listed. All three messages are
    deleted."""
    emu, server, _ = errors_at_start([6, 10, 7], keep=(True, True, False))
    seen = {}
    run_outlook(emu, [emptied(server), rules_in_error(seen)])
    assert seen["errors"] == ([b"SUBJECT:Hello", b"SUBJECT:Hello"], 1, b"Unable to locate reply template")
    assert _daf(server).messages == []


@pytest.mark.timeout(900)
@pytest.mark.parametrize("button, answer, left, shown", [
    (1009, 6, 1, [b"SUBJECT:Hello"]),  # Delete Rule, Yes: the selected (newer) rule goes
    (1009, 7, 2, [b"SUBJECT:Hello", b"SUBJECT:Hello"]),  # Delete Rule, No
    (2, None, 2, None),  # Close: hidden
])
def test_rules_in_error_s_buttons(button, answer, left, shown):
    """Rules in Error with two rules listed. Delete Rule asks "Are you sure you wish to delete the rule?"; Yes
    takes the selected rule off the server and out of the list. Close hides the window."""
    from windowsharness import exstore

    emu, server, made = errors_at_start([6, 10])
    emu.message_answers = {"delete the rule": answer} if answer else {}
    seen = {}
    run_outlook(emu, [emptied(server), click(button) if button != 2 else _close_errors, rules_in_error(seen)])
    inbox = server.store(server.mailboxes[0]).special[exstore.SPECIAL.index("Inbox")]
    assert len(inbox.rules) == left
    if left == 1:
        assert inbox.rules == [made[0]]
    assert (seen["errors"] or (None,))[0] == shown
    if answer:
        assert emu.messages == ["Are you sure you wish to delete the rule?"]


def _close_errors(emu):
    from windowsharness import user32

    windows = user32.windows(emu)
    (window,) = [h for h, w in windows.items() if w.text == b"Rules in Error" and user32.IsWindowVisible(emu, h)]
    user32.click(emu, next(c for c in windows[window].children if windows[c].menu == 2), 2, 2)


def _titles(seen, key):
    from windowsharness import user32

    def step(emu):
        seen[key] = sorted(w.text for h, w in user32.windows(emu).items()
                           if not w.parent and user32.IsWindowVisible(emu, h) and w.text)
    return step


def _new_items_button(ident):
    from windowsharness import user32

    def step(emu):
        windows = user32.windows(emu)
        (window,) = [h for h, w in windows.items() if w.text == b"New Items of Interest"]
        user32.click(emu, next(c for c in windows[window].children if windows[c].menu == ident), 2, 2)
    return step


@pytest.mark.timeout(900)
def test_read_opens_the_alert_s_message_in_its_form():
    """New Items of Interest, Read: the extension opens the message (IMAPISession::OpenEntry), reads
    PR_MESSAGE_FLAGS, PR_MSG_STATUS, PR_ACCESS and PR_MESSAGE_CLASS, and hands it to WMSUI32, which opens it in its
    form: Outlook 97's own message window, "Hello - Message". The item stays in the list."""
    from test_exchange import _exchange

    rule = base_rule()
    emu, server = _exchange(rules_wizard=False)
    defer_rule(server.store(server.mailboxes[0]), rule, b"nT=     0;Look\0")
    seen = {}
    run_outlook(emu, [*arrives(server), new_items(seen, "before"), _titles(seen, "titles before"),
                      _new_items_button(1002), _titles(seen, "titles"), new_items(seen)])
    assert set(seen["titles"]) - set(seen["titles before"]) == {b"Hello - Message  "} and emu.messages == []
    assert seen["new items"][1] == seen["before"][1]


@pytest.mark.timeout(900)
def test_an_alert_s_item_leaves_the_list_when_its_message_is_deleted():
    """New Items of Interest lists the message; the user deletes it in Outlook's Inbox (it moves to Deleted
    Items). The extension, watching the message, takes its item out of the list."""
    from test_exchange import _exchange

    rule = base_rule()
    emu, server = _exchange(rules_wizard=False)
    defer_rule(server.store(server.mailboxes[0]), rule, b"nT=     0;Look\0")
    seen = {}

    def main_window(emu):
        from windowsharness import user32

        windows = user32.windows(emu)
        (main,) = [h for h, w in windows.items() if w.text == b"Inbox - Microsoft Outlook"]
        user32.set_focus(emu, main)
    run_outlook(emu, [*arrives(server), new_items(seen, "before"), main_window, HOME, 0x2E,
                      listed_items(0), new_items(seen)])
    from windowsharness import exstore
    store = server.store(server.mailboxes[0])
    assert [m.props.get(0x0037001E) for m in store.special[exstore.SPECIAL.index("Deleted Items")].messages] == [
        "Hello"]
    assert len(seen["before"][1]) == 1 and (seen["new items"] is None or seen["new items"][1] == [])


@pytest.mark.timeout(900)
@pytest.mark.parametrize("move", [False, True], ids=["copy", "move"])
def test_a_copy_to_personal_folders_runs_on_the_client_once_back_patched(move):
    """A profile whose default store is Personal Folders (it downloads mail), and an Inbox Assistant rule, "Hello"
    in Subject, Copy to (or Move to) Personal Folders' Deleted Items. A folder outside the mailbox needs this
    computer: the provider gets the profile's GUID. Mail that matches leaves a deferred action message; EMSMDB32's
    transport downloads the message to Personal Folders' Inbox and has the deferred action message back-patched.
    Only then the extension handles it: a copy is made in the folder; a move isn't done, and its deferred action
    message is just deleted."""
    from windowsharness import exstore, realmapi as rm

    seen = {}

    def deliver(emu):
        seen["message"] = seen["server"].deliver("kim", {**MAIL, 0x0E070003: 0x301})  # READ, RN_PENDING, NRN_PENDING
        seen["flags"] = seen["message"].props.get(0x0E070003)
        seen["dams"] = list(_daf(seen["server"]).messages)
        return emptied(seen["server"])

    def look(emu):
        folders = rm.folders_by_name(emu, rm.default_store(emu, rm.shared_session(emu)))
        seen["pst"] = {name: [(row.get(0x0037001E), row.get(0x0E070003)) for row in rm.contents(emu, folders[name])]
                       for name in ("Inbox", "Deleted Items")}

    keys = [typed(SUBJECT_BOX, "Hello")] + (
        [click(MOVE), click(MOVE_FOLDER)] if move else [click(COPY), click(COPY_FOLDER)]) + [
        lambda emu: folder_names(seen)(emu), choose_folder(b"Microsoft Exchange", b"Personal Folders", b"Deleted Items")]
    from windowsharness import outlook97

    from test_exchange import _exchange

    emu, server = _exchange(rules_wizard=False, pst=True)
    seen["server"] = server
    steps = outlook97.drive(emu, INBOX_ASSISTANT_KEYS + [(ALT, ord("A"))] + keys + [
        ok(b"Edit Rule"), listed(seen), ok(b"Inbox Assistant"), deliver, look])
    stopped = outlook97.start(emu)
    assert stopped.kind == "idle" and not steps, (stopped, steps, emu.messages)
    (rule,) = server.store(server.mailboxes[0]).special[exstore.SPECIAL.index("Inbox")].rules
    assert len(rule[exstore.PR_RULE_PROVIDER]) == len("MSFT:TDX Rules") + 32
    (dam,) = seen["dams"]
    assert dam.props[exstore.PR_DAM_BACK_PATCHED] is True and _daf(server).messages == []
    inbox, deleted = seen["pst"]["Inbox"], seen["pst"]["Deleted Items"]
    assert [s for s, _ in inbox] == ["Hello"]
    assert [s for s, _ in deleted] == ([] if move else ["Hello"])
    if not move:
        # The downloaded message has MSGFLAG_UNMODIFIED too. The extension sets the copy's flags to the original's
        # without MSGFLAG_NRN_PENDING (0x200), 0x103; Personal Folders' SaveChanges clears MSGFLAG_UNMODIFIED.
        assert (seen["flags"], inbox[0][1], deleted[0][1]) == (0x301, 0x303, 0x101)


@pytest.mark.timeout(900)
def test_a_rule_s_second_deferred_error_is_dropped():
    """Two deferred error messages for one rule, `6` then `10`: Rules in Error lists the rule once, with the first
    error's text. Both messages are deleted."""
    from windowsharness import exstore

    from test_exchange import _exchange

    rule = base_rule()
    emu, server = _exchange(rules_wizard=False)
    store = server.store(server.mailboxes[0])
    inbox = store.special[exstore.SPECIAL.index("Inbox")]
    message = server.deliver("kim", {**MAIL, 0x0037001E: "Other"})
    store.add_rules(inbox, [{**{k: v for k, v in rule.items() if k != exstore.PR_RULE_ID},
                             exstore.PR_RULE_STATE: 1}])
    (made,) = inbox.rules
    store.deferred_error(message, made, 6, exstore.OP_MOVE, 0)
    made[exstore.PR_RULE_STATE] = 1  # so the model makes a second one
    store.deferred_error(message, made, 10, exstore.OP_MOVE, 0)
    assert len(_daf(server).messages) == 2
    seen = {}
    run_outlook(emu, [emptied(server), rules_in_error(seen)])
    assert seen["errors"] == ([b"SUBJECT:Hello"], 0, b"Folder to move/copy to does not exist")
    assert _daf(server).messages == []


@pytest.mark.timeout(900)
def test_new_items_of_interest_s_close_hides_it_and_empties_the_list():
    """An alert lists its message; Close hides the window. The next alert shows it again with only its own item."""
    from windowsharness import user32

    from test_exchange import _exchange

    rule = base_rule()
    emu, server = _exchange(rules_wizard=False)
    defer_rule(server.store(server.mailboxes[0]), rule, b"nT=     0;Look\0")
    seen = {}

    def visible(key):
        def step(emu):
            seen[key] = any(w.text == b"New Items of Interest" and user32.IsWindowVisible(emu, h)
                            for h, w in user32.windows(emu).items())
        return step
    run_outlook(emu, [*arrives(server), shown_window(b"New Items of Interest"),
                      new_items(seen, "first"), _new_items_button(2),
                      visible("after close"), lambda emu: server.deliver("kim", {**MAIL, 0x0037001E: "Hello again"}),
                      shown_window(b"New Items of Interest"), visible("again"), new_items(seen)])
    assert len(seen["first"][1]) == 1 and seen["after close"] is False and seen["again"] is True
    assert len(seen["new items"][1]) == 1


PT_I2, PT_LONG, PT_FLOAT, PT_DOUBLE, PT_CURRENCY, PT_BOOLEAN, PT_STRING8, PT_SYSTIME = 2, 3, 4, 5, 6, 0xB, 0x1E, 0x40
LESS, EQUAL, GREATER = 0, 1, 2  # the comparison box's items, and the decimal comment's 0x68030003


def one_property_form(prop_type, values=None):
    """Expense Report's description with one PS_PUBLIC_STRINGS property, "Amount", of `prop_type`; with `values`
    ((name, number), ...) it is an FPST_ENUM_PROP whose list is in the rest (0x68370102), each value 8 bytes with
    its name as an offset into the names (0x6835001E), and whose index property is "AmountIndex"."""
    from test_exchange import PS_PUBLIC_STRINGS, _form_description

    description = _form_description("IPM.Note.Expense", "Expense Report", "Claim travel expenses")
    rest, names = b"Amount\n", ""
    at = len(rest)
    for name, number in values or ():
        rest += struct.pack("<Ii", len(names), number)
        names += name + "\n"
    # nmidIdx, the named property for the value's index, is PS_PUBLIC_STRINGS "AmountIndex"
    record = struct.pack("<IIiIIIIiIIII", 0, prop_type, PS_PUBLIC_STRINGS, 1, 0, 0, 1 if values else 0,
                         PS_PUBLIC_STRINGS if values else 0, 1 if values else 0, 7 if values else 0,
                         len(values or ()), at if values else 0)
    description.update({0x68340102: record, 0x68360102: "Amount\nAmountIndex\n".encode("utf-16-le"),
                        0x68370102: rest, 0x6835001E: names})
    return description


def in_grid(cls, index=None, text=None):
    """A step on the Advanced dialog's form property row: click its control of class `cls`; for a combo box choose
    item `index` as the user's click does; for a box type `text`."""
    from windowsharness import user32

    def step(emu):
        windows = user32.windows(emu)
        dialog = windows[user32.GetActiveWindow(emu)]
        grid = next(c for c in dialog.children if windows[c].cls.name == "AFXWND")
        control = next(c for c in windows[grid].children if windows[c].cls.name.upper() == cls)
        if cls == "COMBOBOX" and text is not None:  # a list of values: the combo box's own box
            box = windows[control].control["edit"]
            user32.set_focus(emu, box)
            user32.type_text(emu, text)
        elif cls == "COMBOBOX":
            user32.send(emu, control, 0x014E, index, 0)  # CB_SETCURSEL
            user32.send(emu, grid, 0x0111, (1 << 16) | windows[control].menu, control)  # CBN_SELCHANGE
        elif text is not None:
            user32.set_focus(emu, control)
            user32.send(emu, control, 0x00B1, 0, -1)  # EM_SETSEL: all of it, as a double-click does
            user32.type_text(emu, text)
        else:
            user32.click(emu, control, 2, 2)
    return step


def form_property_test(prop_type, keys, values=None):
    """The Inbox Assistant's rule for Expense Report with its one property set by `keys` (after ticking it), and
    Delete. Returns the form properties' comment, the server's ID for "Amount" (with `values`, "AmountIndex") as a
    tag of `prop_type`, and what the steps saw."""
    from windowsharness import exstore

    from test_exchange import _close, _in_active

    def setup(emu, server, seen):
        store = server.store(server.mailboxes[0])
        store.add_message(store.special[exstore.SPECIAL.index("Inbox")], one_property_form(prop_type, values))
        seen["server"] = server

    def combo(emu):
        from windowsharness import user32

        windows = user32.windows(emu)
        dialog = windows[user32.GetActiveWindow(emu)]
        grid = next(c for c in dialog.children if windows[c].cls.name == "AFXWND")
        seen_grid[:] = [(windows[c].cls.name.upper(), windows[c].text,
                         [i[0] for i in (getattr(windows[c], "control", None) or {}).get("items") or ()])
                        for c in windows[grid].children]
    seen_grid = []
    rules, server, seen = assistant_rule([click(ADVANCED), (ALT, ord("F")), _in_active("WMSUIVLB"), (ALT, ord("A")),
                                          _close, combo, in_grid("BUTTON")] + keys + [ok(b"Advanced")] + DELETE_KEYS,
                                         setup=setup)
    seen["grid"] = seen_grid
    (rule,) = rules
    store = server.store(server.mailboxes[0])
    seen["names"] = {name[1:] for name in store.names}
    # A property with a list of values is tested on its index property (nmidIdx)
    ident = next(i for name, i in store.names.items() if name[1:] == (1, "AmountIndex" if values else "Amount"))
    comment = condition(rule)["res"]["list"][1]
    return comment, ident << 16 | (PT_LONG if values else prop_type), seen  # the index is a number


def amount_tests(comment, tag):
    """The property's RES_AND of RES_EXIST and its test, checked; returns the test."""
    assert comment["rt"] == 10 and comment["values"] == [(0x60000003, 4), (0x6001000B, False)]
    exist, test = comment["res"]["list"]
    assert exist == {"rt": 8, "tag": tag}
    return test


@pytest.mark.timeout(900)
@pytest.mark.parametrize("prop_type, comparison, typed_text, test", [
    (PT_LONG, None, "5", {"rt": 4, "op": 0, "prop": 5}),  # the box starts on Less Than
    (PT_LONG, EQUAL, "5", {"rt": 4, "op": 4, "prop": 5}),
    (PT_LONG, GREATER, "-7", {"rt": 4, "op": 2, "prop": 0xFFFFFFF9}),
    (PT_I2, EQUAL, "12", {"rt": 4, "op": 4, "prop": 12}),
    (PT_CURRENCY, GREATER, "2.5", {"rt": 4, "op": 2, "prop": 25000}),
    (PT_LONG, None, None, {"rt": 4, "op": 0, "prop": 0}),  # ticking it puts 0 in the box
], ids=["long less than", "long equal", "long negative greater", "short", "currency", "long untouched"])
def test_a_number_form_property_gives_its_comparison(prop_type, comparison, typed_text, test):
    """A whole number or currency property: a check box, a box and Less Than / Equal To / Greater Than. Its test is
    RES_PROPERTY with RELOP_LT, RELOP_EQ or RELOP_GT and the value typed, converted to the property's type."""
    keys = ([] if comparison is None else [in_grid("COMBOBOX", comparison)]) + (
        [] if typed_text is None else [in_grid("RICHEDIT", text=typed_text)])
    comment, tag, seen = form_property_test(prop_type, keys)
    assert [c for c, _, _ in seen["grid"]] == ["BUTTON", "RICHEDIT", "COMBOBOX"]
    assert seen["grid"][2][2] == [b" Less Than ", b" Equal To ", b" Greater Than "]
    assert amount_tests(comment, tag) == {**test, "tag": tag, "prop": (tag, test["prop"])}


def _float32(x):
    return struct.unpack("<f", struct.pack("<f", x))[0]


@pytest.mark.timeout(900)
@pytest.mark.parametrize("prop_type, comparison, typed_text, value, inner", [
    (PT_DOUBLE, LESS, "2.5", 2.5, lambda tag: {"rt": 4, "op": 0, "tag": tag, "prop": (tag, 2.5)}),
    (PT_DOUBLE, GREATER, "2.5", 2.5, lambda tag: {"rt": 4, "op": 2, "tag": tag, "prop": (tag, 2.5)}),
    (PT_DOUBLE, EQUAL, "2.5", 2.5, lambda tag: {"rt": 0, "list": [
        {"rt": 4, "op": 2, "tag": tag, "prop": (tag, 2.5 - 2.5 * 0.0000005)},
        {"rt": 4, "op": 0, "tag": tag, "prop": (tag, 2.5 + 2.5 * 0.0000005)}]}),
    (PT_FLOAT, EQUAL, "2.5", 2.5, lambda tag: {"rt": 0, "list": [
        {"rt": 4, "op": 2, "tag": tag, "prop": (tag, _float32(2.5 * 0.9999995))},
        {"rt": 4, "op": 0, "tag": tag, "prop": (tag, _float32(2.5 * 1.0000005))}]}),
    (PT_FLOAT, EQUAL, "-2.5", -2.5, lambda tag: {"rt": 0, "list": [  # the wrong way round
        {"rt": 4, "op": 2, "tag": tag, "prop": (tag, _float32(-2.5 * 0.9999995))},
        {"rt": 4, "op": 0, "tag": tag, "prop": (tag, _float32(-2.5 * 1.0000005))}]}),
    (PT_DOUBLE, EQUAL, "0", 0.0, lambda tag: {"rt": 0, "list": [
        {"rt": 4, "op": 2, "tag": tag, "prop": (tag, 0.0)}, {"rt": 4, "op": 0, "tag": tag, "prop": (tag, 0.0)}]}),
], ids=["double less", "double greater", "double equal", "float equal", "float negative equal", "double zero"])
def test_a_decimal_form_property_is_wrapped_in_a_comment_with_its_comparison(prop_type, comparison, typed_text,
                                                                          value, inner):
    """A decimal property's test is in a RES_COMMENT holding the property with the value typed and the comparison
    (0x68030003). Equal To is a RES_AND of RELOP_GT a lower limit and RELOP_LT an upper one: for PT_DOUBLE the value
    less and plus 0.00005% of its size, for PT_FLOAT the value times 0.9999995 and 1.0000005 in single precision."""
    keys = [in_grid("COMBOBOX", comparison), in_grid("RICHEDIT", text=typed_text)]
    comment, tag, _ = form_property_test(prop_type, keys)
    test = amount_tests(comment, tag)
    assert test["rt"] == 10 and test["values"] == [(tag, value), (0x68030003, comparison)]
    got = test["res"]
    want = inner(tag)
    if want["rt"] == 0:
        assert got["rt"] == 0 and [(t["rt"], t["op"], t["tag"]) for t in got["list"]] == [
            (t["rt"], t["op"], t["tag"]) for t in want["list"]]
        assert [t["prop"][1] for t in got["list"]] == pytest.approx([t["prop"][1] for t in want["list"]], rel=1e-12)
    else:
        assert got == want


@pytest.mark.timeout(900)
@pytest.mark.parametrize("prop_type, values, keys, want", [
    (PT_BOOLEAN, None, [], lambda tag: {"rt": 4, "op": 5, "tag": tag, "prop": (tag, False)}),  # starts on Yes
    (PT_BOOLEAN, None, [in_grid("COMBOBOX", 1)], lambda tag: {"rt": 4, "op": 4, "tag": tag, "prop": (tag, False)}),
], ids=["yes", "no"])
def test_a_listed_form_property_gives_its_test(prop_type, values, keys, want):
    """A yes/no property: a check box and Yes / No. Yes is RELOP_NE 0, No RELOP_EQ 0."""
    comment, tag, seen = form_property_test(prop_type, keys, values)
    assert seen["grid"][1][2] == [b"Yes", b"No"]
    assert amount_tests(comment, tag) == want(tag)


LEVELS = [("Low", 1), ("High", 2)]
COLOURS = [("Red", 0), ("Blue", 1)]


def _eq(tag, value):
    return {"rt": 4, "op": 4, "tag": tag, "prop": (tag, value)}


def _full(tag, text):
    return {"rt": 3, "fuzzy": 0, "tag": tag, "prop": (tag, text)}


@pytest.mark.timeout(900)
@pytest.mark.parametrize("prop_type, values, typed_text, want", [
    (PT_LONG, LEVELS, "high", lambda tag: _eq(tag, 2)),  # names matched ignoring case
    (PT_LONG, LEVELS, "Low;  High", lambda tag: {"rt": 1, "list": [_eq(tag, 1), _eq(tag, 2)]}),
    (PT_STRING8, COLOURS, "red", lambda tag: _eq(tag, 0)),
    (PT_STRING8, COLOURS, "Red; Blue", lambda tag: {"rt": 1, "list": [_eq(tag, 0), _eq(tag, 1)]}),
], ids=["number", "two numbers", "text", "two texts"])
def test_a_form_property_with_a_list_of_values_takes_names_typed_in_its_box(prop_type, values, typed_text, want):
    """A property with a list of values (FPST_ENUM_PROP): a check box and a combo box listing the values' names,
    whose box takes what is typed. The test is on the property's index property (nmidIdx, here "AmountIndex"), as
    PT_LONG, for text as for a number: each name is matched to a value ignoring case, spaces before it skipped,
    and gives RELOP_EQ the value's number. Several, split at ";", are joined with RES_OR."""
    comment, tag, seen = form_property_test(prop_type, [in_grid("COMBOBOX", text=typed_text)], values)
    assert amount_tests(comment, tag) == want(tag)


@pytest.mark.timeout(900)
@pytest.mark.parametrize("prop_type, values, typed_text, message", [
    (PT_LONG, LEVELS, "Medium", "Invalid property value(s): not allowed for the property"),
    (PT_STRING8, COLOURS, "Red; Green", "Invalid property value(s): not allowed for the property"),
    (PT_LONG, LEVELS, None, "Invalid property value(s): field must be filled in"),
    (PT_STRING8, None, None, "Invalid property value(s): field must be filled in"),
], ids=["number not in the list", "text not in the list", "list left empty", "text left empty"])
def test_the_advanced_dialog_refuses_a_value_not_in_the_list_or_an_empty_box(prop_type, values, typed_text, message):
    """A ticked property whose box holds a name that isn't one of its values, or nothing, stops OK: the Advanced
    dialog shows a message and stays open. Cancel leaves the rule without an Advanced condition."""
    from windowsharness import exstore

    from test_exchange import _close, _in_active

    def setup(emu, server, seen):
        store = server.store(server.mailboxes[0])
        store.add_message(store.special[exstore.SPECIAL.index("Inbox")], one_property_form(prop_type, values))

    seen_open = {}

    def still_open(emu):
        from windowsharness import user32

        seen_open["open"] = user32.windows(emu)[user32.GetActiveWindow(emu)].text
    typing = [] if typed_text is None else [in_grid("COMBOBOX" if values else "RICHEDIT", text=typed_text)]
    rules, _, seen = assistant_rule([typed(SUBJECT_BOX, "hello"), click(ADVANCED), (ALT, ord("F")),
                                     _in_active("WMSUIVLB"), (ALT, ord("A")), _close, in_grid("BUTTON")] + typing + [
        ok(b"Advanced"), still_open, ESC] + DELETE_KEYS, setup=setup, messages=(message,))
    assert seen_open["open"] == b"Advanced"
    assert condition(rules[0]) == content(0x0037001E, "hello")


@pytest.mark.timeout(900)
@pytest.mark.parametrize("comparison, op", [(None, 0), (1, 3)], ids=["before", "after"])
def test_a_date_form_property_is_before_or_after_the_start_of_the_day(comparison, op):
    """A date property: a check box, a date box (MLVIEW_DATE) on today's date and Before / After. Before is
    RELOP_LT and After RELOP_GE the start of the day, local time: 1 January 1996 here. Its value's tag is the
    property's type with ID 0x0001, where the number properties' value tags are the property's own."""
    comment, tag, seen = form_property_test(PT_SYSTIME, [] if comparison is None else [in_grid("COMBOBOX", 1)])
    assert [c for c, _, _ in seen["grid"]] == ["BUTTON", "MLVIEW_DATE", "COMBOBOX"]
    assert seen["grid"][2][2] == [b"Before ", b"After "]
    assert amount_tests(comment, tag) == {"rt": 4, "op": op, "tag": tag, "prop": (0x00010040, filetime(1996, 1, 1))}


@pytest.mark.timeout(900)
def test_two_form_properties_are_anded_with_more_than_one_true():
    """Two properties set (a number and a text) give the comment with "more than one" (0x6001000B) true, around a
    RES_AND of the two properties' RES_ANDs in the dialog's order."""
    from windowsharness import exstore

    from test_exchange import PS_PUBLIC_STRINGS, _close, _form_description, _in_active

    description = _form_description("IPM.Note.Expense", "Expense Report", "Claim travel expenses")
    record = lambda t, name, shown: struct.pack("<IIiIIIIIIIII", 0, t, PS_PUBLIC_STRINGS, 1, name, shown, 0, 0, 0, 0,
                                                 0, 0)
    description.update({0x68340102: record(PT_LONG, 0, 0) + record(PT_STRING8, 2, 2),
                        0x68360102: "A\nB\n".encode("utf-16-le"), 0x68370102: b"A\nB\n"})

    def setup(emu, server, seen):
        store = server.store(server.mailboxes[0])
        store.add_message(store.special[exstore.SPECIAL.index("Inbox")], description)

    def row(n, cls, text=None):
        from windowsharness import user32

        def step(emu):
            windows = user32.windows(emu)
            dialog = windows[user32.GetActiveWindow(emu)]
            grid = next(c for c in dialog.children if windows[c].cls.name == "AFXWND")
            control = [c for c in windows[grid].children if windows[c].cls.name.upper() == cls][n]
            if text is None:
                user32.click(emu, control, 2, 2)
            else:
                user32.set_focus(emu, control)
                user32.send(emu, control, 0x00B1, 0, -1)
                user32.type_text(emu, text)
        return step
    rules, server, _ = assistant_rule([click(ADVANCED), (ALT, ord("F")), _in_active("WMSUIVLB"), (ALT, ord("A")),
                                       _close, row(0, "BUTTON"), row(0, "RICHEDIT", "3"), row(1, "BUTTON"),
                                       row(1, "RICHEDIT", "x"), ok(b"Advanced")] + DELETE_KEYS, setup=setup)
    names = {name[1:]: i for name, i in server.store(server.mailboxes[0]).names.items()}
    a, b = names[(1, "A")] << 16 | PT_LONG, names[(1, "B")] << 16 | PT_STRING8
    comment = condition(rules[0])["res"]["list"][1]
    assert comment == {"rt": 10, "values": [(0x60000003, 4), (0x6001000B, True)], "res": {"rt": 0, "list": [
        {"rt": 0, "list": [{"rt": 8, "tag": a}, {"rt": 4, "op": 0, "tag": a, "prop": (a, 3)}]},
        {"rt": 0, "list": [{"rt": 8, "tag": b}, {"rt": 3, "fuzzy": 0x50001, "tag": b, "prop": (0x0001001E, "x")}]}]}}


@pytest.mark.timeout(900)
def test_a_registered_custom_action_runs_through_its_dll():
    """An Inbox Assistant rule with the custom action AddSenderToContacts (AdContac.dll, registered as its read-me
    says). When mail matches, the extension loads the DLL and calls it with the original message. The sample adds
    the sender to the Personal Address Book, which this profile lacks: its address book's CreateEntry fails and
    Command returns MAPI_E_NOT_FOUND. That is a failed client action: the rule gets ST_ERROR and is listed in Rules
    in Error, and the deferred action message is deleted."""
    from windowsharness import exstore

    from test_exchange import _exchange

    rule = base_rule()
    emu, server = _exchange(rules_wizard=False)
    adcontac(emu, server, {})
    store = server.store(server.mailboxes[0])
    made = defer_rule(store, rule, b"p=      19AddSenderToContacts;\0")
    seen = {}
    run_outlook(emu, [*arrives(server), rules_in_error(seen)])
    assert ("LoadLibrary", "ADCONTAC.DLL") in [e[:2] for e in emu.events if e[0] == "LoadLibrary"]
    assert seen["errors"] == ([b"SUBJECT:Hello"], 0, b"Failed to perform client side action")
    assert made[exstore.PR_RULE_STATE] == 3 and _daf(server).messages == []


@pytest.mark.timeout(900)
def test_the_start_up_read_handles_one_message_per_tick():
    """Four deferred action messages (alerts without text, so nothing is shown) in the folder when Outlook starts:
    the extension deletes them one at a time, one on each tick of its window's 0.75-second timer."""
    from windowsharness import clock, exstore, user32

    from test_exchange import _exchange

    rule = base_rule()
    emu, server = _exchange(rules_wizard=False)
    defer_rule(server.store(server.mailboxes[0]), rule, b"nF=     0;\0")
    for i in range(4):
        server.deliver("kim", {**MAIL, 0x0037001E: f"Hello {i}"})
    assert len(_daf(server).messages) == 4
    deleted = []
    original = exstore.Session.rop_1E

    def daf_timer(emu):
        (key,) = [k for k in user32._timer_due(emu)
                  if user32.windows(emu).get(k[0]) and user32.windows(emu)[k[0]].cls.name.upper() == "DAFPROCESSORCLASS"]
        return key

    def rop_1E(self, r, w, handles):
        before = len(_daf(server).messages)
        original(self, r, w, handles)
        key = daf_timer(emu)  # the tick being handled: when the timer last fired, and its interval
        deleted.extend([(user32._timer_due(emu)[key][3], user32._state(emu)["timers"][key], clock.now(emu))]
                       * (before - len(_daf(server).messages)))
    exstore.Session.rop_1E = rop_1E
    try:
        run_outlook(emu, [emptied(server)])
    finally:
        exstore.Session.rop_1E = original
    assert len(deleted) == 4 and _daf(server).messages == []
    assert len({fired for fired, _, _ in deleted}) == 4  # one on each tick
    assert all(interval == 750 and 0 <= now - fired < 750_000 for fired, interval, now in deleted), deleted


# ----- the Deferred Action Folder's table events (harness fixes H-A) ------------------------------------------------

ALERT_WITH_SOUND = b"nT=    11C:\\DING.WAV;Hello\0"


def _put_dam(server, rule_ids, data=ALERT_WITH_SOUND, provider="MSFT:TDX Rules", made=None, drop=()):
    """A deferred action message, with one OP_DEFER_ACTION of `data`, for a new message in the Inbox, both put in
    their folders with no notification, as the server makes them. PR_RULE_IDS lists `rule_ids`. Its creation time
    is `made` (a date) or the emulator's clock. The properties in `drop` are left out, as another client could."""
    from windowsharness import exstore, winapi

    store = server.store(server.mailboxes[0])
    inbox = store.special[exstore.SPECIAL.index("Inbox")]
    now = winapi.now_filetime(server.emu)
    message = store.add_message(inbox, {**MAIL, exstore.PR_CREATION_TIME: now})
    dam = store.add_message(_daf(server), {
        exstore.PR_MESSAGE_CLASS: DEFERRED_ACTION, exstore.PR_RULE_PROVIDER: provider,
        exstore.PR_DAM_ORIGINAL_ENTRYID: store.message_entry_id(message),
        exstore.PR_RULE_FOLDER_ENTRYID: store.folder_entry_id(inbox), exstore.PR_DAM_BACK_PATCHED: False,
        exstore.PR_CLIENT_ACTIONS: struct.pack("<HHBII", 1, 9 + len(data), exstore.OP_DEFER_ACTION, 0, 0) + data,
        exstore.PR_RULE_IDS: b"".join(struct.pack("<Q", i) for i in rule_ids),
        exstore.PR_CREATION_TIME: filetime(*made) if made else now})
    dam.props[exstore.PR_DAM_ORIGINAL_SERVER_ID] = exstore.server_id(inbox.fid, message.mid)
    dam.props[exstore.PR_RULE_FOLDER_FID] = inbox.fid
    message.props[exstore.PR_HAS_DAMS] = True
    for tag in drop:
        dam.props.pop(tag, None)
    return dam


def _announce(server, dams, event, seen=None):
    """A step: put `dams()` in the folder and tell each contents table open on the Deferred Action Folder, as
    MS-OXCNOTIF gives the events: "added" a TableRowAdded and "modified" a TableRowModified for each, with the
    table's columns; "changed" the basic TableChanged. Then it waits until this profile's alert is handled, or,
    for "modified" (which Outlook ignores), until Outlook has the notification."""
    def step(emu):
        from windowsharness import outlook97

        made = dams()
        for session in server.sessions(server.mailboxes[0]):
            for handle, table in session.contents_tables(_daf(server)):
                if seen is not None:
                    seen.setdefault("columns", []).append(list(table.columns))
                if event == "changed":
                    session.notify(table.logon_id, handle, struct.pack("<HH", 0x0100, 0x0001))
            if event != "changed":
                for dam in made:
                    session.row_added(dam, 0x0003 if event == "added" else 0x0005)
            server.wake(session)
        if event == "modified":  # ignored: wait only until Outlook has the notification
            from test_exchange import _notified

            return _notified(server)
        return outlook97.until(lambda emu: made[0] not in _daf(server).messages, "this profile's alert handled")
    return step


def _played(emu):
    return [s for s in emu.state.get("sounds_played", []) if isinstance(s[0], str) and s[0] != "MailBeep"]  # files, not the Assistant's own


@pytest.mark.timeout(900)
@pytest.mark.parametrize("event", ["added", "changed", "modified"])
def test_the_deferred_action_folder_s_table_events(event):
    """Outlook started with an alert rule of this profile and a rule of another profile (MSFT:TDX Rules and another
    GUID). Then two deferred action messages are put in the folder: an alert with a sound for this profile's rule,
    and one of the other profile's from 1 October 1995, more than 60 days before the clock's 1 January 1996.
    TableRowAdded handles the new alert at once, with its sound, and leaves the other profile's message alone.
    TableChanged reads the whole folder again at once: the alert too, with its sound, and the other profile's old
    message turns its rule off. TableRowModified is ignored when the mailbox is the default store."""
    from windowsharness import exstore, outlook97

    from test_exchange import _exchange

    rule = base_rule()
    emu, server = _exchange(rules_wizard=False)
    emu.files[WAVE] = bytearray(b"RIFF\x24\0\0\0WAVEfmt ")
    store = server.store(server.mailboxes[0])
    alert = defer_rule(store, rule, ALERT_WITH_SOUND)
    other = defer_rule(store, rule, b"nT=     0;Other\0", provider="MSFT:TDX Rules" + OTHER, sequence=101)
    made = []

    def dams():
        made.extend([_put_dam(server, [alert[exstore.PR_RULE_ID]]),
                     _put_dam(server, [other[exstore.PR_RULE_ID]], b"nT=     0;Other\0",
                              "MSFT:TDX Rules" + OTHER, (1995, 10, 1))])
        return made
    seen = {}
    run_outlook(emu, [outlook97.started_up(), _announce(server, dams, event, seen), new_items(seen)])
    print(seen, _played(emu))
    own, others = made
    if event == "modified":
        assert _played(emu) == [] and seen["new items"] is None and own in _daf(server).messages
    else:
        assert _played(emu) == [(WAVE, 1)] and seen["new items"][0] == b"Hello"
        assert own not in _daf(server).messages
    assert (other[exstore.PR_RULE_STATE] & 1) == (0 if event == "changed" else 1)
    assert (others in _daf(server).messages) is (event != "changed")


@pytest.mark.timeout(900)
@pytest.mark.parametrize("dropped, sound", [(None, True), (0x66750102, False), (0x30070040, True), (0x001A001E, False)],
                         ids=["all", "PR_RULE_IDS", "PR_CREATION_TIME", "PR_MESSAGE_CLASS"])
def test_a_new_row_without_one_of_the_ten_properties_is_still_handled(dropped, sound):
    """A deferred action message that lacks one of the ten columns the extension sets on the folder's table, put in
    the folder and announced with TableRowAdded. The server's row has an error in that column (MS-OXCDATA 2.8.3.2,
    FlaggedPropertyRow), so the row EMSMDB32 gives the table callback (Outlook 97's NT copy of EMSUIX32: 0x6C775D10)
    still has ten values, and the callback's test of cValues (0x6C775D9E) passes. The message is handled and
    deleted either way. Its alert sounds without PR_CREATION_TIME, but not without PR_RULE_IDS or
    PR_MESSAGE_CLASS."""
    from windowsharness import exstore, outlook97

    from test_exchange import _exchange

    rule = base_rule()
    emu, server = _exchange(rules_wizard=False)
    emu.files[WAVE] = bytearray(b"RIFF\x24\0\0\0WAVEfmt ")
    alert = defer_rule(server.store(server.mailboxes[0]), rule, ALERT_WITH_SOUND)
    made, rows = [], []

    def dams():
        made.append(_put_dam(server, [alert[exstore.PR_RULE_ID]], drop=[dropped] if dropped else []))
        return made

    def watch_callback(emu):
        base = emu.module_named("EMSUIX32.DLL").base

        def callback(emu):  # (context, count, notifications): TABLE_NOTIFICATION's row.cValues at +0x34
            notifications = struct.unpack("<I", emu.read(emu.reg("esp") + 12, 4))[0]
            rows.append(struct.unpack("<II", emu.read(notifications + 8, 4) + emu.read(notifications + 0x34, 4)))
        emu.watch(base + 0x6C775D10 - 0x6C730000, callback)
    seen = {}
    run_outlook(emu, [outlook97.started_up(), watch_callback, _announce(server, dams, "added", seen)])
    # The ten columns EMSUIX32 sets, as EMSMDB32 sends them, after the ones it puts first to identify a row
    assert len(seen["columns"][0]) == 13
    assert (3, 10) in rows  # TABLE_ROW_ADDED, with ten values
    assert _daf(server).messages == []
    assert dropped is None or dropped in seen["columns"][0]
    assert _played(emu) == ([(WAVE, 1)] if sound else [])


@pytest.mark.timeout(900)
@pytest.mark.parametrize("version", [0x030A, 0], ids=["3.10", "none"])
def test_an_alert_s_sound_needs_winmm_s_version(version):
    """An alert with a sound for mail that arrives while Outlook runs. WINMM.DLL's mmsystemGetVersion gives
    0x030A, as Windows NT 4.0's and 95's do, or 0: the sound is played only when it isn't 0. The message is
    listed either way."""
    from test_exchange import _exchange

    rule = base_rule()
    emu, server = _exchange(rules_wizard=False)
    emu.files[WAVE] = bytearray(b"RIFF\x24\0\0\0WAVEfmt ")
    defer_rule(server.store(server.mailboxes[0]), rule, ALERT_WITH_SOUND)
    seen = {}

    run_outlook(emu, [lambda emu: emu.state.update(winmm_version=version), *arrives(server), new_items(seen)])
    assert _played(emu) == ([(WAVE, 1)] if version else [])
    assert seen["new items"][0] == b"Hello" and _daf(server).messages == []


@pytest.mark.timeout(900)
@pytest.mark.parametrize("choice, size", [(None, False), (2084, False), (2084, True)],
                         ids=["as opened", "folder", "folder and size"])
def test_the_folder_assistant_s_advanced_dialog(choice, size):
    """A public folder's owner: Properties, Administration, Folder Assistant..., Add Rule, "Hello" in Subject,
    Advanced...: the dialog opens on "Show properties of" Selected forms, with Folder and Document enabled (in the
    Inbox Assistant Folder is greyed out) and "Only unread items" greyed out. Folder chosen alone sets nothing, so
    the rule has no Advanced restriction; with "At least 5" too, the Advanced comment holds Folder (0x68010003 2)."""
    from windowsharness import exstore, outlook97, user32

    from test_exchange import FOLDER_ASSISTANT, PROJECTS_PROPERTIES, _click_ok, _exchange, _page_button, _second_page

    seen = {}

    def look(emu):
        windows = user32.windows(emu)
        for name, ident in (("selected forms", 2083), ("folder", 2084), ("document", 2087), ("unread", UNREAD)):
            h = _find(emu, ident)
            seen[name] = (user32.IsWindowEnabled(emu, h), windows[h].control.get("check"))

    emu, server = _exchange(rules_wizard=False)
    public = server.public_store()
    projects = public.folder("Projects", public.special[1])
    projects.permissions = {"kim": exstore.RIGHTS_OWNER, "": exstore.RIGHTS_FOLDER_VISIBLE | exstore.RIGHTS_READ_ANY}
    server.directory.add_public_folder(projects, "Projects")
    advanced = ([click(choice)] if choice else []) + ([typed(AT_LEAST, "5")] if size else [])
    steps = outlook97.drive(emu, PROJECTS_PROPERTIES + [
        _second_page, _page_button(FOLDER_ASSISTANT), (ALT, ord("A")), (ALT, ord("J")),
        lambda emu: user32.type_text(emu, "Hello"), click(ADVANCED), look, *advanced, ok(b"Advanced"),
        (ALT, ord("D")), ENTER, _click_ok(b"Folder Assistant")])
    stopped = outlook97.start(emu)
    assert stopped.kind == "idle" and not steps, (stopped, steps, emu.messages)
    assert seen == {"selected forms": (1, 1), "folder": (1, 0), "document": (1, 0), "unread": (0, 0)}
    (rule,) = projects.rules
    subject = {"rt": 3, "fuzzy": 0x50001, "tag": 0x0037001E, "prop": (0x0001001E, "Hello")}
    if not size:
        assert condition(rule) == subject
    else:  # RES_AND of the subject and the Advanced comment (0x60000003 2) holding Folder, around SIZE >= 5K
        assert condition(rule) == {"rt": 0, "list": [subject, {
            "rt": 10, "values": [(0x60000003, 2), (0x68010003, 2)],
            "res": {"rt": 4, "op": 3, "tag": 0x0E080003, "prop": (0x00010003, 5 * 1024 - 1023)}}]}
