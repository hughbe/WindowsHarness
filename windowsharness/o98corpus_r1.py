"""Outlook 98's first round of corpus cases (o98corpus): every element its new-rule wizard offers, alone with a
typical value, for received and for sent messages; a rule with no conditions; "stop processing more rules"; Export
then Import; Outlook's own rules file read back when Outlook starts; and an Outlook 97 file imported.

The Outlook 97 file is one of Outlook 97's corpus (o97corpus), read from the OutlookRulesReader repository next to
this one, or from the folder OUTLOOK97_CORPUS names.
"""

from __future__ import annotations

import os
from typing import List, Optional

from . import o97corpus as c
from .binary import REPO_DIR

# The elements the new-rule wizard offers, page by page, for each event: read from the wizard's check lists
# (o98corpus._outllib_offered). "from senders on my Exception List" (0x00E9) is in OUTLLIB's conditions table but
# the wizard doesn't offer it.
RECEIVED = ([0xC8, 0xC9, 0xE2, 0xE3, 0xCA, 0xCB, 0xCC, 0xE5, 0xE6, 0xCD, 0xCE, 0xCF, 0xE8, 0xD0, 0xD2, 0xD3, 0xD7, 0xDC,
             0xDE, 0xDF, 0xE0, 0xE1, 0xE4, 0xEB, 0xEC],
            [0x12C, 0x139, 0x12D, 0x12E, 0x12F, 0x130, 0x131, 0x132, 0x133, 0x136, 0x137, 0x13F, 0x142],
            [0x1F4, 0x1F5, 0x20E, 0x20F, 0x1F6, 0x1F7, 0x1F8, 0x211, 0x212, 0x1F9, 0x1FA, 0x1FB, 0x213, 0x1FC, 0x1FE,
             0x1FF, 0x203, 0x208, 0x20A, 0x20B, 0x20C, 0x20D, 0x210])
SENT = ([0xCC, 0xE5, 0xCD, 0xCE, 0xCF, 0xD2, 0xD3, 0xD7, 0xDE, 0xDF, 0xE0, 0xE4],
        [0x139, 0x131, 0x133, 0x137, 0x138, 0x13A, 0x13B, 0x13C, 0x13E, 0x13F, 0x142],
        [0x1F8, 0x211, 0x1F9, 0x1FA, 0x1FB, 0x1FE, 0x1FF, 0x203, 0x20A, 0x20B, 0x20C, 0x210])

STOP = (0x142, None)  # "stop processing more rules"
# The mailbox's top in Outlook 98's folder chooser: the store's name with the mailbox as the profile names it
MAILBOX_PATH = ["Mailbox - kim"]

# The Outlook 97 file imported: its export of every element, which Outlook 97 imported back byte for byte
OUTLOOK97_FILE = "Options/Outlook97_Options_Import_Everything.rwz"
OUTLOOK97_IMPORT = "C:\\OUTLOOK97.RWZ"


def plain(element: int) -> Optional[c.Value]:
    """Outlook 97's plain values (o97corpus.PLAIN_KINDS), with Outlook 98's own dialogs where it has them (the
    folder chooser's mailbox, Choose Form, Office's file dialog for a template or a sound), and words for the
    message header's condition and exception, which Outlook 98 adds. The junk-mail conditions (0x00EB, 0x00EC)
    keep their placeholder."""
    from . import o98corpus

    if element in (0xE8, 0x213):
        return c.words("report")
    if element in (0x12C, 0x139):
        return c.folder(MAILBOX_PATH + ["Projects"])
    if element in (0xE4, 0x210):
        return o98corpus.form(c.VACATION)
    # The emulator's disk keeps names in upper case, and Office's file dialog gives the name as the disk lists it,
    # so the files are named in upper case: Windows would then give the same path.
    if element == 0x12F:
        return o98corpus.office_file("C:\\TEMPLATES\\REPLY.OFT")
    if element == 0x136:
        return o98corpus.office_file("C:\\WINDOWS\\MEDIA\\DING.WAV")
    return c._plain(element)


def outlook97_corpus() -> str:
    return os.environ.get("OUTLOOK97_CORPUS") or os.path.join(
        os.path.dirname(REPO_DIR), "OutlookRulesReader", "Tests", "OutlookRulesReaderTests", "Resources",
        "Outlook97Corpus")


def _outlook97_rules() -> Optional[list]:
    """The rules Outlook 97's corpus manifest says its file holds, or None when the corpus isn't there."""
    import json

    try:
        with open(os.path.join(outlook97_corpus(), "Outlook97Corpus.json"), encoding="utf-8") as f:
            manifest = json.load(f)
    except OSError:
        return None
    stem = os.path.splitext(os.path.basename(OUTLOOK97_FILE))[0]
    return manifest[stem]["rules"]


def _put_outlook97_file(emu) -> None:
    with open(os.path.join(outlook97_corpus(), OUTLOOK97_FILE), "rb") as f:
        emu.files[OUTLOOK97_IMPORT.upper()] = bytearray(f.read())


def _rule_cases() -> List[c.Case]:
    received = c.RuleSpec([], [(0x12C, c.folder(MAILBOX_PATH + ["Projects"]))], name="Every message")
    sent = c.RuleSpec([], [(0x137, c.importance(2))], event="sent", name="Every sent message")
    stop = c.RuleSpec([(0xCD, c.words("report"))], [(0x12C, c.folder(MAILBOX_PATH + ["Projects"])), STOP],
                      name="Move and stop")
    return [
        c.Case("NoConditions", "Rules", "a rule for received messages with no conditions: \"This rule will be "
               "applied to every message you receive. Is this correct?\" answered Yes", [received]),
        c.Case("NoConditions_Sent", "Rules", "a rule for sent messages with no conditions, answered Yes", [sent]),
        c.Case("StopProcessing", "Rules", "\"stop processing more rules\" after a move, in a rule with a condition",
               [stop]),
    ]


def _option_cases() -> List[c.Case]:
    a = c.RuleSpec([c.SENT_DIRECTLY], [c.DELETE_IT], name="First")
    b = c.RuleSpec([(0xCD, c.words("budget"))], [(0x137, c.importance(2)), STOP], name="Second")
    return [
        c.Case("Export_Import", "Options", "two rules exported, both deleted, and the export imported: the second "
               "export is the first, byte for byte", [a, b],
               c.export_to(c.FIRST_EXPORT) + c.press(0, c.DELETE) + c.press(0, c.DELETE)
               + c.import_from(c.FIRST_EXPORT), check=c.same_as_first_export),
        c.Case("Own_Read_At_Start", "Options", "Outlook started with Export_Import's own copy as its rules file: the "
               "rules it read are exported", [], starts_with="Export_Import",
               expect=[c.expected(b), c.expected(a)]),
        c.Case("Import_Outlook97", "Options", f"Outlook 97's export of every element ({OUTLOOK97_FILE} of its "
               "corpus) imported, then exported: the rules are Outlook 97's", [],
               [_put_outlook97_file] + c.import_from(OUTLOOK97_IMPORT), expect=_outlook97_rules()),
    ]


def cases() -> List[c.Case]:
    return c._element_cases(RECEIVED, SENT, plain) + _rule_cases() + _option_cases()
