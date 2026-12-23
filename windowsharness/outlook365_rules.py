"""The functions of Microsoft 365's classic Outlook that load and save rules, called on their own, as
outlook2019_rules.py does for Outlook 2019's.

It keeps its rules code in OUTLOOK.EXE (16.0.20625.20142, 64-bit), laid out as Outlook 2019's is, so only the addresses
are different. OUTLOOK.EXE isn't started: its entry point never runs, and nothing here asks for a licence.
"""
from __future__ import annotations

from . import outlook2019_rules
from .outlook2019_rules import EXPORT, IMPORT, OWN, VERSIONS, Addresses  # noqa: F401 - for callers

OUTLOOK365 = Addresses(
    runtime_setup=(0x140503480, 0x141EFB2C0, 0x141EFB2E8), static_objects=(0x14050347A, 0x141EF57D0, 0x141EFB2B8),
    start_steps=(0x14047B920, 0x140369490, 0x14040B7C0), instances=(0x1428061E8, 0x1427FF088, 0x1427FF090),
    session=0x142805268, main_thread=0x142805AC8, template_folder=0x1427F6878, in_main=0x142806224,
    set_string=0x1401D5AD0, new_collection=0x140489D64, release=0x140411630, load=0x140983AF0, save=0x1409853C0)


def emulator():
    """Microsoft 365's OUTLOOK.EXE, made ready by outlook2019_rules.start()."""
    return outlook2019_rules.start("365", OUTLOOK365)


class Rules(outlook2019_rules.Rules):
    """A rules collection, as Microsoft 365's Outlook holds it."""

    addresses = OUTLOOK365
