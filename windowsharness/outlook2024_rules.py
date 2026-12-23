"""Outlook 2024's own functions that load and save rules, called on their own, as outlook2019_rules.py does for
Outlook 2019's.

Outlook 2024 keeps its rules code in OUTLOOK.EXE (16.0.17932.21222, 64-bit), laid out as Outlook 2019's is, so only the
addresses are different. OUTLOOK.EXE isn't started: its entry point never runs, and nothing here asks for a licence.
"""
from __future__ import annotations

from . import outlook2019_rules
from .outlook2019_rules import EXPORT, IMPORT, OWN, VERSIONS, Addresses  # noqa: F401 - for callers

OUTLOOK2024 = Addresses(
    runtime_setup=(0x140499A16, 0x141D04820, 0x141D04848), static_objects=(0x140499A10, 0x141CFF348, 0x141D04818),
    start_steps=(0x1404DA730, 0x140398CA0, 0x1404197C0), instances=(0x14248ADB8, 0x142483BA8, 0x142483BB0),
    session=0x142489E08, main_thread=0x14248A8A4, template_folder=0x14247B588, in_main=0x14248ADEC,
    set_string=0x140124448, new_collection=0x140487B90, release=0x140423610, load=0x140B2D030, save=0x141747C78)


def emulator():
    """Outlook 2024's OUTLOOK.EXE, made ready by outlook2019_rules.start()."""
    return outlook2019_rules.start("2024", OUTLOOK2024)


class Rules(outlook2019_rules.Rules):
    """A rules collection, as Outlook 2024 holds it."""

    addresses = OUTLOOK2024
