"""Outlook 2021's own functions that load and save rules, called on their own, as outlook2019_rules.py does for
Outlook 2019's.

Outlook 2021 keeps its rules code in OUTLOOK.EXE (16.0.14334.21048, 64-bit), laid out as Outlook 2019's is, so only the
addresses are different. OUTLOOK.EXE isn't started: its entry point never runs, and nothing here asks for a licence.
"""
from __future__ import annotations

from . import outlook2019_rules
from .outlook2019_rules import EXPORT, IMPORT, OWN, VERSIONS, Addresses  # noqa: F401 - for callers

OUTLOOK2021 = Addresses(
    runtime_setup=(0x1403FA460, 0x141B7F440, 0x141B7F470), static_objects=(0x1403FA4A4, 0x141B78388, 0x141B7F438),
    start_steps=(0x1403EFA40, 0x1403CA650, 0x1402F3270), instances=(0x1422B9A60, 0x14225E3B0, 0x14225E3B8),
    session=0x1422B8BC8, main_thread=0x1422B91E0, template_folder=0x1422DAEC0, in_main=0x1422B9A94,
    set_string=0x1400F1130, new_collection=0x1402D14EC, release=0x1403E9A30, load=0x14158E8F0, save=0x14158F60C)


def emulator():
    """Outlook 2021's OUTLOOK.EXE, made ready by outlook2019_rules.start()."""
    return outlook2019_rules.start("2021", OUTLOOK2021)


class Rules(outlook2019_rules.Rules):
    """A rules collection, as Outlook 2021 holds it."""

    addresses = OUTLOOK2021
