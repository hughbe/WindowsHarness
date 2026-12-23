"""Outlook 2002 and later's account manager, as setup registers it, and a mail account in a profile.

Outlook 2002 keeps the account manager in OUTLCM.DLL, Outlook 2003 in MSMAPI32.DLL and Outlook 2007 and later in
OLMAPI32.DLL. `register` writes the entries of the Registry table that Outlook 2003's package (PRO11.MSI) writes with
its component Global_Outlook_Core; Outlook 2002's own package is installed instead (outlook2002.py).
`add` makes an account as the account manager stores one."""
from __future__ import annotations

import struct
from typing import Tuple

from . import registry

HKEY_CLASSES_ROOT, HKEY_CURRENT_USER, HKEY_LOCAL_MACHINE = 0x80000000, 0x80000001, 0x80000002
_SUFFIX = "-B0D6-11D2-8C3B-00104B2A6676}"
MAIL, DIRECTORIES, STORES = "{ED475418" + _SUFFIX, "{ED475419" + _SUFFIX, "{ED475420" + _SUFFIX
POP3, IMAP, MAPI, HOTMAIL = ("{ED475411" + _SUFFIX, "{ED475412" + _SUFFIX, "{ED475414" + _SUFFIX,
                             "{4DB5CBF0-3B77-4852-BC8E-BB81908861F3}")
CLASSES = {"{84DA0A92-25E0-11D3-B9F7-00C04F4C8F5D}": "Outlook Protocol Manager",
           "{ED475410" + _SUFFIX: "Outlook 10 Account Manager",
           POP3: "Outlook 10 built in POP3 Account", IMAP: "Outlook 10 built in IMAP Account",
           MAPI: "Outlook 10 MAPI Account"}
KINDS = "SOFTWARE\\Microsoft\\Office\\Outlook\\Outlook 10 Accounts"
ACCOUNTS = "9375CFF0413111d3B88A00104B2A6676"  # the section of a profile that has its accounts, a key for each
USER, ADDRESS, SERVER, MINI_UID = "Test User", "user@example.com", "mail.example.com", 0x12345678


def _string(value: str) -> Tuple[int, bytes]:
    return 1, value.encode("cp1252") + b"\0"


def _number(value: int) -> Tuple[int, bytes]:
    return 4, struct.pack("<I", value)


def _guids(*texts: str) -> Tuple[int, bytes]:
    from uuid import UUID

    return 3, b"".join(UUID(text).bytes_le for text in texts)


def register(emu, server: str = "mapi32.dll") -> None:
    """The account manager's classes, in `server`, and the kinds of account it knows."""
    table = registry.table(emu)
    for clsid, name in CLASSES.items():
        table[(HKEY_CLASSES_ROOT, "CLSID\\" + clsid)] = {"": _string(name)}
        table[(HKEY_CLASSES_ROOT, "CLSID\\" + clsid + "\\InprocServer32")] = {
            "": _string(server), "ThreadingModel": _string("Both")}
    for number, category in enumerate((MAIL, DIRECTORIES, STORES), 1):
        entry = {"": _string(""), "CatNameId": _number(0x1000 + number), "Column0": _number(0x2001),
                 "Column0 Property": _number(0x0002001F)}
        if category != STORES:
            entry.update({"Column1": _number(0x2002), "Column1 Property": _number(0x0004001F)})
        table[(HKEY_LOCAL_MACHINE, f"{KINDS}\\Categories\\{category}")] = entry
    for clsid, name, categories, flavors in ((POP3, "Mail (POP3)", (MAIL,), 0), (IMAP, "Mail (IMAP4)", (MAIL, STORES), 0),
                                             (MAPI, "Mail (MAPI)", (MAIL, STORES, DIRECTORIES), 1),
                                             (HOTMAIL, "Mail (Hotmail)", (MAIL, STORES), 0)):
        table[(HKEY_LOCAL_MACHINE, f"{KINDS}\\Types\\{clsid}")] = {
            "": _string(name), "Categories": _guids(*categories), "HasFlavors": _number(flavors)}


def _profile_key(emu, profile: str) -> str:
    """The profile's key: Outlook 2013 and later keep profiles in a place of their own."""
    end = f"\\profiles\\{profile}".lower()
    for hive, key in registry.table(emu):
        at = (key.lower() + "\\").find(end + "\\")
        if hive == HKEY_CURRENT_USER and at >= 0:
            return key[:at + len(end)]
    raise KeyError(f"there is no profile {profile}")


def add(emu, profile: str) -> None:
    """A POP3 account in the profile, made up, as the account manager stores one: texts are UTF-16 in REG_BINARY."""
    def text(value: str) -> Tuple[int, bytes]:
        return 3, (value + "\0").encode("utf-16-le")

    table, key = registry.table(emu), _profile_key(emu, profile) + "\\" + ACCOUNTS
    table[(HKEY_CURRENT_USER, key)] = {MAIL: (3, struct.pack("<I", 1)), "NextAccountID": _number(2),
                                       "LastChangeVer": (3, struct.pack("<Q", 1))}
    table[(HKEY_CURRENT_USER, key + "\\00000001")] = {
        "clsid": _string(POP3), "Mini UID": _number(MINI_UID), "Account Name": text(SERVER),
        "Display Name": text(USER), "Email": text(ADDRESS), "POP3 Server": text(SERVER), "POP3 User": text("user"),
        "SMTP Server": text(SERVER)}
