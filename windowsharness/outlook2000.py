"""Outlook 2000 as its setup leaves it with Corporate or Workgroup mail support on Windows NT 4.0, run as Windows runs
it. Every file comes from the English Outlook 2000 disc (binary.OUTLOOK2000_FILES, and messaging.OUTLOOK2000_FILES for
its MAPI), checked against its SHA-256.

Outlook 2000 is installed by Windows Installer from DATA1.MSI, so the package's own tables say where each file goes,
what goes in the registry and which components are published (msipackage.py): nothing here lists them again. `install`
installs the features setup's Install Now puts on the disk (FEATURES), and does the few things its custom actions do
that Outlook needs (_custom_actions). Setup's code isn't run.

    emu = outlook2000.emulator()          # outlook97.emulator with OUTLOOK2000
    outlook97.start(emu)

Outlook's own files are OUTLOOK.EXE, OUTLLIB.DLL 9.0.0.2711 (with the Rules Wizard, as in Outlook 98) and its English
resources OUTLLIBR.DLL; Office's shared code is MSO9.DLL with MSO9INTL.DLL. MAPI32.DLL in the system folder is the MAPI
stub, which finds MSMAPI32.DLL, Outlook's MAPI 5.5, through Windows Installer (msi.py)."""

from __future__ import annotations

import dataclasses
from functools import lru_cache, partial
from typing import Dict, Optional, Tuple

from . import binary, messaging, outlook97, registry
from .emu import Emulator
from .msipackage import Package

PROGRAMS = "C:\\Program Files"
OFFICE = PROGRAMS + "\\Microsoft Office\\Office"
WINDOWS = "C:\\WINDOWS"
SYSTEM = "C:\\WINDOWS\\SYSTEM32"
USER = WINDOWS

# The machine and the user as the package's conditions and folders name them: Windows NT 4.0 with an administrator
# installing.
PROPERTIES = {
    "VersionNT": 400, "ServicePackLevel": 4, "AdminUser": 1, "Privileged": 1, "SystemLanguageID": 1033,
    "UserLanguageID": 1033, "TARGETDIR": "C:", "WindowsFolder": WINDOWS, "SystemFolder": SYSTEM,
    "INSTALLLOCATION": PROGRAMS + "\\Microsoft Office", "ProgramFilesFolder": PROGRAMS,
    "CommonFilesFolder": PROGRAMS + "\\Common Files", "FontsFolder": WINDOWS + "\\Fonts",
    "AppDataFolder": WINDOWS + "\\Application Data",
    # The name and initials typed into setup, which its action SetUserInfo gives the registry's UserInfo in Unicode
    "BINUSERNAME": "Kim Ellis\0".encode("utf-16-le").hex(), "BINUSERINITIALS": "KE\0".encode("utf-16-le").hex(),
}
# Features the user's first run installs (Office's "install on first use"): the user's own settings. The package
# marks them to be advertised (the Attributes bit msidbFeatureAttributesFavorAdvertise), and Outlook installs them
# when HKEY_CURRENT_USER's UserData value isn't there.
USER_FEATURES = ("OfficeUserData", "OutlookUserData")
FAVOR_ADVERTISE = 4


@lru_cache(maxsize=1)
def package() -> Package:
    """The package setup installs from, on the machine PROPERTIES describe."""
    with open(binary.path("OL2000/DATA1.MSI"), "rb") as f:
        return Package(f.read(), PROPERTIES)


# The user's name typed into setup, no organization, and a product ID in the form the package's PIDTemplate gives.
# Setup makes the real one, and the registry information Office's licence verification reads, from the product key. The
# harness has no key and doesn't make that information up, so the ID's digits are zeros and the check runs as it does on
# a machine without it: LVREG.DLL says "Required registry information is missing and this application cannot run.
# Please rerun setup to correct this problem." as Outlook starts, and MSO9.DLL ends Outlook (TerminateProcess) in one
# of its idle tasks (0x30946E2D). What Outlook does before that is what it does with a licence. A case that takes
# longer than that is ended by the check, and is reported as failed.
REGISTERED_TO = ("Kim Ellis", "", "50609-000-0000000-00000")


@lru_cache(maxsize=1)
def features() -> Tuple[tuple, tuple]:
    """(the features Install Now puts on the disk, those it advertises): the features whose level, by the Condition
    table for this machine, is at most the package's INSTALLLEVEL, except any below one that isn't installed."""
    found, advertised, p = [], [], package()
    limit = int(p.properties["INSTALLLEVEL"])
    parents = {row["Feature"]: row["Feature_Parent"] for row in p.table("Feature")}
    conditions = p.table("Condition")
    for row in p.table("Feature"):
        level = row["Level"] or 0
        for condition in conditions:
            if condition["Feature_"] == row["Feature"] and p.holds(condition["Condition"]):
                level = condition["Level"] or 0
        if 0 < level <= limit:
            (advertised if (row["Attributes"] or 0) & FAVOR_ADVERTISE else found).append(row["Feature"])
    while True:
        kept = [f for f in found if not parents[f] or parents[f] in found]
        if kept == found:
            return tuple(found) + USER_FEATURES, tuple(f for f in advertised if f not in USER_FEATURES)
        found = kept


@lru_cache(maxsize=1)
def _messaging_names() -> Dict[str, str]:
    """{a file's place on the disc: its name in messaging.OUTLOOK2000_FILES}."""
    return {member: name for name, (member, _) in messaging.OUTLOOK2000_FILES.items()}


def path(file: str) -> Optional[str]:
    """Where the file a File row names is cached on this computer, or None for one the harness doesn't take from the
    disc (Office's other programs, database drivers, fonts, help and so on)."""
    name = _messaging_names().get(package().source(file))
    if name is not None:
        return messaging.path("2000", name)
    return binary.path("OL2000/" + file) if file in binary.OUTLOOK2000_FILES else None


def install(emu: Emulator, chosen: bool = True) -> None:
    """What Outlook 2000's setup puts on the machine, and with `chosen` what the Startup wizard leaves when the user
    chooses Corporate or Workgroup in it (STARTUP_WIZARD), so that Outlook starts without it."""
    p = package()

    def read(file: str) -> Optional[bytes]:
        cached = path(file)
        if cached is None:
            return None
        with open(cached, "rb") as f:
            return f.read()
    components = p.install(emu, features()[0], read, features()[1], REGISTERED_TO)
    libraries = emu.__dict__.setdefault("libraries", {})
    programs = emu.__dict__.setdefault("programs", set())
    for component in components:
        for file in p.files_of[component]:
            cached = path(file)
            name = p.path(file).rsplit("\\", 1)[-1].upper()
            if cached is None:
                continue
            if name.endswith((".DLL", ".CPL")):
                libraries.setdefault(name, cached)
                libraries[p.path(file).upper()] = cached  # the same name can be in two folders (EXSEC32.DLL)
            elif name.endswith(".EXE"):
                programs.add(name)
    _custom_actions(emu)
    registry.import_registration(emu, OUTLOOK_EXPRESS)
    _mlang(emu)
    _type_libraries(emu, components)
    if chosen:
        registry.import_registration(emu, STARTUP_WIZARD)


# What the Startup wizard (STARTWIZ.DLL), which Outlook runs the first time, leaves when "Corporate or Workgroup" is
# chosen on its E-mail Service Options page: the mail support, and the component that leads the MAPI stub to
# MSMAPI32.DLL. tests/test_outlook2000.py runs the wizard and compares.
STARTUP_WIZARD = """REGEDIT4

[HKEY_LOCAL_MACHINE\\SOFTWARE\\Microsoft\\Office\\9.0\\Outlook\\Setup]
"MailSupport"=dword:00000001
"PIMOnly"=dword:00000000

[HKEY_LOCAL_MACHINE\\SOFTWARE\\Microsoft\\Office\\8.0\\Outlook\\Setup]
"MailSupport"=dword:00000001

[HKEY_LOCAL_MACHINE\\SOFTWARE\\Clients\\Mail\\Microsoft Outlook]
"MSIComponentID"="{FF1D0740-D227-11D1-A4B0-006008AF820E}"

[HKEY_CURRENT_USER\\Software\\Microsoft\\Office\\9.0\\Outlook\\Setup]
"MailSupport"=dword:00000001
"PrimaryClient"=dword:00000000
"""


def _custom_actions(emu: Emulator) -> None:
    """What the package's custom actions leave, of what Outlook reads.

    FixMapiAction runs FIXMAPI.EXE (Global_MAPI_MapiStub), which puts the MAPI stub MAPISTUB.DLL in the system folder
    as MAPI32.DLL (Microsoft's documentation of FixMAPI: it "ensures that the MAPI stub library is the MAPI32.DLL
    in the system folder"). OLCASetOutlookClientAll makes Outlook the default mail client."""
    stub = package().path("mapistub.dll").upper()
    emu.files[SYSTEM + "\\MAPI32.DLL"] = bytearray(emu.files[stub])
    emu.libraries["MAPI32.DLL"] = path("mapistub.dll")
    registry.import_registration(emu, "REGEDIT4\n[HKEY_LOCAL_MACHINE\\SOFTWARE\\Clients\\Mail]\n"
                                      "@=\"Microsoft Outlook\"\n")


# Outlook Express 5.0, which Internet Explorer 5.0's setup installs from the disc (IE5/EN/MAILNEWS.CAB). Outlook starts
# only if this says version 4.01 or later is installed. MSOE50.INF's StubSetup section gives the values that Active
# Setup writes. Outlook Express itself isn't put on the machine.
OUTLOOK_EXPRESS = """REGEDIT4

[HKEY_LOCAL_MACHINE\\SOFTWARE\\Microsoft\\Active Setup\\Installed Components\\{44BBA840-CC51-11CF-AAFA-00AA00B6015C}]
@="Microsoft Outlook Express 5"
"Version"="5,00,2314,1300"
"IsInstalled"=dword:00000001
"""


def _mlang(emu: Emulator) -> None:
    """Internet Explorer 5.0's MLang, with which RTFHTML.DLL makes HTML from a message's rich text when Outlook forwards
    or saves it: in the system folder, and its class registered by its own DllRegisterServer, which is how the FIXIE.INF
    in the same cabinet registers it ("%11%\\mlang.dll|DllRegisterServer")."""
    from .emu import EmuError
    from .winapi import load_library_now

    source = binary.path("OL2000/IE5/MLANG.DLL")
    with open(source, "rb") as f:
        emu.files[SYSTEM.upper() + "\\MLANG.DLL"] = bytearray(f.read())
    emu.libraries["MLANG.DLL"] = source
    if not emu.module_named("MLANG.DLL") and not load_library_now(emu, "MLANG.DLL", source):
        raise EmuError("dllmain", "MLANG.DLL's DllMain failed", 0)
    hr = emu.call(emu.module_named("MLANG.DLL").exports["DllRegisterServer"]) & 0xFFFFFFFF
    if hr:
        raise EmuError("setup", f"MLANG.DLL's DllRegisterServer failed: {hr:#x}", 0)


def _type_libraries(emu: Emulator, components) -> None:
    """OLE Automation's registration, as SelfRegModules leaves it (outlook97.register_automation), and Outlook's own
    type library, which the package's TypeLib table registers (RegisterTypeLibraries)."""
    p = package()
    emu.type_libraries = {}
    for file in ("stdole2.tlb", "msoutl9.olb"):
        emu.type_libraries[p.path(file)] = path(file)
    outlook97.register_automation(emu)


OUTLOOK2000 = outlook97.Release(
    "Outlook 2000",
    # Internet Explorer 5.0, which setup installs from the disc: IESETUP.CIF in IE5SETUP.EXE gives 5,0,2314,1003
    internet_explorer="5.00.2314.1003",
    install=install,
    program="OL2000/outlook.exe",
    folder=OFFICE,
    office="MSO9.DLL",
)


def emulator(profile: Optional[str] = "Outlook", real_mapi: bool = True, **kwargs) -> Emulator:
    """An emulator with Outlook 2000 installed and a profile named `profile`, made with Outlook 2000's own MAPI
    (outlook97.emulator with OUTLOOK2000). Without a profile it is as setup leaves it, and Outlook starts with its
    Startup wizard, then the Microsoft Outlook Setup Wizard, which makes the profile."""
    release = OUTLOOK2000 if profile else dataclasses.replace(OUTLOOK2000, install=partial(install, chosen=False))
    return outlook97.emulator(profile=profile, real_mapi=real_mapi, outlook=release, **kwargs)
