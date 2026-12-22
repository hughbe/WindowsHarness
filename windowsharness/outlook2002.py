"""Outlook 2002 as its setup leaves it on Windows NT 4.0 with Service Pack 6, run as Windows runs it. Every file comes
from the English Outlook 2002 disc (outlook2002_files.py, and messaging.OUTLOOK2002_FILES and IE5_FILES), checked
against its SHA-256.

Setup runs two Windows Installer packages: the System Files Update (OSP.MSI), then OUTLOOK.MSI. Their own tables say
where each file goes, what goes in the registry and which components are published (msipackage.py), as for Outlook 2000:
nothing here lists them again. Setup's code isn't run.

    emu = outlook2002.emulator()          # outlook97.emulator with OUTLOOK2002
    outlook97.start(emu)

Windows NT 4.0 with Service Pack 6 is the lowest Windows NT that OUTLOOK.MSI accepts (its MINNTVERSION and MINSPVERSION
properties, and SETUP.INI's [ServicePack]), and the Windows the harness models for the other versions.

Outlook's own files are OUTLOOK.EXE, OUTLLIB.DLL 10.0.2627.1 (with the Rules Wizard) and its English resources
OUTLLIBR.DLL; Office's shared code is MSO.DLL with MSOINTL.DLL. Outlook 2002 has one mail mode, so there is no
Corporate or Workgroup choice, and the profile says which accounts it has. MAPI32.DLL in the system folder is the MAPI
stub, which finds MSMAPI32.DLL through the mail client's key.

No product key is used. Setup's page for the user's name lets Next through with the key left empty (the UserInfo
dialog's rows in ControlCondition and ControlEvent: only Terminal Server needs one). ProductID then has no value, and
the package's actions that depend on the key don't run or have nothing to register (ValidatePID, VerifyProdReg,
RegisterUser). Setup also signs the installation for product activation (CADpc and CAWriteSignatureFile), with code of
its own that isn't run here. The machine therefore has what the tables install and none of what setup makes from a key
or for activation, and Office's licence check and activation run as they do on such a machine.

Outlook doesn't get past its start on such a machine. It asks for the product key before it logs on to MAPI, and ends
itself when it gets none (PRODUCT_KEY_ENDS)."""

from __future__ import annotations

from functools import lru_cache
from typing import Dict, Optional, Tuple

from . import binary, messaging, msi, outlook97, registry
from .emu import Emulator
from .msipackage import Package, install_cached
from .outlook2002_files import OUTLOOK2002_FILES, SYSTEM_FILES

PROGRAMS = "C:\\Program Files"
OFFICE = PROGRAMS + "\\Microsoft Office\\Office10"
WINDOWS = "C:\\WINDOWS"
SYSTEM = "C:\\WINDOWS\\SYSTEM32"

# The machine and the user as the packages' conditions and folders name them: Windows NT 4.0 with Service Pack 6, with
# an administrator installing. The folders are those shell32.py gives programs.
PROPERTIES = {
    "VersionNT": 400, "ServicePackLevel": 6, "AdminUser": 1, "Privileged": 1, "SystemLanguageID": 1033,
    "UserLanguageID": 1033, "TARGETDIR": "C:", "WindowsFolder": WINDOWS, "SystemFolder": SYSTEM,
    "ProgramFilesFolder": PROGRAMS, "CommonFilesFolder": PROGRAMS + "\\Common Files", "FontsFolder": WINDOWS + "\\Fonts",
    "AppDataFolder": WINDOWS + "\\Application Data", "CommonAppDataFolder": WINDOWS + "\\All Users\\Application Data",
    # The name and initials typed into setup, which its action SetUserInfo gives the registry's UserInfo in Unicode
    "BINUSERNAME": "Kim Ellis\0".encode("utf-16-le").hex(), "BINUSERINITIALS": "KE\0".encode("utf-16-le").hex(),
}
# Features the user's first run installs (Office's "install on first use"): the user's own settings. The package
# marks them to be advertised, and Outlook installs them when HKEY_CURRENT_USER's UserData value isn't there.
USER_FEATURES = ("OfficeUserData", "OutlookUserData")
# The System Files Update's features whose files are installed: Microsoft Agent, OLE Automation, Line Services and the C
# run-time library, below the feature that holds them. MLang, which is in it too, is installed with Internet Explorer's
# other files. The update's other features (data access, fonts, MSXML and so on) aren't on the machine.
SYSTEM_FEATURES = ("Office_System_Pack", "OSP_Assistant", "OSP_OLE", "OSP_LineServices", "OSP_VC")


# The dialog that the package's FirstRun action shows: SetCollectPIDKEY, in its OPCCustomActionDLL, names it. It asks for
# the user's name and the product key. Its OK button ends it only when ProductID has a value (its ControlEvent rows), which
# setup makes from the key, so without a key it can only be cancelled.
FIRST_RUN = "FirstRunEx"


@lru_cache(maxsize=1)
def package() -> Package:
    """The package setup installs Outlook from, on the machine PROPERTIES describe."""
    with open(binary.path("OL2002/OUTLOOK.MSI"), "rb") as f:
        return Package(f.read(), PROPERTIES)


@lru_cache(maxsize=1)
def system_package() -> Package:
    """The System Files Update's package, on the same machine."""
    with open(binary.path("OL2002/OSP/OSP.MSI"), "rb") as f:
        return Package(f.read(), {k: v for k, v in PROPERTIES.items() if not k.startswith("BIN")})


@lru_cache(maxsize=1)
def features() -> Tuple[tuple, tuple]:
    """(the features Install Now puts on the disk, with the user's own (USER_FEATURES), and those it advertises)."""
    found, advertised = package().default_features()
    return found + USER_FEATURES, tuple(f for f in advertised if f not in USER_FEATURES)


@lru_cache(maxsize=1)
def _messaging_names() -> Dict[str, str]:
    """{a file's name in OFFICE1.CAB: its name in messaging.OUTLOOK2002_FILES}."""
    return {member: name for name, (cabinet, member, _) in messaging.OUTLOOK2002_FILES.items()
            if cabinet == "OFFICE1.CAB"}


def path(file: str) -> Optional[str]:
    """Where the file a File row of OUTLOOK.MSI names is cached on this computer, or None for one the harness doesn't
    take from the disc (clip art, help, dictionaries, fonts and so on)."""
    name = _messaging_names().get(file)
    if name is not None:
        return messaging.path("2002", name)
    return binary.path("OL2002/" + file) if file in OUTLOOK2002_FILES else None


def system_path(file: str) -> Optional[str]:
    """As path(), for a File row of the System Files Update's package."""
    if file == "MSVCRT.DLL":
        return messaging.path("2002", file)
    return binary.path("OL2002/OSP/" + file) if file in SYSTEM_FILES else None


def install(emu: Emulator) -> None:
    """What Outlook 2002's setup puts on the machine: the System Files Update, with Internet Explorer 5.01's files that
    Outlook uses, then Outlook. Setup is given no product key (see above), so no user is registered with Windows
    Installer: its RegisterUser action needs the ProductID that setup makes from the key."""
    install_cached(emu, system_package(), SYSTEM_FEATURES, system_path)
    messaging._install_ie5(emu, "2002")
    registry.import_registration(emu, OUTLOOK_EXPRESS)
    components = install_cached(emu, package(), features()[0], path, features()[1])
    _fix_mapi(emu)
    _type_libraries(emu, components)
    p = package()
    dialog = next(row for row in p.table("Dialog") if row["Dialog"] == FIRST_RUN)
    texts = [row["Text"] for row in p.table("Control") if row["Dialog_"] == FIRST_RUN
             and row["Type"] in ("Text", "PushButton")]
    msi.first_run_dialog(emu, p.properties["ProductCode"], p.formatted(dialog["Title"]), [p.formatted(t) for t in texts])


def _fix_mapi(emu: Emulator) -> None:
    """The package's FixMapiAction runs FIXMAPI.EXE, which puts the MAPI stub MAPISTUB.DLL in the system folder as
    MAPI32.DLL (Microsoft's documentation of FixMAPI). The package installs the same file there itself."""
    stub = package().path("MAPISTUB.DLL").upper()
    emu.files[SYSTEM + "\\MAPI32.DLL"] = bytearray(emu.files[stub])
    emu.libraries["MAPI32.DLL"] = path("MAPISTUB.DLL")


# Outlook Express 5.01, which Internet Explorer 5.01's setup installs from the disc (IE5/EN/MAILNEWS.CAB). MSOE50.INF
# gives the values that Active Setup writes. Outlook Express itself isn't put on the machine, except the MIME library.
OUTLOOK_EXPRESS = """REGEDIT4

[HKEY_LOCAL_MACHINE\\SOFTWARE\\Microsoft\\Active Setup\\Installed Components\\{44BBA840-CC51-11CF-AAFA-00AA00B6015C}]
@="Microsoft Outlook Express 5"
"Version"="5,00,2919,6600"
"IsInstalled"=dword:00000001
"""


def _type_libraries(emu: Emulator, components) -> None:
    """OLE Automation's registration, as SelfRegModules leaves it (outlook97.register_automation), and Outlook's own
    type library, which the package's TypeLib table registers (RegisterTypeLibraries)."""
    emu.type_libraries = {system_package().path("STDOLE2.TLB"): system_path("STDOLE2.TLB"),
                          package().path("MSOUTL.OLB"): path("MSOUTL.OLB")}
    outlook97.register_automation(emu)


OUTLOOK2002 = outlook97.Release(
    "Outlook 2002",
    # Internet Explorer 5.01, which setup installs from the disc: IESETUP.CIF in IE5SETUP.EXE gives 5,00,2919,6307
    internet_explorer="5.00.2919.6307",
    install=install,
    program="OL2002/OUTLOOK.EXE",
    folder=OFFICE,
    office="MSO.DLL",
)


# Where MSO.DLL ends the program when Windows Installer's MsiCollectUserInfo fails. Office's start-up code (called from
# OUTLLIB.DLL at 0x347C672E) finds no registered user and has Windows Installer ask for the product key; when that
# fails, 0x30D9627A calls TerminateProcess(1), which returns here.
PRODUCT_KEY_ENDS = 0x30D962F5


def ended_without_product_key(stopped) -> bool:
    """Whether Outlook ended itself because no product key was given when it asked for one."""
    return (stopped.kind == "exit" and "TerminateProcess(1)" in str(stopped)
            and getattr(stopped, "caller", 0) == PRODUCT_KEY_ENDS)


def emulator(profile: Optional[str] = "Outlook", real_mapi: bool = True, **kwargs) -> Emulator:
    """An emulator with Outlook 2002 installed and a profile named `profile`, made with Outlook 2002's own MAPI
    (outlook97.emulator with OUTLOOK2002). Without a profile it is as setup leaves it."""
    return outlook97.emulator(profile=profile, real_mapi=real_mapi, outlook=OUTLOOK2002, **kwargs)
