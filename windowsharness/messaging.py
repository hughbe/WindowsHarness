"""Windows Messaging, MAPI and its Personal Folders provider, as each version of Outlook installs it.

Each version's files come from its own CD image, checked against their SHA-256 and cached the first time:

| Version | MSPST32.DLL | Where on the CD | CD image |
|---|---|---|---|
| 97 | 5.0.1457.3 | `Office/WMS/WinNT` | OUTLOOK97_ISO, or `binary.py`'s default |
| 98 | 5.5.2175.1 | `EN/OL98/MPINT.CAB`, `MPINT_2S.CAB` and `MPINT_3S.CAB`, which hold the cabinet set `mpint_1.cab` to `mpint_3.cab` | OUTLOOK98_ISO, or `OUTLOOK98.ISO` in the cache |
| 2000 | 5.5.2817.0 | `PFILES/COMMON/SYSTEM/MAPI/1033` and its `NT` folder, uncompressed | OUTLOOK2000_ISO, or `OUTLOOK2000.ISO` in the cache |
| 2002 | 10.0.2623 | `OFFICE1.CAB`, the cabinet `OUTLOOK.MSI` installs from, and `FILES/OSP/1033/OSP1.CAB` for the run-time library | OUTLOOK2002_ISO, or `OUTLOOK2002.ISO` in the cache |

Outlook 98's MAPI32.DLL, GAPI32.DLL and SCANPST.EXE are 5.5.2174.0. Extracting them needs `bsdtar` and `cabextract`.

Outlook 2000's MAPI is MSMAPI32.DLL 5.5.2814.0, which MSPST32.DLL imports. MAPI32.DLL is the MAPI stub, 1.0.2518.0,
which loads the mail client's MAPI named in the registry. Its SCANPST.EXE is 5.5.2174.0, as Outlook 98's is.
OUTLOOK2000_ISO may name an image of raw sectors, such as an MDF, as well as an ISO.

Outlook 2002's MAPI is MSMAPI32.DLL 10.0.2625, loaded by the same MAPI stub as Outlook 2000's, 1.0.2536.0. It has no
Internet Mail service or spooler program of its own, and its CD has the same SCANPST.EXE as Outlook 2000's. Its
MSPST32.DLL and MSMAPI32.DLL delay-load Office's MSO.DLL, which isn't installed: `install_mso` stands in for the
functions MSPST32.DLL uses. OUTLOOK2002_ISO may also name an MDF.

`emulator(version)` is a machine with only that version's Windows Messaging installed, as its setup installs it,
without Outlook: its MAPI and Personal Folders provider, the CD's run-time library, and the MAPISVC.INF its setup
writes. `install_mapi(emu, version)` puts a version's MAPI on another machine, such as `outlook97.emulator`'s, in place
of whatever is there. A version's program, `scanpst_exe(version)`, is the Inbox Repair Tool from the same CD.
"""

from __future__ import annotations

import hashlib
import os
import shutil
import subprocess
import tempfile
from typing import Dict, Tuple

from . import binary

VERSIONS = ("97", "98", "2000", "2002")

OUTLOOK98_ISO = os.environ.get("OUTLOOK98_ISO", os.path.join(binary.CACHE_DIR, "OUTLOOK98.ISO"))
# The cabinets that hold Windows Messaging for NT on the Outlook 98 CD, and the cabinet set inside them.
OUTLOOK98_CABINETS = ("EN/OL98/MPINT.CAB", "EN/OL98/MPINT_2S.CAB", "EN/OL98/MPINT_3S.CAB")
OUTLOOK98_SET = "mpint_1.cab"

# Each version's files: the name they're installed under, and where they come from with their SHA-256. Outlook 97's
# are binary.py's.
OUTLOOK98_FILES: Dict[str, Tuple[str, str]] = {
    "MAPI32.DLL": ("mapi32.dll", "ea88075bb7f74b0be0ed673890c71c3a19cb0ab46e72ddaa5bd0c6683b6cbee2"),
    "GAPI32.DLL": ("gapi32.dll", "fe45eeea95413a48e6b47d245f439633fefe8f407cf7c2542e2a5043255b0e40"),
    "MSPST32.DLL": ("mspst32.dll", "c50132a0231c64bbfcfcfae6c06fd4a2527489328de57a1407181e58c0b5becf"),
    "CONTAB32.DLL": ("contab32.dll", "da03d7a64371e8c8e18918c4e7aed5cfd5699d9ce1cca7b1cc6af3a9b80f2fd5"),
    "MINET32.DLL": ("minet32.dll", "62c8862ca798d6ed0ee405b2a0467b1001b112fff4a96a310e5b1eb18bd1022d"),
    "MAPISP32.EXE": ("mapisp32.exe", "924cc3080058b511deb5abac2a31b60da01971b4703296e6e766bfa3886e12e3"),
    "WMSUI32.DLL": ("wmsui32.dll", "75af6d57f2e7a273f2ef5960266250251869ad7b99a2ca0caaae42b7bf6c6b3d"),
    "EMSUIX32.DLL": ("emsuix32.dll", "98077c6d65acd3a8263f83d1b0568442c6ebb4d676425a06cd515148651ba07b"),
    "SCANPST.EXE": ("scanpst.exe", "23152b331fc3e3f5689514cff82b8772d4f76d9c09b38bd39a4b5e197fe4d516"),
    "MSVCRT.DLL": ("msvcrt.dll", "df9f2aab7f7119f214c5d743d961fde4bf324f19011fbbb7e9cf666856fba0ba"),
    # Setup's table, beside the cabinet set rather than in it: its AddMapiSvcLine lines make MAPISVC.INF.
    "MPINT.STF": ("mpint.stf", "31683f164457726ac3ce828d50ca46c67f6eb5e8d87e941840612019ba6b26a4"),
}

OUTLOOK2000_ISO = os.environ.get("OUTLOOK2000_ISO", os.path.join(binary.CACHE_DIR, "OUTLOOK2000.ISO"))
_O2K = "PFILES/COMMON/SYSTEM/MAPI/1033/"
OUTLOOK2000_FILES: Dict[str, Tuple[str, str]] = {
    "MAPI32.DLL": (_O2K + "NT/MAPI32.DLL", "919f699618ebd74d8eb5836de150e0bfcbd363070532396fca64671bef845304"),
    "MSMAPI32.DLL": (_O2K + "NT/MSMAPI32.DLL", "c4af75ac3b62da024b3cbde1588ea53bf7df8e214075aa91a51f7ae74c1e5102"),
    "GAPI32.DLL": (_O2K + "NT/GAPI32.DLL", "c82ed0edaac66b5ba4bf1f49a49b99fd9a034ef4d3f4f374b8935b89f6f5c234"),
    "MSPST32.DLL": (_O2K + "NT/MSPST32.DLL", "eebd26213cb944364ccb6a00b657ba584d6331260614c417ef32cc90a27b0482"),
    "CONTAB32.DLL": (_O2K + "CONTAB32.DLL", "e83089528ed47fd5af8138f8833c2198e6c889f3bf35aac0e8f5a450279c0277"),
    "MINET32.DLL": (_O2K + "MINET32.DLL", "14c3656612ec04525f4098e4f1453575b6a41a54efe8fd2e85ab606a3a71419f"),
    "MAPISP32.EXE": (_O2K + "NT/MAPISP32.EXE", "4591949e77701a1c47be519d7b8c405c078e31a3ffc56ac8a463ef3ee87c4516"),
    "SCANPST.EXE": (_O2K + "NT/SCANPST.EXE", "3e305d13367a3cd81d186963e7f005f3fb127f2af192d2c430418c10e4ad6909"),
    "MSVCRT.DLL": ("SYSTEM/MSVCRT.DLL", "2d5670881a6d13a100e37da297f6eeb876f68b63073a28eb5d650625c60f9bf7"),
    # Setup copies this file as it is.
    "MAPISVC.INF": (_O2K + "MAPISVC.INF", "7723cef57d049fcc6e433fbaaed3edbe257457e6924488abac173a3feb22edb7"),
}

OUTLOOK2002_ISO = os.environ.get("OUTLOOK2002_ISO", os.path.join(binary.CACHE_DIR, "OUTLOOK2002.ISO"))
# Outlook 2002's files: the name they're installed under, the cabinet on the CD and the name in it, and their SHA-256.
_O2K2_OFFICE, _O2K2_OSP = "OFFICE1.CAB", "FILES/OSP/1033/OSP1.CAB"
OUTLOOK2002_FILES: Dict[str, Tuple[str, str, str]] = {
    "MAPI32.DLL": (_O2K2_OFFICE, "MAPI32.DLL_0002", "25e8b50f6e644a1ee8e592db8f5f9beea8ce28469436cf3939a5adf04f4a7435"),
    "MSMAPI32.DLL": (_O2K2_OFFICE, "MSMAPI32.DLL_0001",
                     "75459cd8ac71596b169b16661d12467b70189d35327e534de5462bb247db2e90"),
    "GAPI32.DLL": (_O2K2_OFFICE, "GAPI32.DLL_0001", "61b55acaeb4d1e94cc095eb6732b7e8308940a49a4952fe6e147faace08d84e7"),
    "MSPST32.DLL": (_O2K2_OFFICE, "MSPST32.DLL_0004", "f04388ed4ecc477bdf155c12811c5ca9eb73421fc2560186589a10be967f4379"),
    "CONTAB32.DLL": (_O2K2_OFFICE, "CONTAB32.DLL", "608df39faa95e9a39ed474b30064e426fcfe2087ca0bb55d402833bcb6d13778"),
    "SCANPST.EXE": (_O2K2_OFFICE, "SCANPST.EXE_0002", "3e305d13367a3cd81d186963e7f005f3fb127f2af192d2c430418c10e4ad6909"),
    "MAPISVC.INF": (_O2K2_OFFICE, "MAPISVC.INF_0001", "e8004b31217d0c32d420f6c26cf2759f7f78ffd0392c1dde35fab512ce70b713"),
    "MSVCRT.DLL": (_O2K2_OSP, "MSVCRT.DLL", "2d5670881a6d13a100e37da297f6eeb876f68b63073a28eb5d650625c60f9bf7"),
}

# Where Outlook 2000's setup puts its MAPI, and the keys that lead the MAPI stub to it: the default mail client, and
# that client's MAPI. Setup writes the client's key with DLLPath (DATA1.MSI), and the stub finds MSMAPI32.DLL through
# Windows Installer, which the harness doesn't have. The stub's other way to it is DLLPathEx, which is set here.
OUTLOOK2000_MAPI_FOLDER = "C:\\PROGRAM FILES\\COMMON FILES\\SYSTEM\\MAPI\\1033\\NT"
OUTLOOK2000_KEYS = """REGEDIT4

[HKEY_LOCAL_MACHINE\\SOFTWARE\\Clients\\Mail]
@="Microsoft Outlook"

[HKEY_LOCAL_MACHINE\\SOFTWARE\\Clients\\Mail\\Microsoft Outlook]
@="Microsoft Outlook"
"DLLPath"="<mapi folder>\\MSMAPI32.DLL"
"DLLPathEx"="<mapi folder>\\MSMAPI32.DLL"
"""
# Outlook 2002's setup writes DLLPathEx itself, as its OutlookMapiFolder followed by msmapi32.dll. Its MAPI goes in this
# folder here, with the same keys as Outlook 2000's.
OUTLOOK2002_MAPI_FOLDER = "C:\\PROGRAM FILES\\COMMON FILES\\SYSTEM\\MAPI\\1033"
MAPI_FOLDERS = {"2000": OUTLOOK2000_MAPI_FOLDER, "2002": OUTLOOK2002_MAPI_FOLDER}

# Outlook 97's Inbox Repair Tool, which binary.py doesn't list.
OUTLOOK97_SCANPST = ("Office/WMS/WinNT/scanpst.exe", "292ee2b4bd46838ed4fc4e5e60acdcf24d4c558f021c65583626b010af9fd6e0")
# Outlook 97's names in binary.py's cache: its CD has a Windows 95 and an NT copy of these two, and setup installs NT's.
OUTLOOK97_CACHED = {"WMSUI32.DLL": "WMSUI32NT.DLL", "EMSUIX32.DLL": "EMSUIX32NT.DLL"}

# Each version's MAPI DLLs. Outlook 97's and 98's include the shared user interface, WMSUI32.DLL and EMSUIX32.DLL,
# which holds MAPI's dialogs.
MAPI_FILES = {
    "97": ("MAPI32.DLL", "GAPI32.DLL", "MSPST32.DLL", "CONTAB32.DLL", "MINET32.DLL", "WMSUI32.DLL", "EMSUIX32.DLL"),
    "98": ("MAPI32.DLL", "GAPI32.DLL", "MSPST32.DLL", "CONTAB32.DLL", "MINET32.DLL", "WMSUI32.DLL", "EMSUIX32.DLL"),
    "2000": ("MAPI32.DLL", "MSMAPI32.DLL", "GAPI32.DLL", "MSPST32.DLL", "CONTAB32.DLL", "MINET32.DLL"),
    "2002": ("MAPI32.DLL", "MSMAPI32.DLL", "GAPI32.DLL", "MSPST32.DLL", "CONTAB32.DLL"),
}
# The run-time libraries each version's MAPI imports, from the same CD: Outlook 97's CONTAB32.DLL imports MSVCRT40.DLL.
RUNTIME = {"97": ("MSVCRT.DLL", "MSVCRT40.DLL"), "98": ("MSVCRT.DLL",), "2000": ("MSVCRT.DLL",), "2002": ("MSVCRT.DLL",)}
# The setup table whose AddMapiSvcLine lines make each version's MAPISVC.INF. Outlook 2000's and 2002's CDs have the
# file itself.
SETUP_TABLE = {"97": "OUTLOOK.STF", "98": "MPINT.STF"}


def _forward(name: str):
    def handler(emu, *args):
        from .winapi import HANDLERS

        return HANDLERS[name][0](emu, *args)

    return handler


def install_mso() -> None:
    """Office's MSO.DLL, as far as Outlook 2002's MSPST32.DLL uses it. It delay-loads two of MSO's functions by
    ordinal to compare folder names. On Windows NT, 298 passes its arguments to CompareStringA, and 299 resolves
    LOCALE_USER_DEFAULT and LOCALE_SYSTEM_DEFAULT and calls CompareStringW, which CompareStringW does itself here."""
    from .winapi import FAKE_MODULES

    FAKE_MODULES.setdefault("MSO.DLL", {}).update({298: (_forward("CompareStringA"), 6),
                                                   299: (_forward("CompareStringW"), 6)})


def _check(path: str, sha256: str, what: str) -> None:
    with open(path, "rb") as f:
        digest = hashlib.sha256(f.read()).hexdigest()
    if digest != sha256:
        raise RuntimeError(f"{what} has SHA-256 {digest}, not {sha256}")


def _extract_outlook98() -> None:
    """Every file of Outlook 98's that OUTLOOK98_FILES lists, into the cache."""
    if not os.path.exists(OUTLOOK98_ISO):
        raise RuntimeError(f"The Outlook 98 CD image wasn't found at {OUTLOOK98_ISO}: set OUTLOOK98_ISO")
    if shutil.which("cabextract") is None:
        raise RuntimeError("cabextract is needed to unpack Outlook 98's cabinets: brew install cabextract")
    target = os.path.join(binary.CACHE_DIR, "outlook98")
    os.makedirs(target, exist_ok=True)
    with tempfile.TemporaryDirectory() as tmp:
        subprocess.run(["bsdtar", "-xf", OUTLOOK98_ISO, "-C", tmp, *OUTLOOK98_CABINETS], check=True)
        inner = os.path.join(tmp, "set")
        for cabinet in OUTLOOK98_CABINETS:
            subprocess.run(["cabextract", "-q", "-d", inner, os.path.join(tmp, cabinet)], check=True,
                           stderr=subprocess.DEVNULL)
        files = os.path.join(tmp, "files")
        for member, _ in OUTLOOK98_FILES.values():
            if not os.path.exists(os.path.join(inner, member)):
                subprocess.run(["cabextract", "-q", "-d", files, "-F", member, os.path.join(inner, OUTLOOK98_SET)],
                               check=True, stderr=subprocess.DEVNULL)
        for name, (member, sha256) in OUTLOOK98_FILES.items():
            extracted = os.path.join(inner, member)
            if not os.path.exists(extracted):
                extracted = os.path.join(files, member)
            _check(extracted, sha256, f"{member} from {OUTLOOK98_ISO}")
            shutil.move(extracted, os.path.join(target, name))


def _plain_image(image: str, folder: str) -> str:
    """An ISO 9660 image of 2,048-byte sectors: `image` itself, or for an image of raw sectors (2,352 bytes, or 2,448
    with subchannel data, as an MDF has), its data copied into the cache's `folder` the first time."""
    with open(image, "rb") as f:
        head = f.read(12)
    if head != b"\x00" + b"\xff" * 10 + b"\x00":  # a raw sector's sync pattern
        return image
    size = os.path.getsize(image)
    sector = next(n for n in (2448, 2352) if size % n == 0)
    target = os.path.join(binary.CACHE_DIR, folder, "image.iso")
    if not os.path.exists(target):
        os.makedirs(os.path.dirname(target), exist_ok=True)
        with open(image, "rb") as f, open(target + ".part", "wb") as out:
            while chunk := f.read(sector):
                out.write(chunk[16:16 + 2048])  # mode 1: 12 sync bytes and a 4-byte header, then the data
        os.replace(target + ".part", target)
    return target


def _extract_outlook2000() -> None:
    """Every file of Outlook 2000's that OUTLOOK2000_FILES lists, into the cache."""
    if not os.path.exists(OUTLOOK2000_ISO):
        raise RuntimeError(f"The Outlook 2000 CD image wasn't found at {OUTLOOK2000_ISO}: set OUTLOOK2000_ISO")
    image = _plain_image(OUTLOOK2000_ISO, "outlook2000")
    target = os.path.join(binary.CACHE_DIR, "outlook2000")
    os.makedirs(target, exist_ok=True)
    with tempfile.TemporaryDirectory() as tmp:
        members = [member for member, _ in OUTLOOK2000_FILES.values()]
        subprocess.run(["bsdtar", "-xf", image, "-C", tmp, *members], check=True)
        for name, (member, sha256) in OUTLOOK2000_FILES.items():
            extracted = os.path.join(tmp, member)
            _check(extracted, sha256, f"{member} from {OUTLOOK2000_ISO}")
            shutil.move(extracted, os.path.join(target, name))


def _extract_outlook2002() -> None:
    """Every file of Outlook 2002's that OUTLOOK2002_FILES lists, into the cache."""
    if not os.path.exists(OUTLOOK2002_ISO):
        raise RuntimeError(f"The Outlook 2002 CD image wasn't found at {OUTLOOK2002_ISO}: set OUTLOOK2002_ISO")
    image = _plain_image(OUTLOOK2002_ISO, "outlook2002")
    target = os.path.join(binary.CACHE_DIR, "outlook2002")
    os.makedirs(target, exist_ok=True)
    with tempfile.TemporaryDirectory() as tmp:
        cabinets = sorted({cabinet for cabinet, _, _ in OUTLOOK2002_FILES.values()})
        subprocess.run(["bsdtar", "-xf", image, "-C", tmp, *cabinets], check=True)
        for name, (cabinet, member, sha256) in OUTLOOK2002_FILES.items():
            subprocess.run(["cabextract", "-q", "-d", tmp, "-F", member, os.path.join(tmp, cabinet)], check=True)
            extracted = os.path.join(tmp, member)
            _check(extracted, sha256, f"{member} from {cabinet} in {OUTLOOK2002_ISO}")
            shutil.move(extracted, os.path.join(target, name))


def _extract_outlook97_scanpst(target: str) -> None:
    if not os.path.exists(binary.OUTLOOK97_ISO):
        raise RuntimeError(f"The Outlook 97 CD image wasn't found at {binary.OUTLOOK97_ISO}: set OUTLOOK97_ISO")
    member, sha256 = OUTLOOK97_SCANPST
    os.makedirs(binary.CACHE_DIR, exist_ok=True)
    with tempfile.TemporaryDirectory() as tmp:
        subprocess.run(["bsdtar", "-xf", binary.OUTLOOK97_ISO, "-C", tmp, member], check=True)
        extracted = os.path.join(tmp, member)
        _check(extracted, sha256, f"{member} from {binary.OUTLOOK97_ISO}")
        shutil.move(extracted, target)


def path(version: str, name: str) -> str:
    """Where one of a version's files is, extracting it the first time."""
    if version == "97":
        if name == "SCANPST.EXE":
            target = os.path.join(binary.CACHE_DIR, "SCANPST.EXE")
            if not os.path.exists(target):
                _extract_outlook97_scanpst(target)
            return target
        return binary.path(OUTLOOK97_CACHED.get(name, name))
    if version == "98":
        if name not in OUTLOOK98_FILES:
            raise KeyError(f"Outlook 98's {name} isn't known")
        target = os.path.join(binary.CACHE_DIR, "outlook98", name)
        if not os.path.exists(target):
            _extract_outlook98()
        return target
    if version == "2000":
        if name not in OUTLOOK2000_FILES:
            raise KeyError(f"Outlook 2000's {name} isn't known")
        target = os.path.join(binary.CACHE_DIR, "outlook2000", name)
        if not os.path.exists(target):
            _extract_outlook2000()
        return target
    if version == "2002":
        if name not in OUTLOOK2002_FILES:
            raise KeyError(f"Outlook 2002's {name} isn't known")
        target = os.path.join(binary.CACHE_DIR, "outlook2002", name)
        if not os.path.exists(target):
            _extract_outlook2002()
        return target
    raise ValueError(f"Outlook {version} isn't known: one of {', '.join(VERSIONS)}")


def read(version: str, name: str) -> bytes:
    with open(path(version, name), "rb") as f:
        return f.read()


def install_mapi(emu, version: str = "97") -> None:
    """A version's MAPI in the system folder, as its setup installs it: MAPI32.DLL with its helper GAPI32.DLL, the
    Personal Folders store MSPST32.DLL, the Outlook Address Book CONTAB32.DLL, the Internet Mail service MINET32.DLL,
    MAPI's spooler MAPISP32.EXE, and for Outlook 97 and 98 the shared user interface WMSUI32.DLL with Exchange's
    client extension EMSUIX32.DLL, which hold MAPI's dialogs. Outlook 2000's and 2002's MAPI is MSMAPI32.DLL, which
    the stub MAPI32.DLL loads. Outlook 2002 has no Internet Mail service or spooler program. Once a DLL is loaded, every module's imports from it link to it."""
    from .filesystem import system_directory

    folder = system_directory(emu).upper()
    libraries = emu.__dict__.setdefault("libraries", {})
    for name in MAPI_FILES[version]:
        data = read(version, name)
        # Wherever an earlier install put the file, so no older copy is left to be loaded instead.
        for key in [key for key in emu.files if key.upper().endswith("\\" + name)]:
            emu.files[key] = bytearray(data)
        emu.files[folder + "\\" + name] = bytearray(data)
        libraries[name] = path(version, name)
    if version != "2002":
        emu.files[folder + "\\MAPISP32.EXE"] = bytearray(read(version, "MAPISP32.EXE"))
        emu.__dict__.setdefault("programs", set()).add("MAPISP32.EXE")
    if version == "2002":
        install_mso()
    if version in MAPI_FOLDERS:
        from . import registry

        for name in MAPI_FILES[version][1:]:
            emu.files[MAPI_FOLDERS[version] + "\\" + name] = bytearray(read(version, name))
        registry.import_registration(emu, OUTLOOK2000_KEYS, {"<mapi folder>": MAPI_FOLDERS[version]})


def emulator(version: str = "97"):
    """A machine with a version's Windows Messaging installed and nothing else of Outlook's: its MAPI (install_mapi),
    the run-time libraries its CD installs with it, and the MAPISVC.INF its setup writes. The program it holds is
    the version's Inbox Repair Tool, which MAPI doesn't depend on: a program calls MAPI in it as any client does."""
    from .emu import Emulator

    program = scanpst_exe(version)
    emu = Emulator(data=program)
    # After the machine: making it imports these modules in the order they depend on each other.
    from . import mapisvc, registry
    from .filesystem import system_directory

    # MAPI's runs, of hundreds of millions of blocks, run uncounted, as Outlook's do (emu.BLOCKS_PER_STUB_CALL).
    emu.uncounted_over = 20_000_000
    folder = system_directory(emu).upper()
    emu.module_path = (folder + "\\SCANPST.EXE").encode()
    emu.files[folder + "\\SCANPST.EXE"] = bytearray(program)
    registry.install_windows_keys(emu)
    libraries = emu.__dict__.setdefault("libraries", {})
    for name in RUNTIME[version]:
        emu.files[folder + "\\" + name] = bytearray(read(version, name))
        libraries[name] = path(version, name)
    if version in SETUP_TABLE:
        mapisvc.install_inf(emu, mapisvc.build_inf(read(version, SETUP_TABLE[version]).decode("cp1252")))
    else:
        emu.files[mapisvc.inf_path(emu)] = bytearray(read(version, "MAPISVC.INF"))
    install_mapi(emu, version)
    emu.windows_fpu()
    emu.hardware_exceptions = True
    return emu


def scanpst_exe(version: str = "97") -> bytes:
    """A version's Inbox Repair Tool, SCANPST.EXE."""
    return read(version, "SCANPST.EXE")
