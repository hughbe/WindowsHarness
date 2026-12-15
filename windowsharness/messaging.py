"""Windows Messaging, MAPI and its Personal Folders provider, as each version of Outlook installs it.

Each version's files come from its own CD image, checked against their SHA-256 and cached the first time:

| Version | MSPST32.DLL | Where on the CD | CD image |
|---|---|---|---|
| 97 | 5.0.1457.3 | `Office/WMS/WinNT` | OUTLOOK97_ISO, or `binary.py`'s default |
| 98 | 5.5.2175.1 | `EN/OL98/MPINT.CAB`, `MPINT_2S.CAB` and `MPINT_3S.CAB`, which hold the cabinet set `mpint_1.cab` to `mpint_3.cab` | OUTLOOK98_ISO, or `OUTLOOK98.ISO` in the cache |

Outlook 98's MAPI32.DLL, GAPI32.DLL and SCANPST.EXE are 5.5.2174.0. Extracting them needs `bsdtar` and `cabextract`.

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

VERSIONS = ("97", "98")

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

# Outlook 97's Inbox Repair Tool, which binary.py doesn't list.
OUTLOOK97_SCANPST = ("Office/WMS/WinNT/scanpst.exe", "292ee2b4bd46838ed4fc4e5e60acdcf24d4c558f021c65583626b010af9fd6e0")
# Outlook 97's names in binary.py's cache: its CD has a Windows 95 and an NT copy of these two, and setup installs NT's.
OUTLOOK97_CACHED = {"WMSUI32.DLL": "WMSUI32NT.DLL", "EMSUIX32.DLL": "EMSUIX32NT.DLL"}

MAPI_FILES = ("MAPI32.DLL", "GAPI32.DLL", "MSPST32.DLL", "CONTAB32.DLL", "MINET32.DLL")
SHARED_UI = ("WMSUI32.DLL", "EMSUIX32.DLL")
# The run-time libraries each version's MAPI imports, from the same CD: Outlook 97's CONTAB32.DLL imports MSVCRT40.DLL.
RUNTIME = {"97": ("MSVCRT.DLL", "MSVCRT40.DLL"), "98": ("MSVCRT.DLL",)}
# The setup table whose AddMapiSvcLine lines make each version's MAPISVC.INF.
SETUP_TABLE = {"97": "OUTLOOK.STF", "98": "MPINT.STF"}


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
    raise ValueError(f"Outlook {version} isn't known: one of {', '.join(VERSIONS)}")


def read(version: str, name: str) -> bytes:
    with open(path(version, name), "rb") as f:
        return f.read()


def install_mapi(emu, version: str = "97") -> None:
    """A version's MAPI in the system folder, as its setup installs it: MAPI32.DLL with its helper GAPI32.DLL, the
    Personal Folders store MSPST32.DLL, the Outlook Address Book CONTAB32.DLL, the Internet Mail service MINET32.DLL,
    MAPI's spooler MAPISP32.EXE, and the shared user interface WMSUI32.DLL with Exchange's client extension
    EMSUIX32.DLL, which hold MAPI's dialogs. Once MAPI32.DLL is loaded, every module's imports from it link to it."""
    from .filesystem import system_directory

    folder = system_directory(emu).upper()
    libraries = emu.__dict__.setdefault("libraries", {})
    for name in MAPI_FILES + SHARED_UI:
        data = read(version, name)
        # Wherever an earlier install put the file, so no older copy is left to be loaded instead.
        for key in [key for key in emu.files if key.upper().endswith("\\" + name)]:
            emu.files[key] = bytearray(data)
        emu.files[folder + "\\" + name] = bytearray(data)
        libraries[name] = path(version, name)
    emu.files[folder + "\\MAPISP32.EXE"] = bytearray(read(version, "MAPISP32.EXE"))
    emu.__dict__.setdefault("programs", set()).add("MAPISP32.EXE")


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
    mapisvc.install_inf(emu, mapisvc.build_inf(read(version, SETUP_TABLE[version]).decode("cp1252")))
    install_mapi(emu, version)
    emu.windows_fpu()
    emu.hardware_exceptions = True
    return emu


def scanpst_exe(version: str = "97") -> bytes:
    """A version's Inbox Repair Tool, SCANPST.EXE."""
    return read(version, "SCANPST.EXE")
