"""Windows Messaging, MAPI and its Personal Folders provider, as each version of Outlook installs it.

Each version's files come from its own CD image, checked against their SHA-256 and cached the first time:

| Version | MSPST32.DLL | Where on the CD | CD image |
|---|---|---|---|
| 97 | 5.0.1457.3 | `Office/WMS/WinNT` | OUTLOOK97_ISO, or `binary.py`'s default |
| 98 | 5.5.2175.1 | `EN/OL98/MPINT.CAB`, `MPINT_2S.CAB` and `MPINT_3S.CAB`, which hold the cabinet set `mpint_1.cab` to `mpint_3.cab` | OUTLOOK98_ISO, or `OUTLOOK98.ISO` in the cache |
| 2000 | 5.5.2817.0 | `PFILES/COMMON/SYSTEM/MAPI/1033` and its `NT` folder, uncompressed | OUTLOOK2000_ISO, or the disc's place under `~/Downloads/Outlook` |
| 2002 | 10.0.2623 | `OFFICE1.CAB`, the cabinet `OUTLOOK.MSI` installs from, and `FILES/OSP/1033/OSP1.CAB` for the run-time library | OUTLOOK2002_ISO, or `OUTLOOK2002.ISO` in the cache |
| 2003 | 11.0.5604 | `L2561403.CAB`, `O1561403.CAB` for MSO.DLL, and for the run-time library the merge module `MSDE/MSM/msvcrt.msm` in `MSDE2000/MSDE2KS3.EXE` | OUTLOOK2003_ISO, or `OUTLOOK2003.ISO` in the cache |
| 2007 | 12.0.4518.1014 | `Ultimater.WW/UltrWW.cab`, `Outlook.en-us/OutlkLR.cab` for the English MSMAPI32.DLL and MAPIR.DLL, and `Office.en-us/msvcr80.dll` | OUTLOOK2007_ISO, or `OUTLOOK2007.ISO` in the cache |
| 2010 | 14.0.4760.1000 | `ProPlus.WW/ProPsWW.cab` and `ProPsWW2.cab`, and `Outlook.en-us/OutlkLR.cab` for the English MSMAPI32.DLL and MAPIR.DLL | OUTLOOK2010_ISO, or `OUTLOOK2010.ISO` in the cache |
| 2013 | 15.0.4420.1017 | `ProPlus.WW/propsww.cab` and `propsww2.cab`, and `outlook.en-us/outlklr.cab` for the English MSMAPI32.DLL and MAPIR.DLL | OUTLOOK2013_ISO, or `OUTLOOK2013.ISO` in the cache |

Outlook 98's MAPI32.DLL, GAPI32.DLL and SCANPST.EXE are 5.5.2174.0. Extracting them needs `bsdtar` and `cabextract`.

Outlook 2000's MAPI is MSMAPI32.DLL 5.5.2814.0, which MSPST32.DLL imports. MAPI32.DLL is the MAPI stub, 1.0.2518.0,
which loads the mail client's MAPI named in the registry. Its SCANPST.EXE is 5.5.2174.0, as Outlook 98's is.
OUTLOOK2000_ISO may name an image of raw sectors, such as an MDF, as well as an ISO.

Outlook 2002's MAPI is MSMAPI32.DLL 10.0.2625, which a later MAPI stub, MAPI32.DLL 1.0.2536.0, loads. It has no
Internet Mail service or spooler program of its own, and its CD has the same SCANPST.EXE as Outlook 2000's. Its
MSPST32.DLL, MSMAPI32.DLL and CONTAB32.DLL delay-load Office's MSO.DLL 10.0, which is installed with them.
OUTLOOK2002_ISO may also name an MDF.

Outlook 2003's MAPI is MSMAPI32.DLL 11.0.5601, which the same MAPI stub as Outlook 2002's loads, from the folder
`COMMON FILES\SYSTEM\MSMAPI\1033`. Its MSPST32.DLL is the first to write Unicode PSTs as well as ANSI ones. Its Inbox
Repair Tool is a new program, SCANPST.EXE 11.0.5510, which repairs ANSI files with SCNPST32.DLL and Unicode files with
SCNPST64.DLL. Its MAPI, MSPST32.DLL and the repair DLLs delay-load Office's MSO.DLL 11.0. The DVD has no MSVCRT.DLL
of its own for Office: the one in the SQL Server desktop engine's run-time merge module is the same file as Outlook
2000's and 2002's, MSVCRT.DLL 6.00.8397.0. To copy a message, its MAPI loads Outlook's RTFHTML.DLL, from the folder
that the App Paths key for OUTLOOK.EXE names.

Outlook 2007's MAPI is OLMAPI32.DLL 12.0.4518.1014, in Office's own folder, `MICROSOFT OFFICE\OFFICE12`, with
MSPST32.DLL and its new PSTPRX32.DLL. Its setup points the mail client's DLLPathEx at OLMAPI32.DLL, so the MAPI stub
loads it directly; MSMAPI32.DLL in `COMMON FILES\SYSTEM\MSMAPI\1033` is a small loader for programs that load
MSMAPI32.DLL by name. The DVD has no MAPI stub, which Windows XP has, so Outlook 2007 gets Outlook 2003's, the same
MAPI32.DLL 1.0.2536.0 as Windows XP's, and needs OUTLOOK2003_ISO. Its files use the Visual C++ 2005 run-time library,
MSVCR80.DLL 8.0.50727.42. Setup installs no MAPISVC.INF: OLMAPI32.DLL writes the services it knows into the file.

Outlook 2010's MAPI is laid out as Outlook 2007's is, in `MICROSOFT OFFICE\OFFICE14`, and its setup publishes
OLMAPI32.DLL and MSMAPI32.DLL under a new category. The DVD is Office 2010 Professional Plus with Service Pack 2, whose
cabinets hold the first release's files, 14.0.4760.1000; the service pack is in `Updates` as patches, which the
harness doesn't apply. Its files use the Visual C++ 2008 run-time library, MSVCR90.DLL and MSVCP90.DLL 9.0.30729.4148,
in the builds that Office installs beside its own files (`nosxs_`), which don't need a side-by-side manifest. Like
Outlook 2007, it needs OUTLOOK2003_ISO for the MAPI stub. OLMAPI32.DLL asks MSO.DLL for the folder that holds
MAPISVC.INF, and MSO loads its resources for that: MSORES.DLL and OFFICE.ODF from `ProPsWW2.cab`, and the English
MSOINTL.DLL from `Office.en-us/OfficeLR.cab`. MSO also loads Windows XP's UXTHEME.DLL, which the harness emulates
with the Windows Classic theme selected (user32.py), since no Outlook image has it.

Outlook 2013's MAPI is laid out as Outlook 2010's is, in `MICROSOFT OFFICE\OFFICE15`. The DVD is the 32-bit Office
2013 Professional Plus with its first release's files, 15.0.4420.1017; the patches in `updates` aren't applied. Its
files use the Visual C++ 2010 run-time library, MSVCR100.DLL and MSVCP100.DLL 10.0.40219.1. Outlook's converter
between RTF and HTML is now OUTLMIME.DLL, which OLMAPI32.DLL delay-loads, and its Inbox Repair Tool has a third DLL,
SCNPST64C.DLL. MSO.DLL loads its English resources, MSOINTL.DLL, from `MICROSOFT SHARED\OFFICE15\1033`.

Office 2013's MSO.DLL checks with Windows Installer that Office is installed before it starts. The machine records
Office 2013 Professional Plus and its English language pack as installed products (msi.install_product), with the
components and features MSO asks about, the qualified component for MSOINTL.DLL, and the on-demand entry the
language pack publishes for it. Without the version of the last Office installed
(`Office\15.0\Common\ProductVersion`), MSO starts Office's setup to repair Office, so the machine has that too.
MSO also starts Windows 7's graphics libraries: Direct2D, DirectWrite and DXGI (directx.py), GDI+ 1.1 (gdiplus.py)
and the Desktop Window Manager's library (user32.py). No Outlook image has them, so the harness stands in for them.

Office 2007 needs Windows XP with Service Pack 2, and its MSO.DLL and MAPI call functions that Windows NT 4.0 doesn't
have, so its machine reports that Windows (winapi.report_windows). Office 2010 needs Service Pack 3, and Office
2013 needs Windows 7 with Service Pack 1.

Outlook 2002 to 2013 need Internet Explorer 5.01 or later. Each gets Internet Explorer 5.01's MLang and Outlook
Express MIME library (INETCOMM.DLL) with the files they need, from the Outlook 2002 CD's Office System Pack
(`FILES/OSP/1033`), so each needs OUTLOOK2002_ISO. MLang registers itself with its own DllRegisterServer.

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

VERSIONS = ("97", "98", "2000", "2002", "2003", "2007", "2010", "2013")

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

OUTLOOK2000_ISO = os.environ.get("OUTLOOK2000_ISO", os.path.expanduser(
    "~/Downloads/Outlook/Outlook 2000/1999-05_X04-85647_X04-85647_MSOUTLK9/image/MSOUTLK9.mdf"))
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
    # Office's shared library, which MSPST32.DLL, MSMAPI32.DLL and CONTAB32.DLL delay-load.
    "MSO.DLL": (_O2K2_OFFICE, "MSO.DLL", "14b7a79ad2cd96524671f8a63d63ed665253efcf02da74a814fec83f33225134"),
}

OUTLOOK2003_ISO = os.environ.get("OUTLOOK2003_ISO", os.path.join(binary.CACHE_DIR, "OUTLOOK2003.ISO"))
# Outlook 2003's files: the name they're installed under, the cabinet on the DVD and the name in it, and their SHA-256.
_O2K3_OUTLOOK, _O2K3_OFFICE = "L2561403.CAB", "O1561403.CAB"
OUTLOOK2003_FILES: Dict[str, Tuple[str, str, str]] = {
    "MAPI32.DLL": (_O2K3_OUTLOOK, "MAPI32.DLL_0002_1033",
                   "f1e98d456adfcfec3fa4942d73aa2fa8ffe4c8bc43c66dffb3a05c172386aa51"),
    "MSMAPI32.DLL": (_O2K3_OUTLOOK, "MSMAPI32.DLL_0001_1033",
                     "cbedcb2facb4b304a6006ebc4e948e327a27890e29b6a36ca00df8f9a300cd53"),
    "GAPI32.DLL": (_O2K3_OUTLOOK, "GAPI32.DLL_0001_1033",
                   "9d0e7b948839e5be94f15f005a8527c4846b1be98dc608a21e1a949809a9b022"),
    "MSPST32.DLL": (_O2K3_OUTLOOK, "MSPST32.DLL_0004_1033",
                    "11c8ffe09024a51b6cdf05be33216dba6ab140bc19ced9dddeddc2174c3ad908"),
    "CONTAB32.DLL": (_O2K3_OUTLOOK, "CONTAB32.DLL_1033",
                     "4a908ec5d3ea88dfc3bec1977219deb2fd1e4f0e4626cb8719040120f41b6a96"),
    "SCANPST.EXE": (_O2K3_OUTLOOK, "SCANPST.EXE_0002_1033",
                    "67195face7a655833e4ab335a6a55928167da23015f82c0b3a9f392d1e426a69"),
    "SCNPST32.DLL": (_O2K3_OUTLOOK, "SCNPST32.DLL_1033",
                     "0263bb62ec641bfc4f720ff6e21449d84c950b05756edccac6fec007535cba16"),
    "SCNPST64.DLL": (_O2K3_OUTLOOK, "SCNPST64.DLL_1033",
                     "eaa5edd49145f092f68da7195bcd4b004223e41a7c2379bc417b56489be4f127"),
    "MAPISVC.INF": (_O2K3_OUTLOOK, "MAPISVC.INF_0001_1033",
                    "8b83ff4a7fd2a56896f18d0c4e3fe35afee98f9ff8f51fb3bcef77f757fb53da"),
    "MSO.DLL": (_O2K3_OFFICE, "MSO.DLL", "3dedffbaa82c9e83565f689f352e9cae92c3cb8ed66179e4abf8a5385db2ef76"),
    # MAPI's resources: its strings and dialogs.
    "MAPIR.DLL": (_O2K3_OUTLOOK, "MAPIR.DLL_1033", "c18b7f8f99d7e0646508a71e159a7bb25ce97130e20f72f15334eb786365bcf8"),
    # Outlook's converter between RTF and HTML, which MAPI loads from Outlook's folder to copy a message.
    "RTFHTML.DLL": (_O2K3_OUTLOOK, "RTFHTML.DLL", "381afb2011307a72aa8cd846f3df6737e6c7c7f1d464160f2e0c10cdbd2be4cc"),
}
OUTLOOK2007_ISO = os.environ.get("OUTLOOK2007_ISO", os.path.join(binary.CACHE_DIR, "OUTLOOK2007.ISO"))
# Outlook 2007's files: the name they're installed under, where they are on the DVD, the cabinet member or None for a
# plain file, and their SHA-256.
_O2K7_OFFICE, _O2K7_ENGLISH = "Ultimater.WW/UltrWW.cab", "Outlook.en-us/OutlkLR.cab"
OUTLOOK2007_FILES: Dict[str, Tuple[str, object, str]] = {
    "OLMAPI32.DLL": (_O2K7_OFFICE, "OLMAPI32.DLL", "5e293a295020126536996ed8340f0be5605d38b3d9e8325069a6c087cf1c9b7d"),
    "MSPST32.DLL": (_O2K7_OFFICE, "MSPST32.DLL_0004", "0f03321f3582b803271adbf2441212e6983d7e02d09257e870c912fca91a5003"),
    "PSTPRX32.DLL": (_O2K7_OFFICE, "PSTPRX32.DLL", "0483f93d3264ade4bf90b9682ecf728dbb65d5b5c3c6570ccffe5abbd302a8b5"),
    "CONTAB32.DLL": (_O2K7_OFFICE, "CONTAB32.DLL", "4663ef81495b10a27407a90eb99934011d81d686e90ecb89c3ea2145a75ca8c5"),
    "SCANPST.EXE": (_O2K7_OFFICE, "SCANPST.EXE_0002", "55b58eedd0f7cb14c3e164769ea2221adf92f8fcc36761bfa5cde28b73849f6e"),
    "SCNPST32.DLL": (_O2K7_OFFICE, "SCNPST32.DLL", "964cbd00cb1029a4297639c7a8db6a2514cc35609ec947b0f979a46b4262c64f"),
    "SCNPST64.DLL": (_O2K7_OFFICE, "SCNPST64.DLL", "ff70ac48475103d8e533ea32e63426a1579ca6ddadcb97f4cf185e6ba16f1d56"),
    "RTFHTML.DLL": (_O2K7_OFFICE, "RTFHTML.DLL", "bb349b4829bd0fe10fc668c353aef981d107be5abe9a17524edffd254d1d7852"),
    # Outlook's security library, which MSPST32.DLL delay-loads.
    "EXSEC32.DLL": (_O2K7_OFFICE, "EXSEC32.DLL_0001", "467e49430e9696b94739494b5cd5b5aa4d94e6941266598cffbc1029718c4810"),
    "MSO.DLL": (_O2K7_OFFICE, "MSO.DLL", "8c20c23e968553a501edcb78d4c61e8d45febc0dee34eef53b00a7cbd43c29af"),
    "MSMAPI32.DLL": (_O2K7_ENGLISH, "MSMAPI32.DLL_0001_1033",
                     "be053d2653806ea97b5c8a35c8e6fe21de1c475036bb1ce76ed947438e58fe71"),
    "MAPIR.DLL": (_O2K7_ENGLISH, "MAPIR.DLL_1033", "977f436417936a4f3eccc9061801d539f5fd8a48848015558840ea0105785d85"),
    "MSVCR80.DLL": ("Office.en-us/msvcr80.dll", None, "120cd25f5d6002ffd9069cf9550bc16c682bcd3323053b95146e7cd3ba2215ac"),
}
# Office 2007's folder, and the keys its setup writes: App Paths' entry for OUTLOOK.EXE, and the mail client whose
# MAPI is OLMAPI32.DLL.
OUTLOOK2007_FOLDER = "C:\\PROGRAM FILES\\MICROSOFT OFFICE\\OFFICE12"
OUTLOOK2007_KEYS = """REGEDIT4

[HKEY_LOCAL_MACHINE\\SOFTWARE\\Microsoft\\Windows\\CurrentVersion\\App Paths\\OUTLOOK.EXE]
@="<outlook folder>\\\\OUTLOOK.EXE"
"Path"="<outlook folder>\\\\"

[HKEY_LOCAL_MACHINE\\SOFTWARE\\Clients\\Mail]
@="Microsoft Outlook"

[HKEY_LOCAL_MACHINE\\SOFTWARE\\Clients\\Mail\\Microsoft Outlook]
@="Microsoft Outlook"
"DLLPath"="mapi32.dll"
"DLLPathEx"="<outlook folder>\\\\OLMAPI32.DLL"
"""
# The components that Office 2007's packages publish whose files the harness installs: category, qualifier, and the
# file's path. MAPI finds its files through Windows Installer.
OUTLOOK2007_MAPI_FOLDER = "C:\\PROGRAM FILES\\COMMON FILES\\SYSTEM\\MSMAPI\\1033"
OUTLOOK2007_COMPONENTS = (
    ("{CC29EA4B-7BC2-11D1-A921-00A0C91E2AA2}", "olmapi32.dll", OUTLOOK2007_FOLDER + "\\OLMAPI32.DLL"),
    ("{CC29EA4B-7BC2-11D1-A921-00A0C91E2AA2}", "1033\\msmapi32.dll", OUTLOOK2007_MAPI_FOLDER + "\\MSMAPI32.DLL"),
    ("{FF1D0740-D227-11D1-A4B0-006008AF820E}", "1033\\NT", OUTLOOK2007_MAPI_FOLDER + "\\MSMAPI32.DLL"),
    ("{FF1D0740-D227-11D1-A4B0-006008AF820E}", "1033\\95", OUTLOOK2007_MAPI_FOLDER + "\\MSMAPI32.DLL"),
    ("{6485D262-C2AC-11D1-AD3E-10A0C911C9C0}", "MSPST.DLL", OUTLOOK2007_FOLDER + "\\MSPST32.DLL"),
    ("{6485D262-C2AC-11D1-AD3E-10A0C911C9C0}", "PSTPRX.DLL", OUTLOOK2007_FOLDER + "\\PSTPRX32.DLL"),
    ("{6485D266-C2AC-11D1-AD3E-10A0C911C9C0}", "CONTAB.DLL", OUTLOOK2007_FOLDER + "\\CONTAB32.DLL"),
    ("{6485D25E-C2AC-11D1-AD3E-00A0C911C9C0}", "MAPIUtilities", OUTLOOK2007_FOLDER + "\\SCANPST.EXE"),
    ("{8185F2D0-5C71-4AB2-A9BF-CD5574A32255}", "1033", OUTLOOK2007_FOLDER + "\\1033\\MAPIR.DLL"),
    ("{8185F2D0-5C71-4AB2-A9BF-CD5574A32255}", "1033\\mapir.dll", OUTLOOK2007_FOLDER + "\\1033\\MAPIR.DLL"),
)
# Where each of Outlook 2007's files goes. The MAPI stub comes from Outlook 2003's DVD.
OUTLOOK2007_PLACES = {
    "OLMAPI32.DLL": OUTLOOK2007_FOLDER, "MSPST32.DLL": OUTLOOK2007_FOLDER, "PSTPRX32.DLL": OUTLOOK2007_FOLDER,
    "CONTAB32.DLL": OUTLOOK2007_FOLDER, "RTFHTML.DLL": OUTLOOK2007_FOLDER, "EXSEC32.DLL": OUTLOOK2007_FOLDER,
    "SCNPST32.DLL": OUTLOOK2007_FOLDER, "SCNPST64.DLL": OUTLOOK2007_FOLDER,
    "MSMAPI32.DLL": OUTLOOK2007_MAPI_FOLDER, "MAPIR.DLL": OUTLOOK2007_FOLDER + "\\1033",
}

OUTLOOK2010_ISO = os.environ.get("OUTLOOK2010_ISO", os.path.join(binary.CACHE_DIR, "OUTLOOK2010.ISO"))
# Outlook 2010's files: the name they're installed under, where they are on the DVD, the cabinet member, and their
# SHA-256.
_O2K10_OFFICE, _O2K10_OFFICE2 = "ProPlus.WW/ProPsWW.cab", "ProPlus.WW/ProPsWW2.cab"
_O2K10_ENGLISH = "Outlook.en-us/OutlkLR.cab"
_O2K10_OFFICE_ENGLISH = "Office.en-us/OfficeLR.cab"
_VC90 = ".AA2EBBCC_4E3B_3442_865E_7BB3E9F45F0C"
OUTLOOK2010_FILES: Dict[str, Tuple[str, str, str]] = {
    "OLMAPI32.DLL": (_O2K10_OFFICE2, "OLMAPI32.DLL", "f6e0da2f92573ac47a24dbbaec2fdf238d434f74f400a73ec1db46fdfea5ad70"),
    "MSPST32.DLL": (_O2K10_OFFICE, "MSPST32.DLL_0004",
                    "306bfe1b22b566841f87c814d9ccd6645d412489139acc133f7b3d11e594c93b"),
    "PSTPRX32.DLL": (_O2K10_OFFICE2, "PSTPRX32.DLL", "efeaa99a97c8e0a50e87264d6f19354f99769d5aa16983988c59ec90b3f8fc08"),
    "CONTAB32.DLL": (_O2K10_OFFICE2, "CONTAB32.DLL", "dc2735e8e166016673bc05cb2411aeefe021b9e9d75ca807a515979a83a46005"),
    "SCANPST.EXE": (_O2K10_OFFICE2, "SCANPST.EXE_0002",
                    "da88c02ae96dd7981191c01ab0946ad1b236a804bfc5bd0b6826ff5ed96fa8f9"),
    "SCNPST32.DLL": (_O2K10_OFFICE, "SCNPST32.DLL", "4acdb4af8bcc0607c6aafbdac9dbeb6c0e467a5abc43cdca32186476c23eafa7"),
    "SCNPST64.DLL": (_O2K10_OFFICE, "SCNPST64.DLL", "dffa104acf34f4c413019db262ec9f9f6d69ab9d0b9f48b2a31262786f48ad4b"),
    "RTFHTML.DLL": (_O2K10_OFFICE, "RTFHTML.DLL", "c45035eb1ee0221ff1d4d1faf0fb15950e8f8562c3c8f17bf3c0a3aadc452829"),
    "EXSEC32.DLL": (_O2K10_OFFICE, "EXSEC32.DLL_0001",
                    "a38e057c9b4cc0dbb6ab553497af297fa7870c94d4b5e2a67ddd4094ae36a7da"),
    "MSO.DLL": (_O2K10_OFFICE2, "MSO.DLL.x86", "8dc5e4c4b5d2a738ae53610721116806b4a1a95a0d7f362cd873f59f7c7810ca"),
    # Office's shared resources, which MSO.DLL loads from its own folder. OLMAPI32 finds the folders it keeps
    # MAPISVC.INF in through MSO, which reads their names from here.
    "MSORES.DLL": (_O2K10_OFFICE2, "MSORES.DLL", "4fdaabb819e3fb72706271ea698ca4b53bc8cb9fd74df0201469f14f025431d4"),
    # MSO.DLL's English resources, which it loads from its 1033 folder.
    "MSOINTL.DLL": (_O2K10_OFFICE_ENGLISH, "MSOINTL.DLL.x86.1033",
                    "1ea76681e4a5117a13bfc0163aba3cc85c1339d3312b8d62b2eb71c4c0f292b7"),
    # Office's culture data (number, date and sorting rules), which MSO.DLL loads from its Cultures folder.
    "OFFICE.ODF": (_O2K10_OFFICE2, "OFFICE.ODF", "b869e98960b4ee8c420dcda26c949d35e3cc9f4f947372f4611f14201e5cc31b"),
    "MSMAPI32.DLL": (_O2K10_ENGLISH, "MSMAPI32.DLL_0001_1033",
                     "fd742a301afe82a885e915ee17f0496b0464ecca6cf759030a74c953b7b48321"),
    "MAPIR.DLL": (_O2K10_ENGLISH, "MAPIR.DLL_1033", "a0407c278d13ecdc03d3d83753c9cb4ad2172022f437b7e90cbf29154eb6ffad"),
    "MSVCR90.DLL": (_O2K10_OFFICE, "nosxs_msvcr90.dll" + _VC90,
                    "e16bc9b66642151de612ee045c2810ca6146975015bd9679a354567f56da2099"),
    "MSVCP90.DLL": (_O2K10_OFFICE2, "nosxs_msvcp90.dll" + _VC90,
                    "4608beedd8cf9c3fc5ab03716b4ab6f01c7b7d65a7c072af04f514ffb0e02d01"),
}
# Office 2010's folder, with the same keys as Office 2007's, and the components its packages publish.
OUTLOOK2010_FOLDER = "C:\\PROGRAM FILES\\MICROSOFT OFFICE\\OFFICE14"
OUTLOOK2010_COMPONENTS = (
    ("{FE56DB90-29C0-449D-BECC-05507A7CA813}", "olmapi32.dll", OUTLOOK2010_FOLDER + "\\OLMAPI32.DLL"),
    ("{FE56DB90-29C0-449D-BECC-05507A7CA813}", "1033\\msmapi32.dll", OUTLOOK2007_MAPI_FOLDER + "\\MSMAPI32.DLL"),
    ("{FF1D0740-D227-11D1-A4B0-006008AF820E}", "1033\\NT", OUTLOOK2007_MAPI_FOLDER + "\\MSMAPI32.DLL"),
    ("{FF1D0740-D227-11D1-A4B0-006008AF820E}", "1033\\95", OUTLOOK2007_MAPI_FOLDER + "\\MSMAPI32.DLL"),
    ("{6485D262-C2AC-11D1-AD3E-10A0C911C9C0}", "MSPST.DLL", OUTLOOK2010_FOLDER + "\\MSPST32.DLL"),
    ("{6485D262-C2AC-11D1-AD3E-10A0C911C9C0}", "PSTPRX.DLL", OUTLOOK2010_FOLDER + "\\PSTPRX32.DLL"),
    ("{6485D266-C2AC-11D1-AD3E-10A0C911C9C0}", "CONTAB.DLL", OUTLOOK2010_FOLDER + "\\CONTAB32.DLL"),
    ("{6485D25E-C2AC-11D1-AD3E-00A0C911C9C0}", "MAPIUtilities", OUTLOOK2010_FOLDER + "\\SCANPST.EXE"),
    ("{8185F2D0-5C71-4AB2-A9BF-CD5574A32255}", "1033", OUTLOOK2010_FOLDER + "\\1033\\MAPIR.DLL"),
    ("{8185F2D0-5C71-4AB2-A9BF-CD5574A32255}", "1033\\mapir.dll", OUTLOOK2010_FOLDER + "\\1033\\MAPIR.DLL"),
)
OUTLOOK2010_PLACES = {name: where.replace(OUTLOOK2007_FOLDER, OUTLOOK2010_FOLDER)
                      for name, where in OUTLOOK2007_PLACES.items()}

OUTLOOK2013_ISO = os.environ.get("OUTLOOK2013_ISO", os.path.join(binary.CACHE_DIR, "OUTLOOK2013.ISO"))
# Outlook 2013's files: the name they're installed under, where they are on the DVD, the cabinet member, and their
# SHA-256.
_O2K13_OFFICE, _O2K13_OFFICE2 = "ProPlus.WW/propsww.cab", "ProPlus.WW/propsww2.cab"
_O2K13_ENGLISH, _O2K13_OFFICE_ENGLISH = "outlook.en-us/outlklr.cab", "office.en-us/officelr.cab"
_VC100 = ".AFA96EB4_FA9F_335C_A7CB_36079407553D"
OUTLOOK2013_FILES: Dict[str, Tuple[str, str, str]] = {
    "OLMAPI32.DLL": (_O2K13_OFFICE2, "OLMAPI32.DLL", "8e91978a8a0d8a87c444337a0157b2bb446dff4dbc2d3ce4158ebf7f3bc04ca9"),
    "MSPST32.DLL": (_O2K13_OFFICE2, "MSPST32.DLL_0004",
                    "dc3578fdc9789f4a8ee0c595f86e28af98d38dd5483d7ed41836fe570bd140a7"),
    "PSTPRX32.DLL": (_O2K13_OFFICE, "PSTPRX32.DLL", "c11ae48c7d59280ff165a7d63197b0815438c0e376d7b83327bd29919ecfde04"),
    "CONTAB32.DLL": (_O2K13_OFFICE2, "CONTAB32.DLL", "0ad2762a673edc23560225beb3b60bfc0d75dae35f0d132d325a2a55d3bb9918"),
    "SCANPST.EXE": (_O2K13_OFFICE2, "SCANPST.EXE_0002",
                    "cb7bb3955f7b7064f8d52c0f733742d44032cbfd5bc53fe9bf15496deee59b92"),
    "SCNPST32.DLL": (_O2K13_OFFICE2, "SCNPST32.DLL", "7a92c5f1be78d5ba87b1e886673868c0e1ada14f89ba3d82a252267e18dacf93"),
    "SCNPST64.DLL": (_O2K13_OFFICE2, "SCNPST64.DLL", "d085c94fe6f833149bc8aa30aa24ac572c0443f8125fc62a4eae7176ea4802bb"),
    "SCNPST64C.DLL": (_O2K13_OFFICE2, "SCNPST64C.DLL",
                      "81ce6fe38c2d2ebd9df77c43a3aef8cc08a63235892ba5f101073479ef6ae033"),
    # Outlook's converter between RTF and HTML, which OLMAPI32.DLL delay-loads.
    "OUTLMIME.DLL": (_O2K13_OFFICE2, "OUTLMIME.DLL", "7f5a688cab798775b995765aaec229fd0cf560d6dd1ed136181f472fa231a794"),
    "EXSEC32.DLL": (_O2K13_OFFICE2, "EXSEC32.DLL_0001",
                    "cd073cb233acc083c1db517a35b6c1e549f54a7066e33b4b6381f640984e9a28"),
    "MSO.DLL": (_O2K13_OFFICE2, "MSO.DLL.x86", "0c3da55959dba6f3ab43d7c854d791d4d49a74b4b2bdddef5b43be80f71631a0"),
    "MSORES.DLL": (_O2K13_OFFICE2, "MSORES.DLL", "2c7a3314a7c5637bbeeb74bab6db639733d08de6d60d9f1fa35b0b848ebb8015"),
    "MSOINTL.DLL": (_O2K13_OFFICE_ENGLISH, "MSOINTL.DLL.x86.1033",
                    "34094553b4036e9ccb0b19168a392bd7d39b66f526110326d296924f14cd579f"),
    "OFFICE.ODF": (_O2K13_OFFICE2, "OFFICE.ODF", "d525582a8f70eaf18595dd5dc90c8e43447500bfa0ce1128db903564c1801a14"),
    "MSMAPI32.DLL": (_O2K13_ENGLISH, "MSMAPI32.DLL_0001_1033",
                     "b7b389df67c636c17cb9adf7938de4a88c54d2af6e4180dfbdddd138944fe78c"),
    "MAPIR.DLL": (_O2K13_ENGLISH, "MAPIR.DLL_1033", "a7147c06a9d266c817a7724b1b9e027e86c27b2c921d9bfe0ffb071491f97ea1"),
    "MSVCR100.DLL": (_O2K13_OFFICE, "F_CENTRAL_msvcr100_x86" + _VC100,
                     "60c06e0fa4449314da3a0a87c1a9d9577df99226f943637e06f61188e5862efa"),
    "MSVCP100.DLL": (_O2K13_OFFICE, "F_CENTRAL_msvcp100_x86" + _VC100,
                     "d769fafa2b3232de9fa7153212ba287f68e745257f1c00fafb511e7a02de7adf"),
}
# Office 2013's folder, with the same components as Office 2010's, and the English resources for MSO.DLL that the
# English language pack (`office.en-us/officemui.msi`) publishes as Global_Office_Intl.x86.1033.
OUTLOOK2013_FOLDER = "C:\\PROGRAM FILES\\MICROSOFT OFFICE\\OFFICE15"
OUTLOOK2013_MSOINTL = "C:\\PROGRAM FILES\\COMMON FILES\\MICROSOFT SHARED\\OFFICE15\\1033\\MSOINTL.DLL"
OUTLOOK2013_COMPONENTS = tuple((category, qualifier, where.replace(OUTLOOK2010_FOLDER, OUTLOOK2013_FOLDER))
                               for category, qualifier, where in OUTLOOK2010_COMPONENTS) + (
    ("{B0AFAE55-44A8-4B30-82DF-0E832B256C12}", "x86\\1033", OUTLOOK2013_MSOINTL),
)
# What the language pack publishes for Office's install on demand ("Gimme"): for MSO.DLL's English resources, the
# feature of Office that a program installs before it uses them (the row's AppData).
OUTLOOK2013_ON_DEMAND = (("{5D99B316-7DFC-4BCF-97B3-050068BB1431}", "{B0AFAE55-44A8-4B30-82DF-0E832B256C12},x86\\1033",
                          "ProductFiles"),)
# The English language pack's product code, its component for MSOINTL.DLL and the feature that holds it.
OUTLOOK2013_LANGUAGE_PRODUCT = "{90150000-006E-0409-0000-0000000FF1CE}"
OUTLOOK2013_LANGUAGE_COMPONENTS = {"{0CF733A4-6B7E-4EF3-BC87-B35591BDDAF4}": OUTLOOK2013_MSOINTL}
OUTLOOK2013_LANGUAGE_FEATURES = ("ProductFilesIntl_1033",)
# Office 2013 Professional Plus's product code, and components its package installs, with their key paths:
# Global_Office_Core.x86 (MSO.DLL), Global_Outlook_Core (OUTLOOK.EXE) and OLEO_Core. MSO.DLL looks up the product that
# installed Outlook's component when OLMAPI32.DLL starts it, and fails to start without one.
OUTLOOK2013_PRODUCT = "{90150000-0011-0000-0000-0000000FF1CE}"
OUTLOOK2013_PRODUCT_COMPONENTS = {
    "{9CC2CF5E-9A2E-41AC-AF95-432890A9659A}": "C:\\PROGRAM FILES\\COMMON FILES\\MICROSOFT SHARED\\OFFICE15\\MSO.DLL",
    "{E9E5CFFC-AFFE-4F83-A695-7734FA4775B9}": OUTLOOK2013_FOLDER + "\\OUTLOOK.EXE",
    # OLEO_Core: OFFICE.ODF, which MSO.DLL loads its language data from.
    "{080A94E3-1259-405C-A648-155E8DB6AB6C}":
        "C:\\PROGRAM FILES\\COMMON FILES\\MICROSOFT SHARED\\OFFICE15\\CULTURES\\OFFICE.ODF",
}
# What the package's Registry table writes for Global_Office_Core.x86: the version of Office that was installed last.
# MSO.DLL compares it with its own and starts Office's setup to bring the install up to date when they differ.
OUTLOOK2013_PRODUCT_KEYS = """REGEDIT4

[HKEY_LOCAL_MACHINE\\SOFTWARE\\Microsoft\\Office\\15.0\\Common\\ProductVersion]
"LastProduct"="15.0.4420.1017"
"""
# The features those components belong to (the package's FeatureComponents table), installed on the local disk.
OUTLOOK2013_FEATURES = ("ProductFiles", "OUTLOOKFiles")
OUTLOOK2013_PLACES = {**{name: where.replace(OUTLOOK2007_FOLDER, OUTLOOK2013_FOLDER)
                         for name, where in OUTLOOK2007_PLACES.items() if name != "RTFHTML.DLL"},
                      "OUTLMIME.DLL": OUTLOOK2013_FOLDER, "SCNPST64C.DLL": OUTLOOK2013_FOLDER}

# Internet Explorer's files that Outlook 2002's to 2010's MAPI use. Each needs Internet Explorer 5.01 or later,
# which the Outlook 2002 CD carries in its Office System Pack and Office 2003 and 2007 don't, so each gets Internet
# Explorer 5.01's:
# - MLang, the code page converter whose CMultiLanguage object Outlook 2003's RTFHTML.DLL uses, and its data;
# - INETCOMM.DLL, Outlook Express's MIME library, whose MimeOleCreateVirtualStream MSMAPI32 uses for a temporary
#   stream when it converts a large text value, with its resources (INETRES.DLL) and the libraries it needs
#   (MSOERT2.DLL, SHLWAPI.DLL).
# Each is (where it is on the CD, the cabinet member or None for a plain file, SHA-256). SHLWAPI.DLL is in IENT_1.CAB,
# the first of a set of cabinets that IENT_S1.CAB to IENT_S5.CAB hold one each.
_OSP_IE5 = "FILES/OSP/1033/IE5/EN/"
IE5_FILES = {
    "MLANG.DLL": ("FILES/OSP/1033/FILES/SYSTEM/MLANG.DLL", None,
                  "8f1da09cf24150ce9f3adadb96107e5db090d37ccfbf47e63932ce466526c10f"),
    "MLANG.DAT": ("FILES/OSP/1033/FILES/SYSTEM/MLANG.DAT", None,
                  "798c32ee059756b20b8d7aafc17c752d5a1224757f6e688420e2c78fd60ae4cc"),
    "INETCOMM.DLL": (_OSP_IE5 + "MAILNEWS.CAB", "inetcomm.dll",
                     "841d9ae758f9e9c5d84dcaf6b2bb54fc4848ea2ccbc99cddbd1524cf98484672"),
    "INETRES.DLL": (_OSP_IE5 + "MAILNEWS.CAB", "inetres.dll",
                    "1352efa4fb439f03d676e0846bd834cdea3434f910933c7d7043b51cbfe5b11b"),
    "MSOERT2.DLL": (_OSP_IE5 + "WAB.CAB", "msoert2.dll",
                    "d59e531f70cd38a632e29f309e3986105cf381fac53c4c35f07a3689dde2dbfb"),
    "SHLWAPI.DLL": (_OSP_IE5 + "IENT_S1.CAB", "SHLWAPI.DLL",
                    "3eaa0431c0fc4a0c8c68d0f34e27a8eca01e4b63a4dcdb1cadc21927a9c56920"),
}
# Outlook 2003's folder, and the keys its setup writes that lead MAPI to it: App Paths' entry for OUTLOOK.EXE, whose
# Path value is the folder.
OUTLOOK2003_FOLDER = "C:\\PROGRAM FILES\\MICROSOFT OFFICE\\OFFICE11"
OUTLOOK2003_KEYS = """REGEDIT4

[HKEY_LOCAL_MACHINE\\SOFTWARE\\Microsoft\\Windows\\CurrentVersion\\App Paths\\OUTLOOK.EXE]
@="<outlook folder>\\\\OUTLOOK.EXE"
"Path"="<outlook folder>\\\\"
"""
# The components of the MAPI folder that Office 2003's package publishes (its PublishComponent table) whose files the
# harness installs: category, qualifier and the component's key file. MAPI finds its files through Windows Installer.
OUTLOOK2003_COMPONENTS = (
    ("{FF1D0740-D227-11D1-A4B0-006008AF820E}", "1033\\NT", "MSMAPI32.DLL"),
    ("{FF1D0740-D227-11D1-A4B0-006008AF820E}", "1033\\95", "MSMAPI32.DLL"),
    ("{6485D262-C2AC-11D1-AD3E-10A0C911C9C0}", "1033\\NT", "MSPST32.DLL"),
    ("{6485D262-C2AC-11D1-AD3E-10A0C911C9C0}", "1033\\95", "MSPST32.DLL"),
    ("{6485D266-C2AC-11D1-AD3E-10A0C911C9C0}", "1033", "CONTAB32.DLL"),
    ("{473FF9A0-D659-11D1-A4B2-006008AF820E}", "1033", "MAPISVC.INF"),
    ("{6485D25E-C2AC-11D1-AD3E-00A0C911C9C0}", "1033", "SCANPST.EXE"),
    ("{8185F2D0-5C71-4AB2-A9BF-CD5574A32255}", "1033", "MAPIR.DLL"),
    ("{8185F2D0-5C71-4AB2-A9BF-CD5574A32255}", "1033\\mapir.dll", "MAPIR.DLL"),
)
# The run-time library: the installer, the merge module in it, the merge module's name for MSVCRT.DLL, and its SHA-256.
OUTLOOK2003_RUNTIME = ("MSDE2000/MSDE2KS3.EXE", "MSDE/MSM/msvcrt.msm",
                       "Global_VC_CRT_f0.51D569E0_8A28_11D2_B962_006097C4DE24",
                       "2d5670881a6d13a100e37da297f6eeb876f68b63073a28eb5d650625c60f9bf7")
# Where each version's setup puts MSO.DLL.
OFFICE_SHARED_FOLDERS = {"2002": "C:\\PROGRAM FILES\\COMMON FILES\\MICROSOFT SHARED\\OFFICE10",
                         "2003": "C:\\PROGRAM FILES\\COMMON FILES\\MICROSOFT SHARED\\OFFICE11",
                         "2007": "C:\\PROGRAM FILES\\COMMON FILES\\MICROSOFT SHARED\\OFFICE12",
                         "2010": "C:\\PROGRAM FILES\\COMMON FILES\\MICROSOFT SHARED\\OFFICE14",
                         "2013": "C:\\PROGRAM FILES\\COMMON FILES\\MICROSOFT SHARED\\OFFICE15"}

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
# Outlook 2003's setup uses a folder of its own, MSMAPI rather than MAPI.
OUTLOOK2003_MAPI_FOLDER = "C:\\PROGRAM FILES\\COMMON FILES\\SYSTEM\\MSMAPI\\1033"
MAPI_FOLDERS = {"2000": OUTLOOK2000_MAPI_FOLDER, "2002": OUTLOOK2002_MAPI_FOLDER, "2003": OUTLOOK2003_MAPI_FOLDER}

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
    "2003": ("MAPI32.DLL", "MSMAPI32.DLL", "GAPI32.DLL", "MSPST32.DLL", "CONTAB32.DLL", "MAPIR.DLL"),
    "2007": ("MAPI32.DLL", "OLMAPI32.DLL", "MSMAPI32.DLL", "MSPST32.DLL", "PSTPRX32.DLL", "CONTAB32.DLL", "MAPIR.DLL",
             "EXSEC32.DLL", "RTFHTML.DLL"),
    "2010": ("MAPI32.DLL", "OLMAPI32.DLL", "MSMAPI32.DLL", "MSPST32.DLL", "PSTPRX32.DLL", "CONTAB32.DLL", "MAPIR.DLL",
             "EXSEC32.DLL", "RTFHTML.DLL"),
    "2013": ("MAPI32.DLL", "OLMAPI32.DLL", "MSMAPI32.DLL", "MSPST32.DLL", "PSTPRX32.DLL", "CONTAB32.DLL", "MAPIR.DLL",
             "EXSEC32.DLL", "OUTLMIME.DLL"),
}
# The DLLs that hold each version's Inbox Repair Tool, beside SCANPST.EXE.
SCANPST_FILES = {"2003": ("SCNPST32.DLL", "SCNPST64.DLL"), "2007": ("SCNPST32.DLL", "SCNPST64.DLL"),
                 "2010": ("SCNPST32.DLL", "SCNPST64.DLL"), "2013": ("SCNPST32.DLL", "SCNPST64.DLL", "SCNPST64C.DLL")}
# The run-time libraries each version's MAPI imports, from the same CD: Outlook 97's CONTAB32.DLL imports MSVCRT40.DLL.
RUNTIME = {"97": ("MSVCRT.DLL", "MSVCRT40.DLL"), "98": ("MSVCRT.DLL",), "2000": ("MSVCRT.DLL",), "2002": ("MSVCRT.DLL",),
           "2003": ("MSVCRT.DLL",), "2007": ("MSVCR80.DLL",), "2010": ("MSVCR90.DLL", "MSVCP90.DLL"),
           "2013": ("MSVCR100.DLL", "MSVCP100.DLL")}
# The setup table whose AddMapiSvcLine lines make each version's MAPISVC.INF. Later versions' CDs have the file itself.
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


def plain_image(image: str, folder: str) -> str:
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
    image = plain_image(OUTLOOK2000_ISO, "outlook2000")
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
    image = plain_image(OUTLOOK2002_ISO, "outlook2002")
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


def _cabinet_in(data: bytes) -> bytes:
    """The cabinet a file holds, such as a merge module's stream: from its signature, for the size its header gives."""
    at = data.find(b"MSCF\0\0\0\0")
    if at < 0:
        raise RuntimeError("no cabinet found")
    return data[at:at + int.from_bytes(data[at + 8:at + 12], "little")]


def _extract_outlook2003() -> None:
    """Every file of Outlook 2003's that OUTLOOK2003_FILES lists, and its run-time library, into the cache."""
    if not os.path.exists(OUTLOOK2003_ISO):
        raise RuntimeError(f"The Outlook 2003 DVD image wasn't found at {OUTLOOK2003_ISO}: set OUTLOOK2003_ISO")
    image = plain_image(OUTLOOK2003_ISO, "outlook2003")
    target = os.path.join(binary.CACHE_DIR, "outlook2003")
    os.makedirs(target, exist_ok=True)
    installer, module, member, sha256 = OUTLOOK2003_RUNTIME
    with tempfile.TemporaryDirectory() as tmp:
        cabinets = sorted({cabinet for cabinet, _, _ in OUTLOOK2003_FILES.values()})
        subprocess.run(["bsdtar", "-xf", image, "-C", tmp, installer, *cabinets], check=True)
        for name, (cabinet, inner, digest) in OUTLOOK2003_FILES.items():
            subprocess.run(["cabextract", "-q", "-d", tmp, "-F", inner, os.path.join(tmp, cabinet)], check=True)
            extracted = os.path.join(tmp, inner)
            _check(extracted, digest, f"{inner} from {cabinet} in {OUTLOOK2003_ISO}")
            shutil.move(extracted, os.path.join(target, name))
        subprocess.run(["cabextract", "-q", "-d", tmp, "-F", module, os.path.join(tmp, installer)], check=True)
        with open(os.path.join(tmp, module), "rb") as f:
            cabinet = _cabinet_in(f.read())
        with open(os.path.join(tmp, "msvcrt.cab"), "wb") as f:
            f.write(cabinet)
        # The module's cabinet ends with a file that isn't in it, so cabextract reports an error after extracting.
        subprocess.run(["cabextract", "-q", "-d", tmp, "-F", member, os.path.join(tmp, "msvcrt.cab")],
                       stderr=subprocess.DEVNULL)
        extracted = os.path.join(tmp, member)
        _check(extracted, sha256, f"MSVCRT.DLL from {module} in {installer} in {OUTLOOK2003_ISO}")
        shutil.move(extracted, os.path.join(target, "MSVCRT.DLL"))


def _extract_outlook2007() -> None:
    """Every file of Outlook 2007's that OUTLOOK2007_FILES lists, into the cache."""
    if not os.path.exists(OUTLOOK2007_ISO):
        raise RuntimeError(f"The Outlook 2007 DVD image wasn't found at {OUTLOOK2007_ISO}: set OUTLOOK2007_ISO")
    image = plain_image(OUTLOOK2007_ISO, "outlook2007")
    target = os.path.join(binary.CACHE_DIR, "outlook2007")
    os.makedirs(target, exist_ok=True)
    with tempfile.TemporaryDirectory() as tmp:
        wanted = sorted({where for where, _, _ in OUTLOOK2007_FILES.values()})
        subprocess.run(["bsdtar", "-xf", image, "-C", tmp, *wanted], check=True)
        for name, (where, member, sha256) in OUTLOOK2007_FILES.items():
            if member is None:
                extracted = os.path.join(tmp, where)
            else:
                # The cabinets have padding after their last file, which cabextract warns about.
                subprocess.run(["cabextract", "-q", "-d", tmp, "-F", member, os.path.join(tmp, where)], check=True,
                               stderr=subprocess.DEVNULL)
                extracted = os.path.join(tmp, member)
            _check(extracted, sha256, f"{member or where} from {OUTLOOK2007_ISO}")
            shutil.move(extracted, os.path.join(target, name))


def _extract_office_cabinets(version: str, iso: str, files: Dict[str, Tuple[str, str, str]]) -> None:
    """Every file that `files` lists, from the cabinets on Office 2010's or 2013's DVD, into the cache."""
    if not os.path.exists(iso):
        raise RuntimeError(f"The Outlook {version} DVD image wasn't found at {iso}: set OUTLOOK{version}_ISO")
    image = plain_image(iso, f"outlook{version}")
    target = os.path.join(binary.CACHE_DIR, f"outlook{version}")
    os.makedirs(target, exist_ok=True)
    with tempfile.TemporaryDirectory() as tmp:
        wanted = sorted({where for where, _, _ in files.values()})
        subprocess.run(["bsdtar", "-xf", image, "-C", tmp, *wanted], check=True)
        for cabinet in wanted:
            members = [member for where, member, _ in files.values() if where == cabinet]
            # The cabinets have padding after their last file, which cabextract warns about.
            subprocess.run(["cabextract", "-q", "-d", tmp, *[a for m in members for a in ("-F", m)],
                            os.path.join(tmp, cabinet)], check=True, stderr=subprocess.DEVNULL)
            os.remove(os.path.join(tmp, cabinet))
        for name, (where, member, sha256) in files.items():
            extracted = os.path.join(tmp, member)
            _check(extracted, sha256, f"{member} from {iso}")
            shutil.move(extracted, os.path.join(target, name))


def _extract_outlook2010() -> None:
    """Every file of Outlook 2010's that OUTLOOK2010_FILES lists, into the cache."""
    _extract_office_cabinets("2010", OUTLOOK2010_ISO, OUTLOOK2010_FILES)


def _extract_outlook2013() -> None:
    """Every file of Outlook 2013's that OUTLOOK2013_FILES lists, into the cache."""
    _extract_office_cabinets("2013", OUTLOOK2013_ISO, OUTLOOK2013_FILES)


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


def _extract_ie5() -> None:
    """Internet Explorer's files (IE5_FILES), from the Outlook 2002 CD, into their own part of the cache."""
    if not os.path.exists(OUTLOOK2002_ISO):
        raise RuntimeError(f"The Outlook 2002 CD image, which has Internet Explorer 5.01, wasn't found at "
                           f"{OUTLOOK2002_ISO}: set OUTLOOK2002_ISO")
    image = plain_image(OUTLOOK2002_ISO, "outlook2002")
    target = os.path.join(binary.CACHE_DIR, "ie5")
    os.makedirs(target, exist_ok=True)
    nt_set = [f"{_OSP_IE5}IENT_S{n}.CAB" for n in range(1, 6)]
    with tempfile.TemporaryDirectory() as tmp:
        wanted = sorted({where for where, _, _ in IE5_FILES.values()} | set(nt_set))
        subprocess.run(["bsdtar", "-xf", image, "-C", tmp, *wanted], check=True)
        for part in nt_set:
            subprocess.run(["cabextract", "-q", "-d", tmp, os.path.join(tmp, part)], check=True,
                           stderr=subprocess.DEVNULL)
        for name, (where, member, sha256) in IE5_FILES.items():
            if member is None:
                extracted = os.path.join(tmp, where)
            else:
                cabinet = os.path.join(tmp, "IENT_1.CAB") if where in nt_set else os.path.join(tmp, where)
                subprocess.run(["cabextract", "-q", "-d", tmp, "-F", member, cabinet], check=True,
                               stderr=subprocess.DEVNULL)
                extracted = os.path.join(tmp, member)
            _check(extracted, sha256, f"{member or where} from {OUTLOOK2002_ISO}")
            shutil.move(extracted, os.path.join(target, name))


def path(version: str, name: str) -> str:
    """Where one of a version's files is, extracting it the first time. Outlook 2002 to 2013 have Internet
    Explorer's files (IE5_FILES) too, and Outlook 2007 to 2013 have Outlook 2003's MAPI stub."""
    if version in ("2002", "2003", "2007", "2010", "2013") and name in IE5_FILES:
        target = os.path.join(binary.CACHE_DIR, "ie5", name)
        if not os.path.exists(target):
            _extract_ie5()
        return target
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
    if version == "2003":
        if name not in OUTLOOK2003_FILES and name != "MSVCRT.DLL":
            raise KeyError(f"Outlook 2003's {name} isn't known")
        target = os.path.join(binary.CACHE_DIR, "outlook2003", name)
        if not os.path.exists(target):
            _extract_outlook2003()
        return target
    if version == "2007":
        if name == "MAPI32.DLL":
            return path("2003", name)
        if name not in OUTLOOK2007_FILES:
            raise KeyError(f"Outlook 2007's {name} isn't known")
        target = os.path.join(binary.CACHE_DIR, "outlook2007", name)
        if not os.path.exists(target):
            _extract_outlook2007()
        return target
    if version == "2010":
        if name == "MAPI32.DLL":
            return path("2003", name)
        if name not in OUTLOOK2010_FILES:
            raise KeyError(f"Outlook 2010's {name} isn't known")
        target = os.path.join(binary.CACHE_DIR, "outlook2010", name)
        if not os.path.exists(target):
            _extract_outlook2010()
        return target
    if version == "2013":
        if name == "MAPI32.DLL":
            return path("2003", name)
        if name not in OUTLOOK2013_FILES:
            raise KeyError(f"Outlook 2013's {name} isn't known")
        target = os.path.join(binary.CACHE_DIR, "outlook2013", name)
        if not os.path.exists(target):
            _extract_outlook2013()
        return target
    raise ValueError(f"Outlook {version} isn't known: one of {', '.join(VERSIONS)}")


def read(version: str, name: str) -> bytes:
    with open(path(version, name), "rb") as f:
        return f.read()


def install_mapi(emu, version: str = "97") -> None:
    """A version's MAPI in the system folder, as its setup installs it: MAPI32.DLL with its helper GAPI32.DLL, the
    Personal Folders store MSPST32.DLL, the Outlook Address Book CONTAB32.DLL, the Internet Mail service MINET32.DLL,
    MAPI's spooler MAPISP32.EXE, and for Outlook 97 and 98 the shared user interface WMSUI32.DLL with Exchange's
    client extension EMSUIX32.DLL, which hold MAPI's dialogs. From Outlook 2000 on, MAPI is MSMAPI32.DLL, which the
    stub MAPI32.DLL loads. Outlook 2002 and 2003 have no Internet Mail service or spooler program, their MAPI
    delay-loads Office's MSO.DLL, and they get Internet Explorer's files (IE5_FILES). Once a DLL is loaded, every
    module's imports from it link to it."""
    from .filesystem import system_directory

    folder = system_directory(emu).upper()
    libraries = emu.__dict__.setdefault("libraries", {})
    places = {"2007": OUTLOOK2007_PLACES, "2010": OUTLOOK2010_PLACES, "2013": OUTLOOK2013_PLACES}.get(version, {})
    for name in MAPI_FILES[version]:
        data = read(version, name)
        # Wherever an earlier install put the file, so no older copy is left to be loaded instead.
        for key in [key for key in emu.files if key.upper().endswith("\\" + name)]:
            emu.files[key] = bytearray(data)
        emu.files[places.get(name, folder) + "\\" + name] = bytearray(data)
        libraries[name] = path(version, name)
    if version not in OFFICE_SHARED_FOLDERS:
        emu.files[folder + "\\MAPISP32.EXE"] = bytearray(read(version, "MAPISP32.EXE"))
        emu.__dict__.setdefault("programs", set()).add("MAPISP32.EXE")
    if version in OFFICE_SHARED_FOLDERS:
        emu.files[OFFICE_SHARED_FOLDERS[version] + "\\MSO.DLL"] = bytearray(read(version, "MSO.DLL"))
        libraries["MSO.DLL"] = path(version, "MSO.DLL")
        if version in ("2010", "2013"):
            for name in ("MSORES.DLL", "OFFICE.ODF", "MSOINTL.DLL"):
                libraries[name] = path(version, name)
        if version == "2013":
            emu.files[OUTLOOK2013_PRODUCT_COMPONENTS["{080A94E3-1259-405C-A648-155E8DB6AB6C}"]] = bytearray(
                read(version, "OFFICE.ODF"))
    if version in MAPI_FOLDERS:
        from . import registry

        for name in MAPI_FILES[version][1:]:
            emu.files[MAPI_FOLDERS[version] + "\\" + name] = bytearray(read(version, name))
        registry.import_registration(emu, OUTLOOK2000_KEYS, {"<mapi folder>": MAPI_FOLDERS[version]})
    if version == "2003":
        from . import msi

        for category, qualifier, name in OUTLOOK2003_COMPONENTS:
            msi.publish(emu, category, qualifier, OUTLOOK2003_MAPI_FOLDER + "\\" + name)
        for name in ("MAPISVC.INF", "SCANPST.EXE"):
            emu.files[OUTLOOK2003_MAPI_FOLDER + "\\" + name] = bytearray(read(version, name))
        emu.files[OUTLOOK2003_FOLDER + "\\RTFHTML.DLL"] = bytearray(read(version, "RTFHTML.DLL"))
        libraries["RTFHTML.DLL"] = path(version, "RTFHTML.DLL")
        registry.import_registration(emu, OUTLOOK2003_KEYS, {"<outlook folder>": OUTLOOK2003_FOLDER})
    if version == "2007":
        from . import msi, registry

        for category, qualifier, where in OUTLOOK2007_COMPONENTS:
            msi.publish(emu, category, qualifier, where)
        emu.files[OUTLOOK2007_FOLDER + "\\SCANPST.EXE"] = bytearray(read(version, "SCANPST.EXE"))
        registry.import_registration(emu, OUTLOOK2007_KEYS, {"<outlook folder>": OUTLOOK2007_FOLDER})
    if version in ("2010", "2013"):
        from . import msi, registry

        folder, components = {"2010": (OUTLOOK2010_FOLDER, OUTLOOK2010_COMPONENTS),
                              "2013": (OUTLOOK2013_FOLDER, OUTLOOK2013_COMPONENTS)}[version]
        for category, qualifier, where in components:
            msi.publish(emu, category, qualifier, where)
        if version == "2013":
            msi.install_product(emu, OUTLOOK2013_PRODUCT, OUTLOOK2013_PRODUCT_COMPONENTS, OUTLOOK2013_FEATURES)
            for category, qualifier, feature in OUTLOOK2013_ON_DEMAND:
                msi.publish(emu, category, qualifier, "", feature)
            msi.install_product(emu, OUTLOOK2013_LANGUAGE_PRODUCT, OUTLOOK2013_LANGUAGE_COMPONENTS,
                                OUTLOOK2013_LANGUAGE_FEATURES)
            registry.import_registration(emu, OUTLOOK2013_PRODUCT_KEYS, {})
            emu.files[OUTLOOK2013_MSOINTL] = bytearray(read(version, "MSOINTL.DLL"))
        emu.files[folder + "\\SCANPST.EXE"] = bytearray(read(version, "SCANPST.EXE"))
        registry.import_registration(emu, OUTLOOK2007_KEYS, {"<outlook folder>": folder})
    if version in ("2002", "2003", "2007", "2010", "2013"):
        _install_ie5(emu, version)


def _install_ie5(emu, version: str) -> None:
    """Internet Explorer's files, as its setup installs them: in the system folder, then MLang's own
    DllRegisterServer, which registers its classes under HKEY_CLASSES_ROOT\\CLSID."""
    from .emu import EmuError
    from .filesystem import system_directory
    from .winapi import load_library_now

    folder = system_directory(emu).upper()
    libraries = emu.__dict__.setdefault("libraries", {})
    for name in IE5_FILES:
        emu.files[folder + "\\" + name] = bytearray(read(version, name))
        libraries[name] = path(version, name)
    if not emu.module_named("MLANG.DLL") and not load_library_now(emu, "MLANG.DLL", path(version, "MLANG.DLL")):
        raise EmuError("dllmain", "MLANG.DLL's DllMain failed", 0)
    hr = emu.call(emu.module_named("MLANG.DLL").exports["DllRegisterServer"]) & 0xFFFFFFFF
    if hr:
        raise EmuError("setup", f"MLANG.DLL's DllRegisterServer failed: {hr:#x}", 0)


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
    from .winapi import WIN7_SP1, XP_SP2, XP_SP3, report_windows

    if version == "2007":
        report_windows(emu, XP_SP2)  # Office 2007 needs Windows XP with Service Pack 2
    if version == "2010":
        report_windows(emu, XP_SP3)  # Office 2010 needs Windows XP with Service Pack 3
    if version == "2013":
        report_windows(emu, WIN7_SP1)  # Office 2013 needs Windows 7 with Service Pack 1

    # MAPI's runs, of hundreds of millions of blocks, run uncounted, as Outlook's do (emu.BLOCKS_PER_STUB_CALL).
    emu.uncounted_over = 20_000_000
    folder = system_directory(emu).upper()
    emu.module_path = (folder + "\\SCANPST.EXE").encode()
    emu.files[folder + "\\SCANPST.EXE"] = bytearray(program)
    registry.install_windows_keys(emu)
    libraries = emu.__dict__.setdefault("libraries", {})
    for name in RUNTIME[version] + SCANPST_FILES.get(version, ()):
        emu.files[folder + "\\" + name] = bytearray(read(version, name))
        libraries[name] = path(version, name)
    if version in SETUP_TABLE:
        mapisvc.install_inf(emu, mapisvc.build_inf(read(version, SETUP_TABLE[version]).decode("cp1252")))
    elif version not in ("2007", "2010", "2013"):
        emu.files[mapisvc.inf_path(emu)] = bytearray(read(version, "MAPISVC.INF"))
    install_mapi(emu, version)
    emu.windows_fpu()
    emu.hardware_exceptions = True
    return emu


def scanpst_exe(version: str = "97") -> bytes:
    """A version's Inbox Repair Tool, SCANPST.EXE."""
    return read(version, "SCANPST.EXE")
