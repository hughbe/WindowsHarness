r"""Windows Messaging, MAPI and its Personal Folders provider, as each version of Outlook installs it.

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
| 2016 | 16.0.4266.1001 (x64) | `proplus.ww/propsww.cab` and `propsww2.cab`, `outlook.en-us/outlklr.cab` for the English MSMAPI32.DLL and MAPIR.DLL, and `office.en-us/officelr.cab` for MSO's English resources | OUTLOOK2016_ISO |
| 2019 | 16.0.12026.20188 (x64) | `Office/Data/16.0.12026.20320/stream.x64.x-none.dat` and `stream.x64.en-us.dat`, by the lists in `s640.cab` and `s641033.cab` | OUTLOOK2019_ISO |
| 2021 | 16.0.14334.21048 (x64) | the same two streams of build 16.0.14334.21048, on Microsoft's Click-to-Run server | OUTLOOK2021_DIR, a folder with the files taken out of them, or `OUTLOOK2021-FILES` in the cache |
| 2024 | 16.0.17932.21222 (x64) | the same two streams of build 16.0.17932.21222, on the same server | OUTLOOK2024_DIR, or `OUTLOOK2024-FILES` in the cache |
| 365 | 16.0.20625.20142 (x64) | the same two streams of build 16.0.20625.20142, on the same server | OUTLOOK365_DIR, or `OUTLOOK365-FILES` in the cache |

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

Outlook 2016's files are the 64-bit ones, so its machine is a 64-bit one (arch.X64). Its MAPI is laid out as Outlook
2013's is, in `MICROSOFT OFFICE\OFFICE16`, without a MAPI stub: no image has a 64-bit MAPI32.DLL, so programs call
OLMAPI32.DLL's own functions. It uses the Visual C++ 2015 run-time library, VCRUNTIME140.DLL, MSVCP140.DLL and
UCRTBASE.DLL. Office 2016 divides its shared code between MSO.DLL and four more DLLs, MSO20WIN32CLIENT.DLL,
MSO30WIN32CLIENT.DLL, MSO40UIWIN32CLIENT.DLL and MSO99LWIN32CLIENT.DLL. The machine records Office 2016 with Windows
Installer as it does Office 2013. No image has 64-bit files from Internet Explorer, so the harness stands in for its
MLang (mlang.py) and SHLWAPI.DLL (shlwapi.py).

Outlook 2019's files are 64-bit too, from build 16.0.12026.20320 of Office: OLMAPI32.DLL is 16.0.12026.20316,
SCANPST.EXE 16.0.12026.20320 and its three DLLs 16.0.12026.20188. They're laid out as Outlook 2016's are. Office's
shared code has MSO50WIN32CLIENT.DLL and MSO98WIN32CLIENT.DLL in place of MSO99LWIN32CLIENT.DLL.

Outlook 2021's files, all 16.0.14334.21048 and 64-bit, come from a folder (OUTLOOK2021_DIR) rather than an image, and are
laid out as Outlook 2019's are. Its OLMAPI32.DLL also loads OUTLOOKSERVICING.DLL.
Outlook 2024's, all 16.0.17932.21222, are the same, and so are Microsoft 365's, whose Inbox Repair Tool isn't among them.

Office 2007 needs Windows XP with Service Pack 2, and its MSO.DLL and MAPI call functions that Windows NT 4.0 doesn't
have, so its machine reports that Windows (winapi.report_windows). Office 2010 needs Service Pack 3, and Office
2013 and 2016 need Windows 7 with Service Pack 1. Office 2019 and later need Windows 10.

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
import re
import shutil
import subprocess
import tempfile
import zlib
from dataclasses import dataclass, replace
from typing import Dict, Tuple

from . import binary
from .emu import HostFile, host_file

VERSIONS = ("97", "98", "2000", "2002", "2003", "2007", "2010", "2013", "2016", "2019", "2021", "2024", "365")
# The versions whose files are 64-bit, which run on 64-bit Windows.
X64_VERSIONS = ("2016", "2019", "2021", "2024", "365")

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
    # The Exchange store provider, which calls OUTLLIB.DLL in Cached Exchange Mode.
    "EMSMDB32.DLL": (_O2K3_OUTLOOK, "EMSMDB32.DLL_0005_1033",
                     "ecc6134b784dd56d37760cfa74dd25530ee0309abbd92f806bbf5933e00e6857"),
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
    # Outlook itself, of which outlook2003_rules.py calls the functions that load and save rules, and its resources.
    "OUTLLIB.DLL": (_O2K3_OUTLOOK, "OUTLLIB.DLL", "7b8cbf1a432b213045f724d33ca07a90ab5ecdc3a96ce0612732da9e19c76fe7"),
    "OUTLLIBR.DLL": (_O2K3_OUTLOOK, "OUTLLIBR.DLL_1033",
                     "c0929dd07f9527b85dc45c26983d01d6bc0575073a8b220b7c19aac71ac0ddf3"),
    # Outlook's remote procedure calls to other programs, which OUTLLIB.DLL delay-loads.
    "OUTLRPC.DLL": (_O2K3_OUTLOOK, "OUTLRPC.DLL", "3a166225cee3327c328fe201c6a89119b518b85b2167c7c349b8733c22ef80bf"),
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
    # Outlook's own code and English texts, for outlook2007_rules.py.
    "OUTLOOK.EXE": (_O2K7_OFFICE, "OUTLOOK.EXE", "0ca1c4ac482b9265274023a90afb82df1d1eda6d8c064083e456bde030ce9786"),
    "OUTLLIBR.DLL": (_O2K7_ENGLISH, "OUTLLIBR.DLL_1033",
                     "9d7274ac40ced916d8692ac86eb8f91c480221a41b107530e5e83051d29adf23"),
    # Outlook's remote procedure calls to other programs, which OUTLOOK.EXE delay-loads.
    "OUTLRPC.DLL": (_O2K7_OFFICE, "OUTLRPC.DLL", "1ad73e7e043dd98f5d999290be76c5d0294cb099cb032607a14e3b70287cd850"),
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
    # Outlook's own code and English texts, for outlook2010_rules.py.
    "OUTLOOK.EXE": (_O2K10_OFFICE2, "OUTLOOK.EXE", "2ed8f1d59b4ececd25873aea5d8932e99ad5231f0af4dd53ae4677f8e057d2e8"),
    # Outlook's remote procedure calls to other programs, which OUTLOOK.EXE delay-loads.
    "OUTLRPC.DLL": (_O2K10_OFFICE, "OUTLRPC.DLL", "d43456a2fa3c297686955a127dea2c5b532e4c1b903a4d45ab300ab383203c95"),
    "OUTLLIBR.DLL": (_O2K10_ENGLISH, "OUTLLIBR.DLL_1033",
                     "1e10ca6d6fa9872127529a71c618fe142ff7e3e989447ff7164af010c7d469ea"),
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
    # Outlook's own code and English texts, for outlook2013_rules.py.
    "OUTLOOK.EXE": (_O2K13_OFFICE2, "OUTLOOK.EXE", "127e6ecf2866ec6447eb9237b7c106c6fa9756c67759bb7bb62e8a759d673b8e"),
    # Outlook's remote procedure calls to other programs, which OUTLOOK.EXE delay-loads.
    "OUTLRPC.DLL": (_O2K13_OFFICE2, "OUTLRPC.DLL", "5a492a2d061b2661b33a2fd95e4d696c89977f4c42e1802c13198d17830269c4"),
    # Office's own Rich Edit, whose REExtendedRegisterClass OLMAPI32.DLL calls before it opens the account manager.
    "RICHED20.DLL": (_O2K13_OFFICE, "RICHED20.DLL_0001",
                     "b5b8cc9effa1911f84b8a8607e7c9a77b5d2508b4ba3dc936126e2c507e1dc46"),
    "OUTLLIBR.DLL": (_O2K13_ENGLISH, "OUTLLIBR.DLL_1033",
                     "8df392a4189c42731c5eb503d4a26c35cc3b708200f089e90fe54473855168d8"),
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

OUTLOOK2016_ISO = os.environ.get("OUTLOOK2016_ISO", os.path.join(binary.CACHE_DIR, "OUTLOOK2016.ISO"))
# Outlook 2016's files, which are 64-bit: the name they're installed under, where they are on the disc, the cabinet member,
# and their SHA-256.
_O2K16 = "Microsoft Office 2016 (x64)/" + "Setup Office16.0.5149.1000 (x64)/" * 2
_O2K16_OFFICE, _O2K16_OFFICE2 = _O2K16 + "proplus.ww/propsww.cab", _O2K16 + "proplus.ww/propsww2.cab"
_O2K16_ENGLISH, _O2K16_OFFICE_ENGLISH = _O2K16 + "outlook.en-us/outlklr.cab", _O2K16 + "office.en-us/officelr.cab"
_VC140 = ".A38EBF59_3A35_3759_B824_C9816882FA56"
OUTLOOK2016_FILES: Dict[str, Tuple[str, str, str]] = {
    "OLMAPI32.DLL": (_O2K16_OFFICE, "OLMAPI32.DLL",
        "20dbf2b71da58e09647e8e4b71e9412efc89df3c0a3b56a4afef8ac82a84b1d0"),
    "MSPST32.DLL": (_O2K16_OFFICE2, "MSPST32.DLL_0004",
        "2e98cee04302937550b2566387e69e6815e10d767a11a52be4f43c016447048a"),
    "PSTPRX32.DLL": (_O2K16_OFFICE2, "PSTPRX32.DLL",
        "fd46b34a3d23a0b48427b8e562e4c042034e2e4aa946f3c6480339a8d82df814"),
    "CONTAB32.DLL": (_O2K16_OFFICE2, "CONTAB32.DLL",
        "e8b674dbaa6c63e0ceafe7277f1d6ce480faa00bb1fef45828c4183cf387923d"),
    "SCANPST.EXE": (_O2K16_OFFICE2, "SCANPST.EXE_0002",
        "9dc65f5e862d918adfcda57c6d21eb5f829f50097f1509e4f47fa17acecd87b8"),
    "SCNPST32.DLL": (_O2K16_OFFICE2, "SCNPST32.DLL",
        "28d85c139f90c80e8b7794c43f4fdbf96c3d698fbff2eeccba003d46183fc780"),
    "SCNPST64.DLL": (_O2K16_OFFICE, "SCNPST64.DLL",
        "0fb30dd29394bee6b7d6264afa667714b2e7102e80e95a87ccfb198e603bccc8"),
    "SCNPST64C.DLL": (_O2K16_OFFICE2, "SCNPST64C.DLL",
        "57bb18a27e97cbd468d3101c649242c1b6b4e3e655c0ccb44318c34bb3f66345"),
    "OUTLMIME.DLL": (_O2K16_OFFICE, "OUTLMIME.DLL",
        "9d14e4e1faa23abb836d9377b92ca131d2d2c2253e9e0c101c7b2f348f24f86c"),
    "EXSEC32.DLL": (_O2K16_OFFICE2, "EXSEC32.DLL_0001",
        "aa4b9762e02ce036f0ac13d3afcdcafd109cb6410c6bae2c9b424620e1a402af"),
    "MSO.DLL": (_O2K16_OFFICE, "MSO.DLL.x64",
        "b380cc9de4ebc6cf7d15399779f3f0e9e34179dc395a93831004858ff9e43da4"),
    "MSO20WIN32CLIENT.DLL": (_O2K16_OFFICE2, "MSO20WIN32CLIENT.DLL.x64",
        "d3f4eb034aaa36d1d14742fbddbe641dd6b1b93f19b1dad2afb7909c213cd356"),
    "MSO30WIN32CLIENT.DLL": (_O2K16_OFFICE, "MSO30WIN32CLIENT.DLL.x64",
        "20779cf4018562aecdfef7ddcaa9230eb193d652b10a956626fca44a5816dee6"),
    "MSO40UIWIN32CLIENT.DLL": (_O2K16_OFFICE2, "MSO40UIWIN32CLIENT.DLL.x64",
        "8fc2da18efffc5514a29c661b74785a014d0ec87055375f6ebe93f2728767eeb"),
    "MSO99LWIN32CLIENT.DLL": (_O2K16_OFFICE2, "MSO99LWIN32CLIENT.DLL.x64",
        "5df51bebe1364ccce208e064e2087ec0512322ecf988a774d043f342611997bb"),
    "MSORES.DLL": (_O2K16_OFFICE, "MSORES.DLL",
        "b21f05fcf8eb2b384530e2a4247656bc78aedd9d73b87d41c51314aae1b28e79"),
    "MSO40UIRES.DLL": (_O2K16_OFFICE, "MSO40UIRES.DLL",
        "0f4e0cf0091b42072dd7dc4db4f36c8c8c904debb9db29294cf531274e738089"),
    "MSO99LRES.DLL": (_O2K16_OFFICE, "MSO99LRES.DLL",
        "f3c30a398f44a8d05c2656e560023a56864a591cf5a22925819f06c90dcedce5"),
    "MSOINTL.DLL": (_O2K16_OFFICE_ENGLISH, "MSOINTL.DLL.x64.1033",
        "705a929eeb4499904c53830512b39890085f5a80c68214011ef3d71544112c6f"),
    "MSOINTL30.DLL": (_O2K16_OFFICE_ENGLISH, "MSOINTL30.DLL.x64.1033",
        "4fa3c6c3759928fc6ba3a6812385cde96e53931cf9e892f9dc0878ba62e9247d"),
    "OFFICE.ODF": (_O2K16_OFFICE2, "OFFICE.ODF",
        "1ffa5a06fc6c2fb4e4158f6c14819be65293a780d01163fe8de043cbdc29e310"),
    "MSMAPI32.DLL": (_O2K16_ENGLISH, "MSMAPI32.DLL_0001_1033",
        "64ac7ff3aa0c74858ddc1d1c46966adf8967075adcda36fd2c48ae8461c5cb36"),
    "MAPIR.DLL": (_O2K16_ENGLISH, "MAPIR.DLL_1033",
        "22489e8bd537e20f8e16876ef6ee5196ff82d7dcb0db645391d6977b06150f64"),
    "UCRTBASE.DLL": (_O2K16_OFFICE2, "ucrtbase.dll" + _VC140,
        "df09c3a623fd9be6775e265113825b370b60b23058064eb4e0697daab7d7ed7f"),
    "VCRUNTIME140.DLL": (_O2K16_OFFICE2, "vcruntime140.dll" + _VC140,
        "3bdbecfc7c1da7c08fd789de4d585c54724ff0d6913f17a5fadf4da5bbc82b16"),
    "MSVCP140.DLL": (_O2K16_OFFICE2, "msvcp140.dll" + _VC140,
        "3b7d488655c0daf0e3b1ecdde5ecf4220b064134ed771d967aed36f6784e4e4c"),
    # Outlook's own code and English texts, for outlook2016_rules.py.
    "OUTLOOK.EXE": (_O2K16_OFFICE, "OUTLOOK.EXE",
        "d222716e536097aeff1a3b9d2906b577e2f9a11b90aaf3415a61bf25e4f5f79b"),
    # Outlook's remote procedure calls to other programs, which OUTLOOK.EXE delay-loads.
    "OUTLRPC.DLL": (_O2K16_OFFICE, "OUTLRPC.DLL",
        "833d4814525a6b3852712dda40acd5086705f9dd542c5149bbe5eb8d2dabf70d"),
    "RICHED20.DLL": (_O2K16_OFFICE2, "RICHED20.DLL_0001",
                     "3501bee864146293fc5c7918bde7c9026d5de7440303374a73ddb9f42f17cf12"),
    "OUTLLIBR.DLL": (_O2K16_ENGLISH, "OUTLLIBR.DLL_1033",
        "bdea90bfd29db22e4f7728b4794ff44591650e37d103cfeff8492b3c7ed3a860"),
}
OUTLOOK2016_FOLDER = "C:\\PROGRAM FILES\\MICROSOFT OFFICE\\OFFICE16"
_O2K16_SHARED = "C:\\PROGRAM FILES\\COMMON FILES\\MICROSOFT SHARED\\OFFICE16"
# Office's shared code, which is five DLLs from Office 2016 on, with the resources of three of them.
OUTLOOK2016_SHARED = ("MSO.DLL", "MSO20WIN32CLIENT.DLL", "MSO30WIN32CLIENT.DLL", "MSO40UIWIN32CLIENT.DLL",
                      "MSO99LWIN32CLIENT.DLL", "MSORES.DLL", "MSO40UIRES.DLL", "MSO99LRES.DLL")
_OFFICE_CORE, _OFFICE_MAPI = "{5812C571-53F0-4467-BEFA-0A4F47A9437C}", "{FE56DB90-29C0-449D-BECC-05507A7CA813}"
_OFFICE_INTL, _OFFICE_INTL30 = "{27E507A1-383D-4951-90D0-0D023EE7CFA1}", "{649F3D21-143E-49D0-BB6A-042BFDEA988D}"
# The qualifiers that Office's package publishes its shared DLLs under.
_O2K16_QUALIFIERS = {"MSO.DLL": "mso16.x64.dll", "MSORES.DLL": "msores.x64.dll", "MSO40UIRES.DLL": "mso40uires.x64.dll",
                     "MSO99LRES.DLL": "mso99lres.x64.dll",
                     **{name: name.lower() + ".x64" for name in OUTLOOK2016_SHARED if name.endswith("CLIENT.DLL")}}
OUTLOOK2016_COMPONENTS = tuple(
    (category, qualifier, where.replace(OUTLOOK2010_FOLDER, OUTLOOK2016_FOLDER))
    for category, qualifier, where in OUTLOOK2010_COMPONENTS if category != "{FF1D0740-D227-11D1-A4B0-006008AF820E}"
) + (
    ("{6DB1921F-8B40-4406-A18B-E906DBEEF0C9}", "1033\\NT", OUTLOOK2007_MAPI_FOLDER + "\\MSMAPI32.DLL"),
    ("{6DB1921F-8B40-4406-A18B-E906DBEEF0C9}", "1033\\95", OUTLOOK2007_MAPI_FOLDER + "\\MSMAPI32.DLL"),
    ("{7425164B-BCD4-4668-A042-612643C453E4}", "outlmime.dll", OUTLOOK2016_FOLDER + "\\OUTLMIME.DLL"),
    (_OFFICE_CORE, "outlook.exe", OUTLOOK2016_FOLDER + "\\OUTLOOK.EXE"),
    (_OFFICE_CORE, "outlook.x64.exe", OUTLOOK2016_FOLDER + "\\OUTLOOK.EXE"),
    (_OFFICE_INTL, "x64\\1033", _O2K16_SHARED + "\\1033\\MSOINTL.DLL"),
    (_OFFICE_INTL30, "x64\\1033", _O2K16_SHARED + "\\1033\\MSOINTL30.DLL"),
) + tuple((_OFFICE_CORE, qualifier, _O2K16_SHARED + "\\" + name) for name, qualifier in _O2K16_QUALIFIERS.items())
# As OUTLOOK2013_ON_DEMAND: the feature Office installs before it uses each of these.
OUTLOOK2016_ON_DEMAND = tuple(
    ("{5D99B316-7DFC-4BCF-97B3-050068BB1431}", f"{category},{qualifier}", feature)
    for category, qualifier, feature in (
        (_OFFICE_INTL, "x64\\1033", "ProductFiles"), (_OFFICE_INTL30, "x64\\1033", "ProductFiles"),
        (_OFFICE_MAPI, "1033\\msmapi32.dll", "OutlookMAPI2"), (_OFFICE_MAPI, "olmapi32.dll", "OutlookMAPI2"),
        (_OFFICE_CORE, "outlook.exe", "OUTLOOKFiles"), (_OFFICE_CORE, "outlook.x64.exe", "OUTLOOKFiles"),
        *((_OFFICE_CORE, qualifier, "ProductFiles") for qualifier in _O2K16_QUALIFIERS.values())))
# Office 2016 Professional Plus and its English language pack, as Office 2013's.
OUTLOOK2016_LANGUAGE_PRODUCT = "{90160000-006E-0409-1000-0000000FF1CE}"
OUTLOOK2016_LANGUAGE_COMPONENTS = {"{5D9B88DF-18F2-4B73-92C2-AD964965B824}": _O2K16_SHARED + "\\1033\\MSOINTL.DLL",
                                   "{E1760BF0-B0AB-4862-867B-56BD3981DAC4}": _O2K16_SHARED + "\\1033\\MSOINTL30.DLL"}
OUTLOOK2016_PRODUCT = "{90160000-0011-0000-1000-0000000FF1CE}"
OUTLOOK2016_PRODUCT_COMPONENTS = {
    "{625F5772-C1B3-497E-8ABE-7254EDB00506}": _O2K16_SHARED + "\\MSO.DLL",
    "{A820B15C-F05C-49DD-B05B-E7948CB3AEF2}": _O2K16_SHARED + "\\MSO20WIN32CLIENT.DLL",
    "{CE3C46A5-EDD5-4D56-87B0-073D04FE768E}": _O2K16_SHARED + "\\MSO30WIN32CLIENT.DLL",
    "{E8F487B5-C1F1-424C-B9E9-478A8592BF7D}": _O2K16_SHARED + "\\MSO40UIWIN32CLIENT.DLL",
    "{D513C1C1-0D62-4114-AFD4-E29D49506AB6}": _O2K16_SHARED + "\\MSO99LWIN32CLIENT.DLL",
    "{7C6D92EF-7B45-46E5-8670-819663220E4E}": OUTLOOK2016_FOLDER + "\\OUTLOOK.EXE",
    "{328BD6A3-6251-4CC0-B5B5-E5B125D3C531}": _O2K16_SHARED + "\\CULTURES\\OFFICE.ODF",
}
OUTLOOK2016_PLACES = {name: where.replace(OUTLOOK2013_FOLDER, OUTLOOK2016_FOLDER)
                      for name, where in OUTLOOK2013_PLACES.items()}

# Outlook 2019, from the Office 2019 image. It installs by Click-to-Run, so its files are kept in two streams, each with
# a list that says which ranges of the stream make up each file. A row gives the stream and the file's path in the list.
OUTLOOK2019_ISO = os.environ.get("OUTLOOK2019_ISO", os.path.join(binary.CACHE_DIR, "OUTLOOK2019.ISO"))
_C2R19_DATA = "Office/Data/16.0.12026.20320/"
_C2R19, _C2R19_ENGLISH = "x-none", "en-us"
# Each stream's cabinet, and its list of files there.
_C2R19_LISTS = {_C2R19: ("s640.cab", "Stream.Platform.x-none.man.xml"),
                _C2R19_ENGLISH: ("s641033.cab", "Stream.Platform.Culture.man.xml")}
_O2K19_OFFICE = "root\\Office16\\"
_O2K19_COMMON = "root\\vfs\\ProgramFilesCommonX64\\Microsoft Shared\\OFFICE16\\"
OUTLOOK2019_FILES: Dict[str, Tuple[str, str, str]] = {
    "OLMAPI32.DLL": (_C2R19, _O2K19_OFFICE + "OLMAPI32.DLL",
        "0790205854d1cb9614ff73c3e221cf9a9f9e3c59fd8c0078f5247fc2f6186400"),
    "MSPST32.DLL": (_C2R19, _O2K19_OFFICE + "MSPST32.DLL",
        "3cc29e4a024b0e395019e2f190e8a73a6f7fa572336dfbac274317f45637e891"),
    "PSTPRX32.DLL": (_C2R19, _O2K19_OFFICE + "PSTPRX32.DLL",
        "6e7cd64e2291404d392e3550c82e8c0d3168e2f6c4dc776a5b01ac1d3937ff6a"),
    "CONTAB32.DLL": (_C2R19, _O2K19_OFFICE + "CONTAB32.DLL",
        "ecd617bdb66ea1bc3b7ecdb92ef56ae45838f6bfe30ab135f7402101bc37491d"),
    "OUTLMIME.DLL": (_C2R19, _O2K19_OFFICE + "OUTLMIME.DLL",
        "c11a9ad638ef7ae02ed22d8509b1e2431f0e7c8f69f7f251d6136daba63f9e5e"),
    "EXSEC32.DLL": (_C2R19, _O2K19_OFFICE + "EXSEC32.DLL",
        "07538bee9805a90dc31435de7c9d06d3c15e07961368458bc841e0612b37ff9a"),
    "MSO.DLL": (_C2R19, _O2K19_COMMON + "MSO.DLL",
        "d80592fddbf06aa86b8f6f7620aefe04b8ffab899a4517c0fc135b34f5989ff5"),
    "MSO20WIN32CLIENT.DLL": (_C2R19, _O2K19_COMMON + "Mso20win32client.dll",
        "2a5c0fab698108c3522ec67b4c875f314ba047150e88af99d1fc97b68bddafc9"),
    "MSO30WIN32CLIENT.DLL": (_C2R19, _O2K19_COMMON + "Mso30win32client.dll",
        "40b1cf50592455fc6c8ab0a2f75c2b46e6452e6371daea8a253156ef2a552570"),
    "MSO40UIWIN32CLIENT.DLL": (_C2R19, _O2K19_COMMON + "Mso40UIwin32client.dll",
        "3afd5dcff31823b88587e22b7eff9eaa2148f459413be69172fa6745db572add"),
    "MSO50WIN32CLIENT.DLL": (_C2R19, _O2K19_COMMON + "Mso50win32client.dll",
        "5a6eafe2904786f21efdfcf1b37eba5cff1df8445c4972018040b551858919a7"),
    "MSO98WIN32CLIENT.DLL": (_C2R19, _O2K19_COMMON + "Mso98win32client.dll",
        "5bf99c148897b4476d67e1d0afb5c772911698be18e76efbb98b92e3594039fb"),
    "MSORES.DLL": (_C2R19, _O2K19_COMMON + "MSORES.DLL",
        "1f02b2bfc377f24c7d86be11419ea7e7b42c8728b80b80028bb1e7111f8830ed"),
    "MSO40UIRES.DLL": (_C2R19, _O2K19_COMMON + "MSO40UIRES.DLL",
        "f912121ac84d4d5ab6f8b48ef194577328e2f18961775bd051fed8218aceeca9"),
    "MSO99LRES.DLL": (_C2R19, _O2K19_COMMON + "MSO99LRES.DLL",
        "3fe683a65a7574aa7e096a65333f12e6b703eb06defe0482d35738b3a3c43ad9"),
    "MSOINTL.DLL": (_C2R19_ENGLISH, _O2K19_COMMON + "1033\\MSOINTL.DLL",
        "f799a0778fc745262135d317704ba79208183860f057f889e08b95bbb27ff64d"),
    "MSOINTL30.DLL": (_C2R19_ENGLISH, _O2K19_COMMON + "1033\\msointl30.dll",
        "4cd17b79a30301f9806a3e317e7f29c34fb5ba8200a8d725b58171896669b386"),
    "OFFICE.ODF": (_C2R19, _O2K19_COMMON + "Cultures\\OFFICE.ODF",
        "3704203c6f65b3cf2d2dab0c7d21ca5326a4f214a97deacee0d56fd7bfe203a4"),
    "MSMAPI32.DLL": (_C2R19_ENGLISH, "root\\vfs\\ProgramFilesCommonX64\\SYSTEM\\MSMAPI\\1033\\" + "MSMAPI32.DLL",
        "9e5eb9845821f42b664d34f0183e49f11046609feaa193ca69fc3327b57b9c30"),
    "MAPIR.DLL": (_C2R19_ENGLISH, _O2K19_OFFICE + "1033\\MAPIR.DLL",
        "c4f0864d02117a6bec435fc29d0716de33bcdda67173a8a75b7f395718caa8ad"),
    "UCRTBASE.DLL": (_C2R19, _O2K19_OFFICE + "UCRTBASE.DLL",
        "1ca33187b0e81cd0b181a554718cafff2d17c3f6795e6e0824f844abfbaddc07"),
    "VCRUNTIME140.DLL": (_C2R19, _O2K19_OFFICE + "vcruntime140.dll",
        "5f6aa949da677552dbfbd759cd92183d274ee4ba78c97fb6581d55dd6fd7db3c"),
    "MSVCP140.DLL": (_C2R19, _O2K19_OFFICE + "msvcp140.dll",
        "77df2328893c8463e930e7d83b6703add9e4694d5680749cd85ab4e5bd1f1e4a"),
    "CONCRT140.DLL": (_C2R19, _O2K19_OFFICE + "concrt140.dll",
        "044f691399ebeedd4dd76e3d381c6e444757e7bdff1c6216dfa2d508ef91ef18"),
    # Office's telemetry and its sign-in library, which its shared code looks for as the Inbox Repair Tool starts, and
    # stops the program without.
    "MSOARIA.DLL": (_C2R19, _O2K19_OFFICE + "MSOARIA.DLL",
        "5e3990efa0045c56199697ff252af1c4f65ba4035f656b985cfd850c34f70c5e"),
    "ADAL.DLL": (_C2R19, _O2K19_COMMON + "ADAL.DLL",
        "7bb4a3c9e8d54f88a3d777f0aee4cc16289d58a85d994548ac86dbf95ac9caf5"),
    # The Inbox Repair Tool.
    "SCANPST.EXE": (_C2R19, _O2K19_OFFICE + "SCANPST.EXE",
        "4b3391158e43892b3875356afd99ca884e24f6aa9f99b8d359c60af8a4ce2c6d"),
    "SCNPST32.DLL": (_C2R19, _O2K19_OFFICE + "SCNPST32.DLL",
        "e28be9f6f8bf1c8e00b093371dd76bea331c44125fb99bd3a2c6bde7e13558c4"),
    "SCNPST64.DLL": (_C2R19, _O2K19_OFFICE + "SCNPST64.DLL",
        "816698c7d174a9e52862740ae568cbddd907cfed294ca8380d1dd946e152c8ef"),
    "SCNPST64C.DLL": (_C2R19, _O2K19_OFFICE + "SCNPST64C.DLL",
        "3c4a881bbade63fc50058badcef7dc629dd2be89fed822a964846ad75ea36cf5"),
    # Outlook's own code and English texts, for outlook2019_rules.py.
    "OUTLOOK.EXE": (_C2R19, _O2K19_OFFICE + "OUTLOOK.EXE",
        "d88e785f4d9909ad42f25bd6909a1af86966bd6802ad2b7408540c49eb9a97f2"),
    "OUTLOOKSERVICING.DLL": (_C2R19, _O2K19_OFFICE + "OutlookServicing.DLL",
        "fd841de9591eff6c285b90f52adbf55bcf89b9940081647f837bc7a1783b72f3"),
    # Outlook's remote procedure calls to other programs, which OUTLOOK.EXE delay-loads.
    "OUTLRPC.DLL": (_C2R19, _O2K19_OFFICE + "OUTLRPC.DLL",
        "dd2dba7abd92e354d1d27350b921aa587e3db47dfdd62d1869a518c6031aa24a"),
    "RICHED20.DLL": (_C2R19, _O2K19_COMMON + "RICHED20.DLL",
                     "cdf6b391dadb9188128a84b6ebc10e240f8803e60c923c86757b7050e9be8481"),
    "OUTLLIBR.DLL": (_C2R19_ENGLISH, _O2K19_OFFICE + "1033\\OUTLLIBR.DLL",
        "26ff96fcf0b8fc51b46370e6ee1ee3bc76d6258c9bdf2d25a57d4fa62176b866"),
}
# Office's shared code: from Office 2019 on, MSO50 and MSO98 take MSO99L's place.
OUTLOOK2019_SHARED = tuple(name for name in OUTLOOK2016_SHARED if name != "MSO99LWIN32CLIENT.DLL") + (
    "MSO50WIN32CLIENT.DLL", "MSO98WIN32CLIENT.DLL")
_O2K19_QUALIFIERS = {**{name: _O2K16_QUALIFIERS[name] for name in OUTLOOK2019_SHARED if name in _O2K16_QUALIFIERS},
                     **{name: name.lower() + ".x64" for name in ("MSO50WIN32CLIENT.DLL", "MSO98WIN32CLIENT.DLL")}}
# Click-to-Run answers Office's calls to Windows Installer itself. Here Office 2016's components are published, with
# Office 2019's shared DLLs.
OUTLOOK2019_COMPONENTS = tuple(
    row for row in OUTLOOK2016_COMPONENTS if "MSO99LWIN32CLIENT" not in row[2]
) + tuple((_OFFICE_CORE, _O2K19_QUALIFIERS[name], _O2K16_SHARED + "\\" + name)
          for name in ("MSO50WIN32CLIENT.DLL", "MSO98WIN32CLIENT.DLL"))
OUTLOOK2019_ON_DEMAND = tuple(row for row in OUTLOOK2016_ON_DEMAND if "mso99lwin32client" not in row[1]) + tuple(
    ("{5D99B316-7DFC-4BCF-97B3-050068BB1431}", f"{_OFFICE_CORE},{_O2K19_QUALIFIERS[name]}", "ProductFiles")
    for name in ("MSO50WIN32CLIENT.DLL", "MSO98WIN32CLIENT.DLL"))
OUTLOOK2019_PRODUCT_COMPONENTS = {component: where for component, where in OUTLOOK2016_PRODUCT_COMPONENTS.items()
                                  if "MSO99LWIN32CLIENT" not in where}
# Office_ADAL, whose number is the same in Office 2016's package.
OUTLOOK2019_PRODUCT_COMPONENTS["{DB527422-E4FA-4060-A5D6-D9334BE4C6F6}"] = _O2K16_SHARED + "\\ADAL.DLL"

# Outlook 2021 (Office LTSC 2021) comes from Microsoft's Click-to-Run server, officecdn.microsoft.com, in the same two
# streams. OUTLOOK2021_DIR is a folder with the files taken out of them, each at its path in the streams' lists.
OUTLOOK2021_DIR = os.environ.get("OUTLOOK2021_DIR", os.path.join(binary.CACHE_DIR, "OUTLOOK2021-FILES"))
_C2R_OFFICE = "root/Office16/"
_C2R_COMMON = "root/vfs/ProgramFilesCommonX64/Microsoft Shared/OFFICE16/"
OUTLOOK2021_FILES: Dict[str, Tuple[str, str]] = {
    "OLMAPI32.DLL": (_C2R_OFFICE + "OLMAPI32.DLL",
        "1207b30f3ba5f87eef537cd52598ae2693276ed032cd8d2baeff90cc929e0677"),
    "MSPST32.DLL": (_C2R_OFFICE + "MSPST32.DLL",
        "e76b4aad6694ad56e477ddfd2f9a62b4ba6c49de5688161b2ff3e4617b1b850b"),
    "PSTPRX32.DLL": (_C2R_OFFICE + "PSTPRX32.DLL",
        "381076d96b96b4742691331a39f0f66bb848d3087fe26c13493f4f748cda6406"),
    "CONTAB32.DLL": (_C2R_OFFICE + "CONTAB32.DLL",
        "3fe6d2ad69a801e521ee6eabac02bee4a1c4a25899d0164d46b324b721a2bf85"),
    "OUTLMIME.DLL": (_C2R_OFFICE + "OUTLMIME.DLL",
        "161c765cad7cfe9732ddc02dc33753cb12a4db38fd06308c159f51b9043076f8"),
    "EXSEC32.DLL": (_C2R_OFFICE + "EXSEC32.DLL",
        "ad8b356a8aa11f42552c54a9f8d80377c9d1ec3300697625d40edbf5b8bd0ede"),
    "MSO.DLL": (_C2R_COMMON + "MSO.DLL",
        "c89883be91b39033b38dd85262a58373365a8b63fde0a715d471c8ee7fd0b7ab"),
    "MSO20WIN32CLIENT.DLL": (_C2R_COMMON + "Mso20win32client.dll",
        "a41cbebd2018743af1e6598c5b62a00a6381cc1e06cc5a68b6ba4a3038263def"),
    "MSO30WIN32CLIENT.DLL": (_C2R_COMMON + "Mso30win32client.dll",
        "30ffb05343096574b82b8ba12ae95ed510a4d24c535bcc250dcde4b26ae86970"),
    "MSO40UIWIN32CLIENT.DLL": (_C2R_COMMON + "Mso40UIwin32client.dll",
        "ed7044c2d59a86a53aaffdaba911f1a756e31bcb9915eea0bf24bc18ac732a58"),
    "MSO50WIN32CLIENT.DLL": (_C2R_COMMON + "Mso50win32client.dll",
        "c032cac4e4e47c99878198ed52aa6c555aa1ca6acca2f05e1b54d36cb0c3da38"),
    "MSO98WIN32CLIENT.DLL": (_C2R_COMMON + "Mso98win32client.dll",
        "05197d457b89c2cb3d371a6ef4e0874ecbf72417cdf5625e4d484f5561e4897c"),
    "MSORES.DLL": (_C2R_COMMON + "MSORES.DLL",
        "03583862dcc28f5152517d9d4315a8c155a5ef58886a0c577f974148ac53ecc8"),
    "MSO40UIRES.DLL": (_C2R_COMMON + "MSO40UIRES.DLL",
        "cc17d69f529cca527cf0c9f1bf147bc1a9292bcd22a9594c51ff9007673566b2"),
    "MSO99LRES.DLL": (_C2R_COMMON + "MSO99LRES.DLL",
        "1ce0a601c80ae745f805cb5ad4e8519cbdfce829b2503190373448c926749033"),
    "MSOINTL.DLL": (_C2R_COMMON + "1033/MSOINTL.DLL",
        "0df14f248133f113c07b470fe2850b41f964fe38fbf6f61ca022b719d5f47245"),
    "MSOINTL30.DLL": (_C2R_COMMON + "1033/msointl30.dll",
        "7072135782e09d5ca9d3ecc2028bba01cad8053b746c3ab4772d89fd3c0bb10c"),
    "OFFICE.ODF": (_C2R_COMMON + "Cultures/OFFICE.ODF",
        "97b9f2011256ef5fdfb8fa0edad2a559a1335763ecc151d3e3ad0a8ba915803b"),
    "MSMAPI32.DLL": ("root/vfs/ProgramFilesCommonX64/SYSTEM/MSMAPI/1033/MSMAPI32.DLL",
        "4fe35662cce1d26b96cf8d2a52ee739bffa818436377a2823adac5dd3327a21a"),
    "MAPIR.DLL": (_C2R_OFFICE + "1033/MAPIR.DLL",
        "65b15daf5b95fcfc250969c972f35cd442dd0c9fdad4fad8dd46ba1be0a36307"),
    "UCRTBASE.DLL": (_C2R_OFFICE + "UCRTBASE.DLL",
        "1ca33187b0e81cd0b181a554718cafff2d17c3f6795e6e0824f844abfbaddc07"),
    "VCRUNTIME140.DLL": (_C2R_OFFICE + "vcruntime140.dll",
        "642ae52687a7a6bfb03d0b20dc7e07f4b11ceca634f7eb7ba184d6711ab51a51"),
    "VCRUNTIME140_1.DLL": (_C2R_OFFICE + "vcruntime140_1.dll",
        "0e560532e721b6938dafe4055eedd0251ba5eb5994cd96937cebbcf16a7ddae5"),
    "MSVCP140.DLL": (_C2R_OFFICE + "msvcp140.dll",
        "7b8a6f283884e6448559dcf510b00c1a885bfb8e598ea05cd2c290c874657326"),
    "CONCRT140.DLL": (_C2R_OFFICE + "concrt140.dll",
        "3bfe7958b6c5cc0150927e6da0551829b8e3e1a3a8bb446adbf64f7f84751f74"),
    # Office's telemetry and its sign-in library, as in Outlook 2019.
    "MSOARIA.DLL": (_C2R_OFFICE + "MSOARIA.DLL",
        "853e55129277cac71d5815a76b572ff1833ab18ffdac60887bfd6f5ef866c245"),
    "ADAL.DLL": (_C2R_COMMON + "ADAL.DLL",
        "1d246c806d9f170aac09e8aa3507553b7833ba2067b81150588444b3c93baadb"),
    # The Inbox Repair Tool.
    "SCANPST.EXE": (_C2R_OFFICE + "SCANPST.EXE",
        "9d3d94b2d75fbe97a7b7741484a57265282074ddbef49dacae63d6e34ee14a35"),
    "SCNPST32.DLL": (_C2R_OFFICE + "SCNPST32.DLL",
        "ff8733bb8217d39acd26175ec4f2720ef3b975c8f002aaf59af6b15093462e25"),
    "SCNPST64.DLL": (_C2R_OFFICE + "SCNPST64.DLL",
        "c1a905b554d23a56f2f59e30fd2be84eb77b2f2a700ecc0695b9eb8a6c6d03b9"),
    "SCNPST64C.DLL": (_C2R_OFFICE + "SCNPST64C.DLL",
        "2c2e2b45bc42dc000d9a1030c72c8954e4ef03e8380eb05319e9fa3dc5abd42f"),
    # Outlook's own code and English texts, for outlook2021_rules.py.
    "OUTLOOK.EXE": (_C2R_OFFICE + "OUTLOOK.EXE",
        "0280dbf2799a0cc70fce22fa6637d17660e2cf857bb0d87005f60d8bd95d5769"),
    "OUTLOOKSERVICING.DLL": (_C2R_OFFICE + "OutlookServicing.DLL",
        "eb8a4077fad5af5278db5bff4017d98b353db73bc03bb2621ad2b4dbe0de28ef"),
    # Outlook's remote procedure calls to other programs, which OUTLOOK.EXE delay-loads.
    "OUTLRPC.DLL": (_C2R_OFFICE + "OUTLRPC.DLL",
        "87ecc1a71cb451e4ba385420cb8ccb8e8d5d93127ea51c1273c2b040eb7c352b"),
    "RICHED20.DLL": (_C2R_COMMON + "RICHED20.DLL",
                     "8d9c6b8052af3cb0a49f15565eb00dac376ff949e69c53f0303957e9936dc253"),
    "OUTLLIBR.DLL": (_C2R_OFFICE + "1033/OUTLLIBR.DLL",
        "7fff25d3f97f4b4d458344f4fff658d023103b57671527b37fb35c6dbda366bb"),
}

# Outlook 2024 (Office LTSC 2024) comes from the same server, in the same two streams. MSO30WIN32CLIENT.DLL also needs
# MSVCP140_ATOMIC_WAIT.DLL, which Office's setup puts in the system folder.
OUTLOOK2024_DIR = os.environ.get("OUTLOOK2024_DIR", os.path.join(binary.CACHE_DIR, "OUTLOOK2024-FILES"))
OUTLOOK2024_FILES: Dict[str, Tuple[str, str]] = {
    "OLMAPI32.DLL": (_C2R_OFFICE + "OLMAPI32.DLL",
        "11cd30cfce27f28cd1af8b6ca2f5df2fa95775f8beb1ee7269ad0e15a54a58a9"),
    "MSPST32.DLL": (_C2R_OFFICE + "MSPST32.DLL",
        "10c3c9c806330fce95b14601884e1e48844409e3a816e2c1bf9ded37023d630c"),
    "PSTPRX32.DLL": (_C2R_OFFICE + "PSTPRX32.DLL",
        "3064d0fd59b08ec0976dd5be2564a416099b30dd1bd9a3e6e48568b972019ec5"),
    "CONTAB32.DLL": (_C2R_OFFICE + "CONTAB32.DLL",
        "892d967ddb2c2909021b39ae56650b50713bd270b8b1643960882e5d8248e600"),
    "OUTLMIME.DLL": (_C2R_OFFICE + "OUTLMIME.DLL",
        "966921c6e54ad62581e18ed8bfea6962fc80d9f8d03b54abfdd06fc9686feafd"),
    "EXSEC32.DLL": (_C2R_OFFICE + "EXSEC32.DLL",
        "a8e39655a7eb716b40f1bce53c9cfebf009832ff34535013e314335198c3304f"),
    "MSO.DLL": (_C2R_COMMON + "MSO.DLL",
        "f1307224c1dea51dd02cc0df2f67819ecb210d16182f2817c9b85c6d0cb4adee"),
    "MSO20WIN32CLIENT.DLL": (_C2R_COMMON + "Mso20win32client.dll",
        "4eca47af5b6090ca168bec20119f635f972ad3decf9a80f50f74fa19a602f450"),
    "MSO30WIN32CLIENT.DLL": (_C2R_COMMON + "Mso30win32client.dll",
        "f1e2763dd5054d190c52f3837e43ec80fbd8ba8df8c6839864505862fc8d10e6"),
    "MSO40UIWIN32CLIENT.DLL": (_C2R_COMMON + "Mso40UIwin32client.dll",
        "fc1ecc815c8a93f6c0440323c35929641f7b783dff0110cfa153e22b605235b4"),
    "MSO50WIN32CLIENT.DLL": (_C2R_COMMON + "Mso50win32client.dll",
        "58bf13655c323adcf3af9468ea939a951cea83566ac3af2c9bf5a49823256fc6"),
    "MSO98WIN32CLIENT.DLL": (_C2R_COMMON + "Mso98win32client.dll",
        "6ed2ab711d99d6df2460b3a2572139b25db47b54c232223aae7969282d29d145"),
    "MSORES.DLL": (_C2R_COMMON + "MSORES.DLL",
        "a643c27a1ed61c8114396dedb07e5372416e8f30f3e50249a56371c206ecdcf9"),
    "MSO40UIRES.DLL": (_C2R_COMMON + "MSO40UIRES.DLL",
        "31bbb56844c420e7c939dd0da309588b0a9af00fa47857bff40de067087deecd"),
    "MSO99LRES.DLL": (_C2R_COMMON + "MSO99LRES.DLL",
        "be29d2c56c402a2e89220b6fd1a7a4d70a2a98dab2854a3a6b2d67f6bd850fd4"),
    "MSOINTL.DLL": (_C2R_COMMON + "1033/MSOINTL.DLL",
        "b65e042594bb9f6e39fbe05a0c69ec36c2bd4a704390af411da483581640aadb"),
    "MSOINTL30.DLL": (_C2R_COMMON + "1033/msointl30.dll",
        "95f2dfd6fcd57961ba78f87ded83121a61991dff9e7c440b93078b9ae592c746"),
    "OFFICE.ODF": (_C2R_COMMON + "Cultures/OFFICE.ODF",
        "8d5894e2f8e1d39e5651a23cfa91ee9e574eeb198ac4a91874ff66cf0fa22bcf"),
    "MSMAPI32.DLL": ("root/vfs/ProgramFilesCommonX64/SYSTEM/MSMAPI/1033/MSMAPI32.DLL",
        "f97381245ed0d78907bd5e5d345a84cc5523ee53bb68e7398ca696fd1be7097a"),
    "MAPIR.DLL": (_C2R_OFFICE + "1033/MAPIR.DLL",
        "9fb8d6dd4c711838984f3362c9e5d7a70e3fd038c541803ff6bd8c353684949f"),
    "UCRTBASE.DLL": (_C2R_OFFICE + "UCRTBASE.DLL",
        "fbed69a52fdcf571dd37fe4cc63cb86ed3732b5b998807f14968788027c00754"),
    "VCRUNTIME140.DLL": (_C2R_OFFICE + "vcruntime140.dll",
        "a06c9ea4f815dac75d2c99684d433fbfc782010fae887837a03f085a29a217e8"),
    "VCRUNTIME140_1.DLL": (_C2R_OFFICE + "vcruntime140_1.dll",
        "6d3a6cde6fc4d3c79aabf785c04d2736a3e2fd9b0366c9b741f054a13ecd939e"),
    "MSVCP140.DLL": (_C2R_OFFICE + "msvcp140.dll",
        "1e57a6df9e3742e31a1c6d9bff81ebeeae8a7de3b45a26e5079d5e1cce54cd98"),
    "CONCRT140.DLL": (_C2R_OFFICE + "concrt140.dll",
        "5e0e8eac57b86e2de7ca7d6e8d34dddea602ce3660208fb53947a027635d59a1"),
    "MSVCP140_ATOMIC_WAIT.DLL": ("root/vfs/System/msvcp140_atomic_wait.dll",
        "c9fd25862b1b8b2977bf188a4e0c4460dade43c31710283c2b42dbd3b15b4317"),
    # Office's telemetry library: MSO20WIN32CLIENT.DLL ends the process on purpose if it can't be loaded.
    "MSOARIA.DLL": (_C2R_OFFICE + "MSOARIA.DLL",
        "c3c0a2583473fe680d2e97c065bb24ff5fe16e1696d0fb251b6a6a76b3f48a6d"),
    "ADAL.DLL": (_C2R_COMMON + "ADAL.DLL",
        "de345120b957de72729bd11d0b826fb69542475ce35b7597860a02c1af96f121"),
    # The Inbox Repair Tool.
    "SCANPST.EXE": (_C2R_OFFICE + "SCANPST.EXE",
        "ac52fda5c7aa5dca5ccdc2130671ab67e08890b519878fc1a1ed366212d1173b"),
    "SCNPST32.DLL": (_C2R_OFFICE + "SCNPST32.DLL",
        "bc4f8290b316ffdae5e85b0b7637ad2c7a5631f00e8d1dff9f67af245900227b"),
    "SCNPST64.DLL": (_C2R_OFFICE + "SCNPST64.DLL",
        "9d47d3bd7aaeefc70c6917f88eecca21e440e3a332cb137e403984e68e55497d"),
    "SCNPST64C.DLL": (_C2R_OFFICE + "SCNPST64C.DLL",
        "69837966e1b44026b4b96fd588320ef324e2a87ab4c0b253739aa3a3a5680dbb"),
    # Outlook's own code and English texts, for outlook2024_rules.py.
    "OUTLOOK.EXE": (_C2R_OFFICE + "OUTLOOK.EXE",
        "8012672ee071b81bee7104b4944686a828e2fc1113f40c5f3f24531dcd416e36"),
    "OUTLOOKSERVICING.DLL": (_C2R_OFFICE + "OutlookServicing.DLL",
        "b746a808a8e2122772fe51b2fad1a19b0b67444538305c2f330d9a9b006c8535"),
    # Outlook's remote procedure calls to other programs, which OUTLOOK.EXE delay-loads.
    "OUTLRPC.DLL": (_C2R_OFFICE + "OUTLRPC.DLL",
        "acfa4f01390e5e7083d2696ff7b81bcbe958bbe0427aa6c501611c4777da6aa8"),
    "RICHED20.DLL": (_C2R_COMMON + "RICHED20.DLL",
                     "3e787231f9d7880fcc0ea5d002f3fca69dfdf3c3b7330900b3bfc2dcd350d64c"),
    "OUTLLIBR.DLL": (_C2R_OFFICE + "1033/OUTLLIBR.DLL",
        "db3695a78508b20c477eb7d379fd7ab4fa3d14d1acf1de20f1b52c5f1d41e4b6"),
}

# Microsoft 365's classic Outlook, from the Current Channel, comes from the same server too, in the same two streams.
OUTLOOK365_DIR = os.environ.get("OUTLOOK365_DIR", os.path.join(binary.CACHE_DIR, "OUTLOOK365-FILES"))
OUTLOOK365_FILES: Dict[str, Tuple[str, str]] = {
    "OLMAPI32.DLL": (_C2R_OFFICE + "OLMAPI32.DLL",
        "825c785ce7328f4225c221d81dde5ca5efb435cd8fb63193ab700ebd50b5d769"),
    "MSPST32.DLL": (_C2R_OFFICE + "MSPST32.DLL",
        "935b61e6e920c0fc056f7b92a4b66467e9ba73ef99528cc500977e01d391e72b"),
    "PSTPRX32.DLL": (_C2R_OFFICE + "PSTPRX32.DLL",
        "0c865e93001ef27a8bec5cf9f3c45284bba8afc27f7ef20db986e8cb0118cc03"),
    "CONTAB32.DLL": (_C2R_OFFICE + "CONTAB32.DLL",
        "f4958b57be7cf8657f71375a72728d4f4998e94fc4e7633d8943a2518d5d7bc2"),
    "OUTLMIME.DLL": (_C2R_OFFICE + "OUTLMIME.DLL",
        "ddfab9aac6e7dec2025902af6c55da528c0c6b84afe24948d29eb6f5ae4c711b"),
    "EXSEC32.DLL": (_C2R_OFFICE + "EXSEC32.DLL",
        "ba66ca891a1f9bcc6d151a57a69b83db7b1fec446aec82256f38245bd38f7fc7"),
    "MSO.DLL": ("root/vfs/ProgramFilesCommonX64/Microsoft Shared/Office16/MSO.DLL",
        "9b90f6679ce082354e132172b93413de1d20bff28b82562bb178b19921fd121a"),
    "MSO20WIN32CLIENT.DLL": ("root/vfs/ProgramFilesCommonX64/Microsoft Shared/Office16/Mso20win32client.dll",
        "518a43b76b4ae4b8f4c57b1fc2a456bcebcd418ec41c2bdb233ae0eb1a459ff4"),
    "MSO30WIN32CLIENT.DLL": ("root/vfs/ProgramFilesCommonX64/Microsoft Shared/Office16/Mso30win32client.dll",
        "94fd54bd05b5f43c2610a4f024b37c428a0e42a2d59d90ed332054220d92297d"),
    "MSO40UIWIN32CLIENT.DLL": ("root/vfs/ProgramFilesCommonX64/Microsoft Shared/Office16/Mso40UIwin32client.dll",
        "3b6a283ed899fe00d99d4b4b6c30b547c4e1e8189ebaf3dd7367e70132f9162c"),
    "MSO50WIN32CLIENT.DLL": ("root/vfs/ProgramFilesCommonX64/Microsoft Shared/Office16/Mso50win32client.dll",
        "16c0a8a8cdbdd8eb7cb67f2838b5287281b7856372e4508485ae167c3b3d92bc"),
    "MSO98WIN32CLIENT.DLL": ("root/vfs/ProgramFilesCommonX64/Microsoft Shared/Office16/Mso98win32client.dll",
        "ff263b37c8f46fb5b36698f48fe0523ea06171ab50670109b20d8d84e04b8bc0"),
    "MSORES.DLL": ("root/vfs/ProgramFilesCommonX64/Microsoft Shared/Office16/MSORES.DLL",
        "ea44d0ed94c17906725e4f978abfb40cdb6108af39e0c991a2d7ee057d235d9e"),
    "MSO40UIRES.DLL": ("root/vfs/ProgramFilesCommonX64/Microsoft Shared/Office16/MSO40UIRES.DLL",
        "eef1220690cfaefa6819ef76b89297ff1706818cab28116ee06a0d85236e5b82"),
    "MSO99LRES.DLL": ("root/vfs/ProgramFilesCommonX64/Microsoft Shared/Office16/MSO99LRES.DLL",
        "d680f558c64040e306196a37a080189acbab1c4dcd12bdee7e87b1fc53b6b039"),
    "MSOINTL.DLL": ("root/vfs/ProgramFilesCommonX64/Microsoft Shared/Office16/1033/MSOINTL.DLL",
        "0d2450f85fb8abec614e49010659b39346f0340cabac8badf8e2864b188042b4"),
    "MSOINTL30.DLL": ("root/vfs/ProgramFilesCommonX64/Microsoft Shared/Office16/1033/msointl30.dll",
        "691118af91c07ace6334a699942fadb9149d91a902b3046415c7a37a5ad46a71"),
    "OFFICE.ODF": ("root/vfs/ProgramFilesCommonX64/Microsoft Shared/Office16/Cultures/OFFICE.ODF",
        "0498def06db7461df2555e279ffd2a320c15b5f19032cb281d4a640c235c3b2c"),
    "MSMAPI32.DLL": ("root/vfs/ProgramFilesCommonX64/SYSTEM/MSMAPI/1033/MSMAPI32.DLL",
        "caf96c60fb9bb5435bfcc2cbf73366d5fb27610445a1c88f23b04a5adcacae57"),
    "MAPIR.DLL": (_C2R_OFFICE + "1033/MAPIR.DLL",
        "7f2675fbc0aa084342151e15319c12386bb9826d586b9f010efe9bf491bb2383"),
    "UCRTBASE.DLL": (_C2R_OFFICE + "UCRTBASE.DLL",
        "4f199491f014f958d8ee9595e5aadc47471897fb8615c42ff9f18cf0bedce666"),
    "VCRUNTIME140.DLL": (_C2R_OFFICE + "vcruntime140.dll",
        "f6889aff789072da77b0a78a6766f5bdc9e8226833fa08d38501cd38878016e6"),
    "VCRUNTIME140_1.DLL": (_C2R_OFFICE + "vcruntime140_1.dll",
        "141eb678dff8ccff19a5e709d4222a63d800c403b3f08edef81357861ff9acd1"),
    "MSVCP140.DLL": (_C2R_OFFICE + "msvcp140.dll",
        "5bfc032197c6339c442561fc432b2ae70969c1b893eb98e2495b6ec230bd2364"),
    "CONCRT140.DLL": (_C2R_OFFICE + "concrt140.dll",
        "8da8591e2ce60c89ad87ba1d2a3c7bacad420b37a64f0471f6b5c596201936d7"),
    "MSVCP140_ATOMIC_WAIT.DLL": (_C2R_OFFICE + "msvcp140_atomic_wait.dll",
        "d8ba8e55dd3d3166b165f8e66b8523428db5d890e53a4d0836f2fd2cea5da99f"),
    # Office's telemetry library: MSO20WIN32CLIENT.DLL ends the process on purpose if it can't be loaded.
    "MSOARIA.DLL": (_C2R_OFFICE + "MSOARIA.DLL",
        "b96b7a880d1ded2d0e90ec48a38f352657f8763444facdd7d8c9a09a4e035b4b"),
    "ADAL.DLL": ("root/vfs/ProgramFilesCommonX64/Microsoft Shared/Office16/ADAL.DLL",
        "031ba6905a991b340186b3a32b96f04a96ff7557dff0a83cf1d75984c22a08f3"),
    # The Inbox Repair Tool.
    "SCANPST.EXE": (_C2R_OFFICE + "SCANPST.EXE",
        "7b1219a0fef70125516a3ec03238532ab5a7758a52d9e23e525a9b7e90a866e6"),
    "SCNPST32.DLL": (_C2R_OFFICE + "SCNPST32.DLL",
        "100bdd556f0540c66caca7e94ef280ece5b6f5271179bcefb4b5a758f0790a6b"),
    "SCNPST64.DLL": (_C2R_OFFICE + "SCNPST64.DLL",
        "dff96f83dedeb4cbb373578083524341f6945f50933d092926303667c1bfdb5b"),
    "SCNPST64C.DLL": (_C2R_OFFICE + "SCNPST64C.DLL",
        "e5c6ebdbea5e07c584acac471e0a2f9ae56ec73e123eedc5a050d938fec540ef"),
    # Outlook's own code and English texts, for outlook365_rules.py.
    "OUTLOOK.EXE": (_C2R_OFFICE + "OUTLOOK.EXE",
        "172f6753509657f954a94d1cd1f09bd003067529353590ccc925bc1e134a5fad"),
    "OUTLOOKSERVICING.DLL": (_C2R_OFFICE + "OutlookServicing.DLL",
        "e80b74bdee46c0f24eb7e8741b7750a0df7c47fac18ea72eb1075e8334c0d8bf"),
    # Outlook's remote procedure calls to other programs, which OUTLOOK.EXE delay-loads.
    "OUTLRPC.DLL": (_C2R_OFFICE + "OUTLRPC.DLL",
        "237989ea3365a5f34fee72f2d554fe0b6751c5be2e6515a9c6dd18231553a257"),
    "RICHED20.DLL": (_C2R_COMMON + "RICHED20.DLL",
                     "03c36da2a4766b56fee2130c934259092d28faf2db6c1893405d3f0b32b4d44f"),
    "OUTLLIBR.DLL": (_C2R_OFFICE + "1033/OUTLLIBR.DLL",
        "08d59978bfe661448f1d3650fdb20f11d84b2d415d850677bd2868e0480a6542"),
}
# The versions whose files come from that server: (their folder, the files, the variable that names the folder)
CLICK_TO_RUN = {"2021": (OUTLOOK2021_DIR, OUTLOOK2021_FILES, "OUTLOOK2021_DIR"),
                "2024": (OUTLOOK2024_DIR, OUTLOOK2024_FILES, "OUTLOOK2024_DIR"),
                "365": (OUTLOOK365_DIR, OUTLOOK365_FILES, "OUTLOOK365_DIR")}


@dataclass(frozen=True)
class OfficePackage:
    """What an Office version's packages record with Windows Installer, beyond the components they publish. Office's
    shared code looks these up when OLMAPI32.DLL starts it."""

    product: str
    components: Dict[str, str]
    features: Tuple[str, ...]
    on_demand: Tuple[Tuple[str, str, str], ...]
    language_product: str
    language_components: Dict[str, str]
    language_features: Tuple[str, ...]
    keys: str
    # The files outside Outlook's folder and the system folder: name and path.
    shared: Dict[str, str]


OFFICE_PACKAGES = {
    "2013": OfficePackage(
        OUTLOOK2013_PRODUCT, OUTLOOK2013_PRODUCT_COMPONENTS, OUTLOOK2013_FEATURES, OUTLOOK2013_ON_DEMAND,
        OUTLOOK2013_LANGUAGE_PRODUCT, OUTLOOK2013_LANGUAGE_COMPONENTS, OUTLOOK2013_LANGUAGE_FEATURES,
        OUTLOOK2013_PRODUCT_KEYS, {
            "MSOINTL.DLL": OUTLOOK2013_MSOINTL,
            "OFFICE.ODF": OUTLOOK2013_PRODUCT_COMPONENTS["{080A94E3-1259-405C-A648-155E8DB6AB6C}"]}),
    "2016": OfficePackage(
        OUTLOOK2016_PRODUCT, OUTLOOK2016_PRODUCT_COMPONENTS, OUTLOOK2013_FEATURES, OUTLOOK2016_ON_DEMAND,
        OUTLOOK2016_LANGUAGE_PRODUCT, OUTLOOK2016_LANGUAGE_COMPONENTS, OUTLOOK2013_LANGUAGE_FEATURES,
        OUTLOOK2013_PRODUCT_KEYS.replace("15.0.4420.1017", "16.0.4266.1001").replace("15.0", "16.0"), {
            **{name: _O2K16_SHARED + "\\" + name for name in OUTLOOK2016_SHARED},
            "MSOINTL.DLL": _O2K16_SHARED + "\\1033\\MSOINTL.DLL", "MSOINTL30.DLL": _O2K16_SHARED + "\\1033\\MSOINTL30.DLL",
            "OFFICE.ODF": _O2K16_SHARED + "\\CULTURES\\OFFICE.ODF"}),
}
OFFICE_PACKAGES["2019"] = OfficePackage(
    OUTLOOK2016_PRODUCT, OUTLOOK2019_PRODUCT_COMPONENTS, OUTLOOK2013_FEATURES, OUTLOOK2019_ON_DEMAND,
    OUTLOOK2016_LANGUAGE_PRODUCT, OUTLOOK2016_LANGUAGE_COMPONENTS, OUTLOOK2013_LANGUAGE_FEATURES,
    OFFICE_PACKAGES["2016"].keys.replace("16.0.4266.1001", "16.0.12026.20320"), {
        **{name: _O2K16_SHARED + "\\" + name for name in OUTLOOK2019_SHARED},
        **{name: OFFICE_PACKAGES["2016"].shared[name] for name in ("MSOINTL.DLL", "MSOINTL30.DLL", "OFFICE.ODF")},
        "MSOARIA.DLL": OUTLOOK2016_FOLDER + "\\MSOARIA.DLL", "ADAL.DLL": _O2K16_SHARED + "\\ADAL.DLL"})
# Office 2021 has the same shared DLLs as Office 2019. Its OLMAPI32.DLL also loads OUTLOOKSERVICING.DLL as MAPI starts,
# unless Outlook has already loaded it.
OFFICE_PACKAGES["2021"] = replace(
    OFFICE_PACKAGES["2019"],
    shared={**OFFICE_PACKAGES["2019"].shared, "OUTLOOKSERVICING.DLL": OUTLOOK2016_FOLDER + "\\OUTLOOKSERVICING.DLL"},
    keys=OFFICE_PACKAGES["2019"].keys.replace("16.0.12026.20320", "16.0.14334.21048"))
# Office 2024's are the same.
OFFICE_PACKAGES["2024"] = replace(
    OFFICE_PACKAGES["2021"], keys=OFFICE_PACKAGES["2021"].keys.replace("16.0.14334.21048", "16.0.17932.21222"))
# So are Microsoft 365's.
OFFICE_PACKAGES["365"] = replace(
    OFFICE_PACKAGES["2024"], keys=OFFICE_PACKAGES["2024"].keys.replace("16.0.17932.21222", "16.0.20625.20142"))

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
                         "2013": "C:\\PROGRAM FILES\\COMMON FILES\\MICROSOFT SHARED\\OFFICE15", "2016": _O2K16_SHARED,
                         "2019": _O2K16_SHARED, "2021": _O2K16_SHARED, "2024": _O2K16_SHARED,
                         "365": _O2K16_SHARED}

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
# Where the Visual C++ 2005 and 2008 run-time libraries go on Windows XP: their assemblies' side-by-side folders, from the
# Directory tables of UltimaterWW.msi and ProPlusWW.msi. The libraries refuse to start in the system folder there.
_WINSXS = "C:\\WINDOWS\\WINSXS\\X86_MICROSOFT."
RUNTIME_FOLDERS = {"2007": _WINSXS + "VC80.CRT_1FC8B3B9A1E18E3B_8.0.50727.42_X-WW_0DE06ACD",
                   "2010": _WINSXS + "VC90.CRT_1FC8B3B9A1E18E3B_9.0.30729.4148_X-WW_D495AC4E"}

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
    "2016": ("OLMAPI32.DLL", "MSMAPI32.DLL", "MSPST32.DLL", "PSTPRX32.DLL", "CONTAB32.DLL", "MAPIR.DLL", "EXSEC32.DLL",
             "OUTLMIME.DLL"),
}
MAPI_FILES["2019"] = MAPI_FILES["2021"] = MAPI_FILES["2024"] = MAPI_FILES["365"] = MAPI_FILES["2016"]
# The DLLs that hold each version's Inbox Repair Tool, beside SCANPST.EXE.
SCANPST_FILES = {"2003": ("SCNPST32.DLL", "SCNPST64.DLL"), "2007": ("SCNPST32.DLL", "SCNPST64.DLL"),
                 "2010": ("SCNPST32.DLL", "SCNPST64.DLL"), "2013": ("SCNPST32.DLL", "SCNPST64.DLL", "SCNPST64C.DLL"),
                 "2016": ("SCNPST32.DLL", "SCNPST64.DLL", "SCNPST64C.DLL"),
                 "2019": ("SCNPST32.DLL", "SCNPST64.DLL", "SCNPST64C.DLL"),
                 "2021": ("SCNPST32.DLL", "SCNPST64.DLL", "SCNPST64C.DLL"),
                 "2024": ("SCNPST32.DLL", "SCNPST64.DLL", "SCNPST64C.DLL"),
                 "365": ("SCNPST32.DLL", "SCNPST64.DLL", "SCNPST64C.DLL")}
# The run-time libraries each version's MAPI imports, from the same CD: Outlook 97's CONTAB32.DLL imports MSVCRT40.DLL.
RUNTIME = {"97": ("MSVCRT.DLL", "MSVCRT40.DLL"), "98": ("MSVCRT.DLL",), "2000": ("MSVCRT.DLL",), "2002": ("MSVCRT.DLL",),
           "2003": ("MSVCRT.DLL",), "2007": ("MSVCR80.DLL",), "2010": ("MSVCR90.DLL", "MSVCP90.DLL"),
           "2013": ("MSVCR100.DLL", "MSVCP100.DLL"),
           "2016": ("UCRTBASE.DLL", "VCRUNTIME140.DLL", "MSVCP140.DLL"),
           "2019": ("UCRTBASE.DLL", "VCRUNTIME140.DLL", "MSVCP140.DLL", "CONCRT140.DLL"),
           "2021": ("UCRTBASE.DLL", "VCRUNTIME140.DLL", "VCRUNTIME140_1.DLL", "MSVCP140.DLL", "CONCRT140.DLL"),
           "2024": ("UCRTBASE.DLL", "VCRUNTIME140.DLL", "VCRUNTIME140_1.DLL", "MSVCP140.DLL",
                    "MSVCP140_ATOMIC_WAIT.DLL", "CONCRT140.DLL")}
RUNTIME["365"] = RUNTIME["2024"]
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


def _extract_click_to_run(version: str, iso: str, folder: str, lists: Dict[str, Tuple[str, str]],
                          files: Dict[str, Tuple[str, str, str]]) -> None:
    """Every file that `files` lists, from a Click-to-Run image's streams, into the cache. A stream's list gives each
    file as ranges of the stream, each stored as it is or compressed with zlib, with the SHA-256 of what is stored."""
    if not os.path.exists(iso):
        raise RuntimeError(f"The Outlook {version} image wasn't found at {iso}: set OUTLOOK{version}_ISO")
    target = os.path.join(binary.CACHE_DIR, f"outlook{version}")
    os.makedirs(target, exist_ok=True)
    for culture, (cabinet, listing) in lists.items():
        with tempfile.TemporaryDirectory() as tmp:
            stream = f"{folder}stream.x64.{culture}.dat"
            subprocess.run(["bsdtar", "-xf", iso, "-C", tmp, folder + cabinet, stream], check=True)
            subprocess.run(["cabextract", "-q", "-d", tmp, "-F", listing, os.path.join(tmp, folder, cabinet)], check=True,
                           stderr=subprocess.DEVNULL)
            with open(os.path.join(tmp, listing), encoding="utf-8-sig") as f:
                text = f.read()
            with open(os.path.join(tmp, stream), "rb") as f:
                for name, (where, member, sha256) in files.items():
                    if where != culture:
                        continue
                    entry = re.search(r'<File Path="%s" LocalSizeInBytes="(\d+)"[^>]*>(.*?)</File>' % re.escape(member),
                                      text, re.S)
                    if entry is None:
                        raise RuntimeError(f"{member} isn't in {listing}")
                    data = bytearray(int(entry.group(1)))
                    for row in re.finditer(r'<Range SourceOffset="(\d+)" SourceLength="(\d+)" FileOffset="(\d+)" '
                                           r'FileLength="(\d+)" SourceSHA256="([0-9A-F]+)"', entry.group(2)):
                        start, size, offset, stored = (int(row.group(n)) for n in range(1, 5))
                        f.seek(offset)
                        raw = f.read(stored)
                        if hashlib.sha256(raw).hexdigest().upper() != row.group(5):
                            raise RuntimeError(f"{member} has a damaged range at {offset} in {stream}")
                        data[start:start + size] = zlib.decompress(raw) if stored != size else raw
                    extracted = os.path.join(tmp, name)
                    with open(extracted, "wb") as out:
                        out.write(data)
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
    if version == "2016":
        if name not in OUTLOOK2016_FILES:
            raise KeyError(f"Outlook 2016's {name} isn't known")
        target = os.path.join(binary.CACHE_DIR, "outlook2016", name)
        if not os.path.exists(target):
            _extract_office_cabinets("2016", OUTLOOK2016_ISO, OUTLOOK2016_FILES)
        return target
    if version == "2019":
        if name not in OUTLOOK2019_FILES:
            raise KeyError(f"Outlook 2019's {name} isn't known")
        target = os.path.join(binary.CACHE_DIR, "outlook2019", name)
        if not os.path.exists(target):
            _extract_click_to_run("2019", OUTLOOK2019_ISO, _C2R19_DATA, _C2R19_LISTS, OUTLOOK2019_FILES)
        return target
    if version in CLICK_TO_RUN:
        folder, files, variable = CLICK_TO_RUN[version]
        if name not in files:
            raise KeyError(f"Outlook {version}'s {name} isn't known")
        target = os.path.join(binary.CACHE_DIR, "outlook" + version, name)
        if not os.path.exists(target):
            member, sha256 = files[name]
            source = os.path.join(folder, member)
            if not os.path.exists(source):
                raise RuntimeError(f"Outlook {version}'s {name} wasn't found at {source}: set {variable}")
            _check(source, sha256, source)
            os.makedirs(os.path.dirname(target), exist_ok=True)
            shutil.copyfile(source, target)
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


# The component for OUTLRPC.DLL (Global_Outlook_OutlRPC) of the Office packages from 2013 on. MSO.DLL looks it up when
# Outlook loads the DLL, and starts a repair when the file isn't there.
OUTLRPC_COMPONENTS = {"2013": "{D199FECB-66C6-4DDB-97BE-07D24DE0056F}", **dict.fromkeys(
    ("2016", "2019", "2021", "2024", "365"), "{25D8A436-A3C5-437F-A3D0-5A7D7056171E}")}


def install_outlrpc(emu, version: str) -> None:
    """OUTLRPC.DLL in the Office folder, as setup installs it: Outlook's remote procedure calls to other programs."""
    folder = OUTLOOK2013_FOLDER if version == "2013" else OUTLOOK2016_FOLDER
    emu.libraries["OUTLRPC.DLL"] = path(version, "OUTLRPC.DLL")
    emu.files[folder + "\\OUTLRPC.DLL"] = HostFile(path(version, "OUTLRPC.DLL"))
    products = emu.state["installed_products"]
    products[OUTLOOK2013_PRODUCT if version == "2013" else OUTLOOK2016_PRODUCT][OUTLRPC_COMPONENTS[version]] = (
        folder + "\\OUTLRPC.DLL")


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
    places = {"2007": OUTLOOK2007_PLACES, "2010": OUTLOOK2010_PLACES, "2013": OUTLOOK2013_PLACES,
              "2016": OUTLOOK2016_PLACES, "2019": OUTLOOK2016_PLACES, "2021": OUTLOOK2016_PLACES,
              "2024": OUTLOOK2016_PLACES, "365": OUTLOOK2016_PLACES}.get(version, {})
    for name in MAPI_FILES[version]:
        # Wherever an earlier install put the file, so no older copy is left to be loaded instead.
        for key in [key for key in emu.files if key.upper().endswith("\\" + name)]:
            emu.files[key] = HostFile(path(version, name))
        emu.files[places.get(name, folder) + "\\" + name] = HostFile(path(version, name))
        libraries[name] = path(version, name)
    if version not in OFFICE_SHARED_FOLDERS:
        emu.files[folder + "\\MAPISP32.EXE"] = HostFile(path(version, "MAPISP32.EXE"))
        emu.__dict__.setdefault("programs", set()).add("MAPISP32.EXE")
    if version in OFFICE_SHARED_FOLDERS:
        emu.files[OFFICE_SHARED_FOLDERS[version] + "\\MSO.DLL"] = HostFile(path(version, "MSO.DLL"))
        libraries["MSO.DLL"] = path(version, "MSO.DLL")
        if version in ("2010", "2013"):
            for name in ("MSORES.DLL", "OFFICE.ODF", "MSOINTL.DLL"):
                libraries[name] = path(version, name)
        if version in OFFICE_PACKAGES:
            for name, where in OFFICE_PACKAGES[version].shared.items():
                emu.files[where] = HostFile(path(version, name))
                libraries[name] = path(version, name)
    if version in MAPI_FOLDERS:
        from . import registry

        for name in MAPI_FILES[version][1:]:
            emu.files[MAPI_FOLDERS[version] + "\\" + name] = HostFile(path(version, name))
        # MSMAPI32.DLL reads the MAPISVC.INF beside it.
        emu.files[MAPI_FOLDERS[version] + "\\MAPISVC.INF"] = HostFile(path(version, "MAPISVC.INF"))
        registry.import_registration(emu, OUTLOOK2000_KEYS, {"<mapi folder>": MAPI_FOLDERS[version]})
    if version == "2003":
        from . import msi

        for category, qualifier, name in OUTLOOK2003_COMPONENTS:
            msi.publish(emu, category, qualifier, OUTLOOK2003_MAPI_FOLDER + "\\" + name)
        emu.files[OUTLOOK2003_MAPI_FOLDER + "\\SCANPST.EXE"] = HostFile(path(version, "SCANPST.EXE"))
        emu.files[OUTLOOK2003_FOLDER + "\\RTFHTML.DLL"] = HostFile(path(version, "RTFHTML.DLL"))
        libraries["RTFHTML.DLL"] = path(version, "RTFHTML.DLL")
        registry.import_registration(emu, OUTLOOK2003_KEYS, {"<outlook folder>": OUTLOOK2003_FOLDER})
    if version == "2007":
        from . import msi, registry

        for category, qualifier, where in OUTLOOK2007_COMPONENTS:
            msi.publish(emu, category, qualifier, where)
        emu.files[OUTLOOK2007_FOLDER + "\\SCANPST.EXE"] = HostFile(path(version, "SCANPST.EXE"))
        registry.import_registration(emu, OUTLOOK2007_KEYS, {"<outlook folder>": OUTLOOK2007_FOLDER})
    if version in ("2010", "2013", "2016", "2019", "2021", "2024", "365"):
        from . import msi, registry

        folder, components = {"2010": (OUTLOOK2010_FOLDER, OUTLOOK2010_COMPONENTS),
                              "2013": (OUTLOOK2013_FOLDER, OUTLOOK2013_COMPONENTS),
                              "2016": (OUTLOOK2016_FOLDER, OUTLOOK2016_COMPONENTS),
                              "2019": (OUTLOOK2016_FOLDER, OUTLOOK2019_COMPONENTS),
                              "2021": (OUTLOOK2016_FOLDER, OUTLOOK2019_COMPONENTS),
                              "2024": (OUTLOOK2016_FOLDER, OUTLOOK2019_COMPONENTS),
                              "365": (OUTLOOK2016_FOLDER, OUTLOOK2019_COMPONENTS)}[version]
        for category, qualifier, where in components:
            msi.publish(emu, category, qualifier, where)
        if version in OFFICE_PACKAGES:
            package = OFFICE_PACKAGES[version]
            msi.install_product(emu, package.product, package.components, package.features)
            for category, qualifier, feature in package.on_demand:
                msi.publish(emu, category, qualifier, "", feature)
            msi.install_product(emu, package.language_product, package.language_components, package.language_features)
            registry.import_registration(emu, package.keys, {})
        if version in SCANPST_FILES:
            emu.files[folder + "\\SCANPST.EXE"] = HostFile(path(version, "SCANPST.EXE"))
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
        emu.files[folder + "\\" + name] = HostFile(path(version, name))
        libraries[name] = path(version, name)
    if not emu.module_named("MLANG.DLL") and not load_library_now(emu, "MLANG.DLL", path(version, "MLANG.DLL")):
        raise EmuError("dllmain", "MLANG.DLL's DllMain failed", 0)
    hr = emu.call(emu.module_named("MLANG.DLL").exports["DllRegisterServer"]) & 0xFFFFFFFF
    if hr:
        raise EmuError("setup", f"MLANG.DLL's DllRegisterServer failed: {hr:#x}", 0)


def emulator(version: str = "97", program: str = "SCANPST.EXE"):
    """A machine with a version's Windows Messaging installed and nothing else of Outlook's: its MAPI (install_mapi),
    the run-time libraries its CD installs with it, and the MAPISVC.INF its setup writes. The program it holds is
    the version's Inbox Repair Tool, which MAPI doesn't depend on: a program calls MAPI in it as any client does.
    `program` names another of the version's programs to hold instead."""
    from .emu import Emulator

    file = path(version, program)
    emu = Emulator(data=host_file(file))
    # After the machine: making it imports these modules in the order they depend on each other.
    from . import mapisvc, registry
    from .filesystem import system_directory
    from . import mlang, shlwapi
    from .winapi import WIN10, WIN7_SP1, XP_SP2, XP_SP3, install_component, report_windows

    if version == "2007":
        report_windows(emu, XP_SP2)  # Office 2007 needs Windows XP with Service Pack 2
    if version == "2010":
        report_windows(emu, XP_SP3)  # Office 2010 needs Windows XP with Service Pack 3
    if version in ("2013", "2016"):
        report_windows(emu, WIN7_SP1)  # Office 2013 and 2016 need Windows 7 with Service Pack 1
    if version in ("2019", "2021", "2024", "365"):
        report_windows(emu, WIN10)  # Office 2019 and later need Windows 10
    if version in X64_VERSIONS:
        install_component(emu, shlwapi.INTERNET_EXPLORER_4)  # Windows 7 has Internet Explorer 8, so SHLWAPI.DLL

    # MAPI's runs, of hundreds of millions of blocks, run uncounted, as Outlook's do (emu.BLOCKS_PER_STUB_CALL).
    emu.uncounted_over = 20_000_000
    folder = system_directory(emu).upper()
    emu.module_path = f"{folder}\\{program}".encode()
    emu.files[f"{folder}\\{program}"] = HostFile(file)
    registry.install_windows_keys(emu)
    if version in X64_VERSIONS:
        mlang.install(emu)
    libraries = emu.__dict__.setdefault("libraries", {})
    for name in RUNTIME[version] + SCANPST_FILES.get(version, ()):
        place = RUNTIME_FOLDERS.get(version, folder) if name in RUNTIME[version] else folder
        emu.files[place + "\\" + name] = HostFile(path(version, name))
        libraries[name] = path(version, name)
    if version in SETUP_TABLE:
        mapisvc.install_inf(emu, mapisvc.build_inf(read(version, SETUP_TABLE[version]).decode("cp1252")))
    install_mapi(emu, version)
    emu.windows_fpu()
    emu.hardware_exceptions = True
    return emu


def scanpst_exe(version: str = "97") -> bytes:
    """A version's Inbox Repair Tool, SCANPST.EXE."""
    return read(version, "SCANPST.EXE")
