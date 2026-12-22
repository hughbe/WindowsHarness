"""Outlook 98 as its setup leaves it with Corporate or Workgroup mail support, run as Windows runs it. Every file
comes from the Outlook 98 CD (binary.OUTLOOK98_FILES), checked against its SHA-256.

Outlook 98 installs as Outlook 97 does (outlook97.py), from different files: `emulator()` is outlook97.emulator
with OUTLOOK98, the release whose files, setup tables and registry values are Outlook 98's. The "core" package is
Outlook itself; "mpint" is the Corporate or Workgroup mail support for Windows NT, which brings Outlook 98's MAPI
(5.5) in place of Windows Messaging's. The other mail support, Internet Mail Only, isn't installed.

Outlook 98 needs Internet Explorer 4.01 (it says so and exits when HKEY_LOCAL_MACHINE\\Software\\Microsoft\\Internet
Explorer has no Version value) and loads SHLWAPI.DLL, which Internet Explorer installs (shlwapi.py). The CD's
Internet Explorer is 4.01 Service Pack 1: IE40CIF.CAB's ie40.cif gives its version as 4,72,3110,8.

OLE Automation (OLEAUT32.DLL and OLEPRO32.DLL), VBScript and MSVCRT40.DLL aren't in Outlook 98's packages (the
machine has them from Windows and Internet Explorer), so the Outlook 97 CD's copies run, as for Outlook 97.

Outlook 98's own nickname cache, the names its address boxes complete, is a file named after the profile with the
extension .NICK (nickname_path)."""

from __future__ import annotations

from typing import Optional

from . import binary, outlook97
from .emu import Emulator

OFFICE = outlook97.OFFICE

# Values setup writes itself, by setup table and line number (CORE.STF in the core package, MPINT.STF in mpint)
SETUP_REGISTRY = r"""REGEDIT4

; CORE.STF 305: where Outlook and Office are
[HKEY_LOCAL_MACHINE\Software\Microsoft\Office\8.0]
"BinDirPath"="C:\\OFFICE"
; MPINT.STF 62, 63 and 94: Corporate or Workgroup mail support, with MAPI32.DLL in the system folder
[HKEY_LOCAL_MACHINE\Software\Microsoft\Office\8.0\Outlook\OMI]
"OMIPath"="C:\\WINDOWS\\SYSTEM32\\mapi32.dll"
[HKEY_LOCAL_MACHINE\Software\Microsoft\Office\8.0\Outlook\Setup]
"MailSupport"=dword:00000001
"LastMailSupport"=dword:00000001
; MPINT.STF 91, 421, 496 and 497: the Exchange client extensions; 38: the forms registry provider; CORE.STF 249
[HKEY_LOCAL_MACHINE\Software\Microsoft\Exchange\Client\Extensions]
"Outlook Setup Extension"="4.0;Outxxx.dll;7;000000000000000;0000000;OutXXX"
"Internet Mail"="4.0;minet32.dll;2;01111111111100;1001010;IMAIL"
"Exchange Extensions"="4.0;emsuix32.dll;7;011111111111110;1111011100,"
"Remote Exchange Extensions"="4.0;emsui32.dll;6;111;111;MSEMS"
[HKEY_LOCAL_MACHINE\Software\Microsoft\Exchange\Forms Registry]
"Provider"="emsuix32.dll"
[HKEY_LOCAL_MACHINE\Software\Microsoft\Exchange\Exchange Provider]
"Rpc_Binding_Order"="ncalrpc,ncacn_ip_tcp,ncacn_spx,ncacn_np,netbios,ncacn_vns_spp"
"""

# CORE.STF line 55's "OutCore Files Group", copied into the Outlook folder (CORE.INF): its data files
OFFICE_FILES = ("OUTLBAR.INF", "OUTFORM.DAT", "WELCOME.MSG",
                "FILTERS.TXT")  # FILTERS.TXT: line 78, the junk e-mail filter's description, to the same folder
_CORE = OFFICE_FILES + ("EXSEC32.DLL", "OUTLAS.DLL", "OUTLOOK.EXE", "OUTLLIB.DLL", "MSO97.DLL", "MSO7ENU.DLL", "OUTLRPC.DLL",
         "OUTLOOK.SRG", "OUTLSPEC.INI", "RICHED20.DLL", "STDOLE2.TLB", "MSOUTL85.OLB", "ASYCFILT.DLL", "DLGSETP.DLL")
_MPINT = ("MPINT.STF", "MAPI32.DLL", "GAPI32.DLL", "MSPST32.DLL", "CONTAB32.DLL", "MAPISP32.EXE", "EMSUIX32.DLL",
          "WMSUI32.DLL", "RICHED32.DLL", "MSVCRT.DLL", "MINET32.DLL", "EMSABP32.DLL", "EMSMDB32.DLL", "EMSUI32.DLL")
# The extension files in the Addins folder: those Outlook 97's setup copies that Outlook 98's packages also have, and
# the Rules Wizard's rwiz1.ecf, which CORE.STF line 56 copies there with the rest of CORE.INF's [OutCore Addins
# Group]. It names OUTLLIB.DLL's ExchEntryPoint, so Outlook 98's Rules Wizard is OUTLLIB's own code.
ADDIN_FILES = ("dlgsetp.ecf", "cserve.ecf", "msn.ecf", "EMSUIX.ECF", "MAIL3.ECF", "MSFSMENU.ECF", "MSFSPROP.ECF",
               "ccmxp.ecf", "minet.ecf", "msspc.ecf", "awfext.ecf", "rwiz1.ecf")

# MPINT.STF line 772: the forms copied to the Office folder's Forms. Lines 779 to 781 and, unless Schedule+ is Outlook's
# calendar, 786 register them, and 787 removes the sections "cfg", "cfg icos1" and "cfg icos2" again.
FORMS = {name: ("OL98/FORMS/" + name, section) for name, (_member, section, _) in binary.OUTLOOK98_FORMS.items()}
REGISTERED_FORMS = (
    "activity.cfg", "appt.cfg", "contact.cfg", "doc.cfg", "exitem.cfg", "ipm.cfg", "note.cfg", "ooftmpl.cfg",
    "post.cfg", "postit.cfg", "remote.cfg",
    "repltmpl.cfg", "report.cfg", "resend.cfg", "task.cfg", "taskreq.cfg",
    "secure.cfg", "sign.cfg", "smimes.cfg", "smimee.cfg", "taskdec.cfg", "taskupd.cfg", "taskacc.cfg", "cnfnot.cfg",
    "cnfres.cfg", "recall.cfg", "rclrpt.cfg",
    "schdcncl.cfg", "schdreq.cfg", "schdresn.cfg", "schdresp.cfg", "schdrest.cfg")

OUTLOOK98 = outlook97.Release(
    "Outlook 98",
    files={**{name: "OL98/" + name for name in _CORE + _MPINT + tuple(a.upper() for a in ADDIN_FILES)}},
    srg_files=("OUTLOOK.SRG",),
    office_files=OFFICE_FILES,
    # CORE.STF line 409: Outlook's S/MIME security (ExSec32.dll), which a message form loads, in the system folder
    # OUTLAS.DLL, the junk e-mail filter, is in the Office folder ("OutCore Files Group", line 55)
    libraries={"EXSEC32.DLL": None, "OUTLAS.DLL": OFFICE},
    addin_files=ADDIN_FILES,
    actors=(),
    type_library="MSOUTL85.OLB",
    setup_registry=SETUP_REGISTRY,
    setup_table="MPINT.STF",
    forms=FORMS,
    registered_forms=REGISTERED_FORMS,
    removed_form_sections=("cfg", "cfg icos1", "cfg icos2"),
    internet_explorer="4.72.3110.8",
)


def emulator(profile: Optional[str] = "Outlook", real_mapi: bool = True, **kwargs) -> Emulator:
    """An emulator with Outlook 98 installed and a profile named `profile`, made with Outlook 98's own MAPI
    (outlook97.emulator with OUTLOOK98)."""
    return outlook97.emulator(profile=profile, real_mapi=real_mapi, outlook=OUTLOOK98, **kwargs)


# ----- the nickname cache -----------------------------------------------------------------------------------------
# OUTLLIB.DLL 8.5 keeps the names typed in address boxes in a file. Its name is the profile's name (PR_PROFILE_NAME
# of the profile section {00020D0A-0000-0000-C000-000000000046}) with ".NICK" added, after characters a file name
# can't hold are made spaces; its folder is Outlook's folder under the user's Application Data. The full path is kept
# in HKEY_CURRENT_USER\Software\Microsoft\Office\8.0\Outlook\AutoNameCheck's NicknamePath value once Outlook has made
# it.

HKEY_CURRENT_USER = 0x80000001
AUTONAMECHECK = "Software\\Microsoft\\Office\\8.0\\Outlook\\AutoNameCheck"


def nickname_path(emu) -> Optional[str]:
    """The nickname cache's path as Outlook keeps it in AutoNameCheck's NicknamePath value, or None before Outlook
    has made it."""
    from . import registry

    table = registry.table(emu)
    key = table.find((HKEY_CURRENT_USER, AUTONAMECHECK))
    for name, (_kind, data) in (table[key] if key else {}).items():
        if name.lower() == "nicknamepath":
            return bytes(data).rstrip(b"\0").decode("cp1252")
    return None


def nickname_cache(emu) -> Optional[bytes]:
    """The nickname cache file's bytes, or None when there is none."""
    from . import filesystem

    path = nickname_path(emu)
    if path is None:
        return None
    found = emu.files.get(filesystem.full_path(emu, path))
    return bytes(found) if found is not None else None
