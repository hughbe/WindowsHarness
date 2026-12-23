"""Outlook 97 as its setup leaves it, and run as Windows runs it: OUTLOOK.EXE's own start-up, which calls
OUTLLIB.DLL (Outlook) and MSO97.DLL (Office's shared code). Every file comes from the Outlook 97 CD (binary.py),
checked against its SHA-256.

`emulator()` makes an emulator with Outlook installed in C:\\OFFICE: the files Outlook reads, the registry files
setup merges, MAPISVC.INF (from setup's own table), a profile named "Outlook" with a Personal Folders file, and the
type libraries. `install_rules_wizard()` adds the Rules Wizard as its installer does: RULESWIZ.DLL and the two ECF
files Outlook finds in its Addins folder. `start()` runs Outlook until it waits for the user.

Only Outlook's and Office's own code runs, with RULESWIZ.DLL when it is installed; the other DLLs Outlook loads
are stood in for (VBScript, Rich Edit 2.0, MAPI and so on)."""

from __future__ import annotations

import struct
from dataclasses import dataclass, field
from typing import Callable, Dict, List, Optional, Tuple

from . import binary, clock, mapi, mapisys  # noqa: I001  (mapisys before mapisvc, as the emulator imports them)
from . import mapisvc, registry
from .emu import EmuError, Emulator, HostFile

OFFICE = "C:\\OFFICE"
ADDINS = OFFICE + "\\ADDINS"
ACTORS = OFFICE + "\\Actors"
PST = "C:\\WINDOWS\\outlook.pst"
SYSTEM = "C:\\WINDOWS\\SYSTEM"
SRG_FILES = ("OUTLOOK.SRG", "FATNS.SRG", "MISC.SRG", "MISC2.SRG", "MSOFFICE.SRG", "HLINK.SRG")
# The extension files setup copies into the Addins folder whatever is installed (Outlook.inf's [rcore_addins]),
# with their names as on the CD. Outlook reads each; it loads an extension's DLL only when that DLL is there.
ADDIN_FILES = ("dlgsetp.ecf", "cserve.ecf", "msn.ecf", "EMSUIX.ECF", "ETEXCH.ECF", "MAIL3.ECF", "MSFSMENU.ECF",
               "MSFSPROP.ECF", "ccmxp.ecf", "minet.ecf", "msspc.ecf", "awfext.ecf")


# Values setup writes itself (OUTLOOK.STF's AddRegData lines, by line number), rather than through the .SRG files
# Outlook registers when it first runs.
SETUP_REGISTRY = r"""REGEDIT4

; 24 and 43: where Outlook and Office are
[HKEY_LOCAL_MACHINE\Software\Microsoft\Outlook\Application]
"DefaultLocalPath"="C:\\OFFICE"
[HKEY_LOCAL_MACHINE\Software\Microsoft\Office\8.0]
"BinDirPath"="C:\\OFFICE"
; 1201: Outlook's own entry in the Exchange client's extension list. 5534-5536, in Core Files: Exchange's extensions
; (EMSUIX32.DLL, which gives the Inbox Assistant; ETEXCH32.DLL, which isn't installed here, so Outlook can't load it;
; EMSUI32.DLL's remote mail extension, there with install_exchange_client)
[HKEY_LOCAL_MACHINE\Software\Microsoft\Exchange\Client\Extensions]
"Outlook Setup Extension"="4.0;Outxxx.dll;7;000000000000000;0000000;OutXXX"
"Exchange Extensions"="4.0;emsuix32.dll;7;011111111111110;1111011100,"
"etexch"="4.0;etexch32.dll;1;0000011000110;;MSEMS"
"Remote Exchange Extensions"="4.0;emsui32.dll;6;111;111;MSEMS"
; 3111 and 3113
[HKEY_LOCAL_MACHINE\Software\Microsoft\Exchange\Forms Registry]
"Provider"="emsuix32.dll"
[HKEY_LOCAL_MACHINE\Software\Microsoft\Exchange\Exchange Provider]
"Rpc_Binding_Order"="ncalrpc,ncacn_ip_tcp,ncacn_spx,ncacn_np,netbios,ncacn_vns_spp"
; 6631: the Office Assistant's characters, and 6624-6625 their file types
[HKEY_LOCAL_MACHINE\Software\Microsoft\Office\8.0\Common\Assistant]
"AsstPath"="C:\\OFFICE\\Actors"
[HKEY_CLASSES_ROOT\.act]
@="Office.Actor"
[HKEY_CLASSES_ROOT\.acp]
@="Office.ActorPreview"
"""


@dataclass(frozen=True)
class Release:
    """What one release of Outlook's setup installs, where releases differ. Outlook 97's is OUTLOOK97;
    outlook98.py has Outlook 98's."""
    name: str
    # {module or file name: the name binary.py caches it under}, for the files that aren't cached under their own name
    files: Dict[str, str] = field(default_factory=dict)
    srg_files: Tuple[str, ...] = SRG_FILES
    office_files: Tuple[str, ...] = ()  # other files setup copies into the Office folder
    # more run-time libraries setup copies, as CD_LIBRARIES: {name: folder, None for the system folder}
    libraries: Dict[str, Optional[str]] = field(default_factory=dict)
    addin_files: Tuple[str, ...] = ADDIN_FILES
    actors: Tuple[str, ...] = ("clippit.act", "logo.act")
    type_library: str = "MSOUTL8.OLB"  # Outlook's object library, in the Office folder
    setup_registry: str = SETUP_REGISTRY
    setup_table: str = "OUTLOOK.STF"  # the setup table that holds MAPISVC.INF's lines (AddMapiSvcLine)
    # The forms setup copies to Outlook's Forms folder, by name: (the file's cache name, its setup section); and those
    # setup's RegisterForm registers, in order (register_forms). None: Outlook 97's (OUTLOOK97_FORMS, REGISTERED_FORMS)
    forms: Optional[Dict[str, Tuple[str, str]]] = None
    registered_forms: Optional[Tuple[str, ...]] = None
    removed_form_sections: Optional[Tuple[str, ...]] = None  # the sections removed after that (REMOVED_FORM_SECTIONS)
    # Internet Explorer's version, for a release that needs it installed first (shlwapi.install_internet_explorer)
    internet_explorer: Optional[str] = None
    # A release that Windows Installer installs: install(emu) puts everything its setup does on the machine, in place of
    # the steps emulator() takes for Outlook 97 and 98 from the fields above (install_from_setup_tables)
    install: Optional[Callable[[Emulator], None]] = None
    program: Optional[str] = None  # OUTLOOK.EXE's name in binary.py, for such a release
    folder: str = OFFICE  # the folder of OUTLOOK.EXE and the DLLs
    office: str = "MSO97.DLL"  # Office's shared code, loaded before OUTLLIB.DLL, which imports from it


OUTLOOK97 = Release("Outlook 97")


def release(emu: Emulator) -> Release:
    """The release of Outlook installed on the machine."""
    return emu.__dict__.get("outlook_release", OUTLOOK97)


def emulator(profile: Optional[str] = "Outlook", real_mapi: bool = False, windows95: bool = False,
             ansi_code_page: Optional[int] = None, outlook: Release = OUTLOOK97) -> Emulator:
    """An emulator holding OUTLOOK.EXE, with MSO97.DLL and OUTLLIB.DLL mapped and their DllMains run, and the
    Exchange extension installed, as setup always installs it (install_exchange_extension). With `real_mapi`, Windows
    Messaging's own MAPI is installed and run (install_mapi, realmapi.py) in place of the Python stand-ins, and the
    profile is made with it, as the profile wizard would make it before Outlook starts.

    With `windows95`, the machine is Windows 95 (4.00.950, winapi.WIN95) rather than Windows NT 4.0, with its system
    folder C:\\WINDOWS\\SYSTEM, and Outlook is installed as setup installs it there: Windows Messaging's Windows 95
    copies (WINDOWS95_FILES) and the CD's OLE32.DLL, with MSVCRT20.DLL, which it links to (install_cd_libraries).

    With `ansi_code_page`, the machine's system locale has that ANSI code page (932 for Japanese Windows NT 4.0)
    instead of 1252: set before any of its code runs, as the C runtimes and MAPI read it as they start
    (codepages.set_ansi_code_page).

    `outlook` is the release installed: OUTLOOK97, or another whose files and setup differ (outlook98.OUTLOOK98)."""
    emu = Emulator(binary.path(outlook.program or outlook.files.get("OUTLOOK.EXE", "OUTLOOK.EXE")))
    emu.outlook_release = outlook
    if outlook.internet_explorer:
        from . import shlwapi

        shlwapi.install_internet_explorer(emu, outlook.internet_explorer)
    if ansi_code_page is not None:
        from . import codepages

        codepages.set_ansi_code_page(emu, ansi_code_page)
    if windows95:
        from .winapi import WIN95, report_windows

        report_windows(emu, WIN95)
        emu.system_directory = WINDOWS95_SYSTEM
    # Outlook's runs, with budgets of hundreds of millions, run uncounted (emu.BLOCKS_PER_STUB_CALL): counting
    # costs a third of the time. A small budget a test gives is still counted exactly.
    emu.uncounted_over = 20_000_000
    emu.module_path = (outlook.folder + "\\OUTLOOK.EXE").encode()
    emu.__dict__.setdefault("programs", set()).add("OUTLOOK.EXE")  # COM may start it again as a server (-Embedding)
    registry.install_windows_keys(emu)
    mapi.install(emu)
    # Office's own message boxes, answered as MessageBoxA answers, and the Assistant's welcome, closed
    emu.answer_first = [answer_office_message, close_welcome]
    (outlook.install or install_from_setup_tables)(emu)
    emu.windows_fpu()
    emu.hardware_exceptions = True
    if real_mapi:
        from . import realmapi

        if outlook.install is None:
            install_mapi(emu)
        if outlook.install is None or profile:
            realmapi.initialize(emu)
            if outlook.install is None:
                register_forms(emu)
            if profile:
                realmapi.create_profile(emu, profile, PST)
            realmapi.uninitialize(emu)
    elif profile:
        mapisys.setup_profile(emu, profile, PST)
    emu.run_modal_dialogs = True  # a modal dialog runs and waits for the user, as on Windows
    from .winapi import load_library_now

    for name in (outlook.office, "OUTLLIB.DLL"):  # as Windows' loader does: what each imports from first
        if not emu.module_named(name) and not load_library_now(emu, name, emu.libraries[name]):
            raise EmuError("dllmain", f"{name}'s DllMain failed", 0)
    return emu


def install_from_setup_tables(emu: Emulator) -> None:
    """What Outlook 97's setup, or Outlook 98's, puts on the machine for the release (Release): its files, the values
    its setup table writes, Exchange's extension, GAPI32.DLL and MAPISVC.INF."""
    outlook = release(emu)
    emu.files[OFFICE + "\\OUTLOOK.EXE"] = _on_host(installed_copy(emu, "OUTLOOK.EXE"))
    install_cd_libraries(emu)
    emu.data_libraries = {"MSO7ENU.DLL": binary.path(installed_copy(emu, "MSO7ENU.DLL"))}
    from .filesystem import system_directory

    emu.type_libraries = {system_directory(emu) + "\\STDOLE2.TLB": binary.path(installed_copy(emu, "STDOLE2.TLB")),
                          OFFICE + "\\" + outlook.type_library: binary.path(installed_copy(emu, outlook.type_library))}
    for path, host in emu.type_libraries.items():  # on the disk, where setup copies them and OLEAUT32 opens them
        emu.files[path.upper()] = HostFile(host)
    if "OLEAUT32.DLL" in cd_libraries(emu):
        register_automation(emu)
    for name in outlook.srg_files + outlook.office_files + ("OUTLSPEC.INI",):
        emu.files[OFFICE + "\\" + name] = _on_host(installed_copy(emu, name))
    for name in outlook.addin_files:  # kept by the upper-case path, as every file is, with the CD's spelling shown
        path = (ADDINS + "\\" + name).upper()
        emu.files[path] = _on_host(installed_copy(emu, name.upper()))
        emu.state.setdefault("file_spelling", {})[path] = ADDINS + "\\" + name
    for name in outlook.actors:  # the same way: MSO97.DLL finds them with FindFirstFile(...\*.act)
        path = (ACTORS + "\\" + name).upper()
        emu.files[path] = _on_host(installed_copy(emu, name.upper()))
        emu.state.setdefault("file_spelling", {})[path] = ACTORS + "\\" + name
    registry.import_registration(emu, outlook.setup_registry)
    install_exchange_extension(emu)
    install_gapi(emu)
    mapisvc.install_inf(emu, mapisvc.build_inf(_read(installed_copy(emu, outlook.setup_table)).decode("cp1252")))
    for name in ("MSO97.DLL", "OUTLLIB.DLL", "DLGSETP.DLL"):  # DLGSETP.DLL: Core Files' line 5530
        emu.files[OFFICE + "\\" + name] = _on_host(installed_copy(emu, name))
        # for a second Outlook (OLE's -Embedding)
        emu.__dict__.setdefault("libraries", {})[name] = binary.path(installed_copy(emu, name))


def _copied(files: dict) -> dict:
    """Copies of an emulated disk's files. One that nothing has opened is still on the host only."""
    return {path: data if isinstance(data, HostFile) else bytearray(data) for path, data in files.items()}


def machine(emu) -> dict:
    """What the machine keeps once Outlook has ended: its files (the rules file, a Personal Folders file...) and its
    registry, where MAPI keeps its profiles. A copy, for starting Outlook again on the machine as a run left it
    (start_on)."""
    import copy

    return {"files": _copied(emu.files.unread()),
            "registry": copy.deepcopy(registry.table(emu)),
            "file_spelling": dict(emu.state.get("file_spelling", {}))}


def start_on(emu, kept: dict) -> None:
    """A new emulator, made as the first was, given the files and registry machine() kept, before Outlook starts.
    Nothing of the first run's memory comes with them, as when Outlook is started again."""
    import copy

    emu.files.clear()
    emu.files.update(_copied(kept["files"]))
    emu.state["registry"] = copy.deepcopy(kept["registry"])
    emu.state["file_spelling"] = dict(kept["file_spelling"])


def install_exchange_client(emu) -> None:
    """The Microsoft Exchange Server service's providers, which setup copies to the system folder: EMSUI32.DLL (its
    configuration and the transport), EMSABP32.DLL (the address book) and EMSMDB32.DLL (the information store), the
    installed release's own copies (installed_copy). They reach a server over RPC (rpcrt4.py); exchange.py has one."""
    from .filesystem import system_directory

    folder = system_directory(emu).upper()
    for name in ("EMSMDB32.DLL", "EMSABP32.DLL", "EMSUI32.DLL"):
        emu.files[folder + "\\" + name] = _on_host(installed_copy(emu, name))
        emu.__dict__.setdefault("libraries", {})[name] = binary.path(installed_copy(emu, name))


# The run-time and system libraries setup copies from the CD (OUTLOOK.STF's system files), which are run in place of
# the Python stand-ins: {name: folder, None for the system folder}. Windows' own DLLs (KERNEL32, USER32, GDI32, ADVAPI32, COMCTL32, COMDLG32,
# SHELL32, RPCRT4 and so on) aren't on the CD and stay Python models.
CD_LIBRARIES = {"MSVCRT40.DLL": None, "MSVCRT.DLL": None, "RICHED20.DLL": None, "RICHED32.DLL": None,
                "VBSCRIPT.DLL": None, "ASYCFILT.DLL": None, "OLEPRO32.DLL": None, "OLEAUT32.DLL": None,
                "OUTLRPC.DLL": OFFICE, "SELFREG.DLL": None}  # None: the system folder
# The CD's OLE32.DLL (Office/WMS/Common) isn't among them: setup installs it, with OLETHK32 and COMPOBJ, only on
# Windows 95 (OUTLOOK.STF line 740, "Depend 9", line 9 being OSEqual Win95). On the Windows NT 4.0 the harness reports,
# NT's own OLE32 runs, so ole32.py stands in for it. MSVCRT20.DLL is copied on every system (line 3802), but only that
# OLE32 links to it, so nothing loads it on NT. On Windows 95 (emulator(windows95=True)) both run (WINDOWS95_LIBRARIES);
# OLETHK32 and COMPOBJ, OLE's 16-bit side, aren't installed, as nothing 16-bit runs.
WINDOWS95_LIBRARIES = {"OLE32.DLL": None, "MSVCRT20.DLL": None}
WINDOWS95_SYSTEM = "C:\\WINDOWS\\SYSTEM"
# Windows Messaging's copies setup installs on Windows 95 (Outlook.inf's [RMapi95 MAPI], [RMapi95 SystemFiles] and
# [RMapi95 Main Files], and OUTLOOK.STF line 3108's emsuix32.dll from Office\WMS\Win95), and on NT (the WinNT folder's):
# {module name: the name binary.py caches it under}. Any other module is the same file on both.
WINDOWS95_FILES = {"MAPI32.DLL": "MAPI3295.DLL", "GAPI32.DLL": "GAPI3295.DLL", "MSPST32.DLL": "MSPST3295.DLL",
                   "MAPISP32.EXE": "MAPISP3295.EXE", "RICHED32.DLL": "RICHED3295.DLL",
                   "EMSUIX32.DLL": "EMSUIX32.DLL", "WMSUI32.DLL": "WMSUI32.DLL"}
WINDOWS_NT_FILES = {"EMSUIX32.DLL": "EMSUIX32NT.DLL", "WMSUI32.DLL": "WMSUI32NT.DLL"}


def installed_copy(emu: Emulator, name: str) -> str:
    """The cached file setup installs as `name`: the release's own (Release.files), else the copy for the Windows
    the machine reports."""
    from .winapi import is_windows95

    own = release(emu).files
    if name in own:
        return own[name]
    return (WINDOWS95_FILES if is_windows95(emu) else WINDOWS_NT_FILES).get(name, name)


def cd_libraries(emu: Emulator) -> Dict[str, Optional[str]]:
    from .winapi import is_windows95

    found = {**CD_LIBRARIES, **WINDOWS95_LIBRARIES} if is_windows95(emu) else CD_LIBRARIES
    return {**found, **release(emu).libraries}


def install_cd_libraries(emu: Emulator, names=None) -> None:
    """Copy the CD's run-time libraries (CD_LIBRARIES, or those named) where setup puts them, and let the program
    load and run them: a module that imports from one loads it first, as Windows' loader does."""
    from .filesystem import system_directory

    libraries = cd_libraries(emu)
    for name in names or libraries:
        cached = installed_copy(emu, name)
        emu.files[(libraries.get(name) or system_directory(emu)).upper() + "\\" + name] = _on_host(cached)
        emu.__dict__.setdefault("libraries", {})[name] = binary.path(cached)


def register_automation(emu: Emulator) -> None:
    """What setup does once it has copied OLEAUT32.DLL and STDOLE2.TLB (OUTLOOK.STF lines 4305 and 4310): OLEAUT32
    registers itself (DllRegisterServer), then the OLE Automation type library is registered (LoadTypeLib, then
    RegisterTypeLib), so LoadRegTypeLib finds it under HKEY_CLASSES_ROOT\\TypeLib. Both run in the emulator on the
    CD's OLEAUT32. The CD's custom actions in off97_bb.dll (read, not run) do the same: Setup.lst copies the CD's
    OS\\SYSTEM\\OLEAUT32.DLL to setup's folder as 32AUTOLE.DLL; Reg32AutOle (0x100104F0) loads 32AUTOLE.DLL, sets
    the current folder to where line 4304 installed OLEAUT32.DLL and calls its DllRegisterServer (0x100105B8);
    RegisterTypeLibrary (0x1000ADE0) loads 32AUTOLE.DLL and calls its LoadTypeLib and RegisterTypeLib. OLEAUT32's
    DllRegisterServer writes the bare name "oleaut32.dll" (0x6537CD61), so neither the copy's name nor the current
    folder changes what it registers."""
    from .filesystem import system_directory
    from .winapi import load_library_now

    if not emu.module_named("OLEAUT32.DLL") and not load_library_now(emu, "OLEAUT32.DLL",
                                                                     emu.libraries["OLEAUT32.DLL"]):
        raise EmuError("dllmain", "OLEAUT32.DLL's DllMain failed", 0)
    exports = emu.module_named("OLEAUT32.DLL").exports
    if emu.call(exports["DllRegisterServer"]) != 0:
        raise EmuError("setup", "OLEAUT32.DLL's DllRegisterServer failed", 0)
    path = emu.alloc_bytes((system_directory(emu) + "\\STDOLE2.TLB").encode("utf-16-le") + b"\0\0")
    out = emu.alloc(4)
    if emu.call(exports["LoadTypeLib"], path, out) != 0:
        raise EmuError("setup", "LoadTypeLib couldn't open STDOLE2.TLB", 0)
    library = emu.u32(out)
    if emu.call(exports["RegisterTypeLib"], library, path, 0) != 0:
        raise EmuError("setup", "RegisterTypeLib failed for STDOLE2.TLB", 0)
    emu.vcall(library, 2)  # IUnknown::Release
    # Windows registers OLE Automation 1.0 itself, as STDOLE32.TLB, which MSOUTL8.OLB refers to. That file isn't on
    # the CD, so here version 1.0's key names STDOLE2.TLB: a stand-in for Windows' own file.
    registry.import_registration(emu, "REGEDIT4\n[HKEY_CLASSES_ROOT\\TypeLib\\{00020430-0000-0000-C000-000000000046}"
                                      "\\1.0]\n@=\"OLE Automation\"\n[HKEY_CLASSES_ROOT\\TypeLib\\"
                                      "{00020430-0000-0000-C000-000000000046}\\1.0\\0\\win32]\n@=\""
                                      + (system_directory(emu) + "\\STDOLE2.TLB").replace("\\", "\\\\") + "\"\n")


def install_exchange_extension(emu: Emulator) -> None:
    """Exchange's client extension (EMSUIX32.DLL, with the Exchange client's shared user interface WMSUI32.DLL) in
    the system folder. Setup installs them whatever is chosen (OUTLOOK.STF's group 3104, under "System files
    required by Outlook"), the NT copies on NT, which the harness reports. Setup registers the extension for
    Outlook (SETUP_REGISTRY's "Exchange Extensions"), so Outlook loads it in every profile; it gives Outlook's Tools
    menu the Inbox Assistant and Out of Office Assistant. It is also MAPI's forms registry
    provider (line 3111), so MAPI's form chooser is its dialog. ETEXCH32.DLL, which line 3112 also installs, is
    not here. On Windows 95 they are the Win95 folder's copies (installed_copy)."""
    for name in ("EMSUIX32.DLL", "WMSUI32.DLL"):
        cached = installed_copy(emu, name)
        emu.files[SYSTEM + "\\" + name] = _on_host(cached)
        emu.__dict__.setdefault("libraries", {})[name] = binary.path(cached)


def install_gapi(emu: Emulator) -> None:
    """GAPI32.DLL, Windows Messaging's helper library, in the system folder, as setup installs it with MAPI. It
    imports only from Windows, so it runs even with the Python stand-ins for MAPI; Exchange's extension
    (EMSUIX32.DLL), which Outlook loads in every profile, calls it."""
    from .filesystem import system_directory

    emu.files[system_directory(emu).upper() + "\\GAPI32.DLL"] = _on_host(installed_copy(emu, "GAPI32.DLL"))
    emu.__dict__.setdefault("libraries", {})["GAPI32.DLL"] = binary.path(installed_copy(emu, "GAPI32.DLL"))


def install_mapi(emu: Emulator) -> None:
    """Windows Messaging's own MAPI in the system folder, as setup installs it, run in place of the Python
    stand-ins (mapi.py, mapistore.py): MAPI32.DLL with its helper GAPI32.DLL, the Personal Folders store
    MSPST32.DLL, the Outlook Address Book CONTAB32.DLL, the Internet Mail service MINET32.DLL (which
    MAPISVC.INF names MINET.DLL: MAPI adds the 32). MAPI's own dialogs are in the shared user interface
    WMSUI32.DLL, which install_exchange_extension installs. Once MAPI32.DLL is loaded, every module's imports from it link
    to the real exports. MAPI's spooler, MAPISP32.EXE, is installed with them, and MAPI may start it:
    it runs as a second process (processes.py)."""
    from .filesystem import system_directory

    folder = system_directory(emu).upper()
    for name in ("MAPI32.DLL", "GAPI32.DLL", "MSPST32.DLL", "CONTAB32.DLL", "MINET32.DLL"):
        emu.files[folder + "\\" + name] = _on_host(installed_copy(emu, name))
        emu.__dict__.setdefault("libraries", {})[name] = binary.path(installed_copy(emu, name))
    emu.files[folder + "\\MAPISP32.EXE"] = _on_host(installed_copy(emu, "MAPISP32.EXE"))
    emu.__dict__.setdefault("programs", set()).add("MAPISP32.EXE")


WINDOWS_MESSAGING = "C:\\Program Files\\Windows Messaging"


def install_windows_messaging_client(emu: Emulator) -> str:
    """Windows Messaging's mail program, EXCHNG32.EXE (the Exchange client, which the desktop calls Inbox), where
    setup copies it (OUTLOOK.STF line 1515, into the folder line 1502 picks: Windows Messaging under Program Files),
    with its App Paths key (lines 1598 and 1599). It loads WMSUI32.DLL, whose viewer is the client, and the Exchange
    client extensions registered under Software\\Microsoft\\Exchange\\Client\\Extensions, EMSUIX32.DLL among them.
    The run may start it (processes.py). Returns its path."""
    path = WINDOWS_MESSAGING + "\\EXCHNG32.EXE"
    emu.files[path.upper()] = _on_host("EXCHNG32.EXE")
    emu.state.setdefault("file_spelling", {})[path.upper()] = path
    emu.__dict__.setdefault("programs", set()).add("EXCHNG32.EXE")
    registry.import_registration(emu, "REGEDIT4\n[HKEY_LOCAL_MACHINE\\Software\\Microsoft\\Windows\\CurrentVersion"
                                      "\\App Paths\\EXCHNG32.EXE]\n@=\"" + path.replace("\\", "\\\\") + "\"\n"
                                      "\"Path\"=\"" + WINDOWS_MESSAGING.replace("\\", "\\\\") + ";\"\n")
    return path


FORMS = OFFICE + "\\Forms"
# The forms setup's RegisterForm custom action registers (OUTLOOK.STF lines 3014, 3015, 3016 and, unless
# Schedule+ is Outlook's calendar, 3019), in that order.
REGISTERED_FORMS = (
    "activity.cfg", "appt.cfg", "contact.cfg", "doc.cfg", "exitem.cfg", "ipm.cfg", "note.cfg", "ooftmpl.cfg",
    "post.cfg", "postit.cfg", "remote.cfg",
    "repltmpl.cfg", "report.cfg", "resend.cfg", "task.cfg", "taskreq.cfg",
    "secure.cfg", "sign.cfg", "taskdec.cfg", "taskupd.cfg", "taskacc.cfg", "cnfnot.cfg", "cnfres.cfg", "recall.cfg",
    "rclrpt.cfg",
    "schdcncl.cfg", "schdreq.cfg", "schdresn.cfg", "schdresp.cfg", "schdrest.cfg")
# The sections setup removes again once the forms are registered, unless "Visuals for Forms Design" is chosen
# (lines 3020-3024).
REMOVED_FORM_SECTIONS = ("rcfg", "rcfg icos1", "rcfg icos2")
MAPIFORM_INSTALL_OVERWRITEONCONFLICT = 0x10
FORMCONTAINER_INSTALL_FORM = 4


def register_forms(emu) -> List[Tuple[str, int]]:
    """Setup's Typical install of the forms of the release installed (for Outlook 97, OUTLOOK.STF group 3002): their
    .cfg and icon files are copied to Outlook's Forms folder, and each form it registers (REGISTERED_FORMS) is
    installed in the local forms registry, as setup's RegisterForm custom action (in off97_bb.dll or, for Outlook 98,
    ol98cah.dll, which is stood in for here) does it: MAPIOpenLocalFormContainer, then
    IMAPIFormContainer::InstallForm(0, MAPIFORM_INSTALL_OVERWRITEONCONFLICT, path) for each. The registry is MAPI's
    forms registry provider's (EMSUIX32.DLL), so its own code writes the registry. MAPI must be initialised. Returns
    each form's name with InstallForm's result."""
    outlook = release(emu)
    forms = outlook.forms or {name: (name, section) for name, (section, _) in binary.OUTLOOK97_FORMS.items()}
    for name, (cached, _section) in forms.items():
        emu.files[(FORMS + "\\" + name).upper()] = _on_host(cached)
    results = install_forms(emu, [FORMS + "\\" + name for name in outlook.registered_forms or REGISTERED_FORMS])
    for name, (_cached, section) in forms.items():
        if section in (outlook.removed_form_sections or REMOVED_FORM_SECTIONS):
            del emu.files[(FORMS + "\\" + name).upper()]
    emu.events.append(("register_forms", results))
    return results


def install_forms(emu, paths: List[str]) -> List[Tuple[str, int]]:
    """Install forms in the local forms registry from their .cfg files, as a form's setup does:
    MAPIOpenLocalFormContainer, then IMAPIFormContainer::InstallForm(0, MAPIFORM_INSTALL_OVERWRITEONCONFLICT, path)
    for each. MAPI must be initialised. Returns each file's name with InstallForm's result."""
    from . import realmapi

    out = emu.alloc(4)
    realmapi.check("MAPIOpenLocalFormContainer", realmapi.call(emu, "MAPIOpenLocalFormContainer", out))
    container = emu.u32(out)
    results = []
    for path in paths:
        results.append((path.rsplit("\\", 1)[-1], realmapi.vcall(
            emu, container, FORMCONTAINER_INSTALL_FORM, 0, MAPIFORM_INSTALL_OVERWRITEONCONFLICT,
            realmapi._text(emu, path))))
    realmapi.vcall(emu, container, realmapi.UNKNOWN_RELEASE)
    return results


def _on_host(name: str) -> HostFile:
    """A cached file as the emulated disk holds it: its bytes are read once something opens it."""
    return HostFile(binary.path(name))


def _read(name: str) -> bytes:
    with open(binary.path(name), "rb") as f:
        return f.read()


# ----- the Rules Wizard ----------------------------------------------------------------------------------------
# The installer's setup program (RWCOPY.EXE) writes RULESWIZ.ECF from its FORMAT resource 101 and RULESWZ2.ECF from
# resource 104, filling in the folder holding RULESWIZ.DLL and the names from its string table. Its resource 102,
# the same as 101 with a session extension and Run Rules Now, it does not write.

RULESWIZ_ECF, RULESWZ2_ECF = 101, 104


def _rwcopy_resources() -> Dict[str, Dict[int, bytes]]:
    import pefile

    pe = pefile.PE(binary.path("RWCOPY.EXE"))
    found: Dict[str, Dict[int, bytes]] = {"FORMAT": {}, "STRING": {}}
    for kind in pe.DIRECTORY_ENTRY_RESOURCE.entries:
        name = str(kind.name) if kind.name else kind.id
        for entry in kind.directory.entries:
            leaf = entry.directory.entries[0].data.struct
            data = pe.get_data(leaf.OffsetToData, leaf.Size)
            if name == "FORMAT":
                found["FORMAT"][entry.id] = data
            elif name == 6:  # RT_STRING: 16 strings to a block
                pos = 0
                for k in range(16):
                    (n,) = struct.unpack_from("<H", data, pos)
                    pos += 2
                    if n:
                        found["STRING"][(entry.id - 1) * 16 + k] = data[pos:pos + 2 * n]
                    pos += 2 * n
    return found


def rules_wizard_ecf(which: int, folder: str = ADDINS) -> bytes:
    """An ECF file as the installer writes it. RWCOPY.EXE loads its strings 1-5, 7, 8 and 10-13 (0x40107B-0x401142),
    cuts the FORMAT resource off at its "[EOF]" line (0x401860), and writes it with fprintf, opened "wb" (0x401A40):
    resource 101 with the folder and strings 1, 2, 3, 4 and 5 (0x401203), and resource 104 with the folder and strings
    7, 8, 3, 4 and 5 (0x40136B), of which its three %s take the folder, 7 and 8. So DisplayName is the name with its
    build and Description the name alone."""
    res = _rwcopy_resources()
    text = res["FORMAT"][which].split(b"\0", 1)[0].split(b"[EOF]", 1)[0].decode("cp1252")
    strings = {k: v.decode("utf-16-le") for k, v in res["STRING"].items()}
    numbers = (7, 8) if which == RULESWZ2_ECF else (1, 2, 3, 4, 5)
    values = [folder] + [strings[n] for n in numbers]
    return (text % tuple(values[:text.count("%s")])).encode("cp1252")


def install_rules_wizard(emu: Emulator, folder: str = ADDINS) -> None:
    """RULESWIZ.DLL in `folder`, which Outlook may load and run, and the ECF files that tell Outlook about it."""
    emu.files[folder + "\\RULESWIZ.DLL"] = _on_host("RULESWIZ.DLL")
    emu.files[ADDINS + "\\RULESWIZ.ECF"] = bytearray(rules_wizard_ecf(RULESWIZ_ECF, folder))
    emu.files[ADDINS + "\\RULESWZ2.ECF"] = bytearray(rules_wizard_ecf(RULESWZ2_ECF, folder))
    emu.__dict__.setdefault("libraries", {})["RULESWIZ.DLL"] = binary.path("RULESWIZ.DLL")


def install_custom_action(emu: Emulator, dll: str, registration: str, setup_folder: str) -> str:
    """A custom rule action, as its setup instructions say: the DLL copied to the system directory, and its .reg file
    (which names the DLL in `setup_folder`, the machine it was written on) merged into the registry with the path
    changed to where the DLL now is. Outlook's Select Custom Action dialog lists the actions under
    HKLM\\SOFTWARE\\Microsoft\\Exchange\\Client\\Custom Actions. Returns the DLL's path."""
    from . import filesystem, registry

    system = filesystem.system_directory(emu)
    path = system + "\\" + dll
    emu.files[path.upper()] = _on_host(dll)
    emu.__dict__.setdefault("libraries", {})[dll.upper()] = binary.path(dll)
    with open(binary.path(registration)) as f:
        text = f.read()
    registry.import_registration(emu, text.replace(setup_folder.replace("\\", "\\\\"), system.replace("\\", "\\\\")))
    return path


# ----- running -------------------------------------------------------------------------------------------------


# When an until() step gives up: a guard against a condition that never comes while something keeps the machine busy
# (the Office Assistant's animation always has a frame due), not a time any step waits for.
UNTIL_GIVE_UP_US = 3600 * 1_000_000


def drive(emu: Emulator, steps) -> list:
    """Act as the user: each time Outlook waits for input, take the next step. A step is a key (a virtual-key
    code), keys pressed together (a tuple, as (Alt, T)), or a function called with the emulator. No time passes
    between steps unless a step asks for it, as a user who acts at once: a step from until() lets the machine run
    on, event by event, until what it waits for has come (a function step may also return one, to wait for
    something from the moment it acted); a function step with a `pause` attribute is followed by that many seconds
    (a test about time, such as a delay a tooltip waits). Returns the list of steps still to come, which empties as
    they are taken."""
    from . import user32

    steps = list(steps)

    def on_idle(emu):
        while steps and getattr(steps[0], "until", None) is not None:
            step = steps[0]
            if step.until(emu):
                steps.pop(0)
                clock.hold(emu)
                clock.skip_repeats(emu, None)
                continue
            began = step.__dict__.setdefault("began", clock.now(emu))
            # In rounds: a timer that has fired this round is passed over, so the clock goes straight to the next
            # thing that is new (a sleep or timed wait ending, another process's, a timer yet to fire this round),
            # and each timer passed over fires once there. With nothing new due, a new round counts every timer.
            if clock.repeats_since(emu) is None:
                clock.skip_repeats(emu, clock.now(emu) + 1)
            due = clock.next_due(emu)
            if due is None:
                clock.skip_repeats(emu, clock.now(emu) + 1)
                due = clock.next_due(emu)
            if due is None:
                clock.skip_repeats(emu, None)
                raise EmuError("until", f"nothing more is due, and {step.what} never came", 0)
            if due - began > UNTIL_GIVE_UP_US:
                clock.skip_repeats(emu, None)
                raise EmuError("until", f"{step.what} didn't come within an hour of the machine's time", 0)
            clock.allow_until(emu, due)  # on to the next thing due, and look again when the program waits
            return True
        if not steps:
            return False
        step = steps.pop(0)
        clock.hold(emu)
        if callable(step):
            then = step(emu)
            if getattr(then, "until", None) is not None:
                steps.insert(0, then)  # what the step goes on to wait for, from the moment it was taken
        else:
            user32.press(emu, *(step if isinstance(step, tuple) else (step,)))
        own = getattr(step, "pause", None)
        if own:
            clock.allow_idle(emu, own)
        return True

    on_idle.steps = steps
    emu.on_idle = on_idle
    return steps


def until(condition: Callable[[Emulator], bool], what: str = "what the step waits for"):
    """A step: the user waits until `condition(emu)` holds, while the machine runs on from one thing due to the
    next (a timer, a sleep or timed wait ending, another process's). It fails, naming `what`, if nothing more is
    due and the condition hasn't come."""

    def step(emu):
        pass

    step.until = condition
    step.what = what
    return step


def selected_in_tree(name: bytes):
    """A step: until the focused tree view (a folder chooser's) has `name` selected. Outlook's folder chooser
    selects a folder made from it on a timer, a moment after Create New Folder closes."""
    from . import treeview, user32

    def selected(emu):
        tree = user32.windows(emu).get(user32.GetFocus(emu))
        if tree is None or tree.cls.name != treeview.CLASS:
            return False
        caret = treeview._tree(emu, tree)["caret"]
        return bool(caret) and treeview.text_of(emu, tree, caret) == name
    return until(selected, f"{name!r} selected in the folder tree")


def shown(title: bytes):
    """A step: until a top-level window titled `title` is visible."""
    from . import user32

    return until(lambda emu: any(w.text == title and not w.parent and user32.IsWindowVisible(emu, h)
                                 for h, w in user32.windows(emu).items()), f"a window titled {title!r}")


def deferred_actions_handled(emu) -> bool:
    """Whether the Inbox Assistant's extension has nothing in hand: its window (class DAFPROCESSORCLASS, made once
    it has read the Deferred Action Folder) exists and has no timer set (it handles one deferred action message
    per tick, and kills the timer when none is left that it handles)."""
    from . import user32

    mine = {h for h, w in user32.windows(emu).items() if w.cls.name.upper() == "DAFPROCESSORCLASS"}
    return bool(mine) and not any(h in mine for h, _ in user32._state(emu)["timers"])


def started_up():
    """A step: wait until Outlook is done starting up, which is when the Inbox Assistant's extension has read the
    Deferred Action Folder and handled what it found there (deferred_actions_handled). Mail that comes before then
    is mail found at start-up, not new mail."""
    return until(deferred_actions_handled, "the start-up read of the Deferred Action Folder")


SS_TYPEMASK, SS_ICON, BUTTON_ANSWERS = 0x1F, 0x3, {"OK": 1, "Cancel": 2, "Abort": 3, "Retry": 4, "Ignore": 5,
                                                   "Yes": 6, "No": 7}


def balloon_text(emu, hwnd: int) -> Tuple[str, List[str]]:
    """What an Office Assistant balloon (MSOBALLOON) shows, which MSO97.DLL draws rather than keeping in windows:
    its heading (the bold lines) and its body (the rest, the lines it wrapped the text into, each a word apart),
    read from the drawing the balloon does when painted."""
    heading, body = [], []
    for _x, _y, text, bold in _balloon_lines(emu, hwnd):
        (heading if bold else body).append(text)
    return " ".join(heading), body


def _balloon_lines(emu, hwnd: int) -> List[Tuple[int, int, str, bool]]:
    """The lines a balloon draws when painted: (x, y, text, whether it is bold). Office 2000's balloon belongs to
    Microsoft Agent's server, which answers WM_PAINT by posting Office's window (MSODARTAGNAN) a message, and
    OBALLOON.DLL draws the text when Office handles that: here it handles it at once."""
    from . import user32

    ws = user32.windows(emu)
    user32.invalidate(emu, hwnd)
    start = len(emu.gdi_log)
    queue = user32._state(emu)["queue"]
    waiting = len(queue)
    user32.send(emu, hwnd, 0x000F)  # WM_PAINT
    for entry in [e for e in queue[waiting:] if ws.get(e[0]) is not None
                  and ws[e[0]].cls.name.upper() == "MSODARTAGNAN"]:
        queue.remove(entry)
        user32.send(emu, *entry[:4])
    return [(*args[0], args[1].decode("cp1252", "replace"), args[2].get("weight", 400) >= 700)
            for name, _hdc, args, _transform in emu.gdi_log[start:] if name == "Text" and args[1].strip()]


def balloon_controls(emu, hwnd: int) -> List[int]:
    """A balloon's buttons: its children, or in Office 2000 those of the window OBALLOON.DLL puts in the balloon
    (MSOBALLOONCHILD), as the balloon itself is another process's."""
    from . import user32

    ws = user32.windows(emu)
    children = ws[hwnd].children
    inner = next((c for c in children if ws[c].cls.name.upper() == "MSOBALLOONCHILD"), None)
    return ws[inner].children if inner is not None else children


def office_message(emu):
    """Office's own message box, which MSO97.DLL shows in place of MessageBox, or None: the active window when it
    is one. With the Office Assistant shown it is the Assistant's balloon (MSOBALLOON) with only answer buttons;
    with the Assistant hidden, a dialog of push buttons and the message's text, in MSO97's own static
    (MSOUNISTAT) or beside an icon (SS_ICON). Either way MSO97 shows a line break in the message as a space.
    Returns (text, {answer: button}, default button), the answers as MessageBox's (IDYES, IDNO...) by the
    buttons' text."""
    from . import user32

    ws = user32.windows(emu)
    hwnd = user32.GetActiveWindow(emu)
    if hwnd not in ws or not ws[hwnd].children:
        return None
    balloon = ws[hwnd].cls.name.upper() == "MSOBALLOON"
    icon, own, texts, buttons, default = False, False, [], {}, 0
    controls = balloon_controls(emu, hwnd) if balloon else ws[hwnd].children
    # Office 2000's balloon has owner-drawn buttons with no text of their own: their labels are what they draw
    draws_labels = balloon and controls is not ws[hwnd].children
    for c in controls:
        child = ws[c]
        if not child.visible:
            continue
        name = child.cls.name.upper()
        if name == "STATIC" and child.style & SS_TYPEMASK == SS_ICON:
            icon = True
        elif name == "BUTTON" and child.style & 0xF in (0, 1, 0xB):  # BS_PUSHBUTTON, BS_DEFPUSHBUTTON, BS_OWNERDRAW
            label = child.text.decode("cp1252", "replace")
            if draws_labels:
                label = _drawn_label(emu, c)
            answer = BUTTON_ANSWERS.get(label.replace("&", ""))
            if answer is None:
                return None
            buttons[answer] = c
            if child.style & 0xF == 1 or not default:
                default = c
        elif name in ("STATIC", "MSOUNISTAT"):  # the text: a static, or MSO97's own (Unicode) static
            own = own or name == "MSOUNISTAT"
            texts.append(child.text.decode("cp1252", "replace"))
        else:
            return None
    if balloon:
        texts = balloon_text(emu, hwnd)[1]
        if draws_labels:
            texts = texts[:-len(buttons)]  # the buttons are drawn last, with the balloon
        if focus_within(emu, hwnd) in buttons.values():
            default = focus_within(emu, hwnd)  # the button Enter presses
    elif not (icon or own):
        return None
    if not buttons or not texts:
        return None
    return " ".join(t for t in texts if t), buttons, default


def _drawn_label(emu, button: int) -> str:
    """The text an owner-drawn button draws."""
    from . import user32

    user32.invalidate(emu, button)
    start = len(emu.gdi_log)
    user32.send(emu, button, 0x000F)  # WM_PAINT
    return " ".join(args[1].decode("cp1252", "replace") for name, _hdc, args, _transform in emu.gdi_log[start:]
                    if name == "Text" and args[1].strip())


def focus_within(emu, hwnd: int) -> int:
    from . import user32

    focus = user32._state(emu)["focus"]
    return focus if focus in balloon_controls(emu, hwnd) else 0


def answer_office_message(emu) -> bool:
    """Answer Office's own message box (office_message) as MessageBoxA answers one: the text is recorded in
    emu.messages and the button for winapi.answer_message's reply is clicked; with no reply given, or one the box
    has no button for, the default button, as the user pressing Enter. Returns whether there was one."""
    from . import user32, winapi

    box = office_message(emu)
    if box is None:
        return False
    text, buttons, default = box
    button = buttons.get(winapi.answer_message(emu, text, None), default)
    w, h = user32.windows(emu)[button].client_size
    user32.click(emu, button, w // 2, h // 2)
    return True


WELCOME = "Welcome to Microsoft Outlook!"


def close_welcome(emu) -> bool:
    """The Office Assistant's welcome, which Outlook 97 shows the first time it starts (while the profile's
    First-Run value is missing or "True"): a balloon of choices that Outlook asks MSO97.DLL not to close on Esc.
    The user clicks its OK, which ends it; Outlook 2000's has no OK, and the user clicks its last choice, "Start using
    Microsoft Outlook". Returns whether it was shown."""
    from . import user32

    ws = user32.windows(emu)
    hwnd = user32.GetActiveWindow(emu)
    if hwnd not in ws or ws[hwnd].cls.name.upper() != "MSOBALLOON" or balloon_text(emu, hwnd)[0] != WELCOME:
        return False
    controls = balloon_controls(emu, hwnd)
    ok = next((c for c in controls if ws[c].text == b"OK"), None) or max(controls, key=lambda c: ws[c].rect[1])
    w, h = ws[ok].client_size
    user32.click(emu, ok, w // 2, h // 2)
    return True


def start(emu: Emulator, budget: int = 400_000_000) -> EmuError:
    """Run OUTLOOK.EXE from its entry point until it waits for input, with no time passing but what it asks for
    itself (a sleep, a timed wait), taking the steps drive() queued. Returns the EmuError that stopped it: kind
    "idle" when Outlook is up and waiting.

    An emulator from checkpoint.reuse() that nothing has changed since but the steps drive() queued starts from a
    checkpoint of its first idle (made the first time), and takes the steps from there: the same as running it
    from the start with them, in a fraction of the time."""
    from . import checkpoint

    reused = checkpoint.made(emu)
    if reused is None:
        return _start(emu, budget)
    roots, later = reused
    handler = emu.__dict__.get("on_idle")
    steps = getattr(handler, "steps", [])
    for keys, saved in later.items():
        if tuple(steps[:len(keys)]) == keys:
            saved.restore()
            del steps[:len(keys)]
            emu.on_idle = handler
            return resume(emu, budget=budget)
    # The first idle in Outlook's main message loop, after the keys the steps start with (Esc, say), is where the
    # checkpoint goes: a stop in a dialog's loop, inside a window procedure, can't be resumed.
    taken, gave_up = [], []

    def until_main_loop(emu):
        if emu.resumable_stop:
            return False
        if steps and _is_key(steps[0]):
            taken.append(steps[0])
            return handler(emu)
        gave_up.append(True)  # a step that isn't a key comes first: run as asked
        emu.on_idle = handler
        return handler is not None and handler(emu)

    emu.on_idle = until_main_loop
    stopped = _start(emu, budget)
    if gave_up or stopped.kind != "idle":
        emu.on_idle = handler
        return stopped
    emu.on_idle = None
    try:
        later[tuple(taken)] = checkpoint.Checkpoint(*roots)
    except checkpoint.CheckpointError:  # a thread waits inside a callback: this start can't be kept for later runs
        pass
    emu.on_idle = handler
    return resume(emu, budget=budget)


def _is_key(step) -> bool:
    return isinstance(step, int) or (isinstance(step, tuple) and all(isinstance(k, int) for k in step))


def _start(emu: Emulator, budget: int) -> EmuError:
    clock.hold(emu)
    try:
        emu.call(emu.base + emu.pe.OPTIONAL_HEADER.AddressOfEntryPoint, budget=budget)
    except EmuError as stopped:
        # Without its traceback, whose frames hold whatever called this, such as the emulator of an earlier session.
        return stopped.with_traceback(None)
    return EmuError("exit", "Outlook ended", 0)


def resume(emu: Emulator, budget: int = 400_000_000) -> EmuError:
    """As start(), for an Outlook that start() (or resume()) left idle: it carries on from where it waits for input,
    taking the steps drive() has queued since, until it waits again. Returns the EmuError that stopped it."""
    try:
        emu.resume(budget=budget)
    except EmuError as stopped:
        # Without its traceback, whose frames hold whatever called this, such as the emulator of an earlier session.
        return stopped.with_traceback(None)
    return EmuError("exit", "Outlook ended", 0)


# ----- the Rules Wizard's new-rule pages, as a user works them -------------------------------------------------------
# Each page has a check list of elements (control 1000) and the rule's description (1001), an owner-drawn list box
# whose lines keep the rectangle of their underlined value (at +0x2C of each line's item data) once drawn.
CHECK_LIST, DESCRIPTION = 1000, 1001


def _page_control(emu, ident: int) -> int:
    from . import user32

    from . import propsheet

    ws = user32.windows(emu)
    # The current page of the open wizard (the property sheet's own record of it, as PSM_GETCURRENTPAGEHWND gives),
    # not the focus: after a modal dialog closes the focus can be on another page or none.
    open_sheets = [s for s in propsheet.sheets(emu) if s.result is None and s.page_window() in ws]
    page = open_sheets[-1].page_window() if open_sheets else ws[user32.GetFocus(emu)].parent
    return next(h for h in ws[page].children if ws[h].menu == ident)


def offered(emu) -> list:
    """The element IDs in the current page's check list, in order."""
    from . import user32

    items = user32.windows(emu)[_page_control(emu, CHECK_LIST)].control["items"]
    return [emu.u32(emu.u32(emu.u32(data + 8) + 12) + 4) for _, data in items]  # entry → definition → ID


def tick(element: int):
    """A step: on the current page, Home, Down to the element, Space, as a user ticks it from the keyboard."""
    from . import user32

    def step(emu):
        user32.press(emu, 0x24)  # Home
        for _ in range(offered(emu).index(element)):
            user32.press(emu, 0x28)  # Down
        user32.press(emu, 0x20)  # Space
    return step


def click_value(line: int):
    """A step: click the middle of the underlined value on line `line` of the current page's rule description."""
    from . import user32

    def step(emu):
        description = _page_control(emu, DESCRIPTION)
        data = user32.send(emu, description, 0x0199, line)  # LB_GETITEMDATA
        left, top, right, bottom = struct.unpack("<4i", emu.read(data + 0x2C, 16))
        user32.click(emu, description, (left + right) // 2, (top + bottom) // 2)
    return step
