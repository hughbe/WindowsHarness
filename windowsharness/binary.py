"""Find the programs the harness runs, extracting them the first time.

Files are cached in `.cache` at the top of this repository, or wherever WINDOWSHARNESS_CACHE points.

ORGCHART.EXE, Microsoft Organization Chart 2.0's program, comes from `msoc2.exe`, a cabinet holding OFFICE1.CAB, which
holds ORGCHART.EXE_1033 and TEMPLATE.MSO_1033. It is looked for in the OrgPlusChartReader repository next to this one
(`Samples/msoc2.exe`), or wherever the ORGCHART_INSTALLER environment variable points.

RULESWIZ.DLL is Outlook 97's Rules Wizard (version 97.04.30). It comes from
the Rules Wizard installer `RulesWiz.exe`, a cabinet, which is looked for in
the OutlookRulesReader repository next to this one, or wherever the
RULESWIZ_INSTALLER environment variable points. The extracted DLL must have
the expected SHA-256, so a different build is never run by mistake.

EMSUIX32.DLL is Exchange's client extension (version 5.0.1457.3), which holds the Inbox Assistant and the
Out of Office Assistant. It comes from the Outlook 97 CD image, `Office/WMS/Win95/emsuix32.dll`, looked for
at ~/Downloads/microsoft-outlook-97.iso or wherever the OUTLOOK97_ISO environment variable points. It is
checked against its SHA-256 in the same way. Extracting it needs `bsdtar`, which macOS has.

Extraction needs `cabextract` (brew install cabextract).
"""

from __future__ import annotations

import hashlib
import os
import shutil
import subprocess
import tempfile

HARNESS_DIR = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))  # this repository
REPO_DIR = HARNESS_DIR  # other repositories are looked for next to it
CACHE_DIR = os.environ.get("WINDOWSHARNESS_CACHE", os.path.join(HARNESS_DIR, ".cache"))
INSTALLER = os.environ.get(
    "ORGCHART_INSTALLER", os.path.join(os.path.dirname(REPO_DIR), "OrgPlusChartReader", "Samples", "msoc2.exe"))

FILES = {"ORGCHART.EXE": "ORGCHART.EXE_1033", "TEMPLATE.MSO": "TEMPLATE.MSO_1033"}

RULESWIZ_INSTALLER = os.environ.get(
    "RULESWIZ_INSTALLER",
    os.path.join(os.path.dirname(REPO_DIR), "OutlookRulesReader", "docs", "Internals", "RulesWiz.exe"),
)
RULESWIZ_SHA256 = "c7377434b15940109414a6f82e7b31e7e0e60b562a29054e37b8ce3c05c1cca0"


def _need_cabextract() -> None:
    if shutil.which("cabextract") is None:
        raise RuntimeError("cabextract is needed to unpack the installers: brew install cabextract")


def _extract() -> None:
    _need_cabextract()
    if not os.path.exists(INSTALLER):
        raise RuntimeError(f"msoc2.exe not found at {INSTALLER}: set ORGCHART_INSTALLER")
    os.makedirs(CACHE_DIR, exist_ok=True)
    with tempfile.TemporaryDirectory() as tmp:
        subprocess.run(["cabextract", "-q", "-d", tmp, "-F", "OFFICE1.CAB", INSTALLER], check=True)
        cab = os.path.join(tmp, "OFFICE1.CAB")
        for name in FILES.values():
            subprocess.run(["cabextract", "-q", "-d", tmp, "-F", name, cab], check=True)
        for final, name in FILES.items():
            shutil.move(os.path.join(tmp, name), os.path.join(CACHE_DIR, final))


def _extract_ruleswiz(member: str = "ruleswiz.dll", name: str = "RULESWIZ.DLL", sha256: str = RULESWIZ_SHA256) -> None:
    _need_cabextract()
    if not os.path.exists(RULESWIZ_INSTALLER):
        raise RuntimeError(f"RulesWiz.exe not found at {RULESWIZ_INSTALLER}: set RULESWIZ_INSTALLER")
    os.makedirs(CACHE_DIR, exist_ok=True)
    with tempfile.TemporaryDirectory() as tmp:
        subprocess.run(["cabextract", "-q", "-d", tmp, "-F", member, RULESWIZ_INSTALLER], check=True)
        extracted = os.path.join(tmp, member)
        with open(extracted, "rb") as f:
            digest = hashlib.sha256(f.read()).hexdigest()
        if digest != sha256:
            raise RuntimeError(f"{member} from {RULESWIZ_INSTALLER} has SHA-256 {digest}, not {sha256}")
        shutil.move(extracted, os.path.join(CACHE_DIR, name))


OUTLOOK97_ISO = os.environ.get("OUTLOOK97_ISO", os.path.expanduser("~/Downloads/microsoft-outlook-97.iso"))
EMSUIX32_SHA256 = "9244b41217c1067f1d9e54d2d610e2907b4ff1cfd15cca125d38b39ec1ea48d1"
# Files taken from the Outlook 97 CD: {name in the cache: (member, SHA-256)}. WMSUI32.DLL is the Exchange
# client's shared user interface, which EMSUIX32.DLL loads at run time. OUTLOOK.EXE is Outlook 97's program: its
# C run-time start-up code calls OUTLLIB.DLL's RenInitInstance, FMessageLoop and RenExitInstance.
OUTLOOK97_FILES = {
    "EMSUIX32.DLL": ("Office/WMS/Win95/emsuix32.dll", EMSUIX32_SHA256),
    "WMSUI32.DLL": ("Office/WMS/Win95/wmsui32.dll", "be6789e65ba9cf24aea6255653252924a6c4d0d9f6e18a612ee27fdd747537aa"),
    "OUTLOOK.EXE": ("Office/outlook.exe", "57809fab376461fde2ef1c86d0090a0a23050389220bf83a59fa4592cd230c5a"),
    # MSO97.DLL's English resources, which it loads as a data file (LoadLibraryEx, LOAD_LIBRARY_AS_DATAFILE).
    "MSO7ENU.DLL": ("Office/mso7enu.dll", "54a06d45ee45e7479e4cd7c3724f79f6393ac467e039ee003661ded72320e4e9"),
    # The rest of Outlook 97 itself (outlook97.py): Office's shared library, Outlook's own code, the registry
    # files setup merges, Outlook's settings file, setup's table (which holds MAPISVC.INF's entries) and the
    # type libraries.
    "MSO97.DLL": ("Office/mso97.dll", "4d382905037551ef6b830a28b5b70b55043332c064665da30bae32095da1722d"),
    "OUTLLIB.DLL": ("Office/outllib.dll", "72465ee5fb8a9e185bde63f1f790475712bd90790201f51183a0a0d29b4dc008"),
    "OUTLOOK.SRG": ("Office/outlook.srg", "d06f3fee1e4a9b5fce99f2e4dc375d67303e9e5749c49db1ed9a50a87ed1aeca"),
    "FATNS.SRG": ("Office/fatns.srg", "553671ae0f936aef8038cbc5515aecefe45492b6f19d550a4633311b2b7a1962"),
    "MISC.SRG": ("Office/misc.srg", "d0c66d0aa207eef5e0e30f8a9d8e0182daf4ed96d82587c403b9c354d18401fe"),
    "MISC2.SRG": ("Office/misc2.srg", "317b691a23d9350023f7ca7bb812a39a64000aa9f3d93421b718b1eeed342591"),
    "MSOFFICE.SRG": ("Office/msoffice.srg", "fa8e6c9dd675ad6d371625f40c04b40e507a13ad6f6c93b28587f13f74f5e9d8"),
    "HLINK.SRG": ("Office/hlink.srg", "20f1f046d73f8c01458e84b5fd495a93b5766b12be460a8e2dce4e1e1c4ae5b3"),
    "OUTLSPEC.INI": ("Office/outlspec.ini", "41e4dc8db0f173b07e859927801ee3c259454328d5e06bc837b05b2badef8266"),
    "OUTLOOK.STF": ("Outlook.stf", "0f5fb75127f09bf2143fb13d3a3cdd6389a998336296d341af75c43d21fef115"),
    "STDOLE2.TLB": ("OS/System/stdole2.tlb", "0cb4b3122f50b77ec1bc79651e206d6c806b91130b7d846d3f93667816e978b3"),
    "MSOUTL8.OLB": ("Office/msoutl8.olb", "17dcc8227246731e8b2c3c779bf8c883d213cacce74148aa133d114bd0ac2019"),
    # Outlook's Delegate Access extension (DLGSETP.ECF), in Core Files (OUTLOOK.STF line 5530): the Delegates and
    # Exchange Server pages of Tools, Options in a profile with the Exchange service.
    "DLGSETP.DLL": ("Office/dlgsetp.dll", "3b668bef7a5ad62eecad62e59b3e12c98b84d0d44901a24e6df56d896dad200c"),
    # The extension files setup copies into Outlook's Addins folder (Outlook.inf's [rcore_addins]).
    "DLGSETP.ECF": ("Office/Addins/dlgsetp.ecf", "81564b27d8d9cff46025f85e347e680fdb92cf9eecd1fdccfffc97bd1fc01d03"),
    "CSERVE.ECF": ("Office/Addins/cserve.ecf", "51ceb919aeecc5d6b43618f35471352bb46ec405bf35a7332c671a1b61060848"),
    "MSN.ECF": ("Office/Addins/msn.ecf", "ab5d4b8be22952e4bcf380c9bee00e2f10461c20fd81fbcf4ea045d397508409"),
    "EMSUIX.ECF": ("Office/Addins/EMSUIX.ECF", "3bbb6ec6810ec8151e00b8ab23a4958250c433b3029d057be1df1e0be0e96375"),
    "ETEXCH.ECF": ("Office/Addins/ETEXCH.ECF", "87c902c6e0fcee8b6644b141155caca4ca7359a1ef4d544b4d6907a149da34f5"),
    "MAIL3.ECF": ("Office/Addins/MAIL3.ECF", "385a31c7c0ff5434a54bc827dedf6cecb7471bd0a8ce26b2be39208af4929de8"),
    "MSFSMENU.ECF": ("Office/Addins/MSFSMENU.ECF", "8d81a08eb1754554c498121bbd4ec17082c808764d97a34ca90c9d48cf57d9ea"),
    "MSFSPROP.ECF": ("Office/Addins/MSFSPROP.ECF", "56818a8df7ca531759a702891d5a773d16d696447b86265203e312c5bf26f6df"),
    "CCMXP.ECF": ("Office/Addins/ccmxp.ecf", "1007a6ea624145fda7ed7aa30d58d69d5fa083cc7941307c96d80c72379114cc"),
    "MINET.ECF": ("Office/Addins/minet.ecf", "337f00e6998ec155053ddf3ce8addb1c2a97132b3c78952457a8f406a6099d98"),
    "MSSPC.ECF": ("Office/Addins/msspc.ecf", "5afac44c9efd96071465ef4db5c631836eb884a770c4c7cc39c58d4c4a5cec37"),
    "AWFEXT.ECF": ("Office/Addins/awfext.ecf", "bb413b8be1b0fdfbce1feb415af0e1eb2df95ed4ed49752fd26e2645190afa94"),
    # Windows Messaging for Windows NT, which setup installs (the harness reports Windows NT 4.0): MAPI itself, its
    # shared helper library, the Personal Folders store and the Outlook Address Book (outlook97.install_mapi).
    "MAPI32.DLL": ("Office/WMS/WinNT/mapi32.dll", "b225611fcc2f7a1d04881312eba37c142e995ad012d5842ca40afbe2ae4c2dc6"),
    "GAPI32.DLL": ("Office/WMS/WinNT/gapi32.dll", "c7d166527b6e7770e4c0b2a8beeded6f8df9f16f8040b4bc5f971e8df3a535f1"),
    "MSPST32.DLL": ("Office/WMS/WinNT/mspst32.dll", "9490fe0406aaf4537dc064ed665972c7d4e51394066807dec0e3c19d2632f323"),
    # Windows Messaging's shared user interface for NT: MAPI32.DLL loads it for its dialogs (the address book's).
    "WMSUI32NT.DLL": ("Office/WMS/WinNT/wmsui32.dll", "fac7154c4d375046b7aaf0f7944105bbcef8e082efbf65811a82c42c318e1369"),
    # Exchange's client extension for NT, which setup installs on NT whatever is chosen (OUTLOOK.STF line 3109).
    "EMSUIX32NT.DLL": ("Office/WMS/WinNT/emsuix32.dll", "1c874e6aa4363212e223296c926a080b816ade9f4da502deb55a2de40e619c13"),
    "MAPISP32.EXE": ("Office/WMS/WinNT/mapisp32.exe", "f0519455036a5b464e1c6f536bcabd777e2de4572ff28882b87972ef636fd406"),
    # Windows Messaging's own mail program, the Exchange client (Inbox): a small program that loads WMSUI32.DLL and
    # runs the viewer there (its ordinal 49). Setup copies it with Windows Messaging (OUTLOOK.STF line 1515).
    "EXCHNG32.EXE": ("Office/WMS/Common/exchng32.exe", "c8be399925c0cf18e3bb2ad7c4e0ef9b532ca87f35c68984a3fe022628679ca4"),
    # Windows Messaging for Windows 95, which setup installs there (Outlook.inf's [RMapi95 MAPI] and [RMapi95
    # SystemFiles]), for outlook97.emulator(windows95=True). EMSUIX32.DLL and WMSUI32.DLL above are the Windows 95
    # copies already.
    "MAPI3295.DLL": ("Office/WMS/Win95/mapi32.dll", "a2f0f5b8307ad755f60c26bdd284f91be9f5f2b0c815cfdaa719ba36b9a32091"),
    "GAPI3295.DLL": ("Office/WMS/Win95/gapi32.dll", "09d23fc5dbe315ac596b992794b82946cbf929b860507a9652778f915e101738"),
    "MSPST3295.DLL": ("Office/WMS/Win95/mspst32.dll", "96747f879fa143e3a255c23294bbbb45f89fc526243f7055b025ba2961d741a5"),
    "MAPISP3295.EXE": ("Office/WMS/Win95/mapisp32.exe", "27876135034dbe75c7282a4e63cca516c616dbaac8a1e7de7d26483bbdbee3d9"),
    "RICHED3295.DLL": ("Office/WMS/Win95/riched32.dll", "5e338d60668e79be962fcd1a94225025ab8a17563bb7096c96d4dcc529071bed"),
    # Windows Messaging's Internet Mail service: a POP3 and SMTP transport, with its address template.
    "MINET32.DLL": ("Office/WMS/Common/minet32.dll", "6831250545606ed7757144bf3b591cdb54872537a20d8f4fca5852c125e073e8"),
    "CONTAB32.DLL": ("OS/System/contab32.dll", "df86c55d2a432a5425370010a3b5dd64e1a090cd99f678655e0dfe3d6ad82d20"),
    # The run-time and system libraries the CD installs (outlook97.install_cd_libraries): the C run-times that
    # Outlook (MSVCRT40), Windows Messaging (MSVCRT) and its OLE (MSVCRT20) link to; OLE Automation with its helpers;
    # Rich Edit 2.0 and Windows Messaging's Rich Edit 1.0; VBScript; Outlook's RPC helper; and Windows Messaging's
    # COM run-time.
    "MSVCRT40.DLL": ("msvcrt40.dll", "ab55a2de2b6faf3daacd3e69473d385ceaead8033f7c79beb6bbf802f230f030"),
    "MSVCRT20.DLL": ("MSVCRT20.DLL", "a7d47ed69fc91d0a891eabfa39bec191ddf91a27e49404e10b044876a55de9c5"),
    "MSVCRT.DLL": ("Office/WMS/Common/msvcrt.dll", "3a4cb4631f9ecd6f3f6013bc0459fca2e305a0ad00dbf34cb46e6f52d96d9d62"),
    "OLEAUT32.DLL": ("OS/System/oleaut32.dll", "644c52eab0e244b83a65210bdde62618e4ee348630fa2e266f283342723e0910"),
    "ASYCFILT.DLL": ("OS/System/asycfilt.dll", "300d280021aeaa64e950a875c63619f4e442e1a825bf9f9ce03d515c864bcb91"),
    "OLEPRO32.DLL": ("OS/System/olepro32.dll", "5169851d27ed2b7f5a97866a6da5653d2cc822c51b41210624d7bb0ed8eb90df"),
    "RICHED20.DLL": ("OS/System/riched20.dll", "397e140ce69d707d39749b99776a0840a12dfba0fe2aa69e167c053380713c60"),
    "RICHED32.DLL": ("Office/WMS/WinNT/riched32.dll", "bd25134ee4cc0408ab002dba8a202f7dbd3b5e0e82f1e5dcbfd623c50a6acdc9"),
    "VBSCRIPT.DLL": ("OS/System/vbscript.dll", "35e2c1f1960a650d3ed83717c79f60683fdd6fdb9cd58b93def85c3d8fcaa3a7"),
    "OUTLRPC.DLL": ("Office/outlrpc.dll", "9e0685476399e4d0b2898e97c4e3e9731b7d926c38c67154bf99dba2e8d2147a"),
    "OLE32.DLL": ("Office/WMS/Common/ole32.dll", "f1adecae0786c7bb7a320f9a42066a3e81d45395423308bda050c94e44bf48ba"),
    # The Exchange Server client: its store and transport, its address book and its user interface.
    "EMSMDB32.DLL": ("OS/System/emsmdb32.dll", "bdc9c145858af3771fedd1218719851a9f6952b1cb08ca35475fe57098508566"),
    "EMSABP32.DLL": ("OS/System/emsabp32.dll", "5480fd4e9ee721a7899f01f6cedc584f87c0a6b4c1956c16a1735133dc418786"),
    "EMSUI32.DLL": ("OS/System/emsui32.dll", "15b6e87e67fcc6decd140151e7e76f1a5676a560c1778b320f488f908c73c1dc"),
    # Office's self-registration DLL, which setup copies to the system folder (OUTLOOK.STF line 219, InstallSysFile
    # "Office DLLs1,selfreg_dll"). MSO97.DLL's MsoFRegistryAdd and MsoFRegistryDelete load it to merge the .SRG files
    # into the registry and take them out again.
    "SELFREG.DLL": ("selfreg.dll", "8878e1e600abeb4bd7324a8435f8ffcaea438743bdc9e0da154bdcf8ecc879a3"),
    # The Office Assistant's characters, which MSO97.DLL reads (Outlook.inf's [Office Assistant ACT Files]).
    "CLIPPIT.ACT": ("Office/Actors/clippit.act", "47026de14f910ac2c51e6e509a043ac8e43fd24e0de8266e8feeeadbf65cac4b"),
    "LOGO.ACT": ("Office/Actors/logo.act", "37b09750ba6163b167aa273227902b2f6c27a721ca367a77d01620cfa79d8a4e"),
}
# The Rules Wizard installer's setup program, read only for the ECF files it writes (its FORMAT resources) and
# its strings: it is never run.
RWCOPY_SHA256 = "cda496359010bb5e33ab18b5aa9c0240177cb4c34e3f2445b7dd68e9501fc248"


# Outlook's forms, from the CD's Office\Forms folder: {name: (Outlook.inf's section, SHA-256)}. Setup copies them to
# Outlook's Forms folder and registers the .cfg files in the local forms registry (outlook97.register_forms).
OUTLOOK97_FORMS = {
    # [rcfg keep]
    "schdcncl.cfg": ("rcfg keep", "31ae6214d1f35b761f1ac0a3a7e7561bc752f526c53bc21b548f0d734b51c18c"),
    "schdreq.cfg": ("rcfg keep", "f835216448733437deffbe7234f45870382d33c11c8b98699904d7ae9ee012d9"),
    "schdresn.cfg": ("rcfg keep", "98c37c5c2d21ff2aaffb4d4f62d6d40c6d5d16269135c94dd2c2042c5827811e"),
    "schdresp.cfg": ("rcfg keep", "85b95eb6c2124edc03a521879cb76e6179458a704cf6593c868187f46ff53a48"),
    "schdrest.cfg": ("rcfg keep", "9e55a166c6a9f6532ecbdf096b7db98318a4de548c5ffd42e3d40527cbd5ffb6"),
    # [rcfg icos keep]
    "scdcnclL.ico": ("rcfg icos keep", "bb13eb8d85ed3994c9e63524710c8fca682bfd6adf9d382e43b94d5e456855ae"),
    "scdcnclS.ico": ("rcfg icos keep", "0173e0de1d0b05e3548890f8c0bdb3e1fc31fba1e2cbf1d5f186c6a114e92b00"),
    "scdreqL.ico": ("rcfg icos keep", "eb89b422356d0e020d5386091025d73bfafc05f68feecabb50c2254d211a05b3"),
    "scdreqS.ico": ("rcfg icos keep", "76cbae2690020da846f55b171d46790e44f40b3c60a436c61d883e197adf5bd0"),
    "scdresnL.ico": ("rcfg icos keep", "5562e996aac23cd64243ade5b9c58d93cb09730361b0e9cc924c8d8fe8c9d77b"),
    "scdresnS.ico": ("rcfg icos keep", "50bb6770094fe9d52d3a8055f165ab016bf0b0ab7159e946d1607506875c37fd"),
    "scdrespL.ico": ("rcfg icos keep", "36c746466fe0858ef52369a54276a10c678bc9837b292516ffb45dcf9d4154ac"),
    "scdrespS.ico": ("rcfg icos keep", "ffd812a2b3463dbe3fc0f0c799db7f47a2c1c8b71470330b013541aab9cf59b1"),
    "scdrestL.ico": ("rcfg icos keep", "eebbb818c32072703aa1bcd9d7726bec8a7444428930956b732df5aa4822a374"),
    "scdrestS.ico": ("rcfg icos keep", "38f84cc7e94fadd1f0228f9022e6817a68b6ab146016a90bdb7bac98c7846444"),
    # [rcfg]
    "activity.cfg": ("rcfg", "ae434fc8502ea4393c27ed1a75996da7c67c420cfbb9ed47e54a9efae1ea1f3f"),
    "appt.cfg": ("rcfg", "b110673a99c92f6991bd4c33091e2a109d160d5632c385c0ac11023481fdbef3"),
    "contact.cfg": ("rcfg", "be5aee0812db3c5a863bd8769d705825a8a9b2da28dce60f82496d35134d8b4a"),
    "doc.cfg": ("rcfg", "0984a4e50e69a4963b3725452b350bad2baad432bd897425e39259304ef68a44"),
    "exitem.cfg": ("rcfg", "f0b32b336cb5520a71673507f780f30e43e9df5ff34cde98c43c8e3f9b79d11a"),
    "ipm.cfg": ("rcfg", "e7cd8ebe5eadee06375eb77997a6c0646e3f39cdc21934bc5bb5306d40b20af1"),
    "note.cfg": ("rcfg", "1ccac3a1f0d5ffadae6a8e2d1f47caad07c5ad98d17e2d39874ec3aed33b9beb"),
    "ooftmpl.cfg": ("rcfg", "c1c38cf2b433d37e07847c2bb545031d236dab82e7ffbc8b4ee84ca8da546167"),
    "post.cfg": ("rcfg", "646f399c56d0c63e6d99218662b09559b6b73348ea2faec7582c74aed381b859"),
    "postit.cfg": ("rcfg", "fbf0d0191b8597253cca76351df0faeda412274bc4dc659e107a9b83ce1ebe74"),
    "remote.cfg": ("rcfg", "af24357686e22f5a18e80dc30c0334f904f286d665a83af00c2544dcd548a3f2"),
    "report.cfg": ("rcfg", "ff817c7284303c3ad4dbc909ecd7e4a9a329c9c2359729094ca86eebdc908f9c"),
    "resend.cfg": ("rcfg", "0c6dd6d557d5e8bb6bbfcce1d8985e43703d4cbba713cb654b752495a03f10f9"),
    "task.cfg": ("rcfg", "718cb57118987b805459e5bc0e04e98646fe30d50e4b00aefc9181b653591a69"),
    "repltmpl.cfg": ("rcfg", "436fe594ce94c628cb085e55690bdf5ed429bad2347e5b9d36250905ec383a8a"),
    "taskreq.cfg": ("rcfg", "b7cd4c8b1600ae029031ed5e606fab546df3580b15e02df7fb87096fb601b982"),
    "secure.cfg": ("rcfg", "cd4aa1cb0fa01a17ce6877b6ab3851bc40d88c15a390822c52cb9476ea095785"),
    "sign.cfg": ("rcfg", "a5cc8a823dd9079fd6a597e955a98b09d9428005e6e4c70b40a6ab5922fc11f3"),
    "taskdec.cfg": ("rcfg", "83b8a4b23311026e6539ce99d53dd9092c9c6017aa5847dea7bed7289d504bed"),
    "taskupd.cfg": ("rcfg", "933fb1fcd84fb2b9279423a0a3d412d766bad8a36dafc80090dcc2860e468bb3"),
    "taskacc.cfg": ("rcfg", "2627b0802eab57262e7623ade1e5608e1b4f3f07f896dbe28384c022f20ec6b2"),
    "cnfnot.cfg": ("rcfg", "e55c5f4dd61476f1161a07d6fc30454c6646cc540715971e4b474c0ac3299ba3"),
    "cnfres.cfg": ("rcfg", "8731dcc1c5824b2f15ea2a049146269ee5f56ec554bc6650341b2968acf8b440"),
    "recall.cfg": ("rcfg", "04e0c4cae50106fc9cd4dad0267d9d3060a1abed35a197b1c9dcadcd60d2f889"),
    "rclrpt.cfg": ("rcfg", "ad4a972234cad2001ea5871e2fecf6359e46bf36092743d199b97109ab975f96"),
    # [rcfg icos1]
    "activitL.ico": ("rcfg icos1", "fdabe4d4227dc5f33ff6cf5d48d6ab5990c8dcd443e1aa22bda62feeb26c41cc"),
    "activitS.ico": ("rcfg icos1", "d6c2267dc3fd3886642e34921f8f92c4a111c7db791f2897b0fee396b3309167"),
    "apptL.ico": ("rcfg icos1", "8586970cdc62efb65137c64c2b3550193f53f446ac6724309ce62ba0f4115aa2"),
    "apptS.ico": ("rcfg icos1", "eeca724921d33ac52cdb15da5656c839c4f6cfcab536c7e4d0bdddbb1fc24e1f"),
    "contactL.ico": ("rcfg icos1", "5e89277e0301e1b53307a373c5ded5ea976aa5602c66f01cb07fe72f9ab842e5"),
    "contactS.ico": ("rcfg icos1", "6fe949187a1e1ebfeb92a94080c5e2d62c50d86baa9dea9cbfde7b387147b5c0"),
    "docL.ico": ("rcfg icos1", "db24ebb5e3509594d5415a4509c73d4e7b3995d98d8e79b6692c57992dea813a"),
    "docS.ico": ("rcfg icos1", "96b77388ba7a206cfe082b0afc80b6e610dc986d8700834a8fe4db445a1cf5fb"),
    "exitemL.ico": ("rcfg icos1", "ec0a7791f804c7a453e995b77a0b211cb8326f657be13a44c1cc7b54342835cc"),
    "exitemS.ico": ("rcfg icos1", "b4d9cb5c4896aeb7e24119c98a6cca3c5fac9fc95c1ada6eb0cdfb58392f62c7"),
    "ipmL.ico": ("rcfg icos1", "21f104b8af374057bbdd09db51d7012c1bc1dc44c44c72077bf7fc3ad4385fe5"),
    "ipmS.ico": ("rcfg icos1", "f674991b0dd887ffdf182f488798d4ccad59a429773ca18f3e91a3800db59579"),
    "noteL.ico": ("rcfg icos1", "386513a667970143b930471bdf3cfe24102b140da6f56e7098b30bd5d37c6a21"),
    "noteS.ico": ("rcfg icos1", "ae5ddf0608b314a525472ffdc1bc68b8b0430585617ada9a04c3e896cb4c6b76"),
    "postitL.ico": ("rcfg icos1", "a7a757115b59922dc575a7d05969a49b6686b3170e8f9d4e47dc940321cbf498"),
    "postitS.ico": ("rcfg icos1", "66828c60e97cfa225d27dcf49f07f0aab6dfeaaf2fc72d2fbe793a4b0e6215e4"),
    "remoteL.ico": ("rcfg icos1", "331755710f7d78b04c48949b697d8466c4db298d997f3ea55da32eebe1bd5885"),
    "remoteS.ico": ("rcfg icos1", "1b726d091c58c81aaebdff6dfdd9c30e78b2a4b22236531fac0bed8eae64f426"),
    "reportL.ico": ("rcfg icos1", "b73d1673ca00303d2f385a091786c77b3ce93c10ba081d01c61f7b4d9a403f52"),
    "reportS.ico": ("rcfg icos1", "e4c887505c40c088427975ef8b2a33eba1317fc2e3502dce221a8d0bf815e8de"),
    "resendL.ico": ("rcfg icos1", "f46e890c6337df4eabf83e11dfe18aab03cf93f28cd7ba3f85f583700541c8aa"),
    "resendS.ico": ("rcfg icos1", "7307074bd583717498490dc2a7781499c607bede22193b4a93bf9d16a93d3eb3"),
    "cnfnot.ico": ("rcfg icos1", "4359c9430a1e06ad0782cca7553baa0a0657c999d5f9c01b94daa9213541ba58"),
    "conflict.ico": ("rcfg icos1", "e2adc4d983c14f2c757896e060bdc95496cca4aa03ff3e3ef5195744bcf7ea6d"),
    # [rcfg icos2]
    "securl.ico": ("rcfg icos2", "d0ca30a5aabdee8b2dff39d57c556fc9bbf31c5ce71215a76518a58d682e2eae"),
    "securs.ico": ("rcfg icos2", "5cce92f8fcb21157821e3c200916f95bfe5ffec80e04e122222073e317afc760"),
    "taskL.ico": ("rcfg icos2", "b2659a926f7b3aaafd2ab0c4993c670215d91bef49b0f876cb6a3a61ee3c8a10"),
    "taskS.ico": ("rcfg icos2", "882cbbc6c3a2ea6820d9c2dbadae459afabdafe6bd8ee82cccd79fb46667d74b"),
    "taskreqL.ico": ("rcfg icos2", "f66b6e7c11725f1477fc11195a999c0d159d056e9f2df9821c6addcdec8b35cb"),
    "taskreqS.ico": ("rcfg icos2", "1a59d45a55d2757cc7c7942d149e358c20e99e39dc87bfcac518ba3165978816"),
    "oofL.ico": ("rcfg icos2", "0ef50abc2fbb9fce963b2cf9b630bc719138f5dae1426c6632ba8c792166e551"),
    "oofs.ico": ("rcfg icos2", "ee394b0180569b92127409b33265e8800231f2546fc57095f8b0e2d299afc83c"),
    "signl.ico": ("rcfg icos2", "eee3d178524491d5a9c747d5426b6177084e496ed3a23b8797e88fef803be3ba"),
    "signs.ico": ("rcfg icos2", "36efc0177384004c82b1fbc8b38a70724c7bd0e6d7002a0ea6165f1273c09920"),
    "taskaccl.ico": ("rcfg icos2", "41be013bd98740aa8d0cc976fca2167b4820450676d0ecd9502661091a4b7f41"),
    "taskaccs.ico": ("rcfg icos2", "7aaa9b5a08c7f192fc75d0fcd9b2bf4d76fdc17da82270b61fbe3e3db5b14623"),
    "taskdecl.ico": ("rcfg icos2", "307906b5af5ecb42d228d404c03fb4b995eb9a24471910e113854f134f2ded93"),
    "taskdecs.ico": ("rcfg icos2", "14127484843b8b40f8cdc8849b405608698a44f0f64eed24c5c5970458f2bf5d"),
    "recallL.ico": ("rcfg icos2", "c7b23721c17cffb10d5cc9398278ca916f79314b9bbf38dd6470cdda600bb927"),
    "recallS.ico": ("rcfg icos2", "dad5b7001b63eed2770c456e8a053cfd740675298ee1084f6036d8c8c2845d93"),
    # [rcfg icos3]
    "postL.ico": ("rcfg icos3", "d307576e58cb182c783654109013bc337337178aee67dc23f5dc572ba7aec17a"),
    "postS.ico": ("rcfg icos3", "f576c630c5620e4e5bb1b4bcf3dd3ec418acfdf2751103eb29af98c2d306e07d"),
}


def _extract_from_outlook97(name: str) -> None:
    if not os.path.exists(OUTLOOK97_ISO):
        raise RuntimeError(f"The Outlook 97 CD image wasn't found at {OUTLOOK97_ISO}: set OUTLOOK97_ISO")
    if name in OUTLOOK97_FORMS:
        member, sha256 = "Office/Forms/" + name, OUTLOOK97_FORMS[name][1]
    else:
        member, sha256 = OUTLOOK97_FILES[name]
    os.makedirs(CACHE_DIR, exist_ok=True)
    with tempfile.TemporaryDirectory() as tmp:
        subprocess.run(["bsdtar", "-xf", OUTLOOK97_ISO, "-C", tmp, member], check=True)
        extracted = os.path.join(tmp, member)
        with open(extracted, "rb") as f:
            digest = hashlib.sha256(f.read()).hexdigest()
        if digest != sha256:
            raise RuntimeError(f"{member} from {OUTLOOK97_ISO} has SHA-256 {digest}, not {sha256}")
        shutil.move(extracted, os.path.join(CACHE_DIR, name))


# Microsoft's AdContac custom action sample for Exchange 5.5 ("Add Sender to Contacts"), a WinZip archive, read as a
# ZIP file and never run (download.microsoft.com/download/exch55/sample/5.5/W9X2K/EN-US/AdContac.exe,
# Authenticode-signed by Microsoft): its compiled DLL and its registry file.
ADCONTAC_ARCHIVE = os.environ.get("ADCONTAC_ARCHIVE", os.path.join(CACHE_DIR, "AdContac.exe"))
ADCONTAC_ARCHIVE_SHA256 = "c8b1f03c25e0b8878d5eb0e8cba6f8349430fce34d2e6498e767c9c010108683"
ADCONTAC_FILES = {"ADCONTAC.DLL": ("AdContac.dll", "d35abd770813e6671f8fd7fde0a43f5f3df8d1c61490e233f1305da2aca49dd0"),
                  "ADCONTAC.REG": ("AdContac.reg", None)}


def _extract_adcontac(name: str) -> None:
    import zipfile

    with open(ADCONTAC_ARCHIVE, "rb") as f:
        archive = f.read()
    digest = hashlib.sha256(archive).hexdigest()
    if digest != ADCONTAC_ARCHIVE_SHA256:
        raise RuntimeError(f"{ADCONTAC_ARCHIVE} has SHA-256 {digest}, not {ADCONTAC_ARCHIVE_SHA256}")
    member, sha256 = ADCONTAC_FILES[name]
    with zipfile.ZipFile(ADCONTAC_ARCHIVE) as z:
        data = z.read(member)
    if sha256 is not None and hashlib.sha256(data).hexdigest() != sha256:
        raise RuntimeError(f"{member} in {ADCONTAC_ARCHIVE} has SHA-256 {hashlib.sha256(data).hexdigest()}, not {sha256}")
    os.makedirs(CACHE_DIR, exist_ok=True)
    with open(os.path.join(CACHE_DIR, name), "wb") as f:
        f.write(data)


# Outlook 98, from its CD image (OUTLOOK98.ISO, looked for in ~/Downloads/Outlook/Outlook 98 or wherever the
# OUTLOOK98_ISO environment variable points). Setup packs its files in cabinets inside cabinets: each package on the
# CD is a cabinet set (CORE.CAB, CORE_2S.CAB...) holding the package's setup table and a second cabinet set
# (core_1.cab, core_2.CAB...) that holds the files. "core" is Outlook itself; "mpint" is the Corporate or Workgroup
# mail support for Windows NT: Outlook 98's own MAPI (version 5.5.2174) and the Exchange client's shared parts.
OUTLOOK98_ISO = os.environ.get("OUTLOOK98_ISO", os.path.expanduser("~/Downloads/Outlook/Outlook 98/OUTLOOK98.ISO"))
OUTLOOK98_PACKAGES = {
    "core": (("EN/OL98/CORE.CAB", "EN/OL98/CORE_2S.CAB", "EN/OL98/CORE_3S.CAB", "EN/OL98/CORE_4S.CAB"), "core_1.cab"),
    "mpint": (("EN/OL98/MPINT.CAB", "EN/OL98/MPINT_2S.CAB", "EN/OL98/MPINT_3S.CAB"), "mpint_1.cab"),
}
# {name in the cache: (package, member, SHA-256)}. Cached under OL98/, so no name is the same as an Outlook 97 file's.
# A member None is the package's own setup table (mpint.stf, which holds MAPISVC.INF's lines).
OUTLOOK98_FILES = {
    "OL98/OUTLOOK.EXE": ("core", "outlook.exe", "b664744f05624406c0f4d70f971d799472d974cd7eced3a9bfd34c7e5d8f8391"),
    "OL98/OUTLLIB.DLL": ("core", "outllib.dll", "e7cd04c59084128c0f489318c8ea073ca4d960c80588b6b2eb46edb60893a527"),
    "OL98/MSO97.DLL": ("core", "mso97.dll", "3756acf26c1e2c37cda2aaaa6322646d92fda763f1690aec679211cfcdc1ccf9"),
    "OL98/MSO7ENU.DLL": ("core", "mso7enu.dll", "7b5077c739f28ebde9f3b7128b7ee2f89145c3e5184d064700cec40195cb36ea"),
    "OL98/OUTLRPC.DLL": ("core", "outlrpc.dll", "120f13eef0a48ef4451960f50c07af27f9b6b858ead0935bcb1e403102c021f8"),
    "OL98/OUTLOOK.SRG": ("core", "outlook.srg", "aa26878a568ef98a4373b68b751a0d4d5c2571979f91207f87b9f45cb27e894b"),
    "OL98/OUTLSPEC.INI": ("core", "outlspec.ini", "41e4dc8db0f173b07e859927801ee3c259454328d5e06bc837b05b2badef8266"),
    "OL98/RICHED20.DLL": ("core", "riched20.dll", "77eb45a2be045ea655e22cfc6d4005117b541766516f65afc228e994da2109de"),
    "OL98/STDOLE2.TLB": ("core", "stdole2.tlb", "8a6368eb6075a3676d1010ee0d4e6450b10cc40276dd7571bf108039e17f359e"),
    "OL98/MSOUTL85.OLB": ("core", "msoutl85.olb", "2e6302026b189fd538006ca2af1fd877646cffc84c89c98ce226bf4479ef052d"),
    "OL98/ASYCFILT.DLL": ("core", "asycfilt.dll", "16e9cd0eff1648a408067bcdef9e4b0b7babca3615d243122feecfb53e618333"),
    "OL98/DLGSETP.DLL": ("core", "dlgsetp.dll", "1eb10e28406e906130b6f252b1478fbf4ee451164c4dfa57d64c500e40cc2d83"),
    "OL98/DLGSETP.ECF": ("core", "dlgsetp.ecf", "3512077f7f6a794aefa3970583c53df8794bf266f1b42d269a3e63b0ff4ab8c0"),
    "OL98/EMSUIX.ECF": ("core", "emsuix.ecf", "78e76a5785934a9cf5ed0a0abb3a5fd94059081a28fb32bdcffb13b36ee86284"),
    "OL98/EMSUIX2.ECF": ("core", "emsuix2.ecf", "6d09d3132f6f3d35c7671d3e823b9cc7dd5eb665bc61d4f32feced83be519890"),
    "OL98/NMEXCHEX.ECF": ("core", "nmexchex.ecf", "10110be3de0fff077eccaf02c0a8ea1b319a041cdb2a509f6175c77db2202a7e"),
    "OL98/CSERVE.ECF": ("core", "cserve.ecf", "c76c3ba1635e658966c5873c46b463edd73a9f2892e37a43135544ac158e1b95"),
    "OL98/FORMPSHT.ECF": ("core", "formpsht.ecf", "e87d91bf778421682b26717bdb3ac93195b57334f53bc193318fd4595ce8e4b8"),
    "OL98/MSN.ECF": ("core", "msn.ecf", "b4f50cb7b2a993c25509af512446a8610a8d48217d5528a20cacdb5efad7d46f"),
    "OL98/OLMENU.ECF": ("core", "olmenu.ecf", "ec91f7ef7e53b95a272f0f643149137d656561b7b5e6c4f5cdcef8f350ca12ff"),
    "OL98/RWIZ1.ECF": ("core", "rwiz1.ecf", "cafeae0ceec34d81749db5b7bd4d2bc97fa6311009b32faa7f05156bf5bb3d91"),
    "OL98/MAIL3.ECF": ("core", "mail3.ecf", "d9ae8b9153deb485378c6a47e53a7ed11e734b0594560ae3ca6eec5d60ed753a"),
    "OL98/PMAILEXT.ECF": ("core", "pmailext.ecf", "6dd0210f30146172161e4fa28c140949540c757be447d5415deff245efb2be26"),
    "OL98/SCRPTXTN.ECF": ("core", "scrptxtn.ecf", "771a59412b1436c1c8deea6810c9fd7d17be679bf556d57fd08d7852ca460ba4"),
    "OL98/MTMOLMNU.ECF": ("core", "mtmolmnu.ecf", "797524aa30c87f3e7b34536aadd6aa85a34c598e253ae593e5f8cb78f609460f"),
    "OL98/MSSPC.ECF": ("core", "msspc.ecf", "c9915ba42c3c27859b24362bb0cff61a42df866b1fdefaece11371d95f464923"),
    "OL98/DUMPSTER.ECF": ("core", "dumpster.ecf", "030cba3c4ac877c44bb081cf4609f50acd299428e34fea4940e93e1a6d14fe59"),
    "OL98/CCMXP.ECF": ("core", "ccmxp.ecf", "c5ec065951d4b2e8f814411128356c28ad9448bf286ea9e976a896cc94145c4f"),
    "OL98/EXSEC32.DLL": ("core", "exsec32.dll", "b31ddbb7f2ebbb29fcdf3bb45aba7d17e79cc6853d7694db3b7ab26b73e1dc3a"),
    "OL98/OUTLBAR.INF": ("core", "outlbar.inf", "0547cf74fc77ccf7c914ac99f7ab80c578be3d5a01178066bd061e59d8cd17bd"),
    "OL98/OUTFORM.DAT": ("core", "outform.dat", "435d043eb286a207cb9729be6572df23521c71246697c948610d775ca39d12a9"),
    "OL98/WELCOME.MSG": ("core", "welcome.msg", "ff0ba36d5ce7aae7d7e80316d2905d9f40f37a1d85a2d99290f89b9bb649db6c"),
    # The junk e-mail filter: CORE.STF line 55's "OutCore Files Group" and line 78, both to the Office folder
    "OL98/OUTLAS.DLL": ("core", "outlas.dll", "c6acad6918507c8c8774c84c1eea799300142cc8d101fdd443de49fd146c8dbd"),
    "OL98/FILTERS.TXT": ("core", "filters.txt", "0a77492265572fbfe5e624cf7de4524e2a0ef07899460cfdd7ea724f458675ba"),
    "OL98/MPINT.STF": ("mpint", None, "31683f164457726ac3ce828d50ca46c67f6eb5e8d87e941840612019ba6b26a4"),
    "OL98/MAPI32.DLL": ("mpint", "mapi32.dll", "ea88075bb7f74b0be0ed673890c71c3a19cb0ab46e72ddaa5bd0c6683b6cbee2"),
    "OL98/GAPI32.DLL": ("mpint", "gapi32.dll", "fe45eeea95413a48e6b47d245f439633fefe8f407cf7c2542e2a5043255b0e40"),
    "OL98/MSPST32.DLL": ("mpint", "mspst32.dll", "c50132a0231c64bbfcfcfae6c06fd4a2527489328de57a1407181e58c0b5becf"),
    "OL98/CONTAB32.DLL": ("mpint", "contab32.dll", "da03d7a64371e8c8e18918c4e7aed5cfd5699d9ce1cca7b1cc6af3a9b80f2fd5"),
    "OL98/MAPISP32.EXE": ("mpint", "mapisp32.exe", "924cc3080058b511deb5abac2a31b60da01971b4703296e6e766bfa3886e12e3"),
    "OL98/EMSUIX32.DLL": ("mpint", "emsuix32.dll", "98077c6d65acd3a8263f83d1b0568442c6ebb4d676425a06cd515148651ba07b"),
    "OL98/WMSUI32.DLL": ("mpint", "wmsui32.dll", "75af6d57f2e7a273f2ef5960266250251869ad7b99a2ca0caaae42b7bf6c6b3d"),
    "OL98/RICHED32.DLL": ("mpint", "riched32.dll", "41e91da9dfc93c88e5ec8f911c1339893d0e84097a44c93b9a9d94fe5c60bba4"),
    "OL98/MSVCRT.DLL": ("mpint", "msvcrt.dll", "df9f2aab7f7119f214c5d743d961fde4bf324f19011fbbb7e9cf666856fba0ba"),
    "OL98/MINET32.DLL": ("mpint", "minet32.dll", "62c8862ca798d6ed0ee405b2a0467b1001b112fff4a96a310e5b1eb18bd1022d"),
    "OL98/MINET.ECF": ("mpint", "minet.ecf", "32447e8d29a814ea117ae45d98a9f27ef9204a9033db498253137105078f4acb"),
    "OL98/MSFSMENU.ECF": ("mpint", "msfsmenu.ecf", "97c678b52738a108f378b955dbe8ddf322d79fd34dfc4c73d4472887118854a4"),
    "OL98/MSFSPROP.ECF": ("mpint", "msfsprop.ecf", "610cb051b0a488cd43bc671165fee89e37d41d9e45817dd59717c3df41ee3f5c"),
    "OL98/AWFEXT.ECF": ("mpint", "awfext.ecf", "a0633794fa79710ddb395ba15570342270cf37e6bbba8b3a12997409e777963f"),
    # MPINT.STF lines 492-494, in "Microsoft Exchange Server Support": the Exchange client's providers, version 5.5
    "OL98/EMSABP32.DLL": ("mpint", "emsabp32.dll", "f12a3296479cdfa56ade507fa88072f6e61ae476267c34b1f2862c50743bd385"),
    "OL98/EMSMDB32.DLL": ("mpint", "emsmdb32.dll", "0ea3136edc358ba84dfbcda52e416f7b71dccb19d4f83b2825d2b7117783178b"),
    "OL98/EMSUI32.DLL": ("mpint", "emsui32.dll", "b5c47123091a17e1a81775cfaba70aa80f90afa83b2c516332b10f4c43c3425c"),
}

# Outlook 98's forms (MPINT.STF line 772, "Visuals for Forms Design", and 778): {name setup gives the file in Outlook's Forms
# folder (MPINT.INF): (member of the mpint package, MPINT.INF section, SHA-256)}. Cached under OL98/FORMS/.
OUTLOOK98_FORMS = {
    # [cfg keep]
    "schdcncl.cfg": ("schdcncl.cfg", "cfg keep", "31ae6214d1f35b761f1ac0a3a7e7561bc752f526c53bc21b548f0d734b51c18c"),
    "schdreq.cfg": ("schdreq.cfg", "cfg keep", "d5028dde6cbf6a2dcadd6e5effccec8a787ddbdcdf2c0567435b5a99e5087942"),
    "schdresn.cfg": ("schdresn.cfg", "cfg keep", "98c37c5c2d21ff2aaffb4d4f62d6d40c6d5d16269135c94dd2c2042c5827811e"),
    "schdresp.cfg": ("schdresp.cfg", "cfg keep", "85b95eb6c2124edc03a521879cb76e6179458a704cf6593c868187f46ff53a48"),
    "schdrest.cfg": ("schdrest.cfg", "cfg keep", "9e55a166c6a9f6532ecbdf096b7db98318a4de548c5ffd42e3d40527cbd5ffb6"),
    # [cfg icos keep]
    "scdcncll.ico": ("scdcanL.ico", "cfg icos keep", "bb13eb8d85ed3994c9e63524710c8fca682bfd6adf9d382e43b94d5e456855ae"),
    "scdcncls.ico": ("scdcans.ico", "cfg icos keep", "0173e0de1d0b05e3548890f8c0bdb3e1fc31fba1e2cbf1d5f186c6a114e92b00"),
    "scdreql.ico": ("scdreql.ico", "cfg icos keep", "eb89b422356d0e020d5386091025d73bfafc05f68feecabb50c2254d211a05b3"),
    "scdreqs.ico": ("scdreqs.ico", "cfg icos keep", "76cbae2690020da846f55b171d46790e44f40b3c60a436c61d883e197adf5bd0"),
    "scdresnl.ico": ("scdresnl.ico", "cfg icos keep", "5562e996aac23cd64243ade5b9c58d93cb09730361b0e9cc924c8d8fe8c9d77b"),
    "scdresns.ico": ("scdresns.ico", "cfg icos keep", "50bb6770094fe9d52d3a8055f165ab016bf0b0ab7159e946d1607506875c37fd"),
    "scdrespl.ico": ("scdrespl.ico", "cfg icos keep", "36c746466fe0858ef52369a54276a10c678bc9837b292516ffb45dcf9d4154ac"),
    "scdresps.ico": ("scdresps.ico", "cfg icos keep", "ffd812a2b3463dbe3fc0f0c799db7f47a2c1c8b71470330b013541aab9cf59b1"),
    "scdrestl.ico": ("scdrestl.ico", "cfg icos keep", "eebbb818c32072703aa1bcd9d7726bec8a7444428930956b732df5aa4822a374"),
    "scdrests.ico": ("scdrests.ico", "cfg icos keep", "38f84cc7e94fadd1f0228f9022e6817a68b6ab146016a90bdb7bac98c7846444"),
    "postl.ico": ("postl.ico", "cfg icos keep", "d307576e58cb182c783654109013bc337337178aee67dc23f5dc572ba7aec17a"),
    "posts.ico": ("posts.ico", "cfg icos keep", "f576c630c5620e4e5bb1b4bcf3dd3ec418acfdf2751103eb29af98c2d306e07d"),
    # [cfg]
    "activity.cfg": ("activity.cfg", "cfg", "ae434fc8502ea4393c27ed1a75996da7c67c420cfbb9ed47e54a9efae1ea1f3f"),
    "appt.cfg": ("appt.cfg", "cfg", "b110673a99c92f6991bd4c33091e2a109d160d5632c385c0ac11023481fdbef3"),
    "contact.cfg": ("contact.cfg", "cfg", "be5aee0812db3c5a863bd8769d705825a8a9b2da28dce60f82496d35134d8b4a"),
    "doc.cfg": ("doc.cfg", "cfg", "0984a4e50e69a4963b3725452b350bad2baad432bd897425e39259304ef68a44"),
    "exitem.cfg": ("exitem.cfg", "cfg", "f0b32b336cb5520a71673507f780f30e43e9df5ff34cde98c43c8e3f9b79d11a"),
    "ipm.cfg": ("ipm.cfg", "cfg", "e7cd8ebe5eadee06375eb77997a6c0646e3f39cdc21934bc5bb5306d40b20af1"),
    "note.cfg": ("note.cfg", "cfg", "1ccac3a1f0d5ffadae6a8e2d1f47caad07c5ad98d17e2d39874ec3aed33b9beb"),
    "ooftmpl.cfg": ("ooftmpl.cfg", "cfg", "c1c38cf2b433d37e07847c2bb545031d236dab82e7ffbc8b4ee84ca8da546167"),
    "post.cfg": ("post.cfg", "cfg", "646f399c56d0c63e6d99218662b09559b6b73348ea2faec7582c74aed381b859"),
    "postit.cfg": ("postit.cfg", "cfg", "fbf0d0191b8597253cca76351df0faeda412274bc4dc659e107a9b83ce1ebe74"),
    "remote.cfg": ("remote.cfg", "cfg", "af24357686e22f5a18e80dc30c0334f904f286d665a83af00c2544dcd548a3f2"),
    "report.cfg": ("report.cfg", "cfg", "ff817c7284303c3ad4dbc909ecd7e4a9a329c9c2359729094ca86eebdc908f9c"),
    "resend.cfg": ("resend.cfg", "cfg", "0c6dd6d557d5e8bb6bbfcce1d8985e43703d4cbba713cb654b752495a03f10f9"),
    "task.cfg": ("task.cfg", "cfg", "718cb57118987b805459e5bc0e04e98646fe30d50e4b00aefc9181b653591a69"),
    "repltmpl.cfg": ("repltmpl.cfg", "cfg", "436fe594ce94c628cb085e55690bdf5ed429bad2347e5b9d36250905ec383a8a"),
    "taskreq.cfg": ("taskreq.cfg", "cfg", "b7cd4c8b1600ae029031ed5e606fab546df3580b15e02df7fb87096fb601b982"),
    "secure.cfg": ("secure.cfg", "cfg", "9aaef268215abe43fabb3c8adabf077d459e4625584cd932cc60bc3b66bb9492"),
    "sign.cfg": ("sign.cfg", "cfg", "a4ce986137670fd9bd0de40ce5c5e017babcd46cb1b1e79ca0049fef6994a6ff"),
    "smimes.cfg": ("smimes.cfg", "cfg", "0f0660b513d0ec83ced4d5eebeee23ae19511b1fa8e6b72376e7c91da5052631"),
    "smimee.cfg": ("smimee.cfg", "cfg", "c8def9433b0080c2414f74409ac4f823978cc1c6fcccc2ff26d37762c78d702c"),
    "taskdec.cfg": ("taskdec.cfg", "cfg", "83b8a4b23311026e6539ce99d53dd9092c9c6017aa5847dea7bed7289d504bed"),
    "taskupd.cfg": ("taskupd.cfg", "cfg", "933fb1fcd84fb2b9279423a0a3d412d766bad8a36dafc80090dcc2860e468bb3"),
    "taskacc.cfg": ("taskacc.cfg", "cfg", "2627b0802eab57262e7623ade1e5608e1b4f3f07f896dbe28384c022f20ec6b2"),
    "cnfnot.cfg": ("cnfnot.cfg", "cfg", "e55c5f4dd61476f1161a07d6fc30454c6646cc540715971e4b474c0ac3299ba3"),
    "cnfres.cfg": ("cnfres.cfg", "cfg", "8731dcc1c5824b2f15ea2a049146269ee5f56ec554bc6650341b2968acf8b440"),
    "recall.cfg": ("rec.cfg", "cfg", "04e0c4cae50106fc9cd4dad0267d9d3060a1abed35a197b1c9dcadcd60d2f889"),
    "rclrpt.cfg": ("rclrpt.cfg", "cfg", "ad4a972234cad2001ea5871e2fecf6359e46bf36092743d199b97109ab975f96"),
    # [cfg icos1]
    "activitl.ico": ("activitl.ico", "cfg icos1", "fdabe4d4227dc5f33ff6cf5d48d6ab5990c8dcd443e1aa22bda62feeb26c41cc"),
    "activits.ico": ("activits.ico", "cfg icos1", "d6c2267dc3fd3886642e34921f8f92c4a111c7db791f2897b0fee396b3309167"),
    "apptl.ico": ("apptl.ico", "cfg icos1", "8586970cdc62efb65137c64c2b3550193f53f446ac6724309ce62ba0f4115aa2"),
    "appts.ico": ("appts.ico", "cfg icos1", "eeca724921d33ac52cdb15da5656c839c4f6cfcab536c7e4d0bdddbb1fc24e1f"),
    "contactl.ico": ("contactl.ico", "cfg icos1", "5e89277e0301e1b53307a373c5ded5ea976aa5602c66f01cb07fe72f9ab842e5"),
    "contacts.ico": ("contacts.ico", "cfg icos1", "6fe949187a1e1ebfeb92a94080c5e2d62c50d86baa9dea9cbfde7b387147b5c0"),
    "docl.ico": ("docl.ico", "cfg icos1", "db24ebb5e3509594d5415a4509c73d4e7b3995d98d8e79b6692c57992dea813a"),
    "docs.ico": ("docs.ico", "cfg icos1", "96b77388ba7a206cfe082b0afc80b6e610dc986d8700834a8fe4db445a1cf5fb"),
    "exiteml.ico": ("exiteml.ico", "cfg icos1", "ec0a7791f804c7a453e995b77a0b211cb8326f657be13a44c1cc7b54342835cc"),
    "exitems.ico": ("exitems.ico", "cfg icos1", "b4d9cb5c4896aeb7e24119c98a6cca3c5fac9fc95c1ada6eb0cdfb58392f62c7"),
    "ipml.ico": ("ipml.ico", "cfg icos1", "21f104b8af374057bbdd09db51d7012c1bc1dc44c44c72077bf7fc3ad4385fe5"),
    "ipms.ico": ("ipms.ico", "cfg icos1", "f674991b0dd887ffdf182f488798d4ccad59a429773ca18f3e91a3800db59579"),
    "notel.ico": ("notel.ico", "cfg icos1", "386513a667970143b930471bdf3cfe24102b140da6f56e7098b30bd5d37c6a21"),
    "notes.ico": ("notes.ico", "cfg icos1", "ae5ddf0608b314a525472ffdc1bc68b8b0430585617ada9a04c3e896cb4c6b76"),
    "postitl.ico": ("postitl.ico", "cfg icos1", "a7a757115b59922dc575a7d05969a49b6686b3170e8f9d4e47dc940321cbf498"),
    "postits.ico": ("postits.ico", "cfg icos1", "66828c60e97cfa225d27dcf49f07f0aab6dfeaaf2fc72d2fbe793a4b0e6215e4"),
    "remotel.ico": ("remotel.ico", "cfg icos1", "331755710f7d78b04c48949b697d8466c4db298d997f3ea55da32eebe1bd5885"),
    "remotes.ico": ("remotes.ico", "cfg icos1", "1b726d091c58c81aaebdff6dfdd9c30e78b2a4b22236531fac0bed8eae64f426"),
    "reportl.ico": ("reportl.ico", "cfg icos1", "b73d1673ca00303d2f385a091786c77b3ce93c10ba081d01c61f7b4d9a403f52"),
    "reports.ico": ("reports.ico", "cfg icos1", "e4c887505c40c088427975ef8b2a33eba1317fc2e3502dce221a8d0bf815e8de"),
    "resendl.ico": ("resendl.ico", "cfg icos1", "f46e890c6337df4eabf83e11dfe18aab03cf93f28cd7ba3f85f583700541c8aa"),
    "resends.ico": ("resends.ico", "cfg icos1", "7307074bd583717498490dc2a7781499c607bede22193b4a93bf9d16a93d3eb3"),
    "cnfnot.ico": ("cnfnot.ico", "cfg icos1", "4359c9430a1e06ad0782cca7553baa0a0657c999d5f9c01b94daa9213541ba58"),
    "conflict.ico": ("conflict.ico", "cfg icos1", "e2adc4d983c14f2c757896e060bdc95496cca4aa03ff3e3ef5195744bcf7ea6d"),
    # [cfg icos2]
    "securl.ico": ("securl.ico", "cfg icos2", "77caefdcc8942a5275f0e3df96b042881d77dba4fcdc2355daee1940f3a27204"),
    "securs.ico": ("securs.ico", "cfg icos2", "e5aa453810eb493bae95a31bfd1e18ad2b701f3fb247b17aa92a07b75c4ad0f5"),
    "taskl.ico": ("taskl.ico", "cfg icos2", "b2659a926f7b3aaafd2ab0c4993c670215d91bef49b0f876cb6a3a61ee3c8a10"),
    "tasks.ico": ("tasks.ico", "cfg icos2", "882cbbc6c3a2ea6820d9c2dbadae459afabdafe6bd8ee82cccd79fb46667d74b"),
    "taskreql.ico": ("taskreql.ico", "cfg icos2", "f66b6e7c11725f1477fc11195a999c0d159d056e9f2df9821c6addcdec8b35cb"),
    "taskreqs.ico": ("taskreqs.ico", "cfg icos2", "1a59d45a55d2757cc7c7942d149e358c20e99e39dc87bfcac518ba3165978816"),
    "oofl.ico": ("oofl.ico", "cfg icos2", "0ef50abc2fbb9fce963b2cf9b630bc719138f5dae1426c6632ba8c792166e551"),
    "oofs.ico": ("oofs.ico", "cfg icos2", "ee394b0180569b92127409b33265e8800231f2546fc57095f8b0e2d299afc83c"),
    "signl.ico": ("signl.ico", "cfg icos2", "69685383e7f8fd182cf488035988b7da54d8a1546312a2f6ba833a139602edf2"),
    "signs.ico": ("signs.ico", "cfg icos2", "682a9745f359f1a8938e872fba1cd159d4cca0b483b9369ff9aadf9dc6d14c97"),
    "taskaccl.ico": ("taskaccl.ico", "cfg icos2", "41be013bd98740aa8d0cc976fca2167b4820450676d0ecd9502661091a4b7f41"),
    "taskaccs.ico": ("taskaccs.ico", "cfg icos2", "7aaa9b5a08c7f192fc75d0fcd9b2bf4d76fdc17da82270b61fbe3e3db5b14623"),
    "taskdecl.ico": ("taskdecl.ico", "cfg icos2", "307906b5af5ecb42d228d404c03fb4b995eb9a24471910e113854f134f2ded93"),
    "taskdecs.ico": ("taskdecs.ico", "cfg icos2", "14127484843b8b40f8cdc8849b405608698a44f0f64eed24c5c5970458f2bf5d"),
    "recalll.ico": ("recl.ico", "cfg icos2", "c7b23721c17cffb10d5cc9398278ca916f79314b9bbf38dd6470cdda600bb927"),
    "recalls.ico": ("recs.ico", "cfg icos2", "dad5b7001b63eed2770c456e8a053cfd740675298ee1084f6036d8c8c2845d93"),
}
OUTLOOK98_FILES.update({"OL98/FORMS/" + name: ("mpint", member, sha256)
                        for name, (member, _section, sha256) in OUTLOOK98_FORMS.items()})


def _extract_outlook98(name: str) -> None:
    """Every file of `name`'s package that OUTLOOK98_FILES lists, unpacked from the CD image once: the package's
    outer cabinet set, then the inner set it holds. Each is checked against its SHA-256 before it is cached."""
    _need_cabextract()
    if not os.path.exists(OUTLOOK98_ISO):
        raise RuntimeError(f"The Outlook 98 CD image wasn't found at {OUTLOOK98_ISO}: set OUTLOOK98_ISO")
    package = OUTLOOK98_FILES[name][0]
    outer, inner = OUTLOOK98_PACKAGES[package]
    with tempfile.TemporaryDirectory() as tmp:
        subprocess.run(["bsdtar", "-xf", OUTLOOK98_ISO, "-C", tmp, *outer], check=True)
        unpacked = os.path.join(tmp, "unpacked")
        os.makedirs(unpacked)
        # cabextract follows a set from its first cabinet; each outer part warns of the padding the CD added
        subprocess.run(["cabextract", "-q", "-d", unpacked, *(os.path.join(tmp, p) for p in outer)],
                       check=False, stderr=subprocess.DEVNULL)
        files = os.path.join(tmp, "files")
        subprocess.run(["cabextract", "-q", "-d", files, os.path.join(unpacked, inner)], check=True)
        for cached, (pkg, member, sha256) in OUTLOOK98_FILES.items():
            if pkg != package:
                continue
            source = os.path.join(unpacked, package + ".stf") if member is None else os.path.join(files, member)
            with open(source, "rb") as f:
                digest = hashlib.sha256(f.read()).hexdigest()
            if digest != sha256:
                raise RuntimeError(f"{member or package + '.stf'} from {OUTLOOK98_ISO} has SHA-256 {digest}, "
                                   f"not {sha256}")
            target = os.path.join(CACHE_DIR, cached)
            os.makedirs(os.path.dirname(target), exist_ok=True)
            shutil.move(source, target)


# Outlook 2000 (the English "MSOUTLK9" disc of May 1999, X04-85647, whose image messaging.OUTLOOK2000_ISO names): the
# files its setup installs with Corporate or Workgroup mail support on Windows NT 4.0 (outlook2000.py). {the file's
# key in DATA1.MSI's File table: (where it is on the disc, or "OFFICE1.CAB/" and its name in that cabinet, SHA-256)},
# cached under OL2000/. Its MAPI's files are messaging.OUTLOOK2000_FILES, cached with the other versions' MAPI.
OUTLOOK2000_FILES = {
    "DATA1.MSI": ("DATA1.MSI", "384e31996e48d1b3102ff1230a3f912fe33936fcc9809ae19218bae0316bdf95"),  # the package setup installs from
    "cnfnot32.exe_0004": ("PFILES/COMMON/SYSTEM/MAPI/1033/CNFNOT32.EXE",
        "f37ea5e8c542786a464be6f60f07bae0eb946d6c998a9114758b5fd3f8476fec"),
    "dumpster.dll": ("PFILES/COMMON/SYSTEM/MAPI/1033/DUMPSTER.DLL",
        "02ce77599600d625c057226eb90f51b5566044e2b440f97efc49902b79ea9774"),
    "emsabp32.dll_0005": ("PFILES/COMMON/SYSTEM/MAPI/1033/EMSABP32.DLL",
        "282e045acdb1342303d1f7e02162baa259f580966340379270068ff9192de6ea"),
    "emsmdb32.dll_0005": ("PFILES/COMMON/SYSTEM/MAPI/1033/EMSMDB32.DLL",
        "73da7300f495eb19b0124c6a954d8b64d51bd86bc0e8afa0be551f6fe2e4ddde"),
    "emsui32.dll_0005": ("PFILES/COMMON/SYSTEM/MAPI/1033/EMSUI32.DLL",
        "512e1c023ca0f6f1087b3a6d525edf75177dec5fd064aa0d06ebdc567e05eab0"),
    "esconf.dll": ("PFILES/COMMON/SYSTEM/MAPI/1033/ESCONF.DLL",
        "0e155f1661bfe78b5fbeb4631e89870d367612d9d5e937eb619ba753e56a6fc6"),
    "exsec32.dll_0005": ("PFILES/COMMON/SYSTEM/MAPI/1033/EXSEC32.DLL",
        "4662cb2e8922fcd71c1b0dca13cd307bf5588e81aea6dfcfdaefee25f9f9084d"),
    "inetab32.dll": ("PFILES/COMMON/SYSTEM/MAPI/1033/INETAB32.DLL",
        "b68df9f9cc126094ecbe612b687a7e79ca6b1eb770428d9042794b09037ff804"),
    "outex.dll": ("PFILES/COMMON/SYSTEM/MAPI/1033/OUTEX.DLL",
        "57e2271acc6d85c2aaae80689d7a1aba1e2773513de51a40418a33193a04327a"),
    "pstprx32.dll_0002": ("PFILES/COMMON/SYSTEM/MAPI/1033/PSTPRX32.DLL",
        "b69a0b815f407d6e1ce4be5d0eed5c52abb39fdd9e4121bf6df8e295242d9c42"),
    "scrptxtn.dll": ("PFILES/COMMON/SYSTEM/MAPI/1033/SCRPTXTN.DLL",
        "34c4263fa49fc312528c8eb5aec8f917c016db53790955f068b5beef2bec92c3"),
    "cmc.dll_0004": ("PFILES/COMMON/SYSTEM/MAPI/1033/NT/CMC.DLL",
        "708fc108e25a504d4bf891ae3138d1f51f9581096cf580ca8709d9cf081491df"),
    "mlcfg32.cpl_0001": ("PFILES/COMMON/SYSTEM/MAPI/1033/NT/MLCFG32.CPL",
        "968a43ab0b42845446261642658dbec894d21156d248313ac3b64d953cd84fc7"),
    "mmfmig32.dll_0004": ("PFILES/COMMON/SYSTEM/MAPI/1033/NT/MMFMIG32.DLL",
        "f97e164badd5af996d82e330c15ce783b74974deefd83633e9d6af28e00213fc"),
    "newprof.exe_0002": ("PFILES/COMMON/SYSTEM/MAPI/1033/NT/NEWPROF.EXE",
        "a3dfbeee3c95e33f3ddbe267fe8522cc0a3aaf410a85d48610bc90bc796772ab"),
    "omint.dll_0001": ("PFILES/COMMON/SYSTEM/MAPI/1033/NT/OMINT.DLL",
        "80df3a6d17b75599e90047703e669c2f9fe8bd67cb06e7a2e47d4ed8445e24a1"),
    "omipstnt.dll_0001": ("PFILES/COMMON/SYSTEM/MAPI/1033/NT/OMIPSTNT.DLL",
        "cf28f57495c5fa24914b56776895b9f431580c50f7cb026c13f0cbe936dcd053"),
    "scanpst.hlp_0001": ("PFILES/COMMON/SYSTEM/MAPI/1033/NT/SCANPST.HLP",
        "b493920da96c5feb97d43b3a938bb50984d366abbd90877a9c3df0fd2ae6189b"),
    "blnmgr.dll": ("PFILES/MSOFFICE/OFFICE/BLNMGR.DLL",
        "23bf7b8aa7c9f4de4d72781428e6bd591a6b515f07939b3413135c45ac58ff01"),
    "blnmgrps.dll": ("PFILES/MSOFFICE/OFFICE/BLNMGRPS.DLL",
        "bf546b2a009b057f4b62b44aeb365edf32afd1e1e86a7378229a5258ec23953b"),
    "clippit.acg": ("PFILES/MSOFFICE/OFFICE/CLIPPIT.ACG",
        "8f3858925f0c9eb2149180de582aa7e35f3c31f655d0262a02d4d8fd00f500a7"),
    "clippit.acs": ("PFILES/MSOFFICE/OFFICE/CLIPPIT.ACS",
        "0ed1ab3ee8f349d0c2b5446029049be1d64c2294b2b72343ddd5e69e62e08e5f"),
    "dlgsetp.dll": ("PFILES/MSOFFICE/OFFICE/DLGSETP.DLL",
        "d72f451f3288aca7360476a27792bae353ba9d15082c4b3d8b302a0d14502ade"),
    "dot.acg": ("PFILES/MSOFFICE/OFFICE/DOT.ACG", "4796e18429a8483d1e7e12213ed06c334ade5fd6aae0d498d9eeb732ea9f4acf"),
    "envelope.dll": ("PFILES/MSOFFICE/OFFICE/ENVELOPE.DLL",
        "4c0a89c9ec92012daa9061c189f9812ca35bddd5a2d5b6276bbadd7bc722699a"),
    "f1.acg": ("PFILES/MSOFFICE/OFFICE/F1.ACG", "17b72188c72b5d462cea450cbfb44eb8a593c28de110b4a0a09c39d2d71527c8"),
    "genius.acg": ("PFILES/MSOFFICE/OFFICE/GENIUS.ACG",
        "fb025d3bab3bb8d640dea50755a947349ae471e8cd46ce9986b0f7f2dbdb5efe"),
    "logo.acg": ("PFILES/MSOFFICE/OFFICE/LOGO.ACG", "6f9b38d306a5f67c60c238a285944a59ef43780bb96dbaf98feb97785b9e439d"),
    "mimedir.dll": ("PFILES/MSOFFICE/OFFICE/MIMEDIR.DLL",
        "59ce90566dcaaebb8eb0542aacf2255cd6dfdb8ab0708aa05167aab02c31f59c"),
    "mlshext.dll": ("PFILES/MSOFFICE/OFFICE/MLSHEXT.DLL",
        "ecc9624d8c234494f15094a5a746f0a9e8d3d52d61175bf2d0450981267526da"),
    "mnature.acg": ("PFILES/MSOFFICE/OFFICE/MNATURE.ACG",
        "4e837dd9bb2a661c616f72d721052a77c170ffeb830f840ef70a46bd3e2c6812"),
    "msdetect.det": ("PFILES/MSOFFICE/OFFICE/MSDETECT.DET",
        "e7cd9089140b644421eda157a30964d33791b416ff554fb3ddb2ed549a4c6909"),
    "msdetect.dll": ("PFILES/MSOFFICE/OFFICE/MSDETECT.DLL",
        "603c8d63bdecb4ae39cc9e1b2091ccd6e13001b0a8d013db14314727a8294a1b"),
    "mso9.dll": ("PFILES/MSOFFICE/OFFICE/MSO9.DLL", "f3074df17e08079342821ae31d6892136d1b86f62a25a76bf42da571444ae928"),
    "msohev.dll": ("PFILES/MSOFFICE/OFFICE/MSOHEV.DLL",
        "64b207bd0235469f4fa35c651adcd47a80aa11b3c3234c0c8a2c077900dbfda6"),
    "msohtmed.exe": ("PFILES/MSOFFICE/OFFICE/MSOHTMED.EXE",
        "cc19c07d9f9a1540227573337678dede67aa37325ac0db1d76a227204806db0b"),
    "msoutl9.olb": ("PFILES/MSOFFICE/OFFICE/MSOUTL9.OLB",
        "edc677c7a003d694522d54581101f87a0424ec1304460ab29bbeea4a3c1af666"),
    "msoutlo.pip_0001": ("PFILES/MSOFFICE/OFFICE/MSOUTLO.PIP",
        "a5f45b3748c180c62bb7d374209056e25b42a7f8fde9ab3b3a24a5c602d000f5"),
    "offcat.acg": ("PFILES/MSOFFICE/OFFICE/OFFCAT.ACG",
        "1ad53f17cf7698724ada3c711d321efd30fc2503a303563f3fa3db6d94539220"),
    "olkfstub.dll": ("PFILES/MSOFFICE/OFFICE/OLKFSTUB.DLL",
        "ddca4f8aecc194acd3608b067bb036ed056691ba1596eedd152b2df19afba050"),
    "outlacct.dll": ("PFILES/MSOFFICE/OFFICE/OUTLACCT.DLL",
        "5c9061e410fe11be832213c30d8d9fd94f59a39ba0b3268a7a1aa06226e960d8"),
    "outlas9.dll": ("PFILES/MSOFFICE/OFFICE/OUTLAS9.DLL",
        "46173d12155301c0b07a2fc0262db1e36f240966bfcad76cd56641e414910b26"),
    "outlctl.dll": ("PFILES/MSOFFICE/OFFICE/OUTLCTL.DLL",
        "3a7e496a6126fdf1f87cadbc1a836fbe6d83a67c0e9e09dc661dda0e75d1c75c"),
    "outllib.dll": ("PFILES/MSOFFICE/OFFICE/OUTLLIB.DLL",
        "5a17c187c1101615add704531931870f6e2de615eae8d88a9d31d162f13cda3e"),
    "outlmime.dll": ("PFILES/MSOFFICE/OFFICE/OUTLMIME.DLL",
        "efb3be8014db6f9ce89560bb4d26fe655af7fa0947ffc8b6e92145e6cbc026e9"),
    "outlook.exe": ("PFILES/MSOFFICE/OFFICE/OUTLOOK.EXE",
        "e69a24878f6345a428fddf83b6ebb847931391f981eaf98908ef3b6801658809"),
    "outlrpc.dll": ("PFILES/MSOFFICE/OFFICE/OUTLRPC.DLL",
        "f88aa8114cc642aae9c28a50d7a7a14553149cfb95dbfa536776ea6e82319245"),
    "outlvbs.dll_0001": ("PFILES/MSOFFICE/OFFICE/OUTLVBS.DLL",
        "1b2a9f1038024461908ad9c7069f7bcc15082b9dc62fa225af549fdc0171e01a"),
    "recall.dll": ("PFILES/MSOFFICE/OFFICE/RECALL.DLL",
        "3da8ac8695c87123c17c3f3adbebf768f7479b6845b0505c5d0da15902a76afd"),
    "reminder.wav": ("PFILES/MSOFFICE/OFFICE/REMINDER.WAV",
        "a9de4dbd509cad6adcf6f2d7ce6d6f03b6423cef58c67d1ad9addb2f41f96bcf"),
    "rocky.acg": ("PFILES/MSOFFICE/OFFICE/ROCKY.ACG",
        "9bd16af8dbdfa2acf87302a1f4868c5f6d4cada87ab57830f859f468e64f0b56"),
    "rtfhtml.dll": ("PFILES/MSOFFICE/OFFICE/RTFHTML.DLL",
        "9d91eda0c2d6c04cf9aa2d3f2ce6de34066af612590a12faf830007e2a040a17"),
    "selfreg.dll": ("PFILES/MSOFFICE/OFFICE/SELFREG.DLL",
        "8878e1e600abeb4bd7324a8435f8ffcaea438743bdc9e0da154bdcf8ecc879a3"),
    "sendto9.dll": ("PFILES/MSOFFICE/OFFICE/SENDTO9.DLL",
        "1f89d0e5739203df5a59e9dbc678b9b71481046a4db17070b115f340e290c1e3"),
    "startwiz.dll": ("PFILES/MSOFFICE/OFFICE/STARTWIZ.DLL",
        "02c534f0ad84f1ab80ab53d77b68ca4474fdc9c28062602bfad794505463b972"),
    "welcome.msg": ("PFILES/MSOFFICE/OFFICE/WELCOME.MSG",
        "264cb56193839fbd8db97920ef312c46b6f72b1cc1d42709a2226bca6c3500cf"),
    "envelopr.dll": ("PFILES/MSOFFICE/OFFICE/1033/ENVELOPR.DLL",
        "8a46cccce94c8f0564a9f8d6a4cdfe69f1b01ae7c984ec0989439903a085b538"),
    "lvreg.dll": ("PFILES/MSOFFICE/OFFICE/1033/LVREG.DLL",
        "ea035e42cba7f381a624d1b2a3d57c6edfdfa19a3ca68edb48fd657d1b744e0b"),
    "mso9intl.dll": ("PFILES/MSOFFICE/OFFICE/1033/MSO9INTL.DLL",
        "2a95c8066b6285c3f717e76e3e95b2e3975c5f5504ec84bc0b14c91122b6ae59"),
    "oballoon.dll": ("PFILES/MSOFFICE/OFFICE/1033/OBALLOON.DLL",
        "6f911e375c079a112d324462a1a5814a17c77787169414b3a378fe06ab9cb72f"),
    "outform.dat": ("PFILES/MSOFFICE/OFFICE/1033/OUTFORM.DAT",
        "4d419bf2a211ffa0f9f1e1931f2f8466affe6973909554f91f4608ff7e339f71"),
    "outlbar.inf": ("PFILES/MSOFFICE/OFFICE/1033/OUTLBAR.INF",
        "a8431da3a386ff8adb8c2ad3f925179407ab254a3e11fdf3531dd7eb3882a58c"),
    "outllibr.dll": ("PFILES/MSOFFICE/OFFICE/1033/OUTLLIBR.DLL",
        "807d3d975cfc64fdcf0c1064ede227086b612264414fc1ae151ec1e005f58a92"),
    "outlook.txt": ("PFILES/MSOFFICE/OFFICE/1033/OUTLOOK.TXT",
        "976b8a4d5e93bbf51afede09fc1c17b884ed6ed1c4c27973bc17b3324fc7e239"),
    "outlwvw.dll": ("PFILES/MSOFFICE/OFFICE/1033/OUTLWVW.DLL",
        "cf5151f0fafda32c6f284534e76d6f53235ae8a3f83db2ec1a2c3e7750e3ee2a"),
    "awfext.ecf": ("PFILES/MSOFFICE/OFFICE/ADDINS/AWFEXT.ECF",
        "dde98e30eea9d2883da7e6f23e22bf2f6e853f3bab8c3fe5ffa381bef5203898"),
    "ccmxp.ecf": ("PFILES/MSOFFICE/OFFICE/ADDINS/CCMXP.ECF",
        "2f37bd283f90308d98827012590749a15d7e5a9ca81b82880345955f489739f8"),
    "dlgsetp.ecf": ("PFILES/MSOFFICE/OFFICE/ADDINS/DLGSETP.ECF",
        "b2b02422e1e902672532938ce1fd9a3952e6f65991abb5767f703464b377642b"),
    "dumpster.ecf": ("PFILES/MSOFFICE/OFFICE/ADDINS/DUMPSTER.ECF",
        "bf779b7bb9ae31052d34bc40f0a6c04330acd1913ac22b8b2ac5f25a991f9cbf"),
    "faxext.ecf": ("PFILES/MSOFFICE/OFFICE/ADDINS/FAXEXT.ECF",
        "675e5cfa8bcf8c0a9f0fc74b3ebb6cd600c039cc276701eded0ab54b4e443637"),
    "fldpub.ecf": ("PFILES/MSOFFICE/OFFICE/ADDINS/FLDPUB.ECF",
        "12d9cf8cdd3dc8933bf66be4f61bd8c28123a5a98c3c4760ed7d8d100e80af0d"),
    "frmrdrct.dll": ("PFILES/MSOFFICE/OFFICE/ADDINS/FRMRDRCT.DLL",
        "c8d51b913adc03d96ce85fa9201a605642e06655f2c6cae61146046feafb71c0"),
    "frmrdrct.ecf": ("PFILES/MSOFFICE/OFFICE/ADDINS/FRMRDRCT.ECF",
        "0d536a5f083cc215df83ca11a03b8fd442d196f6181b64c04a99483166c079dc"),
    "mail3.ecf": ("PFILES/MSOFFICE/OFFICE/ADDINS/MAIL3.ECF",
        "32314e1e188f22bbfed9cb462fd572283d87737dd611751b0fd162a274ec1ae4"),
    "minet.ecf": ("PFILES/MSOFFICE/OFFICE/ADDINS/MINET.ECF",
        "089811f2c8abe911ff1ff860f18fb1683275995f508c5fdf70794acd012e2b38"),
    "msfsmenu.ecf": ("PFILES/MSOFFICE/OFFICE/ADDINS/MSFSMENU.ECF",
        "2e9827d46c10650c8ff68094c391f1a2332a768f35f1133b16aa0dca61809c25"),
    "msfsprop.ecf": ("PFILES/MSOFFICE/OFFICE/ADDINS/MSFSPROP.ECF",
        "0c15737c37fb1390b99ee56935f7e762378619a407f7b03c06d138f1de472649"),
    "msn.ecf": ("PFILES/MSOFFICE/OFFICE/ADDINS/MSN.ECF",
        "a537adf2ef7aa4a3446a4ca91ffc392947d89bfb5e8e6a4ba88f2244991ca883"),
    "msspc.ecf": ("PFILES/MSOFFICE/OFFICE/ADDINS/MSSPC.ECF",
        "32b3dc0db0cb872e5ab6189997b9ef6f146f5c08c140120c84f77768a1f6b679"),
    "mtmolmnu.ecf": ("PFILES/MSOFFICE/OFFICE/ADDINS/MTMOLMNU.ECF",
        "797524aa30c87f3e7b34536aadd6aa85a34c598e253ae593e5f8cb78f609460f"),
    "nmexchex.ecf": ("PFILES/MSOFFICE/OFFICE/ADDINS/NMEXCHEX.ECF",
        "9c0d29f2ab45de81b2ad1ffb7616f1989df78658ecfb07be5d5b64a409facc53"),
    "olmenu.ecf": ("PFILES/MSOFFICE/OFFICE/ADDINS/OLMENU.ECF",
        "b3974c413d75f529d5dfa22acb64d41908549b0910bffdb129b7243098e84994"),
    "outex.ecf": ("PFILES/MSOFFICE/OFFICE/ADDINS/OUTEX.ECF",
        "5e73f497b6597eafd9e2ad833663a9352ecbeaf135ef855c37b86e9c8af1d2fe"),
    "outex2.ecf": ("PFILES/MSOFFICE/OFFICE/ADDINS/OUTEX2.ECF",
        "701e057940623f4da139d0caef9e63ff0c70963de98c1b3aaa4701a742b5d928"),
    "outlvba.dll": ("PFILES/MSOFFICE/OFFICE/ADDINS/OUTLVBA.DLL",
        "684d0a41683d614b526bdf477ee1d6aaf21ba50fc110fc3ea688369df70255c8"),
    "pmailext.ecf": ("PFILES/MSOFFICE/OFFICE/ADDINS/PMAILEXT.ECF",
        "2d806441c6305cbe2ceb421ae10c8401eae3032d89d1c5462161c7aee9f7e0f4"),
    "rwiz1.ecf": ("PFILES/MSOFFICE/OFFICE/ADDINS/RWIZ1.ECF",
        "3affce11aa70e34eede8d7951af21f78c7b8115b0521903fe5dd4f2042291296"),
    "scrptxtn.ecf": ("PFILES/MSOFFICE/OFFICE/ADDINS/SCRPTXTN.ECF",
        "87386e5459d548db587cd3bdac8958c640c5a2fa60ee67f9a400fcfe8598749b"),
    "activitl.ico": ("PFILES/MSOFFICE/OFFICE/FORMS/1033/ACTIVITL.ICO",
        "fdabe4d4227dc5f33ff6cf5d48d6ab5990c8dcd443e1aa22bda62feeb26c41cc"),
    "activits.ico": ("PFILES/MSOFFICE/OFFICE/FORMS/1033/ACTIVITS.ICO",
        "d6c2267dc3fd3886642e34921f8f92c4a111c7db791f2897b0fee396b3309167"),
    "activity.cfg": ("PFILES/MSOFFICE/OFFICE/FORMS/1033/ACTIVITY.CFG",
        "ae434fc8502ea4393c27ed1a75996da7c67c420cfbb9ed47e54a9efae1ea1f3f"),
    "appt.cfg": ("PFILES/MSOFFICE/OFFICE/FORMS/1033/APPT.CFG",
        "b110673a99c92f6991bd4c33091e2a109d160d5632c385c0ac11023481fdbef3"),
    "apptl.ico": ("PFILES/MSOFFICE/OFFICE/FORMS/1033/APPTL.ICO",
        "8586970cdc62efb65137c64c2b3550193f53f446ac6724309ce62ba0f4115aa2"),
    "appts.ico": ("PFILES/MSOFFICE/OFFICE/FORMS/1033/APPTS.ICO",
        "eeca724921d33ac52cdb15da5656c839c4f6cfcab536c7e4d0bdddbb1fc24e1f"),
    "cnfnot.cfg": ("PFILES/MSOFFICE/OFFICE/FORMS/1033/CNFNOT.CFG",
        "e55c5f4dd61476f1161a07d6fc30454c6646cc540715971e4b474c0ac3299ba3"),
    "cnfnot.ico": ("PFILES/MSOFFICE/OFFICE/FORMS/1033/CNFNOT.ICO",
        "4359c9430a1e06ad0782cca7553baa0a0657c999d5f9c01b94daa9213541ba58"),
    "cnfres.cfg": ("PFILES/MSOFFICE/OFFICE/FORMS/1033/CNFRES.CFG",
        "8731dcc1c5824b2f15ea2a049146269ee5f56ec554bc6650341b2968acf8b440"),
    "conflict.ico": ("PFILES/MSOFFICE/OFFICE/FORMS/1033/CONFLICT.ICO",
        "e2adc4d983c14f2c757896e060bdc95496cca4aa03ff3e3ef5195744bcf7ea6d"),
    "contact.cfg": ("PFILES/MSOFFICE/OFFICE/FORMS/1033/CONTACT.CFG",
        "b2237eefc900034e95a5d4bab9e21b90459bcb2788f6acce1ffc75db2e93db40"),
    "contactl.ico": ("PFILES/MSOFFICE/OFFICE/FORMS/1033/CONTACTL.ICO",
        "5e89277e0301e1b53307a373c5ded5ea976aa5602c66f01cb07fe72f9ab842e5"),
    "contacts.ico": ("PFILES/MSOFFICE/OFFICE/FORMS/1033/CONTACTS.ICO",
        "6fe949187a1e1ebfeb92a94080c5e2d62c50d86baa9dea9cbfde7b387147b5c0"),
    "distlist.cfg": ("PFILES/MSOFFICE/OFFICE/FORMS/1033/DISTLIST.CFG",
        "032db0c99bb26a033e3c2aa417ae3d22a3c2af6caadfabffadad1a63e4495e99"),
    "distlstl.ico": ("PFILES/MSOFFICE/OFFICE/FORMS/1033/DISTLSTL.ICO",
        "2651bebb19dafdb001cc40f367e92e6e3b4293e1c169a395a6863282d153560b"),
    "distlsts.ico": ("PFILES/MSOFFICE/OFFICE/FORMS/1033/DISTLSTS.ICO",
        "b40398a662aea7b39b02a1be268eda5bfb429951a79bf7213287b23e29095591"),
    "doc.cfg": ("PFILES/MSOFFICE/OFFICE/FORMS/1033/DOC.CFG",
        "0984a4e50e69a4963b3725452b350bad2baad432bd897425e39259304ef68a44"),
    "docl.ico": ("PFILES/MSOFFICE/OFFICE/FORMS/1033/DOCL.ICO",
        "db24ebb5e3509594d5415a4509c73d4e7b3995d98d8e79b6692c57992dea813a"),
    "docs.ico": ("PFILES/MSOFFICE/OFFICE/FORMS/1033/DOCS.ICO",
        "96b77388ba7a206cfe082b0afc80b6e610dc986d8700834a8fe4db445a1cf5fb"),
    "exitem.cfg": ("PFILES/MSOFFICE/OFFICE/FORMS/1033/EXITEM.CFG",
        "f0b32b336cb5520a71673507f780f30e43e9df5ff34cde98c43c8e3f9b79d11a"),
    "exiteml.ico": ("PFILES/MSOFFICE/OFFICE/FORMS/1033/EXITEML.ICO",
        "ec0a7791f804c7a453e995b77a0b211cb8326f657be13a44c1cc7b54342835cc"),
    "exitems.ico": ("PFILES/MSOFFICE/OFFICE/FORMS/1033/EXITEMS.ICO",
        "b4d9cb5c4896aeb7e24119c98a6cca3c5fac9fc95c1ada6eb0cdfb58392f62c7"),
    "ipm.cfg": ("PFILES/MSOFFICE/OFFICE/FORMS/1033/IPM.CFG",
        "e7cd8ebe5eadee06375eb77997a6c0646e3f39cdc21934bc5bb5306d40b20af1"),
    "ipml.ico": ("PFILES/MSOFFICE/OFFICE/FORMS/1033/IPML.ICO",
        "21f104b8af374057bbdd09db51d7012c1bc1dc44c44c72077bf7fc3ad4385fe5"),
    "ipms.ico": ("PFILES/MSOFFICE/OFFICE/FORMS/1033/IPMS.ICO",
        "f674991b0dd887ffdf182f488798d4ccad59a429773ca18f3e91a3800db59579"),
    "note.cfg": ("PFILES/MSOFFICE/OFFICE/FORMS/1033/NOTE.CFG",
        "1ccac3a1f0d5ffadae6a8e2d1f47caad07c5ad98d17e2d39874ec3aed33b9beb"),
    "notel.ico": ("PFILES/MSOFFICE/OFFICE/FORMS/1033/NOTEL.ICO",
        "386513a667970143b930471bdf3cfe24102b140da6f56e7098b30bd5d37c6a21"),
    "notes.ico": ("PFILES/MSOFFICE/OFFICE/FORMS/1033/NOTES.ICO",
        "ae5ddf0608b314a525472ffdc1bc68b8b0430585617ada9a04c3e896cb4c6b76"),
    "oofl.ico": ("PFILES/MSOFFICE/OFFICE/FORMS/1033/OOFL.ICO",
        "0ef50abc2fbb9fce963b2cf9b630bc719138f5dae1426c6632ba8c792166e551"),
    "oofs.ico": ("PFILES/MSOFFICE/OFFICE/FORMS/1033/OOFS.ICO",
        "ee394b0180569b92127409b33265e8800231f2546fc57095f8b0e2d299afc83c"),
    "ooftmpl.cfg": ("PFILES/MSOFFICE/OFFICE/FORMS/1033/OOFTMPL.CFG",
        "c1c38cf2b433d37e07847c2bb545031d236dab82e7ffbc8b4ee84ca8da546167"),
    "post.cfg": ("PFILES/MSOFFICE/OFFICE/FORMS/1033/POST.CFG",
        "646f399c56d0c63e6d99218662b09559b6b73348ea2faec7582c74aed381b859"),
    "postit.cfg": ("PFILES/MSOFFICE/OFFICE/FORMS/1033/POSTIT.CFG",
        "fbf0d0191b8597253cca76351df0faeda412274bc4dc659e107a9b83ce1ebe74"),
    "postitl.ico": ("PFILES/MSOFFICE/OFFICE/FORMS/1033/POSTITL.ICO",
        "a7a757115b59922dc575a7d05969a49b6686b3170e8f9d4e47dc940321cbf498"),
    "postits.ico": ("PFILES/MSOFFICE/OFFICE/FORMS/1033/POSTITS.ICO",
        "66828c60e97cfa225d27dcf49f07f0aab6dfeaaf2fc72d2fbe793a4b0e6215e4"),
    "postl.ico": ("PFILES/MSOFFICE/OFFICE/FORMS/1033/POSTL.ICO",
        "d307576e58cb182c783654109013bc337337178aee67dc23f5dc572ba7aec17a"),
    "posts.ico": ("PFILES/MSOFFICE/OFFICE/FORMS/1033/POSTS.ICO",
        "f576c630c5620e4e5bb1b4bcf3dd3ec418acfdf2751103eb29af98c2d306e07d"),
    "rclrpt.cfg": ("PFILES/MSOFFICE/OFFICE/FORMS/1033/RCLRPT.CFG",
        "ad4a972234cad2001ea5871e2fecf6359e46bf36092743d199b97109ab975f96"),
    "recall.cfg": ("PFILES/MSOFFICE/OFFICE/FORMS/1033/REC.CFG",
        "198689abb82deb85da62c76b82ec032b396a92af3738316e40702f7851a6a9d1"),
    "recalll.ico": ("PFILES/MSOFFICE/OFFICE/FORMS/1033/RECL.ICO",
        "c7b23721c17cffb10d5cc9398278ca916f79314b9bbf38dd6470cdda600bb927"),
    "recalls.ico": ("PFILES/MSOFFICE/OFFICE/FORMS/1033/RECS.ICO",
        "dad5b7001b63eed2770c456e8a053cfd740675298ee1084f6036d8c8c2845d93"),
    "remote.cfg": ("PFILES/MSOFFICE/OFFICE/FORMS/1033/REMOTE.CFG",
        "af24357686e22f5a18e80dc30c0334f904f286d665a83af00c2544dcd548a3f2"),
    "remotel.ico": ("PFILES/MSOFFICE/OFFICE/FORMS/1033/REMOTEL.ICO",
        "331755710f7d78b04c48949b697d8466c4db298d997f3ea55da32eebe1bd5885"),
    "remotes.ico": ("PFILES/MSOFFICE/OFFICE/FORMS/1033/REMOTES.ICO",
        "1b726d091c58c81aaebdff6dfdd9c30e78b2a4b22236531fac0bed8eae64f426"),
    "repltmpl.cfg": ("PFILES/MSOFFICE/OFFICE/FORMS/1033/REPLTMPL.CFG",
        "436fe594ce94c628cb085e55690bdf5ed429bad2347e5b9d36250905ec383a8a"),
    "report.cfg": ("PFILES/MSOFFICE/OFFICE/FORMS/1033/REPORT.CFG",
        "ff817c7284303c3ad4dbc909ecd7e4a9a329c9c2359729094ca86eebdc908f9c"),
    "reportl.ico": ("PFILES/MSOFFICE/OFFICE/FORMS/1033/REPORTL.ICO",
        "b73d1673ca00303d2f385a091786c77b3ce93c10ba081d01c61f7b4d9a403f52"),
    "reports.ico": ("PFILES/MSOFFICE/OFFICE/FORMS/1033/REPORTS.ICO",
        "e4c887505c40c088427975ef8b2a33eba1317fc2e3502dce221a8d0bf815e8de"),
    "resend.cfg": ("PFILES/MSOFFICE/OFFICE/FORMS/1033/RESEND.CFG",
        "0c6dd6d557d5e8bb6bbfcce1d8985e43703d4cbba713cb654b752495a03f10f9"),
    "resendl.ico": ("PFILES/MSOFFICE/OFFICE/FORMS/1033/RESENDL.ICO",
        "f46e890c6337df4eabf83e11dfe18aab03cf93f28cd7ba3f85f583700541c8aa"),
    "resends.ico": ("PFILES/MSOFFICE/OFFICE/FORMS/1033/RESENDS.ICO",
        "7307074bd583717498490dc2a7781499c607bede22193b4a93bf9d16a93d3eb3"),
    "scdcncll.ico": ("PFILES/MSOFFICE/OFFICE/FORMS/1033/SCDCNCLL.ICO",
        "bb13eb8d85ed3994c9e63524710c8fca682bfd6adf9d382e43b94d5e456855ae"),
    "scdcncls.ico": ("PFILES/MSOFFICE/OFFICE/FORMS/1033/SCDCNCLS.ICO",
        "0173e0de1d0b05e3548890f8c0bdb3e1fc31fba1e2cbf1d5f186c6a114e92b00"),
    "scdreql.ico": ("PFILES/MSOFFICE/OFFICE/FORMS/1033/SCDREQL.ICO",
        "eb89b422356d0e020d5386091025d73bfafc05f68feecabb50c2254d211a05b3"),
    "scdreqs.ico": ("PFILES/MSOFFICE/OFFICE/FORMS/1033/SCDREQS.ICO",
        "76cbae2690020da846f55b171d46790e44f40b3c60a436c61d883e197adf5bd0"),
    "scdresnl.ico": ("PFILES/MSOFFICE/OFFICE/FORMS/1033/SCDRESNL.ICO",
        "5562e996aac23cd64243ade5b9c58d93cb09730361b0e9cc924c8d8fe8c9d77b"),
    "scdresns.ico": ("PFILES/MSOFFICE/OFFICE/FORMS/1033/SCDRESNS.ICO",
        "50bb6770094fe9d52d3a8055f165ab016bf0b0ab7159e946d1607506875c37fd"),
    "scdrespl.ico": ("PFILES/MSOFFICE/OFFICE/FORMS/1033/SCDRESPL.ICO",
        "36c746466fe0858ef52369a54276a10c678bc9837b292516ffb45dcf9d4154ac"),
    "scdresps.ico": ("PFILES/MSOFFICE/OFFICE/FORMS/1033/SCDRESPS.ICO",
        "ffd812a2b3463dbe3fc0f0c799db7f47a2c1c8b71470330b013541aab9cf59b1"),
    "scdrestl.ico": ("PFILES/MSOFFICE/OFFICE/FORMS/1033/SCDRESTL.ICO",
        "eebbb818c32072703aa1bcd9d7726bec8a7444428930956b732df5aa4822a374"),
    "scdrests.ico": ("PFILES/MSOFFICE/OFFICE/FORMS/1033/SCDRESTS.ICO",
        "38f84cc7e94fadd1f0228f9022e6817a68b6ab146016a90bdb7bac98c7846444"),
    "schdcncl.cfg": ("PFILES/MSOFFICE/OFFICE/FORMS/1033/SCHDCNCL.CFG",
        "31ae6214d1f35b761f1ac0a3a7e7561bc752f526c53bc21b548f0d734b51c18c"),
    "schdreq.cfg": ("PFILES/MSOFFICE/OFFICE/FORMS/1033/SCHDREQ.CFG",
        "d5028dde6cbf6a2dcadd6e5effccec8a787ddbdcdf2c0567435b5a99e5087942"),
    "schdresn.cfg": ("PFILES/MSOFFICE/OFFICE/FORMS/1033/SCHDRESN.CFG",
        "98c37c5c2d21ff2aaffb4d4f62d6d40c6d5d16269135c94dd2c2042c5827811e"),
    "schdresp.cfg": ("PFILES/MSOFFICE/OFFICE/FORMS/1033/SCHDRESP.CFG",
        "85b95eb6c2124edc03a521879cb76e6179458a704cf6593c868187f46ff53a48"),
    "schdrest.cfg": ("PFILES/MSOFFICE/OFFICE/FORMS/1033/SCHDREST.CFG",
        "9e55a166c6a9f6532ecbdf096b7db98318a4de548c5ffd42e3d40527cbd5ffb6"),
    "secure.cfg": ("PFILES/MSOFFICE/OFFICE/FORMS/1033/SECURE.CFG",
        "9aaef268215abe43fabb3c8adabf077d459e4625584cd932cc60bc3b66bb9492"),
    "securl.ico": ("PFILES/MSOFFICE/OFFICE/FORMS/1033/SECURL.ICO",
        "77caefdcc8942a5275f0e3df96b042881d77dba4fcdc2355daee1940f3a27204"),
    "securs.ico": ("PFILES/MSOFFICE/OFFICE/FORMS/1033/SECURS.ICO",
        "0ea2bc015e428ba6ddcbe38fe4c981e1b29f8132c022dcc924b52780cc408dae"),
    "sign.cfg": ("PFILES/MSOFFICE/OFFICE/FORMS/1033/SIGN.CFG",
        "a4ce986137670fd9bd0de40ce5c5e017babcd46cb1b1e79ca0049fef6994a6ff"),
    "signl.ico": ("PFILES/MSOFFICE/OFFICE/FORMS/1033/SIGNL.ICO",
        "0617f73cd21a2080ecf51c7d8c0ab5447cc1851da17cdc840c99f6bd721bb512"),
    "signs.ico": ("PFILES/MSOFFICE/OFFICE/FORMS/1033/SIGNS.ICO",
        "a1fa51fbd2078f090cc52853da4cfd5a05eb3d120c23c5ba9d8ebe6c892cf375"),
    "smimee.cfg": ("PFILES/MSOFFICE/OFFICE/FORMS/1033/SMIMEE.CFG",
        "c8def9433b0080c2414f74409ac4f823978cc1c6fcccc2ff26d37762c78d702c"),
    "smimes.cfg": ("PFILES/MSOFFICE/OFFICE/FORMS/1033/SMIMES.CFG",
        "0f0660b513d0ec83ced4d5eebeee23ae19511b1fa8e6b72376e7c91da5052631"),
    "task.cfg": ("PFILES/MSOFFICE/OFFICE/FORMS/1033/TASK.CFG",
        "718cb57118987b805459e5bc0e04e98646fe30d50e4b00aefc9181b653591a69"),
    "taskacc.cfg": ("PFILES/MSOFFICE/OFFICE/FORMS/1033/TASKACC.CFG",
        "2627b0802eab57262e7623ade1e5608e1b4f3f07f896dbe28384c022f20ec6b2"),
    "taskaccl.ico": ("PFILES/MSOFFICE/OFFICE/FORMS/1033/TASKACCL.ICO",
        "41be013bd98740aa8d0cc976fca2167b4820450676d0ecd9502661091a4b7f41"),
    "taskaccs.ico": ("PFILES/MSOFFICE/OFFICE/FORMS/1033/TASKACCS.ICO",
        "7aaa9b5a08c7f192fc75d0fcd9b2bf4d76fdc17da82270b61fbe3e3db5b14623"),
    "taskdec.cfg": ("PFILES/MSOFFICE/OFFICE/FORMS/1033/TASKDEC.CFG",
        "83b8a4b23311026e6539ce99d53dd9092c9c6017aa5847dea7bed7289d504bed"),
    "taskdecl.ico": ("PFILES/MSOFFICE/OFFICE/FORMS/1033/TASKDECL.ICO",
        "307906b5af5ecb42d228d404c03fb4b995eb9a24471910e113854f134f2ded93"),
    "taskdecs.ico": ("PFILES/MSOFFICE/OFFICE/FORMS/1033/TASKDECS.ICO",
        "14127484843b8b40f8cdc8849b405608698a44f0f64eed24c5c5970458f2bf5d"),
    "taskl.ico": ("PFILES/MSOFFICE/OFFICE/FORMS/1033/TASKL.ICO",
        "b2659a926f7b3aaafd2ab0c4993c670215d91bef49b0f876cb6a3a61ee3c8a10"),
    "taskreq.cfg": ("PFILES/MSOFFICE/OFFICE/FORMS/1033/TASKREQ.CFG",
        "b7cd4c8b1600ae029031ed5e606fab546df3580b15e02df7fb87096fb601b982"),
    "taskreql.ico": ("PFILES/MSOFFICE/OFFICE/FORMS/1033/TASKREQL.ICO",
        "f66b6e7c11725f1477fc11195a999c0d159d056e9f2df9821c6addcdec8b35cb"),
    "taskreqs.ico": ("PFILES/MSOFFICE/OFFICE/FORMS/1033/TASKREQS.ICO",
        "1a59d45a55d2757cc7c7942d149e358c20e99e39dc87bfcac518ba3165978816"),
    "tasks.ico": ("PFILES/MSOFFICE/OFFICE/FORMS/1033/TASKS.ICO",
        "882cbbc6c3a2ea6820d9c2dbadae459afabdafe6bd8ee82cccd79fb46667d74b"),
    "taskupd.cfg": ("PFILES/MSOFFICE/OFFICE/FORMS/1033/TASKUPD.CFG",
        "933fb1fcd84fb2b9279423a0a3d412d766bad8a36dafc80090dcc2860e468bb3"),
    "asycfilt.dll": ("SYSTEM/ASYCFILT.DLL", "de83c9d9203050b40c098e4143ef8f577aa90016c7a64d4f2931b57a4c43e566"),
    "exsec32.dll": ("SYSTEM/EXSEC32.DLL", "29b4feb6df8f0d087b454b9d47df867b7740a460c15a586347e7d291e3b5e26b"),
    "fm20.dll": ("SYSTEM/FM20.DLL", "271514ef957e4489ff86208528c63916bda06fecb3850aed59e4e00f5ee4ad8d"),
    "fm20enu.dll": ("SYSTEM/FM20ENU.DLL", "bbb06f8a413c4d555c4025dfa3e6f85cddd2aae2e37d0e99af85649b4db95095"),
    "msls2.dll": ("SYSTEM/MSLS31.DLL", "52735a057919bdbcfdad5c50549d599f4339119bcf852df1ab8b97220dee84a4"),
    "msvcrt40.dll_0001": ("SYSTEM/MSVCRT40.DLL", "9bcd0fe2c80a07c33eda7ff67bbb2f7b70f65de6ae5f458e6a6b9411ac5d91a2"),
    "oleaut32.dll": ("SYSTEM/OLEAUT32.DLL", "baeb2f7c1b8be56738d34e1d1ddf8e0eebd3a633215dc1575e14656be38b939d"),
    "olepro32.dll": ("SYSTEM/OLEPRO32.DLL", "789c3c45eda1749bd939f4a96616e1e9ef1b7dcc62a2889f65088954c64d0938"),
    "stdole2.tlb": ("SYSTEM/STDOLE2.TLB", "6ea525bface5467c1045c3708f339a4b92a3a273f70656e061c7f7322c56d667"),
    "usp10.dll": ("SYSTEM/USP10.DLL", "474830860bc0ab845845351c8d5db40001d8307457c5ed4333054d7345123d01"),
    "fixmapi.exe": ("SYSTEMNT/FIXMAPI.EXE", "af9aa0220fe5a0294db005b85d44ec7417036478165fd41bf20177a6df340866"),
    "mapistub.dll": ("SYSTEMNT/MAPISTUB.DLL", "25e8b50f6e644a1ee8e592db8f5f9beea8ce28469436cf3939a5adf04f4a7435"),
    "agentanm.dll": ("WINDOWS/MSAGENT/AGENTANM.DLL",
        "905cb1a15eccaa9b79926ee7cfe3629a6f1c6b24bdd6cea9ccb9ebc9eaa92ff7"),
    "agentctl.dll": ("WINDOWS/MSAGENT/AGENTCTL.DLL",
        "d19b6b7c57bcee7239526339e683f62d9c2f9690947d0a446001377f0b56103a"),
    "agentdp2.dll": ("WINDOWS/MSAGENT/AGENTDP2.DLL",
        "c33beaba130f8b740dddb9980fe9012f9322ac6e94f36a6aa6086851c51b98de"),
    "agentdpv.dll": ("WINDOWS/MSAGENT/AGENTDPV.DLL",
        "394a17150b8774e507b8f368c2c248c10fce50fc43184b744e771f0e79ecafed"),
    "agentmpx.dll": ("WINDOWS/MSAGENT/AGENTMPX.DLL",
        "6550582e41fc53b8a7ccdf9ac603216937c6ff2a28e9538610adb7e67d782ab5"),
    "agentpsh.dll": ("WINDOWS/MSAGENT/AGENTPSH.DLL",
        "8414dfe399813b7426c235ba1e625bd2b5635c8140da0d0cfc947f6565fe415f"),
    "agentsr.dll": ("WINDOWS/MSAGENT/AGENTSR.DLL", "e78e74c24d468284639faf9dcfdba855f3e4f00b2f26db6b2c491fa51da8916d"),
    "agentsvr.exe": ("WINDOWS/MSAGENT/AGENTSVR.EXE",
        "e8ce546196b6878a8c34da863a6c8a7e34af18fb9b509d4d36763734efa2d175"),
    "agtctl15.tlb": ("WINDOWS/MSAGENT/AGTCTL15.TLB",
        "3f8adc1e332dd5c252bbcf92bf6079b38a74d360d94979169206db34e6a24cd2"),
    "agtintl.dll": ("WINDOWS/MSAGENT/AGTINTL.DLL", "9fc9b2467c6fff86f31bce3982dc9d2f7cfd87b7d88df3066135a8c00bf6ada7"),
    "mslwvtts.dll": ("WINDOWS/MSAGENT/MSLWVTTS.DLL",
        "ea4ca740cd60d2c88280ff8115bf354876478ef27e9e676d8b66601b4e900ba0"),
    "agt0409.dll": ("WINDOWS/MSAGENT/INTL/AGT0409.DLL",
        "6b0b57e5b27d901f4f106b236c58d0b2551b384531a8f3dad6c06ed4261424b1"),
    "jscript.dll": ("OFFICE1.CAB/jscript.dll", "6d04743ea8d59619f5b65baf27f466e3bff119300c6606be01d7d7244e133e85"),
    "mapi.dll_0001": ("OFFICE1.CAB/mapi.dll_0001", "60d67110458efabb69037e85a536a101771965be9b90683b7324c36dea3964e2"),
    "mapisrvr.exe": ("OFFICE1.CAB/mapisrvr.exe", "f9d091c63d613241a678790c10a7045039adb95f57bfedce8f911d857b292a46"),
    "mfc42.dll": ("OFFICE1.CAB/mfc42.dll", "0bd4d2b2fab316e2b6167cba5029721eb5848087645ef44f2ccb09f1108383fd"),
    "mfc42eng.dll": ("OFFICE1.CAB/mfc42eng.dll", "6921caa77cca8a573aca1057f1d39a1b9dbda068cb147633b09c47e7681c1d5b"),
    "msvcirt.dll": ("OFFICE1.CAB/msvcirt.dll", "647f7534aaaedffa93534e4cb9b24bfcf91524828ff0364d88973be58139e255"),
    "msvcp60.dll": ("OFFICE1.CAB/msvcp60.dll", "2b6b93c2d66969eb00258e2b5ad6172decebada096e3b1b077a3380c80e4a072"),
    "outlwab.dll": ("OFFICE1.CAB/outlwab.dll", "f64bc0c5a4b3f27dd45dd7db57ead8b54325478d87e1305164fed4d53aacac8b"),
    "riched20.dll": ("OFFICE1.CAB/riched20.dll", "3d0f029dded7c8d2767baab02e8b47a6bef42d3b941d4bafbd9c9c9962c10152"),
    "shfolder.dll": ("OFFICE1.CAB/shfolder.dll", "b653828dd881a64381d744c62c16e9afc540f6debfc029880a1bcc16069440a9"),
    "vbscript.dll": ("OFFICE1.CAB/vbscript.dll", "e3851609566acfb56d68f61cd468bea4caf3cb57788ec677caf87a1de3baf3ca"),
}


# Internet Explorer 5.0's MLang, the code page converter that Outlook 2000's RTFHTML.DLL makes HTML with. Outlook 2000's
# setup installs Internet Explorer from the disc's IE5/EN folder. {name: SHA-256}, cached under OL2000/IE5/. The files
# are in IENT_1.CAB, the first of a set of cabinets that IENT_S1.CAB to IENT_S4.CAB hold one each.
OUTLOOK2000_IE5_FILES = {"MLANG.DLL": "811c4d2460b0b7ff59a38f1918017c34988c2bccb43f5aff6108f08041fccac7"}


def _extract_outlook2000_ie5() -> None:
    """Every file OUTLOOK2000_IE5_FILES lists, unpacked from the disc's image, each checked against its SHA-256."""
    from . import messaging

    image = messaging.plain_image(messaging.OUTLOOK2000_ISO, "outlook2000")
    _need_cabextract()
    with tempfile.TemporaryDirectory() as tmp:
        outer = [f"IE5/EN/IENT_S{i}.CAB" for i in range(1, 5)]
        subprocess.run(["bsdtar", "-xf", image, "-C", tmp, *outer], check=True)
        for cabinet in outer:
            subprocess.run(["cabextract", "-q", "-d", tmp, os.path.join(tmp, cabinet)], check=True,
                           stderr=subprocess.DEVNULL)  # each has bytes after its end, which cabextract warns of
        for name, sha256 in OUTLOOK2000_IE5_FILES.items():
            subprocess.run(["cabextract", "-q", "-d", tmp, "-F", name, os.path.join(tmp, "IENT_1.CAB")], check=True)
            with open(os.path.join(tmp, name), "rb") as f:
                digest = hashlib.sha256(f.read()).hexdigest()
            if digest != sha256:
                raise RuntimeError(f"{name} from IENT_1.CAB in {messaging.OUTLOOK2000_ISO} has SHA-256 {digest}, "
                                   f"not {sha256}")
            target = os.path.join(CACHE_DIR, "OL2000", "IE5", name)
            os.makedirs(os.path.dirname(target), exist_ok=True)
            shutil.move(os.path.join(tmp, name), target)


def _extract_outlook2000(name: str) -> None:
    """Every file OUTLOOK2000_FILES lists, unpacked from the disc's image once, each checked against its SHA-256."""
    from . import messaging

    if not os.path.exists(messaging.OUTLOOK2000_ISO):
        raise RuntimeError(f"The Outlook 2000 CD image wasn't found at {messaging.OUTLOOK2000_ISO}: "
                           "set OUTLOOK2000_ISO")
    image = messaging.plain_image(messaging.OUTLOOK2000_ISO, "outlook2000")
    cabinet = "OFFICE1.CAB/"
    _need_cabextract()
    with tempfile.TemporaryDirectory() as tmp:
        members = sorted({m for m, _ in OUTLOOK2000_FILES.values() if not m.startswith(cabinet)})
        subprocess.run(["bsdtar", "-xf", image, "-C", tmp, cabinet[:-1], *members], check=True)
        inner = [m[len(cabinet):] for m, _ in OUTLOOK2000_FILES.values() if m.startswith(cabinet)]
        subprocess.run(["cabextract", "-q", "-d", os.path.join(tmp, "cabinet"), *[a for m in inner for a in ("-F", m)],
                        os.path.join(tmp, cabinet[:-1])], check=True)
        for cached, (member, sha256) in OUTLOOK2000_FILES.items():
            source = os.path.join(tmp, "cabinet", member[len(cabinet):]) if member.startswith(cabinet) else \
                os.path.join(tmp, member)
            with open(source, "rb") as f:
                digest = hashlib.sha256(f.read()).hexdigest()
            if digest != sha256:
                raise RuntimeError(f"{member} from {messaging.OUTLOOK2000_ISO} has SHA-256 {digest}, not {sha256}")
            target = os.path.join(CACHE_DIR, "OL2000", cached)
            os.makedirs(os.path.dirname(target), exist_ok=True)
            shutil.move(source, target)


def path(name: str = "ORGCHART.EXE") -> str:
    target = os.path.join(CACHE_DIR, name)
    if not os.path.exists(target):
        if name == "RULESWIZ.DLL":
            _extract_ruleswiz()
        elif name == "RWCOPY.EXE":
            _extract_ruleswiz("rwcopy.exe", "RWCOPY.EXE", RWCOPY_SHA256)
        elif name in OUTLOOK97_FILES or name in OUTLOOK97_FORMS:
            _extract_from_outlook97(name)
        elif name in ADCONTAC_FILES:
            _extract_adcontac(name)
        elif name in OUTLOOK98_FILES:
            _extract_outlook98(name)
        elif name.startswith("OL2000/IE5/") and name[len("OL2000/IE5/"):] in OUTLOOK2000_IE5_FILES:
            _extract_outlook2000_ie5()
        elif name.startswith("OL2000/") and name[len("OL2000/"):] in OUTLOOK2000_FILES:
            _extract_outlook2000(name)
        elif name.startswith("OL2002/"):
            from . import outlook2002_files

            outlook2002_files.extract(name[len("OL2002/"):])
        else:
            _extract()
    return target
