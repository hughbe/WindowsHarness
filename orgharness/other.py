"""Stubs for the rest: common dialogs, the registry, OLE and process exit.

None of these matter to reading or writing a chart, so they fail politely:
dialogs are cancelled, registry keys don't exist and OLE calls return
E_FAIL. A test can see what was asked for in `emu.events`.
"""

from __future__ import annotations

from .emu import EmuError
from .winapi import HANDLERS, api, const

E_FAIL = 0x80004005
ERROR_FILE_NOT_FOUND = 2


def _event(name, nargs, value):
    def fn(emu, *args):
        emu.events.append((name, args))
        return value
    HANDLERS[name] = (fn, nargs)


# common dialogs: always cancelled
for _name in ("GetOpenFileNameA", "GetSaveFileNameA", "ChooseFontA", "PrintDlgA"):
    _event(_name, 1, 0)
const("CommDlgExtendedError", 0, 0)

# registry: nothing is there, and writes are dropped
const("RegOpenKeyA", 3, ERROR_FILE_NOT_FOUND)
const("RegQueryValueA", 4, ERROR_FILE_NOT_FOUND)
const("RegCloseKey", 1, 0)
const("RegDeleteKeyA", 2, 0)
const("RegSetValueA", 5, 0)


@api("RegCreateKeyA", 3)
def RegCreateKeyA(emu, key, name, p_key):
    emu.put_u32(p_key, 0x80001000)
    return 0


# OLE: initialises, but every object it would create fails
const("OleBuildVersion", 0, 0x00170000)
const("OleInitialize", 1, 0)
const("OleUninitialize", 0, 0)
const("OleFlushClipboard", 0, 0)
const("CoRevokeClassObject", 1, 0)
const("CoDisconnectObject", 2, 0)
const("ReleaseStgMedium", 1, 0)
for _name, _nargs in (
    ("CoGetMalloc", 2),
    ("OleSetClipboard", 1),
    ("CreateDataAdviseHolder", 1),
    ("CreateOleAdviseHolder", 1),
    ("CreateFileMoniker", 2),
    ("CreateItemMoniker", 3),
    ("CreateGenericComposite", 3),
    ("GetRunningObjectTable", 2),
    ("CreateILockBytesOnHGlobal", 3),
    ("CreateStreamOnHGlobal", 3),
    ("StgCreateDocfileOnILockBytes", 4),
    ("OleSaveToStream", 2),
    ("OleRegEnumFormatEtc", 3),
    ("WriteClassStg", 2),
    ("WriteClassStm", 2),
    ("WriteFmtUserTypeStg", 3),
):
    _event(_name, _nargs, E_FAIL)

@api("CoRegisterClassObject", 5)
def CoRegisterClassObject(emu, clsid, unknown, context, flags, p_cookie):
    emu.events.append(("CoRegisterClassObject", clsid))
    emu.put_u32(p_cookie, 1)
    return 0  # S_OK: nothing will ever ask for the object


const("#17", 0, 0)  # COMCTL32 InitCommonControls


@api("MoveFileA", 2)
def MoveFileA(emu, src, dst):
    a, b = emu.cstr(src).decode("cp1252").upper(), emu.cstr(dst).decode("cp1252").upper()
    if a not in emu.files or b in emu.files:
        return 0
    emu.files[b] = emu.files.pop(a)
    return 1


@api("ExitProcess", 1)
def ExitProcess(emu, code):
    raise EmuError("exit", f"ExitProcess({code})", 0)


@api("RaiseException", 4)
def RaiseException(emu, code, flags, n, args):
    raise EmuError("exception", f"RaiseException(0x{code:08X})", 0)


@api("UnhandledExceptionFilter", 1)
def UnhandledExceptionFilter(emu, p):
    raise EmuError("exception", "unhandled exception", 0)
