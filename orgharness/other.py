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


# common dialogs: cancelled, except a font choice with a script (ui.UI.choose_font)
for _name in ("GetOpenFileNameA", "GetSaveFileNameA", "PrintDlgA"):
    _event(_name, 1, 0)


@api("ChooseFontA", 1)
def ChooseFontA(emu, p):
    """CHOOSEFONTA: lpLogFont at 12, iPointSize at 16, rgbColors at 24."""
    import struct

    emu.events.append(("ChooseFontA", (p,)))
    script = emu.state.get("dialog_scripts", {}).get("CHOOSEFONT")
    if script is None:
        return 0
    p_logfont = emu.u32(p + 12)
    current = emu.read(p_logfont, 60)
    choice = script(dict(face=current[28:].split(b"\0")[0].decode("cp1252"), height=struct.unpack_from("<i", current)[0],
                         weight=struct.unpack_from("<i", current, 16)[0], italic=current[20], underline=current[21],
                         colour=emu.u32(p + 24)))
    if not choice:
        return 0
    points = choice.get("points", 12)
    face = choice.get("face", "Arial").encode("cp1252")[:31]
    logfont = struct.pack("<5i8B", -round(points * 96 / 72), 0, 0, 0, 700 if choice.get("bold") else 400,
                          1 if choice.get("italic") else 0, 1 if choice.get("underline") else 0,
                          1 if choice.get("strikeout") else 0, 0, 3, 2, 1, 0x22) + face + bytes(32 - len(face))
    emu.write(p_logfont, logfont)
    emu.write(p + 16, struct.pack("<i", points * 10))
    if "colour" in choice:
        emu.write(p + 24, struct.pack("<I", choice["colour"]))
    return 1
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
def _fail_create(name, nargs, out):
    """An OLE call that fails: it reports E_FAIL and sets its out-pointer to NULL,
    since the program checks the pointer rather than the result."""
    def fn(emu, *args):
        emu.events.append((name, args))
        if out is not None and args[out]:
            emu.put_u32(args[out], 0)
        return E_FAIL
    HANDLERS[name] = (fn, nargs)


S_OK = 0
S_FALSE = 1
E_NOTIMPL = 0x80004001

# Interfaces whose objects the program needs, in vtable order: (method, stdcall argument
# count including this, what it returns). A method given as a number returns it.
INTERFACES = {
    "IMoniker": [
        ("QueryInterface", 3, "self"), ("AddRef", 1, 1), ("Release", 1, 1),
        ("GetClassID", 2, E_NOTIMPL), ("IsDirty", 1, S_FALSE), ("Load", 2, E_NOTIMPL),
        ("Save", 3, E_NOTIMPL), ("GetSizeMax", 2, E_NOTIMPL), ("BindToObject", 5, E_NOTIMPL),
        ("BindToStorage", 5, E_NOTIMPL), ("Reduce", 5, E_NOTIMPL), ("ComposeWith", 4, E_NOTIMPL),
        ("Enum", 3, E_NOTIMPL), ("IsEqual", 2, S_FALSE), ("Hash", 2, E_NOTIMPL), ("IsRunning", 4, S_FALSE),
        ("GetTimeOfLastChange", 4, E_NOTIMPL), ("Inverse", 2, E_NOTIMPL), ("CommonPrefixWith", 3, E_NOTIMPL),
        ("RelativePathTo", 3, E_NOTIMPL), ("GetDisplayName", 4, E_NOTIMPL), ("ParseDisplayName", 6, E_NOTIMPL),
        ("IsSystemMoniker", 2, S_FALSE),
    ],
    "IRunningObjectTable": [
        ("QueryInterface", 3, "self"), ("AddRef", 1, 1), ("Release", 1, 1),
        ("Register", 5, "cookie"), ("Revoke", 2, S_OK), ("IsRunning", 2, S_FALSE),
        ("GetObject", 3, "null"), ("NoteChangeTime", 3, S_OK), ("GetTimeOfLastChange", 3, E_NOTIMPL),
        ("EnumRunning", 2, E_NOTIMPL),
    ],
    "IMalloc": [
        ("QueryInterface", 3, "self"), ("AddRef", 1, 1), ("Release", 1, 1),
        ("Alloc", 2, "alloc"), ("Realloc", 3, "realloc"), ("Free", 2, 0), ("GetSize", 2, "size"),
        ("DidAlloc", 2, 1), ("HeapMinimize", 1, 0),
    ],
}


def _method(iface, name, nargs, result):
    def fn(emu, this, *args):
        if result == "self":
            emu.put_u32(args[1], this)
            return S_OK
        if result == "cookie":
            emu.put_u32(args[-1], 1)
            return S_OK
        if result == "null":
            emu.put_u32(args[-1], 0)
            return 0x800401E3  # MK_E_UNAVAILABLE
        if result == "alloc":
            return emu.alloc(args[0])
        if result == "realloc":
            return HANDLERS["GlobalReAlloc"][0](emu, args[0], args[1], 0) if args[0] else emu.alloc(args[1])
        if result == "size":
            return emu.heap_sizes.get(args[0], 0)
        if result == E_NOTIMPL:
            emu.events.append((f"{iface}::{name}", args))
        return result
    return fn


def make_com_objects(emu) -> None:
    """Build one static object per interface in the COM page: emu.com_objects[name] is its address."""
    import struct

    for iface, methods in INTERFACES.items():
        slots = [emu.add_stub("COM", f"{iface}::{name}", _method(iface, name, n, r), n) for name, n, r in methods]
        vtable = emu.com_top
        emu.write(vtable, struct.pack(f"<{len(slots)}I", *slots))
        obj = vtable + 4 * len(slots)
        emu.write(obj, struct.pack("<I", vtable))
        emu.com_top = obj + 4
        emu.com_objects[iface] = obj


def _create(name, nargs, out, iface):
    def fn(emu, *args):
        emu.events.append((name, args))
        emu.put_u32(args[out], emu.com_objects[iface])
        return S_OK
    HANDLERS[name] = (fn, nargs)


for _name, _nargs, _out, _iface in (
    ("CreateFileMoniker", 2, 1, "IMoniker"),
    ("CreateItemMoniker", 3, 2, "IMoniker"),
    ("CreateGenericComposite", 3, 2, "IMoniker"),
    ("GetRunningObjectTable", 2, 1, "IRunningObjectTable"),
    ("CoGetMalloc", 2, 1, "IMalloc"),
):
    _create(_name, _nargs, _out, _iface)


for _name, _nargs, _out in (
    ("CreateDataAdviseHolder", 1, 0),
    ("CreateOleAdviseHolder", 1, 0),
    ("CreateILockBytesOnHGlobal", 3, 2),
    ("CreateStreamOnHGlobal", 3, 2),
    ("StgCreateDocfileOnILockBytes", 4, 3),
    ("OleSaveToStream", 2, None),
    ("OleRegEnumFormatEtc", 3, 2),
    ("WriteClassStg", 2, None),
    ("WriteClassStm", 2, None),
    ("WriteFmtUserTypeStg", 3, None),
):
    _fail_create(_name, _nargs, _out)

@api("OleSetClipboard", 1)
def OleSetClipboard(emu, data_object):
    """The program puts an IDataObject of its own on the clipboard; keep it so a driver can ask it for data
    (ui.UI.clipboard_object_data), as a pasting application would."""
    emu.events.append(("OleSetClipboard", (data_object,)))
    emu.state["ole_clipboard"] = data_object
    return S_OK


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
