"""Stubs for the rest: common dialogs, the registry, OLE and process exit.

None of these matter to reading or writing a chart, so they fail politely:
dialogs are cancelled, registry keys don't exist and OLE calls return
E_FAIL. A test can see what was asked for in `emu.events`.
"""

from __future__ import annotations

from .emu import EmuError
import struct

from .winapi import HANDLERS, api, const

E_FAIL = 0x80004005
ERROR_FILE_NOT_FOUND = 2


def _event(name, nargs, value):
    def fn(emu, *args):
        emu.events.append((name, args))
        return value
    HANDLERS[name] = (fn, nargs)


# common dialogs: cancelled, except a font choice with a script (ui.UI.choose_font) and file dialogs
# given a path to answer with (emu.state["file_dialog_paths"], used in order)
_event("PrintDlgA", 1, 0)


def _file_dialog(name):
    def fn(emu, p):
        """OPENFILENAMEA: lpstrFile at 0x1C, nMaxFile at 0x20, nFileOffset and nFileExtension at 0x38."""
        import struct

        emu.events.append((name, (p,)))
        paths = emu.state.get("file_dialog_paths") or []
        if not paths:
            return 0
        path = paths.pop(0).encode("cp1252")
        buf, size = emu.u32(p + 0x1C), emu.u32(p + 0x20)
        if len(path) + 1 > size:
            return 0
        emu.write(buf, path + b"\0")
        name_at = path.rfind(b"\\") + 1
        dot = path.rfind(b".")
        emu.write(p + 0x38, struct.pack("<HH", name_at, dot + 1 if dot >= name_at else len(path)))
        return 1

    HANDLERS[name] = (fn, 1)


_file_dialog("GetOpenFileNameA")
_file_dialog("GetSaveFileNameA")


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
# The registry is empty unless a test fills emu.state["registry"]: {(root key, subkey path): {value name:
# (type, bytes)}}, with the path compared ignoring case. Opening such a key gives a handle to it.
REG_HANDLE_BASE = 0x80002000


def _registry(emu) -> dict:
    return emu.state.setdefault("registry", {})


def _reg_key(emu, handle):
    return emu.state.get("registry_handles", {}).get(handle)


@api("RegOpenKeyExA", 5)
def RegOpenKeyExA(emu, root, p_subkey, options, access, p_out):
    path = emu.cstr(p_subkey).decode("cp1252").lower() if p_subkey else ""
    key = next((k for k in _registry(emu) if k[0] == root and k[1].lower() == path), None)
    if key is None:
        return ERROR_FILE_NOT_FOUND
    handles = emu.state.setdefault("registry_handles", {})
    handle = REG_HANDLE_BASE + 4 * (len(handles) + 1)
    handles[handle] = key
    emu.put_u32(p_out, handle)
    return 0


@api("RegQueryInfoKeyA", 12)
def RegQueryInfoKeyA(emu, key, p_class, p_class_size, reserved, p_subkeys, p_max_subkey, p_max_class, p_values,
                     p_max_name, p_max_value, p_security, p_time):
    k = _reg_key(emu, key)
    if k is None:
        return ERROR_FILE_NOT_FOUND
    values = _registry(emu)[k]
    for p, v in ((p_subkeys, 0), (p_max_subkey, 0), (p_max_class, 0), (p_values, len(values)),
                 (p_max_name, max((len(n) for n in values), default=0)),
                 (p_max_value, max((len(d) for _, d in values.values()), default=0)), (p_security, 0)):
        if p:
            emu.put_u32(p, v)
    if p_class_size:
        emu.put_u32(p_class_size, 0)
    return 0


@api("RegEnumValueA", 8)
def RegEnumValueA(emu, key, index, p_name, p_name_size, reserved, p_type, p_data, p_data_size):
    k = _reg_key(emu, key)
    if k is None:
        return ERROR_FILE_NOT_FOUND
    items = list(_registry(emu)[k].items())
    if index >= len(items):
        return 259  # ERROR_NO_MORE_ITEMS
    name, (kind, data) = items[index]
    raw = name.encode("cp1252")
    if len(raw) + 1 > emu.u32(p_name_size):
        return 234  # ERROR_MORE_DATA
    emu.write(p_name, raw + b"\0")
    emu.put_u32(p_name_size, len(raw))
    if p_type:
        emu.put_u32(p_type, kind)
    if p_data_size:
        if p_data and len(data) > emu.u32(p_data_size):
            return 234
        if p_data:
            emu.write(p_data, data)
        emu.put_u32(p_data_size, len(data))
    return 0


@api("RegQueryValueExA", 6)
def RegQueryValueExA(emu, key, p_name, reserved, p_type, p_data, p_data_size):
    k = _reg_key(emu, key)
    name = emu.cstr(p_name).decode("cp1252") if p_name else ""
    found = _registry(emu).get(k, {}).get(name) if k is not None else None
    if found is None:
        return ERROR_FILE_NOT_FOUND
    kind, data = found
    if p_type:
        emu.put_u32(p_type, kind)
    if p_data_size:
        if p_data and len(data) > emu.u32(p_data_size):
            emu.put_u32(p_data_size, len(data))
            return 234
        if p_data:
            emu.write(p_data, data)
        emu.put_u32(p_data_size, len(data))
    return 0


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


@api("CoCreateGuid", 1)
def CoCreateGuid(emu, p_guid):
    """Deterministic GUIDs, so runs repeat: {00000001-0000-4000-8000-484152484E53} and so on ("HARNES")."""
    n = emu.state.get("guids", 0) + 1
    emu.state["guids"] = n
    emu.write(p_guid, struct.pack("<IHH8s", n, 0, 0x4000, bytes.fromhex("8000484152484e53")))
    return 0


const("COMCTL32#17", 0, 0)  # InitCommonControls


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


@api("UnhandledExceptionFilter", 1)
def UnhandledExceptionFilter(emu, p):
    raise EmuError("exception", "unhandled exception", 0)


REGDB_E_CLASSNOTREG = 0x80040154


# Outlook.Application's CLSID in Outlook 97, {0006F033-0000-0000-C000-000000000046} (outlook.srg on the Office 97 CD).
CLSID_OUTLOOK_APPLICATION = bytes.fromhex("33f006000000000000c0000000000046")


@api("CLSIDFromProgID", 2)
def CLSIDFromProgID(emu, progid, p_clsid):
    """No COM classes are registered, except Outlook's object model (Outlook.Application) when
    emu.state["outlook_application"] is set (mapi.Automation)."""
    from .winapi import lstrlenW

    name = emu.read(progid, 2 * lstrlenW(emu, progid)).decode("utf-16-le")
    emu.events.append(("CLSIDFromProgID", name))
    if name == "Outlook.Application" and emu.state.get("outlook_application") is not None:
        emu.write(p_clsid, CLSID_OUTLOOK_APPLICATION)
        return S_OK
    return REGDB_E_CLASSNOTREG


@api("CoCreateInstance", 5)
def CoCreateInstance(emu, p_clsid, outer, context, p_iid, p_out):
    """Fails with E_FAIL and a NULL object, except for Outlook.Application when emu.state["outlook_application"]
    is set: then an Automation object named "Application"."""
    from .mapi import Automation

    emu.events.append(("CoCreateInstance", (p_clsid, outer, context, p_iid, p_out)))
    if emu.read(p_clsid, 16) == CLSID_OUTLOOK_APPLICATION and emu.state.get("outlook_application") is not None:
        emu.put_u32(p_out, Automation(emu, "Application").address)
        return S_OK
    if p_out:
        emu.put_u32(p_out, 0)
    return E_FAIL



# ----- OLE Automation (OLEAUT32): BSTRs, variants and dates -----------------------------------------------
# A BSTR is a pointer to UTF-16 text, with its length in bytes in the 4 bytes before it and a NUL after it.


def alloc_bstr(emu, text: str) -> int:
    data = text.encode("utf-16-le")
    block = emu.alloc(4 + len(data) + 2)
    emu.write(block, struct.pack("<I", len(data)) + data + b"\0\0")
    return block + 4


def read_bstr(emu, bstr: int) -> str:
    if not bstr:
        return ""
    return emu.read(bstr, emu.u32(bstr - 4)).decode("utf-16-le", "replace")


@api("SysAllocString", 1)
def SysAllocString(emu, p):
    from .winapi import lstrlenW

    return alloc_bstr(emu, emu.read(p, 2 * lstrlenW(emu, p)).decode("utf-16-le")) if p else 0


@api("SysAllocStringLen", 2)
def SysAllocStringLen(emu, p, n):
    return alloc_bstr(emu, emu.read(p, 2 * n).decode("utf-16-le") if p else "\0" * n)


@api("SysAllocStringByteLen", 2)
def SysAllocStringByteLen(emu, p, n):
    data = emu.read(p, n) if p else bytes(n)
    block = emu.alloc(4 + n + 2)
    emu.write(block, struct.pack("<I", n) + data + b"\0\0")
    return block + 4


const("SysFreeString", 1, 0)


@api("SysStringLen", 1)
def SysStringLen(emu, bstr):
    return emu.u32(bstr - 4) // 2 if bstr else 0


VT_EMPTY, VT_I4, VT_R8, VT_DATE, VT_BSTR = 0, 3, 5, 7, 8


@api("VariantInit", 1)
def VariantInit(emu, p):
    emu.write(p, bytes(16))
    return 0


@api("VariantClear", 1)
def VariantClear(emu, p):
    emu.write(p, bytes(16))
    return 0


@api("VariantCopy", 2)
def VariantCopy(emu, dst, src):
    data = emu.read(src, 16)
    if struct.unpack_from("<H", data)[0] == VT_BSTR:
        copy = alloc_bstr(emu, read_bstr(emu, struct.unpack_from("<I", data, 8)[0]))
        data = data[:8] + struct.pack("<I", copy) + data[12:]
    emu.write(dst, data)
    return 0


def format_ole_date(value: float) -> str:
    """An OLE date as US English Windows writes it: M/d/yy, then h:mm:ss AM or PM when there is a time."""
    import datetime
    import math

    days = math.trunc(value)  # before 1899-12-30 the fraction still counts forward from midnight
    seconds = round(abs(value - days) * 86400)
    when = datetime.datetime(1899, 12, 30) + datetime.timedelta(days=days, seconds=seconds)
    text = f"{when.month}/{when.day}/{when.year % 100:02d}"
    if seconds:
        hour = when.hour % 12 or 12
        text += f" {hour}:{when.minute:02d}:{when.second:02d} {'AM' if when.hour < 12 else 'PM'}"
    return text


@api("VarBstrFromDate", 5)
def VarBstrFromDate(emu, low, high, lcid, flags, p_out):
    value = struct.unpack("<d", struct.pack("<II", low, high))[0]
    emu.put_u32(p_out, alloc_bstr(emu, format_ole_date(value)))
    return 0


DISP_E_TYPEMISMATCH = 0x80020005


def parse_ole_date(text: str):
    """US English text as Windows reads a date: M/d/yy or M/d/yyyy, with an optional h:mm[:ss] [AM|PM].
    A two-digit year from 00 to 29 is 20xx and from 30 to 99 is 19xx. Returns the OLE date, or None."""
    import datetime
    import re

    m = re.fullmatch(r"\s*(\d{1,2})/(\d{1,2})/(\d{1,4})(?:\s+(\d{1,2}):(\d{2})(?::(\d{2}))?\s*([AaPp][Mm])?)?\s*", text)
    if not m:
        return None
    month, day, year = int(m[1]), int(m[2]), int(m[3])
    if len(m[3]) <= 2:
        year += 2000 if year < 30 else 1900
    hour, minute, second = int(m[4] or 0), int(m[5] or 0), int(m[6] or 0)
    if m[7]:
        if not 1 <= hour <= 12:
            return None
        hour = hour % 12 + (12 if m[7].upper() == "PM" else 0)
    try:
        when = datetime.datetime(year, month, day, hour, minute, second)
    except ValueError:
        return None
    delta = when - datetime.datetime(1899, 12, 30)
    return delta.days + delta.seconds / 86400


@api("VarDateFromStr", 4)
def VarDateFromStr(emu, p_text, lcid, flags, p_out):
    text = b""
    while True:
        unit = emu.read(p_text + len(text), 2)
        if unit == b"\0\0":
            break
        text += unit
    value = parse_ole_date(text.decode("utf-16-le", "replace"))
    if value is None:
        return DISP_E_TYPEMISMATCH
    emu.write(p_out, struct.pack("<d", value))
    return 0


@api("VariantChangeType", 4)
def VariantChangeType(emu, dst, src, flags, vt):
    data = emu.read(src, 16)
    kind = struct.unpack_from("<H", data)[0]
    if kind == vt:
        return VariantCopy(emu, dst, src)
    if vt == VT_BSTR and kind == VT_DATE:
        text = format_ole_date(struct.unpack_from("<d", data, 8)[0])
    elif vt == VT_BSTR and kind == VT_I4:
        text = str(struct.unpack_from("<i", data, 8)[0])
    else:
        emu.events.append(("VariantChangeType", kind, vt))
        return 0x80020005  # DISP_E_TYPEMISMATCH
    emu.write(dst, struct.pack("<HHHHI", VT_BSTR, 0, 0, 0, alloc_bstr(emu, text)) + bytes(4))
    return 0
