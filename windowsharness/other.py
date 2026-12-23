"""Stubs for the rest: common dialogs, the registry, OLE and process exit.

None of these matter to reading or writing a chart, so they fail politely:
dialogs are cancelled, registry keys don't exist and OLE calls return
E_FAIL. A test can see what was asked for in `emu.events`.
"""

from __future__ import annotations

from .emu import EmuError
import struct
from typing import Optional

from .win64 import api64
from .winapi import HANDLERS, api, const

E_FAIL = 0x80004005
ERROR_FILE_NOT_FOUND = 2


def _event(name, nargs, value):
    def fn(emu, *args):
        emu.events.append((name, args))
        return value
    HANDLERS[name] = (fn, nargs)


# common dialogs: Open and Save As are COMDLG32's (comdlg32.py); the rest are cancelled, except a font choice with a
# script (ui.UI.choose_font)
_event("PrintDlgA", 1, 0)
from . import comdlg32  # noqa: E402,F401  (registers GetOpenFileNameA, GetSaveFileNameA, CommDlgExtendedError)


@api("GetFileTitleA", 3)
def GetFileTitleA(emu, p_file, buf, size):
    """The file's name without its folders, its extension kept, as Wine's GetFileTitleW (dlls/comdlg32/filedlg.c):
    0 when it fits in `buf`, else the size it needs with its NUL; -1 for no name or buffer, an empty name, a name
    with *, [ or ], or one that ends in \\, / or : (a folder or a drive)."""
    if not p_file or not buf:
        return 0xFFFFFFFF
    path = emu.cstr(p_file)
    if not path or any(c in path for c in b"*[]") or path[-1:] in (b"\\", b"/", b":"):
        return 0xFFFFFFFF
    title = path[max(path.rfind(b"\\"), path.rfind(b"/"), path.rfind(b":")) + 1:]
    if len(title) + 1 > size:
        return len(title) + 1
    emu.write(buf, title + b"\0")
    return 0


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
    # What the script doesn't name stays as the dialog opened with it.
    points = choice.get("points", struct.unpack_from("<i", emu.read(p + 16, 4))[0] // 10 or 12)
    face = choice.get("face", current[28:].split(b"\0")[0].decode("cp1252") or "Arial").encode("cp1252")[:31]
    bold = choice["bold"] if "bold" in choice else struct.unpack_from("<i", current, 16)[0] > 400
    italic = choice["italic"] if "italic" in choice else current[20] != 0
    underline = choice["underline"] if "underline" in choice else current[21] != 0
    strikeout = choice["strikeout"] if "strikeout" in choice else current[22] != 0
    logfont = struct.pack("<5i8B", -round(points * 96 / 72), 0, 0, 0, 700 if bold else 400, 1 if italic else 0,
                          1 if underline else 0, 1 if strikeout else 0, 0, 3, 2, 1, 0x22) + face + bytes(32 - len(face))
    emu.write(p_logfont, logfont)
    emu.write(p + 16, struct.pack("<i", points * 10))
    # A program passes CF_NOFACESEL, CF_NOSTYLESEL or CF_NOSIZESEL when its selection has no single face, style or
    # size, and on return reads a flag still set as "the user left this alone" (Microsoft Organization Chart 2.0's
    # 0x4DF081 keeps the selection's styles then). Windows' dialog clears each flag whose box the user picks in; Wine's
    # doesn't model them. The script picks in a box when it names that part of the font.
    flags = emu.u32(p + 20)
    if "face" in choice:
        flags &= ~0x80000
    if "points" in choice:
        flags &= ~0x200000
    if "bold" in choice or "italic" in choice:
        flags &= ~0x100000
    emu.put_u32(p + 20, flags)
    if "colour" in choice:
        emu.write(p + 24, struct.pack("<I", choice["colour"]))
    return 1

# OLE: initialises, but every object it would create fails
const("OleBuildVersion", 0, 0x00170000)
const("OleUninitialize", 0, 0)
const("OleFlushClipboard", 0, 0)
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
E_NOINTERFACE = 0x80004002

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
        ("Alloc", 2, "alloc"), ("Realloc", 3, "realloc"), ("Free", 2, "free"), ("GetSize", 2, "size"),
        ("DidAlloc", 2, 1), ("HeapMinimize", 1, 0),
    ],
    # CoGetObjectContext's object: the apartment COM was initialized in, and the thread's logical ID.
    "IComThreadingInfo": [
        ("QueryInterface", 3, "self"), ("AddRef", 1, 1), ("Release", 1, 1),
        ("GetCurrentApartmentType", 2, "apartment"), ("GetCurrentThreadType", 2, "thread type"),
        ("GetCurrentLogicalThreadId", 2, "logical id"), ("SetCurrentLogicalThreadId", 2, "set logical id"),
    ],
}
APTTYPE_STA, APTTYPE_MTA = 0, 1
THDTYPE_BLOCKMESSAGES, THDTYPE_PROCESSMESSAGES = 0, 1
COINIT_APARTMENTTHREADED = 2
CO_E_NOTINITIALIZED = 0x800401F0


def _method(iface, name, nargs, result):
    def fn(emu, this, *args):
        if result == "self":
            emu.put_ptr(args[1], this)
            return S_OK
        if result == "cookie":
            emu.put_u32(args[-1], 1)
            return S_OK
        if result == "null":
            emu.put_u32(args[-1], 0)
            return 0x800401E3  # MK_E_UNAVAILABLE
        if result == "alloc":
            return emu.alloc_new(args[0])
        if result == "realloc":
            return HANDLERS["GlobalReAlloc"][0](emu, args[0], args[1], 0) if args[0] else emu.alloc_new(args[1])
        if result == "size":
            return emu.heap_sizes.get(args[0], 0)
        if result == "free":
            emu.free(args[0])
            return 0
        if result in ("apartment", "thread type"):
            sta = emu.state.get("com_apartment", APTTYPE_STA) == APTTYPE_STA
            value = (APTTYPE_STA if sta else APTTYPE_MTA) if result == "apartment" else \
                (THDTYPE_PROCESSMESSAGES if sta else THDTYPE_BLOCKMESSAGES)
            emu.put_u32(args[0], value)
            return S_OK
        if result == "logical id":
            emu.write(args[0], emu.state.get("logical_thread_id", bytes(16)))
            return S_OK
        if result == "set logical id":
            emu.state["logical_thread_id"] = bytes(emu.read(args[0], 16))
            return S_OK
        if result == E_NOTIMPL:
            emu.events.append((f"{iface}::{name}", args))
        return result
    return fn


def make_com_objects(emu) -> None:
    """Build one static object per interface in the COM page: emu.com_objects[name] is its address."""
    for iface, methods in INTERFACES.items():
        slots = [emu.add_stub("COM", f"{iface}::{name}", _method(iface, name, n, r), n) for name, n, r in methods]
        vtable = emu.com_top
        emu.write(vtable, emu.arch.pack(*slots))
        obj = vtable + emu.pointer_size * len(slots)
        emu.put_ptr(obj, vtable)
        emu.com_top = obj + emu.pointer_size
        emu.com_objects[iface] = obj


def _create(name, nargs, out, iface):
    def fn(emu, *args):
        emu.events.append((name, args))
        emu.put_ptr(args[out], emu.com_objects[iface])
        return S_OK
    HANDLERS[name] = (fn, nargs)


for _name, _nargs, _out, _iface in (
    ("CreateFileMoniker", 2, 1, "IMoniker"),
    ("CreateItemMoniker", 3, 2, "IMoniker"),
    ("CreateGenericComposite", 3, 2, "IMoniker"),
    ("CoGetMalloc", 2, 1, "IMalloc"),
):
    _create(_name, _nargs, _out, _iface)


for _name, _nargs, _out in (
    ("CreateDataAdviseHolder", 1, 0),
    ("CreateOleAdviseHolder", 1, 0),
    ("OleSaveToStream", 2, None),
    ("OleRegEnumFormatEtc", 3, 2),
):
    _fail_create(_name, _nargs, _out)

@api("OleSetClipboard", 1)
def OleSetClipboard(emu, data_object):
    """The program puts an IDataObject of its own on the clipboard (or NULL to take it off). As OLE does, the Windows
    clipboard is emptied and offers each format the object gives, rendered by its GetData when asked for; and the
    object is kept so a driver can ask it for data (ui.UI.clipboard_object_data), as a pasting application would."""
    from .mapi import call_method
    from .ole32 import offer_clipboard_formats

    emu.events.append(("OleSetClipboard", (data_object,)))
    old = emu.state.get("ole_clipboard")
    if data_object:
        call_method(emu, data_object, "IUnknown", "AddRef")
    emu.state["ole_clipboard"] = data_object
    if old:
        call_method(emu, old, "IUnknown", "Release")
    offer_clipboard_formats(emu, data_object)
    return S_OK


@api("CoRegisterClassObject", 5)
def CoRegisterClassObject(emu, p_clsid, unknown, context, flags, p_cookie):
    """The registration is the machine's (com.py): CoGetClassObject and CoCreateInstance in any process find it."""
    from . import com

    emu.put_u32(p_cookie, com.register(emu, emu.read(p_clsid, 16), unknown, context, flags))
    return S_OK


@api("CoSuspendClassObjects", 0)
def CoSuspendClassObjects(emu):
    from . import com

    return com.suspend(emu, True)


@api("CoResumeClassObjects", 0)
def CoResumeClassObjects(emu):
    from . import com

    return com.suspend(emu, False)


@api("CoAddRefServerProcess", 0)
def CoAddRefServerProcess(emu):
    from . import com

    return com.server_process_reference(emu, 1)


@api("CoReleaseServerProcess", 0)
def CoReleaseServerProcess(emu):
    from . import com

    return com.server_process_reference(emu, -1)


@api("CoRevokeClassObject", 1)
def CoRevokeClassObject(emu, cookie):
    from . import com

    return com.revoke(emu, cookie)


@api("CoCreateGuid", 1)
def CoCreateGuid(emu, p_guid):
    """Deterministic GUIDs, so runs repeat: {00000001-0000-4000-8000-484152484E53} and so on ("HARNES")."""
    n = emu.state.get("guids", 0) + 1
    emu.state["guids"] = n
    emu.write(p_guid, struct.pack("<IHH8s", n, 0, 0x4000, bytes.fromhex("8000484152484e53")))
    return 0


@api("UuidCreate", 1)
def UuidCreate(emu, p_uuid):
    """RPCRT4's UuidCreate: the same GUIDs as CoCreateGuid, which on Windows calls it. RPC_S_OK."""
    return CoCreateGuid(emu, p_uuid)


@api("ExitProcess", 1)
def ExitProcess(emu, code):
    emu.exit_code = code
    raise EmuError("exit", f"ExitProcess({code})", 0)


@api("SetUnhandledExceptionFilter", 1)
def SetUnhandledExceptionFilter(emu, filter_):
    """The program's top-level exception filter, which UnhandledExceptionFilter calls first. Returns the one before."""
    previous = emu.state.get("top_level_filter", 0)
    emu.state["top_level_filter"] = filter_
    return previous


@api("IsDebuggerPresent", 0)
def IsDebuggerPresent(emu):
    """No debugger is attached. Visual C++ 8's stack buffer check asks before it reports an overrun to
    UnhandledExceptionFilter and ends the process with STATUS_STACK_BUFFER_OVERRUN."""
    return 0


# The process's secret for EncodePointer, which Windows makes at random when the process starts. The harness's
# processes are the same each run, so it is fixed.
POINTER_COOKIE = 0x5A3C96E1


@api("EncodePointer", 1)
def EncodePointer(emu, pointer):
    """Windows XP Service Pack 2's pointer encoding, which the Visual C++ 2008 run-time library uses for the function
    pointers it keeps: the pointer XORed with the process's cookie, then rotated right by the cookie's low 5 bits."""
    value, shift = (pointer ^ POINTER_COOKIE) & 0xFFFFFFFF, POINTER_COOKIE & 0x1F
    return ((value >> shift) | (value << (32 - shift))) & 0xFFFFFFFF


@api("DecodePointer", 1)
def DecodePointer(emu, pointer):
    shift = POINTER_COOKIE & 0x1F
    value = ((pointer << shift) | (pointer >> (32 - shift))) & 0xFFFFFFFF
    return value ^ POINTER_COOKIE


@api("IsWow64Process", 2)
def IsWow64Process(emu, process, p_wow64):
    """The machine is 32-bit Windows, so no process runs under WOW64."""
    emu.put_u32(p_wow64, 0)
    return 1


@api("GetProcessAffinityMask", 3)
def GetProcessAffinityMask(emu, process, p_process_mask, p_system_mask):
    """The machine has one processor, which the process may run on."""
    emu.put_ptr(p_process_mask, 1)
    emu.put_ptr(p_system_mask, 1)
    return 1


@api("GetSystemPowerStatus", 1)
def GetSystemPowerStatus(emu, p_status):
    """A desktop machine on mains power with no battery: ACLineStatus 1, BatteryFlag 128 (no system battery),
    BatteryLifePercent 255 and both battery times -1 (unknown)."""
    emu.write(p_status, struct.pack("<BBBBii", 1, 128, 255, 0, -1, -1))
    return 1


# Windows XP's interlocked singly linked lists. On x86 an SLIST_HEADER is 8 bytes: the first entry, then the depth
# and a sequence number, 16 bits each. Each entry starts with the next entry's address. The harness runs one thread
# at a time, so each operation is atomic.
def _slist(emu, head):
    if emu.arch.bits == 64:
        # 16 bytes: the depth and a 48-bit sequence number, then the first entry, whose low four bits are reserved.
        state, first = struct.unpack("<2Q", bytes(emu.uc.mem_read(head, 16)))
        return first & ~0xF, state & 0xFFFF, state >> 16
    first, depth, sequence = struct.unpack("<IHH", bytes(emu.uc.mem_read(head, 8)))
    return first, depth, sequence


def _set_slist(emu, head, first, depth, sequence):
    if emu.arch.bits == 64:
        emu.write(head, struct.pack("<2Q", depth & 0xFFFF | (sequence & 0xFFFFFFFFFFFF) << 16, first))
    else:
        emu.write(head, struct.pack("<IHH", first, depth & 0xFFFF, sequence & 0xFFFF))


@api("InitializeSListHead", 1)
def InitializeSListHead(emu, head):
    _set_slist(emu, head, 0, 0, 0)
    return 0


@api("InterlockedPushEntrySList", 2)
def InterlockedPushEntrySList(emu, head, entry):
    """Puts `entry` first and gives the entry that was first."""
    first, depth, sequence = _slist(emu, head)
    emu.put_ptr(entry, first)
    _set_slist(emu, head, entry, depth + 1, sequence + 1)
    return first


@api("InterlockedPopEntrySList", 1)
def InterlockedPopEntrySList(emu, head):
    """Takes the first entry off the list, or gives NULL when it is empty."""
    first, depth, sequence = _slist(emu, head)
    if first:
        _set_slist(emu, head, emu.ptr(first), depth - 1, sequence + 1)
    return first


@api("InterlockedFlushSList", 1)
def InterlockedFlushSList(emu, head):
    """Empties the list and gives its first entry, from which the rest are linked."""
    first, _, sequence = _slist(emu, head)
    _set_slist(emu, head, 0, 0, sequence)
    return first


@api("QueryDepthSList", 1)
def QueryDepthSList(emu, head):
    return _slist(emu, head)[1]


EXCEPTION_EXECUTE_HANDLER, EXCEPTION_CONTINUE_SEARCH = 1, 0
SEM_NOGPFAULTERRORBOX = 0x2


@api("UnhandledExceptionFilter", 1)
def UnhandledExceptionFilter(emu, pointers):
    """What a start-up code's last exception handler asks Windows: the program's top-level filter decides if it
    set one; otherwise, with no debugger, Windows reports the error to the user, unless the process's error mode
    has SEM_NOGPFAULTERRORBOX, and says to run the handler (which ends the process with the exception code).
    Recorded as ("UnhandledExceptionFilter", code, address), then ("ApplicationErrorBox", code, address) when
    Windows reports it."""
    record = emu.u32(pointers)
    code, address = emu.u32(record), emu.u32(record + 12)
    emu.events.append(("UnhandledExceptionFilter", code, address))
    top = emu.state.get("top_level_filter", 0)
    if top:
        verdict = emu.call(top, pointers)
        if verdict != EXCEPTION_CONTINUE_SEARCH:
            return verdict
    if not emu.state.get("error_mode", 0) & SEM_NOGPFAULTERRORBOX:
        emu.events.append(("ApplicationErrorBox", code, address))
    return EXCEPTION_EXECUTE_HANDLER


REGDB_E_CLASSNOTREG = 0x80040154


# Outlook.Application's CLSID in Outlook 97, {0006F033-0000-0000-C000-000000000046} (outlook.srg on the Office 97 CD).
CLSID_OUTLOOK_APPLICATION = bytes.fromhex("33f006000000000000c0000000000046")


@api("CLSIDFromProgID", 2)
def CLSIDFromProgID(emu, progid, p_clsid):
    """The class HKEY_CLASSES_ROOT\\<ProgID>\\CLSID names; Outlook.Application is the stand-in object model's when
    emu.state["outlook_application"] is set (mapi.Automation)."""
    from . import com
    from .winapi import lstrlenW

    name = emu.read(progid, 2 * lstrlenW(emu, progid)).decode("utf-16-le")
    emu.events.append(("CLSIDFromProgID", name))
    if name == "Outlook.Application" and emu.state.get("outlook_application") is not None:
        emu.write(p_clsid, CLSID_OUTLOOK_APPLICATION)
        return S_OK
    clsid = com.clsid_from_progid(emu, name)
    if clsid is None:
        return 0x800401F3  # CO_E_CLASSSTRING: no such ProgID
    emu.write(p_clsid, clsid)
    return S_OK


@api("CoCreateInstance", 5)
def CoCreateInstance(emu, p_clsid, outer, context, p_iid, p_out):
    """Outlook.Application is the stand-in Automation object ("Application") when emu.state["outlook_application"]
    is set. Otherwise a class some process has registered, or whose in-process server the run may load, or whose
    local server it may start (com.py). A class none of those gives fails with E_FAIL and a NULL object."""
    from . import com
    from .mapi import Automation

    emu.events.append(("CoCreateInstance", (p_clsid, outer, context, p_iid, p_out)))
    clsid = emu.read(p_clsid, 16)
    if clsid == CLSID_OUTLOOK_APPLICATION and emu.state.get("outlook_application") is not None:
        emu.put_ptr(p_out, Automation(emu, "Application").address)
        return S_OK
    hr, obj = com.create_instance(emu, clsid, outer, context, emu.read(p_iid, 16))
    if p_out:
        emu.put_u32(p_out, obj)
    if hr == com.REGDB_E_CLASSNOTREG:
        return E_FAIL
    return hr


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


@api("SysStringByteLen", 1)
def SysStringByteLen(emu, bstr):
    return emu.u32(bstr - 4) if bstr else 0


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


def _round_half_even(text: str) -> int:
    from decimal import Decimal, ROUND_HALF_EVEN
    return int(Decimal(text).quantize(Decimal(1), rounding=ROUND_HALF_EVEN))


_FROM_TEXT = {  # VT_I2, VT_I4, VT_R4, VT_R8, VT_CY: whole numbers are rounded half to even
    2: lambda t: struct.pack("<h", _round_half_even(t)),
    3: lambda t: struct.pack("<i", _round_half_even(t)),
    4: lambda t: struct.pack("<f", float(t)),
    5: lambda t: struct.pack("<d", float(t)),
    6: lambda t: struct.pack("<q", _round_half_even(str(__import__("decimal").Decimal(t) * 10000))),
}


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
    elif vt == VT_BSTR and kind == 2:  # VT_I2
        text = str(struct.unpack_from("<h", data, 8)[0])
    elif vt == VT_BSTR and kind in (4, 5):  # VT_R4 with 7 significant digits, VT_R8 with 15
        value = struct.unpack_from("<f" if kind == 4 else "<d", data, 8)[0]
        text = format(value, ".7G" if kind == 4 else ".15G")
    elif vt == VT_BSTR and kind == 6:  # VT_CY: up to four decimals, with no trailing zeros
        from decimal import Decimal
        text = format(Decimal(struct.unpack_from("<q", data, 8)[0]) / 10000, "f")
        text = text.rstrip("0").rstrip(".") if "." in text else text
    elif kind == VT_BSTR and vt in _FROM_TEXT:
        # Text to a number, as OLE Automation reads it in English (United States): a "," groups digits
        text = read_bstr(emu, struct.unpack_from("<I", data, 8)[0]).strip().replace(",", "")
        try:
            value = _FROM_TEXT[vt](text)
        except (ValueError, ArithmeticError, struct.error):
            return 0x80020005  # DISP_E_TYPEMISMATCH
        emu.write(dst, struct.pack("<HHHH", vt, 0, 0, 0) + value.ljust(8, b"\0"))
        return 0
    else:
        emu.events.append(("VariantChangeType", kind, vt))
        return 0x80020005  # DISP_E_TYPEMISMATCH
    emu.write(dst, struct.pack("<HHHHI", VT_BSTR, 0, 0, 0, alloc_bstr(emu, text)) + bytes(4))
    return 0


# ----- for WMSUI32.DLL (the Exchange client's user interface) ------------------------------------------------
@api("DisableThreadLibraryCalls", 1)
def DisableThreadLibraryCalls(emu, module):
    """The DLL's DllMain gets no DLL_THREAD_ATTACH or DLL_THREAD_DETACH from now on (threads.py)."""
    emu.__dict__.setdefault("no_thread_calls", set()).add(module)
    return 1


const("CoRegisterMessageFilter", 2, 0)


# English (United States), as Windows 95 gives it
LOCALE_INFO = {
    0x0001: "0409", 0x0002: "English (United States)", 0x0003: "ENU", 0x0004: "English", 0x0005: "1",
    0x0006: "United States", 0x0007: "USA", 0x000C: ",", 0x000D: "1", 0x000E: ".", 0x000F: ",", 0x0010: "3;0",
    0x0011: "2", 0x0014: "$", 0x0015: "$", 0x0016: ".", 0x0017: ",", 0x0018: "3;0", 0x0019: "2", 0x001A: "2",
    0x001B: "0", 0x001C: "0", 0x001D: "/", 0x001E: ":", 0x001F: "M/d/yy", 0x0020: "dddd, MMMM dd, yyyy",
    0x0021: "0", 0x0022: "0", 0x0023: "0", 0x0024: "1", 0x0025: "0", 0x0026: "0", 0x0027: "0", 0x0028: "AM",
    0x0029: "PM", 0x1003: "h:mm:ss tt", 0x1004: "1252", 0x100B: "437",
    **{0x002A + i: d for i, d in enumerate(["Monday", "Tuesday", "Wednesday", "Thursday", "Friday", "Saturday", "Sunday"])},
    **{0x0031 + i: d for i, d in enumerate(["Mon", "Tue", "Wed", "Thu", "Fri", "Sat", "Sun"])},
    **{0x0038 + i: m for i, m in enumerate(["January", "February", "March", "April", "May", "June", "July", "August",
                                            "September", "October", "November", "December"])},
    **{0x0044 + i: m for i, m in enumerate(["Jan", "Feb", "Mar", "Apr", "May", "Jun", "Jul", "Aug", "Sep", "Oct",
                                            "Nov", "Dec"])},
}


const("DestroyIcon", 1, 1)
const("DestroyCursor", 1, 1)
const("CopyIcon", 1, 0x7F00)
const("GetDialogBaseUnits", 0, (16 << 16) | 8)


from .winapi import FAKE_MODULE_FIRST_IN, FAKE_MODULES  # noqa: E402

# Rich Edit 1.0, which EMSUIX32 loads (and only loads) before it reports a rule in error
FAKE_MODULES["RICHED32.DLL"] = {}
const("HeapCompact", 2, 0x100000)


# ----- OLE32: task memory, GUID strings, initialisation ----------------------------------------------------------
CO_E_CLASSSTRING, E_INVALIDARG, E_OUTOFMEMORY, CO_E_NOTINITIALIZED = 0x800401F3, 0x80070057, 0x8007000E, 0x800401F0
RPC_E_CHANGED_MODE = 0x80010106


@api("CoSetState", 1)
def CoSetState(emu, p_unknown):
    """OLE keeps one object per thread for OLE Automation (its error and thread state): the new one is AddRef'd, the
    one it replaces Released. S_OK."""
    from . import threads

    states = emu.state.setdefault("ole_thread_state", {})
    key = threads.current_id(emu)
    old = states.get(key, 0)
    if p_unknown:
        emu.vcall(p_unknown, 1)  # AddRef
    states[key] = p_unknown
    if old:
        emu.vcall(old, 2)  # Release
    return 0


@api("CoGetState", 1)
def CoGetState(emu, p_out):
    """The thread's object from CoSetState, AddRef'd; S_FALSE and NULL when it has none."""
    from . import threads

    obj = emu.state.get("ole_thread_state", {}).get(threads.current_id(emu), 0)
    emu.write(p_out, struct.pack("<I", obj))
    if not obj:
        return 1  # S_FALSE
    emu.vcall(obj, 1)
    return 0


@api("CoFreeUnusedLibraries", 0)
def CoFreeUnusedLibraries(emu):
    """Windows asks each in-process server's DllCanUnloadNow and frees those that answer S_OK. Here every library
    stays loaded, as one that answered S_FALSE would."""
    emu.events.append(("CoFreeUnusedLibraries",))
    return 0


@api("CoTaskMemAlloc", 1)
def CoTaskMemAlloc(emu, size):
    return emu.alloc_new(size, zero=False)


@api("CoTaskMemRealloc", 2)
def CoTaskMemRealloc(emu, block, size):
    if not block:
        return emu.alloc_new(size, zero=False)
    if not size:
        emu.free(block)  # CoTaskMemRealloc's documentation: a size of 0 frees the block and returns NULL
        return 0
    new = emu.alloc_new(size, zero=False)
    emu.copy(block, new, min(emu.heap_sizes.get(block, 0), size))
    emu.free(block)
    return new


@api("CoTaskMemFree", 1)
def CoTaskMemFree(emu, block):
    emu.free(block)
    return 0


def _enter_apartment(emu) -> None:
    """The running thread is a single-threaded apartment from now on: COM's calls to its objects run on it."""
    from . import threads

    emu.state.setdefault("apartment_threads", set()).add(threads.current_id(emu))


@api("OleInitialize", 1)
def OleInitialize(emu, reserved):
    """CoInitialize, which "calls CoInitializeEx internally to initialize the COM library on the current apartment",
    a single-threaded one (Microsoft's OleInitialize). Its count isn't kept, so it always gives S_OK."""
    _enter_apartment(emu)
    return S_OK


@api("CoInitialize", 1)
def CoInitialize(emu, reserved):
    """S_OK the first time, S_FALSE when COM is already initialised on the thread; each call needs its own
    CoUninitialize. The thread is a single-threaded apartment."""
    _enter_apartment(emu)
    return _count_initialize(emu)


def _count_initialize(emu) -> int:
    count = emu.state.get("com_inits", 0)
    emu.state["com_inits"] = count + 1
    return S_OK if count == 0 else S_FALSE


@api("CoInitializeEx", 2)
def CoInitializeEx(emu, reserved, flags):
    """CoInitialize, in a single-threaded apartment with COINIT_APARTMENTTHREADED and otherwise in the
    multithreaded one. The first call decides the apartment, which the harness keeps for the process."""
    if not emu.state.get("com_inits"):
        emu.state["com_apartment"] = APTTYPE_STA if flags & COINIT_APARTMENTTHREADED else APTTYPE_MTA
    if flags & COINIT_APARTMENTTHREADED:
        _enter_apartment(emu)
    return _count_initialize(emu)


@api("CoIncrementMTAUsage", 1)
def CoIncrementMTAUsage(emu, p_cookie):
    """Keeps the multithreaded apartment going without a thread that initialized COM: until CoDecrementMTAUsage, a
    thread that hasn't belongs to it (Windows 8 and later)."""
    usage = emu.state.setdefault("mta_usage", set())
    if not emu.state.get("com_inits"):
        emu.state["com_apartment"] = APTTYPE_MTA
    cookie = emu.state["mta_cookies"] = emu.state.get("mta_cookies", 0) + 1
    usage.add(cookie)
    emu.put_ptr(p_cookie, cookie)
    return S_OK


@api("CoDecrementMTAUsage", 1)
def CoDecrementMTAUsage(emu, cookie):
    if cookie not in emu.state.get("mta_usage", ()):
        return 0x80070057  # E_INVALIDARG
    emu.state["mta_usage"].remove(cookie)
    return S_OK


@api("CoGetObjectContext", 2)
def CoGetObjectContext(emu, p_iid, p_out):
    """The object for the current context: IComThreadingInfo (and IUnknown) are the interfaces it gives.
    CO_E_NOTINITIALIZED before COM is initialized. Windows 2000 and later."""
    import uuid

    emu.put_u32(p_out, 0)
    if not emu.state.get("com_inits") and not emu.state.get("mta_usage"):
        return CO_E_NOTINITIALIZED
    iid = str(uuid.UUID(bytes_le=bytes(emu.read(p_iid, 16)))).upper()
    if iid not in ("000001CE-0000-0000-C000-000000000046", "00000000-0000-0000-C000-000000000046"):
        emu.events.append(("CoGetObjectContext", iid))
        return E_NOINTERFACE
    emu.put_u32(p_out, emu.com_objects["IComThreadingInfo"])
    return S_OK


@api("CoRegisterInitializeSpy", 2)
def CoRegisterInitializeSpy(emu, spy, p_cookie):
    """Registers an IInitializeSpy, which COM keeps a reference to, and gives a cookie for revoking it. The harness
    doesn't call a spy's methods when a thread initializes COM."""
    spies = emu.state.setdefault("initialize_spies", {})
    cookie = len(spies) + 1
    spies[cookie] = spy
    emu.vcall(spy, 1)  # AddRef
    emu.write(p_cookie, struct.pack("<Q", cookie))
    return S_OK


@api("CoRevokeInitializeSpy", 2)
def CoRevokeInitializeSpy(emu, cookie_low, cookie_high):
    """Releases the spy registered under the cookie (a ULARGE_INTEGER, passed by value)."""
    spy = emu.state.setdefault("initialize_spies", {}).pop(cookie_low | cookie_high << 32, None)
    if spy is None:
        return 0x80070057  # E_INVALIDARG
    emu.vcall(spy, 2)  # Release
    return S_OK


@api64("CoRevokeInitializeSpy", 1)
def _revoke_initialize_spy64(emu, cookie):
    return CoRevokeInitializeSpy(emu, cookie & 0xFFFFFFFF, cookie >> 32)


@api("CoRegisterActivationFilter", 1)
def CoRegisterActivationFilter(emu, activation_filter):
    """Registers the process's one IActivationFilter, which COM keeps a reference to. The harness doesn't call its method
    when the program creates an object. Microsoft doesn't say what a second registration does, so one stops the run."""
    if "activation_filter" in emu.state:
        raise EmuError("unsupported", "a second CoRegisterActivationFilter", 0)
    emu.state["activation_filter"] = activation_filter
    emu.vcall(activation_filter, 1)  # AddRef
    return S_OK


@api("CoUninitialize", 0)
def CoUninitialize(emu):
    emu.state["com_inits"] = max(0, emu.state.get("com_inits", 0) - 1)
    return 0


def guid_text(data: bytes) -> str:
    a, b, c = struct.unpack_from("<IHH", data)
    return "{%08X-%04X-%04X-%s-%s}" % (a, b, c, data[8:10].hex().upper(), data[10:16].hex().upper())


def guid_bytes(text: str) -> Optional[bytes]:
    import re

    m = re.fullmatch(r"\{([0-9A-Fa-f]{8})-([0-9A-Fa-f]{4})-([0-9A-Fa-f]{4})-([0-9A-Fa-f]{4})-([0-9A-Fa-f]{12})\}", text)
    if not m:
        return None
    return struct.pack("<IHH", int(m.group(1), 16), int(m.group(2), 16), int(m.group(3), 16)) + \
        bytes.fromhex(m.group(4) + m.group(5))


def _wide(emu, p) -> str:
    from .winapi import lstrlenW

    return emu.read(p, 2 * lstrlenW(emu, p)).decode("utf-16-le", "replace")


@api("StringFromGUID2", 3)
def StringFromGUID2(emu, p_guid, buf, size):
    text = guid_text(emu.read(p_guid, 16))
    if size < len(text) + 1:
        return 0
    emu.write(buf, text.encode("utf-16-le") + b"\0\0")
    return len(text) + 1


@api("StringFromCLSID", 2)
def StringFromCLSID(emu, p_clsid, p_out):
    text = guid_text(emu.read(p_clsid, 16))
    block = CoTaskMemAlloc(emu, 2 * len(text) + 2)
    emu.write(block, text.encode("utf-16-le") + b"\0\0")
    emu.put_ptr(p_out, block)
    return S_OK


HANDLERS["StringFromIID"] = HANDLERS["StringFromCLSID"]


@api("CLSIDFromString", 2)
def CLSIDFromString(emu, p_text, p_clsid):
    text = _wide(emu, p_text) if p_text else ""
    data = guid_bytes(text) if text else bytes(16)
    if data is None:
        # Not a GUID: Windows looks the text up as a ProgID.
        if CLSIDFromProgID(emu, p_text, p_clsid) == S_OK:
            return S_OK
        return CO_E_CLASSSTRING
    emu.write(p_clsid, data)
    return S_OK


@api("IIDFromString", 2)
def IIDFromString(emu, p_text, p_iid):
    data = guid_bytes(_wide(emu, p_text)) if p_text else bytes(16)
    if data is None:
        return E_INVALIDARG
    emu.write(p_iid, data)
    return S_OK


@api("ProgIDFromCLSID", 2)
def ProgIDFromCLSID(emu, p_clsid, p_out):
    if emu.read(p_clsid, 16) == CLSID_OUTLOOK_APPLICATION and emu.state.get("outlook_application") is not None:
        text = "Outlook.Application.8"
        block = CoTaskMemAlloc(emu, 2 * len(text) + 2)
        emu.write(block, text.encode("utf-16-le") + b"\0\0")
        emu.put_ptr(p_out, block)
        return S_OK
    emu.put_u32(p_out, 0)
    return REGDB_E_CLASSNOTREG


@api("CoFileTimeNow", 1)
def CoFileTimeNow(emu, p):
    HANDLERS["GetSystemTimeAsFileTime"][0](emu, p)
    return S_OK


const("CoLockObjectExternal", 3, S_OK)


@api("CoGetClassObject", 5)
def CoGetClassObject(emu, p_clsid, context, server_info, p_iid, p_out):
    """A class object some process has registered, or whose local server the run may start (com.py), asked for
    the interface wanted."""
    from . import com

    emu.events.append(("CoGetClassObject", guid_text(emu.read(p_clsid, 16))))
    hr, obj = com.get_class_object(emu, emu.read(p_clsid, 16), context)
    if hr == S_OK:
        out = emu.alloc(4)
        hr = emu.vcall(obj, 0, p_iid, out)
        emu.vcall(obj, 2)
        obj = emu.u32(out) if hr == S_OK else 0
    if p_out:
        emu.put_u32(p_out, obj)
    return hr


const("RegisterDragDrop", 2, S_OK)
const("RevokeDragDrop", 1, S_OK)
const("OleSetMenuDescriptor", 5, S_OK)


@api("OleIsCurrentClipboard", 1)
def OleIsCurrentClipboard(emu, data_object):
    return S_OK if data_object and emu.state.get("ole_clipboard") == data_object else S_FALSE


# ----- Event Tracing for Windows' provider functions (Windows Vista and later) ----------------------------------------
# A provider registers and writes events; no trace session runs on this machine, so no provider is ever enabled and
# its events go nowhere. A REGHANDLE is 64 bits, passed as two stack words.
@api("EventRegister", 4)
def EventRegister(emu, p_provider, callback, context, p_handle):
    """ERROR_SUCCESS, and a handle that is its registration's number."""
    count = emu.__dict__.get("etw_registrations", 0) + 1
    emu.__dict__["etw_registrations"] = count
    emu.write(p_handle, struct.pack("<Q", count))
    return 0


const("EventUnregister", 2, 0)
const("EventSetInformation", 4, 0)  # a provider's settings matter only to a session that listens, and none does
const("EventEnabled", 3, 0)  # FALSE
const("EventProviderEnabled", 5, 0)  # FALSE
const("EventWrite", 5, 0)
const("EventWriteTransfer", 7, 0)
const("EventWriteString", 6, 0)


@api("EventActivityIdControl", 2)
def EventActivityIdControl(emu, code, p_guid):
    """The thread's activity ID, which is always GUID_NULL here: a control code that gives it writes zeros, and one
    that sets it changes nothing."""
    EVENT_ACTIVITY_CTRL_GET_ID, EVENT_ACTIVITY_CTRL_CREATE_ID, EVENT_ACTIVITY_CTRL_GET_SET_ID = 1, 3, 4
    if code in (EVENT_ACTIVITY_CTRL_GET_ID, EVENT_ACTIVITY_CTRL_CREATE_ID, EVENT_ACTIVITY_CTRL_GET_SET_ID):
        emu.write(p_guid, bytes(16))
    return 0


# Terminal Services' session notifications (WTSAPI32.DLL, Windows XP and later): a window registers for
# WM_WTSSESSION_CHANGE, sent when a session is locked, unlocked or switched. The harness's one session never changes,
# so registering succeeds and no message comes.
FAKE_MODULES["WTSAPI32.DLL"] = {
    "WTSRegisterSessionNotification": (lambda emu, hwnd, flags: 1, 2),
    "WTSUnRegisterSessionNotification": (lambda emu, hwnd: 1, 1),
    # Windows Vista's, which name the server: WTS_CURRENT_SERVER_HANDLE (0) here.
    "WTSRegisterSessionNotificationEx": (lambda emu, server, hwnd, flags: 1, 3),
    "WTSUnRegisterSessionNotificationEx": (lambda emu, server, hwnd: 1, 2),
}
FAKE_MODULE_FIRST_IN["WTSAPI32.DLL"] = (5, 1)


@api("SetDllDirectoryW", 1)
def SetDllDirectoryW(emu, p_path):
    """The folder LoadLibrary searches after the program's own, in place of the current one. "" takes the current folder
    out of the search, and a null pointer puts the usual search back. The harness finds a DLL by its name, wherever setup
    put it, so the folder is only kept. Windows XP with Service Pack 1 and later."""
    from .winapi import lstrlenW

    path = emu.read(p_path, 2 * lstrlenW(emu, p_path)).decode("utf-16-le") if p_path else None
    emu.state["dll_directory"] = path
    emu.events.append(("SetDllDirectory", path))
    return 1


# NORMALIZ.DLL's international domain names (Windows Vista and later).
def _idn_to_ascii(emu, flags, p_name, length, p_out, room):
    """A host name in the form DNS takes. A name in ASCII is the same in both forms, and the only kind modelled. A
    length of -1 is up to the NUL, which is then copied and counted. With no room, the length needed."""
    from .security import ERROR_INSUFFICIENT_BUFFER
    from .winapi import lstrlenW

    count = lstrlenW(emu, p_name) + 1 if length == 0xFFFFFFFF else length
    data = emu.read(p_name, 2 * count)
    if any(high or low >= 0x80 for low, high in zip(data[::2], data[1::2])):
        raise NotImplementedError(f"IdnToAscii of {data.decode('utf-16-le', 'replace')!r}")
    if not room:
        return count
    if room < count:
        emu.last_error = ERROR_INSUFFICIENT_BUFFER
        return 0
    emu.write(p_out, data)
    return count


FAKE_MODULES["NORMALIZ.DLL"] = {"IdnToAscii": (_idn_to_ascii, 5)}
FAKE_MODULE_FIRST_IN["NORMALIZ.DLL"] = (6, 0)


# The machine is a desktop (PlatformRoleDesktop), as Windows' power management tells (Windows Vista and later).
FAKE_MODULES["POWRPROF.DLL"] = {
    "PowerDeterminePlatformRole": (lambda emu: 1, 0),
    "PowerDeterminePlatformRoleEx": (lambda emu, version: 1, 1),  # Windows 8's
}
FAKE_MODULE_FIRST_IN["POWRPROF.DLL"] = (6, 0)
