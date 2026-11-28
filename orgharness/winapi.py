"""Python stand-ins for the Win32 calls ORGCHART.EXE makes.

Each handler is registered with its stdcall argument count. Handlers get
the Emulator and the raw 32-bit arguments and return the value for EAX.

Files live in `emu.files`, keyed by upper-case path, so a run never touches
the real disk. Memory handles are plain pointers: GlobalAlloc returns the
block's address and GlobalLock returns it unchanged.
"""

from __future__ import annotations

import struct
from typing import Callable, Dict, Tuple

HANDLERS: Dict[str, Tuple[Callable, int]] = {}

INVALID_HANDLE_VALUE = 0xFFFFFFFF
HFILE_ERROR = 0xFFFFFFFF
ERROR_FILE_NOT_FOUND = 2
GMEM_ZEROINIT = 0x40

IDOK = 1


def api(name: str, nargs: int):
    def register(fn: Callable) -> Callable:
        HANDLERS[name] = (fn, nargs)
        return fn

    return register


def _signed(value: int) -> int:
    return value - (1 << 32) if value & 0x80000000 else value


# ----- memory ---------------------------------------------------------------
# A fixed block's handle is its address. A moveable block (GMEM_MOVEABLE) gets
# a separate handle that stays the same when GlobalReAlloc moves the block,
# as on Windows: the program relies on this. Handles start at 0x00A00000,
# which is unmapped, so using one as a pointer faults.

GMEM_MOVEABLE = 0x2
GMEM_DISCARDABLE = 0x100
GMEM_MODIFY = 0x80
GMEM_DISCARDED = 0x4000
HANDLE_BASE = 0x00A00000


def _ghandles(emu) -> dict:
    return emu.state.setdefault("ghandles", {})


def _moveable(emu, handle):
    return _ghandles(emu).get(handle)


@api("GlobalAlloc", 2)
def GlobalAlloc(emu, flags, size):
    ptr = emu.alloc(size, zero=True)  # always zeroed, so runs are reproducible
    if not flags & GMEM_MOVEABLE:
        return ptr
    table = _ghandles(emu)
    handle = HANDLE_BASE + 8 * (emu.state.get("ghandle_count", 0) + 1)
    emu.state["ghandle_count"] = emu.state.get("ghandle_count", 0) + 1
    table[handle] = {"ptr": ptr, "size": size, "flags": flags, "locks": 0}
    return handle


@api("GlobalReAlloc", 3)
def GlobalReAlloc(emu, handle, size, flags):
    block = _moveable(emu, handle)
    if block is not None:
        if flags & GMEM_MODIFY:
            block["flags"] = (block["flags"] & ~GMEM_DISCARDABLE) | (flags & GMEM_DISCARDABLE)
            return handle
        if size == 0:
            block["ptr"], block["size"] = 0, 0  # discarded
            return handle
        new = emu.alloc(size)
        if block["ptr"]:
            emu.copy(block["ptr"], new, min(block["size"], size))
        block["ptr"], block["size"] = new, size
        return handle
    old = emu.heap_sizes.get(handle, 0)
    new = emu.alloc(size)
    if handle and old:
        emu.copy(handle, new, min(old, size))
    return new


@api("GlobalLock", 1)
def GlobalLock(emu, handle):
    block = _moveable(emu, handle)
    if block is None:
        return handle
    if not block["ptr"]:
        return 0
    block["locks"] += 1
    return block["ptr"]


@api("GlobalUnlock", 1)
def GlobalUnlock(emu, handle):
    block = _moveable(emu, handle)
    if block is None:
        return 0
    block["locks"] = max(0, block["locks"] - 1)
    return 1 if block["locks"] else 0


@api("GlobalFree", 1)
def GlobalFree(emu, handle):
    _ghandles(emu).pop(handle, None)
    return 0


@api("GlobalHandle", 1)
def GlobalHandle(emu, ptr):
    for handle, block in _ghandles(emu).items():
        if block["ptr"] == ptr:
            return handle
    return ptr


@api("GlobalSize", 1)
def GlobalSize(emu, handle):
    block = _moveable(emu, handle)
    if block is not None:
        return block["size"]
    return emu.heap_sizes.get(handle, 0)


@api("GlobalFlags", 1)
def GlobalFlags(emu, handle):
    block = _moveable(emu, handle)
    if block is None:
        return 0
    flags = min(block["locks"], 0xFF)
    if block["flags"] & GMEM_DISCARDABLE:
        flags |= GMEM_DISCARDABLE
    if not block["ptr"]:
        flags |= GMEM_DISCARDED
    return flags


# ----- strings --------------------------------------------------------------


@api("lstrlenA", 1)
def lstrlenA(emu, s):
    return len(emu.cstr(s)) if s else 0


@api("lstrcpyA", 2)
def lstrcpyA(emu, dst, src):
    emu.copy(src, dst, len(emu.cstr(src)) + 1)
    return dst


@api("lstrcatA", 2)
def lstrcatA(emu, dst, src):
    emu.copy(src, dst + len(emu.cstr(dst)), len(emu.cstr(src)) + 1)
    return dst


def _cmp(a: bytes, b: bytes) -> int:
    return (a > b) - (a < b)


@api("lstrcmpA", 2)
def lstrcmpA(emu, a, b):
    return _cmp(emu.cstr(a), emu.cstr(b)) & 0xFFFFFFFF


@api("lstrcmpiA", 2)
def lstrcmpiA(emu, a, b):
    return _cmp(emu.cstr(a).lower(), emu.cstr(b).lower()) & 0xFFFFFFFF


@api("LoadStringA", 4)
def LoadStringA(emu, hinst, uid, buf, size):
    text = emu.strings.get(uid, "").encode("cp1252", "replace")
    if size == 0:
        return 0
    text = text[: size - 1]
    emu.write(buf, text + b"\0")
    return len(text)


# ----- user interface -------------------------------------------------------


@api("MessageBoxA", 4)
def MessageBoxA(emu, hwnd, text, caption, flags):
    """Record the message. The reply is IDOK unless emu.message_answers maps a piece of the message's
    text to another reply (IDYES = 6, IDNO = 7, IDCANCEL = 2), as a driver's script would. It is kept
    outside emu.state, so it survives the restore at the start of each open."""
    message = emu.cstr(text).decode("cp1252", "replace") if text else ""
    emu.messages.append(message)
    for fragment, answer in getattr(emu, "message_answers", {}).items():
        if fragment in message:
            return answer
    return IDOK


# ----- misc -----------------------------------------------------------------


@api("GetLastError", 0)
def GetLastError(emu):
    return emu.last_error


@api("GetTickCount", 0)
def GetTickCount(emu):
    return 0x10000  # fixed, so runs are reproducible


# ----- files ----------------------------------------------------------------


def _open(emu, path: str) -> int:
    handle = emu.next_handle
    emu.next_handle += 4
    emu.handles[handle] = [path, 0]
    return handle


@api("CreateFileA", 7)
def CreateFileA(emu, name, access, share, security, disposition, flags, template):
    path = emu.cstr(name).decode("cp1252").upper()
    exists = path in emu.files
    if disposition in (3, 5) and not exists:  # OPEN_EXISTING, TRUNCATE_EXISTING
        emu.last_error = ERROR_FILE_NOT_FOUND
        return INVALID_HANDLE_VALUE
    if disposition == 1 and exists:  # CREATE_NEW
        emu.last_error = 80
        return INVALID_HANDLE_VALUE
    if disposition in (1, 2, 5) or not exists:  # CREATE_NEW, CREATE_ALWAYS, TRUNCATE_EXISTING
        emu.files[path] = bytearray()
    return _open(emu, path)


def _read(emu, handle, buf, count) -> int:
    path, pos = emu.handles[handle]
    data = emu.files[path][pos : pos + count]
    emu.write(buf, bytes(data))
    emu.handles[handle][1] = pos + len(data)
    return len(data)


def _write(emu, handle, buf, count) -> int:
    path, pos = emu.handles[handle]
    file = emu.files[path]
    if pos > len(file):
        file.extend(bytes(pos - len(file)))
    file[pos : pos + count] = emu.read(buf, count)
    emu.handles[handle][1] = pos + count
    return count


def _seek(emu, handle, offset, origin) -> int:
    path, pos = emu.handles[handle]
    base = {0: 0, 1: pos, 2: len(emu.files[path])}[origin]
    emu.handles[handle][1] = max(0, base + _signed(offset))
    return emu.handles[handle][1]


@api("ReadFile", 5)
def ReadFile(emu, handle, buf, count, p_read, overlapped):
    if handle not in emu.handles:
        return 0
    n = _read(emu, handle, buf, count)
    if p_read:
        emu.put_u32(p_read, n)
    return 1


@api("WriteFile", 5)
def WriteFile(emu, handle, buf, count, p_written, overlapped):
    if handle not in emu.handles:
        return 0
    n = _write(emu, handle, buf, count)
    if p_written:
        emu.put_u32(p_written, n)
    return 1


@api("SetFilePointer", 4)
def SetFilePointer(emu, handle, offset, p_high, origin):
    if handle not in emu.handles:
        return 0xFFFFFFFF
    return _seek(emu, handle, offset, origin)


@api("SetEndOfFile", 1)
def SetEndOfFile(emu, handle):
    path, pos = emu.handles[handle]
    del emu.files[path][pos:]
    return 1


@api("FlushFileBuffers", 1)
def FlushFileBuffers(emu, handle):
    return 1


@api("CloseHandle", 1)
def CloseHandle(emu, handle):
    return 1 if emu.handles.pop(handle, None) is not None else 0


@api("_lread", 3)
def _lread(emu, handle, buf, count):
    return _read(emu, handle, buf, count) if handle in emu.handles else HFILE_ERROR


@api("_lwrite", 3)
def _lwrite(emu, handle, buf, count):
    return _write(emu, handle, buf, count) if handle in emu.handles else HFILE_ERROR


@api("_llseek", 3)
def _llseek(emu, handle, offset, origin):
    return _seek(emu, handle, offset, origin) if handle in emu.handles else HFILE_ERROR


@api("_lclose", 1)
def _lclose(emu, handle):
    return 0 if emu.handles.pop(handle, None) is not None else HFILE_ERROR


@api("DeleteFileA", 1)
def DeleteFileA(emu, name):
    return 1 if emu.files.pop(emu.cstr(name).decode("cp1252").upper(), None) is not None else 0


def const(name: str, nargs: int, value: int) -> None:
    """Register a call that does nothing and returns a fixed value."""
    HANDLERS[name] = ((lambda emu, *args: value), nargs)


def _scratch_string(emu, key: str, text: bytes) -> int:
    """A string kept at a fixed address for the life of the emulator."""
    cache = emu.state.setdefault("scratch_strings", {})
    if key not in cache:
        cache[key] = emu.alloc_bytes(text + b"\0")
    return cache[key]


def _copy_out(emu, buf, size, text: bytes) -> int:
    """Copy text into a caller's buffer the way GetXxxDirectoryA does."""
    if size <= len(text):
        return len(text) + 1
    emu.write(buf, text + b"\0")
    return len(text)


# ----- process start-up (C runtime) -----------------------------------------

EXE_PATH = b"C:\\ORGCHART\\ORGCHART.EXE"

const("GetVersion", 0, 0x05650004)  # Windows NT 4.0, build 1381
const("SetErrorMode", 1, 0)
const("SetHandleCount", 1, 255)
const("GetFileType", 1, 2)  # FILE_TYPE_CHAR
const("SetStdHandle", 2, 1)
const("GetACP", 0, 1252)
const("GetOEMCP", 0, 437)
const("SetEnvironmentVariableA", 2, 1)
const("RtlUnwind", 4, 0)
const("FreeLibrary", 1, 1)
@api("GetProcAddress", 2)
def GetProcAddress(emu, module, name):
    """The program looks up its own exports (the layout handlers, for one)."""
    if module not in (0, emu.base):
        return 0
    exports = emu.__dict__.setdefault("_exports", None)
    if exports is None:
        exports = emu._exports = {}
        for sym in emu.pe.DIRECTORY_ENTRY_EXPORT.symbols:
            address = emu.base + sym.address
            exports[sym.ordinal] = address
            if sym.name:
                exports[sym.name.decode()] = address
    key = name if name < 0x10000 else emu.cstr(name).decode("cp1252")
    address = exports.get(key, 0)
    emu.events.append(("GetProcAddress", key, address))
    return address


@api("GetStdHandle", 1)
def GetStdHandle(emu, which):
    return {0xFFFFFFF6: 0x10, 0xFFFFFFF5: 0x14, 0xFFFFFFF4: 0x18}.get(which, INVALID_HANDLE_VALUE)


@api("GetCommandLineA", 0)
def GetCommandLineA(emu):
    return _scratch_string(emu, "cmdline", emu.command_line)


@api("GetEnvironmentStrings", 0)
def GetEnvironmentStrings(emu):
    return _scratch_string(emu, "env", b"PATH=C:\\WINDOWS\0")  # double NUL ends the block


@api("GetStartupInfoA", 1)
def GetStartupInfoA(emu, p):
    emu.write(p, struct.pack("<I", 68) + bytes(64))


@api("GetModuleHandleA", 1)
def GetModuleHandleA(emu, name):
    if name == 0:
        return emu.base
    text = emu.cstr(name).decode("cp1252").upper()
    return emu.base if text.startswith("ORGCHART") or text.startswith("MSOCHT32") else 0


@api("GetModuleFileNameA", 3)
def GetModuleFileNameA(emu, module, buf, size):
    text = EXE_PATH[: max(size, 1) - 1]
    emu.write(buf, text + b"\0")
    return len(text)


@api("GetCPInfo", 2)
def GetCPInfo(emu, codepage, p):
    emu.write(p, struct.pack("<I", 1) + b"?\0" + bytes(12))  # MaxCharSize 1, default '?', no lead bytes
    return 1


@api("VirtualAlloc", 4)
def VirtualAlloc(emu, addr, size, kind, protect):
    if addr:
        return addr  # committing part of a block reserved earlier
    block = emu.alloc(size + 0xFFFF, zero=False)
    return (block + 0xFFFF) & ~0xFFFF


const("VirtualFree", 3, 1)


@api("GetVersionExA", 1)
def GetVersionExA(emu, p):
    emu.write(p + 4, struct.pack("<IIII", 4, 0, 1381, 2))  # NT 4.0, VER_PLATFORM_WIN32_NT
    emu.write(p + 20, b"Service Pack 6\0")
    return 1


@api("GetLocalTime", 1)
def GetLocalTime(emu, p):
    emu.write(p, struct.pack("<8H", 1996, 1, 1, 1, 0, 0, 0, 0))  # fixed, for reproducible runs


@api("GetTimeZoneInformation", 1)
def GetTimeZoneInformation(emu, p):
    emu.write(p, bytes(172))
    return 0


@api("MultiByteToWideChar", 6)
def MultiByteToWideChar(emu, cp, flags, src, n, dst, size):
    raw = emu.cstr(src) + b"\0" if _signed(n) == -1 else emu.read(src, n)
    text = raw.decode("cp1252", "replace").encode("utf-16-le")
    count = len(text) // 2
    if size == 0:
        return count
    count = min(count, size)
    emu.write(dst, text[: 2 * count])
    return count


@api("WideCharToMultiByte", 8)
def WideCharToMultiByte(emu, cp, flags, src, n, dst, size, default, used):
    if _signed(n) == -1:
        raw = bytearray()
        while True:
            ch = emu.read(src + len(raw), 2)
            raw += ch
            if ch == b"\0\0":
                break
    else:
        raw = emu.read(src, 2 * n)
    text = bytes(raw).decode("utf-16-le", "replace").encode("cp1252", "replace")
    if size == 0:
        return len(text)
    text = text[:size]
    emu.write(dst, text)
    return len(text)


# ----- environment ----------------------------------------------------------


@api("GetWindowsDirectoryA", 2)
def GetWindowsDirectoryA(emu, buf, size):
    return _copy_out(emu, buf, size, b"C:\\WINDOWS")


@api("GetCurrentDirectoryA", 2)
def GetCurrentDirectoryA(emu, size, buf):
    return _copy_out(emu, buf, size, b"C:\\ORGCHART")


@api("GetTempPathA", 2)
def GetTempPathA(emu, size, buf):
    return _copy_out(emu, buf, size, b"C:\\TEMP\\")


@api("GetTempFileNameA", 4)
def GetTempFileNameA(emu, path, prefix, unique, buf):
    n = emu.state["temp_counter"] = emu.state.get("temp_counter", 0) + 1
    name = emu.cstr(path).rstrip(b"\\") + b"\\" + emu.cstr(prefix)[:3] + b"%04X.TMP" % n
    emu.write(buf, name + b"\0")
    if unique == 0:  # Windows creates the file when it picks the number
        emu.files[name.decode("cp1252").upper()] = bytearray()
    return n


const("GetDriveTypeA", 1, 3)  # DRIVE_FIXED


def _profile_default(emu, default, buf, size) -> int:
    text = emu.cstr(default) if default else b""
    text = text[: max(size, 1) - 1]
    if size:
        emu.write(buf, text + b"\0")
    return len(text)


@api("GetProfileIntA", 3)
def GetProfileIntA(emu, app, key, default):
    return default


@api("GetPrivateProfileIntA", 4)
def GetPrivateProfileIntA(emu, app, key, default, file):
    return default


@api("GetProfileStringA", 5)
def GetProfileStringA(emu, app, key, default, buf, size):
    return _profile_default(emu, default, buf, size)


@api("GetPrivateProfileStringA", 6)
def GetPrivateProfileStringA(emu, app, key, default, buf, size, file):
    return _profile_default(emu, default, buf, size)


const("WritePrivateProfileStringA", 4, 1)
const("LoadLibraryA", 1, 0)
const("LoadLibraryExA", 3, 0)


# ----- atoms ----------------------------------------------------------------


def _atoms(emu) -> Dict[bytes, int]:
    return emu.state.setdefault("atoms", {})


def _add_atom(emu, name):
    if name < 0x10000:
        return name  # an integer atom
    text = emu.cstr(name).upper()
    table = _atoms(emu)
    return table.setdefault(text, 0xC000 + len(table))


def _atom_name(emu, atom, buf, size):
    for text, value in _atoms(emu).items():
        if value == atom:
            text = text[: size - 1]
            emu.write(buf, text + b"\0")
            return len(text)
    return 0


HANDLERS["AddAtomA"] = (_add_atom, 1)
HANDLERS["GlobalAddAtomA"] = (_add_atom, 1)
HANDLERS["GetAtomNameA"] = (_atom_name, 3)
HANDLERS["GlobalGetAtomNameA"] = (_atom_name, 3)
const("DeleteAtom", 1, 0)
const("GlobalDeleteAtom", 1, 0)
