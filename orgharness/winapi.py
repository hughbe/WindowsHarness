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
# as on Windows: the program relies on this. As on Windows, a block that shrinks
# stays where it is and only a block that grows moves. Handles start at 0x00A00000,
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
        if block["ptr"] and size <= block["size"]:
            # Windows' heap shrinks a block where it is, and ORGCHART relies on it: its box delete (0x4294D2) keeps a
            # pointer to the group across a shrink and moves the group's line segments through it.
            block["size"] = size
            return handle
        new = emu.alloc(size)
        if block["ptr"]:
            emu.copy(block["ptr"], new, min(block["size"], size))
        block["ptr"], block["size"] = new, size
        return handle
    old = emu.heap_sizes.get(handle, 0)
    if handle and old and 0 < size <= old:
        emu.heap_sizes[handle] = size  # shrunk where it is, as above
        return handle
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
const("FreeLibrary", 1, 1)
@api("GetProcAddress", 2)
def GetProcAddress(emu, module, name):
    """The program looks up its own exports (the layout handlers, for one), and the functions of fake modules."""
    for module_name in FAKE_MODULES:
        if module and module == _fake_module_handle(module_name):
            key = emu.cstr(name).decode("cp1252") if name >= 0x10000 else name
            entry = FAKE_MODULES[module_name].get(key)
            if entry is None:
                emu.events.append(("GetProcAddress", module_name, key, 0))
                return 0
            stubs = emu.__dict__.setdefault("_fake_module_stubs", {})
            if (module_name, key) not in stubs:
                stubs[(module_name, key)] = emu.add_stub(module_name, key, entry[0], entry[1])
            return stubs[(module_name, key)]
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
    return emu.base if text.startswith(emu.module_names) else 0


@api("GetModuleFileNameA", 3)
def GetModuleFileNameA(emu, module, buf, size):
    text = emu.module_path[: max(size, 1) - 1]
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
# DLLs a program loads at run time: none can be, except the fake ones in FAKE_MODULES, whose functions are stubs.
# Each is {function name: (handler, stdcall argument count)}; GetProcAddress gives a stub for each.
FAKE_MODULES: Dict[str, Dict[str, Tuple[Callable, int]]] = {}
FAKE_MODULE_BASE = 0x00E00000


def _fake_module_handle(name: str) -> int:
    names = list(FAKE_MODULES)  # in the order they were added, so adding one never moves another
    return FAKE_MODULE_BASE + 0x10000 * names.index(name) if name in names else 0


@api("LoadLibraryA", 1)
def LoadLibraryA(emu, name):
    text = emu.cstr(name).decode("cp1252")
    base = text.replace("/", "\\").rsplit("\\", 1)[-1].upper()
    if not base.endswith(".DLL"):
        base += ".DLL"
    emu.events.append(("LoadLibraryA", text))
    return _fake_module_handle(base)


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


# ----- C runtime and MFC start-up --------------------------------------------
# The calls a Visual C++ 4 / MFC 4 program makes as it starts and runs, beyond
# what ORGCHART.EXE needs: the process heap, thread-local storage, critical
# sections, resources, file times and locale tables. Outlook 97's RULESWIZ.DLL
# is the first program to need them.

HEAP_ZERO_MEMORY = 0x8
HEAP_REALLOC_IN_PLACE_ONLY = 0x10


const("HeapCreate", 3, 0x00B00000)  # one heap: every Heap* call uses the emulated heap
const("HeapDestroy", 1, 1)
const("GetProcessHeap", 0, 0x00B00000)


@api("HeapAlloc", 3)
def HeapAlloc(emu, heap, flags, size):
    return emu.alloc(size)  # always zeroed, so HEAP_ZERO_MEMORY needs nothing


const("HeapFree", 3, 1)


@api("HeapSize", 3)
def HeapSize(emu, heap, flags, block):
    return emu.heap_sizes.get(block, 0xFFFFFFFF)


@api("HeapReAlloc", 4)
def HeapReAlloc(emu, heap, flags, block, size):
    old = emu.heap_sizes.get(block)
    if old is None:
        return 0
    if size <= old:
        emu.heap_sizes[block] = size
        return block
    if flags & HEAP_REALLOC_IN_PLACE_ONLY:
        return 0
    new = emu.alloc(size)
    emu.copy(block, new, old)
    return new


# LocalAlloc and friends behave as GlobalAlloc does (LMEM_ flags have the same values).
for _local, _global in (("LocalAlloc", "GlobalAlloc"), ("LocalReAlloc", "GlobalReAlloc"), ("LocalFree", "GlobalFree"),
                        ("LocalLock", "GlobalLock"), ("LocalUnlock", "GlobalUnlock"), ("LocalSize", "GlobalSize"),
                        ("LocalFlags", "GlobalFlags"), ("LocalHandle", "GlobalHandle")):
    HANDLERS[_local] = HANDLERS[_global]


def _tls(emu) -> dict:
    return emu.state.setdefault("tls", {})


@api("TlsAlloc", 0)
def TlsAlloc(emu):
    n = emu.state["tls_next"] = emu.state.get("tls_next", -1) + 1
    _tls(emu)[n] = 0
    return n


@api("TlsFree", 1)
def TlsFree(emu, index):
    _tls(emu).pop(index, None)
    return 1


@api("TlsGetValue", 1)
def TlsGetValue(emu, index):
    emu.last_error = 0
    return _tls(emu).get(index, 0)


@api("TlsSetValue", 2)
def TlsSetValue(emu, index, value):
    _tls(emu)[index] = value
    return 1


# One thread, so critical sections never wait.
for _name in ("InitializeCriticalSection", "EnterCriticalSection", "LeaveCriticalSection", "DeleteCriticalSection"):
    const(_name, 1, 0)


@api("InterlockedIncrement", 1)
def InterlockedIncrement(emu, p):
    value = (emu.u32(p) + 1) & 0xFFFFFFFF
    emu.put_u32(p, value)
    return value


@api("InterlockedDecrement", 1)
def InterlockedDecrement(emu, p):
    value = (emu.u32(p) - 1) & 0xFFFFFFFF
    emu.put_u32(p, value)
    return value


@api("InterlockedExchange", 2)
def InterlockedExchange(emu, p, value):
    old = emu.u32(p)
    emu.put_u32(p, value)
    return old


@api("SetLastError", 1)
def SetLastError(emu, code):
    emu.last_error = code


const("GetCurrentThreadId", 0, 1)
const("GetCurrentProcessId", 0, 1)
const("GetCurrentThread", 0, 0xFFFFFFFE)
const("GetCurrentProcess", 0, 0xFFFFFFFF)
const("GetProcessVersion", 1, 0x00040000)
const("SetUnhandledExceptionFilter", 1, 0)
const("GetThreadLocale", 0, 0x409)
const("GetUserDefaultLCID", 0, 0x409)
const("GetSystemDefaultLCID", 0, 0x409)
const("IsValidCodePage", 1, 1)
const("IsDBCSLeadByte", 1, 0)
const("IsDBCSLeadByteEx", 2, 0)
const("FreeEnvironmentStringsA", 1, 1)
const("FreeEnvironmentStringsW", 1, 1)
const("TerminateProcess", 2, 0)
for _name in ("IsBadReadPtr", "IsBadWritePtr", "IsBadStringPtrA", "IsBadStringPtrW"):
    const(_name, 2, 0)  # every pointer is good
const("IsBadCodePtr", 1, 0)


@api("GetEnvironmentStringsW", 0)
def GetEnvironmentStringsW(emu):
    return _scratch_string(emu, "envw", "PATH=C:\\WINDOWS\0\0".encode("utf-16-le"))


@api("MulDiv", 3)
def MulDiv(emu, a, b, c):
    a, b, c = _signed(a), _signed(b), _signed(c)
    if c == 0:
        return 0xFFFFFFFF
    q = abs(a * b) * 2 + abs(c)
    q //= 2 * abs(c)
    return (q if (a * b < 0) == (c < 0) else -q) & 0xFFFFFFFF


@api("lstrcpynA", 3)
def lstrcpynA(emu, dst, src, n):
    if n == 0:
        return dst
    text = emu.cstr(src)[: n - 1]
    emu.write(dst, text + b"\0")
    return dst


@api("lstrlenW", 1)
def lstrlenW(emu, s):
    if not s:
        return 0
    n = 0
    while emu.read(s + 2 * n, 2) != b"\0\0":
        n += 1
    return n


def _wide(emu, p, n) -> str:
    if _signed(n) == -1:
        n = lstrlenW(emu, p)
    return emu.read(p, 2 * n).decode("utf-16-le", "replace")


def _narrow(emu, p, n) -> str:
    raw = emu.cstr(p) if _signed(n) == -1 else emu.read(p, n)
    return raw.decode("cp1252", "replace")


C1_UPPER, C1_LOWER, C1_DIGIT, C1_SPACE, C1_PUNCT, C1_CNTRL, C1_BLANK, C1_ALPHA = 1, 2, 4, 8, 0x10, 0x20, 0x40, 0x100


def _ctype1(ch: str) -> int:
    o = ord(ch)
    t = 0
    if ch.isupper():
        t |= C1_UPPER
    if ch.islower():
        t |= C1_LOWER
    if ch.isdigit() and o < 0x80:
        t |= C1_DIGIT
    if ch in " \t\n\r\v\f":
        t |= C1_SPACE
    if ch in " \t":
        t |= C1_BLANK
    if o < 0x20 or o == 0x7F:
        t |= C1_CNTRL
    if ch.isalpha():
        t |= C1_ALPHA
    if o > 0x20 and not ch.isalnum() and not (o < 0x20 or o == 0x7F) and ch.isprintable():
        t |= C1_PUNCT
    return t


def _string_type(emu, info_type, text: str, out) -> int:
    values = [_ctype1(ch) if info_type == 1 else 0 for ch in text]
    emu.write(out, struct.pack(f"<{len(values)}H", *values))
    return 1


@api("GetStringTypeW", 4)
def GetStringTypeW(emu, info_type, src, n, out):
    return _string_type(emu, info_type, _wide(emu, src, n), out)


@api("GetStringTypeA", 5)
def GetStringTypeA(emu, lcid, info_type, src, n, out):
    return _string_type(emu, info_type, _narrow(emu, src, n), out)


@api("GetStringTypeExA", 5)
def GetStringTypeExA(emu, lcid, info_type, src, n, out):
    return _string_type(emu, info_type, _narrow(emu, src, n), out)


LCMAP_LOWERCASE, LCMAP_UPPERCASE = 0x100, 0x200


def _map_case(flags, text: str) -> str:
    if flags & LCMAP_UPPERCASE:
        return text.upper()
    if flags & LCMAP_LOWERCASE:
        return text.lower()
    return text


@api("LCMapStringW", 6)
def LCMapStringW(emu, lcid, flags, src, n, dst, size):
    out = _map_case(flags, _wide(emu, src, n))
    if _signed(n) == -1:
        out += "\0"
    if size:
        emu.write(dst, out[:size].encode("utf-16-le"))
    return len(out) if not size else min(len(out), size)


@api("LCMapStringA", 6)
def LCMapStringA(emu, lcid, flags, src, n, dst, size):
    out = _map_case(flags, _narrow(emu, src, n)).encode("cp1252", "replace")
    if _signed(n) == -1:
        out += b"\0"
    if size:
        emu.write(dst, out[:size])
    return len(out) if not size else min(len(out), size)


NORM_IGNORECASE = 0x1


def _compare(flags, a: str, b: str) -> int:
    if flags & NORM_IGNORECASE:
        a, b = a.lower(), b.lower()
    return 1 if a < b else 3 if a > b else 2  # CSTR_LESS_THAN, CSTR_GREATER_THAN, CSTR_EQUAL


@api("CompareStringA", 6)
def CompareStringA(emu, lcid, flags, a, na, b, nb):
    return _compare(flags, _narrow(emu, a, na), _narrow(emu, b, nb))


@api("CompareStringW", 6)
def CompareStringW(emu, lcid, flags, a, na, b, nb):
    return _compare(flags, _wide(emu, a, na), _wide(emu, b, nb))


# ----- resources --------------------------------------------------------------
# A resource handle is the address of its data in the mapped image, so
# LoadResource and LockResource return it unchanged.


def _resource_id(emu, value):
    return value if value < 0x10000 else emu.cstr(value).decode("cp1252").upper().lstrip("#")


def find_resource(emu, kind, name):
    """(address, size) of a resource of the program's own, or None. kind and name are ids or strings."""
    if not hasattr(emu.pe, "DIRECTORY_ENTRY_RESOURCE"):
        return None

    def match(entry, key):
        if isinstance(key, str) and key.isdigit():
            key = int(key)
        if isinstance(key, int):
            return entry.id == key
        return entry.name is not None and str(entry.name).upper() == key

    for k in emu.pe.DIRECTORY_ENTRY_RESOURCE.entries:
        if not match(k, kind):
            continue
        for n in k.directory.entries:
            if not match(n, name):
                continue
            lang = n.directory.entries[0]
            return emu.base + lang.data.struct.OffsetToData, lang.data.struct.Size
    return None


@api("FindResourceA", 3)
def FindResourceA(emu, module, name, kind):
    found = find_resource(emu, _resource_id(emu, kind), _resource_id(emu, name))
    if found is None:
        return 0
    emu.state.setdefault("resource_sizes", {})[found[0]] = found[1]
    return found[0]


@api("LoadResource", 2)
def LoadResource(emu, module, res):
    return res


@api("LockResource", 1)
def LockResource(emu, res):
    return res


@api("SizeofResource", 2)
def SizeofResource(emu, module, res):
    return emu.state.get("resource_sizes", {}).get(res, 0)


const("FreeResource", 1, 0)


# ----- time -----------------------------------------------------------------
# The clock is fixed, as GetLocalTime's is: 1 January 1996, 00:00, in UTC,
# which is also the local time zone.

FIXED_SYSTEMTIME = struct.pack("<8H", 1996, 1, 1, 1, 0, 0, 0, 0)
_EPOCH_1601 = 11644473600  # seconds from 1601-01-01 to 1970-01-01


def _filetime_of(st: bytes) -> int:
    import calendar

    year, month, _, day, hour, minute, second, ms = struct.unpack("<8H", st)
    seconds = calendar.timegm((year, month, day, hour, minute, second, 0, 0, 0))
    return (seconds + _EPOCH_1601) * 10_000_000 + ms * 10_000


def _systemtime_of(ft: int) -> bytes:
    import datetime

    t = datetime.datetime(1601, 1, 1) + datetime.timedelta(microseconds=ft // 10)
    return struct.pack("<8H", t.year, t.month, (t.weekday() + 1) % 7, t.day, t.hour, t.minute, t.second,
                       t.microsecond // 1000)


@api("GetSystemTime", 1)
def GetSystemTime(emu, p):
    emu.write(p, FIXED_SYSTEMTIME)


@api("GetSystemTimeAsFileTime", 1)
def GetSystemTimeAsFileTime(emu, p):
    emu.write(p, struct.pack("<Q", _filetime_of(FIXED_SYSTEMTIME)))


@api("SystemTimeToFileTime", 2)
def SystemTimeToFileTime(emu, st, ft):
    """Fails, as Windows does, for a time it can't hold: a year before 1601 or after 30827, or a month, day,
    hour, minute, second or millisecond out of range."""
    import datetime

    year, month, _, day, hour, minute, second, ms = struct.unpack("<8H", emu.read(st, 16))
    try:
        datetime.datetime(year, month, day, hour, minute, second)
    except ValueError:
        return 0
    if not 1601 <= year <= 30827 or ms > 999:
        return 0
    emu.write(ft, struct.pack("<Q", _filetime_of(emu.read(st, 16))))
    return 1


@api("FileTimeToSystemTime", 2)
def FileTimeToSystemTime(emu, ft, st):
    emu.write(st, _systemtime_of(struct.unpack("<Q", emu.read(ft, 8))[0]))
    return 1


@api("FileTimeToLocalFileTime", 2)
def FileTimeToLocalFileTime(emu, src, dst):
    emu.copy(src, dst, 8)
    return 1


@api("LocalFileTimeToFileTime", 2)
def LocalFileTimeToFileTime(emu, src, dst):
    emu.copy(src, dst, 8)
    return 1


@api("CompareFileTime", 2)
def CompareFileTime(emu, a, b):
    x, y = struct.unpack("<Q", emu.read(a, 8))[0], struct.unpack("<Q", emu.read(b, 8))[0]
    return 0xFFFFFFFF if x < y else 1 if x > y else 0


@api("GetFileTime", 4)
def GetFileTime(emu, handle, created, accessed, written):
    stamp = struct.pack("<Q", _filetime_of(FIXED_SYSTEMTIME))
    for p in (created, accessed, written):
        if p:
            emu.write(p, stamp)
    return 1


# ----- more files --------------------------------------------------------------


@api("GetFileSize", 2)
def GetFileSize(emu, handle, p_high):
    if handle not in emu.handles:
        return 0xFFFFFFFF
    if p_high:
        emu.put_u32(p_high, 0)
    return len(emu.files[emu.handles[handle][0]])


@api("GetFullPathNameA", 4)
def GetFullPathNameA(emu, name, size, buf, p_part):
    text = emu.cstr(name)
    if not (len(text) > 1 and text[1:2] == b":") and not text.startswith(b"\\\\"):
        text = b"C:\\" + text.lstrip(b"\\")
    n = _copy_out(emu, buf, size, text)
    if p_part and size > len(text):
        emu.put_u32(p_part, buf + text.rfind(b"\\") + 1)
    return n


@api("GetFileAttributesA", 1)
def GetFileAttributesA(emu, name):
    path = emu.cstr(name).decode("cp1252").upper()
    if path in emu.files:
        return 0x80  # FILE_ATTRIBUTE_NORMAL
    if any(f.startswith(path.rstrip("\\") + "\\") for f in emu.files):
        return 0x10  # FILE_ATTRIBUTE_DIRECTORY
    emu.last_error = ERROR_FILE_NOT_FOUND
    return 0xFFFFFFFF


@api("GetFileAttributesW", 1)
def GetFileAttributesW(emu, name):
    path = _wide(emu, name, 0xFFFFFFFF).upper()
    return 0x80 if path in emu.files else 0xFFFFFFFF


@api("FindFirstFileA", 2)
def FindFirstFileA(emu, pattern, data):
    emu.events.append(("FindFirstFileA", emu.cstr(pattern).decode("cp1252")))
    emu.last_error = ERROR_FILE_NOT_FOUND
    return INVALID_HANDLE_VALUE  # nothing is found: no directory is listed


const("FindNextFileA", 2, 0)
const("FindClose", 1, 1)
const("LockFile", 5, 1)
const("UnlockFile", 5, 1)


@api("DuplicateHandle", 7)
def DuplicateHandle(emu, src_process, handle, dst_process, p_handle, access, inherit, options):
    if handle in emu.handles:
        new = _open(emu, emu.handles[handle][0])
        emu.handles[new][1] = emu.handles[handle][1]
    else:
        new = handle
    emu.put_u32(p_handle, new)
    return 1


@api("GetVolumeInformationA", 8)
def GetVolumeInformationA(emu, root, name, name_size, p_serial, p_max, p_flags, fs, fs_size):
    if name and name_size:
        emu.write(name, b"\0")
    if p_serial:
        emu.put_u32(p_serial, 0x12345678)
    if p_max:
        emu.put_u32(p_max, 255)
    if p_flags:
        emu.put_u32(p_flags, 0x3)  # case-preserving, case-sensitive search
    if fs and fs_size > 4:
        emu.write(fs, b"FAT\0")
    return 1


FORMAT_MESSAGE_ALLOCATE_BUFFER = 0x100
FORMAT_MESSAGE_IGNORE_INSERTS = 0x200
FORMAT_MESSAGE_FROM_STRING = 0x400
FORMAT_MESSAGE_ARGUMENT_ARRAY = 0x2000


@api("FormatMessageA", 7)
def FormatMessageA(emu, flags, source, message, language, buf, size, args):
    """Only messages given as a string (FORMAT_MESSAGE_FROM_STRING): there is no system message table.
    Inserts are %1 to %99, each optionally with a printf format (%1!d!), taken from a va_list or, with
    FORMAT_MESSAGE_ARGUMENT_ARRAY, an array; %0 ends the message, %% is %, %n a new line."""
    import re

    emu.events.append(("FormatMessageA", (flags, message)))
    if not flags & FORMAT_MESSAGE_FROM_STRING:
        return 0
    text = emu.cstr(source)
    if args and not flags & FORMAT_MESSAGE_ARGUMENT_ARRAY:
        args = emu.u32(args)  # a pointer to a va_list

    def insert(m):
        if m.group(0) == b"%%":
            return b"%"
        if m.group(0) == b"%n":
            return b"\r\n"
        if flags & FORMAT_MESSAGE_IGNORE_INSERTS or not args:
            return m.group(0)
        number = int(m.group(1))
        spec = m.group(2) or b"s"
        from .user32 import _format

        return _format(emu, b"%" + spec, args + 4 * (number - 1))

    out = re.sub(rb"%%|%n|%([1-9][0-9]?)(?:!([^!]*)!)?", insert, text)
    out = out.split(b"%0", 1)[0]
    if flags & FORMAT_MESSAGE_ALLOCATE_BUFFER:
        block = emu.alloc(max(len(out) + 1, size))
        emu.write(block, out + b"\0")
        emu.put_u32(buf, block)
    else:
        if len(out) + 1 > size:
            return 0
        emu.write(buf, out + b"\0")
    return len(out)


@api("GetDateFormatA", 6)
def GetDateFormatA(emu, lcid, flags, p_date, fmt, buf, size):
    """US English dates: the short form (M/d/yy) unless DATE_LONGDATE (2), "dddd, MMMM dd, yyyy"."""
    import datetime

    year, month, _, day = struct.unpack("<4H", emu.read(p_date, 8)) if p_date else (1996, 1, 0, 1)
    d = datetime.date(year, month, day)
    if fmt:
        text = _date_picture(emu.cstr(fmt).decode("cp1252"), d)
    elif flags & 2:
        text = d.strftime("%A, %B %d, %Y")
    else:
        text = f"{d.month}/{d.day}/{d.year % 100:02d}"
    out = text.encode("cp1252")
    if size == 0:
        return len(out) + 1
    if len(out) + 1 > size:
        return 0
    emu.write(buf, out + b"\0")
    return len(out) + 1


def _date_picture(picture: str, d) -> str:
    import re

    names = {"dddd": d.strftime("%A"), "ddd": d.strftime("%a"), "dd": f"{d.day:02d}", "d": str(d.day),
             "MMMM": d.strftime("%B"), "MMM": d.strftime("%b"), "MM": f"{d.month:02d}", "M": str(d.month),
             "yyyy": f"{d.year:04d}", "yy": f"{d.year % 100:02d}", "y": str(d.year % 10)}
    return re.sub(r"dddd|ddd|dd|d|MMMM|MMM|MM|M|yyyy|yy|y|'[^']*'",
                  lambda m: m.group(0)[1:-1] if m.group(0).startswith("'") else names[m.group(0)], picture)


OF_EXIST = 0x4000


@api("OpenFile", 3)
def OpenFile(emu, name, p_ofstruct, style):
    """OpenFile on the virtual disk: OF_EXIST only checks that the file is there."""
    path = emu.cstr(name).decode("cp1252").upper()
    emu.events.append(("OpenFile", path, style))
    if path not in emu.files:
        emu.last_error = ERROR_FILE_NOT_FOUND
        return HFILE_ERROR
    if p_ofstruct:
        emu.write(p_ofstruct + 8, path.encode("cp1252")[:127] + b"\0")  # OFSTRUCT.szPathName
    if style & OF_EXIST:
        return 1
    return _open(emu, path)


# ----- WinMM, loaded at run time to play sounds -----------------------------------------------------------


def _sounds(emu) -> list:
    return emu.state.setdefault("sounds_played", [])


def _snd_play_sound(emu, sound, flags):
    _sounds(emu).append((emu.cstr(sound).decode("cp1252") if sound else None, flags))
    return 1


def _play_sound(emu, sound, module, flags):
    _sounds(emu).append((emu.cstr(sound).decode("cp1252") if sound and sound >= 0x10000 else sound, flags))
    return 1


FAKE_MODULES["WINMM.DLL"] = {"sndPlaySoundA": (_snd_play_sound, 2), "PlaySoundA": (_play_sound, 3),
                             "sndPlaySound": (_snd_play_sound, 2), "PlaySound": (_play_sound, 3)}


# ----- WMSUI32, the Exchange client's mail UI, loaded at run time to open a message -----------------------------


def _wmsui32_15(emu, *args):
    """Ordinal 15, which RULESWIZ.DLL calls to open a message from the New Item Alert window. Its twelve arguments
    are recorded in events, and it succeeds without showing anything."""
    emu.events.append(("WMSUI32#15", args))
    return 0


FAKE_MODULES["WMSUI32.DLL"] = {15: (_wmsui32_15, 12)}

