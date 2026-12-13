"""KERNEL for a 16-bit program (`win16`): task start-up, global and local memory, files (through OpenFile, the
`_l` calls and DOS's int 21h), profiles, atoms and strings.

Files live in `w.files`, keyed by upper-case path, as in the 32-bit harness, so a run never touches the disk. Profiles
are INI text in those files (`C:\\WINDOWS\\WIN.INI`, and a private profile by its path, in the Windows directory if it
has none), read and written as Windows does.
"""

from __future__ import annotations

import re
import struct
from typing import List, Optional

from .emu import EmuError
from .win16 import GMEM_FIXED, GMEM_MOVEABLE, Win16, api16, const16

WINDOWS_DIR = b"C:\\WINDOWS"
SYSTEM_DIR = b"C:\\WINDOWS\\SYSTEM"
CURRENT_DIR = b"C:\\OPW"
ENVIRONMENT = [b"PATH=C:\\WINDOWS;C:\\DOS", b"TEMP=C:\\TEMP", b"COMSPEC=C:\\COMMAND.COM"]
# The WIN.INI a task finds when the harness gives none: the [intl] section Windows 3.1 Setup writes for the United
# States. Programs read their number, currency and date formats from it (Org Plus for Windows 3.0's amount fields do).
WIN_INI = b"""[windows]
spooler=yes
DoubleClickSpeed=452
CursorBlinkRate=530

[intl]
sLanguage=enu
sCountry=United States
iCountry=1
iDate=0
iTime=0
iTLZero=0
iCurrency=0
iCurrDigits=2
iNegCurr=0
iLzero=0
iDigits=2
iMeasure=1
s1159=AM
s2359=PM
sCurrency=$
sThousand=,
sDecimal=.
sDate=/
sTime=:
sList=,
sShortDate=M/d/yy
sLongDate=dddd, MMMM dd, yyyy
"""


def _state(w: Win16) -> dict:
    st = w.state.get("kernel")
    if st is None:
        st = w.state["kernel"] = {"atoms": {}, "next_atom": 0xC000,
                                  "handles": {}, "next_file": 5, "temp": 0}
    return st


# ----- task start-up --------------------------------------------------------------


def make_psp(w: Win16) -> int:
    """The task's program segment prefix and its environment, as fixed blocks; returns the PSP's selector."""
    env = b"".join(e + b"\0" for e in ENVIRONMENT) + b"\0" + struct.pack("<H", 1) + w.module_path + b"\0"
    env_sel = w.global_alloc(len(env), GMEM_FIXED, owner="environment")
    w.write(w.base_of(env_sel), env)
    psp = w.global_alloc(0x100, GMEM_FIXED, owner="PSP")
    data = bytearray(0x100)
    data[0:2] = b"\xCD\x20"
    struct.pack_into("<H", data, 0x2C, env_sel)
    tail = w.command_line[:126]
    data[0x80] = len(tail)
    data[0x81:0x81 + len(tail)] = tail
    data[0x81 + len(tail)] = 0x0D
    w.write(w.base_of(psp), bytes(data))
    w.state["environment"] = env_sel
    return psp


def write_instance_header(w: Win16) -> None:
    """The task's instance header at the start of DGROUP, as InitTask leaves it: the local heap, then the stack's
    top (lowest address), its lowest point so far and its bottom."""
    main = w.main
    data_alloc = main.stack_top - main.stack_size
    header = struct.pack("<H I HH HHH", 0, 0, main.heap_start, 0, data_alloc, main.stack_top, main.stack_top)
    w.write(w.ds_base, header)


@api16("KERNEL", "InitTask", None, ret="")
def InitTask(w: Win16, sp):
    """Register-based: returns AX=1, BX the command line's offset in the PSP, CX the stack limit, DX nCmdShow,
    ES the PSP, SI hPrevInstance, DI hInstance. Fills DGROUP's instance header as Windows does."""
    write_instance_header(w)
    for name, value in {"ax": 1, "bx": 0x81, "cx": w.stack_top - w.stack_size, "dx": w.show_command, "es": w.psp,
                        "si": 0, "di": w.instance}.items():
        w.set_reg(name, value)
    return None


const16("KERNEL", "WaitEvent", "w", 0)
const16("KERNEL", "SetErrorMode", "w", 0)
const16("KERNEL", "SetHandleCount", "w", 20)
const16("KERNEL", "GetWinFlags", "", 0x0429, ret="l")
const16("KERNEL", "GetFreeSpace", "w", 0x00F00000, ret="l")
api16("KERNEL", "GetVersion", "", ret="l")(lambda w: 0x0616_0A03)  # Windows 3.10 on MS-DOS 6.22


@api16("KERNEL", "GetDOSEnvironment", "", ret="l")
def GetDOSEnvironment(w):
    return w.far(w.state["environment"])


@api16("KERNEL", "FatalExit", "w")
def FatalExit(w, code):
    raise EmuError("fatal-exit", f"FatalExit({code})", 0)


@api16("KERNEL", "FatalAppExit", "wp")
def FatalAppExit(w, action, text):
    raise EmuError("fatal-exit", f"FatalAppExit: {w.far_cstr(text).decode('cp1252')}", 0)


# ----- modules -------------------------------------------------------------------
# The program and the libraries loaded from the disk are real modules (`Win16.load_module`); Windows's own modules
# answer in Python, and have handles that are never dereferenced.


def system_handle(name: str) -> int:
    from .win16 import SYSTEM_MODULES

    return 0x0100 + 8 * SYSTEM_MODULES.index(name) + 7 if name in SYSTEM_MODULES else 0


def module_handle(w: Win16, name: bytes) -> int:
    """A loaded module by its module name, or by its file's name (OPW.EXE's module is ORGPLUS)."""
    base = name.upper().rsplit(b"\\", 1)[-1].split(b".")[0].decode("latin-1")
    module = w.modules.get(base) or next(
        (m for m in w.modules.values() if m.path.upper().rsplit(b"\\", 1)[-1].split(b".")[0].decode("latin-1") == base),
        None)
    return module.handle if module else system_handle(base)


@api16("KERNEL", "GetModuleHandle", "p")
def GetModuleHandle(w, name):
    return module_handle(w, w.far_cstr(name)) if name >> 16 else 0


@api16("KERNEL", "GetModuleUsage", "w")
def GetModuleUsage(w, handle):
    module = w.module_of(handle)
    return module.usage if module else 0


@api16("KERNEL", "GetModuleFileName", "wps", ret="s")
def GetModuleFileName(w, handle, buf, size):
    module = w.module_of(handle) if handle else w.main
    path = module.path if module else b"C:\\WINDOWS\\SYSTEM\\" + _system_name(handle) + b".DLL"
    return copy_out(w, buf, size, path)


def _system_name(handle: int) -> bytes:
    from .win16 import SYSTEM_MODULES

    for name in SYSTEM_MODULES:
        if system_handle(name) == handle:
            return name.encode("latin-1")
    return b"UNKNOWN"


@api16("KERNEL", "LoadLibrary", "p")
def LoadLibrary(w, name):
    """Load a library from the disk, running its start-up, and return its instance; Windows's own modules answer
    with their handles. A file that isn't there is error 2."""
    text = w.far_cstr(name)
    base = text.upper().rsplit(b"\\", 1)[-1].split(b".")[0].decode("latin-1")
    handle = system_handle(base)
    if not handle:
        module = w.load_library(text)
        handle = module.instance if module else 2
    w.events.append(("LoadLibrary", text.decode("cp1252"), handle))
    return handle


@api16("KERNEL", "FreeLibrary", "w", ret="")
def FreeLibrary(w, handle):
    """Counts a use off; the last unloads the library (`Win16.free_module`)."""
    module = w.module_of(handle)
    if module is not None and module.library and module.usage > 0:
        w.free_module(module)


@api16("KERNEL", "GetProcAddress", "wp", ret="l")
def GetProcAddress(w, handle, name):
    label = w.far_cstr(name).decode("latin-1") if name >> 16 else f"#{name & 0xFFFF}"
    module = w.module_of(handle)
    if module is not None:
        found = module.entry_point(label)
        if found is not None:
            return w.far(module.selectors[found[0]], found[1])
    else:
        prefix = _system_name(handle).decode("latin-1") + "."
        full = next((name for name in w.handlers  # Windows matches export names without case
                     if name.startswith(prefix) and name[len(prefix):].upper() == label.upper()), None)
        if full is not None:
            return w.thunk(full)
    w.events.append(("GetProcAddress", handle, label))
    return 0


const16("KERNEL", "GetCurrentTask", "", 0x0FA7)  # a task handle: never dereferenced


# ----- resources ---------------------------------------------------------------------
# FindResource gives a small handle for (module, type, name); LoadResource copies the resource into a global block,
# whose selector LockResource gives, as Windows does for a resource segment.


@api16("KERNEL", "FindResource", "wpp")
def FindResource(w, inst, name, kind):
    data = w.resource(inst, kind & 0xFFFF if kind >> 16 == 0 else w.far_cstr(kind).decode("latin-1").upper(), name)
    if data is None:
        w.events.append(("FindResource", inst, name, kind))
        return 0
    found = _state(w).setdefault("found_resources", [])
    found.append(data)
    return 0x0F00 + 4 * len(found)  # never dereferenced


@api16("KERNEL", "LoadResource", "ww")
def LoadResource(w, inst, info):
    found = _state(w).get("found_resources", [])
    index = (info - 0x0F00) // 4 - 1
    if not 0 <= index < len(found):
        return 0
    data = found[index]
    handle = w.global_alloc(max(len(data), 1), GMEM_MOVEABLE, owner="resource")
    w.write(w.base_of(handle | 1), data)
    return handle


@api16("KERNEL", "LockResource", "w", ret="l")
def LockResource(w, handle):
    return w.far(handle | 1) if handle else 0


@api16("KERNEL", "FreeResource", "w")
def FreeResource(w, handle):
    w.global_free(handle)
    return 0


@api16("KERNEL", "MakeProcInstance", "pw", ret="l")
def MakeProcInstance(w, proc, instance):
    """The procedure itself: callbacks are entered with DS = DGROUP, which is what the instance thunk would load."""
    return proc


const16("KERNEL", "FreeProcInstance", "p", 0, ret="")


@api16("KERNEL", "WinExec", "pw")
def WinExec(w, command, show):
    w.events.append(("WinExec", w.far_cstr(command).decode("cp1252")))
    return 2  # file not found


# ----- global memory -------------------------------------------------------------


@api16("KERNEL", "GlobalAlloc", "wl")
def GlobalAlloc(w, flags, size):
    if size > 0xFF0000:
        return 0
    return w.global_alloc(size, flags & (GMEM_MOVEABLE | 0x100), owner="GlobalAlloc")


@api16("KERNEL", "GlobalReAlloc", "wlw")
def GlobalReAlloc(w, handle, size, flags):
    return w.global_realloc(handle, size, flags)


@api16("KERNEL", "GlobalFree", "w")
def GlobalFree(w, handle):
    return w.global_free(handle)


@api16("KERNEL", "GlobalLock", "w", ret="l")
def GlobalLock(w, handle):
    block = w.block(handle)
    if block is None:
        return 0
    block.locks += 1
    return w.far(block.selector)


@api16("KERNEL", "GlobalUnlock", "w")
def GlobalUnlock(w, handle):
    block = w.block(handle)
    if block is None:
        return 0
    block.locks = max(block.locks - 1, 0)
    return int(block.locks > 0)


@api16("KERNEL", "GlobalSize", "w", ret="l")
def GlobalSize(w, handle):
    block = w.block(handle)
    return block.size if block else 0  # Windows reports the size rounded to 16, but the program asks for its own


@api16("KERNEL", "GlobalHandle", "w", ret="l")
def GlobalHandle(w, selector):
    block = w.block(selector)
    return (block.selector << 16) | block.handle if block else 0


@api16("KERNEL", "GlobalFlags", "w")
def GlobalFlags(w, handle):
    block = w.block(handle)
    if block is None:
        return 0
    return (block.locks & 0xFF) | (0x100 if block.flags & 0x100 else 0)


@api16("KERNEL", "LockSegment", "w")
def LockSegment(w, selector):
    return selector


@api16("KERNEL", "UnlockSegment", "w")
def UnlockSegment(w, selector):
    return selector


const16("KERNEL", "GlobalNotify", "p", 0, ret="")


# ----- the local heap ---------------------------------------------------------------
# Each module's in its own DGROUP: after the stack in the program's, after the static data in a library's (or where
# LocalInit puts it). LocalAlloc works in the heap of the module whose data DS is, as Windows's does. Blocks are fixed:
# their handle is their offset (OPW never locks one). Freed blocks are reused first-fit, and every block is zeroed, so
# runs are reproducible.


def _heap(w: Win16, module) -> dict:
    heaps = _state(w).setdefault("heaps", {})
    heap = heaps.get(module.name)
    if heap is None:
        heap = heaps[module.name] = {"blocks": {}, "free": [], "top": module.heap_start + 4}
    return heap


def local_alloc(w: Win16, size: int, flags: int = 0x40, module=None) -> int:
    module = module or w.current_module()
    heap = _heap(w, module)
    size = max((size + 3) & ~3, 4)
    for i, (offset, free) in enumerate(heap["free"]):
        if free >= size:
            heap["free"][i:i + 1] = [(offset + size, free - size)] if free > size else []
            break
    else:
        offset = heap["top"]
        if offset + size > module.heap_end:
            return 0
        heap["top"] = offset + size
    heap["blocks"][offset] = size
    w.write(w.near(offset, module), bytes(size))
    return offset


def local_free(w: Win16, offset: int, module=None) -> None:
    heap = _heap(w, module or w.current_module())
    size = heap["blocks"].pop(offset, None)
    if size is None:
        return
    heap["free"].append((offset, size))
    heap["free"].sort()
    merged: List = []
    for o, s in heap["free"]:
        if merged and merged[-1][0] + merged[-1][1] == o:
            merged[-1] = (merged[-1][0], merged[-1][1] + s)
        else:
            merged.append((o, s))
    heap["free"] = merged


@api16("KERNEL", "LocalInit", "www")
def LocalInit(w, segment, start, end):
    """A heap from start to end in a module's DGROUP; a start of 0 puts it after the module's static data and its
    end `end` bytes on. Returns nonzero."""
    module = w.module_of(segment) or w.current_module()
    if start == 0:
        start, end = module.heap_start, module.heap_start + end
    module.heap_start, module.heap_end = start, min(max(end, start + 4), 0xFFF0)
    _state(w).setdefault("heaps", {}).pop(module.name, None)
    return 1


@api16("KERNEL", "LocalAlloc", "ww")
def LocalAlloc(w, flags, size):
    return local_alloc(w, size, flags)


@api16("KERNEL", "LocalFree", "w")
def LocalFree(w, handle):
    local_free(w, handle)
    return 0


@api16("KERNEL", "LocalSize", "w")
def LocalSize(w, handle):
    return _heap(w, w.current_module())["blocks"].get(handle, 0)


@api16("KERNEL", "LocalReAlloc", "www")
def LocalReAlloc(w, handle, size, flags):
    module = w.current_module()
    old = _heap(w, module)["blocks"].get(handle)
    if old is None:
        return 0
    if (size + 3) & ~3 <= old:
        return handle
    data = w.read(w.near(handle, module), old)
    new = local_alloc(w, size, flags, module)
    if not new:
        return 0
    w.write(w.near(new, module), data)
    local_free(w, handle, module)
    return new


# ----- strings ---------------------------------------------------------------------


def copy_out(w: Win16, buf: int, size: int, text: bytes) -> int:
    """Copy text into a far buffer of `size` bytes, NUL-terminated and cut to fit; returns the length copied."""
    if size <= 0:
        return 0
    text = text[:size - 1]
    w.write(w.lin(buf), text + b"\0")
    return len(text)


@api16("KERNEL", "lstrlen", "p", ret="s")
def lstrlen(w, p):
    return len(w.far_cstr(p)) if p >> 16 else 0


@api16("KERNEL", "lstrcpy", "pp", ret="l")
def lstrcpy(w, dst, src):
    w.write(w.lin(dst), w.far_cstr(src) + b"\0")
    return dst


@api16("KERNEL", "lstrcat", "pp", ret="l")
def lstrcat(w, dst, src):
    start = w.lin(dst)
    w.write(start + len(w.cstr(start)), w.far_cstr(src) + b"\0")
    return dst


# ----- atoms -----------------------------------------------------------------------


def add_atom(w: Win16, name: bytes, table: str = "atoms") -> int:
    if name.startswith(b"#") and name[1:].isdigit():
        return int(name[1:])
    st = _state(w)
    atoms = st.setdefault(table, {})
    for atom, (text, count) in atoms.items():
        if text.upper() == name.upper():
            atoms[atom] = (text, count + 1)
            return atom
    atom = st["next_atom"]
    st["next_atom"] += 1
    atoms[atom] = (name, 1)
    return atom


def atom_name(w: Win16, atom: int, table: str = "atoms") -> Optional[bytes]:
    if atom < 0xC000:
        return b"#%d" % atom
    entry = _state(w).setdefault(table, {}).get(atom)
    return entry[0] if entry else None


def delete_atom(w: Win16, atom: int, table: str = "atoms") -> int:
    atoms = _state(w).setdefault(table, {})
    if atom in atoms:
        text, count = atoms[atom]
        if count > 1:
            atoms[atom] = (text, count - 1)
        else:
            del atoms[atom]
        return 0
    return atom


@api16("KERNEL", "AddAtom", "p")
def AddAtom(w, name):
    return add_atom(w, w.far_cstr(name)) if name >> 16 else name & 0xFFFF


@api16("KERNEL", "DeleteAtom", "w")
def DeleteAtom(w, atom):
    return delete_atom(w, atom)


@api16("KERNEL", "GetAtomName", "wps")
def GetAtomName(w, atom, buf, size):
    name = atom_name(w, atom)
    return copy_out(w, buf, size, name) if name is not None else 0


# ----- files ------------------------------------------------------------------------


def current_dir(w: Win16) -> bytes:
    """The current directory, which chdir (int 21h 3Bh) changes: the program's to start with."""
    return _state(w).get("cwd", CURRENT_DIR)


def is_directory(w: Win16, path: str) -> bool:
    """A directory exists if it is the root or one of Windows's, or holds a file."""
    if path in ("C:\\", full_path(WINDOWS_DIR), full_path(SYSTEM_DIR), "C:\\TEMP", full_path(CURRENT_DIR)):
        return True
    prefix = path.rstrip("\\") + "\\"
    return any(name.startswith(prefix) for name in w.files)


def full_path(name: bytes, cwd: bytes = CURRENT_DIR) -> str:
    """A path as the virtual file system keys it: absolute, upper case; a relative one is in `cwd`."""
    text = name.decode("cp1252").replace("/", "\\")
    if len(text) < 2 or text[1] != ":":
        text = cwd.decode("cp1252") + "\\" + text if not text.startswith("\\") else "C:" + text
    parts: List[str] = []
    for part in text[2:].split("\\"):
        if part in ("", "."):
            continue
        if part == "..":
            if parts:
                parts.pop()
            continue
        parts.append(part)
    return (text[:2] + "\\" + "\\".join(parts)).upper()


def open_file(w: Win16, path: str, mode: int, create: bool = False) -> int:
    """A DOS file handle for a virtual file, or -1 if it doesn't exist."""
    if create:
        w.files[path] = bytearray()
    elif path not in w.files:
        return -1
    st = _state(w)
    handle = st["next_file"]
    while handle in st["handles"]:
        handle += 1
    st["handles"][handle] = [path, 0, mode]
    w.events.append(("open", path, mode, create))
    return handle


def _file(w: Win16, handle: int):
    entry = _state(w)["handles"].get(handle)
    if entry is None:
        raise EmuError("bad-file", f"file handle {handle} isn't open", 0)
    return entry


def read_file(w: Win16, handle: int, addr: int, count: int) -> int:
    entry = _file(w, handle)
    data = w.files[entry[0]]
    chunk = bytes(data[entry[1]:entry[1] + count])
    w.write(addr, chunk)
    entry[1] += len(chunk)
    return len(chunk)


def write_file(w: Win16, handle: int, addr: int, count: int) -> int:
    entry = _file(w, handle)
    data = w.files[entry[0]]
    if count == 0:  # DOS truncates at the position
        del data[entry[1]:]
        return 0
    chunk = w.read(addr, count)
    if entry[1] > len(data):
        data.extend(bytes(entry[1] - len(data)))
    data[entry[1]:entry[1] + count] = chunk
    entry[1] += count
    return count


def seek_file(w: Win16, handle: int, offset: int, origin: int) -> int:
    entry = _file(w, handle)
    base = (0, entry[1], len(w.files[entry[0]]))[origin]
    entry[1] = max(base + offset, 0)
    return entry[1]


def close_file(w: Win16, handle: int) -> int:
    if _state(w)["handles"].pop(handle, None) is None:
        return -1
    return 0


OF_READ, OF_WRITE, OF_READWRITE = 0, 1, 2
OF_PARSE, OF_DELETE, OF_VERIFY, OF_CANCEL, OF_CREATE, OF_PROMPT, OF_EXIST, OF_REOPEN = (
    0x100, 0x200, 0x400, 0x800, 0x1000, 0x2000, 0x4000, 0x8000)


@api16("KERNEL", "OpenFile", "ppw", ret="s")
def OpenFile(w, name, ofstruct, style):
    """OFSTRUCT: cBytes, fFixedDisk, nErrCode, 4 reserved bytes, szPathName[128]."""
    of = w.lin(ofstruct)
    text = w.cstr(of + 8) if style & OF_REOPEN else w.far_cstr(name)
    path = full_path(text, current_dir(w))

    def result(error: int, handle: int) -> int:
        w.write(of, struct.pack("<BBH4s", 136, 1, error, b"\0" * 4) + path.encode("cp1252")[:127] + b"\0")
        return handle

    if style & OF_PARSE:
        return result(0, 0)
    if style & OF_DELETE:
        if path in w.files:
            del w.files[path]
            return result(0, 1)
        return result(2, -1)
    if style & OF_CREATE:
        handle = open_file(w, path, style & 3, create=True)
    else:
        handle = open_file(w, path, style & 3)
    if handle < 0:
        return result(2, -1)  # file not found
    if style & OF_EXIST:
        close_file(w, handle)
        return result(0, 1)
    return result(0, handle)


@api16("KERNEL", "_lclose", "w", ret="s")
def _lclose(w, handle):
    return close_file(w, handle)


@api16("KERNEL", "_lread", "wpw")
def _lread(w, handle, buf, count):
    return read_file(w, handle, w.lin(buf), count)


@api16("KERNEL", "_lwrite", "wpw")
def _lwrite(w, handle, buf, count):
    return write_file(w, handle, w.lin(buf) if count else 0, count)


@api16("KERNEL", "_llseek", "wis", ret="l")
def _llseek(w, handle, offset, origin):
    return seek_file(w, handle, offset, origin)


@api16("KERNEL", "GetTempFileName", "wpwp", ret="s")
def GetTempFileName(w, drive, prefix, unique, buf):
    st = _state(w)
    st["temp"] += 1
    number = unique or st["temp"]
    name = b"C:\\TEMP\\~" + w.far_cstr(prefix)[:3] + b"%04X.TMP" % number
    w.write(w.lin(buf), name + b"\0")
    if not unique:
        w.files[full_path(name, current_dir(w))] = bytearray()
    return number


@api16("KERNEL", "GetWindowsDirectory", "pw")
def GetWindowsDirectory(w, buf, size):
    return copy_out(w, buf, size, WINDOWS_DIR)


@api16("KERNEL", "GetSystemDirectory", "pw")
def GetSystemDirectory(w, buf, size):
    return copy_out(w, buf, size, SYSTEM_DIR)


# ----- DOS: int 21h and DOS3Call ---------------------------------------------------


def _set_carry(w: Win16, error: Optional[int]) -> None:
    flags = w.reg("eflags")
    if error is None:
        w.set_reg("eflags", flags & ~1)
    else:
        w.set_reg("eflags", flags | 1)
        w.set_reg("ax", error)


def _ds_dx(w: Win16) -> int:
    return w.base_of(w.reg("ds")) + w.reg("dx")


def _dos_pattern(pattern: str) -> "re.Pattern":
    """A DOS wildcard as 8.3 names match it: `*` takes the rest of the name or extension, `?` one character or
    none at its end, and a name without a dot matches one with an empty extension."""
    name, _, ext = pattern.partition(".")

    def part(text: str) -> str:
        out = ""
        for c in text:
            if c == "*":
                return out + "[^.]*"
            out += "[^.]?" if c == "?" else re.escape(c)
        return out

    return re.compile(part(name) + (r"(\." + part(ext) + ")?" if ext in ("", "*") else r"\." + part(ext)) + "$")


def _find(w: Win16, first: bool) -> Optional[int]:
    """Find first (DS:DX a path with wildcards, CX attributes) and find next, through the DTA: its first 21 bytes
    are DOS's own, here the search's number; then the attribute, time, date, size and name of the file found.
    Only files are found (no directories or volume labels). Errors: 2 no such path, 18 no more files."""
    st = _state(w)
    dta = st.get("dta") or (w.psp << 16 | 0x80)
    at = w.lin(dta)
    searches = st.setdefault("searches", [])
    if first:
        path = full_path(w.cstr(_ds_dx(w)), current_dir(w))
        directory, _, pattern = path.rpartition("\\")
        match = _dos_pattern(pattern)
        names = sorted(name for name in w.files if name.rpartition("\\")[0] == directory
                       and match.match(name.rpartition("\\")[2]))
        searches.append(names)
        number = len(searches) - 1
        w.write(at, struct.pack("<I", number) + bytes(17))
    else:
        number = struct.unpack("<I", w.read(at, 4))[0]
        if number >= len(searches):
            return 18
    names = searches[number]
    if not names:
        return 18 if not first else 2
    name = names.pop(0)
    short = name.rpartition("\\")[2].encode("latin-1")[:12]
    w.write(at + 0x15, struct.pack("<BHHI", 0x20, 0x6000, 0x1D90, len(w.files[name])) + short + bytes(13 - len(short)))
    return None


def dos(w: Win16) -> None:
    """The int 21h functions a Windows program's C runtime uses."""
    ah, al = w.reg("ah"), w.reg("al")
    error: Optional[int] = None
    if ah == 0x30:  # version: MS-DOS 6.22
        w.set_reg("ax", 0x1606)
        w.set_reg("bx", 0)
        w.set_reg("cx", 0)
        return
    if ah == 0x35:  # get interrupt vector
        w.set_reg("es", 0)
        w.set_reg("bx", 0)
        return
    if ah == 0x25:  # set interrupt vector
        return
    if ah == 0x19:  # current drive: C
        w.set_reg("al", 2)
        return
    if ah == 0x0E:
        w.set_reg("al", 26)
        return
    if ah == 0x47:  # current directory, without the drive
        w.write(w.base_of(w.reg("ds")) + w.reg("si"), current_dir(w)[3:] + b"\0")
        _set_carry(w, None)
        return
    if ah == 0x3B:  # change directory: error 3 if there is none
        path = full_path(w.cstr(_ds_dx(w)), current_dir(w))
        if is_directory(w, path):
            _state(w)["cwd"] = path.rstrip("\\").encode("cp1252") if len(path) > 3 else path.encode("cp1252")
            _set_carry(w, None)
        else:
            _set_carry(w, 3)
        return
    if ah == 0x3D:  # open
        handle = open_file(w, full_path(w.cstr(_ds_dx(w)), current_dir(w)), al & 3)
        error = None if handle >= 0 else 2
        if handle >= 0:
            w.set_reg("ax", handle)
    elif ah == 0x3C or (ah == 0x5B):  # create
        path = full_path(w.cstr(_ds_dx(w)), current_dir(w))
        if ah == 0x5B and path in w.files:
            error = 80
        else:
            w.set_reg("ax", open_file(w, path, 2, create=True))
    elif ah == 0x3E:  # close
        error = None if close_file(w, w.reg("bx")) == 0 else 6
    elif ah == 0x3F:  # read
        w.set_reg("ax", read_file(w, w.reg("bx"), _ds_dx(w), w.reg("cx")))
    elif ah == 0x40:  # write
        w.set_reg("ax", write_file(w, w.reg("bx"), _ds_dx(w), w.reg("cx")))
    elif ah == 0x42:  # seek
        offset = (w.reg("cx") << 16) | w.reg("dx")
        if offset & 0x80000000:
            offset -= 1 << 32
        position = seek_file(w, w.reg("bx"), offset, al)
        w.set_reg("ax", position & 0xFFFF)
        w.set_reg("dx", position >> 16)
    elif ah == 0x44:  # ioctl
        if al == 0:  # device information: 0-4 are devices, the rest disk files
            handle = w.reg("bx")
            w.set_reg("dx", 0x80D3 if handle <= 4 else 0x0002)
        elif al == 8:
            w.set_reg("ax", 1)  # not removable
        else:
            error = 1
    elif ah == 0x41:  # delete
        path = full_path(w.cstr(_ds_dx(w)), current_dir(w))
        error = None if w.files.pop(path, None) is not None else 2
    elif ah == 0x43:  # attributes
        path = full_path(w.cstr(_ds_dx(w)), current_dir(w))
        if path in w.files:
            w.set_reg("cx", 0x20)
        else:
            error = 2
    elif ah == 0x56:  # rename
        old = full_path(w.cstr(_ds_dx(w)), current_dir(w))
        new = full_path(w.cstr(w.base_of(w.reg("es")) + w.reg("di")), current_dir(w))
        if old in w.files:
            w.files[new] = w.files.pop(old)
        else:
            error = 2
    elif ah == 0x2A:  # date: Friday 16 December 1994, the program's own date
        w.set_reg("cx", 1994)
        w.set_reg("dx", 0x0C10)
        w.set_reg("al", 5)
        return
    elif ah == 0x2C:  # time: noon
        w.set_reg("cx", 0x0C00)
        w.set_reg("dx", 0)
        return
    elif ah == 0x1A:  # set the disk transfer area
        _state(w)["dta"] = (w.reg("ds") << 16) | w.reg("dx")
        return
    elif ah == 0x2F:  # get it: the PSP's command tail until set
        dta = _state(w).get("dta") or (w.psp << 16 | 0x80)
        w.set_reg("es", dta >> 16)
        w.set_reg("bx", dta & 0xFFFF)
        return
    elif ah in (0x4E, 0x4F):  # find first, find next: AX is 0 when found (C runtimes return it as it is)
        error = _find(w, ah == 0x4E)
        if error is None:
            w.set_reg("ax", 0)
    elif ah == 0x67:  # set handle count
        pass
    elif ah == 0x4C:
        raise EmuError("exit", f"the program exited with code {al}", 0)
    else:
        raise EmuError("dos", f"int 21h function {ah:#04x} (al {al:#04x}) isn't emulated", 0)
    _set_carry(w, error)


@api16("KERNEL", "DOS3Call", None, ret="")
def DOS3Call(w, sp):
    dos(w)
    return None


# ----- profiles -----------------------------------------------------------------------


def _profile_path(w: Win16, file: Optional[int]) -> str:
    if file is None:
        return full_path(WINDOWS_DIR + b"\\WIN.INI")
    name = w.far_cstr(file)
    if b"\\" not in name and b":" not in name:
        name = WINDOWS_DIR + b"\\" + name
    return full_path(name, current_dir(w))


def _parse_ini(text: bytes) -> List[List]:
    """[[section, [[key, value], ...]], ...] in file order."""
    sections: List[List] = []
    for line in text.replace(b"\r", b"").split(b"\n"):
        line = line.strip()
        if line.startswith(b"[") and b"]" in line:
            sections.append([line[1:line.index(b"]")], []])
        elif b"=" in line and sections and not line.startswith(b";"):
            key, value = line.split(b"=", 1)
            sections[-1][1].append([key.strip(), value.strip()])
    return sections


def _write_ini(sections) -> bytes:
    out = []
    for name, entries in sections:
        out.append(b"[" + name + b"]")
        out += [key + b"=" + value for key, value in entries]
        out.append(b"")
    return b"\r\n".join(out)


def profile_get(w: Win16, path: str, app: Optional[bytes], key: Optional[bytes]):
    """The value, or the list of keys (key None) or sections (app None); None if absent."""
    sections = _parse_ini(bytes(w.files.get(path, b"")))
    if app is None:
        return [name for name, _ in sections]
    for name, entries in sections:
        if name.upper() == app.upper():
            if key is None:
                return [k for k, _ in entries]
            for k, value in entries:
                if k.upper() == key.upper():
                    return value
    return None


def profile_set(w: Win16, path: str, app: bytes, key: Optional[bytes], value: Optional[bytes]) -> None:
    sections = _parse_ini(bytes(w.files.get(path, b"")))
    for section in sections:
        if section[0].upper() == app.upper():
            break
    else:
        if key is None or value is None:
            return
        section = [app, []]
        sections.append(section)
    if key is None:
        sections.remove(section)
    else:
        entries = section[1]
        for entry in entries:
            if entry[0].upper() == key.upper():
                if value is None:
                    entries.remove(entry)
                else:
                    entry[1] = value
                break
        else:
            if value is not None:
                entries.append([key, value])
    w.files[path] = bytearray(_write_ini(sections))


def _get_string(w, app, key, default, buf, size, file):
    path = _profile_path(w, file)
    app_text = w.far_cstr(app) if app >> 16 else None
    key_text = w.far_cstr(key) if key >> 16 and app_text is not None else None
    value = profile_get(w, path, app_text, key_text)
    if isinstance(value, list):  # a list of names, each NUL-terminated, then another NUL
        data = b"".join(v + b"\0" for v in value)
        data = data[:max(size - 1, 0)]
        w.write(w.lin(buf), data + b"\0")
        return max(len(data) - 1, 0)
    if value is None:
        value = w.far_cstr(default) if default >> 16 else b""
    return copy_out(w, buf, size, value)


def _get_int(w, app, key, default, file):
    value = profile_get(w, _profile_path(w, file), w.far_cstr(app), w.far_cstr(key))
    if value is None:
        return default & 0xFFFF
    digits = b""
    for c in value.lstrip():
        if 0x30 <= c <= 0x39 or (not digits and c in b"-"):
            digits += bytes([c])
        else:
            break
    try:
        return int(digits) & 0xFFFF
    except ValueError:
        return 0


@api16("KERNEL", "GetProfileString", "pppps", ret="s")
def GetProfileString(w, app, key, default, buf, size):
    return _get_string(w, app, key, default, buf, size, None)


@api16("KERNEL", "GetPrivateProfileString", "ppppsp", ret="s")
def GetPrivateProfileString(w, app, key, default, buf, size, file):
    return _get_string(w, app, key, default, buf, size, file)


@api16("KERNEL", "GetProfileInt", "pps")
def GetProfileInt(w, app, key, default):
    return _get_int(w, app, key, default, None)


@api16("KERNEL", "GetPrivateProfileInt", "ppsp")
def GetPrivateProfileInt(w, app, key, default, file):
    return _get_int(w, app, key, default, file)


@api16("KERNEL", "WritePrivateProfileString", "pppp")
def WritePrivateProfileString(w, app, key, value, file):
    profile_set(w, _profile_path(w, file), w.far_cstr(app), w.far_cstr(key) if key >> 16 else None,
                w.far_cstr(value) if value >> 16 else None)
    return 1
