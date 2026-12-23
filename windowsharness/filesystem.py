"""The disk a program sees: files in emu.files ({upper-case full path: bytearray}), directories, a current directory,
attributes and times, as Windows' file system calls present them.

Paths are resolved as Windows resolves them: relative to the current directory (emu.current_directory, which a run
sets; "C:\\" if not), with "." and "..", either slash, and a drive-relative "\\path". Names are compared ignoring
case. A directory exists if it was created or any file or directory is inside it, and every drive's root exists.
"""

from __future__ import annotations

import fnmatch
import struct
from typing import List, Optional

from .winapi import HANDLERS, INVALID_HANDLE_VALUE, ERROR_FILE_NOT_FOUND, _open, api, const, _copy_out
from .win64 import api64

ERROR_PATH_NOT_FOUND, ERROR_ACCESS_DENIED, ERROR_FILE_EXISTS, ERROR_ALREADY_EXISTS = 3, 5, 80, 183
ERROR_NO_MORE_FILES, ERROR_DIR_NOT_EMPTY, ERROR_INVALID_NAME = 18, 145, 123
FILE_ATTRIBUTE_READONLY, FILE_ATTRIBUTE_DIRECTORY, FILE_ATTRIBUTE_ARCHIVE, FILE_ATTRIBUTE_NORMAL = 1, 0x10, 0x20, 0x80
# Every file's times: 1 January 1997, 00:00 UTC, so runs repeat.
FILE_TIME = 125911584000000000


def _program_directory(emu) -> str:
    module = getattr(emu, "module_path", b"C:\\")
    module = module.decode("cp1252") if isinstance(module, bytes) else module
    return module.replace("/", "\\").rsplit("\\", 1)[0].upper() or "C:"


def cwd(emu) -> str:
    """The current directory: emu.current_directory, or at start the program's own directory."""
    return getattr(emu, "current_directory", None) or _program_directory(emu)


def full_path(emu, text: str) -> str:
    """The absolute, upper-case path Windows would make of `text`."""
    text = text.replace("/", "\\")
    here = cwd(emu)
    if text.startswith("\\\\"):  # UNC
        parts, prefix = text[2:].split("\\"), "\\\\"
    elif len(text) >= 2 and text[1] == ":":
        drive = text[:2].upper()
        rest = text[2:]
        if not rest.startswith("\\"):
            base = here if here[:2].upper() == drive else drive + "\\"
            rest = base[2:].rstrip("\\") + "\\" + rest
        parts, prefix = [drive] + rest.split("\\"), ""
    elif text.startswith("\\"):
        parts, prefix = [here[:2]] + text.split("\\"), ""
    else:
        parts, prefix = here.rstrip("\\").split("\\") + text.split("\\"), ""
    out: List[str] = []
    for part in parts:
        part = part.rstrip(" ") if part not in (".", "..") else part
        if part in ("", "."):
            continue
        if part == "..":
            if len(out) > 1:
                out.pop()
            continue
        out.append(part)
    path = prefix + "\\".join(out)
    if len(out) == 1 and not prefix:
        path += "\\"
    return path.upper()


def _dirs(emu) -> set:
    return emu.state.setdefault("directories", set())


def _attributes(emu) -> dict:
    return emu.state.setdefault("file_attributes", {})


def standard_directories(emu) -> set:
    """Folders every Windows has, which exist without being made: Windows', its system folder, the temporary
    folder, and the program's own folder."""
    return {windows_directory(emu).upper(), system_directory(emu).upper(), temp_directory(emu).rstrip("\\").upper(),
            _program_directory(emu)}


def is_dir(emu, path: str) -> bool:
    path = path.rstrip("\\")
    if len(path) == 2 and path[1] == ":":
        return True
    if path in _dirs(emu) or path in standard_directories(emu):
        return True
    if any(d.startswith(path + "\\") for d in standard_directories(emu)):
        return True
    prefix = path + "\\"
    return any(f.startswith(prefix) for f in emu.files) or any(d.startswith(prefix) for d in _dirs(emu))


def parent(path: str) -> str:
    head = path.rstrip("\\").rsplit("\\", 1)[0]
    return head + "\\" if len(head) == 2 and head[1] == ":" else head


def _text(emu, p, wide: bool) -> str:
    if not p:
        return ""
    if wide:
        from .winapi import lstrlenW

        return emu.read(p, 2 * lstrlenW(emu, p)).decode("utf-16-le", "replace")
    # NT keeps names in Unicode and converts an A call's in the machine's ANSI code page, so a double-byte
    # character's trail byte is never a backslash
    from .user32 import ansi_text

    return ansi_text(emu, emu.cstr(p))


def _out(emu, buf, size, text: str, wide: bool) -> int:
    """A GetXxxDirectory-style answer: the length without the NUL, or the size needed with it when it won't fit."""
    if wide:
        if size <= len(text):
            return len(text) + 1
        emu.write(buf, text.encode("utf-16-le") + b"\0\0")
        return len(text)
    from .user32 import ansi_bytes

    return _copy_out(emu, buf, size, ansi_bytes(emu, text))


def _display(emu, path: str) -> str:
    """The path as the program spelled the file when it made it, if it did (names keep their case on disk)."""
    return emu.state.get("file_spelling", {}).get(path, path)


# ----- opening files ------------------------------------------------------------------------------------------------
CREATE_NEW, CREATE_ALWAYS, OPEN_EXISTING, OPEN_ALWAYS, TRUNCATE_EXISTING = 1, 2, 3, 4, 5
GENERIC_WRITE = 0x40000000
SHARE_ALL = 7  # FILE_SHARE_READ | FILE_SHARE_WRITE | FILE_SHARE_DELETE


def create_file(emu, text: str, access, disposition, attributes=0, share=SHARE_ALL):
    """CreateFile's part for files. `share` is FILE_SHARE_*; the default shares everything, as the 16-bit calls
    (_lopen, _lcreat, OpenFile) do in compatibility mode."""
    from . import winapi

    path = full_path(emu, text)
    if is_dir(emu, path) and path not in emu.files:
        emu.last_error = ERROR_ACCESS_DENIED
        return INVALID_HANDLE_VALUE
    if not is_dir(emu, parent(path)):
        emu.last_error = ERROR_PATH_NOT_FOUND
        return INVALID_HANDLE_VALUE
    exists = path in emu.files
    if disposition in (OPEN_EXISTING, TRUNCATE_EXISTING) and not exists:
        emu.last_error = ERROR_FILE_NOT_FOUND
        return INVALID_HANDLE_VALUE
    if disposition == CREATE_NEW and exists:
        emu.last_error = ERROR_FILE_EXISTS
        return INVALID_HANDLE_VALUE
    if exists and access & GENERIC_WRITE and _attributes(emu).get(path, 0) & FILE_ATTRIBUTE_READONLY:
        emu.last_error = ERROR_ACCESS_DENIED
        return INVALID_HANDLE_VALUE
    wanted = winapi.access_bits(access)
    if disposition in (CREATE_ALWAYS, TRUNCATE_EXISTING):
        wanted |= winapi.SHARE_WRITE  # truncating writes
    if exists and winapi.sharing_conflict(emu, path, wanted, share & 7):
        emu.last_error = winapi.ERROR_SHARING_VIOLATION
        return INVALID_HANDLE_VALUE
    if disposition in (CREATE_NEW, CREATE_ALWAYS, TRUNCATE_EXISTING) or not exists:
        emu.files[path] = bytearray()
        emu.state.setdefault("file_spelling", {})[path] = text
        if attributes & 0x7:
            _attributes(emu)[path] = attributes & 0x27
    # CREATE_ALWAYS and OPEN_ALWAYS say ERROR_ALREADY_EXISTS when the file was there
    emu.last_error = ERROR_ALREADY_EXISTS if exists and disposition in (CREATE_ALWAYS, OPEN_ALWAYS) else 0
    handle = _open(emu, path)
    winapi.record_open(emu, path, handle, winapi.access_bits(access), share & 7)
    return handle


@api("CreateFileA", 7)
def CreateFileA(emu, name, access, share, security, disposition, flags, template):
    return create_file(emu, _text(emu, name, False), access, disposition, flags, share)


@api("CreateFileW", 7)
def CreateFileW(emu, name, access, share, security, disposition, flags, template):
    return create_file(emu, _text(emu, name, True), access, disposition, flags, share)


OF_READ, OF_WRITE, OF_READWRITE, OF_CREATE, OF_EXIST = 0, 1, 2, 0x1000, 0x4000


@api("_lopen", 2)
def _lopen(emu, name, mode):
    handle = create_file(emu, _text(emu, name, False), GENERIC_WRITE if mode & 3 else 0, OPEN_EXISTING)
    return handle if handle != INVALID_HANDLE_VALUE else 0xFFFFFFFF


@api("_lcreat", 2)
def _lcreat(emu, name, attributes):
    handle = create_file(emu, _text(emu, name, False), GENERIC_WRITE, CREATE_ALWAYS, attributes)
    return handle if handle != INVALID_HANDLE_VALUE else 0xFFFFFFFF


HANDLERS["_hread"] = HANDLERS["_lread"]
HANDLERS["_hwrite"] = HANDLERS["_lwrite"]


@api("OpenFile", 3)
def OpenFile(emu, name, p_ofstruct, style):
    """OpenFile. A bare file name that isn't being created is looked for as SearchPath looks: the program's
    directory, the current directory, the system and Windows directories, then PATH."""
    text = _text(emu, name, False)
    path = full_path(emu, text)
    if not style & OF_CREATE and "\\" not in text and ":" not in text and path not in emu.files:
        path = search_path(emu, "", text, "") or path
    emu.events.append(("OpenFile", path, style))
    if p_ofstruct:
        emu.write(p_ofstruct + 8, path.encode("cp1252")[:127] + b"\0")  # OFSTRUCT.szPathName
    if style & OF_CREATE:
        return create_file(emu, text, GENERIC_WRITE, CREATE_ALWAYS)
    if path not in emu.files:
        emu.last_error = ERROR_FILE_NOT_FOUND
        return 0xFFFFFFFF
    if style & OF_EXIST:
        return 1
    return _open(emu, path)


# ----- deleting, copying, moving ------------------------------------------------------------------------------------


def delete_file(emu, text: str) -> int:
    path = full_path(emu, text)
    if path not in emu.files:
        emu.last_error = ERROR_ACCESS_DENIED if is_dir(emu, path) else ERROR_FILE_NOT_FOUND
        return 0
    if _attributes(emu).get(path, 0) & FILE_ATTRIBUTE_READONLY:
        emu.last_error = ERROR_ACCESS_DENIED
        return 0
    from . import winapi

    if winapi.sharing_conflict(emu, path, winapi.SHARE_DELETE, SHARE_ALL):  # an open that doesn't share deleting
        emu.last_error = winapi.ERROR_SHARING_VIOLATION
        return 0
    del emu.files[path]
    _attributes(emu).pop(path, None)
    return 1


HANDLERS["DeleteFileA"] = ((lambda emu, n: delete_file(emu, _text(emu, n, False))), 1)
HANDLERS["DeleteFileW"] = ((lambda emu, n: delete_file(emu, _text(emu, n, True))), 1)


def copy_file(emu, src: str, dst: str, fail_if_exists: int) -> int:
    s, d = full_path(emu, src), full_path(emu, dst)
    if s not in emu.files:
        emu.last_error = ERROR_FILE_NOT_FOUND
        return 0
    if d in emu.files and fail_if_exists:
        emu.last_error = ERROR_FILE_EXISTS
        return 0
    if not is_dir(emu, parent(d)):
        emu.last_error = ERROR_PATH_NOT_FOUND
        return 0
    emu.files[d] = bytearray(emu.files[s])
    if s in _attributes(emu):
        _attributes(emu)[d] = _attributes(emu)[s]
    return 1


HANDLERS["CopyFileA"] = ((lambda emu, s, d, f: copy_file(emu, _text(emu, s, False), _text(emu, d, False), f)), 3)
HANDLERS["CopyFileW"] = ((lambda emu, s, d, f: copy_file(emu, _text(emu, s, True), _text(emu, d, True), f)), 3)
MOVEFILE_REPLACE_EXISTING = 1


def move_file(emu, src: str, dst: str, flags: int = 0) -> int:
    s = full_path(emu, src)
    if not dst:  # MoveFileEx with no target deletes
        return delete_file(emu, src)
    d = full_path(emu, dst)
    if s in emu.files:
        if d in emu.files and not flags & MOVEFILE_REPLACE_EXISTING:
            emu.last_error = ERROR_ALREADY_EXISTS
            return 0
        if not is_dir(emu, parent(d)):
            emu.last_error = ERROR_PATH_NOT_FOUND
            return 0
        emu.files[d] = emu.files.pop(s)
        if s in _attributes(emu):
            _attributes(emu)[d] = _attributes(emu).pop(s)
        return 1
    if is_dir(emu, s):  # a directory moves with everything in it
        if is_dir(emu, d):
            emu.last_error = ERROR_ALREADY_EXISTS
            return 0
        prefix = s.rstrip("\\") + "\\"
        for f in [f for f in emu.files if f.startswith(prefix)]:
            emu.files[d.rstrip("\\") + "\\" + f[len(prefix):]] = emu.files.pop(f)
        for x in [x for x in _dirs(emu) if x == s.rstrip("\\") or x.startswith(prefix)]:
            _dirs(emu).discard(x)
            _dirs(emu).add(d.rstrip("\\") + x[len(s.rstrip("\\")):])
        return 1
    emu.last_error = ERROR_FILE_NOT_FOUND
    return 0


HANDLERS["MoveFileA"] = ((lambda emu, s, d: move_file(emu, _text(emu, s, False), _text(emu, d, False))), 2)
HANDLERS["MoveFileW"] = ((lambda emu, s, d: move_file(emu, _text(emu, s, True), _text(emu, d, True))), 2)
HANDLERS["MoveFileExA"] = ((lambda emu, s, d, f: move_file(emu, _text(emu, s, False), _text(emu, d, False), f)), 3)
HANDLERS["MoveFileExW"] = ((lambda emu, s, d, f: move_file(emu, _text(emu, s, True), _text(emu, d, True), f)), 3)


# ----- directories --------------------------------------------------------------------------------------------------


def create_directory(emu, text: str) -> int:
    path = full_path(emu, text).rstrip("\\")
    if is_dir(emu, path) or path in emu.files:
        emu.last_error = ERROR_ALREADY_EXISTS
        return 0
    if not is_dir(emu, parent(path)):
        emu.last_error = ERROR_PATH_NOT_FOUND
        return 0
    _dirs(emu).add(path)
    return 1


HANDLERS["CreateDirectoryA"] = ((lambda emu, n, sec: create_directory(emu, _text(emu, n, False))), 2)
HANDLERS["CreateDirectoryW"] = ((lambda emu, n, sec: create_directory(emu, _text(emu, n, True))), 2)
HANDLERS["CreateDirectoryExA"] = ((lambda emu, t, n, sec: create_directory(emu, _text(emu, n, False))), 3)
HANDLERS["CreateDirectoryExW"] = ((lambda emu, t, n, sec: create_directory(emu, _text(emu, n, True))), 3)


def remove_directory(emu, text: str) -> int:
    path = full_path(emu, text).rstrip("\\")
    if not is_dir(emu, path):
        emu.last_error = ERROR_FILE_NOT_FOUND
        return 0
    prefix = path + "\\"
    if any(f.startswith(prefix) for f in emu.files) or any(d.startswith(prefix) for d in _dirs(emu)):
        emu.last_error = ERROR_DIR_NOT_EMPTY
        return 0
    _dirs(emu).discard(path)
    return 1


HANDLERS["RemoveDirectoryA"] = ((lambda emu, n: remove_directory(emu, _text(emu, n, False))), 1)
HANDLERS["RemoveDirectoryW"] = ((lambda emu, n: remove_directory(emu, _text(emu, n, True))), 1)


def _get_cwd(wide):
    def fn(emu, size, buf):
        return _out(emu, buf, size, cwd(emu).rstrip("\\") if len(cwd(emu)) > 3 else cwd(emu), wide)
    return fn


HANDLERS["GetCurrentDirectoryA"] = (_get_cwd(False), 2)
HANDLERS["GetCurrentDirectoryW"] = (_get_cwd(True), 2)


def set_cwd(emu, text: str) -> int:
    path = full_path(emu, text)
    if not is_dir(emu, path):
        emu.last_error = ERROR_FILE_NOT_FOUND
        return 0
    emu.current_directory = path
    return 1


HANDLERS["SetCurrentDirectoryA"] = ((lambda emu, n: set_cwd(emu, _text(emu, n, False))), 1)
HANDLERS["SetCurrentDirectoryW"] = ((lambda emu, n: set_cwd(emu, _text(emu, n, True))), 1)


# ----- names --------------------------------------------------------------------------------------------------------


def _full_name(wide):
    def fn(emu, name, size, buf, p_part):
        text = _text(emu, name, wide)
        if not text:
            return 0  # an empty name has no full path (Wine's RtlGetFullPathName_U)
        path = full_path(emu, text)
        if text.endswith(("\\", "/")) and not path.endswith("\\"):
            path += "\\"
        n = _out(emu, buf, size, path, wide)
        if p_part and size > len(path):
            k = path.rfind("\\") + 1
            emu.put_ptr(p_part, (buf + (2 * k if wide else k)) if k < len(path) else 0)
        return n
    return fn


HANDLERS["GetFullPathNameA"] = (_full_name(False), 4)
HANDLERS["GetFullPathNameW"] = (_full_name(True), 4)


def _volume_path_name(wide):
    def fn(emu, name, buf, size):
        """The root of the volume a path is on, with a trailing backslash: its drive ("C:\\"), or for a UNC path
        its share ("\\\\server\\share\\"). The harness's drives have no folders mounted as volumes. Windows 2000
        and later."""
        path = full_path(emu, _text(emu, name, wide))
        if path.startswith("\\\\"):
            root = "\\\\" + "\\".join(path[2:].split("\\")[:2]) + "\\"
        else:
            root = path[:2] + "\\"
        if size <= len(root):
            emu.last_error = 206  # ERROR_FILENAME_EXCED_RANGE
            return 0
        _out(emu, buf, size, root, wide)
        return 1
    return fn


HANDLERS["GetVolumePathNameA"] = (_volume_path_name(False), 3)
HANDLERS["GetVolumePathNameW"] = (_volume_path_name(True), 3)


def _short_name(wide):
    def fn(emu, name, buf, size):
        text = _text(emu, name, wide)
        path = full_path(emu, text)
        if path not in emu.files and not is_dir(emu, path):
            emu.last_error = ERROR_FILE_NOT_FOUND
            return 0
        return _out(emu, buf, size, text, wide)  # names on this disk are already 8.3 or kept long
    return fn


HANDLERS["GetShortPathNameA"] = (_short_name(False), 3)
HANDLERS["GetShortPathNameW"] = (_short_name(True), 3)


def search_path(emu, folder: str, name: str, ext: str, exists=None) -> Optional[str]:
    """SearchPath's order: the folder given, or else the program's directory, the current directory, the system
    and Windows directories, then the folders in PATH. `exists(path)` says whether a file is there (by default:
    it is in emu.files)."""
    if ext and "." not in name.rsplit("\\", 1)[-1]:
        name += ext
    if folder:
        places = [folder]
    else:
        module = getattr(emu, "module_path", b"C:\\")
        module = module.decode("cp1252") if isinstance(module, bytes) else module
        places = [parent(full_path(emu, module)), cwd(emu), system_directory(emu), windows_directory(emu)]
        places += [p for p in getattr(emu, "environment", {}).get("PATH", "").split(";") if p]
    for place in places:
        candidate = full_path(emu, place.rstrip("\\") + "\\" + name) if not (len(name) > 1 and name[1] == ":") else full_path(emu, name)
        if (exists(candidate) if exists is not None else candidate in emu.files):
            return candidate
    return None


def _search(wide):
    def fn(emu, p_folder, p_name, p_ext, size, buf, p_part):
        found = search_path(emu, _text(emu, p_folder, wide), _text(emu, p_name, wide), _text(emu, p_ext, wide))
        if found is None:
            emu.last_error = ERROR_FILE_NOT_FOUND
            return 0
        n = _out(emu, buf, size, found, wide)
        if p_part and size > len(found):
            k = found.rfind("\\") + 1
            emu.put_ptr(p_part, buf + (2 * k if wide else k))
        return n
    return fn


HANDLERS["SearchPathA"] = (_search(False), 6)
HANDLERS["SearchPathW"] = (_search(True), 6)


# ----- system folders -----------------------------------------------------------------------------------------------


def windows_directory(emu) -> str:
    return getattr(emu, "windows_directory", "C:\\WINDOWS")


def system_directory(emu) -> str:
    return getattr(emu, "system_directory", windows_directory(emu) + "\\SYSTEM32")


HANDLERS["GetWindowsDirectoryA"] = ((lambda emu, buf, size: _out(emu, buf, size, windows_directory(emu), False)), 2)
HANDLERS["GetWindowsDirectoryW"] = ((lambda emu, buf, size: _out(emu, buf, size, windows_directory(emu), True)), 2)
# The machine's own Windows directory, which a Terminal Server session's GetWindowsDirectory may not be. Here they're one.
for _version in "AW":
    HANDLERS["GetSystemWindowsDirectory" + _version] = HANDLERS["GetWindowsDirectory" + _version]
HANDLERS["GetSystemDirectoryA"] = ((lambda emu, buf, size: _out(emu, buf, size, system_directory(emu), False)), 2)
HANDLERS["GetSystemDirectoryW"] = ((lambda emu, buf, size: _out(emu, buf, size, system_directory(emu), True)), 2)


def temp_directory(emu) -> str:
    return getattr(emu, "temp_directory", "C:\\TEMP\\")


HANDLERS["GetTempPathA"] = ((lambda emu, size, buf: _out(emu, buf, size, temp_directory(emu), False)), 2)
HANDLERS["GetTempPathW"] = ((lambda emu, size, buf: _out(emu, buf, size, temp_directory(emu), True)), 2)


def _temp_name(wide):
    def fn(emu, p_path, p_prefix, unique, buf):
        folder = _text(emu, p_path, wide).rstrip("\\")
        prefix = _text(emu, p_prefix, wide)[:3]
        if unique:
            n = unique & 0xFFFF
        else:
            n = emu.state.get("temp_counter", 0)
            while True:
                n = (n % 0xFFFF) + 1
                name = f"{folder}\\{prefix}{n:X}.TMP"
                if full_path(emu, name) not in emu.files:
                    break
            emu.state["temp_counter"] = n
        name = f"{folder}\\{prefix}{n:X}.TMP"
        if wide:
            emu.write(buf, name.encode("utf-16-le") + b"\0\0")
        else:
            emu.write(buf, name.encode("cp1252") + b"\0")
        if not unique:  # Windows creates the file when it picks the number
            emu.files[full_path(emu, name)] = bytearray()
        return n
    return fn


HANDLERS["GetTempFileNameA"] = (_temp_name(False), 4)
HANDLERS["GetTempFileNameW"] = (_temp_name(True), 4)
DRIVE_NO_ROOT_DIR, DRIVE_FIXED, DRIVE_CDROM = 1, 3, 5


def drives(emu) -> str:
    return getattr(emu, "drives", "C")


def _drive_type(wide):
    def fn(emu, p_root):
        root = _text(emu, p_root, wide) if p_root else cwd(emu)
        letter = full_path(emu, root)[:1]
        return DRIVE_FIXED if letter in drives(emu) else DRIVE_NO_ROOT_DIR
    return fn


HANDLERS["GetDriveTypeA"] = (_drive_type(False), 1)
HANDLERS["GetDriveTypeW"] = (_drive_type(True), 1)


@api("GetLogicalDrives", 0)
def GetLogicalDrives(emu):
    return sum(1 << (ord(d) - 0x41) for d in drives(emu))


@api("GetVolumeInformationW", 8)
def GetVolumeInformationW(emu, root, name, name_size, p_serial, p_max, p_flags, fs, fs_size):
    if name and name_size:
        emu.write(name, b"\0\0")
    if p_serial:
        emu.put_u32(p_serial, 0x12345678)
    if p_max:
        emu.put_u32(p_max, 255)
    if p_flags:
        emu.put_u32(p_flags, 0x3)
    if fs and fs_size > 4:
        emu.write(fs, "FAT".encode("utf-16-le") + b"\0\0")
    return 1


# ----- free space ---------------------------------------------------------------------------------------------------

# A drive's clusters: 8 sectors of 512 bytes. A file takes whole clusters, so a file of 1 byte uses 4096.
SECTORS_PER_CLUSTER, BYTES_PER_SECTOR = 8, 512
CLUSTER = SECTORS_PER_CLUSTER * BYTES_PER_SECTOR
ERROR_DISK_FULL = 112
# A drive with no capacity set: 1 GB free of 2.
DEFAULT_FREE, DEFAULT_TOTAL = 0x40000 * CLUSTER, 0x80000 * CLUSTER


def _clusters(size: int) -> int:
    return -(-size // CLUSTER)


def _capacities(emu) -> dict:
    """The drives given a size with set_free_space: {drive letter: total bytes}."""
    return emu.state.setdefault("disk_capacity", {})


def _used(emu, drive: str) -> int:
    return sum(_clusters(len(data)) for path, data in emu.files.items() if path[:1] == drive) * CLUSTER


def free_space(emu, drive: str = "C") -> tuple:
    """(free bytes, total bytes) on `drive`. A drive given a size has what its files leave of it, in whole clusters;
    any other has 1 GB free of 2."""
    total = _capacities(emu).get(drive.upper())
    if total is None:
        return DEFAULT_FREE, DEFAULT_TOTAL
    return max(0, total - _used(emu, drive.upper())), total


def set_free_space(emu, free: int, drive: str = "C") -> None:
    """Make `drive` a disk with `free` bytes left (rounded down to whole clusters) beside the files on it now. Files
    written, grown, cut or deleted after this take or give back space, and a write that needs more than is free fails
    with ERROR_DISK_FULL."""
    drive = drive.upper()
    _capacities(emu)[drive] = _used(emu, drive) + free // CLUSTER * CLUSTER


def room_to_grow(emu, path: str, old_size: int, new_size: int) -> bool:
    """Whether the file at `path` can grow from `old_size` to `new_size` bytes; if not, emu.last_error is
    ERROR_DISK_FULL. Windows (and Wine's NtWriteFile) fails such a write whole: nothing is written."""
    extra = (_clusters(new_size) - _clusters(old_size)) * CLUSTER
    if extra <= 0 or path[:1].upper() not in _capacities(emu) or extra <= free_space(emu, path[:1])[0]:
        return True
    emu.last_error = ERROR_DISK_FULL
    return False


def size_that_fits(emu, path: str, old_size: int) -> int:
    """The size the file at `path`, now `old_size` bytes, can grow to: its own clusters and the drive's free ones."""
    if path[:1].upper() not in _capacities(emu):
        return 1 << 62
    return _clusters(old_size) * CLUSTER + free_space(emu, path[:1])[0]


def _drive_of(emu, root, wide: bool) -> str:
    text = _text(emu, root, wide) if root else cwd(emu)
    return (text[:1] if text[1:2] == ":" else cwd(emu)[:1]).upper()


def _free_space(wide):
    def fn(emu, root, p_sectors, p_bytes, p_free, p_total):
        free, total = free_space(emu, _drive_of(emu, root, wide))
        for p, v in ((p_sectors, SECTORS_PER_CLUSTER), (p_bytes, BYTES_PER_SECTOR), (p_free, free // CLUSTER),
                     (p_total, total // CLUSTER)):
            if p:
                emu.put_u32(p, v)
        return 1
    return fn


def _free_space_ex(wide):
    def fn(emu, root, p_caller_free, p_total, p_free):
        free, total = free_space(emu, _drive_of(emu, root, wide))
        for p, v in ((p_caller_free, free), (p_total, total), (p_free, free)):
            if p:
                emu.write(p, struct.pack("<Q", v))
        return 1
    return fn


HANDLERS["GetDiskFreeSpaceA"] = (_free_space(False), 5)
HANDLERS["GetDiskFreeSpaceW"] = (_free_space(True), 5)
HANDLERS["GetDiskFreeSpaceExA"] = (_free_space_ex(False), 4)
HANDLERS["GetDiskFreeSpaceExW"] = (_free_space_ex(True), 4)


# ----- attributes and times -----------------------------------------------------------------------------------------


def attributes(emu, path: str) -> int:
    if path in emu.files:
        return _attributes(emu).get(path, 0) or FILE_ATTRIBUTE_ARCHIVE
    if is_dir(emu, path):
        return FILE_ATTRIBUTE_DIRECTORY
    return 0xFFFFFFFF


def _get_attributes(wide):
    def fn(emu, name):
        value = attributes(emu, full_path(emu, _text(emu, name, wide)))
        if value == 0xFFFFFFFF:
            emu.last_error = ERROR_FILE_NOT_FOUND
        return value
    return fn


HANDLERS["GetFileAttributesA"] = (_get_attributes(False), 1)
HANDLERS["GetFileAttributesW"] = (_get_attributes(True), 1)


def _set_attributes(wide):
    def fn(emu, name, value):
        path = full_path(emu, _text(emu, name, wide))
        if path not in emu.files:
            if is_dir(emu, path):
                return 1
            emu.last_error = ERROR_FILE_NOT_FOUND
            return 0
        _attributes(emu)[path] = value & ~FILE_ATTRIBUTE_NORMAL if value != FILE_ATTRIBUTE_NORMAL else 0
        return 1
    return fn


HANDLERS["SetFileAttributesA"] = (_set_attributes(False), 2)
HANDLERS["SetFileAttributesW"] = (_set_attributes(True), 2)


def _times(emu) -> dict:
    return emu.state.setdefault("file_times", {})


@api("GetFileTime", 4)
def GetFileTime(emu, handle, created, accessed, written):
    if handle not in emu.handles:
        emu.last_error = 6
        return 0
    times = _times(emu).get(emu.handles[handle][0], (FILE_TIME, FILE_TIME, FILE_TIME))
    for p, t in zip((created, accessed, written), times):
        if p:
            emu.write(p, struct.pack("<Q", t))
    return 1


@api("GetFileInformationByHandle", 2)
def GetFileInformationByHandle(emu, handle, p):
    """A BY_HANDLE_FILE_INFORMATION: the file's attributes and times, GetVolumeInformation's serial number, its size,
    one link, and as its index the file's position in the file system's list of files."""
    if handle not in emu.handles:
        emu.last_error = 6
        return 0
    path = emu.handles[handle][0]
    times = _times(emu).get(path, (FILE_TIME, FILE_TIME, FILE_TIME))
    size = emu.files.size(path)
    index = list(emu.files).index(path) + 1
    emu.write(p, struct.pack("<I3QIIIIII", 0x80, *times, 0x12345678, size >> 32, size & 0xFFFFFFFF, 1, 0, index))
    return 1


@api("GetFinalPathNameByHandleW", 4)
def GetFinalPathNameByHandleW(emu, handle, p_path, room, flags):
    """The open file's full path in the "\\\\?\\C:\\..." form (FILE_NAME_NORMALIZED, VOLUME_NAME_DOS), the only one
    modelled. The length without its NUL, or with too little room the length needed, which counts the NUL (Windows Vista
    and later)."""
    if handle not in emu.handles:
        emu.last_error = 6  # ERROR_INVALID_HANDLE
        return 0
    if flags:
        raise NotImplementedError(f"GetFinalPathNameByHandleW flags 0x{flags:X}")
    path = "\\\\?\\" + emu.handles[handle][0]
    if room <= len(path):
        return len(path) + 1
    emu.write(p_path, path.encode("utf-16-le") + b"\0\0")
    return len(path)


@api("SetFileTime", 4)
def SetFileTime(emu, handle, created, accessed, written):
    if handle not in emu.handles:
        emu.last_error = 6
        return 0
    path = emu.handles[handle][0]
    old = list(_times(emu).get(path, (FILE_TIME, FILE_TIME, FILE_TIME)))
    for k, p in enumerate((created, accessed, written)):
        if p:
            old[k] = struct.unpack("<Q", emu.read(p, 8))[0]
    _times(emu)[path] = tuple(old)
    return 1


def _get_attributes_ex(wide):
    def fn(emu, name, level, p_data):
        """GetFileExInfoStandard (level 0): WIN32_FILE_ATTRIBUTE_DATA, the attributes, the three times and the
        size."""
        path = full_path(emu, _text(emu, name, wide))
        value = attributes(emu, path)
        if value == 0xFFFFFFFF:
            emu.last_error = ERROR_FILE_NOT_FOUND
            return 0
        if level != 0:
            emu.last_error = 87  # ERROR_INVALID_PARAMETER
            return 0
        created, accessed, written = _times(emu).get(path, (FILE_TIME, FILE_TIME, FILE_TIME))
        size = emu.files.size(path) if path in emu.files else 0
        emu.write(p_data, struct.pack("<IQQQII", value, created, accessed, written, size >> 32, size & 0xFFFFFFFF))
        return 1
    return fn


HANDLERS["GetFileAttributesExA"] = (_get_attributes_ex(False), 3)
HANDLERS["GetFileAttributesExW"] = (_get_attributes_ex(True), 3)


# ----- finding files ------------------------------------------------------------------------------------------------


def entries(emu, folder: str):
    """(name, path, is directory) for what is directly in a folder, in name order."""
    prefix = folder.rstrip("\\") + "\\"
    names = {}
    for f in emu.files:
        if f.startswith(prefix):
            rest = f[len(prefix):]
            first = rest.split("\\", 1)[0]
            names.setdefault(first, "\\" in rest)
    for d in _dirs(emu):
        if d.startswith(prefix):
            names[d[len(prefix):].split("\\", 1)[0]] = True
    return [(n, prefix + n, names[n]) for n in sorted(names)]


def _find_data(emu, p, name: str, path: str, directory: bool, wide: bool) -> None:
    attrs = FILE_ATTRIBUTE_DIRECTORY if directory else attributes(emu, path)
    size = 0 if directory else emu.files.size(path)
    times = _times(emu).get(path, (FILE_TIME, FILE_TIME, FILE_TIME))
    shown = _display(emu, path).replace("/", "\\").rsplit("\\", 1)[-1] if not directory else name
    if shown.upper() != name:
        shown = name
    head = struct.pack("<I3QII2I", attrs, *times, 0, size, 0, 0)
    if wide:
        full = shown.encode("utf-16-le")[:518].ljust(520, b"\0")
        alt = shown.encode("utf-16-le")[:26].ljust(28, b"\0") if len(shown) <= 12 else bytes(28)
    else:
        from .user32 import ansi_bytes

        full = ansi_bytes(emu, shown)[:259].ljust(260, b"\0")
        alt = ansi_bytes(emu, shown)[:13].ljust(14, b"\0") if len(shown) <= 12 else bytes(14)
    emu.write(p, head + full + alt)


def _searches(emu) -> dict:
    return emu.state.setdefault("find_handles", {})


def find_first(emu, pattern: str, p, wide: bool) -> int:
    path = full_path(emu, pattern)
    folder, mask = parent(path), path.rstrip("\\").rsplit("\\", 1)[-1]
    if not is_dir(emu, folder):
        emu.last_error = ERROR_PATH_NOT_FOUND
        return INVALID_HANDLE_VALUE
    if mask in ("*.*", "*"):
        mask = "*"
    found = [e for e in entries(emu, folder) if fnmatch.fnmatchcase(e[0], mask.replace("[", "[[]"))]
    if not mask.count("*") and not mask.count("?"):
        found = [e for e in found if e[0] == mask]
    if not found:
        emu.last_error = ERROR_FILE_NOT_FOUND
        return INVALID_HANDLE_VALUE
    handle = 0x6000 + 4 * (emu.state.get("find_next", 0) + 1)
    emu.state["find_next"] = emu.state.get("find_next", 0) + 1
    _searches(emu)[handle] = [found, 1, wide]
    _find_data(emu, p, *found[0], wide)
    return handle


def find_next(emu, handle, p) -> int:
    search = _searches(emu).get(handle)
    if search is None:
        emu.last_error = 6
        return 0
    found, k, wide = search[:3]
    if k >= len(found):
        emu.last_error = ERROR_NO_MORE_FILES
        return 0
    search[1] += 1
    _find_data(emu, p, *found[k], wide)
    if len(search) > 3:
        _clear_short_name(emu, p, wide)
    return 1


HANDLERS["FindFirstFileA"] = ((lambda emu, n, p: find_first(emu, _text(emu, n, False), p, False)), 2)
HANDLERS["FindFirstFileW"] = ((lambda emu, n, p: find_first(emu, _text(emu, n, True), p, True)), 2)


def _find_first_ex(wide: bool):
    def handler(emu, name, level, p, operation, search_filter, flags):
        """FindFirstFile. FindExInfoBasic (1) leaves out the short names, FindExSearchLimitToDirectories (1) is only
        advice, which a file system may ignore, and FIND_FIRST_EX_LARGE_FETCH (2) only changes how much is read at a time.
        Names aren't case-sensitive here, so FIND_FIRST_EX_CASE_SENSITIVE (1) isn't modelled."""
        if level > 1 or operation > 1 or search_filter:
            emu.last_error = 87  # ERROR_INVALID_PARAMETER
            return INVALID_HANDLE_VALUE
        if flags & ~2:
            raise NotImplementedError(f"FindFirstFileEx with the flags {flags:#x}")
        handle = find_first(emu, _text(emu, name, wide), p, wide)
        if level == 1 and handle != INVALID_HANDLE_VALUE:
            _searches(emu)[handle].append("no short names")
            _clear_short_name(emu, p, wide)
        return handle
    return handler


def _clear_short_name(emu, p, wide: bool) -> None:
    """Empties cAlternateFileName, which follows the 44 bytes of numbers and cFileName's 260 characters."""
    size = 2 if wide else 1
    emu.write(p + 44 + 260 * size, bytes(14 * size))


HANDLERS["FindFirstFileExA"] = (_find_first_ex(False), 6)
HANDLERS["FindFirstFileExW"] = (_find_first_ex(True), 6)
HANDLERS["FindNextFileA"] = (find_next, 2)
HANDLERS["FindNextFileW"] = (find_next, 2)
HANDLERS["FindClose"] = ((lambda emu, h: 1 if _searches(emu).pop(h, None) is not None else 0), 1)


# Change notifications: the handle is a kernel object that is never signalled, since only the program changes the
# disk while it runs.
def _change_notification(wide):
    def fn(emu, p_path, subtree, flags):
        from . import system

        path = full_path(emu, _text(emu, p_path, wide))
        if not is_dir(emu, path):
            emu.last_error = ERROR_PATH_NOT_FOUND
            return INVALID_HANDLE_VALUE
        return system._create(emu, "event", 0, manual=True, signalled=False, watching=path)
    return fn


HANDLERS["FindFirstChangeNotificationA"] = (_change_notification(False), 3)
HANDLERS["FindFirstChangeNotificationW"] = (_change_notification(True), 3)
const("FindNextChangeNotification", 1, 1)


@api("FindCloseChangeNotification", 1)
def FindCloseChangeNotification(emu, handle):
    from . import system

    return 1 if system.close(emu, handle) else 0


# ----- the file pointer, as a 64-bit number ----------------------------------------------------------------------


def _set_file_pointer(emu, handle, distance, p_new, origin):
    """Moves the file pointer by a signed 64-bit distance; before the start is ERROR_NEGATIVE_SEEK, and moves nothing."""
    if handle not in emu.handles:
        emu.last_error = 6
        return 0
    if origin not in (0, 1, 2):
        emu.last_error = 87
        return 0
    path, pos = emu.handles[handle]
    new = (0, pos, len(emu.files[path]))[origin] + distance - ((distance & 1 << 63) << 1)
    if new < 0:
        emu.last_error = 131
        return 0
    emu.handles[handle][1] = new
    if p_new:
        emu.write(p_new, struct.pack("<Q", new))
    return 1


@api("SetFilePointerEx", 5)
def SetFilePointerEx(emu, handle, low, high, p_new, origin):
    return _set_file_pointer(emu, handle, low | high << 32, p_new, origin)


@api64("SetFilePointerEx", 4)
def _set_file_pointer_ex64(emu, handle, distance, p_new, origin):
    return _set_file_pointer(emu, handle, distance, p_new, origin)
