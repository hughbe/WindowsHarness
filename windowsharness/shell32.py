"""SHELL32: the shell namespace over the emulated disk, file information, icons, dropped files, and starting
documents (which only records what was asked: nothing else runs).

An item ID list (PIDL) is a run of SHITEMIDs (a 16-bit size, then data) ending with a zero size, allocated with
the shell's allocator, which is CoTaskMemAlloc's. Each item here is one path component, laid out as Wine's shell
lays out its own (dlls/shell32/pidl.h, PIDLDATA). A drive is type 0x2F (PT_DRIVE1) then its root's name in 20
bytes (szDriveName) and a WORD 0. A folder (0x31, PT_FOLDER) or a file (0x32, PT_VALUE) is the type, a 0 byte,
the file's size, its last-write date and time in MS-DOS form and its attributes (FileStruct), then its long name
and its 8.3 name, which is empty when the file has no other. My Computer is the 0x1F (PT_GUID) item that
holds its class ID, as in Windows. The desktop is the empty list."""

from __future__ import annotations

import struct
import uuid
from typing import List, Optional, Tuple

from . import filesystem
from .mapi import INTERFACES, S_OK, MapiObject, _IUNKNOWN, objects
from .winapi import HANDLERS, ORDINAL_NAMES, api, const

E_FAIL, E_INVALIDARG, E_NOTIMPL, E_NOINTERFACE = 0x80004005, 0x80070057, 0x80004001, 0x80004002
S_FALSE = 1
CLSID_MY_COMPUTER = bytes.fromhex("e04fd020ea3a6910a2d808002b30309d")  # {20D04FE0-3AEA-1069-A2D8-08002B30309D}
ITEM_ROOT, ITEM_DRIVE, ITEM_FOLDER, ITEM_FILE = 0x1F, 0x2F, 0x31, 0x32

INTERFACES.setdefault("IShellFolder", _IUNKNOWN + [
    ("ParseDisplayName", 7), ("EnumObjects", 4), ("BindToObject", 5), ("BindToStorage", 5), ("CompareIDs", 4),
    ("CreateViewObject", 4), ("GetAttributesOf", 4), ("GetUIObjectOf", 7), ("GetDisplayNameOf", 4),
    ("SetNameOf", 6),
])
INTERFACES.setdefault("IEnumIDList", _IUNKNOWN + [("Next", 4), ("Skip", 2), ("Reset", 1), ("Clone", 2)])

from .mapi import INTERFACE_IIDS  # noqa: E402

INTERFACE_IIDS.setdefault("IShellFolder", (bytes.fromhex("e614020000000000c000000000000046"), "IUnknown"))
INTERFACE_IIDS.setdefault("IEnumIDList", (bytes.fromhex("f214020000000000c000000000000046"), "IUnknown"))


# ----- item ID lists ---------------------------------------------------------------------------------------------


def _alloc(emu, size: int) -> int:
    return emu.alloc(size)


def make_pidl(emu, items: List[bytes]) -> int:
    data = b"".join(struct.pack("<H", len(i) + 2) + i for i in items) + b"\0\0"
    p = _alloc(emu, len(data))
    emu.write(p, data)
    return p


def read_pidl(emu, p: int) -> List[bytes]:
    items = []
    while p:
        cb = struct.unpack("<H", emu.read(p, 2))[0]
        if cb == 0:
            break
        items.append(bytes(emu.read(p + 2, cb - 2)))
        p += cb
    return items


def drive_item(root: str) -> bytes:
    """A drive's item: PT_DRIVE1, szDriveName[20] ("C:\\") and a WORD 0 (Wine's DriveStruct)."""
    return bytes([ITEM_DRIVE]) + root.encode("cp1252")[:19].ljust(20, b"\0") + b"\0\0"


def file_item(emu, name: str, full: str, directory: bool) -> bytes:
    """A folder's or file's item (Wine's FileStruct): the type, a 0 byte, the size, the last-write time as an
    MS-DOS date and time, the attributes, then the long name and the 8.3 name."""
    import datetime

    size = 0 if directory or full not in emu.files else emu.files.size(full)
    attributes = filesystem.FILE_ATTRIBUTE_DIRECTORY if directory else filesystem.attributes(emu, full)
    if attributes == 0xFFFFFFFF:  # not on the disk (a special folder not made yet): it has no attributes
        attributes = 0
    attributes &= 0xFFFF  # FileStruct's uFileAttribs is a WORD
    written = filesystem._times(emu).get(full, (filesystem.FILE_TIME,) * 3)[2]
    when = datetime.datetime(1601, 1, 1) + datetime.timedelta(microseconds=written // 10)
    date = ((when.year - 1980) << 9) | (when.month << 5) | when.day if 1980 <= when.year <= 2107 else 0
    time_ = (when.hour << 11) | (when.minute << 5) | (when.second // 2) if date else 0
    head = bytes([ITEM_FOLDER if directory else ITEM_FILE, 0]) + struct.pack("<IHHH", size, date, time_, attributes)
    # This disk keeps no separate 8.3 names (filesystem: GetShortPathName gives the name as it is), so the second
    # name is always the empty one.
    return head + name.encode("cp1252", "replace") + b"\0\0"


def item_name(item: bytes) -> str:
    """The name an item holds: a drive's root, or a folder's or file's long name."""
    if item[0] == ITEM_DRIVE:
        return item[1:21].split(b"\0", 1)[0].decode("cp1252")
    return item[12:].split(b"\0", 1)[0].decode("cp1252")


def pidl_for_path(emu, path: str) -> int:
    path = filesystem.full_path(emu, path)
    parts = [x for x in path.split("\\") if x]
    items = [bytes([ITEM_ROOT, 0x50]) + CLSID_MY_COMPUTER]
    for k, part in enumerate(parts):
        if k == 0:
            items.append(drive_item(part + "\\"))
        else:
            sub = "\\".join(parts[: k + 1])
            items.append(file_item(emu, part, sub, filesystem.is_dir(emu, sub)))
    return make_pidl(emu, items)


def path_of(items: List[bytes]) -> Optional[str]:
    """The file-system path an item list names, or None for the desktop, My Computer or anything else."""
    names = []
    for item in items:
        if not item:
            return None
        if item[0] == ITEM_ROOT:
            continue
        if item[0] in (ITEM_DRIVE, ITEM_FOLDER, ITEM_FILE):
            names.append(item_name(item).rstrip("\\"))
        elif item[0] == 0xFE:  # a special folder made by SHGetSpecialFolderLocation: its path
            return item[1:].split(b"\0", 1)[0].decode("cp1252")
        else:
            return None
    if not names:
        return None
    return names[0] + "\\" + "\\".join(names[1:]) if len(names) > 1 else names[0] + "\\"


def _display_name(items: List[bytes]) -> str:
    if not items:
        return "Desktop"
    last = items[-1]
    if last[:1] == bytes([ITEM_ROOT]):
        return "My Computer"
    path = path_of(items)
    if path is None:
        return ""
    return path.rstrip("\\").rsplit("\\", 1)[-1] if len(path) > 3 else path


CSIDL_PATHS = {
    0x02: "C:\\WINDOWS\\Start Menu\\Programs", 0x05: "C:\\My Documents", 0x06: "C:\\WINDOWS\\Favorites",
    0x07: "C:\\WINDOWS\\Start Menu\\Programs\\StartUp", 0x08: "C:\\WINDOWS\\Recent", 0x09: "C:\\WINDOWS\\SendTo",
    0x0B: "C:\\WINDOWS\\Start Menu", 0x10: "C:\\WINDOWS\\Desktop", 0x13: "C:\\WINDOWS\\NetHood",
    0x14: "C:\\WINDOWS\\Fonts", 0x15: "C:\\WINDOWS\\ShellNew", 0x1A: "C:\\WINDOWS\\Application Data",
    0x1B: "C:\\WINDOWS\\PrintHood", 0x20: "C:\\WINDOWS\\Temporary Internet Files",
    0x21: "C:\\WINDOWS\\Cookies", 0x22: "C:\\WINDOWS\\History",
}
CSIDL_DESKTOP, CSIDL_DRIVES = 0x00, 0x11
# The folders SHGetFolderPath gives beyond those: local application data, the shared application data, Windows' and
# its system folder, and the program folders.
FOLDER_PATHS = {
    0x1C: "C:\\WINDOWS\\Local Settings\\Application Data", 0x23: "C:\\WINDOWS\\All Users\\Application Data",
    0x24: "C:\\WINDOWS", 0x25: "C:\\WINDOWS\\SYSTEM32", 0x26: "C:\\Program Files",
    0x2B: "C:\\Program Files\\Common Files",
}
CSIDL_FLAG_CREATE, CSIDL_FLAG_DONT_VERIFY = 0x8000, 0x4000
E_FILE_NOT_FOUND = 0x80070002  # HRESULT_FROM_WIN32(ERROR_FILE_NOT_FOUND)


def _get_folder_path(wide: bool):
    def handler(emu, hwnd, csidl, token, flags, buf):
        """The folder's path in `buf` (MAX_PATH characters). With CSIDL_FLAG_CREATE the folder and those above it
        are made if they're missing; without it a missing folder gives E_FILE_NOT_FOUND, though the path is still
        written, as Wine's shell32 does. Unknown folders give E_INVALIDARG. Windows 2000 and later."""
        path = {**CSIDL_PATHS, **FOLDER_PATHS}.get(csidl & 0xFF)
        if path is None:
            emu.write(buf, b"\0\0" if wide else b"\0")
            return E_INVALIDARG
        emu.write(buf, (path.encode("utf-16-le") + b"\0\0") if wide else (path.encode("cp1252") + b"\0"))
        if csidl & CSIDL_FLAG_DONT_VERIFY or filesystem.is_dir(emu, path.upper()):
            return S_OK
        if not csidl & CSIDL_FLAG_CREATE:
            return E_FILE_NOT_FOUND
        parts = path.split("\\")
        for n in range(2, len(parts) + 1):
            folder = "\\".join(parts[:n])
            if not filesystem.is_dir(emu, folder.upper()):
                filesystem.create_directory(emu, folder)
        return S_OK
    return handler


HANDLERS["SHGetFolderPathA"] = (_get_folder_path(False), 5)
HANDLERS["SHGetFolderPathW"] = (_get_folder_path(True), 5)

# The KNOWNFOLDERIDs (KnownFolders.h) of those folders, by CSIDL.
KNOWN_FOLDERS = {uuid.UUID(name).bytes_le: csidl for name, csidl in {
    "f1b32785-6fba-4fcf-9d55-7b8e7f157091": 0x1C,  # FOLDERID_LocalAppData
    "3eb685db-65f9-4cf6-a03a-e3ef65729f3d": 0x1A,  # FOLDERID_RoamingAppData
    "62ab5d82-fdc1-4dc3-a9dd-070d1d495d97": 0x23,  # FOLDERID_ProgramData
    "fdd39ad0-238f-46af-adb4-6c85480369c7": 0x05,  # FOLDERID_Documents
    "f38bf404-1d43-42f2-9305-67de0b28fc23": 0x24,  # FOLDERID_Windows
    "1ac14e77-02e7-4e5d-b744-2eb1ae5198b7": 0x25,  # FOLDERID_System
    "905e63b6-c1bf-494e-b29c-65b732d3d21a": 0x26,  # FOLDERID_ProgramFiles
    "f7f1ed05-9f6d-47a2-aaae-29d317c6f066": 0x2B,  # FOLDERID_ProgramFilesCommon
}.items()}


KF_FLAG_DEFAULT_PATH = 0x400


@api("SHGetKnownFolderPath", 4)
def SHGetKnownFolderPath(emu, p_id, flags, token, p_path):
    """SHGetFolderPath's path in memory of its own, which the caller frees with CoTaskMemFree, or NULL when it fails
    (Windows Vista and later). KF_FLAG_CREATE and KF_FLAG_DONT_VERIFY have the values of the CSIDL flags.
    KF_FLAG_DEFAULT_PATH asks for the path the folder has unless it's redirected, and none is here."""
    folder = bytes(emu.read(p_id, 16))
    emu.put_ptr(p_path, 0)
    if folder not in KNOWN_FOLDERS or flags & ~(CSIDL_FLAG_CREATE | CSIDL_FLAG_DONT_VERIFY | KF_FLAG_DEFAULT_PATH):
        raise NotImplementedError(f"SHGetKnownFolderPath({uuid.UUID(bytes_le=folder)}, {flags:#x})")
    path = HANDLERS["CoTaskMemAlloc"][0](emu, 2 * 260)
    result = HANDLERS["SHGetFolderPathW"][0](emu, 0, KNOWN_FOLDERS[folder] | flags & ~KF_FLAG_DEFAULT_PATH, token, 0, path)
    if result == S_OK:
        emu.put_ptr(p_path, path)
    else:
        HANDLERS["CoTaskMemFree"][0](emu, path)
    return result


def _get_special_folder_path(wide: bool):
    def handler(emu, hwnd, buf, csidl, create):
        """SHGetFolderPath's path as a BOOL: TRUE when the folder exists, or was made because `create` is set.
        Shell32 4.71 (Internet Explorer 4's desktop) and later."""
        result = _get_folder_path(wide)(emu, hwnd, csidl | (CSIDL_FLAG_CREATE if create else 0), 0, 0, buf)
        return int(result == S_OK)
    return handler


HANDLERS["SHGetSpecialFolderPathA"] = (_get_special_folder_path(False), 4)
HANDLERS["SHGetSpecialFolderPathW"] = (_get_special_folder_path(True), 4)
# Exported only by ordinal before version 4.71, on Windows NT 4.0 too, where it is SHGetSpecialFolderPathW (Geoff
# Chappell's "SHELL32 4.00 Ordinal-Only Exports"). Office 2000's MSO9.DLL gets both of these that way.
ORDINAL_NAMES["SHELL32"] = {65: "InvalidateDriveType", 175: "SHGetSpecialFolderPathW"}


@api("SHGetSpecialFolderLocation", 3)
def SHGetSpecialFolderLocation(emu, hwnd, csidl, p_out):
    csidl &= 0xFF
    if csidl == CSIDL_DESKTOP:
        emu.put_u32(p_out, make_pidl(emu, []))
        return S_OK
    if csidl == CSIDL_DRIVES:
        emu.put_u32(p_out, make_pidl(emu, [bytes([ITEM_ROOT, 0x50]) + CLSID_MY_COMPUTER]))
        return S_OK
    path = CSIDL_PATHS.get(csidl)
    if path is None:
        emu.put_u32(p_out, 0)
        return E_INVALIDARG
    emu.put_u32(p_out, pidl_for_path(emu, path))
    return S_OK


def _path_from_pidl(wide: bool):
    def fn(emu, pidl, buf):
        path = path_of(read_pidl(emu, pidl)) if pidl else None
        if path is None:
            emu.write(buf, b"\0\0" if wide else b"\0")
            return 0
        emu.write(buf, path.encode("utf-16-le") + b"\0\0" if wide else path.encode("cp1252") + b"\0")
        return 1
    return fn


HANDLERS["SHGetPathFromIDList"] = HANDLERS["SHGetPathFromIDListA"] = (_path_from_pidl(False), 2)
HANDLERS["SHGetPathFromIDListW"] = (_path_from_pidl(True), 2)


@api("SHGetMalloc", 1)
def SHGetMalloc(emu, p_out):
    emu.put_u32(p_out, emu.com_objects["IMalloc"])
    return S_OK


@api("SHFree", 1)
def SHFree(emu, p):
    return 0


# ----- the desktop folder --------------------------------------------------------------------------------------

SFGAO_FOLDER, SFGAO_FILESYSTEM, SFGAO_HASSUBFOLDER, SFGAO_FILESYSANCESTOR = 0x20000000, 0x40000000, 0x80000000, 0x10000000
SFGAO_CANCOPY, SFGAO_CANMOVE, SFGAO_CANRENAME, SFGAO_CANDELETE = 0x1, 0x2, 0x10, 0x20
SHCONTF_FOLDERS, SHCONTF_NONFOLDERS, SHCONTF_INCLUDEHIDDEN = 0x20, 0x40, 0x80
SHGDN_INFOLDER, SHGDN_FORPARSING = 0x1, 0x8000


def _attributes_of(emu, items: List[bytes]) -> int:
    path = path_of(items)
    if path is None:
        return SFGAO_FOLDER | SFGAO_HASSUBFOLDER | SFGAO_FILESYSANCESTOR
    if filesystem.is_dir(emu, path):
        return SFGAO_FOLDER | SFGAO_FILESYSTEM | SFGAO_HASSUBFOLDER | SFGAO_FILESYSANCESTOR | \
            SFGAO_CANCOPY | SFGAO_CANMOVE | SFGAO_CANRENAME | SFGAO_CANDELETE
    return SFGAO_FILESYSTEM | SFGAO_CANCOPY | SFGAO_CANMOVE | SFGAO_CANRENAME | SFGAO_CANDELETE


class ShellFolder(MapiObject):
    """IShellFolder for the desktop (items = []) or for a folder below it."""

    interface = "IShellFolder"

    def __init__(self, emu, items: List[bytes]):
        super().__init__(emu)
        self.items = items

    def _full(self, emu, pidl) -> List[bytes]:
        return self.items + read_pidl(emu, pidl)

    def ParseDisplayName(self, emu, hwnd, pbc, p_name, p_eaten, p_out, p_attributes):
        from .ole32 import _wide

        name = _wide(emu, p_name)
        base = path_of(self.items)
        path = name if (len(name) > 1 and name[1] == ":") or name.startswith("\\\\") or base is None \
            else base.rstrip("\\") + "\\" + name
        full = filesystem.full_path(emu, path)
        if full not in emu.files and not filesystem.is_dir(emu, full):
            emu.put_ptr(p_out, 0)
            return 0x80070002  # HRESULT_FROM_WIN32(ERROR_FILE_NOT_FOUND)
        whole = read_pidl(emu, pidl_for_path(emu, full))
        relative = whole[len(self.items):] if whole[:len(self.items)] == self.items else whole
        emu.put_ptr(p_out, make_pidl(emu, relative))
        if p_eaten:
            emu.put_u32(p_eaten, len(name))
        if p_attributes:
            emu.put_u32(p_attributes, emu.u32(p_attributes) & _attributes_of(emu, whole))
        return S_OK

    def EnumObjects(self, emu, hwnd, flags, p_out):
        path = path_of(self.items)
        found: List[List[bytes]] = []
        if path is None and not self.items:  # the desktop: My Computer
            found.append([bytes([ITEM_ROOT, 0x50]) + CLSID_MY_COMPUTER])
        elif path is None:  # My Computer: the drives
            for d in filesystem.drives(emu):
                found.append([drive_item(f"{d}:\\")])
        else:
            for name, full, is_dir in filesystem.entries(emu, filesystem.full_path(emu, path)):
                if (is_dir and flags & SHCONTF_FOLDERS) or (not is_dir and flags & SHCONTF_NONFOLDERS):
                    found.append([file_item(emu, name, full, is_dir)])
        emu.put_ptr(p_out, IdListEnum(emu, found).address)
        return S_OK

    def BindToObject(self, emu, pidl, pbc, p_iid, p_out):
        folder = ShellFolder(emu, self._full(emu, pidl))
        return folder.QueryInterface(emu, p_iid, p_out) if p_iid else S_OK

    def BindToStorage(self, emu, pidl, pbc, p_iid, p_out):
        emu.put_u32(p_out, 0)
        return E_NOTIMPL

    def CompareIDs(self, emu, column, pidl1, pidl2):
        a = _display_name(self._full(emu, pidl1)).upper()
        b = _display_name(self._full(emu, pidl2)).upper()
        return (0 if a == b else (1 if a > b else 0xFFFF)) & 0xFFFF

    def CreateViewObject(self, emu, hwnd, p_iid, p_out):
        emu.put_u32(p_out, 0)
        return E_NOINTERFACE

    def GetAttributesOf(self, emu, count, p_pidls, p_inout):
        value = emu.u32(p_inout)
        for pidl in emu.pointers(p_pidls, count):
            value &= _attributes_of(emu, self._full(emu, pidl))
        emu.put_u32(p_inout, value)
        return S_OK

    def GetUIObjectOf(self, emu, hwnd, count, p_pidls, p_iid, p_reserved, p_out):
        emu.put_u32(p_out, 0)
        return E_NOINTERFACE

    def GetDisplayNameOf(self, emu, pidl, flags, p_strret):
        items = self._full(emu, pidl)
        if flags & SHGDN_FORPARSING and not flags & SHGDN_INFOLDER:
            name = path_of(items) or ("::{20D04FE0-3AEA-1069-A2D8-08002B30309D}" if items else "")
        else:
            name = _display_name(items)
        raw = name.encode("cp1252", "replace")[:259] + b"\0"
        emu.write(p_strret, struct.pack("<I", 2) + raw)  # STRRET_CSTR
        return S_OK

    def SetNameOf(self, emu, hwnd, pidl, p_name, flags, p_out):
        return E_FAIL


class IdListEnum(MapiObject):
    interface = "IEnumIDList"

    def __init__(self, emu, found: List[List[bytes]]):
        super().__init__(emu)
        self.found, self.pos = found, 0

    def Next(self, emu, count, p_out, p_fetched):
        got = 0
        while got < count and self.pos < len(self.found):
            emu.put_u32(p_out + 4 * got, make_pidl(emu, self.found[self.pos]))
            got += 1
            self.pos += 1
        if p_fetched:
            emu.put_u32(p_fetched, got)
        return S_OK if got == count else S_FALSE

    def Skip(self, emu, count):
        self.pos += count
        return S_OK if self.pos <= len(self.found) else S_FALSE

    def Reset(self, emu):
        self.pos = 0
        return S_OK

    def Clone(self, emu, p_out):
        other = IdListEnum(emu, self.found)
        other.pos = self.pos
        emu.put_ptr(p_out, other.address)
        return S_OK


@api("SHGetDesktopFolder", 1)
def SHGetDesktopFolder(emu, p_out):
    emu.put_ptr(p_out, ShellFolder(emu, []).address)
    return S_OK


@api("SHParseDisplayName", 5)
def SHParseDisplayName(emu, p_name, pbc, p_out, wanted, p_attributes):
    """The desktop folder's own ParseDisplayName, as in Wine. The item list is NULL when it fails."""
    emu.put_ptr(p_out, 0)
    if not p_name:
        return E_INVALIDARG
    attributes = emu.alloc_bytes(struct.pack("<I", wanted))
    result = ShellFolder(emu, []).ParseDisplayName(emu, 0, pbc, p_name, 0, p_out, attributes)
    if p_attributes:
        emu.put_u32(p_attributes, emu.u32(attributes))
    return result


# ----- file information and icons ---------------------------------------------------------------------------------

SHGFI_ICON, SHGFI_DISPLAYNAME, SHGFI_TYPENAME, SHGFI_ATTRIBUTES = 0x100, 0x200, 0x400, 0x800
SHGFI_ICONLOCATION, SHGFI_EXETYPE, SHGFI_SYSICONINDEX = 0x1000, 0x2000, 0x4000
SHGFI_SMALLICON, SHGFI_PIDL, SHGFI_USEFILEATTRIBUTES = 0x1, 0x8, 0x10


def _type_name(emu, path: str, is_dir: bool) -> str:
    if is_dir:
        return "Folder" if len(path) > 3 else "Local Disk"
    ext = path.rsplit(".", 1)[-1].upper() if "." in path.rsplit("\\", 1)[-1] else ""
    known = {"EXE": "Application", "DLL": "Application Extension", "TXT": "Text Document",
             "INI": "Configuration Settings", "PST": "Personal Folders File", "MSG": "Outlook Item",
             "DOC": "Microsoft Word Document", "XLS": "Microsoft Excel Worksheet"}
    return known.get(ext, f"{ext} File" if ext else "File")


def system_image_list(emu, small: bool) -> int:
    """The system image list, large or small, as Wine's shell makes it (SIC_Initialize in
    dlls/shell32/iconcache.c): it starts with the generic file icon at index 0, and an icon is appended the first
    time something asks for it (icon_index)."""
    from . import comctl32

    key = "shell_image_list_small" if small else "shell_image_list"
    handle = emu.state.get(key)
    if not handle:
        size = 16 if small else 32
        handle = emu.state[key] = comctl32.create_list(emu, size, size, 0x21)
        for _ in _shell_icons(emu):
            comctl32.ImageList_ReplaceIcon(emu, handle, 0xFFFFFFFF, 0x7F00)
    return handle


def _shell_icons(emu) -> list:
    return emu.state.setdefault("shell_icons", ["file"])


def icon_index(emu, path: str, is_dir: bool) -> int:
    """An item's index in the system image list. Wine's shell asks the item for its icon's location and appends that
    icon to the list the first time (PidlToSicIndex, SIC_GetIconIndex): a folder's is IDI_SHELL_FOLDER, a drive's
    IDI_SHELL_DRIVE. A file has no icon location here (no program's DefaultIcon is read), and Wine gives such an
    item the default, index 0 ("default icon when failed")."""
    from . import comctl32

    if not is_dir:
        return 0
    kind = "drive" if len(path.rstrip("\\")) <= 2 else "folder"
    icons = _shell_icons(emu)
    if kind not in icons:
        icons.append(kind)
        for key in ("shell_image_list", "shell_image_list_small"):
            if emu.state.get(key):
                comctl32.ImageList_ReplaceIcon(emu, emu.state[key], 0xFFFFFFFF, 0x7F00)
    return icons.index(kind)


def _file_info(wide: bool):
    def fn(emu, p_path, attributes, p_info, size, flags):
        if flags & SHGFI_PIDL:
            items = read_pidl(emu, p_path)
            path = path_of(items)
            exists = True
        else:
            path = (filesystem._text(emu, p_path, wide) if p_path else "")
            items = None
            full = filesystem.full_path(emu, path) if path else ""
            exists = bool(path) and (full in emu.files or filesystem.is_dir(emu, full))
            if not exists and not flags & SHGFI_USEFILEATTRIBUTES:
                return 0
            path = full or path
        is_dir = bool(path) and filesystem.is_dir(emu, path) if exists else bool(attributes & 0x10)
        name = _display_name(items) if items is not None else (path.rstrip("\\").rsplit("\\", 1)[-1] if path else "")
        index = icon_index(emu, path or "", is_dir) if flags & (SHGFI_SYSICONINDEX | SHGFI_ICON) else 0
        chars = 2 if wide else 1
        if p_info:
            info = bytearray(12 + chars * (260 + 80))
            if flags & SHGFI_ICON:
                struct.pack_into("<I", info, 0, 0x7F00)
            struct.pack_into("<i", info, 4, index)
            if flags & SHGFI_ATTRIBUTES:
                struct.pack_into("<I", info, 8, _attributes_of(emu, items if items is not None else
                                                              read_pidl(emu, pidl_for_path(emu, path))))
            if flags & (SHGFI_DISPLAYNAME | SHGFI_ICONLOCATION):
                text = name if flags & SHGFI_DISPLAYNAME else "C:\\WINDOWS\\SYSTEM\\SHELL32.DLL"
                raw = text.encode("utf-16-le" if wide else "cp1252", "replace")[: chars * 259]
                info[12:12 + len(raw)] = raw
            if flags & SHGFI_TYPENAME:
                raw = _type_name(emu, path or "", is_dir).encode("utf-16-le" if wide else "cp1252")[: chars * 79]
                info[12 + chars * 260:12 + chars * 260 + len(raw)] = raw
            emu.write(p_info, bytes(info[:size or len(info)]))
        if flags & SHGFI_SYSICONINDEX:
            return system_image_list(emu, bool(flags & SHGFI_SMALLICON))
        if flags & SHGFI_EXETYPE:
            return 0x4550 | (0x0400 << 16) if path and path.upper().endswith(".EXE") else 0  # "PE", 4.0
        return 1
    return fn


HANDLERS["SHGetFileInfoA"] = HANDLERS["SHGetFileInfo"] = (_file_info(False), 5)
HANDLERS["SHGetFileInfoW"] = (_file_info(True), 5)


def _icon_count(emu, path: str) -> Optional[int]:
    """The icons in a file, as ExtractIcon counts them: the icon groups (RT_GROUP_ICON) in a program's or library's
    resources, or the images an icon file's header lists. -1 for a file that is none of these, None when there is
    no such file."""
    import pefile

    data = emu.files.get(filesystem.full_path(emu, path)) if path else None
    if data is None:
        return None
    data = bytes(data)
    if data[:4] == b"\0\0\1\0":  # an .ICO file: ICONDIR's idReserved 0, idType 1, then idCount
        return struct.unpack_from("<H", data, 4)[0] if len(data) >= 6 else 0
    if data[:2] != b"MZ":
        return -1
    try:
        pe = pefile.PE(data=data, fast_load=True)
        pe.parse_data_directories(directories=[pefile.DIRECTORY_ENTRY["IMAGE_DIRECTORY_ENTRY_RESOURCE"]])
    except pefile.PEFormatError:
        return -1
    for entry in getattr(pe, "DIRECTORY_ENTRY_RESOURCE", type("", (), {"entries": []})).entries:
        if entry.id == 14:  # RT_GROUP_ICON
            return len(entry.directory.entries)
    return 0


def extract_icon(emu, path: str, index: int) -> int:
    """ExtractIcon (Microsoft's page): with index -1 (0xFFFFFFFF) the number of icons in the file; otherwise an icon
    handle for the icon at `index`, 1 when the file isn't a program, library or icon file, and NULL when the file
    has no such icon (or isn't there)."""
    count = _icon_count(emu, path)
    if index == 0xFFFFFFFF:
        return max(count or 0, 0)
    if count == -1:
        return 1
    return 0x7F00 + (index & 0xFF) if count and index < count else 0


@api("ExtractIconA", 3)
def ExtractIconA(emu, inst, p_file, index):
    return extract_icon(emu, emu.cstr(p_file).decode("cp1252") if p_file else "", index)


@api("ExtractIconW", 3)
def ExtractIconW(emu, inst, p_file, index):
    return extract_icon(emu, filesystem._text(emu, p_file, True) if p_file else "", index)


def associated_icon(emu, path: str, index: int = 0) -> Tuple[int, str, int]:
    """The icon ExtractAssociatedIcon finds before its last resort (Wine's ExtractAssociatedIconW, iconcache.c):
    the icon at `index` in the file itself; or, for a file that isn't a program, library or icon file
    (ExtractIcon gives 1), the icon at `index` in the program its type opens with (FindExecutable). Returns (the
    icon, or 0 when neither has it; the file it came from; the index)."""
    icon = extract_icon(emu, path, index)
    if icon >= 2:
        return icon, path, index
    if icon == 1:
        buf = emu.alloc(520)
        if HANDLERS["FindExecutableW"][0](emu, emu.alloc_bytes(path.encode("utf-16-le") + b"\0\0"), 0, buf) > 32:
            program = filesystem._text(emu, buf, True)
            if program:
                found = extract_icon(emu, program, index)
                if found > 2:
                    return found, program, index
    return 0, path, index


def _extract_associated_icon(wide: bool):
    """ExtractAssociatedIcon, as Wine's ExtractAssociatedIconW: associated_icon; when that finds nothing, the
    caller's module gives its icon 2 (the file had no icon of its own) or 6 (nothing was found), and the path
    becomes that module's file name."""
    def fn(emu, inst, p_path, p_index):
        from . import user32
        from .winapi import module_file_name

        path = filesystem._text(emu, p_path, wide)
        index = emu.u16(p_index) if p_index else 0
        icon, found, at = associated_icon(emu, path, index)
        if icon:
            if found != path:
                emu.write(p_path, found.encode("utf-16-le") + b"\0\0" if wide else found.encode("cp1252") + b"\0")
            if p_index:
                emu.write(p_index, struct.pack("<H", at))
            return icon
        fallback = 2 if extract_icon(emu, path, index) == 1 else 6
        if p_index:
            emu.write(p_index, struct.pack("<H", fallback))
        module = module_file_name(emu, inst).decode("cp1252")
        if not module:
            return 0
        emu.write(p_path, module.encode("utf-16-le") + b"\0\0" if wide else module.encode("cp1252") + b"\0")
        return user32.LoadIconA(emu, inst, fallback)
    return fn


HANDLERS["ExtractAssociatedIconA"] = (_extract_associated_icon(False), 3)
HANDLERS["ExtractAssociatedIconW"] = (_extract_associated_icon(True), 3)


@api("ExtractIconExA", 5)
def ExtractIconExA(emu, p_file, index, p_large, p_small, count):
    total = max(_icon_count(emu, emu.cstr(p_file).decode("cp1252") if p_file else "") or 0, 0)
    if _signed32(index) == -1:
        return total
    n = max(0, min(count, total - index))
    for i in range(n):
        if p_large:
            emu.put_u32(p_large + 4 * i, 0x7F00)
        if p_small:
            emu.put_u32(p_small + 4 * i, 0x7F00)
    return n


def _signed32(v: int) -> int:
    return v - (1 << 32) if v & 0x80000000 else v


# ----- dropped files ----------------------------------------------------------------------------------------------
# HDROP is a global block holding DROPFILES (offset of the names, point, non-client flag, wide flag) and then the
# names, each NUL-terminated, ending with an empty one.


@api("DragAcceptFiles", 2)
def DragAcceptFiles(emu, hwnd, accept):
    from . import user32

    win = user32.windows(emu).get(hwnd)
    if win is not None:
        win.exstyle = (win.exstyle | 0x10) if accept else (win.exstyle & ~0x10)  # WS_EX_ACCEPTFILES
    return 0


def _drop_names(emu, hdrop) -> List[str]:
    p = HANDLERS["GlobalLock"][0](emu, hdrop)
    offset, x, y, nc, wide = struct.unpack("<IiiII", emu.read(p, 20))
    names, q = [], p + offset
    while True:
        if wide:
            raw = bytearray()
            while True:
                ch = emu.read(q + len(raw), 2)
                if ch == b"\0\0":
                    break
                raw += ch
            name, step = raw.decode("utf-16-le"), len(raw) + 2
        else:
            raw = emu.cstr(q)
            name, step = raw.decode("cp1252"), len(raw) + 1
        if not name:
            return names
        names.append(name)
        q += step


def _drag_query_file(wide: bool):
    def handler(emu, hdrop, index, buf, size):
        """The number of files dropped (index 0xFFFFFFFF), or one's name, cut to fit `size` characters; without a
        buffer, its length."""
        names = _drop_names(emu, hdrop)
        if index == 0xFFFFFFFF:
            return len(names)
        if index >= len(names):
            return 0
        unit = 2 if wide else 1
        data = names[index].encode("utf-16-le") if wide else names[index].encode("cp1252", "replace")
        if not buf:
            return len(data) // unit
        data = data[: (max(size, 1) - 1) * unit]
        emu.write(buf, data + b"\0" * unit)
        return len(data) // unit
    return handler


HANDLERS["DragQueryFileA"] = (_drag_query_file(False), 4)
HANDLERS["DragQueryFileW"] = (_drag_query_file(True), 4)


@api("DragQueryPoint", 2)
def DragQueryPoint(emu, hdrop, p_point):
    p = HANDLERS["GlobalLock"][0](emu, hdrop)
    offset, x, y, nc = struct.unpack("<IiiI", emu.read(p, 16))
    emu.write(p_point, struct.pack("<ii", x, y))
    return 0 if nc else 1


@api("DragFinish", 1)
def DragFinish(emu, hdrop):
    HANDLERS["GlobalFree"][0](emu, hdrop)
    return 0


def make_hdrop(emu, names: List[str], x: int = 0, y: int = 0) -> int:
    """For a driver: the HDROP Windows makes when files are dropped on a window (WM_DROPFILES's wParam)."""
    data = struct.pack("<IiiII", 20, x, y, 0, 0) + b"".join(n.encode("cp1252") + b"\0" for n in names) + b"\0"
    handle = HANDLERS["GlobalAlloc"][0](emu, 0x42, len(data))
    emu.write(HANDLERS["GlobalLock"][0](emu, handle), data)
    return handle


# ----- other programs and documents ---------------------------------------------------------------------------
# ShellExecute finds the command for the file as Wine's SHELL_execute does (dlls/shell32/shlexec.c): a program is
# run itself; a document by its class's shell\open\command (SE_ERR_NOASSOC without one); a folder by "explorer"
# with the folder; a URL by its protocol's shell\open\command; "www..." as "http://www...". The command is
# started as CreateProcess starts one (kernel._start_program), and ShellExecute gives 33 when it starts, else
# CreateProcess's error.

SE_ERR_FNF, SE_ERR_NOASSOC = 2, 31


def _association(emu, path: str) -> Optional[str]:
    """The command HKEY_CLASSES_ROOT gives for opening a file of this type."""
    ext = "." + path.rsplit(".", 1)[-1] if "." in path.rsplit("\\", 1)[-1] else ""
    if not ext:
        return None
    progid = _class_string(emu, ext)
    return _class_string(emu, f"{progid}\\shell\\open\\command") if progid else None


def _class_string(emu, key: str) -> Optional[str]:
    from . import registry

    name, value = registry._value(registry._values(emu, (0x80000000, key)), "")
    if value is None:
        return None
    return value[1].split(b"\0", 1)[0].decode("cp1252", "replace") or None


def _expand(command: str, target: str, params: str) -> str:
    """A class's command with %1 and %L as the file and %* as the parameters; the file is added, quoted, to a command
    that has no %1 or %L (Wine's SHELL_ArgifyW)."""
    if "%1" not in command and "%L" not in command:
        command += f' "{target}"'
    return command.replace("%1", target).replace("%L", target).replace("%*", params)


def shell_execute(emu, verb: str, file: str, params: str, folder: str, show: int) -> int:
    from . import kernel

    emu.events.append(("ShellExecute", verb, file, params, folder, show))
    full = filesystem.full_path(emu, file if not folder or ":" in file else folder.rstrip("\\") + "\\" + file)
    if full not in emu.files and not filesystem.is_dir(emu, full) and "://" not in file \
            and not file.lower().startswith("mailto:"):
        found = filesystem.search_path(emu, "", file, ".exe")
        full = found or full
    if full in emu.files:
        if full.endswith((".EXE", ".COM", ".BAT")):
            command = f'"{full}" {params}'.rstrip()
        else:
            command = _association(emu, full)
            if not command:
                return SE_ERR_NOASSOC
            command = _expand(command, full, params)
    elif filesystem.is_dir(emu, full):
        command = f'explorer "{full}"'
    elif "://" in file or file.lower().startswith("mailto:"):
        command = _class_string(emu, file.split(":", 1)[0] + "\\shell\\open\\command")
        if not command:
            return SE_ERR_NOASSOC
        command = _expand(command, file, params)
    elif file.lower().startswith("www"):
        return shell_execute(emu, verb, "http://" + file, "", "", show)
    else:
        return SE_ERR_FNF
    if kernel._start_program(emu, command) is None:
        return emu.last_error if 0 < emu.last_error <= 32 else 11  # ERROR_BAD_FORMAT
    return 33


def _shell_execute(wide: bool):
    def fn(emu, hwnd, p_verb, p_file, p_params, p_dir, show):
        text = (lambda p: filesystem._text(emu, p, wide) if p else "")
        return shell_execute(emu, text(p_verb) or "open", text(p_file), text(p_params), text(p_dir), show)
    return fn


HANDLERS["ShellExecuteA"] = (_shell_execute(False), 6)
HANDLERS["ShellExecuteW"] = (_shell_execute(True), 6)


def _shell_execute_ex(wide: bool):
    def handler(emu, p):
        """SHELLEXECUTEINFO, whose layout is the same for both, with ANSI or Unicode strings. A 64-bit program's has
        8-byte handles and pointers."""
        wider = emu.pointer_size == 8
        layout, instance = ("<2I5QI", 56) if wider else ("<8I", 32)
        size, mask, hwnd, verb, file, params, folder, show = struct.unpack(
            layout, emu.read(p, struct.calcsize(layout)))
        text = (lambda q: filesystem._text(emu, q, wide) if q else "")
        result = shell_execute(emu, text(verb) or "open", text(file), text(params), text(folder), show)
        emu.put_ptr(p + instance, result)  # hInstApp
        if result <= 32:
            emu.last_error = 2
            return 0
        return 1
    return handler


HANDLERS["ShellExecuteExA"] = (_shell_execute_ex(False), 1)
HANDLERS["ShellExecuteExW"] = (_shell_execute_ex(True), 1)


def _find_executable(wide: bool):
    def fn(emu, p_file, p_dir, buf):
        file = filesystem._text(emu, p_file, wide)
        folder = filesystem._text(emu, p_dir, wide) if p_dir else ""
        full = filesystem.full_path(emu, file if not folder else folder.rstrip("\\") + "\\" + file)
        if full not in emu.files:
            emu.write(buf, b"\0\0" if wide else b"\0")
            return SE_ERR_FNF
        if full.endswith(".EXE"):
            exe = full
        else:
            command = _association(emu, full)
            if not command:
                emu.write(buf, b"\0\0" if wide else b"\0")
                return SE_ERR_NOASSOC
            exe = command.strip().strip('"').split('"', 1)[0].split(" ", 1)[0] if command.startswith('"') \
                else command.split(" ", 1)[0]
        emu.write(buf, exe.encode("utf-16-le") + b"\0\0" if wide else exe.encode("cp1252") + b"\0")
        return 33
    return fn


HANDLERS["FindExecutableA"] = (_find_executable(False), 3)
HANDLERS["FindExecutableW"] = (_find_executable(True), 3)

ABM_GETSTATE, ABM_GETTASKBARPOS = 4, 5


@api("SHQueryUserNotificationState", 1)
def SHQueryUserNotificationState(emu, p_state):
    """Whether programs may show notifications (Windows Vista and later): QUNS_ACCEPTS_NOTIFICATIONS (5), the state when
    nothing speaks against it. The machine isn't locked, and nothing here runs full screen or in presentation mode."""
    emu.put_u32(p_state, 5)
    return 0


@api("SHAppBarMessage", 2)
def SHAppBarMessage(emu, message, p_data):
    """The taskbar is along the bottom of the 1024 by 768 screen, 28 pixels high, always on top."""
    if message == ABM_GETTASKBARPOS and p_data:
        emu.write(p_data + 12, struct.pack("<I4i", 3, 0, 740, 1024, 768))  # uEdge ABE_BOTTOM, rc
        return 1
    if message == ABM_GETSTATE:
        return 2  # ABS_ALWAYSONTOP
    return 0


@api("Shell_NotifyIconA", 2)
def Shell_NotifyIconA(emu, message, p_data):
    size, hwnd, ident, flags, callback, icon = struct.unpack("<6I", emu.read(p_data, 24))
    tip = emu.cstr(p_data + 24).decode("cp1252") if flags & 4 else None
    icons = emu.state.setdefault("tray_icons", {})
    if message == 2:  # NIM_DELETE
        icons.pop((hwnd, ident), None)
    else:
        icons[(hwnd, ident)] = {"flags": flags, "callback": callback, "icon": icon, "tip": tip}
    emu.events.append(("Shell_NotifyIcon", message, hwnd, ident, tip))
    return 1


const("SHChangeNotify", 4, 0)
const("SHELL32#65", 1, 0)  # InvalidateDriveType: forget a drive's cached type
HANDLERS["InvalidateDriveType"] = HANDLERS["SHELL32#65"]
const("SHELL32#66", 1, 0)  # IsNetDrive: 0, the drive isn't a network drive (the machine has none)


@api("DllGetClassObject", 3)
def DllGetClassObject(emu, p_clsid, p_iid, p_out):
    """No shell class is made here: CLASS_E_CLASSNOTAVAILABLE, as for a class the DLL does not have."""
    if p_out:
        emu.put_u32(p_out, 0)
    return 0x80040111


SHGDFIL_FINDDATA = 1


def _data_from_pidl(wide: bool):
    def fn(emu, p_folder, pidl, fmt, p_out, size):
        folder = objects(emu).get(p_folder)
        items = (folder.items if isinstance(folder, ShellFolder) else []) + read_pidl(emu, pidl)
        path = path_of(items)
        if fmt != SHGDFIL_FINDDATA:
            return E_INVALIDARG
        if path is None:
            return E_INVALIDARG
        full = filesystem.full_path(emu, path)
        directory = filesystem.is_dir(emu, full)
        if not directory and full not in emu.files:
            return 0x80070002
        name = full.rstrip("\\").rsplit("\\", 1)[-1]
        filesystem._find_data(emu, p_out, name.upper(), full, directory, wide)
        return S_OK
    return fn


HANDLERS["SHGetDataFromIDListA"] = HANDLERS["SHGetDataFromIDList"] = (_data_from_pidl(False), 5)
HANDLERS["SHGetDataFromIDListW"] = (_data_from_pidl(True), 5)
