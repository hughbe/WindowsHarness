"""COMDLG32's Open and Save As dialogs (GetOpenFileNameA, GetSaveFileNameA), modelled on Windows NT 4.0's
Explorer-style dialog. COMDLG32 is a Windows DLL, so this is a model in Python and not the DLL itself.

The dialog is a real modal dialog run by the dialog manager (user32.modal_dialog). Its own procedure is the Python
function `_proc`, as COMDLG32's procedure is native code inside a #32770 dialog. The controls have Windows' ids and
template, from top to bottom:
- "Look in:" (stc4) with the folder chain (cmb2);
- the folder's contents (lst2, a SysListView32 in list view, standing for the shell's view);
- "File name:" (stc3, edt1) and "Files of type:" (stc2, cmb1);
- "Open as read-only" (chx1);
- Open or Save (IDOK), Cancel (IDCANCEL) and Help (pshHelp, shown with OFN_SHOWHELP).
The toolbar (Up One Level, Create New Folder, List and Details) is not modelled.

A program's hook works as in Windows:
- With OFN_EXPLORER, the hook is the procedure of a child dialog (the program's template with OFN_ENABLETEMPLATE,
  else an empty one). It gets WM_INITDIALOG with the OPENFILENAMEA and then WM_NOTIFY CDN_INITDONE,
  CDN_FOLDERCHANGE, CDN_SELCHANGE, CDN_TYPECHANGE, CDN_HELP and CDN_FILEOK. A nonzero DWL_MSGRESULT for
  CDN_FILEOK keeps the dialog open. The program asks the dialog with the CDM_ messages.
- Without OFN_EXPLORER, the hook sees the dialog's own messages first, and gets the registered message
  "commdlg_FileNameOK" before the dialog closes.
The child dialog and the dialog's own controls are placed as Wine places them (ArrangeCtrlPositions and
FILEDLG95_ResizeControls in dlls/comdlg32/filedlg.c): the child's stc32 (0x45F) marks where the standard controls
go, the child's controls right of or below it move right of or below them, and the dialog grows to hold the child.

Pressing Open does what Windows does with the File name text:
- a name with * or ? becomes the filter;
- a folder is opened;
- otherwise the name is taken relative to the open folder. A name with no extension gets lpstrDefExt (for Open,
  only if that file exists). OFN_FILEMUSTEXIST, OFN_PATHMUSTEXIST, OFN_CREATEPROMPT and OFN_OVERWRITEPROMPT ask
  or refuse with a message box. A file that exists and that another program has open without sharing it is a
  sharing violation: unless OFN_SHAREAWARE, the hook gets CDN_SHAREVIOLATION, and its answer (OFN_SHAREWARN,
  OFN_SHARENOWARN, OFN_SHAREFALLTHROUGH) warns and stays, stays, or takes the name.
Then the OPENFILENAMEA is filled in: lpstrFile, nFileOffset, nFileExtension, lpstrFileTitle, nFilterIndex,
OFN_READONLY and OFN_EXTENSIONDIFFERENT. Unless OFN_NOCHANGEDIR, the current directory becomes the file's folder.
The message boxes are Wine's (dlls/comdlg32/filedlg.c and comdlg32.rc): "Path does not exist" and "File does not
exist" with MB_ICONHAND and no caption; "File does not exist.\nDo you want to create file?" and "File already
exists.\nDo you want to replace it?" with MB_YESNO | MB_ICONEXCLAMATION and the dialog's title.

A test can answer the dialog as a user would: emu.state["file_dialog_paths"] lists paths, and for each dialog
the next one is typed into File name and Enter pressed. A path the dialog refuses is followed by Escape. None in
the list is Cancel clicked. With no path to type and no emu.run_modal_dialogs, the dialog is cancelled without
being shown, as other modal dialogs are; with emu.run_modal_dialogs and the list empty, the dialog is shown and
waits for the program's driver (its steps work it as a user would).

Cancel, the Escape key or the close box ends the dialog with IDCANCEL: GetOpenFileName and GetSaveFileName return
zero, and CommDlgExtendedError then returns zero, as Microsoft's documentation of the two functions and of
CommDlgExtendedError says for a dialog the user cancelled or closed.
"""

from __future__ import annotations

import fnmatch
import struct
from typing import List, Optional, Tuple

from .winapi import HANDLERS, api

# OPENFILENAMEA
OFN_SIZE = 0x4C
O_OWNER, O_INSTANCE, O_FILTER, O_CUSTOM_FILTER, O_FILTER_INDEX = 0x04, 0x08, 0x0C, 0x10, 0x18
O_FILE, O_MAX_FILE, O_FILE_TITLE, O_MAX_FILE_TITLE, O_INITIAL_DIR, O_TITLE = 0x1C, 0x20, 0x24, 0x28, 0x2C, 0x30
O_FLAGS, O_FILE_OFFSET, O_FILE_EXTENSION, O_DEF_EXT, O_HOOK, O_TEMPLATE = 0x34, 0x38, 0x3A, 0x3C, 0x44, 0x48

OFN_READONLY, OFN_OVERWRITEPROMPT, OFN_HIDEREADONLY, OFN_NOCHANGEDIR = 0x1, 0x2, 0x4, 0x8
OFN_SHOWHELP, OFN_ENABLEHOOK, OFN_ENABLETEMPLATE, OFN_ENABLETEMPLATEHANDLE = 0x10, 0x20, 0x40, 0x80
OFN_EXTENSIONDIFFERENT, OFN_PATHMUSTEXIST, OFN_FILEMUSTEXIST, OFN_CREATEPROMPT = 0x400, 0x800, 0x1000, 0x2000
OFN_ALLOWMULTISELECT, OFN_EXPLORER = 0x200, 0x80000
OFN_SHAREAWARE = 0x4000
OFN_SHAREWARN, OFN_SHARENOWARN, OFN_SHAREFALLTHROUGH = 0, 1, 2  # a hook's answer to CDN_SHAREVIOLATION (commdlg.h)

# control ids (dlgs.h)
STC2, STC3, STC4, CHX1, PSH_HELP, LST2, CMB1, CMB2, EDT1 = 0x441, 0x442, 0x443, 0x410, 0x40E, 0x461, 0x470, 0x471, 0x480
IDOK, IDCANCEL = 1, 2

CDN_INITDONE, CDN_SELCHANGE, CDN_FOLDERCHANGE, CDN_HELP, CDN_FILEOK, CDN_TYPECHANGE = -601, -602, -603, -605, -606, -607
CDN_SHAREVIOLATION = -604
CDM_GETSPEC, CDM_GETFILEPATH, CDM_GETFOLDERPATH, CDM_GETFOLDERIDLIST = 0x464, 0x465, 0x466, 0x467
CDM_SETCONTROLTEXT, CDM_HIDECONTROL, CDM_SETDEFEXT = 0x468, 0x469, 0x46A
FNERR_BUFFERTOOSMALL = 0x3003

WM_INITDIALOG, WM_COMMAND, WM_NOTIFY, WM_SETTEXT, WM_GETTEXT = 0x0110, 0x0111, 0x004E, 0x000C, 0x000D
CB_ADDSTRING, CB_SETCURSEL, CB_GETCURSEL, CB_SETITEMDATA, CB_GETITEMDATA = 0x143, 0x14E, 0x147, 0x151, 0x150
CBN_SELCHANGE, BN_CLICKED, BM_GETCHECK, BM_SETCHECK = 1, 0, 0xF0, 0xF1
MB_OK, MB_YESNO, MB_ICONHAND, MB_ICONEXCLAMATION, IDYES = 0x0, 0x4, 0x10, 0x30, 6
VK_RETURN, VK_ESCAPE = 0x0D, 0x1B

WS_CHILD, WS_VISIBLE, WS_TABSTOP, WS_GROUP, WS_BORDER, WS_VSCROLL = (
    0x40000000, 0x10000000, 0x10000, 0x20000, 0x800000, 0x200000)
DS_3DLOOK, DS_SETFONT, DS_MODALFRAME, DS_CONTROL, DS_CONTEXTHELP = 0x4, 0x40, 0x80, 0x400, 0x2000
WS_POPUP, WS_CAPTION, WS_SYSMENU, WS_CLIPSIBLINGS = 0x80000000, 0xC00000, 0x80000, 0x04000000


def _template(save: bool, flags: int, title: str):
    """NT 4.0's NEWFILEOPENORD template (280 by 164 dialog units, 8-point MS Sans Serif)."""
    from .dialogs import ControlTemplate as C, Template

    static, combo = WS_VISIBLE | WS_GROUP, WS_VISIBLE | WS_TABSTOP | WS_VSCROLL | 0x3  # CBS_DROPDOWNLIST
    button = WS_VISIBLE | WS_TABSTOP | WS_GROUP
    controls = [
        C(STC4, "STATIC", "Look &in:", static, (7, 9, 41, 8)),
        C(CMB2, "COMBOBOX", "", combo, (49, 7, 133, 300)),
        # LVS_LIST | LVS_SHAREIMAGELISTS | LVS_AUTOARRANGE, and LVS_SINGLESEL unless several files may be chosen
        C(LST2, "SysListView32", "", WS_VISIBLE | WS_TABSTOP | WS_BORDER | 0x3 | 0x40 | 0x100
          | (0 if flags & OFN_ALLOWMULTISELECT else 0x4), (4, 26, 272, 85)),
        C(STC3, "STATIC", "File &name:", static, (5, 117, 48, 8)),
        C(EDT1, "EDIT", "", WS_VISIBLE | WS_TABSTOP | WS_BORDER | 0x80, (54, 115, 155, 12)),  # ES_AUTOHSCROLL
        C(STC2, "STATIC", "Save as &type:" if save else "Files of &type:", static, (5, 134, 48, 8)),
        C(CMB1, "COMBOBOX", "", combo, (54, 132, 155, 100)),
        C(CHX1, "BUTTON", "Open as &read-only", (0 if flags & OFN_HIDEREADONLY else WS_VISIBLE) | WS_TABSTOP | 0x3,
          (54, 148, 74, 10)),  # BS_AUTOCHECKBOX
        C(IDOK, "BUTTON", "&Save" if save else "&Open", button | 0x1, (222, 115, 50, 14)),  # BS_DEFPUSHBUTTON
        C(IDCANCEL, "BUTTON", "Cancel", button, (222, 132, 50, 14)),
        C(PSH_HELP, "BUTTON", "&Help", (WS_VISIBLE if flags & OFN_SHOWHELP else 0) | WS_TABSTOP | WS_GROUP,
          (222, 148, 50, 14)),
    ]
    style = DS_MODALFRAME | DS_3DLOOK | DS_CONTEXTHELP | DS_SETFONT | WS_POPUP | WS_CAPTION | WS_SYSMENU
    return Template(style, title, (0, 0, 280, 164), controls, font=(8, "MS Sans Serif"))


# ----- paths: kept as the program and the user spelled them, compared ignoring case ----------------------------------


def _normalise(path: str) -> str:
    """An absolute path with "." and ".." taken out, keeping its case."""
    path = path.replace("/", "\\")
    prefix = "\\\\" if path.startswith("\\\\") else ""
    out: List[str] = []
    for part in path[len(prefix):].split("\\"):
        part = part.rstrip(" ") if part not in (".", "..") else part
        if part in ("", "."):
            continue
        if part == "..":
            if len(out) > 1:
                out.pop()
            continue
        out.append(part)
    if not prefix and out and len(out[0]) == 2 and out[0][1] == ":":
        out[0] = out[0].upper()
    result = prefix + "\\".join(out)
    return result + "\\" if len(out) == 1 and not prefix else result


def _resolve(emu, folder: str, text: str) -> str:
    """Where `text`, typed in the dialog, points: relative to the open folder, its drive, or absolute.

    A drive and a relative path ("D:notes.txt") is not taken relative to the open folder: Wine's dialog
    (COMDLG32_GetCanonicalPath in dlls/comdlg32/filedlg.c) keeps a path with a drive letter as it is, and the file
    system then resolves it as RtlGetFullPathName does (dlls/ntdll/path.c): from the current directory when that is
    on the same drive, else from the drive's root."""
    from . import filesystem

    text = text.replace("/", "\\")
    if text.startswith("\\\\") or (len(text) >= 2 and text[1] == ":" and text[2:3] == "\\"):
        return _normalise(text)
    if len(text) >= 2 and text[1] == ":":
        here = filesystem.cwd(emu)
        base = here if here[:2].upper() == text[:2].upper() else text[:2] + "\\"
        return _normalise(base.rstrip("\\") + "\\" + text[2:])
    if text.startswith("\\"):
        return _normalise(folder[:2] + text)
    return _normalise(folder.rstrip("\\") + "\\" + text)


def _exists(emu, path: str) -> bool:
    return path.upper() in emu.files


def _is_dir(emu, path: str) -> bool:
    from . import filesystem

    return filesystem.is_dir(emu, path.upper())


def _split_name(path: str) -> Tuple[str, str]:
    """(folder, name) of a full path."""
    head, _, name = path.rstrip("\\").rpartition("\\")
    return (head + "\\" if len(head) == 2 and head[1] == ":" else head), name


# ----- the dialog's state --------------------------------------------------------------------------------------------


def _pairs(emu, p: int) -> List[Tuple[str, str]]:
    """lpstrFilter's (description, patterns) pairs, which end at an empty string."""
    out: List[Tuple[str, str]] = []
    while p and emu.read(p, 1) != b"\0":
        text = emu.cstr(p)
        p += len(text) + 1
        patterns = emu.cstr(p)
        p += len(patterns) + 1
        out.append((text.decode("cp1252", "replace"), patterns.decode("cp1252", "replace")))
    return out


def _state(emu, hwnd: int) -> dict:
    from . import user32

    return user32.windows(emu)[hwnd].__dict__["file_dialog"]


def _item(emu, dialog: int, ident: int) -> int:
    from . import user32

    for child in user32.windows(emu)[dialog].children:
        win = user32.windows(emu).get(child)
        if win is not None and win.menu == ident:
            return child
    return 0


def _get_text(emu, hwnd: int) -> str:
    from . import user32

    win = user32.windows(emu).get(hwnd)
    return win.text.decode("cp1252", "replace") if win else ""


def _set_text(emu, hwnd: int, text: str) -> None:
    from . import user32

    if hwnd:
        user32.send(emu, hwnd, WM_SETTEXT, 0, emu.alloc_bytes(text.encode("cp1252", "replace") + b"\0"))


def _patterns(st: dict) -> List[str]:
    if st.get("spec"):
        return st["spec"].split(";")
    if not st["filters"]:
        return ["*.*"]
    return st["filters"][st["index"]][1].split(";")


def _matches(name: str, patterns: List[str]) -> bool:
    for pattern in patterns:
        pattern = pattern.strip().upper()
        if pattern in ("*.*", "*") or fnmatch.fnmatchcase(name.upper(), pattern.replace("[", "[[]")):
            return True
    return False


def _contents(emu, st: dict) -> List[Tuple[str, bool]]:
    """What the list shows of the open folder: its folders, then the files the filter lets through, by name."""
    from . import filesystem

    found = filesystem.entries(emu, st["folder"].upper())
    shown = []
    for name, path, directory in found:
        spelt = filesystem._display(emu, path).replace("/", "\\").rsplit("\\", 1)[-1]
        shown.append((spelt if spelt.upper() == name else name, directory))
    folders = [(n, True) for n, d in shown if d]
    files = [(n, False) for n, d in shown if not d and _matches(n, _patterns(st))]
    return folders + files


def _fill_list(emu, dialog: int) -> None:
    from . import listview, shell32, user32

    st = _state(emu, dialog)
    lst = _item(emu, dialog, LST2)
    user32.send(emu, lst, listview.LVM_DELETEALLITEMS)
    st["items"] = _contents(emu, st)
    p = emu.alloc(40)
    for k, (name, directory) in enumerate(st["items"]):
        text = emu.alloc_bytes(name.encode("cp1252", "replace") + b"\0")
        # LVIF_TEXT | LVIF_IMAGE | LVIF_PARAM; the image is the item's index in the system image list, as the
        # shell's view gives it (shell32.icon_index)
        image = shell32.icon_index(emu, st["folder"].rstrip("\\") + "\\" + name, directory)
        emu.write(p, struct.pack("<IiiIIIiiIi", 0x7, k, 0, 0, 0, text, 0, image, k, 0))
        user32.send(emu, lst, listview.LVM_INSERTITEMA, 0, p)


def _fill_look_in(emu, dialog: int) -> None:
    """The folder chain: every drive with something on it, and the open folder's ancestors under its drive."""
    from . import user32

    st = _state(emu, dialog)
    combo = _item(emu, dialog, CMB2)
    user32.send(emu, combo, 0x14B)  # CB_RESETCONTENT
    drives = sorted({k[:2] for k in emu.files if len(k) > 2 and k[1] == ":"} | {"C:", st["folder"][:2].upper()})
    chain: List[str] = []
    path = st["folder"].rstrip("\\")
    while len(path) > 2:
        chain.insert(0, path)
        path = path.rsplit("\\", 1)[0]
    st["look_in"] = []
    for drive in drives:
        st["look_in"].append(drive + "\\")
        if drive == st["folder"][:2].upper():
            st["look_in"].extend(chain)
    current = 0
    for k, path in enumerate(st["look_in"]):
        name = "(" + path[:2] + ")" if len(path) == 3 else path.rsplit("\\", 1)[-1]
        user32.send(emu, combo, CB_ADDSTRING, 0, emu.alloc_bytes(name.encode("cp1252", "replace") + b"\0"))
        if path.upper().rstrip("\\") == st["folder"].upper().rstrip("\\"):
            current = k
    user32.send(emu, combo, CB_SETCURSEL, current)


def _notify(emu, dialog: int, code: int, file: str = "") -> int:
    """WM_NOTIFY to an Explorer-style hook's dialog: OFNOTIFYA (NMHDR from the dialog, lpOFN, pszFile: `file`, for
    CDN_SHAREVIOLATION). The answer is what the hook leaves in DWL_MSGRESULT."""
    from . import user32

    st = _state(emu, dialog)
    hook = st.get("hook_dialog")
    if not hook or hook not in user32.windows(emu):
        return 0
    p = emu.alloc(20)
    name = emu.alloc_bytes(file.encode("cp1252", "replace") + b"\0") if file else 0
    emu.write(p, struct.pack("<IIiII", dialog, 0, code, st["ofn"], name))
    return user32.send(emu, hook, WM_NOTIFY, 0, p)


def _open_folder(emu, dialog: int, folder: str) -> None:
    st = _state(emu, dialog)
    st["folder"] = folder
    _fill_look_in(emu, dialog)
    _fill_list(emu, dialog)
    _notify(emu, dialog, CDN_FOLDERCHANGE)


def _message(emu, dialog: int, text: str, flags: int, titled: bool = True) -> int:
    """A message box over the dialog, captioned with the dialog's title, or with none when not `titled` (Wine's
    FILEDLG95_OnOpenMessage, which reports the dialog's errors)."""
    from . import winapi

    st = _state(emu, dialog)
    body = emu.alloc_bytes(text.encode("cp1252", "replace") + b"\0")
    caption = emu.alloc_bytes((st["title"] if titled else "").encode("cp1252", "replace") + b"\0")
    return HANDLERS["MessageBoxA"][0](emu, dialog, body, caption, flags) if "MessageBoxA" in HANDLERS else \
        winapi.MessageBoxA(emu, dialog, body, caption, flags)


def _focus_name(emu, dialog: int) -> None:
    from . import user32

    user32._dialog_set_focus(emu, dialog, _item(emu, dialog, EDT1))


# ----- the dialog procedure ------------------------------------------------------------------------------------------


def _proc(emu, hwnd, msg, wparam, lparam) -> int:
    from . import user32

    st = user32.windows(emu)[hwnd].__dict__.get("file_dialog")
    if st is None:
        return 0
    old_hook = st["flags"] & OFN_ENABLEHOOK and not st["flags"] & OFN_EXPLORER and st["hook"]
    if old_hook and msg != WM_INITDIALOG:  # an old-style hook sees the dialog's messages first
        if emu.call(st["hook"], hwnd, msg, wparam, lparam & 0xFFFFFFFF):
            return 1
    if msg == WM_INITDIALOG:
        return _init(emu, hwnd, st)
    if msg == WM_COMMAND:
        ident, code = wparam & 0xFFFF, (wparam >> 16) & 0xFFFF
        if ident == IDOK and code == BN_CLICKED:
            _ok(emu, hwnd)
            return 1
        if ident == IDCANCEL and code == BN_CLICKED:
            user32.EndDialog(emu, hwnd, IDCANCEL)
            return 1
        if ident == PSH_HELP and code == BN_CLICKED:
            _notify(emu, hwnd, CDN_HELP)
            owner = emu.u32(st["ofn"] + O_OWNER)
            if owner in user32.windows(emu):  # HELPMSGSTRING, to the owner
                message = user32.RegisterWindowMessageA(emu, emu.alloc_bytes(b"commdlg_help\0"))
                user32.send(emu, owner, message, hwnd, st["ofn"])
            return 1
        if ident == CMB1 and code == CBN_SELCHANGE:
            st["index"] = max(user32.send(emu, lparam, CB_GETCURSEL), 0)
            st["spec"] = None
            _fill_list(emu, hwnd)
            _notify(emu, hwnd, CDN_TYPECHANGE)
            return 1
        if ident == CMB2 and code == CBN_SELCHANGE:
            k = user32.send(emu, lparam, CB_GETCURSEL)
            if 0 <= k < len(st["look_in"]):
                _open_folder(emu, hwnd, st["look_in"][k])
            return 1
        return 0
    if msg == WM_NOTIFY:
        return _list_notify(emu, hwnd, st, lparam)
    if msg == CDM_GETSPEC:
        return _answer(emu, _get_text(emu, _item(emu, hwnd, EDT1)), wparam, lparam)
    if msg == CDM_GETFILEPATH:
        return _answer(emu, _resolve(emu, st["folder"], _get_text(emu, _item(emu, hwnd, EDT1))), wparam, lparam)
    if msg == CDM_GETFOLDERPATH:
        return _answer(emu, st["folder"], wparam, lparam)
    if msg == CDM_GETFOLDERIDLIST:
        # The open folder's item ID list, copied if it fits in wParam bytes, and its size either way (Wine's
        # FILEDLG95_HandleCustomDialogMessages: ILGetSize, then memcpy when it fits)
        from . import shell32

        items = shell32.read_pidl(emu, shell32.pidl_for_path(emu, st["folder"]))
        pidl = b"".join(struct.pack("<H", len(i) + 2) + i for i in items) + b"\0\0"
        if lparam and len(pidl) <= wparam:
            emu.write(lparam, pidl)
        return _reply(emu, hwnd, len(pidl))
    if msg == CDM_SETCONTROLTEXT:
        _set_text(emu, _item(emu, hwnd, wparam), emu.cstr(lparam).decode("cp1252", "replace") if lparam else "")
        return _reply(emu, hwnd, 1)
    if msg == CDM_HIDECONTROL:
        control = _item(emu, hwnd, wparam)
        if control:
            user32.show_window(emu, control, 0)
        return _reply(emu, hwnd, 1)
    if msg == CDM_SETDEFEXT:
        st["def_ext"] = emu.cstr(lparam).decode("cp1252", "replace") if lparam else ""
        return _reply(emu, hwnd, 1)
    return 0


def _reply(emu, hwnd: int, value: int) -> int:
    """A handled message's answer, left in DWL_MSGRESULT as a dialog procedure leaves it."""
    from . import user32

    win = user32.windows(emu)[hwnd]
    struct.pack_into("<I", win.extra, 0, value & 0xFFFFFFFF)
    return 1


def _answer(emu, text: str, size: int, buf: int) -> int:
    """A CDM_GET* answer: the text copied if it fits, and its size with the NUL either way."""
    from . import user32

    data = text.encode("cp1252", "replace") + b"\0"
    if buf and size >= len(data):
        emu.write(buf, data)
    hwnd = emu.state.get("file_dialog_answering", 0)
    return len(data) if not hwnd else _reply(emu, hwnd, len(data))


def _init(emu, hwnd: int, st: dict) -> int:
    from . import dialogs, user32

    p = st["ofn"]
    if st["filters"]:
        combo = _item(emu, hwnd, CMB1)
        for text, _ in st["filters"]:
            user32.send(emu, combo, CB_ADDSTRING, 0, emu.alloc_bytes(text.encode("cp1252", "replace") + b"\0"))
        user32.send(emu, combo, CB_SETCURSEL, st["index"])
    if st["flags"] & OFN_READONLY:
        user32.send(emu, _item(emu, hwnd, CHX1), BM_SETCHECK, 1)
    _set_text(emu, _item(emu, hwnd, EDT1), st["name"])
    if any(c in st["name"] for c in "*?"):
        st["spec"] = st["name"]
    flags, hook = st["flags"], st["hook"]
    if flags & OFN_ENABLEHOOK and hook and not flags & OFN_EXPLORER:
        emu.call(hook, hwnd, WM_INITDIALOG, 0, p)  # an old-style hook gets the dialog's WM_INITDIALOG
    elif flags & OFN_EXPLORER and (flags & (OFN_ENABLEHOOK | OFN_ENABLETEMPLATE | OFN_ENABLETEMPLATEHANDLE)):
        instance = emu.u32(p + O_INSTANCE)
        child = None
        if flags & OFN_ENABLETEMPLATEHANDLE:
            child = dialogs.parse(emu.read(instance, 0x4000))
        elif flags & OFN_ENABLETEMPLATE:
            name = emu.u32(p + O_TEMPLATE)
            child = dialogs.template(emu, emu.cstr(name).decode("cp1252") if name >= 0x10000 else name, instance)
        if child is None:
            child = dialogs.Template(WS_CHILD | WS_CLIPSIBLINGS | DS_CONTROL | DS_3DLOOK, "", (0, 0, 0, 0), [])
        child.style |= WS_CHILD | DS_CONTROL
        child.style &= ~WS_POPUP & 0xFFFFFFFF
        made = user32._create_dialog(emu, instance, child, hwnd, hook if flags & OFN_ENABLEHOOK else 0, p)
        st["hook_dialog"] = made if made in user32.windows(emu) else 0
        if st["hook_dialog"]:
            _resize_controls(emu, hwnd, made, flags, st["save"])
            user32.show_window(emu, st["hook_dialog"], 5)  # SW_SHOW
    st["folder"] = st["folder"]
    _fill_look_in(emu, hwnd)
    _fill_list(emu, hwnd)
    _focus_name(emu, hwnd)
    # CDN_INITDONE, then the first CDN_FOLDERCHANGE, as Wine's dialog sends them at the end of its WM_INITDIALOG
    # (FileOpenDlgProc95 in dlls/comdlg32/filedlg.c)
    _notify(emu, hwnd, CDN_INITDONE)
    _notify(emu, hwnd, CDN_FOLDERCHANGE)
    return 0  # the focus is set


def _list_notify(emu, hwnd: int, st: dict, p: int) -> int:
    from . import listview, user32

    source, ident, code = struct.unpack("<IIi", emu.read(p, 12))
    if ident != LST2:
        return 0
    if code == listview.LVN_ITEMCHANGED:
        index, _, new, old, changed = struct.unpack("<iiIII", emu.read(p + 12, 20))
        if changed & listview.LVIF_STATE and new & listview.LVIS_SELECTED and not old & listview.LVIS_SELECTED \
                and 0 <= index < len(st["items"]):
            name, directory = st["items"][index]
            if not directory:
                _set_text(emu, _item(emu, hwnd, EDT1), name)
            _notify(emu, hwnd, CDN_SELCHANGE)
        return 0
    if code in (listview.NM_DBLCLK, listview.NM_RETURN):
        chosen = listview.selected(emu, user32.windows(emu)[source])
        if chosen and 0 <= chosen[0] < len(st["items"]):
            name, directory = st["items"][chosen[0]]
            if directory:
                _open_folder(emu, hwnd, _resolve(emu, st["folder"], name))
            else:
                _set_text(emu, _item(emu, hwnd, EDT1), name)
                _ok(emu, hwnd)
        return _reply(emu, hwnd, 1) if code == listview.NM_RETURN else 0
    return 0


# ----- Open / Save ---------------------------------------------------------------------------------------------------


def _ok(emu, hwnd: int) -> None:
    """The Open or Save button, or Enter."""
    from . import listview, user32

    st = _state(emu, hwnd)
    focus = user32._state(emu)["focus"]
    if focus == _item(emu, hwnd, LST2):  # Enter on a folder in the list opens it
        chosen = listview.selected(emu, user32.windows(emu)[focus])
        if chosen and 0 <= chosen[0] < len(st["items"]) and st["items"][chosen[0]][1]:
            _open_folder(emu, hwnd, _resolve(emu, st["folder"], st["items"][chosen[0]][0]))
            return
    text = _get_text(emu, _item(emu, hwnd, EDT1)).strip()
    if text.startswith('"') and text.endswith('"') and len(text) > 1:
        text = text[1:-1]
    if not text:
        return
    if any(c in text for c in "*?"):  # a pattern: the list shows what it matches
        folder, spec = _split_name(_resolve(emu, st["folder"], text))
        if _is_dir(emu, folder):
            st["spec"] = spec
            _open_folder(emu, hwnd, folder) if folder.upper() != st["folder"].upper() else _fill_list(emu, hwnd)
        _focus_name(emu, hwnd)
        return
    path = _resolve(emu, st["folder"], text)
    if _is_dir(emu, path) and not _exists(emu, path):
        _set_text(emu, _item(emu, hwnd, EDT1), "")
        _open_folder(emu, hwnd, path)
        return
    folder, name = _split_name(path)
    flags, ext = st["flags"], st["def_ext"]
    if ext and "." not in name:
        with_ext = path + "." + ext
        if st["save"] or _exists(emu, with_ext):
            path, name = with_ext, name + "." + ext
    if not _is_dir(emu, folder):
        if st["save"] or flags & (OFN_PATHMUSTEXIST | OFN_FILEMUSTEXIST):
            _message(emu, hwnd, "Path does not exist", MB_OK | MB_ICONHAND, titled=False)
            _focus_name(emu, hwnd)
            return
    exists = _exists(emu, path)
    if not st["save"] and not exists:
        if flags & OFN_FILEMUSTEXIST:
            _message(emu, hwnd, "File does not exist", MB_OK | MB_ICONHAND, titled=False)
            _focus_name(emu, hwnd)
            return
        if flags & OFN_CREATEPROMPT and _message(
                emu, hwnd, "File does not exist.\nDo you want to create file?",
                MB_YESNO | MB_ICONEXCLAMATION) != IDYES:
            _focus_name(emu, hwnd)
            return
    if st["save"] and exists and flags & OFN_OVERWRITEPROMPT:
        if _message(emu, hwnd, "File already exists.\nDo you want to replace it?",
                    MB_YESNO | MB_ICONEXCLAMATION) != IDYES:
            _focus_name(emu, hwnd)
            return
    if st["save"] and not exists and flags & OFN_CREATEPROMPT and _message(
            emu, hwnd, "File does not exist.\nDo you want to create file?",
            MB_YESNO | MB_ICONEXCLAMATION) != IDYES:
        _focus_name(emu, hwnd)
        return
    if exists and not flags & OFN_SHAREAWARE and _sharing_violation(emu, path):
        # CDN_SHAREVIOLATION (Explorer-style; the old-style hook's SHAREVISTRING message isn't modelled): with
        # OFN_SHAREWARN (0), the standard warning and the dialog stays; OFN_SHARENOWARN stays without it;
        # OFN_SHAREFALLTHROUGH takes the name.
        answer = _notify(emu, hwnd, CDN_SHAREVIOLATION, path) if flags & OFN_EXPLORER else OFN_SHAREWARN
        if answer != OFN_SHAREFALLTHROUGH:
            if answer == OFN_SHAREWARN:
                # Microsoft's documentation says only "the standard warning message", and Wine's dialog has none.
                # The text is Windows' message for the error the dialog got, ERROR_SHARING_VIOLATION (FormatMessage,
                # System Error Codes 32), shown as Wine's dialog shows its other errors (FILEDLG95_OnOpenMessage).
                _message(emu, hwnd, "The process cannot access the file because it is being used by another "
                         "process.", MB_OK | MB_ICONHAND, titled=False)
            _focus_name(emu, hwnd)
            return
    if not _fill_result(emu, hwnd, st, path):
        user32.EndDialog(emu, hwnd, IDCANCEL)
        return
    if _notify(emu, hwnd, CDN_FILEOK):  # the hook refuses: the dialog stays
        return
    old_hook = flags & OFN_ENABLEHOOK and not flags & OFN_EXPLORER and st["hook"]
    if old_hook:
        message = user32.RegisterWindowMessageA(emu, emu.alloc_bytes(b"commdlg_FileNameOK\0"))
        emu.call(st["hook"], hwnd, message, 0, st["ofn"])
        if struct.unpack_from("<I", user32.windows(emu)[hwnd].extra, 0)[0]:
            return
    if not flags & OFN_NOCHANGEDIR:
        from . import filesystem

        filesystem.set_cwd(emu, _split_name(path)[0])
    st["chosen"] = path
    user32.EndDialog(emu, hwnd, IDOK)


SWP_NOSIZE, SWP_NOMOVE, SWP_NOZORDER, SWP_NOACTIVATE, HWND_BOTTOM, STC32 = 0x1, 0x2, 0x4, 0x10, 1, 0x45F


def _arrange(emu, child: int, parent: int, hide_help: bool) -> None:
    """Wine's ArrangeCtrlPositions: the child dialog's stc32 control, if it has one, is where the dialog's own
    controls go, and is sized to the dialog's client area; a child control right of stc32 moves right by the
    dialog's width less stc32's right edge, and one at or below stc32's bottom moves down by the dialog's height
    less stc32's height (with no stc32, every control moves below the dialog's own); the dialog's own controls
    move by stc32's top-left corner; and the dialog grows by what the child needs beyond stc32 (or by the child's
    height). With `hide_help`, the room the Help button takes below Cancel is left out."""
    from . import user32

    ws = user32.windows(emu)

    def rect(h):
        x, y, w, hh = ws[h].rect
        return [x, y, x + w, y + hh]

    help_fixup = rect(_item(emu, parent, PSH_HELP))[3] - rect(_item(emu, parent, IDCANCEL))[3] if hide_help else 0
    width, height = ws[parent].client_size
    height -= help_fixup
    stc32 = _item(emu, child, STC32)
    if stc32:
        box = rect(stc32)
        user32.set_window_pos(emu, stc32, 0, 0, 0, width, height, SWP_NOMOVE | SWP_NOZORDER)
    else:
        box = [0, 0, 0, 0]
    for h in list(ws[child].children):
        if h != stc32 and h in ws:
            left, top = rect(h)[:2]
            if stc32 and left > box[2]:
                left += width - box[2]
            if top >= box[3]:
                top += height - (box[3] - box[1])
            user32.set_window_pos(emu, h, 0, left, top, 0, 0, SWP_NOSIZE | SWP_NOZORDER)
    for h in list(ws[parent].children):
        if h != child and h in ws:
            left, top = rect(h)[:2]
            user32.set_window_pos(emu, h, 0, left + box[0], top + box[1], 0, 0, SWP_NOSIZE | SWP_NOZORDER)
    width, height = ws[parent].client_size
    child_width, child_height = ws[child].client_size
    if stc32:
        grow_x = child_width - (box[2] - box[0]) if width > box[2] - box[0] else child_width - width
        grow_y = child_height - (box[3] - box[1]) - help_fixup if height > box[3] - box[1] \
            else child_height - height
    else:
        grow_x, grow_y = 0, child_height - help_fixup
    user32.set_window_pos(emu, parent, 0, 0, 0, ws[parent].rect[2] + grow_x, ws[parent].rect[3] + grow_y,
                          SWP_NOMOVE | SWP_NOZORDER)


def _resize_controls(emu, dialog: int, child: int, flags: int, save: bool) -> None:
    """Wine's FILEDLG95_ResizeControls for a dialog with a child: the controls are arranged (_arrange, leaving out
    the Help button's room when it and the read-only box are hidden), then the child goes to the bottom of the
    z-order, sized to the dialog's client area when it is the program's template."""
    from . import user32

    readonly_hidden = bool(flags & OFN_HIDEREADONLY) or save
    _arrange(emu, child, dialog, readonly_hidden and not flags & OFN_SHOWHELP)
    swp = SWP_NOACTIVATE
    if flags & (OFN_ENABLETEMPLATE | OFN_ENABLETEMPLATEHANDLE):
        width, height = user32.windows(emu)[dialog].client_size
    else:
        swp, width, height = swp | SWP_NOSIZE, 0, 0
    user32.set_window_pos(emu, child, HWND_BOTTOM, 0, 0, width, height, swp)


def _sharing_violation(emu, path: str) -> bool:
    """Whether opening the chosen file fails with a sharing violation: OPENFILENAME's OFN_SHAREAWARE says the dialog
    tries OpenFile on it, and names no style. OpenFile's style flags that are zero are OF_READ and OF_SHARE_COMPAT,
    and its documentation maps OF_SHARE_COMPAT to CreateFile's FILE_SHARE_READ | FILE_SHARE_WRITE: read access,
    letting others read and write."""
    from . import winapi

    return winapi.sharing_conflict(emu, path.upper(), winapi.SHARE_READ, winapi.SHARE_READ | winapi.SHARE_WRITE)


def _fill_result(emu, hwnd: int, st: dict, path: str) -> bool:
    """The OPENFILENAMEA's answers. A path longer than lpstrFile has room for leaves its size there (a WORD) and
    FNERR_BUFFERTOOSMALL."""
    from . import user32

    p = st["ofn"]
    data = path.encode("cp1252", "replace")
    buf, size = emu.u32(p + O_FILE), emu.u32(p + O_MAX_FILE)
    if len(data) + 1 > size:
        if buf and size >= 2:
            emu.write(buf, struct.pack("<H", len(data) + 1))
        emu.state["commdlg_error"] = FNERR_BUFFERTOOSMALL
        return False
    emu.write(buf, data + b"\0")
    name_at = data.rfind(b"\\") + 1
    dot = data.rfind(b".")
    if dot < name_at:
        extension = len(data)
    else:
        extension = 0 if dot == len(data) - 1 else dot + 1
    emu.write(p + O_FILE_OFFSET, struct.pack("<HH", name_at, extension))
    title, title_size = emu.u32(p + O_FILE_TITLE), emu.u32(p + O_MAX_FILE_TITLE)
    if title and title_size > len(data) - name_at:
        emu.write(title, data[name_at:] + b"\0")
    if st["filters"]:
        emu.write(p + O_FILTER_INDEX, struct.pack("<I", st["index"] + 1))
    flags = emu.u32(p + O_FLAGS) & ~(OFN_READONLY | OFN_EXTENSIONDIFFERENT)
    checked = user32.send(emu, _item(emu, hwnd, CHX1), BM_GETCHECK)
    if checked if not st["flags"] & OFN_HIDEREADONLY else st["flags"] & OFN_READONLY:
        flags |= OFN_READONLY
    if st["def_ext"] and (dot < name_at or data[dot + 1:].decode("cp1252").upper() != st["def_ext"].upper()):
        flags |= OFN_EXTENSIONDIFFERENT
    emu.write(p + O_FLAGS, struct.pack("<I", flags))
    return True


# ----- the calls -----------------------------------------------------------------------------------------------------


def _start_folder(emu, p: int) -> Tuple[str, str]:
    """(the folder the dialog opens in, the name it shows), as NT 4.0 picks them: lpstrInitialDir if it is a
    folder, else the folder in lpstrFile, else the current directory."""
    from . import filesystem

    here = filesystem._display(emu, filesystem.cwd(emu))
    initial = emu.u32(p + O_INITIAL_DIR)
    file = emu.u32(p + O_FILE)
    given = emu.cstr(file).decode("cp1252", "replace") if file else ""
    folder, name = (_split_name(_resolve(emu, here, given)) if "\\" in given or ":" in given else ("", given))
    if initial:
        start = _resolve(emu, here, emu.cstr(initial).decode("cp1252", "replace"))
        if _is_dir(emu, start):
            return start, name
    if folder and _is_dir(emu, folder):
        return folder, name
    return here, name


def run(emu, p: int, save: bool) -> int:
    from . import user32

    name = "GetSaveFileNameA" if save else "GetOpenFileNameA"
    emu.events.append((name, (p,)))
    emu.state["commdlg_error"] = 0
    answers = emu.state.get("file_dialog_paths") or []
    cancel = bool(answers) and answers[0] is None  # the stand-in user is to press Cancel
    answer = answers.pop(0) if answers else None
    if answer is None and not getattr(emu, "run_modal_dialogs", False):
        return 0  # cancelled without being shown, as other modal dialogs are here
    flags = emu.u32(p + O_FLAGS)
    title_ptr = emu.u32(p + O_TITLE)
    title = emu.cstr(title_ptr).decode("cp1252", "replace") if title_ptr else ("Save As" if save else "Open")
    filters = _pairs(emu, emu.u32(p + O_FILTER))
    index = emu.u32(p + O_FILTER_INDEX)
    folder, shown = _start_folder(emu, p)
    def_ext = emu.u32(p + O_DEF_EXT)
    st = {"ofn": p, "save": save, "flags": flags, "title": title, "filters": filters,
          "index": index - 1 if 1 <= index <= len(filters) else 0, "spec": None, "folder": folder, "name": shown,
          "def_ext": emu.cstr(def_ext).decode("cp1252", "replace") if def_ext else "",
          "hook": emu.u32(p + O_HOOK) if flags & OFN_ENABLEHOOK else 0, "hook_dialog": 0, "items": [],
          "look_in": [], "chosen": None}
    owner = emu.u32(p + O_OWNER)
    emu.events.append(("file_dialog", {"title": title, "folder": folder, "name": shown, "flags": flags,
                                       "filters": filters}))
    tmpl = _template(save, flags, title)
    # The dialog's state is on its window before WM_INITDIALOG: the creation hook puts it there.
    pending = {"answer": answer, "typed": False, "cancel": cancel}
    restore = _answer_as_user(emu, pending)
    previous_create = emu.state.get("file_dialog_state_next")
    emu.state["file_dialog_state_next"] = st
    try:
        result = user32.modal_dialog(emu, emu.u32(p + O_INSTANCE), tmpl, owner, _proc_with_state, p)
    finally:
        emu.state["file_dialog_state_next"] = previous_create
        restore()
    return 1 if result == IDOK and st["chosen"] else 0


def _proc_with_state(emu, hwnd, msg, wparam, lparam) -> int:
    """The dialog procedure; on WM_INITDIALOG the dialog's state goes on its window first."""
    from . import user32

    win = user32.windows(emu)[hwnd]
    if "file_dialog" not in win.__dict__:
        win.__dict__["file_dialog"] = emu.state.get("file_dialog_state_next")
    emu.state["file_dialog_answering"] = hwnd
    try:
        return _proc(emu, hwnd, msg, wparam, lparam)
    finally:
        emu.state["file_dialog_answering"] = 0


def _answer_as_user(emu, pending: dict):
    """A stand-in for the user with a path to give: when the dialog waits, type it into File name and press Enter;
    if the dialog is still there the next time it waits, press Escape. With pending["cancel"], the user clicks
    Cancel instead. Returns what puts the old driver back."""
    from . import user32

    if pending["answer"] is None and not pending.get("cancel"):
        return lambda: None
    previous = getattr(emu, "on_idle", None)

    def on_idle(emu):
        if pending.get("cancel") and not pending["typed"]:
            pending["typed"] = True
            dialog = user32.GetActiveWindow(emu)
            button = _item(emu, dialog, IDCANCEL) if dialog in user32.windows(emu) else 0
            if button:
                w, h = user32.windows(emu)[button].client_size
                user32.click(emu, button, w // 2, h // 2)
            else:
                user32.press(emu, VK_ESCAPE)
            return True
        if not pending["typed"]:
            pending["typed"] = True
            user32.type_text(emu, pending["answer"])
            user32.press(emu, VK_RETURN)
            return True
        if not pending.get("escaped"):
            pending["escaped"] = True
            user32.press(emu, VK_ESCAPE)
            return True
        return previous(emu) if previous is not None else False

    emu.on_idle = on_idle

    def restore():
        if previous is None:
            emu.__dict__.pop("on_idle", None)
        else:
            emu.on_idle = previous

    return restore


@api("GetOpenFileNameA", 1)
def GetOpenFileNameA(emu, p):
    return run(emu, p, False)


@api("GetSaveFileNameA", 1)
def GetSaveFileNameA(emu, p):
    return run(emu, p, True)


@api("CommDlgExtendedError", 0)
def CommDlgExtendedError(emu):
    return emu.state.get("commdlg_error", 0)
