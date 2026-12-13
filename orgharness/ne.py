"""16-bit Windows (NE) executables read statically: their resources (dialogs, string tables), segments, entry points
and relocations, disassembled with their imports named.

`NE(exe)` reads one; `resources`, `strings` and `dialog` read its resources. `_ORDINALS` names the imports the
Windows 3.1 DLLs export by ordinal.
"""

from __future__ import annotations

import functools
import re
import struct
from typing import Dict, List, NamedTuple, Optional, Tuple


# Resources of a 16-bit (NE) executable

class Control(NamedTuple):
    kind: str  # button, edit, static, listbox, scrollbar, combobox, or a class name
    id: int
    rect: Tuple[int, int, int, int]  # x, y, width, height in dialog units
    style: int
    text: str


class Dialog(NamedTuple):
    caption: str
    size: Tuple[int, int]
    controls: List[Control]


def resources(exe: bytes) -> List[Tuple[object, object, bytes]]:
    """(type, name, data) for every resource; ids are ints, names strings."""
    ne = struct.unpack_from("<I", exe, 0x3C)[0]
    table = ne + struct.unpack_from("<H", exe, ne + 0x24)[0]
    shift = struct.unpack_from("<H", exe, table)[0]

    def name(value: int):
        if value & 0x8000:
            return value & 0x7FFF
        return exe[table + value + 1:table + value + 1 + exe[table + value]].decode("latin-1")

    found, pos = [], table + 2
    while True:
        kind, count = struct.unpack_from("<HH", exe, pos)
        if kind == 0:
            return found
        pos += 8
        for _ in range(count):
            offset, length, _flags, ident = struct.unpack_from("<HHHH", exe, pos)
            pos += 12
            found.append((name(kind), name(ident), exe[offset << shift:(offset + length) << shift]))


def strings(exe: bytes) -> Dict[int, str]:
    """The string table: id to text. Block n holds ids 16(n-1) to 16(n-1)+15."""
    table: Dict[int, str] = {}
    for kind, ident, data in resources(exe):
        if kind != 6 or not isinstance(ident, int):
            continue
        pos = 0
        for index in range(16):
            if pos >= len(data):
                break
            length = data[pos]
            if length:
                table[(ident - 1) * 16 + index] = data[pos + 1:pos + 1 + length].decode("latin-1")
            pos += 1 + length
    return table


_CLASSES = {0x80: "button", 0x81: "edit", 0x82: "static", 0x83: "listbox", 0x84: "scrollbar", 0x85: "combobox"}


def _string(data: bytes, pos: int) -> Tuple[str, int]:
    if data[pos] == 0xFF:
        return f"#{struct.unpack_from('<H', data, pos + 1)[0]}", pos + 3
    end = data.index(0, pos)
    return data[pos:end].decode("latin-1"), end + 1


def dialog(exe: bytes, name: str) -> Optional[Dialog]:
    """A dialog template (Windows 3.x layout) by its resource name."""
    for kind, ident, data in resources(exe):
        if kind == 5 and ident == name:
            break
    else:
        return None
    style, count = struct.unpack_from("<IB", data, 0)
    width, height = struct.unpack_from("<HH", data, 9)
    _menu, pos = _string(data, 13)
    _class, pos = _string(data, pos)
    caption, pos = _string(data, pos)
    if style & 0x40:  # DS_SETFONT
        _font, pos = _string(data, pos + 2)
    controls = []
    for _ in range(count):
        x, y, cx, cy, ident, control_style = struct.unpack_from("<5HI", data, pos)
        pos += 14
        if data[pos] & 0x80:
            kind, pos = _CLASSES.get(data[pos], hex(data[pos])), pos + 1
        else:
            kind, pos = _string(data, pos)
        text, pos = _string(data, pos)
        pos += 1 + data[pos]
        controls.append(Control(kind, ident, (x, y, cx, cy), control_style, text))
    return Dialog(caption, (width, height), controls)


# The program: a 16-bit (NE) executable, read statically

# The names of the imports OPW.EXE and the DLLs on its disc take by ordinal, from Wine's .spec files for the Windows
# 3.1 DLLs.
_ORDINALS = {
    "USER": {
        1: "MessageBox", 5: "InitApp", 6: "PostQuitMessage", 10: "SetTimer", 12: "KillTimer",
        13: "GetTickCount", 15: "GetCurrentTime", 17: "GetCursorPos", 18: "SetCapture",
        19: "ReleaseCapture", 21: "GetDoubleClickTime", 22: "SetFocus", 23: "GetFocus",
        24: "RemoveProp", 25: "GetProp", 26: "SetProp", 28: "ClientToScreen", 29: "ScreenToClient",
        31: "IsIconic", 32: "GetWindowRect", 33: "GetClientRect", 34: "EnableWindow",
        35: "IsWindowEnabled", 36: "GetWindowText", 37: "SetWindowText", 39: "BeginPaint",
        40: "EndPaint", 41: "CreateWindow", 42: "ShowWindow", 45: "BringWindowToTop", 46: "GetParent",
        48: "IsChild", 49: "IsWindowVisible", 50: "FindWindow", 53: "DestroyWindow", 56: "MoveWindow",
        57: "RegisterClass", 58: "GetClassName", 59: "SetActiveWindow", 60: "GetActiveWindow",
        61: "ScrollWindow", 62: "SetScrollPos", 63: "GetScrollPos", 64: "SetScrollRange",
        65: "GetScrollRange", 66: "GetDC", 67: "GetWindowDC", 68: "ReleaseDC", 69: "SetCursor",
        72: "SetRect", 74: "CopyRect", 76: "PtInRect", 77: "OffsetRect", 78: "InflateRect",
        79: "IntersectRect", 80: "UnionRect", 81: "FillRect", 82: "InvertRect", 83: "FrameRect",
        85: "DrawText", 87: "DialogBox", 88: "EndDialog", 89: "CreateDialog", 90: "IsDialogMessage",
        91: "GetDlgItem", 92: "SetDlgItemText", 93: "GetDlgItemText", 94: "SetDlgItemInt",
        95: "GetDlgItemInt", 96: "CheckRadioButton", 97: "CheckDlgButton", 98: "IsDlgButtonChecked",
        101: "SendDlgItemMessage", 104: "MessageBeep", 106: "GetKeyState", 107: "DefWindowProc",
        108: "GetMessage", 109: "PeekMessage", 110: "PostMessage", 111: "SendMessage",
        113: "TranslateMessage", 114: "DispatchMessage", 119: "GetMessagePos", 120: "GetMessageTime",
        121: "SetWindowsHook", 122: "CallWindowProc", 124: "UpdateWindow", 125: "InvalidateRect",
        127: "ValidateRect", 133: "GetWindowWord", 134: "SetWindowWord", 135: "GetWindowLong",
        136: "SetWindowLong", 137: "OpenClipboard", 138: "CloseClipboard", 139: "EmptyClipboard",
        140: "GetClipboardOwner", 141: "SetClipboardData", 142: "GetClipboardData",
        145: "RegisterClipboardFormat", 150: "LoadMenu", 152: "DestroyMenu", 154: "CheckMenuItem",
        155: "EnableMenuItem", 156: "GetSystemMenu", 157: "GetMenu", 159: "GetSubMenu",
        160: "DrawMenuBar", 161: "GetMenuString", 166: "HideCaret", 167: "ShowCaret",
        169: "GetCaretBlinkTime", 171: "WinHelp", 173: "LoadCursor", 174: "LoadIcon", 175: "LoadBitmap",
        176: "LoadString", 177: "LoadAccelerators", 178: "TranslateAccelerator",
        179: "GetSystemMetrics", 180: "GetSysColor", 190: "GetUpdateRect",
        193: "IsClipboardFormatAvailable", 234: "UnhookWindowsHook", 235: "DefHookProc",
        238: "ExcludeUpdateRgn", 239: "DialogBoxParam", 244: "EqualRect", 250: "GetMenuState",
        262: "GetWindow", 263: "GetMenuItemCount", 264: "GetMenuItemID", 266: "SetMessageQueue",
        268: "GlobalAddAtom", 269: "GlobalDeleteAtom", 271: "GlobalGetAtomName", 277: "GetDlgCtrlID",
        282: "SelectPalette", 283: "RealizePalette", 284: "GetFreeSystemResources",
        286: "GetDesktopWindow", 370: "GetWindowPlacement", 403: "UnregisterClass", 404: "GetClassInfo",
        411: "AppendMenu", 412: "RemoveMenu", 413: "DeleteMenu", 414: "ModifyMenu",
        416: "TrackPopupMenu", 417: "GetMenuCheckMarkDimensions", 420: "_wsprintf", 430: "lstrcmp",
        435: "IsCharUpper", 445: "DefFrameProc", 447: "DefMDIChildProc", 451: "TranslateMDISysAccel",
        452: "CreateWindowEx", 466: "DrawFocusRect", 471: "lstrcmpi", 472: "AnsiNext", 473: "AnsiPrev",
    },
    "KERNEL": {
        1: "FatalExit", 3: "GetVersion", 4: "LocalInit", 5: "LocalAlloc", 6: "LocalReAlloc",
        7: "LocalFree", 10: "LocalSize", 15: "GlobalAlloc", 16: "GlobalReAlloc", 17: "GlobalFree",
        18: "GlobalLock", 19: "GlobalUnlock", 20: "GlobalSize", 21: "GlobalHandle", 22: "GlobalFlags",
        23: "LockSegment", 24: "UnlockSegment", 30: "WaitEvent", 36: "GetCurrentTask",
        47: "GetModuleHandle", 48: "GetModuleUsage", 49: "GetModuleFileName", 50: "GetProcAddress",
        51: "MakeProcInstance", 52: "FreeProcInstance", 57: "GetProfileInt", 58: "GetProfileString",
        60: "FindResource", 61: "LoadResource", 62: "LockResource", 63: "FreeResource", 70: "AddAtom",
        71: "DeleteAtom", 72: "GetAtomName", 74: "OpenFile", 81: "_lclose", 82: "_lread", 84: "_llseek",
        86: "_lwrite", 88: "lstrcpy", 89: "lstrcat", 90: "lstrlen", 91: "InitTask", 95: "LoadLibrary",
        96: "FreeLibrary", 97: "GetTempFileName", 102: "DOS3Call", 107: "SetErrorMode",
        113: "__AHSHIFT", 114: "__AHINCR", 127: "GetPrivateProfileInt", 128: "GetPrivateProfileString",
        129: "WritePrivateProfileString", 131: "GetDOSEnvironment", 132: "GetWinFlags",
        134: "GetWindowsDirectory", 135: "GetSystemDirectory", 137: "FatalAppExit", 154: "GlobalNotify",
        166: "WinExec", 169: "GetFreeSpace", 178: "__WINFLAGS", 199: "SetHandleCount",
    },
    "GDI": {
        1: "SetBkColor", 2: "SetBkMode", 3: "SetMapMode", 4: "SetROP2", 6: "SetPolyFillMode",
        7: "SetStretchBltMode", 8: "SetTextCharacterExtra", 9: "SetTextColor", 11: "SetWindowOrg",
        12: "SetWindowExt", 13: "SetViewportOrg", 14: "SetViewportExt", 19: "LineTo", 20: "MoveTo",
        21: "ExcludeClipRect", 22: "IntersectClipRect", 23: "Arc", 27: "Rectangle", 28: "RoundRect",
        29: "PatBlt", 30: "SaveDC", 33: "TextOut", 34: "BitBlt", 35: "StretchBlt", 36: "Polygon",
        37: "Polyline", 38: "Escape", 39: "RestoreDC", 42: "InvertRgn", 43: "PaintRgn",
        44: "SelectClipRgn", 45: "SelectObject", 48: "CreateBitmap", 51: "CreateCompatibleBitmap",
        52: "CreateCompatibleDC", 53: "CreateDC", 56: "CreateFont", 57: "CreateFontIndirect",
        60: "CreatePatternBrush", 61: "CreatePen", 63: "CreatePolygonRgn", 64: "CreateRectRgn",
        66: "CreateSolidBrush", 67: "DPtoLP", 68: "DeleteDC", 69: "DeleteObject", 70: "EnumFonts",
        77: "GetClipBox", 80: "GetDeviceCaps", 81: "GetMapMode", 82: "GetObject", 85: "GetROP2",
        87: "GetStockObject", 91: "GetTextExtent", 93: "GetTextMetrics", 95: "GetViewportOrg",
        97: "GetWindowOrg", 99: "LPtoDP", 101: "OffsetRgn", 123: "PlayMetaFile", 125: "CreateMetaFile",
        126: "CloseMetaFile", 127: "DeleteMetaFile", 148: "SetBrushOrg", 150: "UnrealizeObject",
        151: "CopyMetaFile", 153: "CreateIC", 154: "GetNearestColor", 159: "GetMetaFileBits",
        160: "SetMetaFileBits", 346: "SetTextAlign", 350: "GetCharWidth", 351: "ExtTextOut",
        360: "CreatePalette", 363: "GetPaletteEntries", 439: "StretchDIBits", 440: "SetDIBits",
        441: "GetDIBits", 442: "CreateDIBitmap", 444: "CreateRoundRectRgn", 475: "GetWindowOrgEx",
    },
    "KEYBOARD": {
        5: "AnsiToOem", 6: "OemToAnsi",
    },
    "COMMDLG": {
        1: "GetOpenFileName", 2: "GetSaveFileName", 15: "ChooseFont", 20: "PrintDlg",
        26: "CommDlgExtendedError",
    },
    "OLESVR": {
        2: "OleRegisterServer", 3: "OleRevokeServer", 4: "OleBlockServer", 5: "OleUnblockServer",
        6: "OleRegisterServerDoc", 7: "OleRevokeServerDoc", 8: "OleRenameServerDoc",
        9: "OleRevertServerDoc", 10: "OleSavedServerDoc", 11: "OLEREVOKEOBJECT",
    },
    "SHELL": {
        1: "RegOpenKey", 2: "RegCreateKey", 3: "RegCloseKey", 4: "RegDeleteKey", 5: "RegSetValue",
        6: "RegQueryValue",
    },
    "WIN87EM": {
        1: "__fpMath",
    },
}


class NE:
    """A 16-bit Windows executable: its segments, entry points and relocations.

    An address is (segment, offset), segments counted from 1, written `13:74AA`. `code(n)` is segment n's bytes with
    every internal far pointer filled in with its target's segment number, so a disassembler shows `lcall 0xd:0x74aa`;
    `fixups[n]` says what each relocated field holds. OPW.EXE's floating point is stored as real x87 instructions,
    with OS fixups that Windows applies only to turn them into emulator calls, so those are left alone."""

    def __init__(self, exe: bytes):
        self.exe = exe
        ne = struct.unpack_from("<I", exe, 0x3C)[0]

        def word(at: int) -> int:
            return struct.unpack_from("<H", exe, ne + at)[0]

        shift = word(0x32)
        self.data_segment = word(0x0E)
        imported = ne + word(0x2A)

        def pascal(at: int) -> str:
            return exe[at + 1:at + 1 + exe[at]].decode("latin-1")

        self.modules = [pascal(imported + struct.unpack_from("<H", exe, ne + word(0x28) + 2 * i)[0])
                        for i in range(word(0x1E))]
        self.segments: List[Tuple[int, int, int]] = []  # file offset, length, flags
        for i in range(word(0x1C)):
            offset, length, flags, _alloc = struct.unpack_from("<4H", exe, ne + word(0x22) + 8 * i)
            self.segments.append((offset << shift, length or 0x10000, flags))

        self.entries: Dict[int, Tuple[int, int]] = {}
        pos, end, ordinal = ne + word(0x04), ne + word(0x04) + word(0x06), 1
        while pos < end and exe[pos]:
            count, segment = exe[pos], exe[pos + 1]
            pos += 2
            for _ in range(count):
                if segment == 0xFF:
                    self.entries[ordinal] = (exe[pos + 3], struct.unpack_from("<H", exe, pos + 4)[0])
                    pos += 6
                elif segment:
                    self.entries[ordinal] = (segment, struct.unpack_from("<H", exe, pos + 1)[0])
                    pos += 3
                ordinal += 1

        self.names: Dict[Tuple[int, int], str] = {}
        for table in (ne + word(0x26), struct.unpack_from("<I", exe, ne + 0x2C)[0]):
            pos = table + 3 + exe[table]  # the first entry is the module's name or description
            while exe[pos]:
                ordinal = struct.unpack_from("<H", exe, pos + 1 + exe[pos])[0]
                if ordinal in self.entries:
                    self.names[self.entries[ordinal]] = pascal(pos)
                pos += 3 + exe[pos]

        self.fixups: Dict[int, Dict[int, str]] = {}
        self.far: Dict[Tuple[int, int], List[Tuple[int, int]]] = {}  # target: the fields that point at it
        self._code: Dict[int, bytes] = {}
        for number, (offset, length, flags) in enumerate(self.segments, 1):
            data = bytearray(exe[offset:offset + length])
            found: Dict[int, str] = {}
            if flags & 0x100:
                pos = offset + length
                for _ in range(struct.unpack_from("<H", exe, pos)[0]):
                    source, kind, at, a, b = struct.unpack_from("<BBHHH", exe, pos + 2)
                    pos += 8
                    if kind & 3 == 3:
                        continue  # floating point
                    if kind & 3 == 0:
                        target = self.entries[b] if a == 0xFF else (a, b)
                        name = f"{target[0]}:{target[1]:04X}"
                    elif kind & 3 == 1:
                        module = self.modules[a - 1]
                        name = f"{module}.{_ORDINALS.get(module, {}).get(b, f'#{b}')}"
                        target = None
                    else:
                        module = self.modules[a - 1]
                        name = f"{module}.{pascal(imported + b)}"
                        target = None
                    while True:
                        following = struct.unpack_from("<H", data, at)[0]
                        if target and source == 2:  # a selector after its offset, as in a far call
                            here = (target[0], struct.unpack_from("<H", data, at - 2)[0])
                            found[at] = f"{here[0]}:{here[1]:04X}"
                            self.far.setdefault(here, []).append((number, at - 2))
                        else:
                            found[at] = name
                            if target:
                                self.far.setdefault(target, []).append((number, at))
                        if target:
                            if source == 3:
                                struct.pack_into("<HH", data, at, target[1], target[0])
                            elif source == 2:
                                struct.pack_into("<H", data, at, target[0])
                            elif source == 5:
                                struct.pack_into("<H", data, at, target[1])
                        if kind & 4 or following == 0xFFFF:  # additive fixups aren't chained
                            break
                        at = following
            self.fixups[number] = found
            self._code[number] = bytes(data)

    def code(self, segment: int) -> bytes:
        return self._code[segment]

    def string(self, offset: int, segment: Optional[int] = None) -> Optional[str]:
        """The NUL-terminated text at an offset in a segment (the data segment by default), if it looks like text."""
        data = self._code[segment or self.data_segment]
        if not 0 <= offset < len(data):
            return None
        end = data.find(b"\0", offset)
        text = data[offset:end]
        if end < 0 or not text or any(c < 0x20 and c not in (9, 10, 13) or c > 0x7E for c in text):
            return None
        return text.decode("latin-1")

    def find(self, needle: bytes, segment: Optional[int] = None) -> int:
        """The offset of bytes in a segment (the data segment by default), or -1."""
        return self._code[segment or self.data_segment].find(needle)

    def disassemble(self, segment: int, offset: int, count: int = 60, symbols: Optional[Dict] = None,
                    stop: bool = True, end: Optional[int] = None) -> List[str]:
        """Lines of disassembly from segment:offset, with far calls, imports and data-segment text named. Stops after
        `count` instructions, at `end`, or after a return unless `stop` is false."""
        import capstone

        md = capstone.Cs(capstone.CS_ARCH_X86, capstone.CS_MODE_16)
        names = {**self.names, **(symbols or {})}
        fixups = self.fixups[segment]
        data = self._code[segment]
        lines = []
        for insn in md.disasm(data[offset:end], offset):
            notes = []
            for at in range(insn.address, insn.address + insn.size):
                if at in fixups:
                    target = fixups[at]
                    if ":" in target:
                        s, o = target.split(":")
                        target = names.get((int(s), int(o, 16)), target)
                    notes.append(target)
                    break
            if insn.mnemonic == "call" and insn.op_str.startswith("0x"):
                notes.append(names.get((segment, int(insn.op_str, 16)), ""))
            elif insn.mnemonic in ("push", "mov") and not notes:
                imm = re.search(r"(?:^|, )(0x[0-9a-f]{3,4})$", insn.op_str)
                text = imm and self.string(int(imm.group(1), 16))
                if text and len(text) >= 3:
                    notes.append(repr(text[:60]))
            label = names.get((segment, insn.address))
            if label:
                lines.append(f"{label}:")
            note = "  ; " + ", ".join(n for n in notes if n) if any(notes) else ""
            lines.append(f"  {segment}:{insn.address:04X}  {insn.mnemonic:6} {insn.op_str}{note}")
            if len(lines) >= count or stop and insn.mnemonic in ("ret", "retf", "iret"):
                break
        return lines

    def callers(self, segment: int, offset: int) -> List[Tuple[int, int]]:
        """Where segment:offset is called from or pointed at: far pointers to it, and near calls in its segment."""
        found = [(s, at - 1 if self._code[s][at - 1] == 0x9A else at) for s, at in self.far.get((segment, offset), [])]
        data = self._code[segment]
        for at in range(len(data) - 2):
            if data[at] == 0xE8 and (at + 3 + struct.unpack_from("<h", data, at + 1)[0]) & 0xFFFF == offset:
                found.append((segment, at))
        return sorted(set(found))

    @functools.lru_cache(maxsize=None)
    def routines(self) -> List[Tuple[int, int]]:
        """Where routines start: entry points, targets of far pointers and near calls, and the compiler's prologue
        (`push bp; mov bp, sp`, or `mov ax, ds; nop; inc bp; push bp; mov bp, sp` for an exported one)."""
        found = set(self.entries.values()) | set(self.far)
        for number, (_offset, _length, flags) in enumerate(self.segments, 1):
            if flags & 1:
                continue  # data
            data = self._code[number]
            for match in re.finditer(rb"\x55\x8B\xEC", data):
                at = match.start()
                if data[at - 4:at] in (b"\x8C\xD8\x90\x45", b"\x1E\x58\x90\x45"):
                    at -= 4
                elif data[at - 2:at] == b"\x8C\xD0":
                    at -= 2
                found.add((number, at))
        return sorted(found)

    def listing(self, segment: int, symbols: Optional[Dict] = None) -> List[str]:
        """The whole of a code segment, disassembled a routine at a time so that data between routines doesn't
        throw the decoding out of step."""
        starts = [o for s, o in self.routines() if s == segment] + [len(self._code[segment])]
        lines = []
        for start, end in zip(starts, starts[1:]):
            lines += self.disassemble(segment, start, 10 ** 6, symbols, stop=False, end=end) + [""]
        return lines
