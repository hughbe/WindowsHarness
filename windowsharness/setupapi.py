"""SETUPAPI.DLL's INF file reading (SetupOpenInfFile, SetupFindFirstLine, SetupFindNextLine, SetupGetFieldCount,
SetupGetStringField, SetupGetIntField, SetupCloseInfFile), which Windows NT 4.0 has. Outlook 98 reads OUTLBAR.INF
with it to build the Outlook Bar.

What each does follows Wine's dlls/setupapi/parser.c:
- A name with no backslash or slash is looked for in the Windows folder's INF folder, then in System32.
- [Version]'s Signature must be $Chicago$, $Windows NT$ or $Windows 95$ (ignoring case), else the file isn't opened
  (ERROR_WRONG_INF_STYLE). The class isn't checked.
- A line is a key, an equals sign and fields separated by commas, or fields alone; a line of one field with no key
  has that field as its key too. A ";" outside quotes starts a comment; spaces around each field are dropped; in
  quotes, "" is one quote. Sections and keys are matched ignoring case.
- A field's text has %key% replaced by [Strings]' value for the key, and %% by %; an unknown key stays as it is.
- SetupGetIntField reads the field as C's strtol with base 0 does (0x for hexadecimal, a leading 0 for octal); an
  empty field is 0, and other text fails with ERROR_INVALID_DATA.

The ANSI functions are modelled. INFCONTEXT is four DWORDs: Inf, CurrentInf, Section and Line."""

from __future__ import annotations

import struct
from typing import Dict, List, Optional, Tuple

from .winapi import FAKE_MODULES

INVALID_HANDLE_VALUE = 0xFFFFFFFF
ERROR_FILE_NOT_FOUND, ERROR_INVALID_DATA, ERROR_INSUFFICIENT_BUFFER = 2, 13, 122
ERROR_LINE_NOT_FOUND = 0xE0000102
ERROR_SECTION_NOT_FOUND = 0xE0000101
ERROR_WRONG_INF_STYLE = 0xE0000100
SIGNATURES = (b"$chicago$", b"$windows nt$", b"$windows 95$")

# A line: (key, [fields]); key None when the line has none
Line = Tuple[Optional[bytes], List[bytes]]


class Inf:
    def __init__(self, sections: List[Tuple[bytes, List[Line]]]):
        self.sections = sections

    def section(self, name: bytes) -> int:
        for i, (section, lines) in enumerate(self.sections):
            if section.lower() == name.lower() and lines:
                return i
        return -1

    def strings(self) -> Dict[bytes, bytes]:
        found = {}
        for name, lines in self.sections:
            if name.lower() == b"strings":
                for key, fields in lines:
                    if key is not None and fields:
                        found.setdefault(key.lower(), fields[0])
        return found


def _fields(text: bytes) -> Tuple[List[bytes], Optional[int]]:
    """The line's fields, and the index of the one before "=" (its key), or None."""
    fields, current, quoted, key, i = [], bytearray(), False, None, 0
    pending_spaces = bytearray()  # spaces after text, kept only if more text follows
    started = False
    while i < len(text):
        ch = text[i:i + 1]
        if quoted:
            if ch == b'"':
                if text[i + 1:i + 2] == b'"':
                    current += b'"'
                    i += 1
                else:
                    quoted = False
            else:
                current += ch
        elif ch == b'"':
            current += pending_spaces
            pending_spaces = bytearray()
            quoted, started = True, True
        elif ch == b";":
            break
        elif ch == b"," or (ch == b"=" and key is None and not fields):
            if ch == b"=":
                key = len(fields)
            fields.append(bytes(current))
            current, pending_spaces, started = bytearray(), bytearray(), False
        elif ch in (b" ", b"\t"):
            if started:
                pending_spaces += ch
        else:
            current += pending_spaces + ch
            pending_spaces = bytearray()
            started = True
        i += 1
    if current or fields or started:
        fields.append(bytes(current))
    return fields, key


def parse(data: bytes) -> Inf:
    sections: List[Tuple[bytes, List[Line]]] = []
    lines: Optional[List[Line]] = None
    for raw in data.replace(b"\r\n", b"\n").replace(b"\r", b"\n").split(b"\n"):
        stripped = raw.strip(b" \t")
        if stripped.startswith(b"["):
            end = stripped.find(b"]")
            if end > 0:
                name = stripped[1:end]
                found = [s for s in sections if s[0].lower() == name.lower()]
                if found:
                    lines = found[0][1]
                else:
                    lines = []
                    sections.append((name, lines))
                continue
        fields, key = _fields(raw)
        if not fields or lines is None:
            continue
        if key is not None:
            lines.append((fields[0], fields[1:]))
        elif len(fields) == 1:
            lines.append((fields[0], fields))  # one field and no key: the field is the key too
        else:
            lines.append((None, fields))
    return Inf(sections)


def substitute(inf: Inf, text: bytes) -> bytes:
    strings = inf.strings()
    out, i = bytearray(), 0
    while i < len(text):
        if text[i:i + 1] == b"%":
            end = text.find(b"%", i + 1)
            if end < 0:
                out += text[i:]
                break
            name = text[i + 1:end]
            if not name:
                out += b"%"
            elif name.lower() in strings:
                out += strings[name.lower()]
            else:
                out += text[i:end + 1]
            i = end + 1
        else:
            out += text[i:i + 1]
            i += 1
    return bytes(out)


def _infs(emu) -> Dict[int, Inf]:
    return emu.__dict__.setdefault("inf_files", {})


def _open(emu, p_name, p_class, style, p_error_line):
    from . import filesystem

    name = emu.cstr(p_name).decode("cp1252")
    if "\\" in name or "/" in name:
        candidates = [filesystem.full_path(emu, name)]
    else:
        windows = filesystem.windows_directory(emu)
        candidates = [f"{windows}\\INF\\{name}", f"{windows}\\SYSTEM32\\{name}"]
    for path in candidates:
        data = emu.files.get(filesystem.full_path(emu, path))
        if data is None:
            continue
        inf = parse(bytes(data))
        version = inf.section(b"Version")
        signature = None
        if version >= 0:
            for key, fields in inf.sections[version][1]:
                if key is not None and key.lower() == b"signature" and fields:
                    signature = fields[0].lower()
        if signature not in SIGNATURES:
            if p_error_line:
                emu.put_u32(p_error_line, 0)
            emu.last_error = ERROR_WRONG_INF_STYLE
            return INVALID_HANDLE_VALUE
        handles = _infs(emu)
        handle = 0x7100 + 4 * len(handles)
        handles[handle] = inf
        emu.events.append(("SetupOpenInfFileA", name, hex(handle)))
        return handle
    emu.events.append(("SetupOpenInfFileA", name, "not found"))
    emu.last_error = ERROR_FILE_NOT_FOUND
    return INVALID_HANDLE_VALUE


def _context(emu, p) -> Tuple[Optional[Inf], int, int]:
    _inf, current, section, line = struct.unpack("<4I", emu.read(p, 16))
    return _infs(emu).get(current), section, line


def _set_context(emu, p, handle, section, line):
    emu.write(p, struct.pack("<4I", handle, handle, section, line))


def _find_first(emu, handle, p_section, p_key, p_context):
    inf = _infs(emu).get(handle)
    index = inf.section(emu.cstr(p_section)) if inf else -1
    if index < 0:
        emu.last_error = ERROR_LINE_NOT_FOUND
        return 0
    key = emu.cstr(p_key).lower() if p_key else None
    for i, (line_key, _fields) in enumerate(inf.sections[index][1]):
        if key is None or (line_key is not None and line_key.lower() == key):
            _set_context(emu, p_context, handle, index, i)
            emu.last_error = 0
            return 1
    emu.last_error = ERROR_LINE_NOT_FOUND
    return 0


def _find_next(emu, p_in, p_out):
    inf, section, line = _context(emu, p_in)
    if inf is None or line + 1 >= len(inf.sections[section][1]):
        emu.last_error = ERROR_LINE_NOT_FOUND
        return 0
    handle = emu.u32(p_in + 4)
    _set_context(emu, p_out, handle, section, line + 1)
    emu.last_error = 0
    return 1


def _line(emu, p_context) -> Tuple[Optional[Inf], Optional[Line]]:
    inf, section, line = _context(emu, p_context)
    if inf is None or section >= len(inf.sections) or line >= len(inf.sections[section][1]):
        return inf, None
    return inf, inf.sections[section][1][line]


def _field(emu, p_context, index) -> Tuple[Optional[Inf], Optional[bytes]]:
    inf, line = _line(emu, p_context)
    if line is None:
        return inf, None
    key, fields = line
    if index == 0:
        return inf, key
    return inf, fields[index - 1] if index - 1 < len(fields) else None


def _field_count(emu, p_context):
    _inf, line = _line(emu, p_context)
    return len(line[1]) if line else 0


def _get_string_field(emu, p_context, index, p_buffer, size, p_required):
    inf, text = _field(emu, p_context, index)
    if text is None:
        emu.last_error = ERROR_LINE_NOT_FOUND
        return 0
    text = substitute(inf, text)
    if p_required:
        emu.put_u32(p_required, len(text) + 1)
    if p_buffer:
        if size <= len(text):
            emu.last_error = ERROR_INSUFFICIENT_BUFFER
            return 0
        emu.write(p_buffer, text + b"\0")
    return 1


def strtol(text: bytes) -> Optional[int]:
    """C's strtol with base 0 over the whole text, or None when some of it isn't a number."""
    s = text.strip(b" \t")
    sign = 1
    if s[:1] in (b"+", b"-"):
        sign, s = (-1 if s[:1] == b"-" else 1), s[1:]
    try:
        if s[:2].lower() == b"0x":
            value = int(s[2:], 16)
        elif len(s) > 1 and s[:1] == b"0":
            value = int(s[1:], 8)
        else:
            value = int(s, 10)
    except ValueError:
        return None
    return sign * value


def _get_int_field(emu, p_context, index, p_result):
    inf, text = _field(emu, p_context, index)
    if text is None:
        emu.last_error = ERROR_LINE_NOT_FOUND
        return 0
    text = substitute(inf, text)
    value = 0 if not text else strtol(text)
    if value is None:
        emu.last_error = ERROR_INVALID_DATA
        return 0
    emu.put_u32(p_result, value & 0xFFFFFFFF)
    return 1


def _close(emu, handle):
    _infs(emu).pop(handle, None)
    return 0


FAKE_MODULES["SETUPAPI.DLL"] = {
    "SetupOpenInfFileA": (_open, 4),
    "SetupFindFirstLineA": (_find_first, 4),
    "SetupFindNextLine": (_find_next, 2),
    "SetupGetFieldCount": (_field_count, 1),
    "SetupGetStringFieldA": (_get_string_field, 5),
    "SetupGetIntField": (_get_int_field, 3),
    "SetupCloseInfFile": (_close, 1),
}
