"""KERNEL32 calls beyond the basics: initialisation files, locale and time formatting in both character sets,
system information, and starting other programs (which only records what was asked: nothing else runs).

Initialisation files are real files in emu.files, read and written in the format Windows uses: [section] lines,
key=value lines, case-insensitive names, and the first of duplicate keys winning. WIN.INI is the Windows
directory's, for the Profile calls without "Private"."""

from __future__ import annotations

import struct
from typing import Dict, List, Optional, Tuple

from . import filesystem
from .winapi import HANDLERS, api, const

ERROR_FILE_NOT_FOUND = 2
ERROR_MORE_DATA = 234


def _a(emu, p) -> Optional[str]:
    return emu.cstr(p).decode("cp1252") if p else None


def _w(emu, p) -> Optional[str]:
    if not p:
        return None
    out = bytearray()
    while True:
        ch = emu.read(p + len(out), 2)
        if ch == b"\0\0":
            return out.decode("utf-16-le", "replace")
        out += ch


def _text(wide: bool):
    return _w if wide else _a


def _encode(text: str, wide: bool) -> bytes:
    return text.encode("utf-16-le") if wide else text.encode("cp1252", "replace")


def _unit(wide: bool) -> int:
    return 2 if wide else 1


def _put_string(emu, buf, size, text: str, wide: bool) -> int:
    """Copy as much as fits in `size` characters, NUL-terminated; the count copied, without the NUL."""
    if not size or not buf:
        return 0
    data = _encode(text, wide)[: (size - 1) * _unit(wide)]
    emu.write(buf, data + b"\0" * _unit(wide))
    return len(data) // _unit(wide)


# ----- initialisation files ---------------------------------------------------------------------------------------


def ini_path(emu, name: Optional[str]) -> str:
    """A bare file name is in the Windows directory, as Windows looks for it."""
    name = name or "WIN.INI"
    if "\\" not in name and "/" not in name and ":" not in name:
        name = filesystem.windows_directory(emu).rstrip("\\") + "\\" + name
    return filesystem.full_path(emu, name)


UTF16_BOM = b"\xff\xfe"


def _is_unicode(data: bytes) -> bool:
    """Whether an INI file is in UTF-16, as Windows NT tells: from its byte-order mark. Windows NT reads and writes
    such a file in UTF-16, and any other as ANSI."""
    return data[:2] == UTF16_BOM


def _parse(data: bytes) -> List[Tuple[str, List[Tuple[str, str]]]]:
    sections: List[Tuple[str, List[Tuple[str, str]]]] = []
    current: Optional[List[Tuple[str, str]]] = None
    text = data[2:].decode("utf-16-le", "replace") if _is_unicode(data) else data.decode("cp1252", "replace")
    for raw in text.splitlines():
        line = raw.strip()
        if line.startswith("["):
            name = line[1:].split("]", 1)[0].strip()
            current = []
            sections.append((name, current))
        elif current is not None and line and not line.startswith(";"):
            key, sep, value = line.partition("=")
            current.append((key.strip(), value.strip() if sep else ""))
    return sections


def _format(sections, unicode: bool = False) -> bytes:
    lines = []
    for name, entries in sections:
        lines.append(f"[{name}]")
        lines.extend(f"{k}={v}" for k, v in entries)
        lines.append("")
    text = "\r\n".join(lines)
    return UTF16_BOM + text.encode("utf-16-le") if unicode else text.encode("cp1252", "replace")


def _write_ini(emu, path: str, sections) -> bool:
    """The sections written back in the file's own encoding: UTF-16 if it is in UTF-16. False, with the file as it
    was, when the disk has no room for it (ERROR_DISK_FULL)."""
    from . import filesystem

    old = emu.files.get(path, b"")
    data = _format(sections, _is_unicode(bytes(old)))
    if not filesystem.room_to_grow(emu, path, len(old), len(data)):
        return False
    emu.files[path] = bytearray(data)
    return True


_PARSED: Dict[bytes, list] = {}  # INI files already parsed, by content: Outlook reads the same few thousands of times


def read_ini(emu, path: str):
    """The file's sections, a new list the caller may change."""
    data = emu.files.get(path)
    if data is None:
        return []
    data = bytes(data)
    parsed = _PARSED.get(data)
    if parsed is None:
        if len(_PARSED) > 256:
            _PARSED.clear()
        parsed = _PARSED[data] = _parse(data)
    return [(name, list(entries)) for name, entries in parsed]


def _find_section(sections, name: str):
    for s_name, entries in sections:
        if s_name.lower() == name.lower():
            return entries
    return None


def get_profile_string(emu, path, section, key, default) -> Optional[str]:
    """None for a section or key list (section or key not given) is handled by the callers."""
    entries = _find_section(read_ini(emu, path), section)
    if entries is None:
        return default
    for k, v in entries:
        if k.lower() == key.lower():
            if len(v) >= 2 and v[0] == v[-1] and v[0] in "\"'":
                v = v[1:-1]
            return v
    return default


def write_profile_string(emu, path, section, key, value) -> bool:
    sections = read_ini(emu, path)
    entries = _find_section(sections, section)
    if key is None:  # remove the whole section
        sections = [(n, e) for n, e in sections if n.lower() != section.lower()]
    else:
        if entries is None:
            if value is None:
                return True
            entries = []
            sections.append((section, entries))
        found = [i for i, (k, _) in enumerate(entries) if k.lower() == key.lower()]
        if value is None:
            for i in reversed(found):
                del entries[i]
        elif found:
            entries[found[0]] = (entries[found[0]][0], value)
        else:
            entries.append((key, value))
    return _write_ini(emu, path, sections)


def _list_out(emu, buf, size, items: List[str], wide: bool) -> int:
    """A double-NUL-terminated list, cut to fit as Windows cuts it: the count is size - 2 when it doesn't."""
    u = _unit(wide)
    data = b"".join(_encode(i, wide) + b"\0" * u for i in items) + b"\0" * u
    if not size:
        return 0
    if len(data) > size * u:
        data = data[: (size - 2) * u] + b"\0" * (2 * u)
        emu.write(buf, data)
        return size - 2
    emu.write(buf, data)
    return len(data) // u - 1


def _get_string(wide: bool, private: bool):
    def fn(emu, p_section, p_key, p_default, buf, size, *rest):
        text = _text(wide)
        path = ini_path(emu, text(emu, rest[0]) if private and rest else None)
        section, key = text(emu, p_section), text(emu, p_key)
        default = (text(emu, p_default) or "") if p_default else ""
        sections = read_ini(emu, path)
        if section is None:
            return _list_out(emu, buf, size, [n for n, _ in sections], wide)
        if key is None:
            entries = _find_section(sections, section) or []
            return _list_out(emu, buf, size, [k for k, _ in entries], wide)
        value = get_profile_string(emu, path, section, key, default.rstrip(" "))
        return _put_string(emu, buf, size, value, wide)
    return fn


def _get_int(wide: bool, private: bool):
    def fn(emu, p_section, p_key, default, *rest):
        text = _text(wide)
        path = ini_path(emu, text(emu, rest[0]) if private and rest else None)
        value = get_profile_string(emu, path, text(emu, p_section) or "", text(emu, p_key) or "", None)
        if value is None:
            return default
        digits = ""
        for ch in value.strip():
            if ch.isdigit() or (ch == "-" and not digits):
                digits += ch
            else:
                break
        try:
            return int(digits) & 0xFFFFFFFF
        except ValueError:
            return 0
    return fn


def _write_string(wide: bool, private: bool):
    def fn(emu, p_section, p_key, p_value, *rest):
        text = _text(wide)
        path = ini_path(emu, text(emu, rest[0]) if private and rest else None)
        if not filesystem.is_dir(emu, filesystem.parent(path)):
            emu.last_error = 3  # ERROR_PATH_NOT_FOUND
            return 0
        section = text(emu, p_section)
        if section is None:
            return 1  # flushes the cache: nothing is cached here
        return 1 if write_profile_string(emu, path, section, text(emu, p_key), text(emu, p_value)) else 0
    return fn


def _get_section(wide: bool, private: bool):
    def fn(emu, p_section, buf, size, *rest):
        text = _text(wide)
        path = ini_path(emu, text(emu, rest[0]) if private and rest else None)
        entries = _find_section(read_ini(emu, path), text(emu, p_section) or "") or []
        return _list_out(emu, buf, size, [f"{k}={v}" for k, v in entries], wide)
    return fn


def _write_section(wide: bool, private: bool):
    def fn(emu, p_section, p_data, *rest):
        text = _text(wide)
        path = ini_path(emu, text(emu, rest[0]) if private and rest else None)
        section = text(emu, p_section) or ""
        entries = []
        p, u = p_data, _unit(wide)
        while True:
            item = text(emu, p)
            if not item:
                break
            k, _, v = item.partition("=")
            entries.append((k.strip(), v.strip()))
            p += (len(_encode(item, wide)) + u)
        sections = [(n, e) for n, e in read_ini(emu, path) if n.lower() != section.lower()]
        sections.append((section, entries))
        return 1 if _write_ini(emu, path, sections) else 0
    return fn


for _w_, _suffix in ((False, "A"), (True, "W")):
    HANDLERS[f"GetProfileString{_suffix}"] = (_get_string(_w_, False), 5)
    HANDLERS[f"GetPrivateProfileString{_suffix}"] = (_get_string(_w_, True), 6)
    HANDLERS[f"GetProfileInt{_suffix}"] = (_get_int(_w_, False), 3)
    HANDLERS[f"GetPrivateProfileInt{_suffix}"] = (_get_int(_w_, True), 4)
    HANDLERS[f"WriteProfileString{_suffix}"] = (_write_string(_w_, False), 3)
    HANDLERS[f"WritePrivateProfileString{_suffix}"] = (_write_string(_w_, True), 4)
    HANDLERS[f"GetProfileSection{_suffix}"] = (_get_section(_w_, False), 3)
    HANDLERS[f"GetPrivateProfileSection{_suffix}"] = (_get_section(_w_, True), 4)
    HANDLERS[f"WriteProfileSection{_suffix}"] = (_write_section(_w_, False), 2)
    HANDLERS[f"WritePrivateProfileSection{_suffix}"] = (_write_section(_w_, True), 3)
    HANDLERS[f"GetPrivateProfileSectionNames{_suffix}"] = (
        (lambda wide: lambda emu, buf, size, p_file: _get_string(wide, True)(emu, 0, 0, 0, buf, size, p_file))(_w_),
        3)


# ----- locale -----------------------------------------------------------------------------------------------------

LANG_ENGLISH_US = 0x0409


def _locale_value(kind: int) -> Optional[str]:
    from .other import LOCALE_INFO

    return LOCALE_INFO.get(kind & 0xFFFF)


LOCALE_RETURN_NUMBER = 0x20000000


def _locale_info(wide: bool):
    def fn(emu, lcid, kind, buf, size):
        value = _locale_value(kind)
        if value is None:
            emu.last_error = 87  # ERROR_INVALID_PARAMETER
            return 0
        if kind & LOCALE_RETURN_NUMBER:
            if size < (2 if wide else 4):
                return 2 if wide else 4
            emu.put_u32(buf, int(value))
            return 2 if wide else 4
        data = _encode(value, wide) + b"\0" * _unit(wide)
        n = len(data) // _unit(wide)
        if size == 0:
            return n
        if size < n:
            emu.last_error = 122  # ERROR_INSUFFICIENT_BUFFER
            return 0
        emu.write(buf, data)
        return n
    return fn


HANDLERS["GetLocaleInfoA"] = (_locale_info(False), 4)
HANDLERS["GetLocaleInfoW"] = (_locale_info(True), 4)
const("GetSystemDefaultLangID", 0, LANG_ENGLISH_US)
const("GetUserDefaultLangID", 0, LANG_ENGLISH_US)

# Windows Vista's functions that name a locale ("en-US") rather than give its LCID. US English is the only locale
# installed (IsValidLocale); a null name is the user's locale, "" the invariant one (LOCALE_INVARIANT), and
# "!x-sys-default-locale" the system's.
LOCALE_NAME = "en-US"
LOCALE_INVARIANT = 0x7F
ERROR_INSUFFICIENT_BUFFER, ERROR_INVALID_PARAMETER = 122, 87
GEOCLASS_NATION, GEOID_UNITED_STATES, GEOID_NOT_AVAILABLE = 16, 244, -1


@api("GetUserGeoID", 1)
def GetUserGeoID(emu, geo_class):
    """The user's country, the United States, which matches the US English locale; GEOID_NOT_AVAILABLE for any class
    but GEOCLASS_NATION. Windows XP and later."""
    return GEOID_UNITED_STATES if geo_class == GEOCLASS_NATION else GEOID_NOT_AVAILABLE & 0xFFFFFFFF


def _put_locale_name(emu, buf, size) -> int:
    """LOCALE_NAME and its null, or its length in characters when `size` is 0; 0 with ERROR_INSUFFICIENT_BUFFER
    when `size` is too small."""
    n = len(LOCALE_NAME) + 1
    if size == 0:
        return n
    if size < n:
        emu.last_error = ERROR_INSUFFICIENT_BUFFER
        return 0
    emu.write(buf, (LOCALE_NAME + "\0").encode("utf-16-le"))
    return n


def locale_of_name(emu, p_name) -> Optional[int]:
    """The LCID a locale name stands for, or None for a locale that isn't installed."""
    if not p_name:
        return LANG_ENGLISH_US
    from .winapi import _wide

    name = _wide(emu, p_name, 0xFFFFFFFF)
    if name == "":
        return LOCALE_INVARIANT
    if name.lower() in (LOCALE_NAME.lower(), "!x-sys-default-locale"):
        return LANG_ENGLISH_US
    return None


HANDLERS["GetSystemDefaultLocaleName"] = (lambda emu, buf, size: _put_locale_name(emu, buf, size), 2)
HANDLERS["GetUserDefaultLocaleName"] = (lambda emu, buf, size: _put_locale_name(emu, buf, size), 2)


@api("LCIDToLocaleName", 4)
def LCIDToLocaleName(emu, lcid, buf, size, flags):
    if lcid not in (LANG_ENGLISH_US, 0x400, 0x800):  # US English, LOCALE_USER_DEFAULT, LOCALE_SYSTEM_DEFAULT
        emu.last_error = ERROR_INVALID_PARAMETER
        return 0
    return _put_locale_name(emu, buf, size)


@api("LocaleNameToLCID", 2)
def LocaleNameToLCID(emu, p_name, flags):
    lcid = locale_of_name(emu, p_name)
    if lcid is None:
        emu.last_error = ERROR_INVALID_PARAMETER
        return 0
    return lcid


HANDLERS["IsValidLocaleName"] = (lambda emu, p_name: int(locale_of_name(emu, p_name) is not None), 1)


@api("GetLocaleInfoEx", 4)
def GetLocaleInfoEx(emu, p_name, kind, buf, size):
    lcid = locale_of_name(emu, p_name)
    if lcid is None:
        emu.last_error = ERROR_INVALID_PARAMETER
        return 0
    return HANDLERS["GetLocaleInfoW"][0](emu, lcid, kind, buf, size)
# The file functions take names in the ANSI code page until SetFileApisToOEM, which nothing here calls (Microsoft's
# AreFileApisANSI: nonzero for ANSI). The CD's OLE32 asks before converting a storage's file name.
const("AreFileApisANSI", 0, 1)


def _systemtime(emu, p):
    """(year, month, weekday, day, hour, minute, second, ms) from a SYSTEMTIME, or now."""
    if p:
        return struct.unpack("<8H", emu.read(p, 16))
    import datetime

    now = getattr(emu, "now", None) or datetime.datetime(1997, 1, 15, 12, 0, 0)
    return (now.year, now.month, (now.weekday() + 1) % 7, now.day, now.hour, now.minute, now.second, 0)


TIME_NOMINUTESORSECONDS, TIME_NOSECONDS, TIME_NOTIMEMARKER, TIME_FORCE24HOURFORMAT = 1, 2, 4, 8


def _time_picture(picture: str, h: int, m: int, s: int, flags: int) -> str:
    import re

    if flags & TIME_FORCE24HOURFORMAT:
        picture = picture.replace("h", "H")
    if flags & TIME_NOTIMEMARKER:
        picture = re.sub(r"\s*t+", "", picture)
    if flags & (TIME_NOSECONDS | TIME_NOMINUTESORSECONDS):
        picture = re.sub(r"[:.]?s+", "", picture)
    if flags & TIME_NOMINUTESORSECONDS:
        picture = re.sub(r"[:.]?m+", "", picture)
    h12 = h % 12 or 12
    names = {"HH": f"{h:02d}", "H": str(h), "hh": f"{h12:02d}", "h": str(h12), "mm": f"{m:02d}", "m": str(m),
             "ss": f"{s:02d}", "s": str(s), "tt": "AM" if h < 12 else "PM", "t": "A" if h < 12 else "P"}
    return re.sub(r"HH|H|hh|h|mm|m|ss|s|tt|t|'[^']*'",
                  lambda mm: mm.group(0)[1:-1] if mm.group(0).startswith("'") else names[mm.group(0)], picture)


def _time_format(wide: bool):
    def fn(emu, lcid, flags, p_time, p_format, buf, size):
        st = _systemtime(emu, p_time)
        picture = _text(wide)(emu, p_format) if p_format else _locale_value(0x1003)
        text = _time_picture(picture, st[4], st[5], st[6], flags)
        n = len(text) + 1
        if size == 0:
            return n
        if size < n:
            emu.last_error = 122
            return 0
        emu.write(buf, _encode(text, wide) + b"\0" * _unit(wide))
        return n
    return fn


HANDLERS["GetTimeFormatA"] = (_time_format(False), 6)
HANDLERS["GetTimeFormatW"] = (_time_format(True), 6)


@api("GetDateFormatW", 6)
def GetDateFormatW(emu, lcid, flags, p_date, p_format, buf, size):
    """GetDateFormatA's date check and picture (winapi.date_to_format, winapi._date_picture), with the format given,
    or the locale's long (DATE_LONGDATE, 2) or short date picture: every year to 30827."""
    from .winapi import _date_picture, date_to_format

    year, month, _, day = struct.unpack("<4H", emu.read(p_date, 8)) if p_date else _systemtime(emu, 0)[:4]
    d = date_to_format(emu, year, month, day)
    if d is None:
        return 0
    if p_format:
        text = _date_picture(_w(emu, p_format), d, year)
    elif flags & 2:
        text = _date_picture(_locale_value(0x20), d, year)
    else:
        text = _date_picture(_locale_value(0x1F), d, year)
    n = len(text) + 1
    if size == 0:
        return n
    if size < n:
        emu.last_error = 122
        return 0
    emu.write(buf, _encode(text, True) + b"\0\0")
    return n


# ----- dates and times ---------------------------------------------------------------------------------------------


@api("DosDateTimeToFileTime", 3)
def DosDateTimeToFileTime(emu, date, time, p_ft):
    import datetime

    try:
        when = datetime.datetime(1980 + (date >> 9), (date >> 5) & 0xF, date & 0x1F,
                                 time >> 11, (time >> 5) & 0x3F, 2 * (time & 0x1F))
    except ValueError:
        return 0
    ticks = int((when - datetime.datetime(1601, 1, 1)).total_seconds()) * 10_000_000
    emu.write(p_ft, struct.pack("<Q", ticks))
    return 1


@api("FileTimeToDosDateTime", 3)
def FileTimeToDosDateTime(emu, p_ft, p_date, p_time):
    import datetime

    ticks = struct.unpack("<Q", emu.read(p_ft, 8))[0]
    when = datetime.datetime(1601, 1, 1) + datetime.timedelta(microseconds=ticks // 10)
    if not 1980 <= when.year <= 2107:
        return 0
    if p_date:
        emu.write(p_date, struct.pack("<H", ((when.year - 1980) << 9) | (when.month << 5) | when.day))
    if p_time:
        emu.write(p_time, struct.pack("<H", (when.hour << 11) | (when.minute << 5) | (when.second // 2)))
    return 1


@api("SetLocalTime", 1)
def SetLocalTime(emu, p):
    """Records the time the program set; the emulator's clock does not move (a program may not set the clock
    of the machine it runs on)."""
    emu.events.append(("SetLocalTime", _systemtime(emu, p)))
    return 1


HANDLERS["SetSystemTime"] = (lambda emu, p: (emu.events.append(("SetSystemTime", _systemtime(emu, p))), 1)[1], 1)


@api("SetTimeZoneInformation", 1)
def SetTimeZoneInformation(emu, p):
    emu.state["time_zone"] = bytes(emu.read(p, 172))
    return 1


# ----- the system -------------------------------------------------------------------------------------------------


@api("GetSystemInfo", 1)
def GetSystemInfo(emu, p):
    """One Pentium, 4 KB pages, 64 KB allocation granularity: SYSTEM_INFO as Windows NT 4.0 fills it."""
    if emu.arch.bits == 64:  # PROCESSOR_ARCHITECTURE_AMD64 and PROCESSOR_AMD_X8664
        emu.put("HHI3PIIIHH", p, 9, 0, 0x1000, 0x10000, 0x7FFFFFEFFFF, 1, 1, 8664, 0x10000, 6, 0x0F0B)
    else:
        emu.put("HHI3PIIIHH", p, 0, 0, 0x1000, 0x10000, 0x7FFEFFFF, 1, 1, 586, 0x10000, 5, 0x0204)
    return 0


@api("GetNativeSystemInfo", 1)
def GetNativeSystemInfo(emu, p):
    """What GetSystemInfo gives: on 32-bit Windows a 32-bit program sees the machine as it is. Windows XP and later."""
    return GetSystemInfo(emu, p)


@api("IsProcessorFeaturePresent", 1)
def IsProcessorFeaturePresent(emu, feature):
    """The Pentium that GetSystemInfo describes: CMPXCHG8B (PF_COMPARE_EXCHANGE_DOUBLE) and RDTSC
    (PF_RDTSC_INSTRUCTION_AVAILABLE), and no MMX, SSE or SSE2, so the C run-time library uses its plain x87 and
    integer code."""
    return 1 if feature in (2, 8) else 0


@api("ProcessIdToSessionId", 2)
def ProcessIdToSessionId(emu, pid, p_session):
    """Session 0, the console's, which every process on the machine runs in. Windows 2000 and later."""
    emu.write(p_session, struct.pack("<I", 0))
    return 1


def _get_long_path_name(wide: bool):
    def handler(emu, p_short, buffer, size):
        """The path as given: the machine's files have no short names. Returns the length, or the size needed with
        its NUL when the buffer is too small. Windows 2000 and later."""
        name = _text(wide)(emu, p_short) or ""
        data = _encode(name, wide)
        unit = 2 if wide else 1
        if len(data) // unit + 1 > size:
            return len(data) // unit + 1
        emu.write(buffer, data + b"\0" * unit)
        return len(data) // unit
    return handler


HANDLERS["GetLongPathNameA"] = (_get_long_path_name(False), 3)
HANDLERS["GetLongPathNameW"] = (_get_long_path_name(True), 3)
const("GetUserDefaultUILanguage", 0, LANG_ENGLISH_US)  # Windows 2000 and later


@api("CreateMemoryResourceNotification", 1)
def CreateMemoryResourceNotification(emu, kind):
    """A handle that QueryMemoryResourceNotification reads. Windows XP and later."""
    return 0x7A000 + kind


@api("QueryMemoryResourceNotification", 2)
def QueryMemoryResourceNotification(emu, handle, p_state):
    """FALSE: memory is neither low nor high, on a machine with its memory half free (GlobalMemoryStatus)."""
    emu.write(p_state, struct.pack("<I", 0))
    return 1


@api("GetProcessTimes", 5)
def GetProcessTimes(emu, process, p_creation, p_exit, p_kernel, p_user):
    """The process started when the machine's clock did (FIXED_SYSTEMTIME) and hasn't ended, and has used no time:
    running code takes none on this machine (clock.py)."""
    from .winapi import FIXED_SYSTEMTIME, _filetime_of

    emu.write(p_creation, struct.pack("<Q", _filetime_of(FIXED_SYSTEMTIME)))
    for p in (p_exit, p_kernel, p_user):
        emu.write(p, struct.pack("<Q", 0))
    return 1


@api("GetThreadTimes", 5)
def GetThreadTimes(emu, thread, p_creation, p_exit, p_kernel, p_user):
    """As GetProcessTimes: every thread started when the machine's clock did and has used no time."""
    return GetProcessTimes(emu, thread, p_creation, p_exit, p_kernel, p_user)


def _memory(emu) -> tuple:
    """The machine's memory, as (load in percent, physical, free physical, page file, free page file, address space,
    free address space), in bytes: 32 MB, half of it free, on Windows 95 to XP, and 2 GB, half of it free, from
    Windows Vista on, whose 32-bit editions need 1 GB. Either way a 2 GB address space."""
    from .winapi import windows_version

    mb = 1 << 20
    physical = 2048 * mb if windows_version(emu)[:2] >= (6, 0) else 32 * mb
    return 50, physical, physical // 2, physical * 2, physical * 3 // 2, 0x7FFE0000, 0x7F000000


def _mapped(emu) -> list:
    """The process's memory, as (first address, last address, unicorn's protection) for each mapped region: all of it
    in the working set, since nothing is paged out."""
    return list(emu.uc.mem_regions())


ERROR_BAD_LENGTH = 24


@api("K32GetModuleFileNameExW", 4)
def K32GetModuleFileNameExW(emu, process, module, buf, size):
    """GetModuleFileNameW for a module of this process: the only one whose modules a program looks up here."""
    if process != 0xFFFFFFFF:
        raise NotImplementedError(f"K32GetModuleFileNameExW of process 0x{process:X}")
    return HANDLERS["GetModuleFileNameW"][0](emu, module, buf, size)


PROCESS_NAME_NATIVE = 1


@api("QueryFullProcessImageNameW", 4)
def QueryFullProcessImageNameW(emu, process, flags, buf, p_size):
    """The path of a process's program. The size is in characters: the buffer's with room for the NUL, then the
    path's without it."""
    from .processes import process_of_handle
    from .security import ERROR_INSUFFICIENT_BUFFER
    from .winapi import module_file_name

    if flags & PROCESS_NAME_NATIVE:
        raise NotImplementedError("QueryFullProcessImageNameW with PROCESS_NAME_NATIVE")
    target = process_of_handle(emu, process)
    if target is None:
        emu.last_error = 6  # ERROR_INVALID_HANDLE
        return 0
    text = module_file_name(target, 0).decode("cp1252")
    if emu.u32(p_size) <= len(text):
        emu.last_error = ERROR_INSUFFICIENT_BUFFER
        return 0
    emu.write(buf, (text + "\0").encode("utf-16-le"))
    emu.put_u32(p_size, len(text))
    return 1


@api("K32GetProcessImageFileNameW", 3)
def K32GetProcessImageFileNameW(emu, process, buf, size):
    """The path of a process's program in the native form, which names the volume's device in place of its drive: C: is
    the first partition of the only disk here. Returns the length without the NUL, or 0 when the buffer is too small.
    Windows 7's KERNEL32 has it, which is PSAPI's GetProcessImageFileName."""
    from .processes import process_of_handle
    from .security import ERROR_INSUFFICIENT_BUFFER
    from .winapi import module_file_name

    target = process_of_handle(emu, process)
    if target is None:
        emu.last_error = 6  # ERROR_INVALID_HANDLE
        return 0
    path = module_file_name(target, 0).decode("cp1252")
    if path[:2].upper() != "C:":
        raise NotImplementedError(f"K32GetProcessImageFileNameW of {path}")
    text = "\\Device\\HarddiskVolume1" + path[2:]
    if size <= len(text):
        emu.last_error = ERROR_INSUFFICIENT_BUFFER
        return 0
    emu.write(buf, (text + "\0").encode("utf-16-le"))
    return len(text)


@api("K32QueryWorkingSet", 3)
def K32QueryWorkingSet(emu, process, buffer, size):
    """PSAPI_WORKING_SET_INFORMATION: the number of pages, then a PSAPI_WORKING_SET_BLOCK for each, which holds the
    page's number above bit 12 and its protection in bits 0 to 4 (1 read-only, 4 read and write, 3 and 6 the same
    with execute), with a share count of 0. When the buffer is too small, FALSE with ERROR_BAD_LENGTH and the number of
    pages written. Windows 7's KERNEL32 has it, which is PSAPI's QueryWorkingSet."""
    from unicorn import UC_PROT_EXEC, UC_PROT_WRITE

    blocks = []
    for begin, end, prot in _mapped(emu):
        kind = 4 if prot & UC_PROT_WRITE else 1
        if prot & UC_PROT_EXEC:
            kind = 6 if prot & UC_PROT_WRITE else 3
        blocks.extend((page << 12) | kind for page in range(begin >> 12, (end >> 12) + 1))
    if size >= 4:
        emu.put_ptr(buffer, len(blocks))
    if size < emu.pointer_size * (1 + len(blocks)):
        emu.last_error = ERROR_BAD_LENGTH
        return 0
    emu.write(buffer + emu.pointer_size, emu.arch.pack(*blocks))
    return 1


@api("K32GetProcessMemoryInfo", 3)
def K32GetProcessMemoryInfo(emu, process, p_counters, size):
    """PROCESS_MEMORY_COUNTERS (40 bytes), or PROCESS_MEMORY_COUNTERS_EX (44), which adds PrivateUsage. The working
    set, its peak, the page file use and the private use are all the memory the emulator has mapped, since nothing
    is paged out; there are no page faults and no pool use. Windows 7's KERNEL32 has it, which is PSAPI's
    GetProcessMemoryInfo."""
    counters = "II8P"
    basic = emu.arch.layout(counters).size
    if size < basic:
        emu.last_error = ERROR_INSUFFICIENT_BUFFER
        return 0
    used = min(sum(end - begin + 1 for begin, end, _ in _mapped(emu)), 0xFFFFFFFF)
    extended = size >= basic + emu.pointer_size
    emu.put(counters, p_counters, basic + emu.pointer_size if extended else basic, 0, used, used, 0, 0, 0, 0, used, used)
    if extended:
        emu.put_ptr(p_counters + basic, used)
    return 1


@api("GlobalMemoryStatus", 1)
def GlobalMemoryStatus(emu, p):
    emu.write(p, struct.pack("<8I", 32, *_memory(emu)))
    return 0


@api("GlobalMemoryStatusEx", 1)
def GlobalMemoryStatusEx(emu, p):
    """GlobalMemoryStatus's figures in MEMORYSTATUSEX, whose caller sets dwLength (64)."""
    if emu.u32(p) != 64:
        emu.last_error = 87  # ERROR_INVALID_PARAMETER
        return 0
    emu.write(p + 4, struct.pack("<I7Q", *_memory(emu), 0))
    return 1


@api("InitOnceExecuteOnce", 4)
def InitOnceExecuteOnce(emu, p_once, routine, parameter, p_context):
    """Runs routine(once, parameter, &context) the first time, and gives the context it left every time (Windows Vista
    and later). The INIT_ONCE holds the context with INIT_ONCE_COMPLETE set in its low bits, INIT_ONCE_CTX_RESERVED_BITS,
    which a context must leave clear."""
    COMPLETE, RESERVED = 2, 3
    if not emu.ptr(p_once) & RESERVED:
        p_new = emu.alloc(emu.pointer_size)
        emu.put_ptr(p_new, 0)
        if not emu.call(routine, p_once, parameter, p_new) & 0xFFFFFFFF:
            return 0
        emu.put_ptr(p_once, emu.ptr(p_new) & ~RESERVED | COMPLETE)
    if p_context:
        emu.put_ptr(p_context, emu.ptr(p_once) & ~RESERVED)
    return 1


@api("InitOnceBeginInitialize", 4)
def InitOnceBeginInitialize(emu, p_once, flags, p_pending, p_context):
    """Asks whether a one-time set-up is still to be done (Windows Vista and later). The INIT_ONCE's low two bits are 0
    before it, 1 while one thread does it, 3 while any thread may (INIT_ONCE_ASYNC), and 2 with the context above them
    when it is done, as in Wine. The call fails when the flags don't match how the set-up was begun."""
    from . import threads

    CHECK_ONLY, ASYNC, RESERVED = 1, 2, 3

    def state() -> int:
        return emu.ptr(p_once) & RESERVED

    if flags & CHECK_ONLY:
        if flags & ASYNC or state() != 2:
            emu.last_error = 87 if flags & ASYNC else 31  # ERROR_INVALID_PARAMETER, ERROR_GEN_FAILURE
            return 0
    else:
        if state() == 1 and not flags & ASYNC:
            threads.wait(emu, lambda: state() != 1, 0xFFFFFFFF, f"the one-time set-up at 0x{p_once:X}")
        if state() == 0:
            emu.put_ptr(p_once, 3 if flags & ASYNC else 1)
            emu.put_u32(p_pending, 1)
            return 1
        if state() != 2:
            if state() == 1 or not flags & ASYNC:
                emu.last_error = 87
                return 0
            emu.put_u32(p_pending, 1)
            return 1
    emu.put_u32(p_pending, 0)
    if p_context:
        emu.put_ptr(p_context, emu.ptr(p_once) & ~RESERVED)
    return 1


@api("InitOnceComplete", 3)
def InitOnceComplete(emu, p_once, flags, context):
    """Ends the set-up InitOnceBeginInitialize began, keeping `context`, or with INIT_ONCE_INIT_FAILED puts the
    INIT_ONCE back as it was before it."""
    ASYNC, FAILED, RESERVED = 2, 4, 3
    state = emu.ptr(p_once) & RESERVED
    if context & RESERVED or flags & FAILED and (context or flags & ASYNC) or state == 3 and not flags & ASYNC:
        emu.last_error = 87
        return 0
    if state not in (1, 3):
        emu.last_error = 31
        return 0
    emu.put_ptr(p_once, 0 if flags & FAILED else context | 2)
    return 1


@api("NtQuerySystemInformation", 4)
def NtQuerySystemInformation(emu, kind, p_buffer, size, p_needed):
    """SystemSpeculationControlInformation (Windows 10 1709 and later): the processor has no speculation control for
    Windows to use, so every flag is clear. No other class is modelled."""
    from .winapi import windows_version

    if kind != 201 or windows_version(emu)[2] < 16299:
        raise NotImplementedError(f"NtQuerySystemInformation({kind})")
    if p_needed:
        emu.put_u32(p_needed, 4)
    if size != 4:
        return 0xC0000004  # STATUS_INFO_LENGTH_MISMATCH
    emu.put_u32(p_buffer, 0)
    return 0


@api("GetLogicalProcessorInformation", 2)
def GetLogicalProcessorInformation(emu, p_buffer, p_size):
    """The machine's one processor, as a SYSTEM_LOGICAL_PROCESSOR_INFORMATION for each of its core, its NUMA node and its
    package. It says nothing of the processor's caches."""
    p = emu.pointer_size
    needed, room = 3 * (2 * p + 16), emu.u32(p_size)
    emu.put_u32(p_size, needed)
    if room < needed or not p_buffer:
        emu.last_error = 122  # ERROR_INSUFFICIENT_BUFFER
        return 0
    core, node, package = 0, 1, 3  # LOGICAL_PROCESSOR_RELATIONSHIP
    emu.write(p_buffer, b"".join((1).to_bytes(p, "little") + kind.to_bytes(p, "little") + bytes(16)
                                 for kind in (core, node, package)))
    return 1


@api("GetPhysicallyInstalledSystemMemory", 1)
def GetPhysicallyInstalledSystemMemory(emu, p_kilobytes):
    """The memory fitted, in KB, as a 64-bit number (Windows Vista SP1 and later)."""
    if not p_kilobytes:
        emu.last_error = 87  # ERROR_INVALID_PARAMETER
        return 0
    emu.write(p_kilobytes, struct.pack("<Q", _memory(emu)[1] // 1024))
    return 1


@api("OutputDebugStringW", 1)
def OutputDebugStringW(emu, p):
    emu.events.append(("OutputDebugString", _w(emu, p)))
    return 0


@api("OutputDebugStringA", 1)
def OutputDebugStringA(emu, p):
    emu.events.append(("OutputDebugString", emu.cstr(p).decode("cp1252", "replace")))
    return 0


@api("LoadLibraryW", 1)
def LoadLibraryW(emu, p):
    name = _w(emu, p) or ""
    return HANDLERS["LoadLibraryA"][0](emu, emu.alloc_bytes(name.encode("cp1252", "replace") + b"\0"))


@api("LoadLibraryExW", 3)
def LoadLibraryExW(emu, p, file, flags):
    name = _w(emu, p) or ""
    return HANDLERS["LoadLibraryExA"][0](emu, emu.alloc_bytes(name.encode("cp1252", "replace") + b"\0"), file, flags)


@api("GetModuleHandleW", 1)
def GetModuleHandleW(emu, p):
    if not p:
        return HANDLERS["GetModuleHandleA"][0](emu, 0)
    name = _w(emu, p) or ""
    return HANDLERS["GetModuleHandleA"][0](emu, emu.alloc_bytes(name.encode("cp1252", "replace") + b"\0"))


def _module_containing(emu, address: int) -> int:
    """The handle (base) of the loaded image whose memory holds `address`, or 0."""
    images = [(emu.base, emu.pe)] + [(module.base, module.pe) for module in emu.modules.values()]
    for base, pe in images:
        if pe is not None and base <= address < base + pe.OPTIONAL_HEADER.SizeOfImage:
            return base
    return 0


def _get_module_handle_ex(wide: bool):
    def handler(emu, flags, p_name, p_module):
        """GetModuleHandle's handle, or with GET_MODULE_HANDLE_EX_FLAG_FROM_ADDRESS (4) the handle of the image
        whose memory holds the address p_name gives. Reference counts aren't kept (FreeLibrary does nothing), so the
        PIN (1) and UNCHANGED_REFCOUNT (2) flags change nothing. Windows XP and later."""
        if flags & 4:
            handle = _module_containing(emu, p_name)
        else:
            handle = HANDLERS["GetModuleHandleW" if wide else "GetModuleHandleA"][0](emu, p_name)
        if p_module:
            emu.put_ptr(p_module, handle)
        if not handle:
            emu.last_error = 126  # ERROR_MOD_NOT_FOUND
            return 0
        return 1
    return handler


HANDLERS["GetModuleHandleExA"] = (_get_module_handle_ex(False), 3)
HANDLERS["GetModuleHandleExW"] = (_get_module_handle_ex(True), 3)


@api("SetProcessWorkingSetSize", 3)
def SetProcessWorkingSetSize(emu, process, least, most):
    """How much of the process Windows keeps in memory, which changes nothing the process sees."""
    return 1


@api("FindResourceExA", 4)
def FindResourceExA(emu, module, kind, name, language):
    return HANDLERS["FindResourceA"][0](emu, module, name, kind)


@api("EnumResourceNamesA", 4)
def EnumResourceNamesA(emu, module, kind, callback, param):
    """Calls the callback with each resource name of the type, as an integer id or a string, until it returns
    FALSE."""
    from .winapi import _resource_id

    loaded = emu.module(module)
    pe = loaded.pe if loaded else emu.pe
    want = _resource_id(emu, kind)
    for k in getattr(pe, "DIRECTORY_ENTRY_RESOURCE", type("", (), {"entries": []})).entries:
        key = k.id if k.id is not None else str(k.name).upper()
        if key != want and str(key) != str(want):
            continue
        for n in k.directory.entries:
            name = n.id if n.name is None else emu.alloc_bytes(str(n.name).encode("cp1252") + b"\0")
            if not emu.call(callback, module, kind, name, param):
                break
        return 1
    emu.last_error = 1813  # ERROR_RESOURCE_TYPE_NOT_FOUND
    return 0


def _enum_resource_languages(wide: bool):
    def handler(emu, module, kind, name, callback, param):
        """Calls the callback with the language of each copy of the resource, until it returns FALSE."""
        from .winapi import _resource_id, _resource_id_w

        read = _resource_id_w if wide else _resource_id
        entries = [emu.module(module).pe if emu.module(module) else emu.pe if module in (0, emu.base) else None]
        entries = getattr(entries[0], "DIRECTORY_ENTRY_RESOURCE", None)
        for value, error in ((read(emu, kind), 1813), (read(emu, name), 1814)):  # ERROR_RESOURCE_TYPE/NAME_NOT_FOUND
            entries = next((e.directory for e in getattr(entries, "entries", ()) if str(value) ==
                            (str(e.id) if e.name is None else str(e.name).upper())), None)
            if entries is None:
                emu.last_error = error
                return 0
        for language in entries.entries:
            if not emu.call(callback, module, kind, name, language.id, param):
                break
        return 1
    return handler


HANDLERS["EnumResourceLanguagesA"] = (_enum_resource_languages(False), 5)
HANDLERS["EnumResourceLanguagesW"] = (_enum_resource_languages(True), 5)


# ----- other programs ---------------------------------------------------------------------------------------------
# A request to start a program is recorded in emu.events. A program the run lets programs start (emu.programs) runs
# as another process on the machine (processes.py). When the program's file isn't there, CreateProcess fails with
# ERROR_FILE_NOT_FOUND, as on Windows. The harness runs no other program: that is its own policy, so that only the
# approved, hash-checked files run, and not Windows behaviour. For such a program whose file is there, the call
# succeeds and the harness gives a process (and its first thread) that has already ended with exit code 0, so that a
# caller waiting for the process or reading its exit code goes on. What the program would have done is left out, and
# the event in emu.events shows the run that it was asked for.


def _start_program(emu, command: str) -> Optional[Tuple[int, int, int, int]]:
    """(process handle, thread handle, process id, thread id), or None when the program isn't there."""
    from . import processes, system

    exe = command.strip()
    if exe.startswith('"'):
        exe = exe[1:].split('"', 1)[0]
    else:
        exe = exe.split(" ", 1)[0]
    path = filesystem.search_path(emu, "", exe, ".exe") if "\\" not in exe else filesystem.full_path(emu, exe)
    emu.events.append(("StartProgram", command, path))
    if not path or path not in emu.files:
        emu.last_error = ERROR_FILE_NOT_FOUND
        return None
    if processes.may_run(emu, path):
        return processes.create(emu, path, command)
    handle = system._create(emu, "process", 0, signalled=True, exit_code=0)
    thread = system._create(emu, "thread", 0, signalled=True)
    n = emu.state.get("process_count", 0) + 1
    emu.state["process_count"] = n
    return handle, thread, 0x400 + 8 * n, 0x404 + 8 * n


@api("CreateProcessA", 10)
def CreateProcessA(emu, p_app, p_command, pa, ta, inherit, flags, env, p_dir, p_startup, p_info):
    command = _a(emu, p_command) or _a(emu, p_app) or ""
    if p_app and p_command:
        command = f'"{_a(emu, p_app)}" {command}'
    started = _start_program(emu, command)
    if started is None:
        return 0
    if p_info:
        emu.write(p_info, struct.pack("<4I", *started))
    return 1


@api("WinExec", 2)
def WinExec(emu, p_command, show):
    return 0 if _start_program(emu, _a(emu, p_command) or "") is None else 33


@api("GetExitCodeProcess", 2)
def GetExitCodeProcess(emu, handle, p_code):
    from . import system

    if handle == 0xFFFFFFFF:
        emu.put_u32(p_code, 259)  # STILL_ACTIVE
        return 1
    obj = system.objects(emu).get(handle)
    if obj is None or obj["kind"] != "process":
        emu.last_error = 6
        return 0
    emu.put_u32(p_code, obj.get("exit_code", 0))
    return 1


LOCALE_WINDOWS, LOCALE_NEUTRALDATA, LOCALE_SPECIFICDATA = 0x1, 0x10, 0x20


@api("EnumSystemLocalesEx", 4)
def EnumSystemLocalesEx(emu, proc, flags, lparam, reserved):
    """Calls proc(name, kind, lparam) for each locale installed, by name, until it returns FALSE (Windows Vista and
    later). Only US English is installed: "en-US", and its neutral locale "en" when flags ask for neutral locales
    (LOCALE_NEUTRALDATA, or 0 for all)."""
    locales = []
    if flags == 0 or flags & LOCALE_NEUTRALDATA:
        locales.append(("en", LOCALE_WINDOWS | LOCALE_NEUTRALDATA))
    if flags == 0 or flags & (LOCALE_SPECIFICDATA | LOCALE_WINDOWS):
        locales.append((LOCALE_NAME, LOCALE_WINDOWS | LOCALE_SPECIFICDATA))
    for name, kind in locales:
        if not emu.call(proc, emu.alloc_bytes(name.encode("utf-16-le") + b"\0\0"), kind, lparam):
            break
    return 1


MUI_LANGUAGE_ID, MUI_LANGUAGE_NAME = 0x4, 0x8


def _preferred_ui_languages(emu, flags, p_count, buf, p_size):
    """The user's or the thread's list of user interface languages: US English alone, by name or as four hex digits.
    Each string ends with a NUL and the list with another. The size is in characters, and with no buffer it is what
    the list needs."""
    from .security import ERROR_INSUFFICIENT_BUFFER

    if flags & MUI_LANGUAGE_ID and flags & MUI_LANGUAGE_NAME or not buf and emu.u32(p_size):
        emu.last_error = ERROR_INVALID_PARAMETER
        return 0
    text = (f"{LANG_ENGLISH_US:04X}" if flags & MUI_LANGUAGE_ID else LOCALE_NAME) + "\0\0"
    room = emu.u32(p_size)
    emu.put_u32(p_count, 1)
    emu.put_u32(p_size, len(text))
    if not buf:
        return 1
    if room < len(text):
        emu.last_error = ERROR_INSUFFICIENT_BUFFER
        return 0
    emu.write(buf, text.encode("utf-16-le"))
    return 1


HANDLERS["GetUserPreferredUILanguages"] = (_preferred_ui_languages, 4)
HANDLERS["GetSystemPreferredUILanguages"] = (_preferred_ui_languages, 4)


# PROCESS_MITIGATION_POLICY: the policies whose structure is one DWORD of flags. ProcessDEPPolicy (0) has a second field.
_MITIGATION_POLICIES = range(1, 13)
_LAST_MITIGATION_POLICY = 14  # ProcessSideChannelIsolationPolicy, the last that Windows 10 version 1809 has


@api("SetProcessMitigationPolicy", 3)
def SetProcessMitigationPolicy(emu, policy, p_value, size):
    """Keeps the flags for GetProcessMitigationPolicy, and records them. Nothing here depends on one: they turn on
    checks that Windows makes, such as ending the process at a bad handle. A policy from a later Windows is an invalid
    parameter."""
    if policy > _LAST_MITIGATION_POLICY:
        emu.last_error = ERROR_INVALID_PARAMETER
        return 0
    if policy not in _MITIGATION_POLICIES or size != 4:
        raise NotImplementedError(f"SetProcessMitigationPolicy({policy}, {size} bytes)")
    flags = emu.u32(p_value)
    emu.__dict__.setdefault("mitigation_policies", {})[policy] = flags
    emu.events.append(("SetProcessMitigationPolicy", policy, flags))
    return 1


@api("GetProcessMitigationPolicy", 4)
def GetProcessMitigationPolicy(emu, process, policy, p_value, size):
    """The flags a program has set, or none."""
    from .processes import process_of_handle

    if policy not in _MITIGATION_POLICIES or size != 4:
        raise NotImplementedError(f"GetProcessMitigationPolicy({policy}, {size} bytes)")
    target = process_of_handle(emu, process)
    if target is None:
        emu.last_error = 6  # ERROR_INVALID_HANDLE
        return 0
    emu.put_u32(p_value, target.__dict__.get("mitigation_policies", {}).get(policy, 0))
    return 1
