"""SHLWAPI.DLL, the shell's light-weight utility library, which Internet Explorer 4.0 installs (and Windows 98 and
Windows 2000 have). Outlook 98, which needs Internet Explorer 4.01, loads it on first use (a delay-load import) for
its path functions.

It is a fake module that LoadLibrary finds only on a machine where Internet Explorer 4.0 is installed
(winapi.FAKE_MODULE_INSTALLED_WITH, winapi.install_component), as Windows NT 4.0 doesn't have it. What each function
does and returns follows Wine's (dlls/kernelbase/path.c and string.c, where SHLWAPI's own forwards to them).

The Path functions' rules work on ANSI paths, stepping over a double-byte character's trail byte as CharNextA does. The
wide versions find the place in the path by the same rules (_shape).

Windows 7 comes with Internet Explorer 8, so a 64-bit machine has this DLL too (messaging.py)."""

from __future__ import annotations

import re
import struct
from typing import Optional

from .winapi import FAKE_MODULE_INSTALLED_WITH, FAKE_MODULES, HANDLERS

MAX_PATH = 260
INTERNET_EXPLORER_4 = "Internet Explorer 4.0"


def _chars(emu, text: bytes):
    """The offsets at which each character of `text` (ANSI, in the machine's code page) starts."""
    from .winapi import IsDBCSLeadByteEx

    i = 0
    while i < len(text):
        yield i
        i += 2 if IsDBCSLeadByteEx(emu, 0, text[i]) and i + 1 < len(text) else 1


def add_backslash(emu, path: bytes) -> Optional[bytes]:
    """`path` with a backslash after its last character unless that is one already. None when it is MAX_PATH
    characters or longer; an empty path stays empty."""
    if len(path) >= MAX_PATH:
        return None
    last = list(_chars(emu, path))
    if last and path[last[-1]:] != b"\\":
        return path + b"\\"
    return path


def _is_unc(path: bytes) -> bool:
    return path[:2] == b"\\\\"


def _is_relative(path: bytes) -> bool:
    """Wine's PathIsRelative: not relative when it starts with a backslash or has a drive (a letter and a colon)."""
    return not (path[:1] == b"\\" or path[1:2] == b":")


def _strip_to_root(path: bytes) -> bytes:
    """Wine's PathStripToRoot, for the paths PathCombine gives it: a drive's "X:\\" or "X:", a UNC path's
    "\\\\server\\share", else the empty string."""
    if path[1:3] == b":\\":
        return path[:3]
    if path[1:2] == b":":
        return path[:2]
    if _is_unc(path):
        parts = path[2:].split(b"\\")
        return b"\\\\" + b"\\".join(parts[:2])
    return b"\\" if path[:1] == b"\\" else b""


def canonicalize(path: bytes) -> bytes:
    """Wine's PathCanonicalize: "." components dropped and each ".." removing the component before it, never above
    the root (a drive's "X:\\" or a UNC path's "\\\\")."""
    if not path:
        return b"\\"
    root = b""
    if path[1:3] == b":\\":
        root, rest = path[:3], path[3:]
    elif _is_unc(path):
        root, rest = b"\\\\", path[2:]
    elif path[:1] == b"\\":
        root, rest = b"\\", path[1:]
    else:
        rest = path
    parts = rest.split(b"\\")
    out = []
    for i, part in enumerate(parts):
        last = i == len(parts) - 1
        if part == b".":
            if last:
                out.append(b"")  # "dir\." keeps the backslash before it
            continue
        if part == b"..":
            if out:
                out.pop()
            if last:
                out.append(b"")
            continue
        out.append(part)
    return root + b"\\".join(out)


def combine(emu, directory: bytes, file: bytes) -> Optional[bytes]:
    """Wine's PathCombine: `file` alone when it is an absolute path or `directory` is empty; `file` under
    `directory`'s root when it starts with one backslash; else the two joined by one backslash. Then canonicalized.
    None when the result would be MAX_PATH characters or longer."""
    use_both, strip = False, False
    if not file:
        temp = directory
    elif not directory or not _is_relative(file):
        if not directory or file[:1] != b"\\" or _is_unc(file):
            temp = file
        else:
            use_both, strip = True, True
    else:
        use_both = True
    if use_both:
        temp = directory
        if strip:
            temp = _strip_to_root(temp)
            file = file[1:]
        temp = add_backslash(emu, temp)
        if temp is None or len(temp) + len(file) >= MAX_PATH:
            return None
        temp += file
    return canonicalize(temp)


def _path_add_backslash(emu, p_path):
    """The address of the path's terminating zero once the backslash is added; 0 for no path or one MAX_PATH
    characters or longer."""
    if not p_path:
        return 0
    path = emu.cstr(p_path)
    added = add_backslash(emu, path)
    if added is None:
        return 0
    if added != path:
        emu.write(p_path, added + b"\0")
    return p_path + len(added)


def _path_append(emu, p_path, p_more):
    """`more` added to the path as a new component (PathCombine), after the backslashes it starts with unless it
    is a UNC path. FALSE when either is missing or the result is too long."""
    if not p_path or not p_more:
        return 0
    more = emu.cstr(p_more)
    if not _is_unc(more):
        more = more.lstrip(b"\\")
    combined = combine(emu, emu.cstr(p_path), more)
    if combined is None:
        return 0
    emu.write(p_path, combined + b"\0")
    return 1


def file_name_offset(path: bytes) -> int:
    """Wine's PathFindFileName: where the last component starts, after the last "\\", "/" or ":" that has a
    character other than a slash after it."""
    start = 0
    for i, ch in enumerate(path):
        if ch in b"\\/:" and i + 1 < len(path) and path[i + 1] not in b"\\/":
            start = i + 1
    return start


def _path_strip_path(emu, p_path):
    """The path's file name moved to its start, as PathStripPath leaves it."""
    if p_path:
        path = emu.cstr(p_path)
        start = file_name_offset(path)
        if start:
            emu.write(p_path, path[start:] + b"\0")
    return 0


def _str_cpy_w(emu, p_dst, p_src):
    """The Unicode string at `src` copied to `dst`, with its terminating zero; returns `dst`. Nothing is copied
    when either is missing."""
    if p_dst and p_src:
        out = bytearray()
        while True:
            ch = bytes(emu.read(p_src + len(out), 2))
            out += ch
            if ch == b"\0\0":
                break
        emu.write(p_dst, bytes(out))
    return p_dst


def _path_find_file_name(emu, p_path):
    return p_path + file_name_offset(emu.cstr(p_path)) if p_path else 0


def _is_drive(path: bytes) -> bool:
    return path[:1].isalpha() and path[1:2] == b":"


def remove_file_spec(path: bytes) -> Optional[bytes]:
    """Wine's PathRemoveFileSpec: `path` without its last component and the backslash before it, but never without
    its root. None when there was nothing to take away."""
    if not path:
        return None
    if _is_drive(path):
        root = 3 if path[2:3] == b"\\" else 2
    else:
        root = 1 if path[:1] == b"\\" else 0
        if path[root + 1:root + 2] != b"?":
            if path[root:root + 1] == b"\\":
                root += 1
            if root > 1 and _is_drive(path[root:]):
                root += 2
            if path[root:root + 1] == b"\\" and path[root + 1:root + 2] not in (b"", b"\\"):
                root += 1
    last = path.rfind(b"\\", root)
    if last > root:
        return path[:last - 1] if path[last - 1:last] == b"\\" else path[:last]
    return path[:root] if len(path) > root else None


def _path_remove_file_spec(emu, p_path):
    left = remove_file_spec(emu.cstr(p_path)) if p_path else None
    if left is None:
        return 0
    emu.write(p_path + len(left), b"\0")
    return 1


def is_root(path: bytes) -> bool:
    """Wine's PathIsRoot: "\\", "X:\\", or a UNC path of a server, or of a server and a share, and nothing after."""
    if _is_unc(path):
        return path.count(b"\\", 2) <= 1 and not (len(path) > 2 and path.endswith(b"\\"))
    return path == b"\\" or (len(path) == 3 and path[1:] == b":\\")


def _path_remove_backslash(emu, p_path):
    """The address of the path's last character, where a backslash is replaced by the terminating zero, unless the
    path is a root."""
    if not p_path:
        return 0
    path = emu.cstr(p_path)
    last = (list(_chars(emu, path)) or [0])[-1]
    if path[last:] == b"\\" and not is_root(path):
        emu.write(p_path + last, b"\0")
    return p_path + last


def _path_file_exists(emu, p_path):
    from .winapi import HANDLERS

    return int(bool(p_path) and HANDLERS["GetFileAttributesA"][0](emu, p_path) != 0xFFFFFFFF)


def _path_is_unc(emu, p_path):
    return int(bool(p_path) and _is_unc(emu.cstr(p_path)))


def _path_is_url(emu, p_path):
    """Whether the text starts with a URL's scheme: at least two letters, digits, "+", "-" or ".", then a colon
    (Wine's ParseURL)."""
    return int(bool(p_path) and re.match(rb"[A-Za-z0-9+.\-]{2,}:", emu.cstr(p_path)) is not None)


def _reg_get_us_value(emu, p_key, p_value, p_type, p_data, p_size, ignore_user, p_default, default_size):
    """A value from the user's copy of the key (HKEY_CURRENT_USER), unless `ignore_user`, else the machine's
    (HKEY_LOCAL_MACHINE), else the default the caller gives (Microsoft's SHRegGetUSValue)."""
    from .winapi import HANDLERS

    def call(name, *args):
        return HANDLERS[name][0](emu, *args)

    opened = emu.alloc(4)
    result = 2  # ERROR_FILE_NOT_FOUND
    for root in (0x80000001, 0x80000002)[1 if ignore_user else 0:]:
        result = call("RegOpenKeyExA", root, p_key, 0, 0x20019, opened)  # KEY_READ
        if result == 0:
            result = call("RegQueryValueExA", emu.u32(opened), p_value, 0, p_type, p_data, p_size)
            call("RegCloseKey", emu.u32(opened))
        if result == 0:
            return 0
    if p_default and default_size and p_data and p_size and emu.u32(p_size) >= default_size:
        emu.write(p_data, emu.read(p_default, default_size))
        emu.put_u32(p_size, default_size)
        return 0
    return result


# ----- wide versions --------------------------------------------------------------------------------------------------


def _path_remove_blanks_w(emu, p_path):
    """The spaces before and after a path taken off, in place."""
    if p_path:
        emu.write(p_path, _wide(emu, p_path).strip(" ").encode("utf-16-le", "surrogatepass") + b"\0\0")
    return 0


def _wide(emu, p: int) -> str:
    """The Unicode string at an address, one character for each UTF-16 unit."""
    out = bytearray()
    while emu.read(p + len(out), 2) != b"\0\0":
        out += emu.read(p + len(out), 2)
    return "".join(map(chr, struct.unpack(f"<{len(out) // 2}H", out)))


def _shape(text: str) -> bytes:
    """A path as the rules above see it, with a letter for each character outside ASCII, so that an offset in it is an
    offset in the path."""
    return bytes(ord(c) if c < "\x80" else 0x78 for c in text)


def _path_find_file_name_w(emu, p_path):
    return p_path + 2 * file_name_offset(_shape(_wide(emu, p_path))) if p_path else 0


def _path_strip_path_w(emu, p_path):
    if p_path:
        path = _wide(emu, p_path)
        start = file_name_offset(_shape(path))
        if start:
            emu.write(p_path, emu.read(p_path + 2 * start, 2 * (len(path) - start + 1)))
    return 0


def _path_remove_file_spec_w(emu, p_path):
    left = remove_file_spec(_shape(_wide(emu, p_path))) if p_path else None
    if left is None:
        return 0
    emu.write(p_path + 2 * len(left), b"\0\0")
    return 1


def _path_remove_backslash_w(emu, p_path):
    if not p_path:
        return 0
    path = _shape(_wide(emu, p_path))
    last = max(len(path) - 1, 0)
    if path[last:] == b"\\" and not is_root(path):
        emu.write(p_path + 2 * last, b"\0\0")
    return p_path + 2 * last


def _path_file_exists_w(emu, p_path):
    return int(bool(p_path) and HANDLERS["GetFileAttributesW"][0](emu, p_path) != 0xFFFFFFFF)


def _path_is_network_path_w(emu, p_path):
    """Whether the path is on another computer: a UNC path. The machine has no network drives."""
    return int(bool(p_path) and _is_unc(_shape(_wide(emu, p_path)[:2])))


def _str_chr_w(emu, p_text, ch):
    at = _wide(emu, p_text).find(chr(ch & 0xFFFF)) if p_text else -1
    return p_text + 2 * at if at >= 0 else 0


def _str_cmp_i_w(emu, p_a, p_b):
    return HANDLERS["lstrcmpiW"][0](emu, p_a, p_b)


def _str_dup(size: int):
    """StrDup for characters of `size` bytes: a copy in memory that LocalFree frees."""

    def dup(emu, p_text):
        if not p_text:
            return 0
        data = emu.cstr(p_text) + b"\0" if size == 1 else emu.read(p_text, 2 * (len(_wide(emu, p_text)) + 1))
        copy = HANDLERS["LocalAlloc"][0](emu, 0, len(data))
        emu.write(copy, data)
        return copy

    return dup


def _str_to_int_ex_a(emu, p_text, flags, p_value):
    """A number after any spaces: decimal with a sign or, if the flags have STIF_SUPPORT_HEX (1), 0x and hexadecimal."""
    m = re.match(rb"[ \t\r\n]*(?:([+-]?)0[xX]([0-9A-Fa-f]+)|([+-]?\d+))", emu.cstr(p_text)) if p_text else None
    if m and m.group(2) and flags & 1:
        value = int(m.group(2), 16)
    elif m and m.group(2):
        value = 0  # the 0 before the x
    elif m:
        value = int(m.group(3))
    else:
        return 0
    emu.put_u32(p_value, value & 0xFFFFFFFF)
    return 1


def _wnsprintf_w(emu, argp):
    """wsprintfW into `size` characters: the length written, or -1 if the text was cut short."""
    from .user32 import _format_wide

    p_out, size, p_format = emu.pointers(argp, 3)
    size &= 0xFFFFFFFF
    text = _format_wide(emu, _wide(emu, p_format), argp + 3 * emu.pointer_size)
    if not size:
        return 0xFFFFFFFF
    emu.write(p_out, text[:size - 1].encode("utf-16-le", "surrogatepass") + b"\0\0")
    return len(text) if len(text) < size else 0xFFFFFFFF


FAKE_MODULES["SHLWAPI.DLL"] = {
    "PathAddBackslashA": (_path_add_backslash, 1),
    "PathAppendA": (_path_append, 2),
    "PathStripPathA": (_path_strip_path, 1),
    "PathFindFileNameA": (_path_find_file_name, 1),
    "PathRemoveFileSpecA": (_path_remove_file_spec, 1),
    "PathRemoveBackslashA": (_path_remove_backslash, 1),
    "PathFileExistsA": (_path_file_exists, 1),
    "PathIsUNCA": (_path_is_unc, 1),
    "PathIsURLA": (_path_is_url, 1),
    "SHRegGetUSValueA": (_reg_get_us_value, 8),
    "StrCpyW": (_str_cpy_w, 2),
    "PathFindFileNameW": (_path_find_file_name_w, 1),
    "PathStripPathW": (_path_strip_path_w, 1),
    "PathRemoveBlanksW": (_path_remove_blanks_w, 1),
    "PathRemoveFileSpecW": (_path_remove_file_spec_w, 1),
    "PathRemoveBackslashW": (_path_remove_backslash_w, 1),
    "PathFileExistsW": (_path_file_exists_w, 1),
    "PathIsNetworkPathW": (_path_is_network_path_w, 1),
    "StrChrW": (_str_chr_w, 2),
    "StrCmpIW": (_str_cmp_i_w, 2),
    "StrDupA": (_str_dup(1), 1),
    "StrDupW": (_str_dup(2), 1),
    "StrToIntExA": (_str_to_int_ex_a, 3),
    "wnsprintfW": (_wnsprintf_w, None),
}
FAKE_MODULE_INSTALLED_WITH["SHLWAPI.DLL"] = INTERNET_EXPLORER_4
for _name, _entry in FAKE_MODULES["SHLWAPI.DLL"].items():
    HANDLERS.setdefault(_name, _entry)  # for a program that imports from it (Office 2000's MSDETECT.DLL)


def install_internet_explorer(emu, version: str) -> None:
    """Internet Explorer 4.0 or later as its setup leaves the machine for programs that check for it: SHLWAPI.DLL
    there to load, and its version (as "4.72.3110.8") in HKEY_LOCAL_MACHINE\\Software\\Microsoft\\Internet Explorer's
    Version value, where Microsoft's "How to determine which version of Internet Explorer is installed" (KB 164539)
    says to read it. Internet Explorer itself (its browser and HTML control) isn't installed."""
    from . import registry
    from .winapi import install_component

    install_component(emu, INTERNET_EXPLORER_4)
    registry.import_registration(emu, "REGEDIT4\n[HKEY_LOCAL_MACHINE\\Software\\Microsoft\\Internet Explorer]\n"
                                      f"\"Version\"=\"{version}\"\n")
