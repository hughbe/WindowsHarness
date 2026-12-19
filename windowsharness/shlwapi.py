"""SHLWAPI.DLL, the shell's light-weight utility library, which Internet Explorer 4.0 installs (and Windows 98 and
Windows 2000 have). Outlook 98, which needs Internet Explorer 4.01, loads it on first use (a delay-load import) for
its path functions.

It is a fake module that LoadLibrary finds only on a machine where Internet Explorer 4.0 is installed
(winapi.FAKE_MODULE_INSTALLED_WITH, winapi.install_component), as Windows NT 4.0 doesn't have it. What each function
does and returns follows Wine's (dlls/kernelbase/path.c and string.c, where SHLWAPI's own forwards to them).

PathAddBackslashA, PathAppendA and PathStripPathA work on ANSI paths, stepping over a double-byte character's trail
byte as CharNextA does; StrCpyW copies a Unicode string."""

from __future__ import annotations

from typing import Optional

from .winapi import FAKE_MODULE_INSTALLED_WITH, FAKE_MODULES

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


FAKE_MODULES["SHLWAPI.DLL"] = {
    "PathAddBackslashA": (_path_add_backslash, 1),
    "PathAppendA": (_path_append, 2),
    "PathStripPathA": (_path_strip_path, 1),
    "StrCpyW": (_str_cpy_w, 2),
}
FAKE_MODULE_INSTALLED_WITH["SHLWAPI.DLL"] = INTERNET_EXPLORER_4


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
