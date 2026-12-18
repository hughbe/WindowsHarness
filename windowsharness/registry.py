"""The Windows registry (ADVAPI32's Reg… calls), kept in Python.

emu.state["registry"] holds it as {(root key, path): {value name: (type, data)}}: the root is one of the
predefined handles (HKEY_CURRENT_USER = 0x80000001, HKEY_LOCAL_MACHINE = 0x80000002, …), the path is the key's
path under it with backslashes, and the data is the value's bytes as the A calls see them (strings in code page
1252, NUL included). Paths and value names are compared ignoring case, as Windows compares them. A key exists if it
is in the table or is an ancestor of one that is. A run fills the table to give a program the registry it expects,
and reads it afterwards to see what the program wrote.

The W calls see the same keys, with names and string data converted to and from UTF-16.
"""

from __future__ import annotations

import struct
import types
from typing import Dict, Optional, Tuple

from .winapi import HANDLERS, api, const

ERROR_SUCCESS, ERROR_FILE_NOT_FOUND, ERROR_INVALID_HANDLE = 0, 2, 6
ERROR_MORE_DATA, ERROR_NO_MORE_ITEMS, ERROR_INVALID_PARAMETER, ERROR_ACCESS_DENIED = 234, 259, 87, 5
REG_NONE, REG_SZ, REG_EXPAND_SZ, REG_BINARY, REG_DWORD, REG_MULTI_SZ = 0, 1, 2, 3, 4, 7
REG_CREATED_NEW_KEY, REG_OPENED_EXISTING_KEY = 1, 2
ROOTS = {0x80000000: "HKEY_CLASSES_ROOT", 0x80000001: "HKEY_CURRENT_USER", 0x80000002: "HKEY_LOCAL_MACHINE",
         0x80000003: "HKEY_USERS", 0x80000005: "HKEY_CURRENT_CONFIG"}
HANDLE_BASE = 0x80002000

Key = Tuple[int, str]


class Table(dict):
    """The registry's keys and values, as a dict, with an index kept up to date as keys come and go: each key by its
    lower-cased path (its stored spelling), and how many stored keys lie under each lower-cased ancestor path, so
    that a key is found ignoring case without looking through them all."""

    def __init__(self, *args, **kwargs):
        super().__init__()
        self._spelling: Dict[Key, Key] = {}
        self._under: Dict[Key, int] = {}
        self.update(*args, **kwargs)

    def __reduce__(self):  # a copy or a pickle is made again from the items, which makes the index again
        return Table, (dict(self),)

    @staticmethod
    def _ancestors(key: Key):
        root, low = key[0], key[1].lower()
        yield root, ""
        at = low.find("\\")
        while at >= 0:
            yield root, low[:at]
            at = low.find("\\", at + 1)

    def _added(self, key: Key) -> None:
        self._spelling[(key[0], key[1].lower())] = key
        for ancestor in self._ancestors(key):
            self._under[ancestor] = self._under.get(ancestor, 0) + 1

    def _removed(self, key: Key) -> None:
        low = (key[0], key[1].lower())
        if self._spelling.get(low) == key:
            del self._spelling[low]
            other = next((k for k in self if k != key and (k[0], k[1].lower()) == low), None)
            if other is not None:  # two spellings of one key, as a program writing the table directly may leave
                self._spelling[low] = other
        for ancestor in self._ancestors(key):
            left = self._under[ancestor] - 1
            if left:
                self._under[ancestor] = left
            else:
                del self._under[ancestor]

    def __setitem__(self, key, value) -> None:
        if not dict.__contains__(self, key):
            self._added(key)
        dict.__setitem__(self, key, value)

    def __delitem__(self, key) -> None:
        dict.__delitem__(self, key)
        self._removed(key)

    def setdefault(self, key, default=None):
        if not dict.__contains__(self, key):
            self[key] = default
        return dict.__getitem__(self, key)

    _MISSING = object()

    def pop(self, key, default=_MISSING):
        if dict.__contains__(self, key):
            value = dict.pop(self, key)
            self._removed(key)
            return value
        if default is Table._MISSING:
            raise KeyError(key)
        return default

    def popitem(self):
        key, value = dict.popitem(self)
        self._removed(key)
        return key, value

    def update(self, *args, **kwargs) -> None:
        for key, value in dict(*args, **kwargs).items():
            self[key] = value

    def clear(self) -> None:
        dict.clear(self)
        self._spelling.clear()
        self._under.clear()

    def find(self, key: Key) -> Optional[Key]:
        """The stored spelling of `key`, `key` itself if it is only an ancestor of stored keys, or None."""
        low = (key[0], key[1].lower())
        found = self._spelling.get(low)
        if found is not None:
            return found
        return key if low in self._under else None


def table(emu) -> Table:
    found = emu.state.get("registry")
    if type(found) is not Table:  # a plain dict put there by a caller: indexed from now on
        found = emu.state["registry"] = Table(found or {})
    return found


def _handles(emu) -> Dict[int, Key]:
    return emu.state.setdefault("registry_handles", {})


def _norm(path: str) -> str:
    return "\\".join(p for p in path.replace("/", "\\").split("\\") if p)


def _find(emu, key: Key) -> Optional[Key]:
    """The stored spelling of a key, or None. An ancestor of a stored key is found as itself."""
    return table(emu).find(key)


def _resolve(emu, handle: int, sub: str) -> Optional[Key]:
    if handle in ROOTS:
        base: Key = (handle, "")
    else:
        base = _handles(emu).get(handle)
        if base is None:
            return None
    sub = _norm(sub)
    return (base[0], base[1] + "\\" + sub if base[1] and sub else base[1] or sub)


def _values(emu, key: Key) -> Dict[str, Tuple[int, bytes]]:
    found = _find(emu, key)
    return table(emu).get(found, {}) if found else {}


def _value(values: Dict[str, Tuple[int, bytes]], name: str):
    low = name.lower()
    return next(((n, v) for n, v in values.items() if n.lower() == low), (None, None))


def _subkeys(emu, key: Key):
    root, path = key
    low = path.lower()
    names = []
    for k in table(emu):
        if k[0] != root:
            continue
        rest = k[1] if not path else k[1][len(path) + 1:] if k[1].lower().startswith(low + "\\") else None
        if rest:
            first = rest.split("\\", 1)[0]
            if first.lower() not in (n.lower() for n in names):
                names.append(first)
    return names


def _new_handle(emu, key: Key) -> int:
    handles = _handles(emu)
    handle = HANDLE_BASE + 4 * (emu.state.get("registry_next", 0) + 1)
    emu.state["registry_next"] = emu.state.get("registry_next", 0) + 1
    handles[handle] = key
    return handle


def _text(emu, p: int, wide: bool) -> str:
    if not p:
        return ""
    if wide:
        out = bytearray()
        while True:
            ch = emu.read(p + len(out), 2)
            if ch == b"\0\0":
                return out.decode("utf-16-le", "replace")
            out += ch
    return emu.cstr(p).decode("cp1252", "replace")


def _string_type(kind: int) -> bool:
    return kind in (REG_SZ, REG_EXPAND_SZ, REG_MULTI_SZ)


def _to_wide(kind: int, data: bytes) -> bytes:
    return data.decode("cp1252", "replace").encode("utf-16-le") if _string_type(kind) else data


def _from_wide(kind: int, data: bytes) -> bytes:
    if not _string_type(kind):
        return data
    return data[:len(data) & ~1].decode("utf-16-le", "replace").encode("cp1252", "replace")


# ----- opening and creating -----------------------------------------------------------------------------------------


def log(emu, *entry) -> None:
    """What the program asked the registry, in order (emu.state["registry_log"]), for a run to look at."""
    emu.state.setdefault("registry_log", []).append(entry)


def open_key(emu, handle, p_sub, p_out, wide=False):
    key = _resolve(emu, handle, _text(emu, p_sub, wide))
    if key is None:
        return ERROR_INVALID_HANDLE
    found = _find(emu, key)
    log(emu, "open", key, found is not None)
    if found is None:
        return ERROR_FILE_NOT_FOUND
    emu.put_u32(p_out, _new_handle(emu, found))
    return ERROR_SUCCESS


def create_key(emu, handle, p_sub, p_out, p_disposition=0, wide=False):
    key = _resolve(emu, handle, _text(emu, p_sub, wide))
    if key is None:
        return ERROR_INVALID_HANDLE
    found = _find(emu, key)
    if found is None:
        table(emu)[key] = {}
        found = key
        disposition = REG_CREATED_NEW_KEY
    else:
        table(emu).setdefault(found, {})
        disposition = REG_OPENED_EXISTING_KEY
    emu.put_u32(p_out, _new_handle(emu, found))
    if p_disposition:
        emu.put_u32(p_disposition, disposition)
    return ERROR_SUCCESS


for _w in (False, True):
    _s = "W" if _w else "A"
    HANDLERS["RegOpenKey" + _s] = ((lambda w: lambda emu, h, s, p: open_key(emu, h, s, p, w))(_w), 3)
    HANDLERS["RegOpenKeyEx" + _s] = ((lambda w: lambda emu, h, s, o, a, p: open_key(emu, h, s, p, w))(_w), 5)
    HANDLERS["RegCreateKey" + _s] = ((lambda w: lambda emu, h, s, p: create_key(emu, h, s, p, 0, w))(_w), 3)
    HANDLERS["RegCreateKeyEx" + _s] = (
        (lambda w: lambda emu, h, s, r, c, o, a, sec, p, d: create_key(emu, h, s, p, d, w))(_w), 9)


@api("RegCloseKey", 1)
def RegCloseKey(emu, handle):
    if handle in ROOTS:
        return ERROR_SUCCESS
    return ERROR_SUCCESS if _handles(emu).pop(handle, None) is not None else ERROR_INVALID_HANDLE


const("RegFlushKey", 1, ERROR_SUCCESS)


def delete_key(emu, handle, p_sub, wide=False):
    """Deletes a key that has no subkeys, as Windows NT does."""
    key = _resolve(emu, handle, _text(emu, p_sub, wide))
    if key is None:
        return ERROR_INVALID_HANDLE
    found = _find(emu, key)
    if found is None:
        return ERROR_FILE_NOT_FOUND
    if _subkeys(emu, found):
        return ERROR_ACCESS_DENIED
    table(emu).pop(found, None)
    return ERROR_SUCCESS


HANDLERS["RegDeleteKeyA"] = ((lambda emu, h, s: delete_key(emu, h, s, False)), 2)
HANDLERS["RegDeleteKeyW"] = ((lambda emu, h, s: delete_key(emu, h, s, True)), 2)


# ----- values -------------------------------------------------------------------------------------------------------


def _give(emu, kind: int, data: bytes, p_type, p_data, p_size, wide: bool) -> int:
    if wide:
        data = _to_wide(kind, data)
    if p_type:
        emu.put_u32(p_type, kind)
    if p_size:
        room = emu.u32(p_size)
        emu.put_u32(p_size, len(data))
        if p_data:
            if len(data) > room:
                return ERROR_MORE_DATA
            emu.write(p_data, data)
    elif p_data:
        return ERROR_INVALID_PARAMETER
    return ERROR_SUCCESS


def query_value(emu, handle, p_name, p_type, p_data, p_size, wide=False):
    key = _resolve(emu, handle, "")
    if key is None:
        return ERROR_INVALID_HANDLE
    if _find(emu, key) is None:
        return ERROR_FILE_NOT_FOUND
    name, found = _value(_values(emu, key), _text(emu, p_name, wide))
    log(emu, "query", key, _text(emu, p_name, wide), found)
    if found is None:
        return ERROR_FILE_NOT_FOUND
    return _give(emu, found[0], found[1], p_type, p_data, p_size, wide)


HANDLERS["RegQueryValueExA"] = ((lambda emu, h, n, r, t, d, s: query_value(emu, h, n, t, d, s, False)), 6)
HANDLERS["RegQueryValueExW"] = ((lambda emu, h, n, r, t, d, s: query_value(emu, h, n, t, d, s, True)), 6)


def query_default(emu, handle, p_sub, p_data, p_size, wide=False):
    """RegQueryValue: the default value of a subkey, which must be a string."""
    key = _resolve(emu, handle, _text(emu, p_sub, wide))
    if key is None:
        return ERROR_INVALID_HANDLE
    if _find(emu, key) is None:
        return ERROR_FILE_NOT_FOUND
    _, found = _value(_values(emu, key), "")
    kind, data = found if found else (REG_SZ, b"\0")
    return _give(emu, kind, data, 0, p_data, p_size, wide)


HANDLERS["RegQueryValueA"] = ((lambda emu, h, s, d, n: query_default(emu, h, s, d, n, False)), 4)
HANDLERS["RegQueryValueW"] = ((lambda emu, h, s, d, n: query_default(emu, h, s, d, n, True)), 4)


def set_value(emu, handle, name: str, kind: int, data: bytes):
    key = _resolve(emu, handle, "")
    if key is None:
        return ERROR_INVALID_HANDLE
    found = _find(emu, key)
    if found is None:
        return ERROR_FILE_NOT_FOUND
    values = table(emu).setdefault(found, {})
    old, _ = _value(values, name)
    if old is not None:
        del values[old]
    values[name] = (kind, data)
    log(emu, "set", found, name, (kind, data))
    return ERROR_SUCCESS


@api("RegSetValueExA", 6)
def RegSetValueExA(emu, handle, p_name, reserved, kind, p_data, size):
    return set_value(emu, handle, _text(emu, p_name, False), kind, emu.read(p_data, size) if size else b"")


@api("RegSetValueExW", 6)
def RegSetValueExW(emu, handle, p_name, reserved, kind, p_data, size):
    return set_value(emu, handle, _text(emu, p_name, True), kind, _from_wide(kind, emu.read(p_data, size) if size else b""))


def set_default(emu, handle, p_sub, kind, p_data, wide):
    """RegSetValue: creates the subkey if needed and sets its default value to a string."""
    if kind != REG_SZ:
        return ERROR_INVALID_PARAMETER
    sub = emu.alloc(4)
    err = create_key(emu, handle, p_sub, sub, 0, wide) if p_sub else ERROR_SUCCESS
    if err:
        return err
    target = emu.u32(sub) if p_sub else handle
    text = _text(emu, p_data, wide)
    err = set_value(emu, target, "", REG_SZ, text.encode("cp1252", "replace") + b"\0")
    if p_sub:
        RegCloseKey(emu, target)
    return err


HANDLERS["RegSetValueA"] = ((lambda emu, h, s, k, d, n: set_default(emu, h, s, k, d, False)), 5)
HANDLERS["RegSetValueW"] = ((lambda emu, h, s, k, d, n: set_default(emu, h, s, k, d, True)), 5)


def delete_value(emu, handle, p_name, wide):
    key = _resolve(emu, handle, "")
    if key is None:
        return ERROR_INVALID_HANDLE
    found = _find(emu, key)
    values = table(emu).get(found, {}) if found else {}
    name, value = _value(values, _text(emu, p_name, wide))
    if value is None:
        return ERROR_FILE_NOT_FOUND
    del values[name]
    return ERROR_SUCCESS


HANDLERS["RegDeleteValueA"] = ((lambda emu, h, n: delete_value(emu, h, n, False)), 2)
HANDLERS["RegDeleteValueW"] = ((lambda emu, h, n: delete_value(emu, h, n, True)), 2)


# ----- enumerating --------------------------------------------------------------------------------------------------


def _put_name(emu, name: str, p_buf, room_chars: int, wide: bool):
    data = name.encode("utf-16-le") + b"\0\0" if wide else name.encode("cp1252", "replace") + b"\0"
    if len(name) + 1 > room_chars:
        return ERROR_MORE_DATA
    emu.write(p_buf, data)
    return ERROR_SUCCESS


def enum_key(emu, handle, index, p_name, p_name_size, p_class, p_class_size, p_time, wide, sized):
    key = _resolve(emu, handle, "")
    if key is None:
        return ERROR_INVALID_HANDLE
    names = _subkeys(emu, key)
    if index >= len(names):
        return ERROR_NO_MORE_ITEMS
    room = emu.u32(p_name_size) if sized else p_name_size
    err = _put_name(emu, names[index], p_name, room, wide)
    if err:
        return err
    if sized:
        emu.put_u32(p_name_size, len(names[index]))
    if p_class_size:
        emu.put_u32(p_class_size, 0)
    if p_time:
        emu.write(p_time, bytes(8))
    return ERROR_SUCCESS


HANDLERS["RegEnumKeyA"] = ((lambda emu, h, i, n, s: enum_key(emu, h, i, n, s, 0, 0, 0, False, False)), 4)
HANDLERS["RegEnumKeyW"] = ((lambda emu, h, i, n, s: enum_key(emu, h, i, n, s, 0, 0, 0, True, False)), 4)
HANDLERS["RegEnumKeyExA"] = ((lambda emu, h, i, n, s, r, c, cs, t: enum_key(emu, h, i, n, s, c, cs, t, False, True)), 8)
HANDLERS["RegEnumKeyExW"] = ((lambda emu, h, i, n, s, r, c, cs, t: enum_key(emu, h, i, n, s, c, cs, t, True, True)), 8)


def enum_value(emu, handle, index, p_name, p_name_size, p_type, p_data, p_data_size, wide):
    key = _resolve(emu, handle, "")
    if key is None:
        return ERROR_INVALID_HANDLE
    items = list(_values(emu, key).items())
    if index >= len(items):
        return ERROR_NO_MORE_ITEMS
    name, (kind, data) = items[index]
    err = _put_name(emu, name, p_name, emu.u32(p_name_size), wide)
    if err:
        return err
    emu.put_u32(p_name_size, len(name))
    return _give(emu, kind, data, p_type, p_data, p_data_size, wide)


HANDLERS["RegEnumValueA"] = ((lambda emu, h, i, n, ns, r, t, d, ds: enum_value(emu, h, i, n, ns, t, d, ds, False)), 8)
HANDLERS["RegEnumValueW"] = ((lambda emu, h, i, n, ns, r, t, d, ds: enum_value(emu, h, i, n, ns, t, d, ds, True)), 8)


def query_info(emu, handle, p_class, p_class_size, p_subkeys, p_max_subkey, p_max_class, p_values, p_max_name,
               p_max_value, p_security, p_time, wide):
    key = _resolve(emu, handle, "")
    if key is None:
        return ERROR_INVALID_HANDLE
    if _find(emu, key) is None:
        return ERROR_FILE_NOT_FOUND
    subkeys = _subkeys(emu, key)
    values = _values(emu, key)
    width = 2 if wide else 1
    for p, v in ((p_subkeys, len(subkeys)), (p_max_subkey, max((len(n) for n in subkeys), default=0)),
                 (p_max_class, 0), (p_values, len(values)), (p_max_name, max((len(n) for n in values), default=0)),
                 (p_max_value, max((len(_to_wide(k, d)) if wide else len(d) for k, d in values.values()), default=0)),
                 (p_security, 0)):
        if p:
            emu.put_u32(p, v)
    if p_class_size:
        if p_class and emu.u32(p_class_size):
            emu.write(p_class, bytes(width))
        emu.put_u32(p_class_size, 0)
    if p_time:
        emu.write(p_time, bytes(8))
    return ERROR_SUCCESS


HANDLERS["RegQueryInfoKeyA"] = ((lambda emu, *a: query_info(emu, *a[:1], *a[1:3], *a[4:], False)), 12)
HANDLERS["RegQueryInfoKeyW"] = ((lambda emu, *a: query_info(emu, *a[:1], *a[1:3], *a[4:], True)), 12)


@api("RegNotifyChangeKeyValue", 5)
def RegNotifyChangeKeyValue(emu, handle, subtree, flags, event, asynchronous):
    """Nothing else changes the registry while the program runs, so the event is never signalled."""
    return ERROR_SUCCESS if _resolve(emu, handle, "") is not None else ERROR_INVALID_HANDLE


# ----- registration files -------------------------------------------------------------------------------------------

# Keys every Windows installation has before any program is set up: OLE's class, interface and type library roots,
# and OLE Automation's six proxy classes, which OLEAUT32 serves. Programs that register COM objects open them rather
# than create them; OLEAUT32's own DllRegisterServer opens the six classes' InprocServer32 keys and fails without
# them. [Inferred: the six classes' names and InprocServer32 value, as Windows NT 4.0 registers them.]
WINDOWS_KEYS = r"""REGEDIT4

[HKEY_CLASSES_ROOT\CLSID]
[HKEY_CLASSES_ROOT\Interface]
[HKEY_CLASSES_ROOT\TypeLib]
[HKEY_CLASSES_ROOT\CLSID\{00020420-0000-0000-C000-000000000046}]
@="PSDispatch"
[HKEY_CLASSES_ROOT\CLSID\{00020420-0000-0000-C000-000000000046}\InprocServer32]
@="oleaut32.dll"
[HKEY_CLASSES_ROOT\CLSID\{00020421-0000-0000-C000-000000000046}]
@="PSEnumVARIANT"
[HKEY_CLASSES_ROOT\CLSID\{00020421-0000-0000-C000-000000000046}\InprocServer32]
@="oleaut32.dll"
[HKEY_CLASSES_ROOT\CLSID\{00020422-0000-0000-C000-000000000046}]
@="PSTypeInfo"
[HKEY_CLASSES_ROOT\CLSID\{00020422-0000-0000-C000-000000000046}\InprocServer32]
@="oleaut32.dll"
[HKEY_CLASSES_ROOT\CLSID\{00020423-0000-0000-C000-000000000046}]
@="PSTypeLib"
[HKEY_CLASSES_ROOT\CLSID\{00020423-0000-0000-C000-000000000046}\InprocServer32]
@="oleaut32.dll"
[HKEY_CLASSES_ROOT\CLSID\{00020424-0000-0000-C000-000000000046}]
@="PSOAInterface"
[HKEY_CLASSES_ROOT\CLSID\{00020424-0000-0000-C000-000000000046}\InprocServer32]
@="oleaut32.dll"
[HKEY_CLASSES_ROOT\CLSID\{00020425-0000-0000-C000-000000000046}]
@="PSTypeComp"
[HKEY_CLASSES_ROOT\CLSID\{00020425-0000-0000-C000-000000000046}\InprocServer32]
@="oleaut32.dll"
[HKEY_LOCAL_MACHINE\SOFTWARE\Microsoft\Windows\CurrentVersion]
"ProgramFilesDir"="C:\\Program Files"
"CommonFilesDir"="C:\\Program Files\\Common Files"
"""


def install_windows_keys(emu) -> None:
    """WINDOWS_KEYS, as Windows has them, and its time zones (winapi.install_time_zones)."""
    from .winapi import install_time_zones

    import_registration(emu, WINDOWS_KEYS)
    install_time_zones(emu)

_ROOT_NAMES = {name: root for root, name in ROOTS.items()}


def import_registration(emu, text: str, substitutions: Optional[Dict[str, str]] = None) -> None:
    """Apply a REGEDIT4 file, or an Office registration file (.srg) in the same form, to the registry, as Setup does.
    A value is a string ("text"), a DWORD (dword:… or "dword:0x…"), binary (hex:…), or an .srg typed string
    ("REG_SZ:…", "REG_EXPAND_SZ:…", "REG_MULTI_SZ:…"); `substitutions` replaces placeholders such as
    "<product path>" in the text first."""
    import re

    for k, v in (substitutions or {}).items():
        text = text.replace(k, v.replace("\\", "\\\\"))
    key: Optional[Key] = None
    for raw in text.splitlines():
        line = raw.strip()
        if not line or line.startswith(";") or line.upper().startswith("REGEDIT"):
            continue
        if line.startswith("[") and line.endswith("]"):
            name = line[1:-1]
            delete = name.startswith("-")
            root_name, _, path = name.lstrip("-").partition("\\")
            root = _ROOT_NAMES.get(root_name.upper())
            if root is None:
                key = None
                continue
            key = (root, _norm(path))
            if delete:
                for k in [k for k in table(emu) if k[0] == root and (k[1].lower() == key[1].lower()
                                                                      or k[1].lower().startswith(key[1].lower() + "\\"))]:
                    del table(emu)[k]
                key = None
                continue
            found = _find(emu, key)
            if found is None or found not in table(emu):
                table(emu)[found or key] = {}
            key = found or key
            continue
        if key is None:
            continue
        m = re.match(r'^(@|"((?:[^"\\]|\\.)*)")\s*=\s*(.*)$', line)
        if not m:
            continue
        name = "" if m.group(1) == "@" else m.group(2).replace('\\"', '"').replace("\\\\", "\\")
        value = m.group(3).strip()
        if value.startswith('"'):
            inner = re.match(r'^"((?:[^"\\]|\\.)*)"', value)
            s = (inner.group(1) if inner else value.strip('"')).replace('\\"', '"').replace("\\\\", "\\")
            typed = re.match(r"^(REG_SZ|REG_EXPAND_SZ|REG_MULTI_SZ|dword):(.*)$", s, re.S)
            if typed and typed.group(1) == "dword":
                kind, data = REG_DWORD, struct.pack("<I", int(typed.group(2), 0) & 0xFFFFFFFF)
            elif typed:
                kind = {"REG_SZ": REG_SZ, "REG_EXPAND_SZ": REG_EXPAND_SZ, "REG_MULTI_SZ": REG_MULTI_SZ}[typed.group(1)]
                body = typed.group(2)
                data = (body.replace("\\0", "\0") + "\0\0" if kind == REG_MULTI_SZ else body + "\0").encode("cp1252", "replace")
            else:
                kind, data = REG_SZ, (s + "\0").encode("cp1252", "replace")
        elif value.lower().startswith("dword:"):
            kind, data = REG_DWORD, struct.pack("<I", int(value[6:], 16))
        elif value.lower().startswith("hex"):
            m2 = re.match(r"hex(?:\((\d+)\))?:(.*)", value, re.I)
            kind = int(m2.group(1), 16) if m2.group(1) else REG_BINARY
            data = bytes(int(b, 16) for b in m2.group(2).replace("\\", "").split(",") if b.strip())
        elif value == "-":
            values = table(emu).setdefault(key, {})
            old, _ = _value(values, name)
            if old is not None:
                del values[old]
            continue
        else:
            continue
        values = table(emu).setdefault(key, {})
        old, _ = _value(values, name)
        if old is not None:
            del values[old]
        values[name] = (kind, data)


# ----- SelfReg.dll: Office's registration of its .srg files ------------------------------------------------------
# Office 97 ships SelfReg.dll, which Office programs load when they find themselves unregistered (MSO97's
# MsoFRegistryAdd/MsoFRegistryDelete). It is not one of the program's own files, so it is not run: this stands in.
# RegistryAdd(file, extra) and RegistryDelete(file, extra) take wide paths and give a Win32 error (0 for success);
# HrSetupRegistryAdd(file, extra, app name) takes ANSI paths. The file's placeholders are filled in as SelfReg fills
# them: <product path> is the folder holding the file, <product path short> that folder's short name, <app name>
# the running program's file name (or the third argument), <windows dir> and <system dir> Windows' folders.
# A placeholder SelfReg does not know (Outlook's <BuildFlavor>) stays as it is [Inferred].


def _srg_substitutions(emu, path: str, app: Optional[str]) -> Dict[str, str]:
    from . import filesystem

    folder = filesystem.parent(path)
    if app is None:
        module = getattr(emu, "module_path", b"")
        module = module.decode("cp1252") if isinstance(module, bytes) else module
        app = module.replace("/", "\\").rsplit("\\", 1)[-1]
    return {"<product path>": folder, "<product path short>": folder, "<app name>": app,
            "<windows dir>": filesystem.windows_directory(emu), "<system dir>": filesystem.system_directory(emu)}


def _srg_text(emu, path: str) -> Optional[str]:
    from . import filesystem

    data = emu.files.get(filesystem.full_path(emu, path))
    return None if data is None else bytes(data).decode("cp1252", "replace")


def registry_add(emu, path: str, app: Optional[str] = None) -> int:
    from . import filesystem

    text = _srg_text(emu, path)
    log(emu, "RegistryAdd", path)
    if text is None:
        return ERROR_FILE_NOT_FOUND
    import_registration(emu, text, _srg_substitutions(emu, filesystem.full_path(emu, path), app))
    return ERROR_SUCCESS


def registry_delete(emu, path: str) -> int:
    """Remove what the file added: each value it names, then each of its keys left with no values or subkeys."""
    from . import filesystem

    text = _srg_text(emu, path)
    log(emu, "RegistryDelete", path)
    if text is None:
        return ERROR_FILE_NOT_FOUND
    scratch = types.SimpleNamespace(state={})  # the file's keys and values, read into a registry of their own
    import_registration(scratch, text, _srg_substitutions(emu, filesystem.full_path(emu, path), None))
    for key, values in table(scratch).items():
        found = _find(emu, key)
        if found is None or found not in table(emu):
            continue
        mine = table(emu)[found]
        for name in values:
            old, _ = _value(mine, name)
            if old is not None:
                del mine[old]
    for key in sorted(table(scratch), key=lambda k: -len(k[1])):
        found = _find(emu, key)
        if found in table(emu) and not table(emu)[found] and not list(_subkeys(emu, found)):
            del table(emu)[found]
    return ERROR_SUCCESS


def _wide_arg(emu, p) -> str:
    return _text(emu, p, True) if p else ""


def _selfreg_add(emu, p_file, p_extra):
    return registry_add(emu, _wide_arg(emu, p_file))


def _selfreg_delete(emu, p_file, p_extra):
    return registry_delete(emu, _wide_arg(emu, p_file))


def _selfreg_setup_add(emu, p_file, p_extra, p_app):
    app = emu.cstr(p_app).decode("cp1252") if p_app else None
    return registry_add(emu, emu.cstr(p_file).decode("cp1252") if p_file else "", app)


from .winapi import FAKE_MODULES  # noqa: E402

FAKE_MODULES["SELFREG.DLL"] = {"HrSetupRegistryAdd": (_selfreg_setup_add, 3), 5: (_selfreg_setup_add, 3),
                               "RegistryAdd": (_selfreg_add, 2), 3: (_selfreg_add, 2),
                               "RegistryDelete": (_selfreg_delete, 2), 4: (_selfreg_delete, 2)}
