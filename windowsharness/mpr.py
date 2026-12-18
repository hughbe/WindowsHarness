"""MPR.DLL, the Multiple Provider Router: Windows 95's password cache, where Windows Messaging's MAPI on Windows 95
keeps the passwords a profile saves (WNetCachePassword, WNetGetCachedPassword, WNetRemoveCachedPassword,
WNetEnumCachedPasswords).

Windows 95 keeps the cache in the user's password list file (a .PWL file, encrypted with the logon password). Here
it is the machine's emu.state["password_cache"], which every process shares (processes.SHARED_STATE): {(type,
resource): password}, each a byte string as the caller gave it. What each call does and returns follows Wine's
dlls/mpr/pwcache.c, which keeps the cache in the registry instead."""

from __future__ import annotations

import struct

from .winapi import api

WN_SUCCESS = 0
WN_CANCEL = 1223  # ERROR_CANCELLED: no password is cached for the resource (Wine's WNetGetCachedPassword)
WN_ACCESS_DENIED = 5


def _cache(emu) -> dict:
    return emu.state.setdefault("password_cache", {})


@api("WNetCachePassword", 6)
def WNetCachePassword(emu, resource, resource_size, password, password_size, kind, _reserved):
    """Cache `password` (password_size bytes) for the resource (resource_size bytes) under the type `kind` (its
    low byte), replacing what was cached for them."""
    key = (kind & 0xFF, bytes(emu.read(resource, resource_size & 0xFFFF)))
    _cache(emu)[key] = bytes(emu.read(password, password_size & 0xFFFF)) if password_size & 0xFFFF else b""
    emu.events.append(("WNetCachePassword", key))
    return WN_SUCCESS


@api("WNetGetCachedPassword", 5)
def WNetGetCachedPassword(emu, resource, resource_size, password, p_size, kind):
    """The password cached for the resource and type: copied to `password`, whose size *p_size gives (zeroed
    first), and *p_size set to its length. WN_CANCEL when none is cached. Wine copies at most the buffer's size and
    gives the password's length, and WN_CANCEL with the length needed when the buffer is too small, as RegQueryValueEx
    gives them to Wine's."""
    size = emu.u16(p_size)
    emu.write(password, bytes(size))
    found = _cache(emu).get((kind & 0xFF, bytes(emu.read(resource, resource_size & 0xFFFF))))
    if found is None:
        return WN_CANCEL
    emu.write(p_size, struct.pack("<H", len(found)))
    if len(found) > size:
        return WN_CANCEL
    emu.write(password, found)
    return WN_SUCCESS


@api("WNetRemoveCachedPassword", 3)
def WNetRemoveCachedPassword(emu, resource, resource_size, kind):
    """Forget the resource's cached password: WN_ACCESS_DENIED when none is cached, as Wine gives."""
    key = (kind & 0xFF, bytes(emu.read(resource, resource_size & 0xFFFF)))
    emu.events.append(("WNetRemoveCachedPassword", key))
    return WN_SUCCESS if _cache(emu).pop(key, None) is not None else WN_ACCESS_DENIED


@api("WNetEnumCachedPasswords", 5)
def WNetEnumCachedPasswords(emu, prefix, prefix_size, kind, callback, param):
    """Call callback(PASSWORD_CACHE_ENTRY *, param) for each cached password of the type whose resource starts with
    the prefix, in the order they were cached. PASSWORD_CACHE_ENTRY is cbEntry, cbResource, cbPassword (WORDs),
    iEntry, nType (BYTEs), then the resource and the password. Wine goes on whatever the callback returns. WN_SUCCESS,
    whether or not any is found."""
    start = bytes(emu.read(prefix, prefix_size & 0xFFFF)) if prefix_size & 0xFFFF else b""
    for index, ((entry_kind, resource), password) in enumerate(list(_cache(emu).items())):
        if entry_kind != kind & 0xFF or not resource.startswith(start):
            continue
        size = 8 + len(resource) + len(password)
        entry = emu.alloc_bytes(struct.pack("<HHHBB", size, len(resource), len(password), index & 0xFF, entry_kind)
                                + resource + password)
        emu.call(callback, entry, param)
    return WN_SUCCESS
