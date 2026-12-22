"""WINHTTP.DLL on a machine with no network. Handles open, take options and close as they do on Windows, and every
request fails as it is sent, because no host's name can be looked up (ERROR_WINHTTP_NAME_NOT_RESOLVED). Nothing is ever
sent from this computer.

WinHttpSendRequest may fail at once or later, through the status callback, even for a session opened with
WINHTTP_FLAG_ASYNC (its documentation). Here it fails at once.
"""

from __future__ import annotations

from .kernel import _w
from .winapi import FAKE_MODULE_FIRST_IN, FAKE_MODULES

ERROR_INVALID_HANDLE, ERROR_INSUFFICIENT_BUFFER = 6, 122
ERROR_WINHTTP_NAME_NOT_RESOLVED, ERROR_WINHTTP_AUTODETECTION_FAILED = 12007, 12180
OPTION_CONTEXT_VALUE = 45
CALLBACK_STATUS_HANDLE_CLOSING = 0x800


def _handles(emu) -> dict:
    return emu.state.setdefault("winhttp", {})


def _new(emu, parent: int = 0, **values) -> int:
    """A new handle. It starts with the status callback and the context of the one it is made from."""
    above = _handles(emu).get(parent, {})
    handle = emu.alloc(4)
    _handles(emu)[handle] = {"parent": parent, "callback": above.get("callback", (0, 0)),
                             "options": {k: v for k, v in above.get("options", {}).items() if k == OPTION_CONTEXT_VALUE},
                             **values}
    return handle


def _find(emu, handle):
    found = _handles(emu).get(handle)
    if found is None:
        emu.last_error = ERROR_INVALID_HANDLE
    return found


def WinHttpOpen(emu, agent, access, proxy, bypass, flags):
    return _new(emu, flags=flags)


def WinHttpConnect(emu, session, server, port, reserved):
    return _new(emu, session, host=_w(emu, server), port=port & 0xFFFF) if _find(emu, session) else 0


def WinHttpOpenRequest(emu, connection, verb, path, version, referrer, types, flags):
    return _new(emu, connection, path=_w(emu, path)) if _find(emu, connection) else 0


def WinHttpCloseHandle(emu, handle):
    found = _find(emu, handle)
    if found is None:
        return 0
    del _handles(emu)[handle]
    callback, notify = found["callback"]
    if callback and notify & CALLBACK_STATUS_HANDLE_CLOSING:
        context = int.from_bytes(found["options"].get(OPTION_CONTEXT_VALUE, b""), "little")
        p_handle = emu.alloc(emu.pointer_size)
        emu.put_ptr(p_handle, handle)
        emu.call(callback, handle, context, CALLBACK_STATUS_HANDLE_CLOSING, p_handle, emu.pointer_size)
    return 1


def WinHttpSetOption(emu, handle, option, p_value, size):
    found = _find(emu, handle)
    if found is None:
        return 0
    found["options"][option] = bytes(emu.read(p_value, size)) if p_value else b""
    return 1


def WinHttpQueryOption(emu, handle, option, p_value, p_size):
    """An option that was set. The others' starting values aren't modelled."""
    found = _find(emu, handle)
    if found is None:
        return 0
    if option not in found["options"]:
        raise NotImplementedError(f"WinHttpQueryOption({option})")
    value, room = found["options"][option], emu.u32(p_size)
    emu.put_u32(p_size, len(value))
    if room < len(value):
        emu.last_error = ERROR_INSUFFICIENT_BUFFER
        return 0
    emu.write(p_value, value)
    return 1


def WinHttpSetStatusCallback(emu, handle, callback, notify, reserved):
    """The callback the handle had."""
    found = _find(emu, handle)
    if found is None:
        return emu.arch.unpack(b"\xff" * emu.pointer_size)[0]  # WINHTTP_INVALID_STATUS_CALLBACK
    before, found["callback"] = found["callback"][0], (callback, notify)
    return before


def _accept(emu, handle, *args):
    return int(_find(emu, handle) is not None)


def WinHttpSendRequest(emu, request, headers, headers_length, optional, optional_length, total, context):
    found = _find(emu, request)
    if found is None:
        return 0
    if context:
        found["options"][OPTION_CONTEXT_VALUE] = emu.arch.pack(context)
    connection = _handles(emu)[found["parent"]]
    emu.events.append(("WinHttpSendRequest", connection["host"], connection["port"], found["path"]))
    emu.last_error = ERROR_WINHTTP_NAME_NOT_RESOLVED
    return 0


def WinHttpGetIEProxyConfigForCurrentUser(emu, p_config):
    """No proxy, no script and no automatic detection."""
    emu.write(p_config, bytes(4 * emu.pointer_size))
    return 1


def WinHttpGetProxyForUrl(emu, session, url, options, p_info):
    emu.last_error = ERROR_WINHTTP_AUTODETECTION_FAILED
    return 0


FAKE_MODULES["WINHTTP.DLL"] = {
    "WinHttpOpen": (WinHttpOpen, 5), "WinHttpConnect": (WinHttpConnect, 4),
    "WinHttpOpenRequest": (WinHttpOpenRequest, 7), "WinHttpCloseHandle": (WinHttpCloseHandle, 1),
    "WinHttpSetOption": (WinHttpSetOption, 4), "WinHttpQueryOption": (WinHttpQueryOption, 4),
    "WinHttpSetStatusCallback": (WinHttpSetStatusCallback, 4), "WinHttpSetTimeouts": (_accept, 5),
    "WinHttpAddRequestHeaders": (_accept, 4), "WinHttpSetCredentials": (_accept, 6),
    "WinHttpSendRequest": (WinHttpSendRequest, 7),
    "WinHttpGetIEProxyConfigForCurrentUser": (WinHttpGetIEProxyConfigForCurrentUser, 1),
    "WinHttpGetProxyForUrl": (WinHttpGetProxyForUrl, 4),
}
FAKE_MODULE_FIRST_IN["WINHTTP.DLL"] = (5, 1)
