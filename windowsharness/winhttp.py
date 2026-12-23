"""WINHTTP.DLL, and WININET.DLL's web requests, on a machine with no network. Handles open, take options and close as they do on Windows, and every
request fails as it is sent, because no host's name can be looked up (ERROR_WINHTTP_NAME_NOT_RESOLVED). Nothing is ever
sent from this computer.

WinHttpSendRequest may fail at once or later, through the status callback, even for a session opened with
WINHTTP_FLAG_ASYNC (its documentation). Here it fails at once.
"""

from __future__ import annotations

import re

from . import network, threads
from .kernel import _w
from .winapi import FAKE_MODULE_FIRST_IN, FAKE_MODULES, HANDLERS, api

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


# ----- WININET.DLL ----------------------------------------------------------------------------------------------
# The same handles. A callback goes with a handle, and is told of the ones made from it that have a context. In a session
# opened with INTERNET_FLAG_ASYNC it's told how a request ended, on another thread, and sending one says ERROR_IO_PENDING.
INTERNET_STATUS_HANDLE_CLOSING, INTERNET_STATUS_REQUEST_COMPLETE = 70, 100
INTERNET_FLAG_ASYNC = 0x10000000
ERROR_IO_PENDING, ERROR_INTERNET_OPERATION_CANCELLED = 997, 12017
# Its size, then a pointer and a length for the scheme, the host, the user, the password, the path and the query, with the
# scheme's number after the first and the port after the second.
URL_COMPONENTS = "IPIIPIHPIPIPIPI"


def InternetGetConnectedState(emu, p_flags, reserved):
    """Not connected."""
    if p_flags:
        emu.put_u32(p_flags, 0)
    return 0


def _text(emu, p_text) -> str:
    return emu.cstr(p_text).decode("cp1252") if p_text else ""


def InternetOpenW(emu, agent, access, proxy, bypass, flags):
    return _new(emu, flags=flags)


def InternetConnectA(emu, session, server, port, user, password, service, flags, context):
    return _new(emu, session, host=_text(emu, server), port=port & 0xFFFF, context=context) if _find(emu, session) else 0


def HttpOpenRequestA(emu, connection, verb, path, version, referrer, types, flags, context):
    return _new(emu, connection, path=_text(emu, path), context=context) if _find(emu, connection) else 0


def InternetCrackUrlA(emu, p_url, length, flags, p_parts):
    """An http or https address in its parts. Each goes where the URL_COMPONENTSA has a buffer for it, or is pointed to in
    the address when the structure has only a length for it. The path has the query with it when the query isn't asked
    for. No other kind of address, and no flag, is modelled."""
    url = emu.read(p_url, length) if length else emu.cstr(p_url)
    match = re.fullmatch(rb"(https?)://(?:([^/?#@:]*)(?::([^/?#@]*))?@)?([^/?#:]*)(?::(\d+))?([^?#]*)(.*)", url, re.I | re.S)
    if match is None or flags:
        raise NotImplementedError(f"InternetCrackUrlA({bytes(url)!r}, {flags})")
    parts = list(emu.unpack(URL_COMPONENTS, p_parts))
    secure = len(match[1]) == 5
    parts[3], parts[6] = 4 if secure else 3, int(match[5] or (443 if secure else 80))  # INTERNET_SCHEME_HTTPS or _HTTP
    for at, group in ((1, 1), (4, 4), (7, 2), (9, 3), (11, 6), (13, 7)):
        start, end = match.span(group)
        if group == 6 and not parts[13] and not parts[14]:
            end = len(url)
        text = bytes(url[start:end]) if start >= 0 else b""
        if parts[at]:
            if parts[at + 1] <= len(text):
                parts[at + 1] = len(text) + 1
                emu.put(URL_COMPONENTS, p_parts, *parts)
                emu.last_error = ERROR_INSUFFICIENT_BUFFER
                return 0
            emu.write(parts[at], text + b"\0")
        elif parts[at + 1]:
            parts[at] = p_url + start if start >= 0 else 0
        else:
            continue
        parts[at + 1] = len(text)
    emu.put(URL_COMPONENTS, p_parts, *parts)
    return 1


def InternetSetStatusCallbackW(emu, handle, callback):
    """The callback the handle had."""
    return WinHttpSetStatusCallback(emu, handle, callback, 0, 0)


def HttpSendRequestW(emu, request, headers, headers_length, optional, optional_length):
    found = _find(emu, request)
    if found is None:
        return 0
    connection = _handles(emu)[found["parent"]]
    emu.events.append(("HttpSendRequest", connection["host"], connection["port"], found["path"]))
    if _handles(emu)[connection["parent"]]["flags"] & INTERNET_FLAG_ASYNC and found["callback"][0] and found["context"]:
        done = emu.alloc(8)
        emu.state.setdefault("wininet_sent", {})[done] = (request, found["callback"][0], found["context"])
        threads.create(emu, emu.add_stub("WININET.DLL", "RequestComplete", *HANDLERS["RequestComplete"]), done, 0)
        emu.last_error = ERROR_IO_PENDING
        return 0
    emu.last_error = ERROR_WINHTTP_NAME_NOT_RESOLVED  # ERROR_INTERNET_NAME_NOT_RESOLVED has the same number
    return 0


@api("RequestComplete", 1)
def _request_complete(emu, done):
    """The thread that tells a request's callback how the request ended: no name can be looked up, or its handle has
    been closed."""
    request, callback, context = emu.state["wininet_sent"].pop(done)
    error = ERROR_WINHTTP_NAME_NOT_RESOLVED if request in _handles(emu) else ERROR_INTERNET_OPERATION_CANCELLED
    result = emu.alloc(16)
    size = emu.put("PI", result, 0, error)  # an INTERNET_ASYNC_RESULT
    emu.call(callback, request, context, INTERNET_STATUS_REQUEST_COMPLETE, result, size)
    return 0


def InternetCloseHandle(emu, handle):
    found = _find(emu, handle)
    if found is None:
        return 0
    del _handles(emu)[handle]
    if found["callback"][0] and found.get("context"):
        p_handle = emu.alloc(emu.pointer_size)
        emu.put_ptr(p_handle, handle)
        emu.call(found["callback"][0], handle, found["context"], INTERNET_STATUS_HANDLE_CLOSING, p_handle,
                 emu.pointer_size)
    return 1


FAKE_MODULES.setdefault("WININET.DLL", {}).update({
    "InternetGetConnectedState": (InternetGetConnectedState, 2), "InternetOpenW": (InternetOpenW, 5),
    "InternetOpenA": (InternetOpenW, 5), "InternetSetOptionW": (WinHttpSetOption, 4),
    "HttpSendRequestA": (HttpSendRequestW, 5),
    "InternetConnectA": (InternetConnectA, 8), "HttpOpenRequestA": (HttpOpenRequestA, 8),
    "InternetSetStatusCallbackW": (InternetSetStatusCallbackW, 2), "HttpAddRequestHeadersA": (_accept, 4),
    "HttpSendRequestW": (HttpSendRequestW, 5), "InternetCloseHandle": (InternetCloseHandle, 1), "InternetCrackUrlA": (InternetCrackUrlA, 4),
})
# IPHLPAPI.DLL's one function that is modelled. Office 365's telemetry loads the DLL when it needs it.
FAKE_MODULES["IPHLPAPI.DLL"] = {"GetAdaptersInfo": (network.GetAdaptersInfo, 2)}
FAKE_MODULE_FIRST_IN["IPHLPAPI.DLL"] = (5, 0)
