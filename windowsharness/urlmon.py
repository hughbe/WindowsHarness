"""Two of Internet Explorer's libraries, for Windows 2000 and later, which come with it: URLMON.DLL's security manager,
which says which security zone an address is in, and the address of its MkParseDisplayNameEx; and WININET.DLL's cookies.
On Windows NT 4.0 and earlier the harness has no Internet Explorer, so neither library loads.

The machine keeps Windows' own zone settings, with no site added to a zone. Its methods, in vtable order, and their
argument counts with `this`, are from the Windows SDK's urlmon.h.
"""

from __future__ import annotations

from urllib.parse import urlsplit

from .kernel import _w
from .standin import INTERFACES, StandIn, iid
from .winapi import FAKE_MODULE_FIRST_IN, FAKE_MODULES

S_OK, E_INVALIDARG = 0, 0x80070057
ERROR_NO_MORE_ITEMS = 259
URLACTION_CREDENTIALS_USE, URLPOLICY_CREDENTIALS_CONDITIONAL_PROMPT = 0x1A00, 0x20000
URLZONE_LOCAL_MACHINE, URLZONE_INTRANET, URLZONE_INTERNET = 0, 1, 3

INTERFACES.update({
    "IInternetSecurityManager": (iid("{79EAC9EE-BAF9-11CE-8C82-00AA004BA90B}"), "IUnknown", [
        ("SetSecuritySite", 2), ("GetSecuritySite", 2), ("MapUrlToZone", 4), ("GetSecurityId", 5),
        ("ProcessUrlAction", 9), ("QueryCustomPolicy", 8), ("SetZoneMapping", 4), ("GetZoneMappings", 4)]),
})


class SecurityManager(StandIn):
    interface = "IInternetSecurityManager"

    def MapUrlToZone(self, emu, p_url, p_zone, flags):
        """A file on this machine, given as a file: address or as a path, is in the local machine zone. A web address is in
        the intranet zone when its host has no dot in it, and in the Internet zone otherwise."""
        url = _w(emu, p_url)
        if not url or not p_zone:
            return E_INVALIDARG
        parts = urlsplit(url)
        if parts.scheme.lower() == "file" and not parts.netloc or url[1:3] == ":\\" and url[0].isalpha():
            zone = URLZONE_LOCAL_MACHINE
        elif parts.scheme.lower() in ("http", "https") and parts.hostname:
            zone = URLZONE_INTERNET if "." in parts.hostname else URLZONE_INTRANET
        else:
            raise NotImplementedError(f"MapUrlToZone of {url!r}")
        emu.events.append(("MapUrlToZone", url, zone))
        emu.put_u32(p_zone, zone)
        return S_OK

    def ProcessUrlAction(self, emu, p_url, action, p_policy, size, p_context, context_size, flags, reserved):
        """What a zone's settings say of an action. Only one action is modelled, with each zone's default: signing in
        without asking is allowed on this machine and in the intranet zone, and elsewhere only as the zone decides
        ("Automatic logon only in Intranet zone")."""
        if action != URLACTION_CREDENTIALS_USE:
            raise NotImplementedError(f"ProcessUrlAction 0x{action:X} of {_w(emu, p_url)!r}")
        p_zone = emu.alloc(4)
        result = self.MapUrlToZone(emu, p_url, p_zone, flags)
        if result:
            return result
        policy = URLPOLICY_CREDENTIALS_CONDITIONAL_PROMPT if emu.u32(p_zone) == URLZONE_INTERNET else 0
        if size >= 4:
            emu.put_u32(p_policy, policy)
        return S_OK  # the policy's low bits say URLPOLICY_ALLOW


def CoInternetCreateSecurityManager(emu, provider, p_out, reserved):
    emu.put_ptr(p_out, SecurityManager(emu).address)
    return S_OK


def MkParseDisplayNameEx(emu, bind_context, p_name, p_eaten, p_moniker):
    """OLE32.DLL's MkParseDisplayName, for web addresses too. Office 2021's MSO.DLL writes a jump over it as it
    starts, and stops the program if it isn't there. Nothing has called it."""
    raise NotImplementedError(f"MkParseDisplayNameEx of {_w(emu, p_name)!r}")


FAKE_MODULES["URLMON.DLL"] = {"CoInternetCreateSecurityManager": (CoInternetCreateSecurityManager, 3),
                              "MkParseDisplayNameEx": (MkParseDisplayNameEx, 4)}
FAKE_MODULE_FIRST_IN["URLMON.DLL"] = (5, 0)


def InternetGetCookieExW(emu, url, name, p_data, p_size, flags, reserved):
    """The user has no cookies."""
    emu.last_error = ERROR_NO_MORE_ITEMS
    return 0


FAKE_MODULES.setdefault("WININET.DLL", {}).update({"InternetGetCookieExW": (InternetGetCookieExW, 6)})
FAKE_MODULE_FIRST_IN["WININET.DLL"] = (5, 0)
