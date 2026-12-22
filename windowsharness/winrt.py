"""COMBASE.DLL's Windows Runtime functions, which programs import from API sets (api-ms-win-core-winrt-*) on Windows 8
and later: strings, and the factories of the runtime's classes (FACTORIES).

An HSTRING is a pointer to a header with the text's length and address, and NULL is the empty string. Windows documents
only the header's size (HSTRING_HEADER, 24 bytes in a 64-bit program and 20 in a 32-bit one); its fields here are Wine's
(struct hstring_header): flags, length, two that aren't used, and the text's address.
"""

from __future__ import annotations

import struct

from .standin import INTERFACES, StandIn, iid
from .winapi import FAKE_MODULE_FIRST_IN, FAKE_MODULES

E_INVALIDARG, E_POINTER, REGDB_E_CLASSNOTREG = 0x80070057, 0x80004003, 0x80040154

# From the Windows SDK's inspectable.h and windows.security.enterprisedata.h.
INTERFACES.update({
    "IInspectable": (iid("{AF86E2E0-B12D-4C6A-9C5A-D7AA65101E90}"), "IUnknown", [
        ("GetIids", 3), ("GetRuntimeClassName", 2), ("GetTrustLevel", 2)]),
    "IProtectionPolicyManagerStatics2": (iid("{B68F9A8C-39E0-4649-B2E4-070AB8A579B3}"), "IInspectable", [
        ("HasContentBeenRevokedSince", 4), ("CheckAccessForApp", 4), ("RequestAccessForAppAsync", 4),
        ("GetEnforcementLevel", 3), ("IsUserDecryptionAllowed", 3), ("IsProtectionUnderLockRequired", 3),
        ("add_PolicyChanged", 3), ("remove_PolicyChanged", 2), ("get_IsProtectionEnabled", 2)]),
})
_REFERENCE = 1  # the flag of a string whose header and text are the caller's


def text(emu, string: int) -> str:
    """The text of an HSTRING."""
    if not string:
        return ""
    return emu.read(emu.ptr(string + 16), 2 * emu.u32(string + 4)).decode("utf-16-le", "replace")


def _put_header(emu, header: int, flags: int, length: int, address: int) -> None:
    emu.write(header, struct.pack("<IIII", flags, length, 0, 0))
    emu.put_ptr(header + 16, address)


def new_string(emu, value: str) -> int:
    """An HSTRING of its own, as WindowsCreateString makes."""
    data = value.encode("utf-16-le")
    if not data:
        return 0
    string = emu.alloc(24)
    _put_header(emu, string, 0, len(data) // 2, emu.alloc_bytes(data + b"\0\0"))
    emu.state.setdefault("hstrings", {})[string] = 1
    return string


def WindowsCreateString(emu, p_text, length, p_string):
    if not p_string or (length and not p_text):
        return E_INVALIDARG if not p_string else E_POINTER
    emu.put_ptr(p_string, new_string(emu, emu.read(p_text, 2 * length).decode("utf-16-le", "surrogatepass")) if length else 0)
    return 0


def WindowsCreateStringReference(emu, p_text, length, header, p_string):
    """A string in the caller's own header, whose text stays the caller's. The text must end with a NUL."""
    if not p_string or not header:
        return E_INVALIDARG
    if not p_text:
        emu.put_ptr(p_string, 0)
        return E_POINTER if length else 0
    if emu.read(p_text + 2 * length, 2) != b"\0\0":
        return E_INVALIDARG
    _put_header(emu, header, _REFERENCE, length, p_text)
    emu.put_ptr(p_string, header if length else 0)
    return 0


def WindowsDeleteString(emu, string):
    held = emu.state.setdefault("hstrings", {})
    if string and not emu.u32(string) & _REFERENCE:
        held[string] -= 1
        if not held[string]:
            del held[string]
    return 0


def WindowsDuplicateString(emu, string, p_string):
    if not p_string:
        return E_INVALIDARG
    if string and emu.u32(string) & _REFERENCE:
        string = new_string(emu, text(emu, string))
    elif string:
        emu.state["hstrings"][string] += 1
    emu.put_ptr(p_string, string)
    return 0


def WindowsGetStringLen(emu, string):
    return emu.u32(string + 4) if string else 0


def WindowsGetStringRawBuffer(emu, string, p_length):
    """The text's address: for the empty string, that of a NUL."""
    if p_length:
        emu.put_u32(p_length, WindowsGetStringLen(emu, string))
    if string:
        return emu.ptr(string + 16)
    if "empty_hstring" not in emu.state:
        emu.state["empty_hstring"] = emu.alloc_bytes(b"\0\0")
    return emu.state["empty_hstring"]


def WindowsIsStringEmpty(emu, string):
    return int(not WindowsGetStringLen(emu, string))


class ProtectionPolicyManager(StandIn):
    """Windows.Security.EnterpriseData.ProtectionPolicyManager's static methods: Windows Information Protection, on a
    machine that no organisation manages."""

    interface = "IProtectionPolicyManagerStatics2"

    def get_IsProtectionEnabled(self, emu, p_value):
        emu.write(p_value, b"\0")
        return 0


# The classes whose factories are modelled: {name: (its factory, the Windows build it is first in)}.
FACTORIES = {"Windows.Security.EnterpriseData.ProtectionPolicyManager": (ProtectionPolicyManager, 14393)}


def RoGetActivationFactory(emu, name, iid, p_factory):
    """The factory of a class in FACTORIES. Any other class is answered as one that isn't registered, and recorded."""
    from .winapi import windows_version

    emu.events.append(("RoGetActivationFactory", text(emu, name)))
    emu.put_ptr(p_factory, 0)
    factory, build = FACTORIES.get(text(emu, name), (None, 0))
    if factory is None or windows_version(emu)[2] < build:
        return REGDB_E_CLASSNOTREG
    made = factory(emu)
    result = made.QueryInterface(emu, iid, p_factory)
    made.Release(emu)
    return result


def RoActivateInstance(emu, name, p_instance):
    """As RoGetActivationFactory."""
    emu.events.append(("RoActivateInstance", text(emu, name)))
    emu.put_ptr(p_instance, 0)
    return REGDB_E_CLASSNOTREG


FAKE_MODULES["COMBASE.DLL"] = {
    "WindowsCreateString": (WindowsCreateString, 3),
    "WindowsCreateStringReference": (WindowsCreateStringReference, 4),
    "WindowsDeleteString": (WindowsDeleteString, 1),
    "WindowsDuplicateString": (WindowsDuplicateString, 2),
    "WindowsGetStringLen": (WindowsGetStringLen, 1),
    "WindowsGetStringRawBuffer": (WindowsGetStringRawBuffer, 2),
    "WindowsIsStringEmpty": (WindowsIsStringEmpty, 1),
    "RoGetActivationFactory": (RoGetActivationFactory, 3),
    "RoActivateInstance": (RoActivateInstance, 2),
}
FAKE_MODULE_FIRST_IN["COMBASE.DLL"] = (6, 2)
