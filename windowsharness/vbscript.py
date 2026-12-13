"""VBScript (VBSCRIPT.DLL), which Outlook loads at start-up to see that it is installed and registered. The DLL
is on the Office CD, so it is stood in for: it registers, and makes no objects yet (a script engine would be
CLSID_VBScript's class factory)."""

from __future__ import annotations

from .winapi import FAKE_MODULES

S_OK, S_FALSE, CLASS_E_CLASSNOTAVAILABLE = 0, 1, 0x80040111


def _get_class_object(emu, p_clsid, p_iid, p_out):
    emu.events.append(("VBScript", "DllGetClassObject", bytes(emu.read(p_clsid, 16)).hex()))
    if p_out:
        emu.put_u32(p_out, 0)
    return CLASS_E_CLASSNOTAVAILABLE


FAKE_MODULES["VBSCRIPT.DLL"] = {
    "DllRegisterServer": (lambda emu: S_OK, 0),
    "DllUnregisterServer": (lambda emu: S_OK, 0),
    "DllCanUnloadNow": (lambda emu: S_FALSE, 0),
    "DllGetClassObject": (_get_class_object, 3),
}
