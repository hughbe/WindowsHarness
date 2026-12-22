"""IMM32.DLL, the Input Method Manager, on a machine with no input method editor (IME): the keyboard layout is the US
one, which has none.

Each thread has a default input context, which its windows use until ImmAssociateContext gives them another. The calls
that only read or set a context's state work, as in Wine's dlls/imm32/imm.c. Those that ask an IME for something give
what Microsoft documents and Wine returns when the layout has none: ImmIsIME, ImmGetProperty, ImmGetDescription,
ImmEscape, ImmNotifyIME, ImmConfigureIME and ImmRegisterWord give 0, there is no composition string, and
ImmGetDefaultIMEWnd is NULL.
"""

from __future__ import annotations

import struct
from typing import Optional

from .winapi import FAKE_MODULES

VK_PROCESSKEY = 0xE5
LOGFONT_SIZE = {False: 60, True: 92}  # LOGFONTA, LOGFONTW
CANDIDATEFORM_SIZE, COMPOSITIONFORM_SIZE = 32, 28


def _state(emu) -> dict:
    return emu.state.setdefault("imm", {"contexts": {}, "defaults": {}, "windows": {}, "made": 0})


def _thread(emu) -> int:
    return emu.handlers["GetCurrentThreadId"][0](emu)


def _context(emu, himc: int) -> Optional[dict]:
    return _state(emu)["contexts"].get(himc)


def ImmCreateContext(emu) -> int:
    st = _state(emu)
    st["made"] += 1
    himc = 0x1A0000 + 4 * st["made"]
    st["contexts"][himc] = {"thread": _thread(emu), "open": 0, "conversion": 0, "sentence": 0, "forms": {}}
    return himc


def _default(emu) -> int:
    defaults, thread = _state(emu)["defaults"], _thread(emu)
    if thread not in defaults:
        defaults[thread] = ImmCreateContext(emu)
    return defaults[thread]


def ImmDestroyContext(emu, himc):
    held = _context(emu, himc)
    if held is None or held["thread"] != _thread(emu) or himc == _default(emu):
        return 0
    del _state(emu)["contexts"][himc]
    return 1


def ImmGetContext(emu, hwnd):
    return _state(emu)["windows"].get(hwnd, _default(emu))


def ImmAssociateContext(emu, hwnd, himc):
    if himc and _context(emu, himc) is None:
        return 0
    old = ImmGetContext(emu, hwnd)
    _state(emu)["windows"][hwnd] = himc
    return old


def ImmReleaseContext(emu, hwnd, himc):
    return 1


def ImmGetOpenStatus(emu, himc):
    held = _context(emu, himc)
    return held["open"] if held else 0


def ImmSetOpenStatus(emu, himc, status):
    held = _context(emu, himc)
    if held:
        held["open"] = status
    return int(held is not None)


def ImmGetConversionStatus(emu, himc, p_conversion, p_sentence):
    held = _context(emu, himc)
    if held is None:
        return 0
    for p, name in ((p_conversion, "conversion"), (p_sentence, "sentence")):
        if p:
            emu.put_u32(p, held[name])
    return 1


def ImmSetConversionStatus(emu, himc, conversion, sentence):
    held = _context(emu, himc)
    if held:
        held.update(conversion=conversion, sentence=sentence)
    return int(held is not None)


def _setter(kind: str, size: int):
    """A call that keeps a structure in the context (a candidate form by its index, its first field)."""
    def fn(emu, himc, p):
        held = _context(emu, himc)
        if held is None or not p:
            return 0
        data = emu.read(p, size)
        held["forms"][(kind, struct.unpack_from("<I", data)[0] if kind == "candidate" else 0)] = data
        return 1
    return fn


def _getter(kind: str):
    """A call that gives a structure kept in the context, or 0 when none was set."""
    def fn(emu, himc, *args):
        held, index = _context(emu, himc), args[0] if kind == "candidate" else 0
        data = held["forms"].get((kind, index)) if held else None
        if data is None:
            return 0
        emu.write(args[-1], data)
        return 1
    return fn


def ImmIsUIMessage(emu, ime_window, msg, wparam, lparam):
    """Whether the message is one for an IME's window (Wine passes it on to ime_window, which there is none of)."""
    return int(0x010D <= msg <= 0x010F or msg in (0x0281, 0x0282, 0x0284, 0x0285, 0x0287))


def _no_ime(emu, *args):
    return 0


IMM32 = {
    "ImmCreateContext": (ImmCreateContext, 0), "ImmDestroyContext": (ImmDestroyContext, 1),
    "ImmGetContext": (ImmGetContext, 1), "ImmAssociateContext": (ImmAssociateContext, 2),
    "ImmReleaseContext": (ImmReleaseContext, 2), "ImmGetOpenStatus": (ImmGetOpenStatus, 1),
    "ImmSetOpenStatus": (ImmSetOpenStatus, 2), "ImmGetConversionStatus": (ImmGetConversionStatus, 3),
    "ImmSetConversionStatus": (ImmSetConversionStatus, 3),
    "ImmSetCandidateWindow": (_setter("candidate", CANDIDATEFORM_SIZE), 2),
    "ImmGetCandidateWindow": (_getter("candidate"), 3),
    "ImmSetCompositionWindow": (_setter("composition", COMPOSITIONFORM_SIZE), 2),
    "ImmGetCompositionWindow": (_getter("composition"), 2),
    "ImmSetStatusWindowPos": (_setter("status", 8), 2), "ImmGetStatusWindowPos": (_getter("status"), 2),
    "ImmSetCompositionFontA": (_setter("font", LOGFONT_SIZE[False]), 2),
    "ImmSetCompositionFontW": (_setter("fontW", LOGFONT_SIZE[True]), 2),
    "ImmGetCompositionFontA": (_getter("font"), 2), "ImmGetCompositionFontW": (_getter("fontW"), 2),
    # the key a keyboard message had before an IME took it: with no IME, none was taken
    "ImmGetVirtualKey": (lambda emu, hwnd: VK_PROCESSKEY, 1),
    "ImmIsIME": (_no_ime, 1), "ImmGetProperty": (_no_ime, 2), "ImmNotifyIME": (_no_ime, 4),
    "ImmGetDefaultIMEWnd": (_no_ime, 1), "ImmSimulateHotKey": (_no_ime, 2),
}
for _name, _nargs in (("ImmEscape", 4), ("ImmGetCompositionString", 4), ("ImmSetCompositionString", 6),
                      ("ImmGetDescription", 3), ("ImmConfigureIME", 4),
                      ("ImmRegisterWord", 4), ("ImmUnregisterWord", 4), ("ImmEnumRegisterWord", 6),
                      ("ImmGetRegisterWordStyle", 3), ("ImmGetCandidateList", 4), ("ImmGetCandidateListCount", 2),
                      ("ImmGetConversionList", 6), ("ImmGetGuideLine", 4), ("ImmGetIMEFileName", 3)):
    for _letter in "AW":
        IMM32[_name + _letter] = (_no_ime, _nargs)
IMM32["ImmIsUIMessageA"] = IMM32["ImmIsUIMessageW"] = (ImmIsUIMessage, 4)
def ImmDisableIME(emu, thread):
    """Windows XP and later. The machine has no IME to turn off."""
    return 1


IMM32["ImmDisableIME"] = (ImmDisableIME, 1)
FAKE_MODULES["IMM32.DLL"] = IMM32
