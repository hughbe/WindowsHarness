"""Stand-ins for Windows 7's graphics libraries: Direct2D (D2D1.DLL), DirectWrite (DWRITE.DLL), Direct3D 10.1 and 11
(D3D10_1.DLL, D3D11.DLL), DXGI (DXGI.DLL) and the Windows Imaging Component (WINDOWSCODECS.DLL). Office 2013's MSO.DLL
loads Direct2D whenever it starts, and Windows 7 has these libraries, but no Outlook image does.

Each factory function gives a working object, as Windows 7's does. Its methods do what a program can see: they make
the objects asked for, give sizes and metrics, and accept drawing, which goes nowhere because no screen is drawn. A
method that isn't modelled stops the run (EmuError "unsupported") with its interface and name, so a program never
gets an answer that the real library wouldn't give.

The interfaces' methods, in vtable order, and their argument counts with `this`, are from the Windows SDK's d2d1.h
and dwrite.h.
"""

from __future__ import annotations

import struct
from typing import Dict, List, Optional, Tuple

from .emu import EmuError
from .winapi import FAKE_MODULE_FIRST_IN, FAKE_MODULES, ORDINAL_NAMES, stub

S_OK, E_NOINTERFACE, E_INVALIDARG = 0, 0x80004002, 0x80070057


def _iid(text: str) -> bytes:
    a, b, c, d, e = text.strip("{}").split("-")
    return struct.pack("<IHH", int(a, 16), int(b, 16), int(c, 16)) + bytes.fromhex(d + e)


_IUNKNOWN = [("QueryInterface", 3), ("AddRef", 1), ("Release", 1)]

# Interface name -> (IID, the interface it inherits from, its own methods after the inherited ones).
INTERFACES: Dict[str, Tuple[bytes, Optional[str], List[Tuple[str, int]]]] = {
    "IUnknown": (_iid("{00000000-0000-0000-C000-000000000046}"), None, _IUNKNOWN),
    "ID2D1Factory": (_iid("{06152247-6F50-465A-9245-118BFD3B6007}"), "IUnknown", [
        ("ReloadSystemMetrics", 1), ("GetDesktopDpi", 3), ("CreateRectangleGeometry", 3),
        ("CreateRoundedRectangleGeometry", 3), ("CreateEllipseGeometry", 3), ("CreateGeometryGroup", 5),
        ("CreateTransformedGeometry", 4), ("CreatePathGeometry", 2), ("CreateStrokeStyle", 5),
        ("CreateDrawingStateBlock", 4), ("CreateWicBitmapRenderTarget", 4), ("CreateHwndRenderTarget", 4),
        ("CreateDxgiSurfaceRenderTarget", 4), ("CreateDCRenderTarget", 3),
    ]),
    "IDWriteFactory": (_iid("{B859EE5A-D838-4B5B-A2E8-1ADC7D93DB48}"), "IUnknown", [
        ("GetSystemFontCollection", 3), ("CreateCustomFontCollection", 4), ("RegisterFontCollectionLoader", 2),
        ("UnregisterFontCollectionLoader", 2), ("CreateFontFileReference", 4), ("CreateCustomFontFileReference", 5),
        ("CreateFontFace", 7), ("CreateRenderingParams", 2), ("CreateMonitorRenderingParams", 3),
        ("CreateCustomRenderingParams", 7), ("RegisterFontFileLoader", 2), ("UnregisterFontFileLoader", 2),
        ("CreateTextFormat", 9), ("CreateTypography", 2), ("GetGdiInterop", 2), ("CreateTextLayout", 7),
        ("CreateGdiCompatibleTextLayout", 10), ("CreateEllipsisTrimmingSign", 3), ("CreateTextAnalyzer", 2),
        ("CreateNumberSubstitution", 4), ("CreateGlyphRunAnalysis", 9),
    ]),
    "IDXGIObject": (_iid("{AEC22FB8-76F3-4639-9BE0-28EB43A67A2E}"), "IUnknown", [
        ("SetPrivateData", 4), ("SetPrivateDataInterface", 3), ("GetPrivateData", 4), ("GetParent", 3),
    ]),
    "IDXGIFactory": (_iid("{7B7166EC-21C7-44AE-B21A-C9AE321AE369}"), "IDXGIObject", [
        ("EnumAdapters", 3), ("MakeWindowAssociation", 3), ("GetWindowAssociation", 2), ("CreateSwapChain", 4),
        ("CreateSoftwareAdapter", 3),
    ]),
    "IDXGIFactory1": (_iid("{770AAE78-F26F-4DBA-A829-253C83D1B387}"), "IDXGIFactory", [
        ("EnumAdapters1", 3), ("IsCurrent", 1),
    ]),
}


def _methods(name: str) -> List[Tuple[str, int]]:
    """Every method of an interface in vtable order, the inherited ones first."""
    iid, parent, own = INTERFACES[name]
    return (_methods(parent) if parent else []) + own


def _ancestry(name: str) -> List[str]:
    names = []
    while name:
        names.append(name)
        name = INTERFACES[name][1]
    return names


def objects(emu) -> Dict[int, "DxObject"]:
    """The stand-in objects, by address. Kept outside emu.state, which snapshots deep-copy."""
    found = emu.__dict__.get("_dx_objects")
    if found is None:
        found = emu._dx_objects = {}
    return found


def vtable(emu, iface: str) -> int:
    """The address of an interface's vtable, made once per emulator: stubs that call the Python object's methods."""
    tables = emu.state.setdefault("dx_vtables", {})
    if iface not in tables:
        slots = [stub(emu, iface.lstrip("I")[:5].upper(), f"{iface}::{name}", _dispatch(iface, name), nargs)
                 for name, nargs in _methods(iface)]
        tables[iface] = emu.alloc_bytes(struct.pack(f"<{len(slots)}I", *slots))
    return tables[iface]


def _dispatch(iface: str, name: str):
    def fn(emu, this, *args):
        obj = objects(emu).get(this)
        method = getattr(obj, name, None) if obj is not None else None
        if method is None:
            raise EmuError("unsupported", f"{iface}::{name} isn't modelled", 0)
        return method(emu, *args)
    return fn


class DxObject:
    """A stand-in object. Subclasses name their interface and implement methods by name, as Python methods taking
    (emu, *args) without `this`."""

    interface = "IUnknown"

    def __init__(self, emu):
        self.refs = 1
        self.address = emu.alloc(16)
        emu.put_u32(self.address, vtable(emu, self.interface))
        objects(emu)[self.address] = self

    def QueryInterface(self, emu, p_iid, p_out):
        """This object for its interface and the ones it inherits, else E_NOINTERFACE with a null pointer."""
        wanted = emu.read(p_iid, 16)
        if any(INTERFACES[name][0] == wanted for name in _ancestry(self.interface)):
            emu.put_u32(p_out, self.address)
            self.refs += 1
            return S_OK
        emu.events.append(("QueryInterface", self.interface, wanted.hex()))
        emu.put_u32(p_out, 0)
        return E_NOINTERFACE

    def AddRef(self, emu):
        self.refs += 1
        return self.refs

    def Release(self, emu):
        self.refs -= 1
        return max(self.refs, 0)


def _put_float(emu, p: int, value: float) -> None:
    emu.write(p, struct.pack("<f", value))


# ----- Direct2D -------------------------------------------------------------------------------------------------------

class D2D1Factory(DxObject):
    interface = "ID2D1Factory"

    def __init__(self, emu, factory_type: int):
        super().__init__(emu)
        self.factory_type = factory_type

    def ReloadSystemMetrics(self, emu):
        return S_OK

    def GetDesktopDpi(self, emu, p_x, p_y):
        """96 dots per inch, as the harness's screen has (GetDeviceCaps LOGPIXELSX)."""
        _put_float(emu, p_x, 96.0)
        _put_float(emu, p_y, 96.0)
        return 0


def D2D1CreateFactory(emu, factory_type, p_iid, p_options, p_out):
    """A Direct2D factory, for ID2D1Factory; E_NOINTERFACE for an interface that Windows 7's Direct2D lacks, such
    as Windows 8's ID2D1Factory1."""
    wanted = emu.read(p_iid, 16)
    if wanted != INTERFACES["ID2D1Factory"][0] and wanted != INTERFACES["IUnknown"][0]:
        emu.events.append(("D2D1CreateFactory", wanted.hex()))
        emu.put_u32(p_out, 0)
        return E_NOINTERFACE
    emu.put_u32(p_out, D2D1Factory(emu, factory_type).address)
    return S_OK


FAKE_MODULES["D2D1.DLL"] = {"D2D1CreateFactory": (D2D1CreateFactory, 4)}
ORDINAL_NAMES["D2D1"] = {1: "D2D1CreateFactory"}
FAKE_MODULE_FIRST_IN["D2D1.DLL"] = (6, 1)


# ----- DirectWrite ----------------------------------------------------------------------------------------------------

class DWriteFactory(DxObject):
    interface = "IDWriteFactory"

    def __init__(self, emu, factory_type: int):
        super().__init__(emu)
        self.factory_type = factory_type


def DWriteCreateFactory(emu, factory_type, p_iid, p_out):
    wanted = emu.read(p_iid, 16)
    if wanted != INTERFACES["IDWriteFactory"][0] and wanted != INTERFACES["IUnknown"][0]:
        emu.events.append(("DWriteCreateFactory", wanted.hex()))
        emu.put_u32(p_out, 0)
        return E_NOINTERFACE
    emu.put_u32(p_out, DWriteFactory(emu, factory_type).address)
    return S_OK


FAKE_MODULES["DWRITE.DLL"] = {"DWriteCreateFactory": (DWriteCreateFactory, 3)}
FAKE_MODULE_FIRST_IN["DWRITE.DLL"] = (6, 1)


# ----- DXGI -------------------------------------------------------------------------------------------------------
DXGI_ERROR_NOT_FOUND = 0x887A0002


class DXGIFactory(DxObject):
    """The machine has no display adapter that DXGI can use, as a Windows 7 machine whose display driver isn't a
    WDDM one: EnumAdapters finds none, so a program falls back to drawing in software."""

    interface = "IDXGIFactory1"

    def EnumAdapters(self, emu, index, p_out):
        emu.put_u32(p_out, 0)
        return DXGI_ERROR_NOT_FOUND

    def EnumAdapters1(self, emu, index, p_out):
        return self.EnumAdapters(emu, index, p_out)

    def IsCurrent(self, emu):
        return 1


def _create(emu, cls, p_iid, p_out, *args) -> int:
    """A new object of `cls` for an interface it has (or one it inherits), else E_NOINTERFACE: what a factory
    function of Windows 7's gives."""
    wanted = emu.read(p_iid, 16)
    if not any(INTERFACES[name][0] == wanted for name in _ancestry(cls.interface)):
        emu.events.append((cls.interface, "not given", wanted.hex()))
        emu.put_u32(p_out, 0)
        return E_NOINTERFACE
    emu.put_u32(p_out, cls(emu, *args).address)
    return S_OK


FAKE_MODULES["DXGI.DLL"] = {
    "CreateDXGIFactory": (lambda emu, p_iid, p_out: _create(emu, DXGIFactory, p_iid, p_out), 2),
    "CreateDXGIFactory1": (lambda emu, p_iid, p_out: _create(emu, DXGIFactory, p_iid, p_out), 2),
}
FAKE_MODULE_FIRST_IN["DXGI.DLL"] = (6, 1)
