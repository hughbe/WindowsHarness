"""Stand-ins for Windows 7's graphics libraries: Direct2D (D2D1.DLL), DirectWrite (DWRITE.DLL), Direct3D 10.1 and 11
(D3D10_1.DLL, D3D11.DLL), DXGI (DXGI.DLL) and the Windows Imaging Component (WINDOWSCODECS.DLL). Office 2013's
MSO.DLL loads Direct2D whenever it starts, and Windows 7 has these libraries, but no Outlook image does.

Each factory function gives a working object, as Windows 7's does. Its methods do what a program can see: they make
the objects asked for, give sizes and metrics, and accept drawing, which goes nowhere because no screen is drawn. A
method that isn't modelled stops the run (EmuError "unsupported") with its interface and name, so a program never
gets an answer that the real library wouldn't give.

The interfaces' methods, in vtable order, and their argument counts with `this`, are from the Windows SDK's d2d1.h
and dwrite.h.
"""

from __future__ import annotations

import struct
from typing import Optional, Tuple

from .emu import EmuError
from .standin import INTERFACES, StandIn, ancestry, iid, objects
from .winapi import FAKE_MODULE_FIRST_IN, FAKE_MODULES, ORDINAL_NAMES, stub

S_OK, E_NOINTERFACE, E_INVALIDARG = 0, 0x80004002, 0x80070057


# Interface name -> (IID, the interface it inherits from, its own methods after the inherited ones).
INTERFACES.update({
    "ID2D1Factory": (iid("{06152247-6F50-465A-9245-118BFD3B6007}"), "IUnknown", [
        ("ReloadSystemMetrics", 1), ("GetDesktopDpi", 3), ("CreateRectangleGeometry", 3),
        ("CreateRoundedRectangleGeometry", 3), ("CreateEllipseGeometry", 3), ("CreateGeometryGroup", 5),
        ("CreateTransformedGeometry", 4), ("CreatePathGeometry", 2), ("CreateStrokeStyle", 5),
        ("CreateDrawingStateBlock", 4), ("CreateWicBitmapRenderTarget", 4), ("CreateHwndRenderTarget", 4),
        ("CreateDxgiSurfaceRenderTarget", 4), ("CreateDCRenderTarget", 3),
    ]),
    "IDWriteFactory": (iid("{B859EE5A-D838-4B5B-A2E8-1ADC7D93DB48}"), "IUnknown", [
        ("GetSystemFontCollection", 3), ("CreateCustomFontCollection", 4), ("RegisterFontCollectionLoader", 2),
        ("UnregisterFontCollectionLoader", 2), ("CreateFontFileReference", 4), ("CreateCustomFontFileReference", 5),
        ("CreateFontFace", 7), ("CreateRenderingParams", 2), ("CreateMonitorRenderingParams", 3),
        ("CreateCustomRenderingParams", 7), ("RegisterFontFileLoader", 2), ("UnregisterFontFileLoader", 2),
        ("CreateTextFormat", 9), ("CreateTypography", 2), ("GetGdiInterop", 2), ("CreateTextLayout", 7),
        ("CreateGdiCompatibleTextLayout", 10), ("CreateEllipsisTrimmingSign", 3), ("CreateTextAnalyzer", 2),
        ("CreateNumberSubstitution", 4), ("CreateGlyphRunAnalysis", 9),
    ]),
    "IDXGIObject": (iid("{AEC22FB8-76F3-4639-9BE0-28EB43A67A2E}"), "IUnknown", [
        ("SetPrivateData", 4), ("SetPrivateDataInterface", 3), ("GetPrivateData", 4), ("GetParent", 3),
    ]),
    "IDXGIDevice": (iid("{54EC77FA-1377-44E6-8C32-88FD5F44C84C}"), "IDXGIObject", [
        ("GetAdapter", 2), ("CreateSurface", 6), ("QueryResourceResidency", 4), ("SetGPUThreadPriority", 2),
        ("GetGPUThreadPriority", 2)]),
    "IDXGIDevice1": (iid("{77DB970F-6276-48BA-BA28-070143B4392C}"), "IDXGIDevice", [
        ("SetMaximumFrameLatency", 2), ("GetMaximumFrameLatency", 2)]),
    "IDXGIAdapter": (iid("{2411E7E1-12AC-4CCF-BD14-9798E8534DC0}"), "IDXGIObject", [
        ("EnumOutputs", 3), ("GetDesc", 2), ("CheckInterfaceSupport", 3)]),
    "IDXGIAdapter1": (iid("{29038F61-3839-4626-91FD-086879011A05}"), "IDXGIAdapter", [("GetDesc1", 2)]),
    "ID3D11DeviceChild": (iid("{1841E5C8-16B0-489B-BCC8-44CFB0D5DEAE}"), "IUnknown", [
        ("GetDevice", 2), ("GetPrivateData", 4), ("SetPrivateData", 4), ("SetPrivateDataInterface", 3)]),
    "ID3D11BlendState": (iid("{75B68FAA-347D-4159-8F45-A0640F01CD9A}"), "ID3D11DeviceChild", [("GetDesc", 2)]),
    "ID3D11DepthStencilState": (iid("{03823EFB-8D8F-4E1C-9AA2-F64BB2CBFDF1}"), "ID3D11DeviceChild", [("GetDesc", 2)]),
    "ID3D11RasterizerState": (iid("{9BB4AB81-AB1A-4D8F-B506-FC04200B6EE7}"), "ID3D11DeviceChild", [("GetDesc", 2)]),
    "ID3D11SamplerState": (iid("{DA6FEA51-564C-4487-9810-F0D0F9B4E3A5}"), "ID3D11DeviceChild", [("GetDesc", 2)]),
    "ID3D11InputLayout": (iid("{E4819DDC-4CF0-4025-BD26-5DE82A3E07B7}"), "ID3D11DeviceChild", []),
    "ID3D11VertexShader": (iid("{3B301D64-D678-4289-8897-22F8928B72F3}"), "ID3D11DeviceChild", []),
    "ID3D11PixelShader": (iid("{EA82E40D-51DC-4F33-93D4-DB7C9125AE8C}"), "ID3D11DeviceChild", []),
    "ID3D11Resource": (iid("{DC8E63F3-D12B-4952-B47B-5E45026A862D}"), "ID3D11DeviceChild", [
        ("GetType", 2), ("SetEvictionPriority", 2), ("GetEvictionPriority", 1)]),
    "ID3D11Buffer": (iid("{48570B85-D1EE-4FCD-A250-EB350722B037}"), "ID3D11Resource", [("GetDesc", 2)]),
    "ID3D11Texture2D": (iid("{6F15AAF2-D208-4E89-9AB4-489535D34F9C}"), "ID3D11Resource", [("GetDesc", 2)]),
    "ID3D11View": (iid("{839D1216-BB2E-412B-B7F4-A9DBEBE08ED1}"), "ID3D11DeviceChild", [("GetResource", 2)]),
    "ID3D11RenderTargetView": (iid("{DFDBA067-0B8D-4865-875B-D7B4516CC164}"), "ID3D11View", [("GetDesc", 2)]),
    "ID3D11ShaderResourceView": (iid("{B0E06FE0-8192-4E1A-B1CA-36D7414710B2}"), "ID3D11View", [("GetDesc", 2)]),
    "ID3D11DeviceContext": (iid("{C0BFA96C-E089-44FB-8EAF-26F8796190DA}"), "ID3D11DeviceChild", [
        ("VSSetConstantBuffers", 4), ("PSSetShaderResources", 4), ("PSSetShader", 4), ("PSSetSamplers", 4),
        ("VSSetShader", 4), ("DrawIndexed", 4), ("Draw", 3), ("Map", 6), ("Unmap", 3),
        ("PSSetConstantBuffers", 4), ("IASetInputLayout", 2), ("IASetVertexBuffers", 6),
        ("IASetIndexBuffer", 4), ("DrawIndexedInstanced", 6), ("DrawInstanced", 5),
        ("GSSetConstantBuffers", 4), ("GSSetShader", 4), ("IASetPrimitiveTopology", 2),
        ("VSSetShaderResources", 4), ("VSSetSamplers", 4), ("Begin", 2), ("End", 2), ("GetData", 5),
        ("SetPredication", 3), ("GSSetShaderResources", 4), ("GSSetSamplers", 4), ("OMSetRenderTargets", 4),
        ("OMSetRenderTargetsAndUnorderedAccessViews", 8), ("OMSetBlendState", 4),
        ("OMSetDepthStencilState", 3), ("SOSetTargets", 4), ("DrawAuto", 1),
        ("DrawIndexedInstancedIndirect", 3), ("DrawInstancedIndirect", 3), ("Dispatch", 4),
        ("DispatchIndirect", 3), ("RSSetState", 2), ("RSSetViewports", 3), ("RSSetScissorRects", 3),
        ("CopySubresourceRegion", 9), ("CopyResource", 3), ("UpdateSubresource", 7), ("CopyStructureCount", 4),
        ("ClearRenderTargetView", 3), ("ClearUnorderedAccessViewUint", 3),
        ("ClearUnorderedAccessViewFloat", 3), ("ClearDepthStencilView", 5), ("GenerateMips", 2),
        ("SetResourceMinLOD", 3), ("GetResourceMinLOD", 2), ("ResolveSubresource", 6),
        ("ExecuteCommandList", 3), ("HSSetShaderResources", 4), ("HSSetShader", 4), ("HSSetSamplers", 4),
        ("HSSetConstantBuffers", 4), ("DSSetShaderResources", 4), ("DSSetShader", 4), ("DSSetSamplers", 4),
        ("DSSetConstantBuffers", 4), ("CSSetShaderResources", 4), ("CSSetUnorderedAccessViews", 5),
        ("CSSetShader", 4), ("CSSetSamplers", 4), ("CSSetConstantBuffers", 4), ("VSGetConstantBuffers", 4),
        ("PSGetShaderResources", 4), ("PSGetShader", 4), ("PSGetSamplers", 4), ("VSGetShader", 4),
        ("PSGetConstantBuffers", 4), ("IAGetInputLayout", 2), ("IAGetVertexBuffers", 6),
        ("IAGetIndexBuffer", 4), ("GSGetConstantBuffers", 4), ("GSGetShader", 4),
        ("IAGetPrimitiveTopology", 2), ("VSGetShaderResources", 4), ("VSGetSamplers", 4),
        ("GetPredication", 3), ("GSGetShaderResources", 4), ("GSGetSamplers", 4), ("OMGetRenderTargets", 4),
        ("OMGetRenderTargetsAndUnorderedAccessViews", 7), ("OMGetBlendState", 4),
        ("OMGetDepthStencilState", 3), ("SOGetTargets", 3), ("RSGetState", 2), ("RSGetViewports", 3),
        ("RSGetScissorRects", 3), ("HSGetShaderResources", 4), ("HSGetShader", 4), ("HSGetSamplers", 4),
        ("HSGetConstantBuffers", 4), ("DSGetShaderResources", 4), ("DSGetShader", 4), ("DSGetSamplers", 4),
        ("DSGetConstantBuffers", 4), ("CSGetShaderResources", 4), ("CSGetUnorderedAccessViews", 4),
        ("CSGetShader", 4), ("CSGetSamplers", 4), ("CSGetConstantBuffers", 4), ("ClearState", 1), ("Flush", 1),
        ("GetType", 1), ("GetContextFlags", 1), ("FinishCommandList", 3)]),
    "ID3D10Multithread": (iid("{9B7E4E00-342C-4106-A19F-4F2704F689F0}"), "IUnknown", [
        ("Enter", 1), ("Leave", 1), ("SetMultithreadProtected", 2), ("GetMultithreadProtected", 1)]),
    "ID3D10Device": (iid("{9B7E4C0F-342C-4106-A19F-4F2704F689F0}"), "IUnknown", [
        ("VSSetConstantBuffers", 4), ("PSSetShaderResources", 4), ("PSSetShader", 2), ("PSSetSamplers", 4),
        ("VSSetShader", 2), ("DrawIndexed", 4), ("Draw", 3), ("PSSetConstantBuffers", 4),
        ("IASetInputLayout", 2), ("IASetVertexBuffers", 6), ("IASetIndexBuffer", 4),
        ("DrawIndexedInstanced", 6), ("DrawInstanced", 5), ("GSSetConstantBuffers", 4), ("GSSetShader", 2),
        ("IASetPrimitiveTopology", 2), ("VSSetShaderResources", 4), ("VSSetSamplers", 4),
        ("SetPredication", 3), ("GSSetShaderResources", 4), ("GSSetSamplers", 4), ("OMSetRenderTargets", 4),
        ("OMSetBlendState", 4), ("OMSetDepthStencilState", 3), ("SOSetTargets", 4), ("DrawAuto", 1),
        ("RSSetState", 2), ("RSSetViewports", 3), ("RSSetScissorRects", 3), ("CopySubresourceRegion", 9),
        ("CopyResource", 3), ("UpdateSubresource", 7), ("ClearRenderTargetView", 3),
        ("ClearDepthStencilView", 5), ("GenerateMips", 2), ("ResolveSubresource", 6),
        ("VSGetConstantBuffers", 4), ("PSGetShaderResources", 4), ("PSGetShader", 2), ("PSGetSamplers", 4),
        ("VSGetShader", 2), ("PSGetConstantBuffers", 4), ("IAGetInputLayout", 2), ("IAGetVertexBuffers", 6),
        ("IAGetIndexBuffer", 4), ("GSGetConstantBuffers", 4), ("GSGetShader", 2),
        ("IAGetPrimitiveTopology", 2), ("VSGetShaderResources", 4), ("VSGetSamplers", 4),
        ("GetPredication", 3), ("GSGetShaderResources", 4), ("GSGetSamplers", 4), ("OMGetRenderTargets", 4),
        ("OMGetBlendState", 4), ("OMGetDepthStencilState", 3), ("SOGetTargets", 4), ("RSGetState", 2),
        ("RSGetViewports", 3), ("RSGetScissorRects", 3), ("GetDeviceRemovedReason", 1),
        ("SetExceptionMode", 2), ("GetExceptionMode", 1), ("GetPrivateData", 4), ("SetPrivateData", 4),
        ("SetPrivateDataInterface", 3), ("ClearState", 1), ("Flush", 1), ("CreateBuffer", 4),
        ("CreateTexture1D", 4), ("CreateTexture2D", 4), ("CreateTexture3D", 4),
        ("CreateShaderResourceView", 4), ("CreateRenderTargetView", 4), ("CreateDepthStencilView", 4),
        ("CreateInputLayout", 6), ("CreateVertexShader", 4), ("CreateGeometryShader", 4),
        ("CreateGeometryShaderWithStreamOutput", 7), ("CreatePixelShader", 4), ("CreateBlendState", 3),
        ("CreateDepthStencilState", 3), ("CreateRasterizerState", 3), ("CreateSamplerState", 3),
        ("CreateQuery", 3), ("CreatePredicate", 3), ("CreateCounter", 3), ("CheckFormatSupport", 3),
        ("CheckMultisampleQualityLevels", 4), ("CheckCounterInfo", 2), ("CheckCounter", 9),
        ("GetCreationFlags", 1), ("OpenSharedResource", 4), ("SetTextFilterSize", 3), ("GetTextFilterSize", 3)]),
    "ID3D10Device1": (iid("{9B7E4C8F-342C-4106-A19F-4F2704F689F0}"), "ID3D10Device", [
        ("CreateShaderResourceView1", 4), ("CreateBlendState1", 3), ("GetFeatureLevel", 1)]),
    "ID3D11Device": (iid("{DB6F6DDB-AC77-4E88-8253-819DF9BBF140}"), "IUnknown", [
        ("CreateBuffer", 4), ("CreateTexture1D", 4), ("CreateTexture2D", 4), ("CreateTexture3D", 4),
        ("CreateShaderResourceView", 4), ("CreateUnorderedAccessView", 4), ("CreateRenderTargetView", 4),
        ("CreateDepthStencilView", 4), ("CreateInputLayout", 6), ("CreateVertexShader", 5),
        ("CreateGeometryShader", 5), ("CreateGeometryShaderWithStreamOutput", 10), ("CreatePixelShader", 5),
        ("CreateHullShader", 5), ("CreateDomainShader", 5), ("CreateComputeShader", 5),
        ("CreateClassLinkage", 2), ("CreateBlendState", 3), ("CreateDepthStencilState", 3),
        ("CreateRasterizerState", 3), ("CreateSamplerState", 3), ("CreateQuery", 3), ("CreatePredicate", 3),
        ("CreateCounter", 3), ("CreateDeferredContext", 3), ("OpenSharedResource", 4),
        ("CheckFormatSupport", 3), ("CheckMultisampleQualityLevels", 4), ("CheckCounterInfo", 2),
        ("CheckCounter", 9), ("CheckFeatureSupport", 4), ("GetPrivateData", 4), ("SetPrivateData", 4),
        ("SetPrivateDataInterface", 3), ("GetFeatureLevel", 1), ("GetCreationFlags", 1),
        ("GetDeviceRemovedReason", 1), ("GetImmediateContext", 2), ("SetExceptionMode", 2),
        ("GetExceptionMode", 1)]),
    "IDXGIFactory": (iid("{7B7166EC-21C7-44AE-B21A-C9AE321AE369}"), "IDXGIObject", [
        ("EnumAdapters", 3), ("MakeWindowAssociation", 3), ("GetWindowAssociation", 2), ("CreateSwapChain", 4),
        ("CreateSoftwareAdapter", 3),
    ]),
    "IDXGIFactory1": (iid("{770AAE78-F26F-4DBA-A829-253C83D1B387}"), "IDXGIFactory", [
        ("EnumAdapters1", 3), ("IsCurrent", 1),
    ]),
})


DXGI_ERROR_NOT_FOUND = 0x887A0002
DXGI_ERROR_MORE_DATA = 0x887A0003
DXGI_ERROR_UNSUPPORTED = 0x887A0004


class PrivateData:
    """What a program keeps on a DXGI or Direct3D object, by a GUID of its choice: an interface pointer, or bytes."""

    def _private(self) -> dict:
        return self.__dict__.setdefault("private", {})

    def SetPrivateData(self, emu, p_guid, size, p_data):
        self._private()[emu.read(p_guid, 16)] = emu.read(p_data, size) if p_data else b""
        return S_OK

    def SetPrivateDataInterface(self, emu, p_guid, unknown):
        guid = emu.read(p_guid, 16)
        before = self._private().pop(guid, None)
        if unknown:
            emu.vcall(unknown, 1)  # AddRef
            self._private()[guid] = unknown
        if isinstance(before, int):
            emu.vcall(before, 2)  # Release
        return S_OK

    def GetPrivateData(self, emu, p_guid, p_size, p_data):
        """The size, and the data if there is room for it. An interface pointer is given with a reference."""
        kept = self._private().get(emu.read(p_guid, 16))
        if kept is None:
            emu.put_u32(p_size, 0)
            return DXGI_ERROR_NOT_FOUND
        data = emu.arch.pack(kept) if isinstance(kept, int) else kept
        room = emu.u32(p_size)
        emu.put_u32(p_size, len(data))
        if not p_data:
            return S_OK
        if room < len(data):
            return DXGI_ERROR_MORE_DATA
        emu.write(p_data, data)
        if isinstance(kept, int):
            emu.vcall(kept, 1)
        return S_OK


def _put_float(emu, p: int, value: float) -> None:
    emu.write(p, struct.pack("<f", value))


# ----- Direct2D -------------------------------------------------------------------------------------------------------

class D2D1Factory(StandIn):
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
        emu.put_ptr(p_out, 0)
        return E_NOINTERFACE
    emu.put_ptr(p_out, D2D1Factory(emu, factory_type).address)
    return S_OK


FAKE_MODULES["D2D1.DLL"] = {"D2D1CreateFactory": (D2D1CreateFactory, 4)}
ORDINAL_NAMES["D2D1"] = {1: "D2D1CreateFactory"}
FAKE_MODULE_FIRST_IN["D2D1.DLL"] = (6, 1)


# ----- DirectWrite ----------------------------------------------------------------------------------------------------

class DWriteFactory(StandIn):
    interface = "IDWriteFactory"

    def __init__(self, emu, factory_type: int):
        super().__init__(emu)
        self.factory_type = factory_type


def DWriteCreateFactory(emu, factory_type, p_iid, p_out):
    wanted = emu.read(p_iid, 16)
    if wanted != INTERFACES["IDWriteFactory"][0] and wanted != INTERFACES["IUnknown"][0]:
        emu.events.append(("DWriteCreateFactory", wanted.hex()))
        emu.put_ptr(p_out, 0)
        return E_NOINTERFACE
    emu.put_ptr(p_out, DWriteFactory(emu, factory_type).address)
    return S_OK


FAKE_MODULES["DWRITE.DLL"] = {"DWriteCreateFactory": (DWriteCreateFactory, 3)}
FAKE_MODULE_FIRST_IN["DWRITE.DLL"] = (6, 1)


# ----- DXGI -------------------------------------------------------------------------------------------------------

class DXGIFactory(StandIn):
    """The machine has no display adapter that DXGI can use, as a Windows 7 machine whose display driver isn't a
    WDDM one: EnumAdapters finds none, so a program falls back to drawing in software."""

    interface = "IDXGIFactory1"

    def EnumAdapters(self, emu, index, p_out):
        emu.put_ptr(p_out, 0)
        return DXGI_ERROR_NOT_FOUND

    def EnumAdapters1(self, emu, index, p_out):
        return self.EnumAdapters(emu, index, p_out)

    def IsCurrent(self, emu):
        return 1


def _create(emu, cls, p_iid, p_out, *args) -> int:
    """A new object of `cls` for an interface it has (or one it inherits), else E_NOINTERFACE: what a factory
    function of Windows 7's gives."""
    wanted = emu.read(p_iid, 16)
    if not any(INTERFACES[name][0] == wanted for name in ancestry(cls.interface)):
        emu.events.append((cls.interface, "not given", wanted.hex()))
        emu.put_ptr(p_out, 0)
        return E_NOINTERFACE
    emu.put_ptr(p_out, cls(emu, *args).address)
    return S_OK


FAKE_MODULES["DXGI.DLL"] = {
    "CreateDXGIFactory": (lambda emu, p_iid, p_out: _create(emu, DXGIFactory, p_iid, p_out), 2),
    "CreateDXGIFactory1": (lambda emu, p_iid, p_out: _create(emu, DXGIFactory, p_iid, p_out), 2),
}
FAKE_MODULE_FIRST_IN["DXGI.DLL"] = (6, 1)


# ----- Direct3D ---------------------------------------------------------------------------------------------------
D3D_DRIVER_TYPE_WARP = 5
DXGI_ADAPTER_FLAG_SOFTWARE = 2
FEATURE_LEVEL_10_1 = 0xA100  # the most that Windows 7's software device has
D3D11_FEATURE_LEVELS = (0xB000, 0xA100, 0xA000, 0x9300, 0x9200, 0x9100)  # tried when a program names none


class SoftwareAdapter(PrivateData, StandIn):
    """The DXGI adapter of the software device. Its name and numbers are those Microsoft's DXGI documentation gives the
    Microsoft Basic Render Driver."""

    interface = "IDXGIAdapter1"

    def GetDesc(self, emu, p_desc):
        """A DXGI_ADAPTER_DESC: the name, the vendor, device, subsystem and revision, three sizes and the LUID."""
        name = "Microsoft Basic Render Driver".encode("utf-16-le")
        emu.write(p_desc, name + bytes(256 - len(name)))
        emu.put("4I3P2I", p_desc + 256, 0x1414, 0x8C, 0, 0, 0, 0, 0, 0, 0)
        return S_OK

    def GetDesc1(self, emu, p_desc):
        """A DXGI_ADAPTER_DESC1: GetDesc's, then the flags. Windows 8 and later mark this adapter as software."""
        from .winapi import windows_version

        self.GetDesc(emu, p_desc)
        flags = DXGI_ADAPTER_FLAG_SOFTWARE if windows_version(emu)[:2] >= (6, 2) else 0
        emu.put_u32(p_desc + 256 + 4 * 4 + 3 * emu.pointer_size + 8, flags)
        return S_OK

    def CheckInterfaceSupport(self, emu, p_iid, p_version):
        """The version of the display driver behind an interface: the software device has no display driver."""
        return DXGI_ERROR_UNSUPPORTED


class DeviceSide(StandIn):
    """Another interface of a Direct3D device. It is the same COM object, so its IUnknown methods are the device's."""

    def __init__(self, emu, device: "Direct3DDevice"):
        super().__init__(emu)
        self.device = device

    def QueryInterface(self, emu, p_iid, p_out):
        return self.device.QueryInterface(emu, p_iid, p_out)

    def AddRef(self, emu):
        return self.device.AddRef(emu)

    def Release(self, emu):
        return self.device.Release(emu)


class DXGIDevice(PrivateData, DeviceSide):
    interface = "IDXGIDevice1"
    adapter: Optional[SoftwareAdapter] = None

    def GetAdapter(self, emu, p_adapter):
        if self.adapter is None:
            self.adapter = SoftwareAdapter(emu)
        self.adapter.AddRef(emu)
        emu.put_ptr(p_adapter, self.adapter.address)
        return S_OK

    def SetMaximumFrameLatency(self, emu, frames):
        return S_OK


class Multithread(DeviceSide):
    """Whether the device takes a lock for each call. The harness runs one thread at a time, so there is none to take."""

    interface = "ID3D10Multithread"
    protected = 0

    def Enter(self, emu):
        return 0

    def Leave(self, emu):
        return 0

    def SetMultithreadProtected(self, emu, protect):
        before, self.protected = self.protected, int(bool(protect))
        return before

    def GetMultithreadProtected(self, emu):
        return self.protected


class Direct3DDevice(StandIn):
    """Windows 7's software device (WARP)."""

    def __init__(self, emu, feature_level: int, flags: int):
        super().__init__(emu)
        self.feature_level, self.flags = feature_level, flags
        self.sides: Dict[type, DeviceSide] = {}

    def QueryInterface(self, emu, p_iid, p_out):
        wanted = emu.read(p_iid, 16)
        for side in (DXGIDevice, Multithread):
            if any(INTERFACES[name][0] == wanted for name in ancestry(side.interface) if name != "IUnknown"):
                if side not in self.sides:
                    self.sides[side] = side(emu, self)
                emu.put_ptr(p_out, self.sides[side].address)
                self.refs += 1
                return S_OK
        return super().QueryInterface(emu, p_iid, p_out)

    def GetFeatureLevel(self, emu):
        return self.feature_level

    def GetCreationFlags(self, emu):
        return self.flags

    def GetDeviceRemovedReason(self, emu):
        return S_OK

    def CheckMultisampleQualityLevels(self, emu, pixel_format, samples, p_levels):
        """One quality level each for 1, 2, 4 and 8 samples: Microsoft's guide to WARP says it has 8x multisampling."""
        emu.put_u32(p_levels, int(samples in (1, 2, 4, 8)))
        return S_OK


class D3D10Device(Direct3DDevice):
    interface = "ID3D10Device1"

    def ClearState(self, emu):
        return 0


class DeviceChild(PrivateData, StandIn):
    """An object that a Direct3D 11 device made: its description, if it has one, is what the program gave."""

    def __init__(self, emu, device: "D3D11Device", interface: str, description: bytes = b""):
        self.interface = interface
        super().__init__(emu)
        self.device, self.description = device, description

    def GetDevice(self, emu, p_device):
        self.device.AddRef(emu)
        emu.put_ptr(p_device, self.device.address)
        return 0

    def GetDesc(self, emu, p_desc):
        emu.write(p_desc, self.description)
        return 0


class View(DeviceChild):
    """A texture seen as something to draw on or to read from. It holds a reference to the texture."""

    def __init__(self, emu, device: "D3D11Device", interface: str, description: bytes, resource: int):
        super().__init__(emu, device, interface, description)
        self.resource = resource
        emu.vcall(resource, 1)  # AddRef

    def GetResource(self, emu, p_resource):
        emu.vcall(self.resource, 1)
        emu.put_ptr(p_resource, self.resource)
        return 0


class DeviceContext(DeviceChild):
    """Takes the state and the drawing a program sends, which go nowhere. What a program would read back (Map, GetData
    and the Get methods) isn't modelled."""

    def GetType(self, emu):
        return 0  # D3D11_DEVICE_CONTEXT_IMMEDIATE

    def GetContextFlags(self, emu):
        return 0

    def __getattr__(self, name):
        if "Set" in name or name.startswith(("Draw", "Clear", "Copy", "Update")) or name in (
                "Begin", "End", "Flush", "GenerateMips", "ResolveSubresource"):
            return lambda emu, *args: 0
        raise AttributeError(name)


def _maker(interface: str, size: int):
    """A device's Create method for an interface: its last argument takes the object, and its first is the description,
    of `size` bytes, if there is one."""

    def create(self, emu, *args):
        if not args[-1]:
            return 1  # S_FALSE: only the description was to be checked
        description = emu.read(args[0], size) if size else b""
        emu.put_ptr(args[-1], DeviceChild(emu, self, interface, description).address)
        return S_OK

    return create


def _view_maker(interface: str, size: int, mips: bool):
    """A device's method that makes a view of a resource. With no description, the view is of the whole texture, in the
    texture's own format; `mips` is whether the description has a number of mipmap levels."""

    def create(self, emu, resource, p_desc, p_view):
        if p_desc:
            description = emu.read(p_desc, size)
        else:
            texture = objects(emu)[resource]
            if texture.interface != "ID3D11Texture2D":
                raise EmuError("unsupported", f"a view with no description of an {texture.interface}", 0)
            _, _, levels, slices, pixel_format, samples = struct.unpack_from("<6I", texture.description)
            if slices != 1:
                raise EmuError("unsupported", "a view with no description of a texture array", 0)
            dimension = 6 if samples > 1 else 4  # TEXTURE2DMS, TEXTURE2D
            description = struct.pack("<4I", pixel_format, dimension, 0, levels if mips else 0).ljust(size, b"\0")
        if not p_view:
            return 1
        emu.put_ptr(p_view, View(emu, self, interface, description, resource).address)
        return S_OK

    return create


class D3D11Device(Direct3DDevice):
    interface = "ID3D11Device"
    context: Optional[DeviceContext] = None

    def CheckFeatureSupport(self, emu, feature, p_data, size):
        """Windows 7's features: threading (0), doubles in shaders (1) and Direct3D 10 hardware's compute shaders (4),
        none of which this device says it has. A later Windows's feature is an invalid argument."""
        expected = {0: 8, 1: 4, 4: 4}.get(feature)
        if feature in (2, 3):  # what a pixel format can be used for
            raise EmuError("unsupported", f"ID3D11Device::CheckFeatureSupport of feature {feature} isn't modelled", 0)
        if size != expected:
            return E_INVALIDARG
        emu.write(p_data, bytes(size))
        return S_OK

    def GetImmediateContext(self, emu, p_context):
        if self.context is None:
            self.context = DeviceContext(emu, self, "ID3D11DeviceContext")
        self.context.AddRef(emu)
        emu.put_ptr(p_context, self.context.address)
        return 0


# The sizes of D3D11_BUFFER_DESC and the others (d3d11.h).
for _name, _size in (("BlendState", 264), ("DepthStencilState", 52), ("RasterizerState", 40), ("SamplerState", 52),
                     ("Buffer", 24), ("Texture2D", 44), ("InputLayout", 0), ("VertexShader", 0), ("PixelShader", 0)):
    setattr(D3D11Device, "Create" + _name, _maker("ID3D11" + _name, _size))
D3D11Device.CreateRenderTargetView = _view_maker("ID3D11RenderTargetView", 20, False)
D3D11Device.CreateShaderResourceView = _view_maker("ID3D11ShaderResourceView", 24, True)


def D3D10CreateDevice1(emu, adapter, driver_type, software, flags, level, sdk_version, p_device):
    """A device that draws in software (WARP), at a feature level it has. There is no adapter for a hardware device
    (DXGIFactory)."""
    if p_device:
        emu.put_ptr(p_device, 0)
    if driver_type != D3D_DRIVER_TYPE_WARP or level > FEATURE_LEVEL_10_1:
        return DXGI_ERROR_UNSUPPORTED
    if p_device:
        emu.put_ptr(p_device, D3D10Device(emu, level, flags).address)
    return S_OK


def D3D11CreateDevice(emu, adapter, driver_type, software, flags, p_levels, count, sdk_version, p_device, p_level,
                      p_context):
    """As D3D10CreateDevice1, at the first feature level in the program's list that the device has."""
    for p in (p_device, p_context):
        if p:
            emu.put_ptr(p, 0)
    wanted = struct.unpack(f"<{count}I", emu.read(p_levels, 4 * count)) if p_levels else D3D11_FEATURE_LEVELS
    level = next((each for each in wanted if each <= FEATURE_LEVEL_10_1), None)
    if driver_type != D3D_DRIVER_TYPE_WARP or level is None:
        return DXGI_ERROR_UNSUPPORTED
    if p_level:
        emu.put_u32(p_level, level)
    device = D3D11Device(emu, level, flags) if p_device or p_context else None
    if p_device:
        emu.put_ptr(p_device, device.address)
    if p_context:
        device.GetImmediateContext(emu, p_context)
    return S_OK


FAKE_MODULES["D3D10_1.DLL"] = {"D3D10CreateDevice1": (D3D10CreateDevice1, 7)}
FAKE_MODULES["D3D11.DLL"] = {"D3D11CreateDevice": (D3D11CreateDevice, 10)}
FAKE_MODULE_FIRST_IN["D3D10_1.DLL"] = FAKE_MODULE_FIRST_IN["D3D11.DLL"] = (6, 1)
