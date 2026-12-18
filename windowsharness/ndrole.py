"""RPCRT4's proxies and stubs for COM interfaces: what a proxy/stub DLL that MIDL generated hands the run-time, and the
interpreter that runs its object procedures on both sides. OLE (the program's own OLE32) marshals an interface to
another process with them: it reads Interface\\{iid}\\ProxyStubClsid32, gets that class's IPSFactoryBuffer from the
DLL's DllGetClassObject, which calls NdrDllGetClassObject here, and asks it for a proxy (CreateProxy) in the client and
a stub (CreateStub) in the server, joined by OLE's IRpcChannelBuffer.

The parts follow Microsoft's rpcproxy.h structures and Wine's dlls/rpcrt4 (cpsf.c, cproxy.c, cstub.c, ndr_stubless.c,
ndr_ole.c), which implements them after the native DLL:
- NdrDllGetClassObject: the DLL's CStdPSFactoryBuffer is set up over its ProxyFileInfo list (the IPSFactoryBuffer
  vtable here) and answers for its class.
- CreateProxy (Wine's StdProxy_Construct): a StdProxyImpl whose interface vtable is the ProxyFileInfo's
  CInterfaceProxyVtbl. With TableVersion 2 the table starts with its MIDL_STUBLESS_PROXY_INFO, and its -1 entries are
  stubless methods: they become ObjectStublessClient<n> thunks, which interpret the method's procedure.
- CreateStub (CStdStubBuffer_Construct): a CStdStubBuffer whose IRpcStubBuffer vtable is the CInterfaceStubVtbl's,
  filled with the CStdStubBuffer_* functions. Invoke calls the interface's dispatch table, or with none interprets the
  procedure from the MIDL_SERVER_INFO (NdrStubCall2), calling the object's method or the procedure's thunk.
- Object procedures (Oi_OBJECT_PROC) go through the proxy's channel: NdrProxyInitialize, GetBuffer, SendReceive and
  FreeBuffer on the client; NdrStubInitialize and the channel's GetBuffer on the server. Interface pointers (FC_IP) are
  marshalled by OLE's CoMarshalInterface and CoUnmarshalInterface (ndr.Engine.marshal_ip).

Only the old (/Oi) parameter format is interpreted (what the Outlook 97 CD's OLE32 has); an -Oicf procedure stops with
an EmuError naming it. Delegated interfaces (pDelegatedIIDs) aren't supported either."""

from __future__ import annotations

import struct
from typing import List, Optional

from .emu import EmuError, Redirect
from .winapi import HANDLERS

S_OK, E_NOINTERFACE = 0, 0x80004002
CLASS_E_CLASSNOTAVAILABLE = 0x80040111
RPC_E_UNEXPECTED = 0x8001FFFF
RPC_E_DISCONNECTED = 0x80010108
CO_E_OBJNOTCONNECTED = 0x800401FD
RPC_S_CALL_FAILED = 1726
RPC_X_BAD_STUB_DATA = 1783
RPC_FLAGS_VALID_BIT = 0x8000
MSHLFLAGS_NORMAL = 0
NDR_LOCAL_DATA_REPRESENTATION = 0x10

IID_IUNKNOWN = bytes(8) + bytes.fromhex("c000000000000046")
IID_IPSFACTORYBUFFER = bytes.fromhex("d069f5d53b591a10b56908002b2dbf7a")  # {D5F569D0-593B-101A-B569-08002B2DBF7A}
IID_IRPCPROXYBUFFER = bytes.fromhex("346af5d53b591a10b56908002b2dbf7a")  # {D5F56A34-593B-101A-B569-08002B2DBF7A}
IID_IRPCSTUBBUFFER = bytes.fromhex("fc6af5d53b591a10b56908002b2dbf7a")  # {D5F56AFC-593B-101A-B569-08002B2DBF7A}

# Oi_flags of a procedure header
Oi_FULL_PTR_USED, Oi_RPCSS_ALLOC_USED, Oi_OBJECT_PROC, Oi_HAS_RPCFLAGS = 0x01, 0x02, 0x04, 0x08
# MIDL_STUB_DESC.Version from which procedures are -Oicf (Wine's is_oicf_stubdesc)
OICF_VERSION = 0x50002

# CStdPSFactoryBuffer (rpcproxy.h): lpVtbl, RefCount, pProxyFileList
PSF_VTBL, PSF_REFS, PSF_FILES = 0, 4, 8
# ProxyFileInfo: pProxyVtblList, pStubVtblList, pNamesArray, pDelegatedIIDs, pIIDLookupRtn, TableSize, TableVersion
PFI_PROXIES, PFI_STUBS, PFI_NAMES, PFI_DELEGATED, PFI_LOOKUP, PFI_SIZE, PFI_VERSION = 0, 4, 8, 0x0C, 0x10, 0x14, 0x16
# CInterfaceStubVtbl: the header (piid, pServerInfo, DispatchTableCount, pDispatchTable), then IRpcStubBufferVtbl
STUB_HEADER = 0x10
# StdProxyImpl (Wine's cpsf.h): the IRpcProxyBuffer vtable, then PVtbl (the interface pointer callers get), RefCount,
# piid, pUnkOuter, base_object, base_proxy, name, pPSFactory, pChannel
PROXY_VTBL, PROXY_PVTBL, PROXY_REFS, PROXY_IID, PROXY_OUTER, PROXY_NAME, PROXY_PSF, PROXY_CHANNEL = (
    0, 4, 8, 0x0C, 0x10, 0x1C, 0x20, 0x24)
PROXY_SIZE = 0x28
# CStdStubBuffer (rpcproxy.h): lpVtbl, RefCount, pvServerObject, pCallFactoryVtbl, pAsyncIID, pPSFactory
STUB_VTBL, STUB_REFS, STUB_SERVER, STUB_PSF = 0, 4, 8, 0x14
STUB_SIZE = 0x18
# RPC_MESSAGE, and RPCOLEMESSAGE laid out the same: Handle (reserved1), DataRepresentation, Buffer, BufferLength
# (cbBuffer), ProcNum (iMethod), TransferSyntax, RpcInterfaceInformation, ReservedForRuntime, ManagerEpv,
# ImportContext (reserved2[5]), RpcFlags
MSG_BUFFER, MSG_LENGTH, MSG_PROCNUM, MSG_INTERFACE, MSG_FLAGS = 0x08, 0x0C, 0x10, 0x18, 0x28
RPC_MESSAGE_SIZE = 0x2C

# IRpcChannelBuffer's methods, after IUnknown's three
CH_GETBUFFER, CH_SENDRECEIVE, CH_FREEBUFFER, CH_GETDESTCTX = 3, 4, 5, 6

# the vtables RPCRT4 itself supplies, in order, with each method's stdcall argument count (this included)
PSFACTORY_METHODS = [("QueryInterface", 3), ("AddRef", 1), ("Release", 1), ("CreateProxy", 5), ("CreateStub", 4)]
PROXYBUFFER_METHODS = [("QueryInterface", 3), ("AddRef", 1), ("Release", 1), ("Connect", 2), ("Disconnect", 1)]
STUBBUFFER_FUNCTIONS = ["CStdStubBuffer_QueryInterface", "CStdStubBuffer_AddRef", None, "CStdStubBuffer_Connect",
                        "CStdStubBuffer_Disconnect", "CStdStubBuffer_Invoke", "CStdStubBuffer_IsIIDSupported",
                        "CStdStubBuffer_CountRefs", "CStdStubBuffer_DebugServerQueryInterface",
                        "CStdStubBuffer_DebugServerRelease"]


class Raised(Exception):
    """RpcRaiseException inside the run-time: the status the stub's or proxy's exception handler gets."""

    def __init__(self, status: int):
        super().__init__(f"0x{status & 0xFFFFFFFF:08X}")
        self.status = status & 0xFFFFFFFF


def failed(hr: int) -> bool:
    return bool(hr & 0x80000000)


def hresult_from_win32(code: int) -> int:
    return code if code <= 0 or failed(code) else (code & 0xFFFF) | 0x80070000


def error_hresult(code: int) -> int:
    """What NdrProxyErrorHandler and CStdStubBuffer_Invoke make of an exception code: an HRESULT as it is, a Win32
    status as HRESULT_FROM_WIN32."""
    return code if failed(code) else hresult_from_win32(code)


# ----- the program's OLE, which RPCRT4 calls -------------------------------------------------------------------------


def ole32(emu, name: str) -> int:
    """An export of the program's OLE32, as RPCRT4 gets it (Wine's rpcrt4 imports OLE32)."""
    module = emu.module_named("OLE32.DLL")
    address = module.exports.get(name) if module is not None else None
    if not address:
        raise EmuError("rpc", f"RPCRT4 needs OLE32!{name}, and the program has no OLE32 loaded", 0)
    return address


def vcall(emu, obj: int, slot: int, *args: int) -> int:
    return emu.call(emu.u32(emu.u32(obj) + 4 * slot), obj, *args) & 0xFFFFFFFF


def same_guid(emu, p: int, guid: bytes) -> bool:
    return bool(p) and bytes(emu.read(p, 16)) == guid


class Ole:
    """The OLE side of one call's interface pointers (ndr.Engine.ole): CoMarshalInterface into a stream, and
    CoUnmarshalInterface from one, with the stub message's destination context (Wine's ndr_ole.c)."""

    def __init__(self, emu, client: bool, dest: int = 0, dest_context: int = 0):
        self.emu, self.client, self.dest, self.dest_context = emu, client, dest, dest_context

    def _stream(self, data: bytes):
        from .mapistore import Stream

        return Stream(self.emu, None, 0, data, True)

    def size_max(self, iid: bytes, unknown: int) -> int:
        emu = self.emu
        out = emu.alloc(4)
        hr = emu.call(ole32(emu, "CoGetMarshalSizeMax"), out, emu.alloc_bytes(iid), unknown, self.dest,
                      self.dest_context, MSHLFLAGS_NORMAL) & 0xFFFFFFFF
        return emu.u32(out) if not failed(hr) else 0

    def marshal(self, iid: bytes, unknown: int) -> bytes:
        emu = self.emu
        stream = self._stream(b"")
        hr = emu.call(ole32(emu, "CoMarshalInterface"), stream.address, emu.alloc_bytes(iid), unknown, self.dest,
                      self.dest_context, MSHLFLAGS_NORMAL) & 0xFFFFFFFF
        emu.events.append(("CoMarshalInterface", _guid(iid), hex(hr)))
        if failed(hr):
            raise Raised(hr)
        return bytes(stream.data)

    def unmarshal(self, iid: bytes, data: bytes) -> int:
        """CoUnmarshalInterface for the interface the format names. Wine's NdrInterfacePointerUnmarshall asks for
        IID_NULL (the interface in the OBJREF); the Outlook 97 CD's OLE32 always asks for an interface itself (its
        CoUnmarshalInterface callers at 0x19E3C514, 0x19E3C9B3 and others), and for IID_NULL its standard unmarshal
        gives S_OK and no pointer."""
        emu = self.emu
        if not data:
            return 0
        out = emu.alloc(4)
        hr = emu.call(ole32(emu, "CoUnmarshalInterface"), self._stream(data).address, emu.alloc_bytes(iid),
                      out) & 0xFFFFFFFF
        emu.events.append(("CoUnmarshalInterface", hex(hr)))
        if failed(hr):
            raise Raised(hr)
        return emu.u32(out)

    def release(self, unknown: int) -> None:
        vcall(self.emu, unknown, 2)


def _guid(raw: bytes) -> str:
    from .mapi import guid_text

    return guid_text(raw)


# ----- vtables of RPCRT4's own objects --------------------------------------------------------------------------------


def _vtable(emu, name: str, methods, handlers) -> int:
    """A vtable of stubs that call `handlers[method]` (emu, this, *args), made once per emulator; its address is kept in
    emu.state, so a snapshot's restore keeps the two in step (as mapi.vtable)."""
    tables = emu.state.setdefault("ndrole_vtables", {})
    if name not in tables:
        slots = emu.__dict__.setdefault("_ndrole_slots", {})
        if name not in slots:
            slots[name] = [emu.add_stub("RPCRT4", f"{name}_{method}", handlers[method], nargs)
                           for method, nargs in methods]
        tables[name] = emu.alloc_bytes(struct.pack(f"<{len(slots[name])}I", *slots[name]))
    return tables[name]


def stubless_thunk(emu, index: int) -> int:
    """ObjectStublessClient<index>: interprets method `index` of the proxy it is called on (Wine's thunks.c)."""
    thunks = emu.__dict__.setdefault("_stubless_thunks", {})
    if index not in thunks:
        thunks[index] = emu.add_stub("RPCRT4", f"ObjectStublessClient{index}",
                                     lambda emu, argp: _stubless_client(emu, index, argp), None)
    return thunks[index]


# ----- the factory: NdrDllGetClassObject and IPSFactoryBuffer (Wine's cpsf.c) --------------------------------------


def _find_proxy_info(emu, file_list: int, p_iid: int):
    """(ProxyFileInfo, index) of the interface, from each file's IID lookup routine, or None."""
    index = emu.alloc(4)
    at = file_list
    while emu.u32(at):
        info = emu.u32(at)
        if emu.call(emu.u32(info + PFI_LOOKUP), p_iid, index) & 0xFFFFFFFF:
            return info, emu.u32(index)
        at += 4
    return None


def _init_psfactory(emu, psf: int, file_list: int) -> None:
    """The factory's vtable, and each stub vtable's empty IRpcStubBuffer slots filled with the CStdStubBuffer_*
    functions (Wine's init_psfactory)."""
    emu.put_u32(psf + PSF_VTBL, _vtable(emu, "CStdPSFactory", PSFACTORY_METHODS, _PSFACTORY))
    emu.put_u32(psf + PSF_REFS, 0)
    emu.put_u32(psf + PSF_FILES, file_list)
    at = file_list
    while emu.u32(at):
        info = emu.u32(at)
        if emu.u32(info + PFI_DELEGATED):
            raise EmuError("rpc", "a proxy file with delegated interfaces isn't supported", 0)
        stubs = emu.u32(info + PFI_STUBS)
        for j in range(struct.unpack("<H", emu.read(info + PFI_SIZE, 2))[0]):
            vtbl = emu.u32(stubs + 4 * j) + STUB_HEADER
            for k, name in enumerate(STUBBUFFER_FUNCTIONS):
                if name and not emu.u32(vtbl + 4 * k):
                    emu.put_u32(vtbl + 4 * k, _rpcrt4_function(emu, name))
        at += 4


def _rpcrt4_function(emu, name: str) -> int:
    """The address of one of RPCRT4's exports, for a table RPCRT4 fills itself."""
    functions = emu.__dict__.setdefault("_ndrole_functions", {})
    if name not in functions:
        fn, nargs = HANDLERS[name]
        functions[name] = emu.add_stub("RPCRT4", name, fn, nargs)
    return functions[name]


def NdrDllGetClassObject(emu, p_clsid, p_iid, ppv, file_list, p_own_clsid, psf):
    emu.put_u32(ppv, 0)
    if not emu.u32(psf + PSF_VTBL):
        _init_psfactory(emu, psf, file_list)
    if p_own_clsid and bytes(emu.read(p_clsid, 16)) == bytes(emu.read(p_own_clsid, 16)):
        return vcall(emu, psf, 0, p_iid, ppv)
    if _find_proxy_info(emu, file_list, p_clsid) is not None:  # a DLL that uses an interface's IID as the class
        return vcall(emu, psf, 0, p_iid, ppv)
    return CLASS_E_CLASSNOTAVAILABLE


def NdrDllCanUnloadNow(emu, psf):
    return 1 if emu.u32(psf + PSF_REFS) else S_OK  # S_FALSE while it is in use


def _psf_query_interface(emu, this, p_iid, ppv):
    if same_guid(emu, p_iid, IID_IUNKNOWN) or same_guid(emu, p_iid, IID_IPSFACTORYBUFFER):
        emu.put_u32(ppv, this)
        emu.put_u32(this + PSF_REFS, emu.u32(this + PSF_REFS) + 1)
        return S_OK
    return E_NOINTERFACE


def _psf_add_ref(emu, this):
    refs = (emu.u32(this + PSF_REFS) + 1) & 0xFFFFFFFF
    emu.put_u32(this + PSF_REFS, refs)
    return refs


def _psf_release(emu, this):
    refs = (emu.u32(this + PSF_REFS) - 1) & 0xFFFFFFFF
    emu.put_u32(this + PSF_REFS, refs)
    return refs


def _psf_create_proxy(emu, this, outer, p_iid, pp_proxy, ppv):
    """Wine's StdProxy_Construct."""
    found = _find_proxy_info(emu, emu.u32(this + PSF_FILES), p_iid)
    if found is None:
        return E_NOINTERFACE
    info, index = found
    if emu.u32(info + PFI_DELEGATED) and emu.u32(emu.u32(info + PFI_DELEGATED) + 4 * index):
        raise EmuError("rpc", "a delegated interface's proxy isn't supported", 0)
    vtbl = emu.u32(emu.u32(info + PFI_PROXIES) + 4 * index)
    if struct.unpack("<H", emu.read(info + PFI_VERSION, 2))[0] > 1:  # stubless: the proxy info comes first
        vtbl += 4
        count = emu.u32(emu.u32(emu.u32(info + PFI_STUBS) + 4 * index) + 8)  # the stub header's DispatchTableCount
        for i in range(3, count):
            entry = vtbl + 4 + 4 * i
            if emu.u32(entry) == 0xFFFFFFFF:
                emu.put_u32(entry, stubless_thunk(emu, i))
    p_proxy_iid = emu.u32(vtbl)
    if bytes(emu.read(p_proxy_iid, 16)) != bytes(emu.read(p_iid, 16)):
        return RPC_E_UNEXPECTED
    proxy = emu.alloc(PROXY_SIZE)
    emu.put_u32(proxy + PROXY_VTBL, _vtable(emu, "StdProxy", PROXYBUFFER_METHODS, _PROXYBUFFER))
    emu.put_u32(proxy + PROXY_PVTBL, vtbl + 4)
    emu.put_u32(proxy + PROXY_REFS, 1)  # one reference for the proxy
    emu.put_u32(proxy + PROXY_IID, p_proxy_iid)
    emu.put_u32(proxy + PROXY_OUTER, outer or proxy)
    emu.put_u32(proxy + PROXY_NAME, emu.u32(emu.u32(info + PFI_NAMES) + 4 * index))
    emu.put_u32(proxy + PROXY_PSF, this)
    emu.put_u32(pp_proxy, proxy)
    emu.put_u32(ppv, proxy + PROXY_PVTBL)
    vcall(emu, proxy + PROXY_PVTBL, 1)  # IUnknown_AddRef_Proxy: the outer object's AddRef
    vcall(emu, this, 1)
    emu.events.append(("CreateProxy", _guid(bytes(emu.read(p_iid, 16)))))
    return S_OK


def _psf_create_stub(emu, this, p_iid, server, pp_stub):
    """Wine's CStdStubBuffer_Construct."""
    found = _find_proxy_info(emu, emu.u32(this + PSF_FILES), p_iid)
    if found is None:
        return E_NOINTERFACE
    info, index = found
    if emu.u32(info + PFI_DELEGATED) and emu.u32(emu.u32(info + PFI_DELEGATED) + 4 * index):
        raise EmuError("rpc", "a delegated interface's stub isn't supported", 0)
    vtbl = emu.u32(emu.u32(info + PFI_STUBS) + 4 * index)
    if bytes(emu.read(emu.u32(vtbl), 16)) != bytes(emu.read(p_iid, 16)):
        return RPC_E_UNEXPECTED
    out = emu.alloc(4)
    hr = vcall(emu, server, 0, p_iid, out)
    if failed(hr):
        return hr
    stub = emu.alloc(STUB_SIZE)
    emu.put_u32(stub + STUB_VTBL, vtbl + STUB_HEADER)
    emu.put_u32(stub + STUB_REFS, 1)
    emu.put_u32(stub + STUB_SERVER, emu.u32(out))
    emu.put_u32(stub + STUB_PSF, this)
    emu.put_u32(pp_stub, stub)
    vcall(emu, this, 1)
    emu.events.append(("CreateStub", _guid(bytes(emu.read(p_iid, 16)))))
    return S_OK


_PSFACTORY = {"QueryInterface": _psf_query_interface, "AddRef": _psf_add_ref, "Release": _psf_release,
              "CreateProxy": _psf_create_proxy, "CreateStub": _psf_create_stub}


# ----- the proxy: IRpcProxyBuffer and IUnknown on the interface (Wine's cproxy.c) ------------------------------------


def _proxy_query_interface(emu, this, p_iid, ppv):
    """IRpcProxyBuffer::QueryInterface. The interface pointer it gives is AddRef'd through itself, that is on the outer
    object, as COM's QueryInterface rules have it: the Outlook 97 CD's OLE32 finds a proxy manager's interface by
    asking each proxy buffer for it (0x19E17500) and, when its caller wants no pointer, releases what it got through
    the interface pointer (0x19E16AB4). Wine's StdProxy_QueryInterface counts it on the proxy buffer instead, which its
    own OLE32 never asks for. IRpcProxyBuffer itself is counted on the proxy buffer."""
    if same_guid(emu, p_iid, IID_IUNKNOWN) or same_guid(emu, p_iid, bytes(emu.read(emu.u32(this + PROXY_IID), 16))):
        emu.put_u32(ppv, this + PROXY_PVTBL)
        vcall(emu, this + PROXY_PVTBL, 1)
        return S_OK
    if same_guid(emu, p_iid, IID_IRPCPROXYBUFFER):
        emu.put_u32(ppv, this)
        emu.put_u32(this + PROXY_REFS, emu.u32(this + PROXY_REFS) + 1)
        return S_OK
    return E_NOINTERFACE


def _proxy_add_ref(emu, this):
    refs = (emu.u32(this + PROXY_REFS) + 1) & 0xFFFFFFFF
    emu.put_u32(this + PROXY_REFS, refs)
    return refs


def _proxy_release(emu, this):
    refs = (emu.u32(this + PROXY_REFS) - 1) & 0xFFFFFFFF
    emu.put_u32(this + PROXY_REFS, refs)
    if not refs:
        if emu.u32(this + PROXY_CHANNEL):
            vcall(emu, this, 4)  # Disconnect
        vcall(emu, emu.u32(this + PROXY_PSF), 2)
    return refs


def _proxy_connect(emu, this, channel):
    emu.put_u32(this + PROXY_CHANNEL, channel)
    vcall(emu, channel, 1)
    return S_OK


def _proxy_disconnect(emu, this):
    channel = emu.u32(this + PROXY_CHANNEL)
    if channel:
        vcall(emu, channel, 2)
    emu.put_u32(this + PROXY_CHANNEL, 0)
    return 0


_PROXYBUFFER = {"QueryInterface": _proxy_query_interface, "AddRef": _proxy_add_ref, "Release": _proxy_release,
                "Connect": _proxy_connect, "Disconnect": _proxy_disconnect}


def _outer(emu, iface: int) -> int:
    return emu.u32(iface - PROXY_PVTBL + PROXY_OUTER)


def IUnknown_QueryInterface_Proxy(emu, iface, p_iid, ppv):
    return vcall(emu, _outer(emu, iface), 0, p_iid, ppv)


def IUnknown_AddRef_Proxy(emu, iface):
    return vcall(emu, _outer(emu, iface), 1)


def IUnknown_Release_Proxy(emu, iface):
    return vcall(emu, _outer(emu, iface), 2)


# ----- the stub: CStdStubBuffer (Wine's cstub.c) -------------------------------------------------------------------


def _stub_header(emu, stub: int) -> int:
    return emu.u32(stub + STUB_VTBL) - STUB_HEADER


def CStdStubBuffer_QueryInterface(emu, this, p_iid, ppv):
    if same_guid(emu, p_iid, IID_IUNKNOWN) or same_guid(emu, p_iid, IID_IRPCSTUBBUFFER):
        vcall(emu, this, 1)
        emu.put_u32(ppv, this)
        return S_OK
    emu.put_u32(ppv, 0)
    return E_NOINTERFACE


def CStdStubBuffer_AddRef(emu, this):
    refs = (emu.u32(this + STUB_REFS) + 1) & 0xFFFFFFFF
    emu.put_u32(this + STUB_REFS, refs)
    return refs


def NdrCStdStubBuffer_Release(emu, this, psf):
    refs = (emu.u32(this + STUB_REFS) - 1) & 0xFFFFFFFF
    emu.put_u32(this + STUB_REFS, refs)
    if not refs:
        vcall(emu, this, 4)  # Disconnect
        vcall(emu, psf, 2)
    return refs


def CStdStubBuffer_Connect(emu, this, server):
    out = emu.alloc(4)
    hr = vcall(emu, server, 0, emu.u32(_stub_header(emu, this)), out)
    old = emu.u32(this + STUB_SERVER)
    emu.put_u32(this + STUB_SERVER, emu.u32(out))
    if old:
        vcall(emu, old, 2)
    return hr


def CStdStubBuffer_Disconnect(emu, this):
    old = emu.u32(this + STUB_SERVER)
    emu.put_u32(this + STUB_SERVER, 0)
    if old:
        vcall(emu, old, 2)
    return 0


def CStdStubBuffer_Invoke(emu, this, message, channel):
    """The interface's dispatch table entry for the method, or with no table the interpreter (NdrStubCall2). A status
    the call raised is returned as an HRESULT."""
    header = _stub_header(emu, this)
    phase = emu.alloc(4)
    try:
        table = emu.u32(header + 0x0C)
        if table:
            emu.call(emu.u32(table + 4 * emu.u32(message + MSG_PROCNUM)), this, channel, message, phase)
        else:
            stub_call(emu, this, channel, message)
    except Raised as raised:
        emu.events.append(("StubFailed", hex(raised.status)))
        return error_hresult(raised.status)
    return S_OK


def CStdStubBuffer_IsIIDSupported(emu, this, p_iid):
    return this if same_guid(emu, p_iid, bytes(emu.read(emu.u32(_stub_header(emu, this)), 16))) else 0


def CStdStubBuffer_CountRefs(emu, this):
    return emu.u32(this + STUB_REFS)


def CStdStubBuffer_DebugServerQueryInterface(emu, this, ppv):
    return S_OK


def CStdStubBuffer_DebugServerRelease(emu, this, pv):
    return 0


def NdrOleAllocate(emu, size):
    return emu.call(ole32(emu, "CoTaskMemAlloc"), size)


def NdrOleFree(emu, p):
    emu.call(ole32(emu, "CoTaskMemFree"), p)
    return 0


# ----- object procedures ----------------------------------------------------------------------------------------------
# A procedure's header (Microsoft's "Procedure Format String Header"): handle_type, Oi_flags, rpc_flags<4> if
# Oi_HAS_RPCFLAGS, proc_num<2>, stack_size<2>. An object procedure's stack starts with This; stack_size counts it and
# the return value. The old (/Oi) parameters follow: FC_IN_PARAM_BASETYPE and FC_RETURN_PARAM_BASETYPE with the base
# type, the others with the stack size in words and the type's offset (Wine's convert_old_args).


class Param:
    def __init__(self, at: int, direction: int, base: Optional[int], offset: int = 0):
        from . import ndr

        self.at, self.base, self.offset = at, base, offset
        self.is_in = direction in (ndr.FC_IN_PARAM_BASETYPE, ndr.FC_IN_PARAM, ndr.FC_IN_PARAM_NO_FREE_INST,
                                   ndr.FC_IN_OUT_PARAM)
        self.is_out = direction in (ndr.FC_IN_OUT_PARAM, ndr.FC_OUT_PARAM, ndr.FC_RETURN_PARAM,
                                    ndr.FC_RETURN_PARAM_BASETYPE)
        self.is_return = direction in (ndr.FC_RETURN_PARAM, ndr.FC_RETURN_PARAM_BASETYPE)
        # Wine's convert_old_args: [in] and [in, out] are freed by the stub after the call. An [out] one is too
        # here: the stub holds what the server returned, and once it is marshalled the stub releases it, as COM's
        # reference counting rules make the caller of a method release an [out] interface pointer.
        self.must_free = direction in (ndr.FC_IN_PARAM, ndr.FC_IN_OUT_PARAM, ndr.FC_OUT_PARAM)


def _header(emu, proc: int):
    handle_type, flags = emu.read(proc, 2)
    at = proc + 2 + (4 if flags & Oi_HAS_RPCFLAGS else 0)
    procnum, stack_size = struct.unpack("<HH", emu.read(at, 4))
    return handle_type, flags, procnum, stack_size, at + 4


def _old_params(emu, p: int, stack_size: int, object_proc: bool) -> List[Param]:
    from . import ndr

    out, at = [], 4 if object_proc else 0
    while at < stack_size:
        direction = emu.read(p, 1)[0]
        if direction in (ndr.FC_IN_PARAM_BASETYPE, ndr.FC_RETURN_PARAM_BASETYPE):
            base = emu.read(p + 1, 1)[0]
            out.append(Param(at, direction, base))
            at += 8 if base in (ndr.FC_HYPER, ndr.FC_DOUBLE) else 4
            p += 2
        elif direction in (ndr.FC_IN_PARAM, ndr.FC_IN_PARAM_NO_FREE_INST, ndr.FC_IN_OUT_PARAM, ndr.FC_OUT_PARAM,
                           ndr.FC_RETURN_PARAM):
            words, offset = emu.read(p + 1, 1)[0], struct.unpack("<H", emu.read(p + 2, 2))[0]
            out.append(Param(at, direction, None, offset))
            at += 4 * words
            p += 4
        else:
            raise Raised(RPC_X_BAD_STUB_DATA)
    return out


def _check_old_format(emu, desc: int, proc: int) -> None:
    if emu.u32(desc + 0x28) >= OICF_VERSION:  # MIDL_STUB_DESC.Version
        raise EmuError("rpc", f"the -Oicf procedure at 0x{proc:08X} isn't interpreted", proc)


def _by_value(engine, off: int) -> bool:
    """A struct is on the stack itself (Wine's is_by_value); other types are passed by their address."""
    from . import ndr

    return engine.fc(off) in (ndr.FC_STRUCT, ndr.FC_PSTRUCT, ndr.FC_CSTRUCT, ndr.FC_CPSTRUCT, ndr.FC_CVSTRUCT,
                              ndr.FC_BOGUS_STRUCT)


def _by_address(engine, off: int) -> bool:
    """An array or string: the stack holds its address, and the engine is given the array itself."""
    from . import ndr

    return engine.fc(off) in (ndr.FC_C_CSTRING, ndr.FC_C_WSTRING, ndr.FC_CARRAY, ndr.FC_CVARRAY, ndr.FC_SMFARRAY,
                              ndr.FC_LGFARRAY, ndr.FC_BOGUS_ARRAY, ndr.FC_SMVARRAY, ndr.FC_LGVARRAY)


def _top(engine, param: Param, slot: int) -> int:
    """Where the engine finds a parameter: a pointer or interface pointer in its stack slot (the engine follows it), a
    struct in the slot itself, an array where the slot points (Wine's call_marshaller)."""
    return engine.emu.u32(slot) if _by_address(engine, param.offset) else slot


def _arg_size(engine, off: int) -> int:
    """Wine's calc_arg_size: what an [out] parameter's pointer is given to point to."""
    from . import ndr

    fc = engine.fc(off)
    if fc == ndr.FC_RP:
        if engine.fc(off + 1) & ndr.FC_SIMPLE_POINTER:
            return ndr.size_of(engine.fc(off + 2))
        return _arg_size(engine, engine.target(off + 2))
    return engine.memory_size(off)


class _Message:
    """A stub message in the process's memory: MIDL_STUB_MESSAGE's fields that MIDL-generated code reads (StackTop
    for a [call_as] thunk) and RPCRT4's own state for the call."""

    def __init__(self, emu, rpc_msg: int, desc: int, client: bool):
        from . import ndr

        self.emu, self.rpc_msg, self.desc = emu, rpc_msg, desc
        self.address = emu.alloc(0x100)
        for field, value in ((ndr.SM_RPCMSG, rpc_msg), (0x20, int(client)), (ndr.SM_ALLOCATE, emu.u32(desc + 4)),
                             (ndr.SM_FREE, emu.u32(desc + 8)), (ndr.SM_DESC, desc)):
            emu.put_u32(self.address + field, value)
        self.channel = 0
        self.dest, self.dest_context = 0, 0
        self.buffer_valid = False

    def set_stack(self, stack: int) -> None:
        from . import ndr

        self.emu.put_u32(self.address + ndr.SM_STACKTOP, stack)

    def engine(self, stack: int, client: bool):
        from . import ndr

        engine = ndr.Engine(self.emu, self.desc, stack)
        engine.ole = Ole(self.emu, client, self.dest, self.dest_context)
        return engine


def _writer_at(emu, address: int):
    """A Writer whose alignment is that of `address` (NDR aligns by the buffer's address: ndr._marshalling)."""
    from . import ndr

    w = ndr.Writer()
    w.data = bytearray(address - (address & ~7))
    return w


def _reader_at(emu, address: int, length: int):
    from . import ndr

    start = address & ~7
    r = ndr.Reader(bytes(emu.read(start, address - start + length)))
    r.at = address - start
    return r


def _marshal_params(engine, w, params: List[Param], stack: int, which) -> None:
    for param in params:
        if not which(param):
            continue
        slot = stack + param.at
        if param.base is not None:
            if param.base != 0x0F:  # FC_IGNORE
                from . import ndr

                w.put(param.base, struct.unpack("<" + ndr.BASE[param.base], engine.emu.read(slot, ndr.size_of(
                    param.base)))[0])
        else:
            engine.marshal(w, param.offset, _top(engine, param, slot))
    engine.flush(w)


def _get_destination(emu, message: _Message) -> None:
    dest, context = emu.alloc(4), emu.alloc(4)
    vcall(emu, message.channel, CH_GETDESTCTX, dest, context)
    message.dest, message.dest_context = emu.u32(dest), emu.u32(context)


def object_client_call(emu, desc: int, proc: int, stack: int) -> int:
    """An object procedure's proxy (NdrClientCall for an Oi_OBJECT_PROC, and ObjectStublessClient<n>): the call goes
    through the proxy's channel, and the result is the method's HRESULT, or the status the call failed with
    (NdrProxyErrorHandler), with its [out] parameters cleared. Wine's NdrpClientCall2 and ndr_client_call."""
    _check_old_format(emu, desc, proc)
    handle_type, flags, procnum, stack_size, p = _header(emu, proc)
    params = _old_params(emu, p, stack_size, True)
    this = emu.u32(stack)
    proxy = this - PROXY_PVTBL
    rpc_msg = emu.alloc(RPC_MESSAGE_SIZE)
    message = _Message(emu, rpc_msg, desc, True)
    result = emu.alloc(8)
    engine = None
    try:
        # NdrProxyInitialize: NdrClientInitializeNew, then the proxy's channel and its destination context
        emu.put_u32(rpc_msg + MSG_PROCNUM, procnum | RPC_FLAGS_VALID_BIT)
        emu.put_u32(rpc_msg + MSG_INTERFACE, emu.u32(desc))
        emu.put_u32(rpc_msg + 4, NDR_LOCAL_DATA_REPRESENTATION)
        if flags & Oi_HAS_RPCFLAGS:
            emu.put_u32(rpc_msg + MSG_FLAGS, emu.u32(proc + 2))
        message.channel = emu.u32(proxy + PROXY_CHANNEL)
        if not message.channel:
            raise Raised(CO_E_OBJNOTCONNECTED)
        vcall(emu, message.channel, 1)
        _get_destination(emu, message)
        message.set_stack(stack)
        try:
            engine = message.engine(stack, True)
            # INITOUT: [out] parameters are zeroed
            for param in params:
                if param.is_out and not param.is_in and not param.is_return and param.base is None and \
                        not _by_value(engine, param.offset) and emu.u32(stack + param.at):
                    emu.write(emu.u32(stack + param.at), bytes(_arg_size(engine, param.offset)))
            # CALCSIZE
            engine.sizing = True
            sizer = _writer_at(emu, 0)
            _marshal_params(engine, sizer, params, stack, lambda param: param.is_in)
            engine.sizing = False
            engine.deferred = []
            length = len(sizer.data) + 8
            # GETBUFFER: NdrProxyGetBuffer
            emu.put_u32(rpc_msg + MSG_LENGTH, length)
            hr = vcall(emu, message.channel, CH_GETBUFFER, rpc_msg, emu.u32(proxy + PROXY_IID))
            if failed(hr):
                raise Raised(hr)
            message.buffer_valid = True
            buffer = emu.u32(rpc_msg + MSG_BUFFER)
            # MARSHAL
            w = _writer_at(emu, buffer)
            start = len(w.data)
            w.referent = 0x20000
            _marshal_params(engine, w, params, stack, lambda param: param.is_in)
            body = bytes(w.data[start:])
            if len(body) > length:
                raise Raised(RPC_X_BAD_STUB_DATA)
            emu.write(buffer, body)
            # SENDRECEIVE: NdrProxySendReceive
            emu.put_u32(rpc_msg + MSG_LENGTH, len(body))
            status = emu.alloc(4)
            hr = vcall(emu, message.channel, CH_SENDRECEIVE, rpc_msg, status)
            reply, reply_length = emu.u32(rpc_msg + MSG_BUFFER), emu.u32(rpc_msg + MSG_LENGTH)
            if hr == RPC_S_CALL_FAILED:
                raise Raised(emu.u32(reply))
            if failed(hr):
                raise Raised(hr)
            # UNMARSHAL
            r = _reader_at(emu, reply, reply_length)
            for param in params:
                if not param.is_out:
                    continue
                slot = result if param.is_return else stack + param.at
                if param.base is not None:
                    from . import ndr

                    emu.write(slot, struct.pack("<" + ndr.BASE[param.base], r.get(param.base)))
                elif param.is_return:
                    engine.unmarshal(r, param.offset, slot)
                else:
                    engine.unmarshal(r, param.offset, _top(engine, param, slot))
            while engine.deferred:
                inner, at = engine.deferred.pop(0)
                engine.unmarshal_pointee(r, inner, at)
        finally:
            # NdrProxyFreeBuffer
            if message.buffer_valid:
                vcall(emu, message.channel, CH_FREEBUFFER, rpc_msg)
                message.buffer_valid = False
            vcall(emu, message.channel, 2)
    except (Raised,) + _stub_errors() as error:
        status = _status(error)
        # FREE: the [out] parameters are cleared (NdrClearOutParameters)
        for param in params:
            if param.is_out and not param.is_return and param.base is None and emu.u32(stack + param.at):
                if engine is None:
                    engine = message.engine(stack, True)
                emu.write(emu.u32(stack + param.at), bytes(_arg_size(engine, param.offset)))
        emu.events.append(("ProxyFailed", procnum, hex(status)))
        return error_hresult(status)
    return emu.u32(result)


def _stub_errors():
    from . import ndr, rpcrt4

    return (ndr.StubDataError, rpcrt4.RpcFault)


def _status(error) -> int:
    from . import ndr

    if isinstance(error, Raised):
        return error.status
    if isinstance(error, ndr.StubDataError):
        return RPC_X_BAD_STUB_DATA
    return error.status


def _stubless_client(emu, index: int, argp: int):
    """ObjectStublessClient<index>: the procedure from the MIDL_STUBLESS_PROXY_INFO before the proxy's vtable, called
    with the arguments the caller pushed, which it pops: stack_size counts them, This and the return value (Wine's
    call_stubless_func)."""
    this = emu.u32(argp)
    info = emu.u32(emu.u32(this) - 8)
    proc = emu.u32(info + 4) + struct.unpack("<H", emu.read(emu.u32(info + 8) + 2 * index, 2))[0]
    stack_size = _header(emu, proc)[3]
    hr = object_client_call(emu, emu.u32(info), proc, argp)
    return Redirect(eip=emu.u32(argp - 4), esp=argp - 4 + stack_size, regs={"eax": hr})


def stub_call(emu, this: int, channel: int, rpc_msg: int) -> None:
    """NdrStubCall2 for an object procedure: unmarshal the [in] parameters from the request, call the object's method
    (or the procedure's thunk), and marshal the [out] ones and the result into the channel's reply buffer. Raises
    Raised for a call that fails."""
    from . import ndr

    header = _stub_header(emu, this)
    info = emu.u32(header + 4)  # MIDL_SERVER_INFO: pStubDesc, DispatchTable, ProcString, FmtStringOffset, ThunkTable
    desc = emu.u32(info)
    procnum = emu.u32(rpc_msg + MSG_PROCNUM)
    proc = emu.u32(info + 8) + struct.unpack("<H", emu.read(emu.u32(info + 0x0C) + 2 * procnum, 2))[0]
    _check_old_format(emu, desc, proc)
    handle_type, flags, _, stack_size, p = _header(emu, proc)
    if not flags & Oi_OBJECT_PROC:
        raise EmuError("rpc", f"the stub's procedure at 0x{proc:08X} isn't an object procedure", proc)
    if handle_type == 0:
        raise EmuError("rpc", f"an explicit handle in the object procedure at 0x{proc:08X}", proc)
    if flags & Oi_HAS_RPCFLAGS:
        emu.put_u32(rpc_msg + MSG_FLAGS, emu.u32(proc + 2))
    # NdrStubInitialize: NdrServerInitializeNew, the channel, and its destination context
    message = _Message(emu, rpc_msg, desc, False)
    request, request_length = emu.u32(rpc_msg + MSG_BUFFER), emu.u32(rpc_msg + MSG_LENGTH)
    for field, value in ((ndr.SM_BUFFER, request), (ndr.SM_START, request), (ndr.SM_END, request + request_length),
                         (ndr.SM_LENGTH, request_length)):
        emu.put_u32(message.address + field, value)
    message.channel = channel
    _get_destination(emu, message)
    args = emu.alloc(max(stack_size, 4))
    message.set_stack(args)
    emu.put_u32(args, emu.u32(this + STUB_SERVER))  # This: the server object
    params = _old_params(emu, p, stack_size, True)
    engine = message.engine(args, False)
    try:
        # UNMARSHAL
        r = _reader_at(emu, request, request_length)
        for param in params:
            if not param.is_in:
                continue
            slot = args + param.at
            if param.base is not None:
                emu.write(slot, struct.pack("<" + ndr.BASE[param.base], r.get(param.base)))
            elif _by_address(engine, param.offset):  # the stub gives the server the array in memory of its own
                size = engine.peek_size(r, param.offset)
                emu.put_u32(slot, engine.alloc(size))
                engine.unmarshal(r, param.offset, emu.u32(slot))
            else:
                engine.unmarshal(r, param.offset, slot)
        while engine.deferred:
            inner, at = engine.deferred.pop(0)
            engine.unmarshal_pointee(r, inner, at)
        # INITOUT: an [out] parameter's memory
        allocated = []
        for param in params:
            if param.is_out and not param.is_in and not param.is_return and param.base is None and \
                    not _by_value(engine, param.offset):
                size = _arg_size(engine, param.offset)
                if size:
                    memory = engine.alloc(size)
                    emu.write(memory, bytes(size))
                    emu.put_u32(args + param.at, memory)
                    allocated.append(memory)
        # CALLSERVER
        thunks = emu.u32(info + 0x10)
        thunk = emu.u32(thunks + 4 * procnum) if thunks else 0
        if thunk:
            emu.call(thunk, message.address)
        else:
            method = emu.u32(emu.u32(emu.u32(args)) + 4 * procnum)
            value = emu.call(method, *struct.unpack(f"<{stack_size // 4}I", emu.read(args, stack_size // 4 * 4)))
            ret = next((param for param in params if param.is_return), None)
            if ret is not None:
                emu.put_u32(args + ret.at, value)
        # CALCSIZE, GETBUFFER (NdrStubGetBuffer), MARSHAL
        engine.sizing = True
        sizer = _writer_at(emu, 0)
        _marshal_params(engine, sizer, params, args, lambda param: param.is_out)
        engine.sizing = False
        engine.deferred = []
        length = len(sizer.data) + 8
        emu.put_u32(rpc_msg + MSG_LENGTH, length)
        hr = vcall(emu, channel, CH_GETBUFFER, rpc_msg, emu.u32(header))
        if failed(hr):
            raise Raised(hr)
        buffer = emu.u32(rpc_msg + MSG_BUFFER)
        w = _writer_at(emu, buffer)
        start = len(w.data)
        _marshal_params(engine, w, params, args, lambda param: param.is_out)
        body = bytes(w.data[start:])
        if len(body) > length:
            raise Raised(RPC_X_BAD_STUB_DATA)
        emu.write(buffer, body)
        emu.put_u32(rpc_msg + MSG_LENGTH, len(body))
        # MUSTFREE: what the stub holds is let go of (interface pointers released, NdrInterfacePointerFree)
        for param in params:
            if param.must_free and param.base is None:
                _free_interfaces(engine, param.offset, args + param.at)
        # FREE: the [out] parameters' memory goes back with the stub descriptor's pfnFree (NdrOleFree)
        for memory in allocated:
            if emu.u32(desc + 8):
                emu.call(emu.u32(desc + 8), memory)
    except _stub_errors() as error:
        raise Raised(_status(error))


def _free_interfaces(engine, off: int, slot: int) -> None:
    """Release the interface pointers a parameter holds: an FC_IP in the slot, or one a reference pointer with
    FC_POINTER_DEREF points to (Wine's PointerFree and NdrInterfacePointerFree)."""
    from . import ndr

    emu = engine.emu
    fc = engine.fc(off)
    if fc == ndr.FC_IP:
        if emu.u32(slot):
            engine.ole.release(emu.u32(slot))
    elif engine.is_pointer(off) and engine.fc(off + 1) & ndr.FC_POINTER_DEREF and emu.u32(slot):
        pointee = engine.pointee_type(off)
        if engine.fc(pointee) == ndr.FC_IP and emu.u32(emu.u32(slot)):
            engine.ole.release(emu.u32(emu.u32(slot)))


for _name, _fn, _n in (("NdrDllGetClassObject", NdrDllGetClassObject, 6), ("NdrDllCanUnloadNow", NdrDllCanUnloadNow, 1),
                       ("IUnknown_QueryInterface_Proxy", IUnknown_QueryInterface_Proxy, 3),
                       ("IUnknown_AddRef_Proxy", IUnknown_AddRef_Proxy, 1),
                       ("IUnknown_Release_Proxy", IUnknown_Release_Proxy, 1),
                       ("CStdStubBuffer_QueryInterface", CStdStubBuffer_QueryInterface, 3),
                       ("CStdStubBuffer_AddRef", CStdStubBuffer_AddRef, 1),
                       ("NdrCStdStubBuffer_Release", NdrCStdStubBuffer_Release, 2),
                       ("CStdStubBuffer_Connect", CStdStubBuffer_Connect, 2),
                       ("CStdStubBuffer_Disconnect", CStdStubBuffer_Disconnect, 1),
                       ("CStdStubBuffer_Invoke", CStdStubBuffer_Invoke, 3),
                       ("CStdStubBuffer_IsIIDSupported", CStdStubBuffer_IsIIDSupported, 2),
                       ("CStdStubBuffer_CountRefs", CStdStubBuffer_CountRefs, 1),
                       ("CStdStubBuffer_DebugServerQueryInterface", CStdStubBuffer_DebugServerQueryInterface, 2),
                       ("CStdStubBuffer_DebugServerRelease", CStdStubBuffer_DebugServerRelease, 2),
                       ("NdrOleAllocate", NdrOleAllocate, 1), ("NdrOleFree", NdrOleFree, 1)):
    HANDLERS[_name] = (_fn, _n)
