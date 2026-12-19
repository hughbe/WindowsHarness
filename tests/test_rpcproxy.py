"""RPCRT4's proxy and stub engine for COM interfaces (ndrole.py): a proxy/stub DLL's factory from its ProxyFileInfo, a
stubless proxy's call marshalled through its channel, a stub's call dispatched to the object, interface pointers
(FC_IP), an object procedure with an [out] interface pointer, OLE's interface keys in Windows' registry,
RpcSmDestroyClientContext, and on Windows 95 Outlook's object model used from another process through the CD's OLE32.

The proxy/stub "DLL" here is built in memory as MIDL lays one out (rpcproxy.h): ITest, an interface of IUnknown and
two methods, Add([in] long, [in] long, [out] long *) and Get([in] REFIID, [out, iid_is(riid)] IUnknown **), with /Oi
object procedures. The channel joins the proxy to the stub in one process, as OLE's channel does across two."""

import struct

import pytest

from windowsharness import mapi, ndr, ndrole, registry
from windowsharness.emu import Emulator

IID_ITEST = bytes(range(0x10, 0x20))
CLSID_PS = bytes(range(0x40, 0x50))
# Type format: 0x00 a REFIID ([in] FC_RP to the GUID struct), 0x16 [out, iid_is(riid)] IUnknown ** (FC_RP with
# FC_POINTER_DEREF to FC_IP FC_PAD, its IID the top-level LONG at stack offset 4), 0x20 [out] long * (a simple FC_RP).
# The first 0x20 bytes are those of the Outlook 97 CD's OLE32 (its type format string at 0x19E72572).
TYPES = bytes.fromhex("110008001d000800025b15031000080606 4c00f1ff5b 111002002f5c28000400 110c085c".replace(" ", ""))
# Procedures (Oi, FC_AUTO_HANDLE, Oi_OBJECT_PROC | Oi_USE_NEW_INIT_ROUTINES): Add is method 3 (This, a, b, sum and the
# return value: 0x14 bytes), Get method 4 (This, riid, ppv and the return value: 0x10 bytes, as OLE32's
# RemoteCreateInstance).
ADD = bytes.fromhex("3344030014004e084e0851012000 5308".replace(" ", ""))
GET = bytes.fromhex("3344040010004d01000051011600 5308".replace(" ", ""))
S_OK, E_NOINTERFACE = 0, 0x80004002

mapi.INTERFACES.setdefault("IRpcChannelBuffer", [
    ("QueryInterface", 3), ("AddRef", 1), ("Release", 1), ("GetBuffer", 3), ("SendReceive", 3), ("FreeBuffer", 2),
    ("GetDestCtx", 3), ("IsConnected", 1)])


def _caller(emu, n):
    """x86: call(fn, this, args...) with n arguments (this included) through `fn`, returning EAX, or 0xDEADBEEF when
    the callee didn't pop exactly the n arguments it was pushed (a stdcall method's own)."""
    d = 4 * n + 8
    code = b"\x56\x89\xe6" + bytes([0xFF, 0x74, 0x24, d]) * n + bytes([0xFF, 0x54, 0x24, d])
    code += b"\x39\xf4\x74\x07\xb8\xef\xbe\xad\xde\x89\xf4\x5e\xc2" + struct.pack("<H", 4 * n + 4)
    return emu.alloc_bytes(code)


class Server:
    """An ITest object in the process: QueryInterface, AddRef, Release, Add and Get, with its reference count."""

    def __init__(self, emu, other=None):
        self.emu, self.other = emu, other
        names = [("QueryInterface", 3), ("AddRef", 1), ("Release", 1), ("Add", 4), ("Get", 3)]
        slots = [emu.add_stub("TEST", f"server_{id(self)}_{name}", getattr(self, name), n) for name, n in names]
        self.address = emu.alloc(8)
        emu.put_u32(self.address, emu.alloc_bytes(struct.pack("<5I", *slots)))
        self.refs, self.calls = 1, []

    def QueryInterface(self, emu, this, p_iid, ppv):
        if emu.read(p_iid, 16) in (ndr.IID_IUNKNOWN, IID_ITEST):
            self.refs += 1
            emu.put_u32(ppv, this)
            return S_OK
        emu.put_u32(ppv, 0)
        return E_NOINTERFACE

    def AddRef(self, emu, this):
        self.refs += 1
        return self.refs

    def Release(self, emu, this):
        self.refs -= 1
        return self.refs

    def Add(self, emu, this, a, b, p_sum):
        self.calls.append(("Add", a, b))
        emu.put_u32(p_sum, a + b)
        return S_OK

    def Get(self, emu, this, p_iid, ppv):
        self.calls.append(("Get", bytes(emu.read(p_iid, 16))))
        self.other.refs += 1  # an [out] interface pointer is AddRef'd for the caller
        emu.put_u32(ppv, self.other.address)
        return S_OK


class Channel(mapi.MapiObject):
    """OLE's IRpcChannelBuffer, joining a proxy to a stub: SendReceive gives the stub the request in an RPCOLEMESSAGE
    of its own (iMethod the procedure number, as RPC delivers it), and the stub's reply comes back in the caller's."""

    interface = "IRpcChannelBuffer"

    def __init__(self, emu):
        super().__init__(emu)
        self.stub, self.requests, self.freed, self.methods = 0, [], 0, []

    def GetBuffer(self, emu, message, p_iid):
        emu.put_u32(message + 8, emu.alloc(emu.u32(message + 0x0C) + 8))
        return S_OK

    def SendReceive(self, emu, message, p_status):
        request = bytes(emu.read(emu.u32(message + 8), emu.u32(message + 0x0C)))
        self.requests.append(request)
        self.methods.append(emu.u32(message + 0x10))
        server = emu.alloc(0x2C)
        emu.write(server, emu.read(message, 0x2C))
        emu.put_u32(server + 0x10, emu.u32(message + 0x10) & 0x7FFF)
        hr = ndrole.vcall(emu, self.stub, 5, server, self.address)  # IRpcStubBuffer::Invoke
        emu.put_u32(p_status, 0)
        if hr:
            return hr
        emu.put_u32(message + 8, emu.u32(server + 8))
        emu.put_u32(message + 0x0C, emu.u32(server + 0x0C))
        return S_OK

    def FreeBuffer(self, emu, message):
        self.freed += 1
        return S_OK

    def GetDestCtx(self, emu, p_dest, p_context):
        emu.put_u32(p_dest, 0)  # MSHCTX_LOCAL
        emu.put_u32(p_context, 0)
        return S_OK


def _dll(emu):
    """The proxy/stub DLL's data: its ProxyFileInfo list, its class and its CStdPSFactoryBuffer."""
    stub_ret = emu.add_stub("TEST", "stub_release", lambda emu, this: ndrole.NdrCStdStubBuffer_Release(
        emu, this, emu.u32(emu.state["test_psf"])), 1)  # the DLL's CStdStubBuffer_Release, with its factory
    allocate = emu.add_stub("TEST", "allocate", lambda emu, size: emu.alloc(size), 1)
    free = emu.add_stub("TEST", "free", lambda emu, p: 0, 1)
    desc = emu.alloc(0x50)
    emu.write(desc, struct.pack("<III", 0, allocate, free))
    emu.put_u32(desc + 0x20, emu.alloc_bytes(TYPES))
    emu.put_u32(desc + 0x28, 0x10001)  # Version
    procs = emu.alloc_bytes(ADD + GET)
    offsets = emu.alloc_bytes(struct.pack("<5H", 0, 0, 0, 0, len(ADD)))
    p_iid = emu.alloc_bytes(IID_ITEST)
    proxy_info = emu.alloc_bytes(struct.pack("<4I", desc, procs, offsets, 0))
    unknown = [emu.add_stub("RPCRT4", name, *ndrole.HANDLERS[name])
               for name in ("IUnknown_QueryInterface_Proxy", "IUnknown_AddRef_Proxy", "IUnknown_Release_Proxy")]
    proxy_vtbl = emu.alloc_bytes(struct.pack("<7I", proxy_info, p_iid, *unknown, 0xFFFFFFFF, 0xFFFFFFFF))
    server_info = emu.alloc_bytes(struct.pack("<5I", desc, 0, procs, offsets, 0))
    stub_vtbl = emu.alloc(0x10 + 40)
    emu.write(stub_vtbl, struct.pack("<4I", p_iid, server_info, 5, 0))
    emu.put_u32(stub_vtbl + 0x10 + 8, stub_ret)
    lookup = emu.add_stub("TEST", "lookup", lambda emu, p, p_index: (
        emu.put_u32(p_index, 0), 1)[1] if emu.read(p, 16) == IID_ITEST else 0, 2)
    info = emu.alloc(0x24)
    emu.write(info, struct.pack("<5IHH", emu.alloc_bytes(struct.pack("<I", proxy_vtbl)),
                                emu.alloc_bytes(struct.pack("<I", stub_vtbl)),
                                emu.alloc_bytes(struct.pack("<I", emu.alloc_bytes(b"ITest\0"))), 0, lookup, 1, 2))
    files = emu.alloc_bytes(struct.pack("<II", info, 0))
    psf = emu.alloc(16)
    emu.state["test_psf"] = emu.alloc_bytes(struct.pack("<I", psf))
    return {"files": files, "psf": psf, "proxy_vtbl": proxy_vtbl, "stub_vtbl": stub_vtbl, "desc": desc,
            "procs": procs}


def _factory(emu, dll):
    out = emu.alloc(4)
    clsid = emu.alloc_bytes(CLSID_PS)
    assert ndrole.NdrDllGetClassObject(emu, clsid, emu.alloc_bytes(ndrole.IID_IPSFACTORYBUFFER), out, dll["files"],
                                       clsid, dll["psf"]) == S_OK
    return emu.u32(out)


@pytest.fixture
def emu():
    return Emulator()


@pytest.fixture
def fake_ole(monkeypatch, emu):
    """OLE's CoMarshalInterface and CoUnmarshalInterface within one process: the OBJREF is the object's address,
    and marshalling holds a reference that unmarshalling hands to the caller (standard marshalling's table)."""
    def size_max(emu, p_size, p_iid, unknown, dest, context, flags):
        emu.put_u32(p_size, 8)
        return S_OK

    def marshal(emu, stream, p_iid, unknown, dest, context, flags):
        ndrole.vcall(emu, unknown, 1)
        data = emu.alloc_bytes(struct.pack("<I", unknown) + bytes(emu.read(p_iid, 4)))
        return ndrole.vcall(emu, stream, 4, data, 8, 0)  # IStream::Write

    def unmarshal(emu, stream, p_iid, ppv):
        ndrole.vcall(emu, stream, 5, 0, 0, 0, 0)  # Seek to the start
        data = emu.alloc(8)
        ndrole.vcall(emu, stream, 3, data, 8, 0)  # Read
        emu.put_u32(ppv, emu.u32(data))
        return S_OK

    functions = {"CoGetMarshalSizeMax": emu.add_stub("OLE32", "CoGetMarshalSizeMax", size_max, 6),
                 "CoMarshalInterface": emu.add_stub("OLE32", "CoMarshalInterface", marshal, 6),
                 "CoUnmarshalInterface": emu.add_stub("OLE32", "CoUnmarshalInterface", unmarshal, 3)}
    monkeypatch.setattr(ndrole, "ole32", lambda emu, name: functions[name])
    return functions


def _connected_proxy(emu, dll, server):
    """A proxy for ITest and a stub on `server`, joined by a Channel: (the interface pointer, the proxy buffer, the
    channel)."""
    factory = _factory(emu, dll)
    p_iid = emu.alloc_bytes(IID_ITEST)
    p_proxy, ppv, p_stub = emu.alloc(4), emu.alloc(4), emu.alloc(4)
    assert ndrole.vcall(emu, factory, 3, 0, p_iid, p_proxy, ppv) == S_OK  # CreateProxy
    assert ndrole.vcall(emu, factory, 4, p_iid, server.address, p_stub) == S_OK  # CreateStub
    channel = Channel(emu)
    channel.stub = emu.u32(p_stub)
    assert ndrole.vcall(emu, emu.u32(p_proxy), 3, channel.address) == S_OK  # IRpcProxyBuffer::Connect
    return emu.u32(ppv), emu.u32(p_proxy), channel


def test_ndr_dll_get_class_object_sets_up_the_factory_over_the_proxy_file_list(emu):
    dll = _dll(emu)
    factory = _factory(emu, dll)
    assert factory == dll["psf"] and emu.u32(factory + 4) == 1  # its RefCount
    assert emu.u32(factory + 8) == dll["files"]
    # the stub vtable's empty IRpcStubBuffer slots are RPCRT4's CStdStubBuffer functions; the DLL's Release stays
    vtbl = [emu.u32(dll["stub_vtbl"] + 0x10 + 4 * k) for k in range(10)]
    assert all(vtbl)
    assert emu.imports[vtbl[0]] == ("RPCRT4", "CStdStubBuffer_QueryInterface")
    assert emu.imports[vtbl[5]] == ("RPCRT4", "CStdStubBuffer_Invoke")
    assert emu.imports[vtbl[2]] == ("TEST", "stub_release")
    out = emu.alloc(4)
    other = emu.alloc_bytes(bytes(16))
    assert ndrole.NdrDllGetClassObject(emu, other, emu.alloc_bytes(ndrole.IID_IPSFACTORYBUFFER), out, dll["files"],
                                       emu.alloc_bytes(CLSID_PS), dll["psf"]) == ndrole.CLASS_E_CLASSNOTAVAILABLE
    assert emu.u32(out) == 0
    # a DLL that uses an interface's IID as its class
    assert ndrole.NdrDllGetClassObject(emu, emu.alloc_bytes(IID_ITEST), emu.alloc_bytes(ndr.IID_IUNKNOWN), out,
                                       dll["files"], 0, dll["psf"]) == S_OK and emu.u32(out) == factory


def test_a_stubless_proxy_marshals_the_call_through_its_channel_and_pops_its_arguments(emu):
    dll = _dll(emu)
    server = Server(emu)
    iface, proxy, channel = _connected_proxy(emu, dll, server)
    vtbl = emu.u32(iface)
    assert vtbl == dll["proxy_vtbl"] + 8  # the CInterfaceProxyVtbl's methods, after its stubless info and IID
    thunk = emu.u32(vtbl + 12)
    assert emu.imports[thunk] == ("RPCRT4", "ObjectStublessClient3")  # the -1 entry, filled
    total = emu.alloc(4)
    assert emu.call(_caller(emu, 4), thunk, iface, 2, 40, total) == S_OK
    assert emu.u32(total) == 42
    assert channel.requests == [struct.pack("<II", 2, 40)]
    assert channel.methods == [3 | ndrole.RPC_FLAGS_VALID_BIT] and channel.freed == 1
    assert server.calls == [("Add", 2, 40)]
    # the channel is AddRef'd for the call and released after it: only the proxy's own reference is left
    assert channel.refs == 2


def test_a_stub_unmarshals_the_request_calls_the_object_and_marshals_the_reply(emu):
    dll = _dll(emu)
    server = Server(emu)
    factory = _factory(emu, dll)
    p_stub = emu.alloc(4)
    assert ndrole.vcall(emu, factory, 4, emu.alloc_bytes(IID_ITEST), server.address, p_stub) == S_OK
    stub = emu.u32(p_stub)
    assert server.refs == 2 and emu.u32(stub + ndrole.STUB_SERVER) == server.address
    assert emu.u32(factory + 4) == 2  # the stub holds the factory
    assert ndrole.vcall(emu, stub, 6, emu.alloc_bytes(IID_ITEST)) == stub  # IsIIDSupported
    assert ndrole.vcall(emu, stub, 6, emu.alloc_bytes(bytes(16))) == 0
    assert ndrole.vcall(emu, stub, 7) == 1  # CountRefs
    channel = Channel(emu)
    message = emu.alloc(0x2C)
    emu.put_u32(message + 8, emu.alloc_bytes(struct.pack("<II", 7, 8)))
    emu.put_u32(message + 0x0C, 8)
    emu.put_u32(message + 0x10, 3)  # Add
    assert ndrole.vcall(emu, stub, 5, message, channel.address) == S_OK  # Invoke
    assert server.calls == [("Add", 7, 8)]
    assert emu.read(emu.u32(message + 8), emu.u32(message + 0x0C)) == struct.pack("<II", 15, S_OK)
    # Release through the DLL's own Release (NdrCStdStubBuffer_Release): disconnected, the factory let go
    assert ndrole.vcall(emu, stub, 2) == 0
    assert server.refs == 1 and emu.u32(factory + 4) == 1


def test_a_stub_returns_a_failed_unmarshal_as_an_hresult(emu):
    dll = _dll(emu)
    server = Server(emu)
    factory = _factory(emu, dll)
    p_stub = emu.alloc(4)
    ndrole.vcall(emu, factory, 4, emu.alloc_bytes(IID_ITEST), server.address, p_stub)
    message = emu.alloc(0x2C)
    emu.put_u32(message + 8, emu.alloc_bytes(b"\x01"))  # too short for Add's two longs
    emu.put_u32(message + 0x0C, 1)
    emu.put_u32(message + 0x10, 3)
    assert ndrole.vcall(emu, emu.u32(p_stub), 5, message, Channel(emu).address) == \
        ndrole.hresult_from_win32(ndrole.RPC_X_BAD_STUB_DATA)
    assert server.calls == []


def test_an_interface_pointer_goes_as_a_unique_pointer_to_its_objref(emu):
    class Ole:
        client = True

        def __init__(self):
            self.released = []

        def size_max(self, iid, unknown):
            return 24

        def marshal(self, iid, unknown):
            return iid[:4] + struct.pack("<I", unknown)

        def unmarshal(self, iid, data):
            assert iid == IID_ITEST  # the interface iid_is names
            return struct.unpack("<I", data[4:])[0] + 1

        def release(self, unknown):
            self.released.append(unknown)

    desc = emu.alloc(0x40)
    emu.put_u32(desc + 0x20, emu.alloc_bytes(TYPES))
    stack = emu.alloc(12)
    emu.put_u32(stack + 4, emu.alloc_bytes(IID_ITEST))  # iid_is(riid): the stack's second parameter
    engine = ndr.Engine(emu, desc, stack)
    engine.ole = Ole()
    slot = emu.alloc_bytes(struct.pack("<I", 0x1234))
    w = ndr.Writer()
    engine.marshal(w, 0x1A, slot)  # FC_IP itself: the interface pointer is in the slot
    assert bytes(w.data) == struct.pack("<IIII", 0x20000, 8, 8, struct.unpack("<I", IID_ITEST[:4])[0]) + \
        struct.pack("<I", 0x1234)
    sized = ndr.Writer()
    engine.sizing = True
    engine.marshal(sized, 0x1A, slot)
    assert len(sized.data) == 12 + 24
    engine.sizing = False
    # [out] IUnknown **: through the reference pointer with FC_POINTER_DEREF
    pp = emu.alloc_bytes(struct.pack("<I", emu.alloc_bytes(struct.pack("<I", 0x1234))))
    w2 = ndr.Writer()
    engine.marshal(w2, 0x16, pp)
    assert bytes(w2.data) == bytes(w.data)
    out = emu.alloc_bytes(struct.pack("<I", 0x999))  # a client's old pointer is released first
    engine.unmarshal(ndr.Reader(bytes(w.data)), 0x1A, out)
    assert emu.u32(out) == 0x1235 and engine.ole.released == [0x999]
    null = ndr.Writer()
    engine.marshal(null, 0x1A, emu.alloc_bytes(bytes(4)))
    assert bytes(null.data) == bytes(4)
    engine.unmarshal(ndr.Reader(bytes(4)), 0x1A, out)
    assert emu.u32(out) == 0


def test_an_object_procedure_returns_an_out_interface_pointer_through_ole(emu, fake_ole):
    dll = _dll(emu)
    other = Server(emu)
    server = Server(emu, other)
    iface, proxy, channel = _connected_proxy(emu, dll, server)
    ppv = emu.alloc_bytes(struct.pack("<I", 0xBAD))  # an [out] pointer is cleared before the call
    thunk = emu.u32(emu.u32(iface) + 16)
    assert emu.imports[thunk] == ("RPCRT4", "ObjectStublessClient4")
    assert emu.call(_caller(emu, 3), thunk, iface, emu.alloc_bytes(IID_ITEST), ppv) == S_OK
    assert emu.u32(ppv) == other.address
    assert server.calls == [("Get", IID_ITEST)]
    # the request: the IID; the reply: the interface pointer's referent, its OBJREF's size twice, the OBJREF, S_OK
    assert channel.requests == [IID_ITEST]
    # the object's reference from Get was released by the stub once marshalled; the OBJREF's went to the caller
    assert other.refs == 2


def test_ndr_client_call_runs_an_object_procedure_through_the_proxy_s_channel(emu):
    dll = _dll(emu)
    server = Server(emu)
    iface, proxy, channel = _connected_proxy(emu, dll, server)
    stack = emu.alloc_bytes(struct.pack("<4I", iface, 5, 6, emu.alloc(4)))
    argp = emu.alloc_bytes(struct.pack("<III", dll["desc"], dll["procs"], stack))
    assert ndr.client_call(emu, argp) == S_OK
    assert emu.u32(emu.u32(stack + 12)) == 11 and server.calls == [("Add", 5, 6)]


def test_a_disconnected_proxy_fails_the_call_and_clears_its_out_parameters(emu):
    dll = _dll(emu)
    server = Server(emu)
    iface, proxy, channel = _connected_proxy(emu, dll, server)
    assert ndrole.vcall(emu, proxy, 4) == 0  # IRpcProxyBuffer::Disconnect
    total = emu.alloc_bytes(struct.pack("<I", 77))
    thunk = emu.u32(emu.u32(iface) + 12)
    assert emu.call(_caller(emu, 4), thunk, iface, 1, 2, total) == ndrole.CO_E_OBJNOTCONNECTED
    assert emu.u32(total) == 0 and server.calls == []


def test_a_proxy_s_iunknown_goes_to_its_outer_object_and_its_buffer_answers_for_irpcproxybuffer(emu):
    dll = _dll(emu)
    factory = _factory(emu, dll)
    outer = Server(emu)
    p_proxy, ppv = emu.alloc(4), emu.alloc(4)
    assert ndrole.vcall(emu, factory, 3, outer.address, emu.alloc_bytes(IID_ITEST), p_proxy, ppv) == S_OK
    assert outer.refs == 2  # CreateProxy AddRefs the interface, which is the outer object's AddRef
    iface, proxy = emu.u32(ppv), emu.u32(p_proxy)
    assert iface == proxy + 4
    out = emu.alloc(4)
    assert ndrole.vcall(emu, iface, 0, emu.alloc_bytes(IID_ITEST), out) == S_OK and emu.u32(out) == outer.address
    assert outer.refs == 3
    assert ndrole.vcall(emu, proxy, 0, emu.alloc_bytes(ndrole.IID_IRPCPROXYBUFFER), out) == S_OK
    assert emu.u32(out) == proxy and emu.u32(proxy + ndrole.PROXY_REFS) == 2
    # the proxy buffer's QueryInterface for the interface counts the reference on the outer object, which the CD
    # OLE32 releases through the interface pointer
    assert ndrole.vcall(emu, proxy, 0, emu.alloc_bytes(IID_ITEST), out) == S_OK and emu.u32(out) == iface
    assert outer.refs == 4 and emu.u32(proxy + ndrole.PROXY_REFS) == 2
    assert ndrole.vcall(emu, iface, 2) == 3  # IUnknown_Release_Proxy: the outer object's Release
    assert ndrole.vcall(emu, factory, 3, 0, emu.alloc_bytes(bytes(16)), p_proxy, ppv) == E_NOINTERFACE


def test_windows_registers_ole_s_interfaces_with_its_proxy_stub_class():
    emu = Emulator()
    registry.install_windows_keys(emu)

    def default(key):
        values = registry.table(emu).get(registry._find(emu, (0x80000000, key)) or (0x80000000, key), {})
        return values.get("", (None, b""))[1].rstrip(b"\0").decode()

    factory = "Interface\\{00000001-0000-0000-C000-000000000046}"
    assert default(factory) == "IClassFactory" and default(factory + "\\NumMethods") == "5"
    assert default(factory + "\\ProxyStubClsid32") == registry.PSFACTORYBUFFER
    assert default("Interface\\{00000000-0000-0000-C000-000000000046}\\ProxyStubClsid32") == ""  # IUnknown is local
    assert default("Interface\\{0000000F-0000-0000-C000-000000000046}\\BaseInterface") == \
        "{00000109-0000-0000-C000-000000000046}"  # IMoniker, on IPersistStream
    assert default(f"CLSID\\{registry.PSFACTORYBUFFER}") == "PSFactoryBuffer"
    assert default(f"CLSID\\{registry.PSFACTORYBUFFER}\\InprocServer32") == "ole32.dll"


def test_rpc_sm_destroy_client_context_lets_go_of_a_context_handle_without_the_server(emu):
    from windowsharness import rpcrt4

    bind = emu.alloc(16)
    rpcrt4._state(emu)["bindings"][bind] = rpcrt4.Binding("mswmsg", "")
    handle = rpcrt4.context_from_wire(emu, bytes(4) + bytes(range(1, 17)), 0, bind)
    p = emu.alloc_bytes(struct.pack("<I", handle))
    assert rpcrt4.RpcSmDestroyClientContext(emu, p) == 0
    assert emu.u32(p) == 0 and handle not in rpcrt4.contexts(emu)
    emu.put_u32(p, handle)  # one the run-time no longer has
    assert rpcrt4.RpcSmDestroyClientContext(emu, p) == rpcrt4.RPC_X_SS_CONTEXT_MISMATCH and emu.u32(p) == 0


def test_rpc_mgmt_enable_idle_cleanup_succeeds(emu):
    """Exchange 5.5's EMSMDB32 calls it as it connects; it takes nothing and returns RPC_S_OK."""
    from windowsharness import rpcrt4

    assert rpcrt4.RpcMgmtEnableIdleCleanup(emu) == rpcrt4.RPC_S_OK == 0


@pytest.mark.timeout(900)
def test_on_windows_95_a_program_gets_outlook_s_object_model_from_another_process():
    """CreateObject("Outlook.Application") in the spooler's process (MAPISP32) while Outlook runs, on Windows 95, where
    the CD's OLE32 marshals between processes with RPCRT4's proxies and stubs. Outlook's class factory gets a stub in
    Outlook and a proxy in the spooler; RemoteCreateInstance goes through the proxy (its [out] IDispatch an interface
    pointer that OLE32 marshals and unmarshals), and the item Outlook makes is used from the spooler."""
    from test_realmapi import _checked
    from windowsharness import com, mailserver, outlook97, processes, realmapi as rm, threads

    emu = outlook97.emulator(real_mapi=True, windows95=True)
    rm.initialize(emu)
    rm.add_internet_mail(emu, "Outlook", "mail.example.com", "outlook", "secret", "outlook@example.com", "Pat Doe")
    rm.uninitialize(emu)
    server = mailserver.install(emu, mailserver.MailServer())
    server.add_mailbox("outlook", "secret", "outlook@example.com")
    found = {}

    def from_the_spooler(emu):
        spooler = next(p for p in processes.processes(emu).values() if p is not emu and p.module_named("OLE32.DLL"))
        ole32 = spooler.module_named("OLE32.DLL").exports

        def run():
            assert spooler.call(ole32["CoInitialize"], 0) == 0
            item = com.create_object(spooler, "Outlook.Application").call("CreateItem", 0)  # olMailItem
            item.put("Subject", "Across processes")
            found["subject"] = item.get("Subject")
            found["spooler"] = spooler

        com._call_as(spooler, min(threads._state(spooler)["threads"]), run)

    steps = outlook97.drive(emu, [_checked(server), from_the_spooler])
    assert outlook97.start(emu).kind == "idle" and not steps
    assert found["subject"] == "Across processes"
    assert ("CreateStub", "{00000001-0000-0000-C000-000000000046}") in emu.events
    assert ("CreateProxy", "{00000001-0000-0000-C000-000000000046}") in found["spooler"].events
    assert not [e for p in (emu, found["spooler"]) for e in p.events if e[0] in ("ProxyFailed", "StubFailed")]
