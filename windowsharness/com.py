"""COM's class objects across the machine's processes, as Windows' COM and its service control manager (SCM) give
them out.

A program registers a class object with CoRegisterClassObject; the registration is the machine's, so every process
sees it (the SCM's table of running servers). CoGetClassObject and CoCreateInstance find a class this way:
- registered in the calling process: the class object itself, for any context the registration allows;
- registered in another process, with CLSCTX_LOCAL_SERVER: a proxy (below);
- not registered, with CLSCTX_INPROC_SERVER: the DLL the registry names under HKEY_CLASSES_ROOT\\CLSID\\{clsid}\\
  InprocServer32 is loaded into the calling process, as LoadLibrary loads it, and its DllGetClassObject gives the class
  object. Only a DLL the run may load runs (emu.libraries, winapi.LoadLibraryA);
- not registered, with CLSCTX_LOCAL_SERVER: the program the registry names under HKEY_CLASSES_ROOT\\CLSID\\{clsid}\\
  LocalServer32 is started with "-Embedding", as the SCM starts it, and the machine runs until that process has
  registered the class (or has ended, or has stopped without doing so). Only a program the run may start runs
  (emu.programs, processes.py).

An interface pointer goes to another process or thread as an OBJREF ([MS-DCOM] 2.2.18), which marshal_interface writes
and unmarshal_interface reads (CoMarshalInterface and CoUnmarshalInterface). An object with IMarshal marshals itself: its
OBJREF_CUSTOM names the class that unmarshals it, which is created in the receiving process (custom marshalling, as
Microsoft Agent's server does it). Any other object gets an OBJREF_STANDARD, and a proxy on the other side.

A proxy stands in, in the calling process, for an object in another: each call runs in the server's process, as the
thread that registered the class (COM's apartment for it), and returns its result. Only IUnknown, IClassFactory and
IDispatch have standard proxies, as OLE Automation's own marshaller does it for a dispinterface: GetIDsOfNames' names, and Invoke's
arguments, result and exception information, with BSTRs copied and IDispatch and IUnknown pointers passed as proxies
(a proxy passed back to its own process becomes the object again). A VARIANT of any other kind that holds memory (by
reference, arrays, records) fails the call with DISP_E_TYPEMISMATCH and is logged as ("COM", "unmarshalled", vt)."""

from __future__ import annotations

import struct
from typing import Dict, Optional, Tuple

S_OK, E_NOINTERFACE, E_FAIL = 0, 0x80004002, 0x80004005
REGDB_E_CLASSNOTREG, CO_E_SERVER_EXEC_FAILURE, CLASS_E_CLASSNOTAVAILABLE = 0x80040154, 0x80080005, 0x80040111
CO_E_DLLNOTFOUND = 0x800401F8
DISP_E_TYPEMISMATCH = 0x80020005
CLSCTX_INPROC_SERVER, CLSCTX_INPROC_HANDLER, CLSCTX_LOCAL_SERVER = 0x1, 0x2, 0x4
HKEY_CLASSES_ROOT = 0x80000000

IID_IUNKNOWN = struct.pack("<IHH", 0, 0, 0) + bytes.fromhex("c000000000000046")
IID_IDISPATCH = struct.pack("<IHH", 0x00020400, 0, 0) + bytes.fromhex("c000000000000046")
IID_ICLASSFACTORY = struct.pack("<IHH", 0x00000001, 0, 0) + bytes.fromhex("c000000000000046")

VT_EMPTY, VT_NULL, VT_BSTR, VT_DISPATCH, VT_ERROR, VT_UNKNOWN = 0, 1, 8, 9, 10, 13
# kinds a VARIANT holds in its 8 value bytes, which are copied as they are
PLAIN = {VT_EMPTY, VT_NULL, 2, 3, 4, 5, 6, 7, VT_ERROR, 11, 14, 16, 17, 18, 19, 20, 21, 22, 23}

STARTUP_TURNS = 400  # how many times the machine's other processes get a turn while a server starts


# ----- the machine's registrations --------------------------------------------------------------------------------


def classes(emu) -> Dict[int, dict]:
    """{cookie: {"clsid", "process", "thread", "object", "context", "flags"}}, shared by every process."""
    return emu.state.setdefault("com_classes", {})


REGCLS_SUSPENDED = 4  # the class can't be activated until CoResumeClassObjects


def register(emu, clsid: bytes, unknown: int, context: int, flags: int) -> int:
    """CoRegisterClassObject: the object is AddRef'd, as COM keeps a reference while it is registered."""
    from . import processes, threads

    table = classes(emu)
    cookie = max(table, default=0) + 1
    table[cookie] = {"clsid": clsid, "process": processes.process_id(emu), "thread": threads.current(emu).id,
                     "object": unknown, "context": context, "flags": flags, "suspended": bool(flags & REGCLS_SUSPENDED)}
    emu.vcall(unknown, 1)
    emu.events.append(("CoRegisterClassObject", guid_text(clsid), hex(context), cookie))
    return cookie


def revoke(emu, cookie: int) -> int:
    entry = classes(emu).pop(cookie, None)
    if entry is None:
        return 0x80040011  # CO_E_OBJNOTREG
    server = _process(emu, entry["process"])
    if server is not None:
        _call_as(emu, server, entry["thread"], lambda: server.vcall(entry["object"], 2))
    return S_OK


def suspend(emu, suspended: bool) -> int:
    """CoSuspendClassObjects and CoResumeClassObjects: whether the SCM may activate the classes this process has
    registered."""
    from . import processes

    for entry in classes(emu).values():
        if entry["process"] == processes.process_id(emu):
            entry["suspended"] = suspended
    return S_OK


def server_process_reference(emu, change: int) -> int:
    """CoAddRefServerProcess and CoReleaseServerProcess: a count for the whole process of the objects and locks that
    keep a local server running. Both return the new count, and when it falls to zero COM suspends the process's
    classes, so no client can activate one while the server shuts down."""
    count = emu.state["com_server_references"] = emu.state.get("com_server_references", 0) + change
    if change < 0 and not count:
        suspend(emu, True)
    return count & 0xFFFFFFFF


def _registered(emu, clsid: bytes) -> Optional[dict]:
    from . import processes

    found = [e for e in classes(emu).values() if e["clsid"] == clsid and not e["suspended"] and _process(emu, e["process"]) is not None]
    mine = [e for e in found if e["process"] == processes.process_id(emu)]
    return (mine or found or [None])[0]


def _process(emu, pid: int):
    from . import processes

    return processes.processes(emu).get(pid)


# ----- the registry ----------------------------------------------------------------------------------------------


def _default_value(emu, path: str) -> Optional[str]:
    from . import registry

    values = registry._values(emu, (HKEY_CLASSES_ROOT, path))
    _, value = registry._value(values, "")
    if value is None:
        return None
    kind, data = value
    return data.split(b"\0", 1)[0].decode("cp1252")


def clsid_from_progid(emu, progid: str) -> Optional[bytes]:
    text = _default_value(emu, progid + "\\CLSID")
    return guid_bytes(text) if text else None


def local_server(emu, clsid: bytes) -> Optional[str]:
    """The program named for the class under LocalServer32, without its arguments."""
    text = _default_value(emu, "CLSID\\" + guid_text(clsid) + "\\LocalServer32")
    if not text:
        return None
    text = text.strip()
    if text.startswith('"'):
        return text[1:].split('"', 1)[0]
    lower = text.lower()
    end = lower.find(".exe")
    return text[:end + 4] if end >= 0 else text.split(" ", 1)[0]


# ----- getting a class object ------------------------------------------------------------------------------------


IID_ICLASSFACTORY = bytes.fromhex("0100000000000000c000000000000046")  # {00000001-0000-0000-C000-000000000046}


def inproc_server(emu, clsid: bytes) -> Optional[str]:
    """The DLL named for the class under InprocServer32."""
    text = _default_value(emu, "CLSID\\" + guid_text(clsid) + "\\InprocServer32")
    return text.strip().strip('"') if text else None


def _inproc_class_object(emu, clsid: bytes) -> Tuple[int, int]:
    """The class object from the class's in-process server: LoadLibrary, then DllGetClassObject(clsid,
    IID_IClassFactory), as COM gets it."""
    from .winapi import HANDLERS

    dll = inproc_server(emu, clsid)
    if dll is None:
        return REGDB_E_CLASSNOTREG, 0
    module = HANDLERS["LoadLibraryA"][0](emu, emu.alloc_bytes(dll.encode("cp1252") + b"\0"))
    entry = module and HANDLERS["GetProcAddress"][0](emu, module, emu.alloc_bytes(b"DllGetClassObject\0"))
    if not entry:
        emu.events.append(("COM", "in-process server not loaded", dll))
        return CO_E_DLLNOTFOUND, 0
    out = emu.alloc(4)
    emu.put_u32(out, 0)
    hr = emu.call(entry, emu.alloc_bytes(clsid), emu.alloc_bytes(IID_ICLASSFACTORY), out) & 0xFFFFFFFF
    return hr, (emu.u32(out) if hr == S_OK else 0)


def get_class_object(emu, clsid: bytes, context: int) -> Tuple[int, int]:
    """(HRESULT, an IClassFactory... in fact whatever the server registered, usable in this process)."""
    from . import processes

    entry = _registered(emu, clsid)
    if entry is None and context & CLSCTX_INPROC_SERVER and inproc_server(emu, clsid):
        return _inproc_class_object(emu, clsid)
    if entry is None and context & CLSCTX_LOCAL_SERVER:
        hr = _start_server(emu, clsid)
        if hr:
            return hr, 0
        entry = _registered(emu, clsid)
    if entry is None:
        return REGDB_E_CLASSNOTREG, 0
    if entry["process"] == processes.process_id(emu):
        if not context & (entry["context"] | CLSCTX_LOCAL_SERVER):
            return REGDB_E_CLASSNOTREG, 0
        emu.vcall(entry["object"], 1)
        return S_OK, entry["object"]
    if not context & CLSCTX_LOCAL_SERVER:
        return REGDB_E_CLASSNOTREG, 0
    server = _process(emu, entry["process"])
    _call_as(emu, server, entry["thread"], lambda: server.vcall(entry["object"], 1))
    return S_OK, Proxy(emu, server, entry["thread"], entry["object"], "IUnknown").address


def create_instance(emu, clsid: bytes, outer: int, context: int, iid: bytes) -> Tuple[int, int]:
    """CoCreateInstance: the class object's IClassFactory::CreateInstance, in the server's process."""
    from . import processes

    hr, factory = get_class_object(emu, clsid, context)
    if hr:
        return hr, 0
    proxy = _proxy(emu, factory)
    if proxy is None:  # the class object is in this process
        out = emu.alloc(4)
        hr = _query_and_create(emu, factory, outer, iid, out)
        emu.vcall(factory, 2)
        return hr, (emu.u32(out) if hr == S_OK else 0)
    if outer:
        return 0x80040110, 0  # CLASS_E_NOAGGREGATION: an object in another process can't be aggregated
    server, thread, remote = proxy.server, proxy.thread, proxy.remote
    out = server.alloc(4)
    hr = _call_as(emu, server, thread, lambda: _query_and_create(server, remote, 0, iid, out))
    proxy.Release(emu)
    if hr != S_OK:
        return hr, 0
    return transfer(server, emu, thread, iid, server.u32(out))


def _query_and_create(emu, factory: int, outer: int, iid: bytes, out: int) -> int:
    """IClassFactory from the class object, then CreateInstance."""
    p_factory = emu.alloc(4)
    hr = emu.vcall(factory, 0, emu.alloc_bytes(IID_ICLASSFACTORY), p_factory)
    if hr != S_OK:
        return hr
    cf = emu.u32(p_factory)
    hr = emu.vcall(cf, 3, outer, emu.alloc_bytes(iid), out)
    emu.vcall(cf, 2)
    return hr


def _start_server(emu, clsid: bytes) -> int:
    """Start the class's local server, as the SCM does, and let the machine run until it has registered the class.
    The caller waits as CoWaitForMultipleHandles does (Wine's rpc_get_local_class_object): in a single-threaded
    apartment that is "the COM modal loop", which goes on dispatching messages (Microsoft's CoWaitForMultipleHandles),
    so the thread runs the messages other threads send it meanwhile (user32.deliver_sent): a second Outlook 97
    started with -Embedding sends its command line to the first one's window and waits for the answer."""
    from . import filesystem, processes, user32

    path = local_server(emu, clsid)
    if path is None:
        return REGDB_E_CLASSNOTREG
    full = filesystem.full_path(emu, path).upper()
    if full not in emu.files or not processes.may_run(emu, full):
        emu.events.append(("COM", "server not started", path))
        return CO_E_SERVER_EXEC_FAILURE
    _, _, pid, _ = processes.create(emu, full, f"{path} -Embedding")
    emu.events.append(("COM", "server started", path, pid))
    for _ in range(STARTUP_TURNS):
        user32.deliver_sent(emu)
        if _registered(emu, clsid) is not None or _process(emu, pid) is None:
            break
        if not processes.run_others(emu, ready=lambda: _registered(emu, clsid) is not None or user32.sent_pending(emu)):
            break
    return S_OK if _registered(emu, clsid) is not None else CO_E_SERVER_EXEC_FAILURE


# ----- calls into a process --------------------------------------------------------------------------------------


RPC_E_SERVER_DIED = 0x80010007  # the callee died during the call


def _call_as(emu, server, thread_id: int, fn):
    """Runs fn() in the server's process as the given thread, for a call the running thread of `emu` makes. In a
    single-threaded apartment the call reaches the thread through its messages (user32.call_in_thread), so the thread
    may wait in it. In the multithreaded apartment RPC's own thread runs it, for which the class's thread stands in."""
    from . import processes, threads, user32

    st = threads._state(server)
    if (thread_id in server.state.get("apartment_threads", ()) and thread_id in st["threads"]
            and (processes.process_id(server) != processes.process_id(emu) or thread_id != threads.current_id(emu))):
        answered, result = user32.call_in_thread(emu, server, thread_id, fn, "a call to an object in another apartment")
        return result if answered else RPC_E_SERVER_DIED
    return run_as(server, thread_id, fn)


def run_as(server, thread_id: int, fn):
    """Runs fn() at once with the thread's TEB, on the caller's own call stack."""
    from . import threads

    st = threads._state(server)
    owner, running = st["threads"].get(thread_id), threads.current(server)
    if owner is None or owner is running:
        return fn()
    threads._save(server, running)
    threads._load(server, owner)
    try:
        return fn()
    finally:
        threads._save(server, owner)
        threads._load(server, running)


# ----- marshalling -----------------------------------------------------------------------------------------------

IID_IMARSHAL = struct.pack("<IHH", 0x00000003, 0, 0) + bytes.fromhex("c000000000000046")
OBJREF_SIGNATURE, OBJREF_STANDARD, OBJREF_CUSTOM = 0x574F454D, 1, 4
MSHCTX_LOCAL, MSHCTX_INPROC = 0, 3
MSHLFLAGS_NORMAL, MSHLFLAGS_TABLESTRONG, MSHLFLAGS_TABLEWEAK = 0, 1, 2
REGDB_E_IIDNOTREG, E_INVALIDARG = 0x80040155, 0x80070057
STREAM_READ, STREAM_WRITE, STREAM_SEEK = 3, 4, 5  # IStream's methods
MARSHAL_CLASS, MARSHAL_SIZE, MARSHAL_INTERFACE, MARSHAL_UNMARSHAL, MARSHAL_RELEASE = 3, 4, 5, 6, 7  # and IMarshal's


def _query(emu, obj: int, iid: bytes) -> Tuple[int, int]:
    out = emu.alloc(4)
    emu.put_u32(out, 0)
    hr = emu.vcall(obj, 0, emu.alloc_bytes(iid), out) & 0xFFFFFFFF
    return hr, (emu.u32(out) if hr == S_OK else 0)


def _write_stream(emu, stream: int, data: bytes) -> int:
    return emu.vcall(stream, STREAM_WRITE, emu.alloc_bytes(data), len(data), 0) & 0xFFFFFFFF


def _read_stream(emu, stream: int, size: int) -> bytes:
    buffer, got = emu.alloc(max(size, 1)), emu.alloc(4)
    emu.put_u32(got, 0)
    emu.vcall(stream, STREAM_READ, buffer, size, got)
    return emu.read(buffer, emu.u32(got))


def marshal_interface(emu, stream: int, iid: bytes, unknown: int, context: int, p_context: int, flags: int) -> int:
    """CoMarshalInterface."""
    from . import threads

    proxy = _proxy(emu, unknown)
    if proxy is not None:  # an object of another process: a reference to the object itself
        server, thread, obj = proxy.server, proxy.thread, proxy.remote
        hr, obj = _call_as(emu, server, thread, lambda: _query(server, obj, iid))
        if hr:
            return hr
    else:
        server, thread = emu, threads.current(emu).id
        hr, custom = _query(emu, unknown, IID_IMARSHAL)
        if hr == S_OK:
            clsid, p_iid = emu.alloc(16), emu.alloc_bytes(iid)
            hr = emu.vcall(custom, MARSHAL_CLASS, p_iid, unknown, context, p_context, flags, clsid) & 0xFFFFFFFF
            if not hr:
                size = emu.alloc(4)
                hr = emu.vcall(custom, MARSHAL_SIZE, p_iid, unknown, context, p_context, flags, size) & 0xFFFFFFFF
            if not hr:
                hr = _write_stream(emu, stream, struct.pack("<II", OBJREF_SIGNATURE, OBJREF_CUSTOM) + iid
                                   + emu.read(clsid, 16) + struct.pack("<II", 0, emu.u32(size)))
            if not hr:
                hr = emu.vcall(custom, MARSHAL_INTERFACE, stream, p_iid, unknown, context, p_context,
                            flags) & 0xFFFFFFFF
            emu.vcall(custom, 2)
            emu.events.append(("CoMarshalInterface", "custom", guid_text(iid), guid_text(emu.read(clsid, 16)), hex(hr)))
            return hr
        hr, obj = _query(emu, unknown, iid)
        if hr:
            return hr
    if flags == MSHLFLAGS_TABLEWEAK:
        _call_as(emu, server, thread, lambda: server.vcall(obj, 2))
    emu.events.append(("CoMarshalInterface", "standard", guid_text(iid)))
    # STDOBJREF: flags, cPublicRefs, oxid (here the process and thread), oid (the object), ipid, then an empty
    # DUALSTRINGARRAY. The ipid holds the flags the object was marshalled with.
    return _write_stream(emu, stream, struct.pack("<II", OBJREF_SIGNATURE, OBJREF_STANDARD) + iid + struct.pack(
        "<II2I2I4I2H", 0, 1, thread, _pid(server), obj, 0, flags, 0, 0, 0, 0, 0))


def _read_objref(emu, stream: int):
    """(flags, the interface, and an OBJREF_STANDARD's (process, thread, object, marshal flags) or an OBJREF_CUSTOM's
    unmarshal class), or None for anything else."""
    head = _read_stream(emu, stream, 24)
    if len(head) < 24 or struct.unpack_from("<I", head)[0] != OBJREF_SIGNATURE:
        return None
    kind, iid = struct.unpack_from("<I", head, 4)[0], head[8:24]
    if kind == OBJREF_CUSTOM:
        return kind, iid, _read_stream(emu, stream, 24)[:16]
    if kind == OBJREF_STANDARD:
        body = struct.unpack("<II2I2I4I2H", _read_stream(emu, stream, 44))
        return kind, iid, (body[3], body[2], body[4], body[6])
    return None


def unmarshal_interface(emu, stream: int, iid: bytes) -> Tuple[int, int]:
    """CoUnmarshalInterface: (HRESULT, the interface). IID_NULL asks for the interface that was marshalled."""
    ref = _read_objref(emu, stream)
    if ref is None:
        return E_INVALIDARG, 0
    kind, marshalled, rest = ref
    if iid == bytes(16):
        iid = marshalled
    if kind == OBJREF_CUSTOM:
        hr, custom = create_instance(emu, rest, 0, CLSCTX_INPROC_SERVER | CLSCTX_LOCAL_SERVER, IID_IMARSHAL)
        if hr:
            return hr, 0
        out = emu.alloc(4)
        emu.put_u32(out, 0)
        hr = emu.vcall(custom, MARSHAL_UNMARSHAL, stream, emu.alloc_bytes(iid), out) & 0xFFFFFFFF
        emu.vcall(custom, 2)
        emu.events.append(("CoUnmarshalInterface", "custom", guid_text(iid), guid_text(rest), hex(hr)))
        return hr, (emu.u32(out) if hr == S_OK else 0)
    pid, thread, obj, flags = rest
    server = _process(emu, pid)
    if server is None:
        return 0x80010108, 0  # RPC_E_DISCONNECTED
    if flags != MSHLFLAGS_NORMAL:
        _call_as(emu, server, thread, lambda: server.vcall(obj, 1))
    if server is emu:
        if iid == marshalled:
            return S_OK, obj
        hr, wanted = _query(emu, obj, iid)
        emu.vcall(obj, 2)
        return hr, wanted
    name = _kind(marshalled)
    if name is None:
        _call_as(emu, server, thread, lambda: server.vcall(obj, 2))
        emu.events.append(("COM", "unmarshalled interface", guid_text(marshalled)))
        return E_NOINTERFACE, 0
    proxy = Proxy(emu, server, thread, obj, name)
    if iid == marshalled:
        return S_OK, proxy.address
    hr, wanted = _query(emu, proxy.address, iid)
    proxy.Release(emu)
    return hr, wanted


def release_marshal_data(emu, stream: int) -> int:
    """CoReleaseMarshalData: gives up the reference a marshalled interface holds."""
    ref = _read_objref(emu, stream)
    if ref is None:
        return E_INVALIDARG
    kind, _, rest = ref
    if kind == OBJREF_CUSTOM:
        hr, custom = create_instance(emu, rest, 0, CLSCTX_INPROC_SERVER | CLSCTX_LOCAL_SERVER, IID_IMARSHAL)
        if hr == S_OK:
            hr = emu.vcall(custom, MARSHAL_RELEASE, stream) & 0xFFFFFFFF
            emu.vcall(custom, 2)
        return hr
    pid, thread, obj, flags = rest
    server = _process(emu, pid)
    if server is not None and flags != MSHLFLAGS_TABLEWEAK:
        _call_as(emu, server, thread, lambda: server.vcall(obj, 2))
    return S_OK


def transfer(src, dst, thread: int, iid: bytes, pointer: int) -> Tuple[int, int]:
    """An interface pointer of `src` handed to `dst` as a call's result is: marshalled there and unmarshalled here.
    Takes over the pointer's reference. Returns (HRESULT, the pointer in `dst`)."""
    from .ole32 import HGlobalStream, _new_hglobal

    stream = HGlobalStream(src, _new_hglobal(src, 0), True)
    hr = _call_as(dst, src, thread, lambda: marshal_interface(src, stream.address, iid, pointer, MSHCTX_LOCAL, 0,
                                                         MSHLFLAGS_NORMAL))
    _call_as(dst, src, thread, lambda: src.vcall(pointer, 2))
    data = bytes(stream._get())
    stream.Release(src)
    if hr:
        return hr, 0
    received = HGlobalStream(dst, _new_hglobal(dst, 0), True)
    received._set(bytearray(data))
    hr, obj = unmarshal_interface(dst, received.address, iid)
    received.Release(dst)
    return hr, obj


# ----- proxies ---------------------------------------------------------------------------------------------------


def _proxy(emu, pointer: int) -> Optional["Proxy"]:
    from .mapi import objects

    obj = objects(emu).get(pointer)
    return obj if isinstance(obj, Proxy) else None


def _mapi_object_base():
    from .mapi import MapiObject

    return MapiObject


class Proxy(_mapi_object_base()):
    """An object of another process, as this process sees it."""

    interface = "IDispatch"

    def __init__(self, emu, server, thread: int, remote: int, kind: str = "IDispatch"):
        self.interface = kind
        super().__init__(emu)
        self.server, self.thread, self.remote = server, thread, remote

    def _call(self, slot: int, *args: int) -> int:
        server, remote = self.server, self.remote
        return _call_as(self.emu, server, self.thread, lambda: server.vcall(remote, slot, *args))

    # IUnknown
    def QueryInterface(self, emu, p_iid, p_out):
        iid = emu.read(p_iid, 16)
        if iid == IID_IMARSHAL:
            emu.put_u32(p_out, 0)
            return E_NOINTERFACE
        out = self.server.alloc(4)
        hr, obj = self._call(0, self.server.alloc_bytes(iid), out) & 0xFFFFFFFF, 0
        if hr == S_OK:
            hr, obj = transfer(self.server, emu, self.thread, iid, self.server.u32(out))
        if p_out:
            emu.put_u32(p_out, obj)
        return hr

    def AddRef(self, emu):
        self.refs += 1
        return self.refs

    def Release(self, emu):
        self.refs -= 1
        if self.refs == 0 and _process(emu, _pid(self.server)) is not None:
            self._call(2)
        return max(self.refs, 0)

    # IClassFactory
    def CreateInstance(self, emu, outer, p_iid, p_out):
        if outer:
            emu.put_u32(p_out, 0)
            return 0x80040110  # CLASS_E_NOAGGREGATION
        iid = emu.read(p_iid, 16)
        out = self.server.alloc(4)
        hr, obj = self._call(3, 0, self.server.alloc_bytes(iid), out) & 0xFFFFFFFF, 0
        if hr == S_OK:
            hr, obj = transfer(self.server, emu, self.thread, iid, self.server.u32(out))
        emu.put_u32(p_out, obj)
        return hr

    def LockServer(self, emu, lock):
        return self._call(4, lock)

    # IDispatch
    def GetTypeInfoCount(self, emu, p_count):
        out = self.server.alloc(4)
        hr = self._call(3, out)
        emu.put_u32(p_count, 0 if hr else self.server.u32(out))
        return hr

    def GetTypeInfo(self, emu, index, lcid, p_out):
        emu.events.append(("COM", "unmarshalled interface", "ITypeInfo"))
        emu.put_u32(p_out, 0)
        return E_NOINTERFACE

    def GetIDsOfNames(self, emu, p_iid, p_names, count, lcid, p_ids):
        server = self.server
        names = [_wide(emu, emu.u32(p_names + 4 * i)) for i in range(count)]
        remote_names = server.alloc_bytes(b"".join(
            struct.pack("<I", server.alloc_bytes(n.encode("utf-16-le") + b"\0\0")) for n in names) or bytes(4))
        ids = server.alloc(4 * max(count, 1))
        hr = self._call(5, server.alloc_bytes(bytes(16)), remote_names, count, lcid, ids)
        emu.write(p_ids, server.read(ids, 4 * count))
        return hr

    def Invoke(self, emu, dispid, p_iid, lcid, flags, p_params, p_result, p_excep, p_argerr):
        server = self.server
        params = 0
        if p_params:
            p_args, p_named, count, named = struct.unpack("<IIII", emu.read(p_params, 16))
            args = bytearray()
            for i in range(count):
                value = marshal_variant(emu, server, emu.read(p_args + 16 * i, 16), self.thread)
                if value is None:
                    return DISP_E_TYPEMISMATCH
                args += value
            remote_args = server.alloc_bytes(bytes(args) or bytes(16))
            remote_named = server.alloc_bytes(emu.read(p_named, 4 * named) if named else bytes(4))
            params = server.alloc_bytes(struct.pack("<IIII", remote_args, remote_named, count, named))
        result = server.alloc(16) if p_result else 0
        excep = server.alloc(32) if p_excep else 0
        argerr = server.alloc(4) if p_argerr else 0
        hr = self._call(6, dispid, server.alloc_bytes(bytes(16)), lcid, flags, params, result, excep, argerr)
        if p_result:
            back = marshal_variant(server, emu, server.read(result, 16), self.thread)
            emu.write(p_result, back if back is not None else bytes(16))
        if p_excep:
            info = bytearray(server.read(excep, 32))
            for at in (4, 8, 12):
                bstr = struct.unpack_from("<I", info, at)[0]
                struct.pack_into("<I", info, at, _copy_bstr(server, emu, bstr))
            emu.write(p_excep, bytes(info))
        if p_argerr:
            emu.put_u32(p_argerr, server.u32(argerr))
        return hr


def _kind(iid: bytes) -> Optional[str]:
    """The interfaces a proxy is made for."""
    return {IID_IDISPATCH: "IDispatch", IID_IUNKNOWN: "IUnknown", IID_ICLASSFACTORY: "IClassFactory"}.get(iid)


def _pid(emu) -> int:
    from . import processes

    return processes.process_id(emu)


def _wide(emu, p: int) -> str:
    from .winapi import lstrlenW

    return emu.read(p, 2 * lstrlenW(emu, p)).decode("utf-16-le", "replace") if p else ""


def _copy_bstr(src, dst, bstr: int) -> int:
    if not bstr:
        return 0
    from .other import alloc_bstr, read_bstr

    return alloc_bstr(dst, read_bstr(src, bstr))


def marshal_variant(src, dst, variant: bytes, thread: int) -> Optional[bytes]:
    """A VARIANT of process `src` as process `dst` sees it, or None if it can't be marshalled."""
    vt = struct.unpack_from("<H", variant)[0]
    value = struct.unpack_from("<I", variant, 8)[0]
    head = variant[:8]
    if vt in PLAIN:
        return variant
    if vt == VT_BSTR:
        return head + struct.pack("<I", _copy_bstr(src, dst, value)) + variant[12:]
    if vt in (VT_DISPATCH, VT_UNKNOWN):
        return head + struct.pack("<I", _marshal_interface(src, dst, value, thread, vt)) + variant[12:]
    src.events.append(("COM", "unmarshalled", hex(vt)))
    return None


def _marshal_interface(src, dst, pointer: int, thread: int, vt: int) -> int:
    """An interface pointer of `src`, for `dst`: the object itself if it is a proxy for one of dst's, else a
    proxy for it."""
    if not pointer:
        return 0
    proxy = _proxy(src, pointer)
    if proxy is not None and proxy.server is dst:
        dst.vcall(proxy.remote, 1)
        return proxy.remote
    return Proxy(dst, src, _thread_of(src, thread), pointer, "IDispatch" if vt == VT_DISPATCH else "IUnknown").address


def _thread_of(emu, fallback: int) -> int:
    from . import threads

    return threads.current(emu).id if threads.current(emu) is not None else fallback


def guid_text(data: bytes) -> str:
    from .other import guid_text as text

    return text(data)


def guid_bytes(text: str) -> Optional[bytes]:
    from .other import guid_bytes as parse

    return parse(text)


# ----- an Automation client, for a run's own use ------------------------------------------------------------------

DISPATCH_METHOD, DISPATCH_PROPERTYGET, DISPATCH_PROPERTYPUT = 1, 2, 4
DISPID_PROPERTYPUT = 0xFFFFFFFD


class AutomationError(Exception):
    """An Invoke or GetIDsOfNames that failed: its HRESULT and, from EXCEPINFO, the server's description."""

    def __init__(self, name: str, hr: int, description: str = ""):
        super().__init__(f"{name}: 0x{hr:08X} {description}".rstrip())
        self.hr, self.description = hr, description


def _to_variant(emu, value) -> bytes:
    from .other import alloc_bstr

    if isinstance(value, bool):
        return struct.pack("<HHHHhHI", 11, 0, 0, 0, -1 if value else 0, 0, 0)
    if isinstance(value, int):
        return struct.pack("<HHHHiI", 3, 0, 0, 0, value, 0)
    if isinstance(value, str):
        return struct.pack("<HHHHII", VT_BSTR, 0, 0, 0, alloc_bstr(emu, value), 0)
    if isinstance(value, Dispatch):
        emu.vcall(value.pointer, 1)
        return struct.pack("<HHHHII", VT_DISPATCH, 0, 0, 0, value.pointer, 0)
    if value is None:
        return struct.pack("<HHHHII", 10, 0, 0, 0, 0x80020004, 0)  # VT_ERROR DISP_E_PARAMNOTFOUND: left out
    raise TypeError(f"no VARIANT for {value!r}")


def _from_variant(emu, data: bytes):
    from .other import read_bstr

    vt = struct.unpack_from("<H", data)[0]
    if vt in (VT_EMPTY, VT_NULL):
        return None
    if vt == VT_BSTR:
        return read_bstr(emu, struct.unpack_from("<I", data, 8)[0])
    if vt in (VT_DISPATCH, VT_UNKNOWN):
        pointer = struct.unpack_from("<I", data, 8)[0]
        return Dispatch(emu, pointer) if pointer else None
    if vt == 11:
        return struct.unpack_from("<h", data, 8)[0] != 0
    if vt in (2, 3, 22):
        return struct.unpack_from("<h" if vt == 2 else "<i", data, 8)[0]
    if vt in (17, 18, 19, 23):
        return struct.unpack_from("<B" if vt == 17 else "<H" if vt == 18 else "<I", data, 8)[0]
    if vt in (5, 7):
        return struct.unpack_from("<d", data, 8)[0]
    return ("VARIANT", vt, data[8:16].hex())


class Dispatch:
    """An IDispatch pointer in a process, called by name as a script would call it: app.call("CreateItem", 0),
    item.get("Subject"), item.put("Subject", "Hi"). Each call goes through the object's own GetIDsOfNames and
    Invoke, so it runs as the program's object model runs it."""

    def __init__(self, emu, pointer: int):
        self.emu, self.pointer = emu, pointer

    def _dispid(self, name: str) -> int:
        emu = self.emu
        p_name = emu.alloc_bytes(name.encode("utf-16-le") + b"\0\0")
        names, out = emu.alloc_bytes(struct.pack("<I", p_name)), emu.alloc(4)
        hr = emu.vcall(self.pointer, 5, emu.alloc_bytes(bytes(16)), names, 1, 0x409, out)
        if hr:
            raise AutomationError(name, hr)
        return emu.u32(out)

    def _invoke(self, name: str, flags: int, args, named: Tuple[int, ...] = ()):
        emu = self.emu
        dispid = self._dispid(name)
        values = b"".join(_to_variant(emu, a) for a in reversed(args))  # DISPPARAMS holds them last first
        p_args = emu.alloc_bytes(values) if values else 0
        p_named = emu.alloc_bytes(struct.pack(f"<{len(named)}I", *named)) if named else 0
        params = emu.alloc_bytes(struct.pack("<IIII", p_args, p_named, len(args), len(named)))
        result, excep, argerr = emu.alloc(16), emu.alloc(32), emu.alloc(4)
        hr = emu.vcall(self.pointer, 6, dispid, emu.alloc_bytes(bytes(16)), 0x409, flags, params, result, excep,
                    argerr)
        if hr:
            from .other import read_bstr

            raise AutomationError(name, hr, read_bstr(emu, emu.u32(excep + 8)) if hr == 0x80020009 else "")
        return _from_variant(emu, emu.read(result, 16))

    def call(self, name: str, *args):
        return self._invoke(name, DISPATCH_METHOD | DISPATCH_PROPERTYGET, args)

    def get(self, name: str):
        return self._invoke(name, DISPATCH_PROPERTYGET, ())

    def put(self, name: str, value) -> None:
        self._invoke(name, DISPATCH_PROPERTYPUT, (value,), (DISPID_PROPERTYPUT,))

    def release(self) -> None:
        self.emu.vcall(self.pointer, 2)


def create_object(emu, progid: str) -> Dispatch:
    """CreateObject(progid), as a script's host does it: the class from the registry, then CoCreateInstance with
    CLSCTX_LOCAL_SERVER | CLSCTX_INPROC_SERVER for IDispatch, through the program's own OLE32: the real one when the
    program has loaded it (the CD's, on Windows 95), else the ole32 stand-in."""
    from .other import CoCreateInstance

    clsid = clsid_from_progid(emu, progid)
    if clsid is None:
        raise AutomationError(progid, 0x800401F3)
    out = emu.alloc(4)
    args = (emu.alloc_bytes(clsid), 0, CLSCTX_LOCAL_SERVER | CLSCTX_INPROC_SERVER, emu.alloc_bytes(IID_IDISPATCH), out)
    ole32 = emu.module_named("OLE32.DLL")
    if ole32 is not None and "CoCreateInstance" in ole32.exports:
        hr = emu.call(ole32.exports["CoCreateInstance"], *args)
    else:
        hr = CoCreateInstance(emu, *args)
    if hr:
        raise AutomationError(progid, hr)
    return Dispatch(emu, emu.u32(out))
