"""Windows NT 4.0's RPC run-time (RPCRT4.DLL): bindings to servers on the machine's network, and calls through the
interpreted NDR stubs MIDL generates (NdrClientCall) or through the helpers its inline stubs call (ndr.py).

A server is Python: `serve(emu, host, server)` puts it on a host of the network (network.py), and it answers for
the interfaces in `server.interfaces`, {(interface UUID, (major, minor)): object with `call(opnum, request,
handles)`}. `request` is the call's NDR data, as the client's stub marshalled it; `call` returns the reply's NDR
data, or raises RpcFault with the status a server sends back. Each client context handle on the wire is 20 bytes
(attributes and a UUID); `handles` is the connection's set of them, so the server can tell which are its own.

The protocol sequences are those of Windows NT 4.0 with TCP/IP installed: ncacn_ip_tcp, ncacn_np, ncadg_ip_udp and
ncalrpc. Others RPC knows (ncacn_spx, ncacn_nb_*, ...) aren't supported, and a name RPC doesn't know is invalid.
ncalrpc reaches only servers on this machine. The endpoint mapper isn't modelled: a binding with no endpoint
reaches the host's server for any interface it has, as if the mapper had found it."""

from __future__ import annotations

import dataclasses

import struct
import uuid
from dataclasses import dataclass, field
from typing import Dict, Optional, Tuple

from .emu import EmuError
from .winapi import HANDLERS, api

RPC_S_OK = 0
RPC_S_INVALID_STRING_BINDING = 1700
RPC_S_WRONG_KIND_OF_BINDING = 1701
RPC_S_INVALID_BINDING = 1702
RPC_S_PROTSEQ_NOT_SUPPORTED = 1703
RPC_S_INVALID_RPC_PROTSEQ = 1704
RPC_S_INVALID_STRING_UUID = 1705
RPC_S_SERVER_UNAVAILABLE = 1722
RPC_S_UNKNOWN_IF = 1717
RPC_S_PROCNUM_OUT_OF_RANGE = 1745
RPC_S_CALL_FAILED = 1726
RPC_X_SS_IN_NULL_CONTEXT = 1775
RPC_X_SS_CONTEXT_DAMAGED = 1777
RPC_X_NULL_REF_POINTER = 1780
RPC_X_BAD_STUB_DATA = 1783

SUPPORTED = ("ncacn_ip_tcp", "ncacn_np", "ncadg_ip_udp", "ncalrpc")
# mswmsg, local RPC over window messages, is Windows 95's: its OLE32 (the Outlook 97 CD's) binds to OLE's service
# control manager with "mswmsg:[SCM]" and listens on "mswmsg:[OLE<number>]". It reaches only servers on this machine.
WINDOWS95_ONLY = ("mswmsg",)
KNOWN = SUPPORTED + WINDOWS95_ONLY + ("ncacn_spx", "ncadg_ipx", "ncacn_nb_tcp", "ncacn_nb_nb", "ncacn_nb_ipx",
                                      "ncacn_dnet_nsp", "ncacn_vns_spp", "ncacn_at_dsp", "ncadg_dnet_nsp", "ncacn_http",
                                      "ncadg_mq")


def supported(emu) -> tuple:
    """The protocol sequences the machine's RPC has: SUPPORTED, and mswmsg on Windows 95."""
    from .winapi import is_windows95

    return SUPPORTED + WINDOWS95_ONLY if is_windows95(emu) else SUPPORTED


class RpcFault(Exception):
    """A call the server refused or failed: `status` is what the client's stub raises."""

    def __init__(self, status: int):
        super().__init__(f"RPC status {status}")
        self.status = status


@dataclass
class Binding:
    protseq: str
    host: str
    endpoint: str = ""
    options: str = ""
    object_uuid: str = ""
    auth: Tuple[int, int] = (0, 0)  # authentication level and service, from RpcBindingSetAuthInfo
    principal: str = ""


def _state(emu) -> dict:
    return emu.state.setdefault("rpc", {"bindings": {}, "contexts": {}})


def _servers(emu) -> dict:
    """The RPC servers by host name: the network's, so every process on the machine reaches them."""
    from . import network

    return network.network(emu).setdefault("rpc_servers", {})


def serve(emu, host: str, server) -> None:
    """Put an RPC server on `host` (a name on the machine's network, or the machine itself)."""
    _servers(emu)[host.lower()] = server


def stop_serving(emu, host: str) -> None:
    """Take the RPC server off `host`, as when its service stops: the name still resolves, but every bind and call
    to it fails with RPC_S_SERVER_UNAVAILABLE until `serve` puts a server there again."""
    _servers(emu).pop(host.lower(), None)


def _server_for(emu, binding: Binding):
    from . import network

    name = binding.host.lstrip("\\").lower() or network.LOCAL_HOST.lower()  # \\SERVER for named pipes
    if binding.protseq not in supported(emu):
        return None
    if binding.protseq in ("ncalrpc",) + WINDOWS95_ONLY and name not in (network.LOCAL_HOST.lower(), "localhost", ""):
        return None
    servers = _servers(emu)
    if name in servers:
        return servers[name]
    address = network.network(emu)["hosts"].get(name, name)
    return next((s for h, s in servers.items() if network.network(emu)["hosts"].get(h) == address), None)


# ----- string bindings and binding handles ----------------------------------------------------------------------


def _cstr(emu, p) -> str:
    return emu.cstr(p).decode("cp1252") if p else ""


def _new_string(emu, text: str) -> int:
    return emu.alloc_bytes(text.encode("cp1252") + b"\0")


def _wstr(emu, p) -> str:
    from .mapi import _wstr as read_wide

    return read_wide(emu, p) if p else ""


def _new_wstring(emu, text: str) -> int:
    return emu.alloc_bytes(text.encode("utf-16-le") + b"\0\0")


def compose(object_uuid: str, protseq: str, address: str, endpoint: str, options: str) -> str:
    """`[uuid@]protseq:address[endpoint,options]`, of the parts that are given."""
    text = (object_uuid + "@" if object_uuid else "") + (protseq + ":" if protseq else "") + address
    if endpoint or options:
        text += "[" + endpoint + ("," + options if options else "") + "]"
    return text


@api("RpcStringBindingComposeA", 6)
def RpcStringBindingComposeA(emu, p_uuid, p_protseq, p_address, p_endpoint, p_options, out):
    """`[uuid@]protseq:address[endpoint,options]`, the parts that are given, in a new string."""
    text = compose(*(_cstr(emu, p) for p in (p_uuid, p_protseq, p_address, p_endpoint, p_options)))
    if out:
        emu.put_u32(out, _new_string(emu, text))
    return RPC_S_OK


@api("RpcStringBindingComposeW", 6)
def RpcStringBindingComposeW(emu, p_uuid, p_protseq, p_address, p_endpoint, p_options, out):
    text = compose(*(_wstr(emu, p) for p in (p_uuid, p_protseq, p_address, p_endpoint, p_options)))
    if out:
        emu.put_u32(out, _new_wstring(emu, text))
    return RPC_S_OK


@api("RpcStringBindingParseW", 6)
def RpcStringBindingParseW(emu, p_text, p_uuid, p_protseq, p_address, p_endpoint, p_options):
    """The parts of a string binding, each in a new string (an empty one for a part it doesn't have), for each
    pointer given."""
    binding = parse_string_binding(_wstr(emu, p_text))
    if binding is None:
        return RPC_S_INVALID_STRING_BINDING
    for p, part in ((p_uuid, binding.object_uuid), (p_protseq, binding.protseq), (p_address, binding.host),
                    (p_endpoint, binding.endpoint), (p_options, binding.options)):
        if p:
            emu.put_u32(p, _new_wstring(emu, part))
    return RPC_S_OK


def parse_string_binding(text: str) -> Optional[Binding]:
    object_uuid = ""
    if "@" in text.split(":", 1)[0]:
        object_uuid, text = text.split("@", 1)
    if ":" not in text:
        return None
    protseq, rest = text.split(":", 1)
    endpoint = options = ""
    if "[" in rest:
        rest, inner = rest.split("[", 1)
        if not inner.endswith("]"):
            return None
        inner = inner[:-1]
        endpoint, _, options = inner.partition(",")
    return Binding(protseq.lower(), rest, endpoint, options, object_uuid)


@api("RpcBindingFromStringBindingA", 2)
def RpcBindingFromStringBindingA(emu, p_text, out):
    return _binding_from_string(emu, _cstr(emu, p_text), out)


@api("RpcBindingFromStringBindingW", 2)
def RpcBindingFromStringBindingW(emu, p_text, out):
    return _binding_from_string(emu, _wstr(emu, p_text), out)


def _binding_from_string(emu, text: str, out) -> int:
    binding = parse_string_binding(text)
    if binding is None:
        return RPC_S_INVALID_STRING_BINDING
    if binding.protseq not in KNOWN:
        return RPC_S_INVALID_RPC_PROTSEQ
    if binding.protseq not in supported(emu):
        return RPC_S_PROTSEQ_NOT_SUPPORTED
    handle = emu.alloc(16)
    _state(emu)["bindings"][handle] = binding
    emu.events.append(("RpcBinding", binding.protseq, binding.host, binding.endpoint))
    emu.put_u32(out, handle)
    return RPC_S_OK


def binding(emu, handle: int) -> Binding:
    found = _state(emu)["bindings"].get(handle)
    if found is None:
        raise RpcFault(RPC_S_INVALID_BINDING)
    return found


@api("RpcStringFreeA", 1)
def RpcStringFreeA(emu, p):
    if p:
        emu.put_u32(p, 0)
    return RPC_S_OK


HANDLERS["RpcStringFreeW"] = (RpcStringFreeA, 1)


@api("RpcBindingToStringBindingW", 2)
def RpcBindingToStringBindingW(emu, handle, out):
    """The binding as a string binding, in a new string."""
    found = _state(emu)["bindings"].get(handle)
    if found is None:
        return RPC_S_INVALID_BINDING
    emu.put_u32(out, _new_wstring(emu, compose(found.object_uuid, found.protseq, found.host, found.endpoint,
                                               found.options)))
    return RPC_S_OK


@api("RpcBindingFree", 1)
def RpcBindingFree(emu, p):
    handle = emu.u32(p) if p else 0
    if handle not in _state(emu)["bindings"]:
        return RPC_S_INVALID_BINDING
    del _state(emu)["bindings"][handle]
    emu.put_u32(p, 0)
    return RPC_S_OK


@api("RpcBindingReset", 1)
def RpcBindingReset(emu, handle):
    """Forget the endpoint, so the next call asks the endpoint mapper again."""
    if handle not in _state(emu)["bindings"]:
        return RPC_S_INVALID_BINDING
    _state(emu)["bindings"][handle].endpoint = ""
    return RPC_S_OK


@api("RpcBindingSetAuthInfoA", 6)
def RpcBindingSetAuthInfoA(emu, handle, p_principal, level, service, identity, authz):
    if handle not in _state(emu)["bindings"]:
        return RPC_S_INVALID_BINDING
    found = _state(emu)["bindings"][handle]
    found.auth, found.principal = (level, service), _cstr(emu, p_principal)
    emu.events.append(("RpcBindingSetAuthInfo", found.principal, level, service))
    return RPC_S_OK


@api("RpcBindingInqAuthInfoA", 6)
def RpcBindingInqAuthInfoA(emu, handle, p_principal, p_level, p_service, p_identity, p_authz):
    if handle not in _state(emu)["bindings"]:
        return RPC_S_INVALID_BINDING
    found = _state(emu)["bindings"][handle]
    if not found.auth[0]:
        return 1747  # RPC_S_BINDING_HAS_NO_AUTH
    for p, value in ((p_principal, _new_string(emu, found.principal)), (p_level, found.auth[0]),
                     (p_service, found.auth[1]), (p_identity, 0), (p_authz, 0)):
        if p:
            emu.put_u32(p, value)
    return RPC_S_OK


@api("RpcNetworkIsProtseqValidA", 1)
def RpcNetworkIsProtseqValidA(emu, p_protseq):
    protseq = _cstr(emu, p_protseq).lower()
    if protseq in SUPPORTED:
        return RPC_S_OK
    return RPC_S_PROTSEQ_NOT_SUPPORTED if protseq in KNOWN else RPC_S_INVALID_RPC_PROTSEQ


@api("RpcMgmtSetComTimeout", 2)
def RpcMgmtSetComTimeout(emu, handle, timeout):
    if handle not in _state(emu)["bindings"]:
        return RPC_S_INVALID_BINDING
    return RPC_S_OK


@api("RpcMgmtEnableIdleCleanup", 0)
def RpcMgmtEnableIdleCleanup(emu):
    """Lets the run-time close a client's idle network connections. It has no arguments and returns RPC_S_OK
    (Microsoft's RpcMgmtEnableIdleCleanup; Wine's rpcrt4 returns RPC_S_OK too). The harness's connections cost
    nothing while idle, so there is nothing to close."""
    return RPC_S_OK


# ----- context handles ------------------------------------------------------------------------------------------
# A client context handle is the address of a block the run-time keeps: its 20 bytes on the wire (attributes, then
# the server's UUID for it) and the binding it was made on.


def contexts(emu) -> Dict[int, Tuple[bytes, int]]:
    return _state(emu)["contexts"]


def context_wire(emu, handle: int) -> bytes:
    if not handle:
        return bytes(20)
    found = contexts(emu).get(handle)
    if found is None:
        raise RpcFault(RPC_X_SS_CONTEXT_DAMAGED)
    return found[0]


def context_from_wire(emu, wire: bytes, old: int, bind: int) -> int:
    """The client handle for the 20 bytes the server sent back: none (0) when the UUID is nil, else the old handle
    updated or a new one."""
    if wire[4:] == bytes(16):
        if old and old in contexts(emu):
            _state(emu)["bindings"].pop(contexts(emu).pop(old)[1], None)
        return 0
    if old and old in contexts(emu):
        contexts(emu)[old] = (wire, contexts(emu)[old][1])
        return old
    # The context handle keeps its own copy of the binding, as the run-time does: the program may free the
    # binding handle it made the call on and go on using the context handle.
    own = emu.alloc(16)
    _state(emu)["bindings"][own] = dataclasses.replace(binding(emu, bind))
    handle = emu.alloc(24)
    emu.write(handle, wire)
    contexts(emu)[handle] = (wire, own)
    return handle


def context_binding(emu, handle: int) -> int:
    found = contexts(emu).get(handle)
    if found is None:
        raise RpcFault(RPC_X_SS_IN_NULL_CONTEXT if not handle else RPC_X_SS_CONTEXT_DAMAGED)
    return found[1]


@api("RpcSsDestroyClientContext", 1)
def RpcSsDestroyClientContext(emu, p):
    handle = emu.u32(p) if p else 0
    contexts(emu).pop(handle, None)
    if p:
        emu.put_u32(p, 0)
    return RPC_S_OK


@api("RpcSmDestroyClientContext", 1)
def RpcSmDestroyClientContext(emu, p):
    """The client's context handle let go of without a call to the server, and *p made NULL; a handle the run-time
    doesn't have gives RPC_X_SS_CONTEXT_MISMATCH (Microsoft's RpcSmDestroyClientContext; Wine's ndr_contexthandle.c)."""
    handle = emu.u32(p)
    emu.put_u32(p, 0)
    found = contexts(emu).pop(handle, None) if handle else None
    if found is None:
        return RPC_X_SS_CONTEXT_MISMATCH
    _state(emu)["bindings"].pop(found[1], None)
    return RPC_S_OK


@api("NDRCContextBinding", 1)
def NDRCContextBinding(emu, handle):
    try:
        return context_binding(emu, handle)
    except RpcFault as fault:
        return raise_status(emu, fault.status)


# ----- calls ----------------------------------------------------------------------------------------------------


def interface_id(emu, p_interface: int) -> Tuple[str, Tuple[int, int]]:
    """An RPC_CLIENT_INTERFACE's interface: its UUID and version."""
    raw = emu.read(p_interface + 4, 20)
    return str(uuid.UUID(bytes_le=bytes(raw[:16]))), struct.unpack("<HH", raw[16:20])


def transact(emu, bind: int, p_interface: int, opnum: int, request: bytes) -> bytes:
    """Send one call on binding handle `bind` and return the reply's NDR data. Raises RpcFault."""
    found = binding(emu, bind)
    server = _server_for(emu, found)
    if server is None:
        listener = _program_server(emu, found)
        if listener is not None:
            return _call_program(emu, listener, found, p_interface, opnum, request)
        emu.events.append(("RpcUnavailable", found.protseq, found.host))
        raise RpcFault(RPC_S_SERVER_UNAVAILABLE)
    ident = interface_id(emu, p_interface)
    handler = server.interfaces.get(ident)
    if handler is None:
        raise RpcFault(RPC_S_UNKNOWN_IF)
    emu.events.append(("RpcCall", ident[0], opnum, found.protseq, found.host))
    log = emu.state.setdefault("rpc_log", [])
    log.append((ident, opnum, bytes(request)))
    reply = handler.call(opnum, bytes(request), {wire for wire, _ in contexts(emu).values()})
    log.append((ident, opnum, bytes(reply)))
    return reply


def raise_status(emu, status: int):
    """RpcRaiseException: the status as an exception, which the stub's caller catches (RpcTryExcept)."""
    from . import seh

    emu.events.append(("RpcRaiseException", status))
    return seh.RaiseException(emu, status, seh.EXCEPTION_NONCONTINUABLE, 0, 0)


HANDLERS["RpcRaiseException"] = (raise_status, 1)

# ----- a server in the program ---------------------------------------------------------------------------------
# A program serves RPC itself as Microsoft's RpcServerUseProtseqEp, RpcServerRegisterIf and RpcServerListen describe:
# the endpoints it listens on, the interfaces it offers (their RPC_SERVER_INTERFACE), and whether it listens. The
# endpoints are the machine's (the network's "rpc_endpoints", {(protseq, endpoint in lower case): process id}), so two
# programs can't both have one. Statuses are those Microsoft documents for each call.

RPC_S_ALREADY_LISTENING = 1713
RPC_S_NO_PROTSEQS_REGISTERED = 1714
RPC_S_NOT_LISTENING = 1715
RPC_S_ALREADY_REGISTERED = 1711
RPC_S_UNKNOWN_IF_SERVER = 1717
RPC_S_DUPLICATE_ENDPOINT = 1740


def _server(emu) -> dict:
    return _state(emu).setdefault("server", {"endpoints": [], "interfaces": {}, "listening": False})


def _endpoints(emu) -> dict:
    from . import network

    return network.network(emu).setdefault("rpc_endpoints", {})


@api("RpcServerUseProtseqEpW", 4)
def RpcServerUseProtseqEpW(emu, p_protseq, max_calls, p_endpoint, security):
    """Listen on the protocol sequence at the endpoint. RPC_S_DUPLICATE_ENDPOINT when another program of the machine
    has it."""
    from .processes import process_id

    protseq, endpoint = _wstr(emu, p_protseq).lower(), _wstr(emu, p_endpoint)
    if protseq not in KNOWN:
        return RPC_S_INVALID_RPC_PROTSEQ
    if protseq not in supported(emu):
        return RPC_S_PROTSEQ_NOT_SUPPORTED
    key = (protseq, endpoint.lower())
    owner = _endpoints(emu).get(key)
    if owner is not None and owner != process_id(emu):
        return RPC_S_DUPLICATE_ENDPOINT
    _endpoints(emu)[key] = process_id(emu)
    from . import threads

    _server(emu).setdefault("endpoint_threads", {})[key] = threads.current(emu).id  # mswmsg: whose window serves it
    if (protseq, endpoint) not in _server(emu)["endpoints"]:
        _server(emu)["endpoints"].append((protseq, endpoint))
    emu.events.append(("RpcServerUseProtseqEp", protseq, endpoint))
    return RPC_S_OK


@api("I_RpcServerUnregisterEndpointW", 2)
def I_RpcServerUnregisterEndpointW(emu, p_protseq, p_endpoint):
    """Stop listening at the endpoint (RPC's internal counterpart of RpcServerUseProtseqEp, which OLE32 calls)."""
    protseq, endpoint = _wstr(emu, p_protseq).lower(), _wstr(emu, p_endpoint)
    _endpoints(emu).pop((protseq, endpoint.lower()), None)
    if (protseq, endpoint) in _server(emu)["endpoints"]:
        _server(emu)["endpoints"].remove((protseq, endpoint))
    return RPC_S_OK


@api("RpcServerRegisterIf", 3)
def RpcServerRegisterIf(emu, p_interface, p_type, p_epv):
    """Offer an interface (an RPC_SERVER_INTERFACE: its UUID and version at +4) with the manager entry points."""
    ident = interface_id(emu, p_interface)
    _server(emu)["interfaces"][ident] = (p_interface, p_epv)
    emu.events.append(("RpcServerRegisterIf", ident[0], ident[1]))
    return RPC_S_OK


@api("RpcServerUnregisterIf", 3)
def RpcServerUnregisterIf(emu, p_interface, p_type, wait):
    """Stop offering an interface, or every interface when p_interface is NULL."""
    interfaces = _server(emu)["interfaces"]
    if not p_interface:
        interfaces.clear()
        return RPC_S_OK
    return RPC_S_OK if interfaces.pop(interface_id(emu, p_interface), None) else RPC_S_UNKNOWN_IF_SERVER


@api("RpcServerListen", 3)
def RpcServerListen(emu, min_threads, max_calls, dont_wait):
    """Start listening: RPC_S_NO_PROTSEQS_REGISTERED with no endpoint, RPC_S_ALREADY_LISTENING when it listens
    already. With dont_wait it returns at once, as OLE32 asks; a program that waits here is not modelled."""
    server = _server(emu)
    if not server["endpoints"]:
        return RPC_S_NO_PROTSEQS_REGISTERED
    if server["listening"]:
        return RPC_S_ALREADY_LISTENING
    if not dont_wait:
        raise EmuError("rpc", "RpcServerListen waiting until listening stops isn't modelled", 0)
    server["listening"] = True
    return RPC_S_OK


@api("RpcMgmtIsServerListening", 1)
def RpcMgmtIsServerListening(emu, handle):
    """Whether this program listens (handle NULL): RPC_S_OK or RPC_S_NOT_LISTENING. A binding to another server is
    asked of that server [not modelled]."""
    if handle:
        raise EmuError("rpc", "RpcMgmtIsServerListening on another server isn't modelled", 0)
    return RPC_S_OK if _server(emu)["listening"] else RPC_S_NOT_LISTENING


@api("RpcMgmtStopServerListening", 1)
def RpcMgmtStopServerListening(emu, handle):
    if handle:
        raise EmuError("rpc", "RpcMgmtStopServerListening on another server isn't modelled", 0)
    if not _server(emu)["listening"]:
        return RPC_S_NOT_LISTENING
    _server(emu)["listening"] = False
    return RPC_S_OK


@api("RpcMgmtWaitServerListen", 0)
def RpcMgmtWaitServerListen(emu):
    """Returns once the program has stopped listening: at once, as no call is ever in progress when it is asked."""
    return RPC_S_OK if not _server(emu)["listening"] else RPC_S_ALREADY_LISTENING


@api("RpcServerInqBindings", 1)
def RpcServerInqBindings(emu, out):
    """An RPC_BINDING_VECTOR (Count, then the handles) of a binding to each endpoint the program listens on."""
    endpoints = _server(emu)["endpoints"]
    if not endpoints:
        return RPC_S_NO_BINDINGS
    vector = emu.alloc(4 + 4 * len(endpoints))
    emu.put_u32(vector, len(endpoints))
    for index, (protseq, endpoint) in enumerate(endpoints):
        handle = emu.alloc(16)
        _state(emu)["bindings"][handle] = Binding(protseq, "", endpoint)
        emu.put_u32(vector + 4 + 4 * index, handle)
    emu.put_u32(out, vector)
    return RPC_S_OK


RPC_S_NO_BINDINGS = 1718


# ----- calls to a server in a program --------------------------------------------------------------------------
# A call on Windows 95's mswmsg to an endpoint that a program of the machine listens on runs that program's server
# stub. The window-message transport posts the call to the RPC window of the server thread, whose message loop
# dispatches it to RPC's window procedure, which calls the stub (US patent 6,226,689, Microsoft's description of
# this transport: "the server 40 keeps track of a window handle per server thread", and the server thread "picks up
# and dispatches the windows message" to the server stub). The CD's OLE32 gives each thread its own endpoint,
# OLE%-08.8X with a number kept in that thread's OLE data (0x19E0284D), and calls RpcServerUseProtseqEpW for it on
# that thread, so the server thread is the one that made the endpoint. Here the stub runs at once as that thread: RPC
# fills an RPC_MESSAGE with the request (Buffer, BufferLength, ProcNum, the interface) and calls the stub its
# RPC_SERVER_INTERFACE's DispatchTable has for the procedure; the stub leaves the reply in the message's Buffer
# (I_RpcGetBuffer).
# RPC_SERVER_INTERFACE: Length 0x00, InterfaceId 0x04, TransferSyntax 0x18, DispatchTable 0x2C. RPC_DISPATCH_TABLE:
# DispatchTableCount 0x00, DispatchTable 0x04.


def _program_server(emu, found: Binding):
    """(the process, its server state) listening at the binding's endpoint on this machine, or None."""
    from . import network, processes

    if found.protseq != "mswmsg" or found.protseq not in supported(emu) or not found.endpoint:
        return None
    if found.host.lstrip("\\").lower() not in (network.LOCAL_HOST.lower(), "localhost", ""):
        return None
    pid = _endpoints(emu).get((found.protseq, found.endpoint.lower()))
    process = processes.processes(emu).get(pid) if pid is not None else None
    if process is None or not _server(process)["listening"]:
        return None
    return process, _server(process)


def _call_program(emu, listener, found: Binding, p_client_interface: int, opnum: int, request: bytes) -> bytes:
    from . import com

    process, server = listener
    ident = interface_id(emu, p_client_interface)
    if ident not in server["interfaces"]:
        raise RpcFault(RPC_S_UNKNOWN_IF)
    p_interface = server["interfaces"][ident][0]
    table = process.u32(p_interface + 0x2C)
    if opnum >= process.u32(table):
        raise RpcFault(RPC_S_PROCNUM_OUT_OF_RANGE)
    stub = process.u32(process.u32(table + 4) + 4 * opnum)
    emu.events.append(("RpcCall", ident[0], opnum, found.protseq, found.host))

    def run() -> bytes:
        handle = process.alloc(16)
        _state(process)["bindings"][handle] = dataclasses.replace(found)
        buf = process.alloc(len(request) + 8)
        process.write(buf, request)
        message = process.alloc(0x2C)
        process.write(message, struct.pack("<11I", handle, 0x10, buf, len(request), opnum, p_interface + 0x18,
                                           p_interface, 0, 0, 0, 0))
        process.call(stub, message)
        return process.read(process.u32(message + 8), process.u32(message + 0x0C))

    log = emu.state.setdefault("rpc_log", [])
    log.append((ident, opnum, bytes(request)))
    thread = server.get("endpoint_threads", {}).get((found.protseq, found.endpoint.lower()), 0)
    reply = com._call_as(process, thread, run)
    log.append((ident, opnum, bytes(reply)))
    return reply


@api("I_RpcGetBuffer", 1)
def I_RpcGetBuffer(emu, message):
    """A buffer of the message's BufferLength, for a server stub's reply (or a client's request)."""
    length = emu.u32(message + 0x0C)
    buf = emu.alloc(length + 8)
    emu.write(buf, bytes(length + 8))
    emu.put_u32(message + 8, buf)
    return RPC_S_OK


# A server's context handles: an NDR_SCONTEXT for each, whose user context (offset 8) the manager routine sets, by the
# UUID it has on the wire. A nil UUID is a new context; a context the manager leaves NULL is closed when the reply
# is marshalled (Wine's NDRSContextUnmarshall2 and NDRSContextMarshall2).
SCONTEXT_USER = 8
RPC_X_SS_CONTEXT_MISMATCH = 6


def _server_contexts(emu) -> dict:
    """{UUID: NDR_SCONTEXT address}, and the reverse under "by_address"."""
    return _state(emu).setdefault("server_contexts", {"by_uuid": {}, "by_address": {}, "count": 0})


def server_context_from_wire(emu, wire: bytes) -> int:
    table = _server_contexts(emu)
    if wire[4:20] == bytes(16):
        context = emu.alloc(12)
        emu.write(context, bytes(12))
        return context
    context = table["by_uuid"].get(bytes(wire[4:20]))
    if context is None:
        raise RpcFault(RPC_X_SS_CONTEXT_MISMATCH)
    return context


def server_context_wire(emu, context: int) -> bytes:
    """The 20 bytes for the context: its UUID (a new one the first time), or a nil one once the user context is NULL,
    which closes it."""
    table = _server_contexts(emu)
    known = table["by_address"].get(context)
    if not emu.u32(context + SCONTEXT_USER):
        if known is not None:
            del table["by_uuid"][known], table["by_address"][context]
        return bytes(20)
    if known is None:
        table["count"] += 1
        known = struct.pack("<IHH", table["count"], 0, 0x4000) + b"\x80\x00HARNES"  # deterministic, as CoCreateGuid
        table["by_uuid"][known], table["by_address"][context] = context, known
    return bytes(4) + known


@api("NDRSContextUnmarshall", 2)
def NDRSContextUnmarshall(emu, p_wire, representation):
    """The context the 20 bytes at p_wire name; with p_wire NULL a new one, for an [out] context handle (as a MIDL
    server stub asks for one)."""
    try:
        return server_context_from_wire(emu, emu.read(p_wire, 20) if p_wire else bytes(20))
    except RpcFault as fault:
        return raise_status(emu, fault.status)


@api("NDRSContextMarshall", 3)
def NDRSContextMarshall(emu, context, p_wire, rundown):
    emu.write(p_wire, server_context_wire(emu, context))
    return 0


@api("I_RpcBindingSetAsync", 2)
def I_RpcBindingSetAsync(emu, handle, blocking_fn):
    """Make calls on the binding asynchronous: RPC calls `blocking_fn` (OLE's modal loop) while a call waits. Kept
    with the binding (Wine's I_RpcBindingSetAsync keeps it too)."""
    if handle not in _state(emu)["bindings"]:
        return RPC_S_INVALID_BINDING
    _state(emu).setdefault("blocking", {})[handle] = blocking_fn
    return RPC_S_OK


RPC_FLAGS_VALID_BIT = 0x8000


@api("I_RpcAsyncSendReceive", 2)
def I_RpcAsyncSendReceive(emu, message, context):
    """Send the RPC_MESSAGE's request (Buffer, BufferLength) and put the reply in its place. The call is made at
    once, so it never waits and the binding's blocking function isn't called [the harness's calls finish at once]."""
    request = emu.read(emu.u32(message + 8), emu.u32(message + 0x0C))
    try:
        reply = transact(emu, emu.u32(message), emu.u32(message + 0x18), emu.u32(message + 0x10) & ~RPC_FLAGS_VALID_BIT,
                         request)
    except RpcFault as fault:
        return fault.status
    buf = emu.alloc(len(reply) + 8)
    emu.write(buf, reply)
    emu.put_u32(message + 4, 0x10)  # NDR_LOCAL_DATA_REPRESENTATION
    emu.put_u32(message + 8, buf)
    emu.put_u32(message + 0x0C, len(reply))
    return RPC_S_OK


@api("I_RpcFreeBuffer", 1)
def I_RpcFreeBuffer(emu, message):
    emu.put_u32(message + 8, 0)
    return RPC_S_OK


@api("RpcBindingVectorFree", 1)
def RpcBindingVectorFree(emu, p):
    """Free the vector's bindings and the vector, and set *p to NULL."""
    vector = emu.u32(p)
    for index in range(emu.u32(vector)):
        _state(emu)["bindings"].pop(emu.u32(vector + 4 + 4 * index), None)
    emu.put_u32(p, 0)
    return RPC_S_OK


# Windows 95's mswmsg transport carries calls in window messages: each thread that serves or calls through it has a
# hidden window of RPC's own, which I_RpcGetThreadWindowHandle gives. The CD's OLE32 asks for it when it sets up a
# thread's channel (0x19E26F3A, 0x19E2CF19) and only takes that window's messages from WM_USER to 0x7FFF with
# PeekMessage; nothing reads the window's class or style (OLE32's one GetClassNameA, at 0x19E4674D, looks for its own
# "SrvrWndClass" windows). So the window here is made from a class with no name and has no style; messages that would
# carry calls aren't modelled (calls are made at once, by transact).
RPC_WINDOW_CLASS = ""


def _rpc_window_proc(emu, win, msg, wparam, lparam):
    from . import user32

    return user32.default_proc(emu, win.hwnd, msg, wparam, lparam)


@api("I_RpcGetThreadWindowHandle", 1)
def I_RpcGetThreadWindowHandle(emu, out):
    from . import threads, user32

    windows = _state(emu).setdefault("thread_windows", {})
    thread = threads.current_id(emu)
    hwnd = windows.get(thread)
    if hwnd not in user32.windows(emu):
        classes = user32._state(emu)["classes"]
        if RPC_WINDOW_CLASS.upper() not in classes:
            classes[RPC_WINDOW_CLASS.upper()] = user32.WindowClass(RPC_WINDOW_CLASS, 0, 0,
                                                                   python_proc=_rpc_window_proc)
        hwnd = windows[thread] = user32.create_window(emu, 0, emu.alloc_bytes(RPC_WINDOW_CLASS.encode() + b"\0"), 0,
                                                      0, 0, 0, 0, 0, 0, 0, 0, 0)  # never shown
    emu.put_u32(out, hwnd)
    return RPC_S_OK if hwnd else 14  # ERROR_OUTOFMEMORY


@api("I_RpcSsDontSerializeContext", 0)
def I_RpcSsDontSerializeContext(emu):
    """Let the server's context handles be used by several calls at once; nothing the model keeps."""
    return 0


from . import ndr  # noqa: E402,F401  (registers NdrClientCall and the helpers inline stubs call)
from . import ndrole  # noqa: E402,F401  (registers the COM proxy and stub engine)
