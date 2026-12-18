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
KNOWN = SUPPORTED + ("ncacn_spx", "ncadg_ipx", "ncacn_nb_tcp", "ncacn_nb_nb", "ncacn_nb_ipx", "ncacn_dnet_nsp",
                     "ncacn_vns_spp", "ncacn_at_dsp", "ncadg_dnet_nsp", "ncacn_http", "ncadg_mq")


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
    if binding.protseq not in SUPPORTED:
        return None
    if binding.protseq == "ncalrpc" and name not in (network.LOCAL_HOST.lower(), "localhost", ""):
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


@api("RpcStringBindingComposeA", 6)
def RpcStringBindingComposeA(emu, p_uuid, p_protseq, p_address, p_endpoint, p_options, out):
    """`[uuid@]protseq:address[endpoint,options]`, the parts that are given, in a new string."""
    text = ""
    if _cstr(emu, p_uuid):
        text += _cstr(emu, p_uuid) + "@"
    if _cstr(emu, p_protseq):
        text += _cstr(emu, p_protseq) + ":"
    text += _cstr(emu, p_address)
    endpoint, options = _cstr(emu, p_endpoint), _cstr(emu, p_options)
    if endpoint or options:
        text += "[" + endpoint + ("," + options if options else "") + "]"
    if out:
        emu.put_u32(out, _new_string(emu, text))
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
    binding = parse_string_binding(_cstr(emu, p_text))
    if binding is None:
        return RPC_S_INVALID_STRING_BINDING
    if binding.protseq not in KNOWN:
        return RPC_S_INVALID_RPC_PROTSEQ
    if binding.protseq not in SUPPORTED:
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

from . import ndr  # noqa: E402,F401  (registers NdrClientCall and the helpers inline stubs call)
