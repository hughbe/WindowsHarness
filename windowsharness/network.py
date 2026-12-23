"""The machine's network, and Windows Sockets 1.1 (WSOCK32.DLL) on it.

The network is the machine's (processes.py shares it): host names, and servers listening on an address and port.
A server is Python: `listen(emu, address, port, factory)` registers it, and each connection gets its own object
from `factory()`. That object has:
- `opened()`: the bytes the server sends first (a greeting), or b"";
- `received(data)`: the bytes it answers to what the program sent, or b"";
- `closed`: True once the server has closed the connection (after QUIT, say).
The server answers at once, so what the program reads is there as soon as it has sent what the answer needs.

Stream (TCP) sockets connect to servers; there is no listening. Datagram (UDP) sockets bind to an address and port
and send and receive datagrams: one sent to an address and port where a server listens for datagrams
(`listen_datagrams(emu, address, port, handler)`, handler(data, source) -> reply datagrams) goes to that server, and a
server sends one to a program with `send_datagram`. Each call does what Windows NT 4.0's does, and a blocking call
waits as any wait does (threads.wait). A connection to an address and port where no server listens is refused
(WSAECONNREFUSED); a datagram sent there is lost, as UDP loses it."""

from __future__ import annotations

import socket as _pysocket
import struct
from dataclasses import dataclass, field
from typing import Callable, Dict, Optional, Tuple

from .winapi import HANDLERS, api

AF_INET, SOCK_STREAM, SOCK_DGRAM, IPPROTO_TCP, IPPROTO_UDP = 2, 1, 2, 6, 17
SOL_SOCKET, SO_TYPE, SO_MAX_MSG_SIZE = 0xFFFF, 0x1008, 0x2003
MAX_DATAGRAM = 65467  # Windows NT 4.0's iMaxUdpDg
INVALID_SOCKET = SOCKET_ERROR = 0xFFFFFFFF
INADDR_NONE = 0xFFFFFFFF
FD_SETSIZE = 64
WSAEINTR, WSAEBADF, WSAEFAULT, WSAEINVAL = 10004, 10009, 10014, 10022
WSAENOTSOCK, WSAEAFNOSUPPORT, WSAEISCONN, WSAENOTCONN = 10038, 10047, 10056, 10057
WSAESOCKTNOSUPPORT, WSAECONNRESET, WSAECONNREFUSED = 10044, 10054, 10061
WSAEMSGSIZE, WSAENOPROTOOPT, WSAEADDRINUSE = 10040, 10042, 10048
WSAVERNOTSUPPORTED, WSANOTINITIALISED, WSAHOST_NOT_FOUND = 10092, 10093, 11001
LOCAL_HOST, LOCAL_ADDRESS = "WORKSTATION", "10.0.0.1"


def network(emu) -> dict:
    """{"hosts": {name in lower case: dotted address}, "servers": {(address, port): factory}}, the machine's."""
    net = emu.state.setdefault("network", {})
    net.setdefault("hosts", {LOCAL_HOST.lower(): LOCAL_ADDRESS, "localhost": "127.0.0.1"})
    net.setdefault("servers", {})
    return net


def add_host(emu, name: str, address: str) -> None:
    network(emu)["hosts"][name.lower()] = address


def listen(emu, address: str, port: int, factory: Callable[[], object]) -> None:
    network(emu)["servers"][(address, port)] = factory


def listen_datagrams(emu, address: str, port: int, handler: Callable[[bytes, tuple], object]) -> None:
    network(emu).setdefault("datagram_servers", {})[(address, port)] = handler


def send_datagram(emu, address: str, port: int, data: bytes, source: Tuple[str, int]) -> bool:
    """A datagram from `source` to the socket bound to `address` and `port` (or to any address and that port).
    False when no socket is bound there: the datagram is lost."""
    for sock in _bound(emu):
        if sock.kind == SOCK_DGRAM and sock.local and sock.local[1] == port and sock.local[0] in (address, "0.0.0.0"):
            sock.datagrams.append((bytes(data), source))
            return True
    return False


@dataclass
class Socket:
    kind: int
    peer: Optional[Tuple[str, int]] = None
    server: object = None
    incoming: bytearray = field(default_factory=bytearray)
    shut: bool = False  # the server has closed its end
    local: Optional[Tuple[str, int]] = None  # a datagram socket's bound address and port
    datagrams: list = field(default_factory=list)  # (data, (address, port)) received and not yet read


def _sockets(emu) -> Dict[int, Socket]:
    """This process's sockets, by handle."""
    return emu.state.setdefault("sockets", {})


def _bound(emu) -> list:
    """The machine's bound sockets, every process's: a port is the machine's, not a process's."""
    return network(emu).setdefault("bound", [])


def unbind(emu, sock: "Socket") -> None:
    """Free `sock`'s port: it is closed, or its process has ended."""
    _bound(emu)[:] = [other for other in _bound(emu) if other is not sock]


def _free_port(emu) -> int:
    taken = {other.local[1] for other in _bound(emu)}
    return next(p for p in range(1025, 5000) if p not in taken)


def _started(emu) -> bool:
    if emu.state.get("winsock_started", 0) > 0:
        return True
    emu.last_error = WSANOTINITIALISED
    return False


def _socket(emu, s: int) -> Optional[Socket]:
    sock = _sockets(emu).get(s)
    if sock is None:
        emu.last_error = WSAENOTSOCK
    return sock


def _take_reply(sock: Socket, reply) -> None:
    if reply:
        sock.incoming += reply
    if getattr(sock.server, "closed", False):
        sock.shut = True


# ----- start and end -------------------------------------------------------------------------------------------


@api("WSAStartup", 2)
def WSAStartup(emu, version, p_data):
    """WSADATA: wVersion, wHighVersion, szDescription[257], szSystemStatus[129], iMaxSockets, iMaxUdpDg,
    lpVendorInfo, as Wine's WSAStartup fills it (dlls/ws2_32/socket.c; WSOCK32's WSAStartup is ws2_32's,
    dlls/wsock32/wsock32.spec). wVersion is the version asked for, 1.1 for 1.x past 1.1, and 2.2 past 2.2 or for
    major version 0; wHighVersion is 2.2; the description is "WinSock 2.0" and the status "Running"; a 1.x caller
    gets iMaxSockets 32767 and iMaxUdpDg 65467, others 0; lpVendorInfo isn't filled. Major version 0 is refused
    (WSAVERNOTSUPPORTED)."""
    major, minor = version & 0xFF, (version >> 8) & 0xFF
    if p_data:
        if not major or major > 2 or (major == 2 and minor > 2):
            given = 0x0202
        elif major == 1 and minor > 1:
            given = 0x0101
        else:
            given = version & 0xFFFF
        description = b"WinSock 2.0".ljust(257, b"\0")
        status = b"Running".ljust(129, b"\0")
        limits = (32767, 65467) if major == 1 else (0, 0)
        emu.write(p_data, struct.pack("<HH", given, 0x0202) + description + status + struct.pack("<HH", *limits))
    if not major:
        return WSAVERNOTSUPPORTED
    if not p_data:
        return WSAEFAULT
    emu.state["winsock_started"] = emu.state.get("winsock_started", 0) + 1
    return 0


@api("WSACleanup", 0)
def WSACleanup(emu):
    if not _started(emu):
        return SOCKET_ERROR
    emu.state["winsock_started"] -= 1
    return 0


@api("WSAGetLastError", 0)
def WSAGetLastError(emu):
    return emu.last_error


@api("WSASetLastError", 1)
def WSASetLastError(emu, code):
    emu.last_error = code
    return 0


# ----- byte order and addresses --------------------------------------------------------------------------------


@api("htons", 1)
def htons(emu, value):
    return ((value & 0xFF) << 8) | ((value >> 8) & 0xFF)


@api("ntohs", 1)
def ntohs(emu, value):
    return htons(emu, value)


@api("htonl", 1)
def htonl(emu, value):
    return struct.unpack("<I", struct.pack(">I", value & 0xFFFFFFFF))[0]


@api("ntohl", 1)
def ntohl(emu, value):
    return htonl(emu, value)


def _address_bytes(text: str) -> Optional[bytes]:
    try:
        return _pysocket.inet_aton(text)
    except OSError:
        return None


@api("inet_addr", 1)
def inet_addr(emu, p):
    """A dotted address as a network-order number, or INADDR_NONE. Windows takes "a", "a.b" and "a.b.c" too, as
    inet_aton does."""
    raw = _address_bytes(emu.cstr(p).decode("ascii", "replace").strip())
    return struct.unpack("<I", raw)[0] if raw is not None else INADDR_NONE


@api("inet_ntoa", 1)
def inet_ntoa(emu, address):
    text = _pysocket.inet_ntoa(struct.pack("<I", address)).encode() + b"\0"
    buf = emu.state.setdefault("inet_ntoa_buffer", emu.alloc(16))
    emu.write(buf, text)
    return buf


def _hostent(emu, name: str, address: str) -> int:
    """HOSTENT: h_name, h_aliases, h_addrtype, h_length, h_addr_list, with what it points to after it."""
    raw = _address_bytes(address)
    p_name = emu.alloc_bytes(name.encode("cp1252") + b"\0")
    p_addr = emu.alloc_bytes(raw)
    p_list = emu.alloc_bytes(struct.pack("<II", p_addr, 0))
    p_aliases = emu.alloc_bytes(struct.pack("<I", 0))
    return emu.alloc_bytes(struct.pack("<IIhhI", p_name, p_aliases, AF_INET, 4, p_list))


@api("gethostbyname", 1)
def gethostbyname(emu, p_name):
    """The host's entry, for a name the network knows or a dotted address; else NULL with WSAHOST_NOT_FOUND."""
    if not _started(emu):
        return 0
    name = emu.cstr(p_name).decode("cp1252", "replace")
    address = network(emu)["hosts"].get(name.lower())
    if address is None and _address_bytes(name) is not None and name.count(".") == 3:
        address = name
    if address is None:
        emu.last_error = WSAHOST_NOT_FOUND
        return 0
    return _hostent(emu, name, address)


@api("gethostbyaddr", 3)
def gethostbyaddr(emu, p_address, length, kind):
    if not _started(emu):
        return 0
    if kind != AF_INET or length < 4:
        emu.last_error = WSAEAFNOSUPPORT
        return 0
    address = _pysocket.inet_ntoa(emu.read(p_address, 4))
    for name, known in network(emu)["hosts"].items():
        if known == address:
            return _hostent(emu, name, address)
    emu.last_error = WSAHOST_NOT_FOUND
    return 0


def _get_computer_name(wide: bool):
    def handler(emu, buf, p_size):
        """The machine's NetBIOS name, LOCAL_HOST. ERROR_BUFFER_OVERFLOW (111), with the size it needs, if it
        doesn't fit with its NUL. Sizes are in characters."""
        if emu.u32(p_size) <= len(LOCAL_HOST):
            emu.put_u32(p_size, len(LOCAL_HOST) + 1)
            emu.last_error = 111
            return 0
        emu.write(buf, (LOCAL_HOST + "\0").encode("utf-16-le" if wide else "ascii"))
        emu.put_u32(p_size, len(LOCAL_HOST))
        return 1
    return handler


HANDLERS["GetComputerNameA"] = (_get_computer_name(False), 2)
HANDLERS["GetComputerNameW"] = (_get_computer_name(True), 2)


@api("GetAdaptersInfo", 2)
def GetAdaptersInfo(emu, p_info, p_size):
    """No network adapter, as WINHTTP.DLL has no network here (winhttp.py): ERROR_NO_DATA."""
    return 232


@api("gethostname", 2)
def gethostname(emu, buf, size):
    if not _started(emu):
        return SOCKET_ERROR
    name = LOCAL_HOST.encode() + b"\0"
    if len(name) > size:
        emu.last_error = WSAEFAULT
        return SOCKET_ERROR
    emu.write(buf, name)
    return 0


# ----- sockets -------------------------------------------------------------------------------------------------


@api("socket", 3)
def socket(emu, family, kind, protocol):
    from . import system

    if not _started(emu):
        return INVALID_SOCKET
    if family != AF_INET:
        emu.last_error = WSAEAFNOSUPPORT
        return INVALID_SOCKET
    if (kind, protocol) not in ((SOCK_STREAM, 0), (SOCK_STREAM, IPPROTO_TCP), (SOCK_DGRAM, 0),
                                (SOCK_DGRAM, IPPROTO_UDP)):
        emu.last_error = WSAESOCKTNOSUPPORT
        return INVALID_SOCKET
    handle = system._create(emu, "socket", 0, signalled=False)
    _sockets(emu)[handle] = Socket(kind)
    emu.events.append(("socket", kind))
    return handle


def _sockaddr(emu, p) -> Optional[Tuple[str, int]]:
    """A sockaddr_in: sin_family, sin_port (network order), sin_addr; None when it isn't AF_INET."""
    if struct.unpack("<H", emu.read(p, 2))[0] != AF_INET:
        return None
    return _pysocket.inet_ntoa(emu.read(p + 4, 4)), struct.unpack(">H", emu.read(p + 2, 2))[0]


def _put_sockaddr(emu, p, p_length, address: Tuple[str, int]) -> None:
    if p:
        emu.write(p, struct.pack("<H", AF_INET) + struct.pack(">H", address[1]) + _pysocket.inet_aton(address[0])
                  + bytes(8))
    if p_length:
        emu.put_u32(p_length, 16)


@api("bind", 3)
def bind(emu, s, p_name, length):
    """Port 0 gets the next free port from 1025, as Windows gives one."""
    sock = _socket(emu, s)
    if sock is None:
        return SOCKET_ERROR
    address = _sockaddr(emu, p_name)
    if address is None:
        emu.last_error = WSAEAFNOSUPPORT
        return SOCKET_ERROR
    if sock.local is not None:
        emu.last_error = WSAEINVAL
        return SOCKET_ERROR
    port = address[1]
    if port == 0:
        port = _free_port(emu)
    elif port in {other.local[1] for other in _bound(emu)}:
        emu.last_error = WSAEADDRINUSE
        return SOCKET_ERROR
    sock.local = (address[0], port)
    _bound(emu).append(sock)
    emu.events.append(("bind", address[0], port))
    return 0


@api("getsockname", 3)
def getsockname(emu, s, p_name, p_length):
    sock = _socket(emu, s)
    if sock is None:
        return SOCKET_ERROR
    if sock.local is None:
        emu.last_error = WSAEINVAL
        return SOCKET_ERROR
    _put_sockaddr(emu, p_name, p_length, sock.local)
    return 0


@api("getsockopt", 5)
def getsockopt(emu, s, level, name, p_value, p_length):
    """SO_TYPE and SO_MAX_MSG_SIZE; other options aren't modelled (WSAENOPROTOOPT)."""
    sock = _socket(emu, s)
    if sock is None:
        return SOCKET_ERROR
    if level == SOL_SOCKET and name in (SO_TYPE, SO_MAX_MSG_SIZE):
        emu.put_u32(p_value, sock.kind if name == SO_TYPE else MAX_DATAGRAM)
        emu.put_u32(p_length, 4)
        return 0
    emu.events.append(("getsockopt", level, name))
    emu.last_error = WSAENOPROTOOPT
    return SOCKET_ERROR


@api("sendto", 6)
def sendto(emu, s, buf, length, flags, p_to, to_length):
    sock = _socket(emu, s)
    if sock is None:
        return SOCKET_ERROR
    if sock.kind != SOCK_DGRAM:
        return send(emu, s, buf, length, flags)
    to = _sockaddr(emu, p_to)
    if to is None:
        emu.last_error = WSAEAFNOSUPPORT
        return SOCKET_ERROR
    if length > MAX_DATAGRAM:
        emu.last_error = WSAEMSGSIZE
        return SOCKET_ERROR
    if sock.local is None:  # sending binds the socket
        sock.local = (LOCAL_ADDRESS, _free_port(emu))
        _bound(emu).append(sock)
    data = emu.read(buf, length)
    emu.events.append(("sendto", to[0], to[1], length))
    handler = network(emu).get("datagram_servers", {}).get(to)
    if handler is not None:
        for reply in handler(data, sock.local) or ():
            sock.datagrams.append((bytes(reply), to))
    return length


@api("recvfrom", 6)
def recvfrom(emu, s, buf, length, flags, p_from, p_from_length):
    """Waits for a datagram. One longer than the buffer is cut, and the call fails with WSAEMSGSIZE."""
    from . import threads

    sock = _socket(emu, s)
    if sock is None:
        return SOCKET_ERROR
    if sock.kind != SOCK_DGRAM:
        return recv(emu, s, buf, length, flags)
    if sock.local is None:
        emu.last_error = WSAEINVAL
        return SOCKET_ERROR
    threads.wait(emu, lambda: bool(sock.datagrams), 0xFFFFFFFF, f"socket 0x{s:X}")
    data, source = sock.datagrams[0] if flags & 2 else sock.datagrams.pop(0)
    emu.write(buf, data[:length])
    _put_sockaddr(emu, p_from, p_from_length, source)
    if len(data) > length:
        emu.last_error = WSAEMSGSIZE
        return SOCKET_ERROR
    return len(data)


@api("connect", 3)
def connect(emu, s, p_name, length):
    """sockaddr_in: sin_family, sin_port (network order), sin_addr."""
    sock = _socket(emu, s)
    if sock is None:
        return SOCKET_ERROR
    if sock.peer is not None:
        emu.last_error = WSAEISCONN
        return SOCKET_ERROR
    family, port = struct.unpack("<H", emu.read(p_name, 2))[0], struct.unpack(">H", emu.read(p_name + 2, 2))[0]
    if family != AF_INET:
        emu.last_error = WSAEAFNOSUPPORT
        return SOCKET_ERROR
    address = _pysocket.inet_ntoa(emu.read(p_name + 4, 4))
    factory = network(emu)["servers"].get((address, port))
    emu.events.append(("connect", address, port))
    if factory is None:
        emu.last_error = WSAECONNREFUSED
        return SOCKET_ERROR
    sock.peer, sock.server = (address, port), factory()
    _take_reply(sock, sock.server.opened())
    return 0


@api("send", 4)
def send(emu, s, buf, length, flags):
    sock = _socket(emu, s)
    if sock is None:
        return SOCKET_ERROR
    if sock.server is None:
        emu.last_error = WSAENOTCONN
        return SOCKET_ERROR
    if sock.shut:
        emu.last_error = WSAECONNRESET
        return SOCKET_ERROR
    _take_reply(sock, sock.server.received(emu.read(buf, length)))
    return length


@api("recv", 4)
def recv(emu, s, buf, length, flags):
    """Waits until the server has sent something or closed its end; 0 once it has closed and all is read."""
    from . import threads

    sock = _socket(emu, s)
    if sock is None:
        return SOCKET_ERROR
    if sock.server is None:
        emu.last_error = WSAENOTCONN
        return SOCKET_ERROR
    threads.wait(emu, lambda: bool(sock.incoming) or sock.shut, 0xFFFFFFFF, f"socket 0x{s:X}")
    data = bytes(sock.incoming[:length])
    if not (flags & 2):  # MSG_PEEK leaves it
        del sock.incoming[:len(data)]
    emu.write(buf, data)
    return len(data)


@api("closesocket", 1)
def closesocket(emu, s):
    from . import system

    sock = _sockets(emu).pop(s, None)
    if sock is None:
        emu.last_error = WSAENOTSOCK
        return SOCKET_ERROR
    unbind(emu, sock)
    close = getattr(sock.server, "close", None)
    if close is not None:
        close()
    system.close(emu, s)
    return 0


def _fd_set(emu, p) -> list:
    if not p:
        return []
    count = min(emu.u32(p), FD_SETSIZE)
    return list(struct.unpack(f"<{count}I", emu.read(p + 4, 4 * count))) if count else []


def _put_fd_set(emu, p, sockets) -> None:
    if p:
        emu.write(p, struct.pack(f"<I{len(sockets)}I", len(sockets), *sockets))


@api("select", 5)
def select(emu, nfds, p_read, p_write, p_except, p_timeout):
    """Readable: something to read, or the server has closed its end. Writable: connected. Waits up to the
    timeval's time (NULL: until one is ready), and leaves in each set only the sockets that are ready."""
    from . import threads

    reads, writes, excepts = _fd_set(emu, p_read), _fd_set(emu, p_write), _fd_set(emu, p_except)
    for s in reads + writes + excepts:
        if s not in _sockets(emu):
            emu.last_error = WSAENOTSOCK
            return SOCKET_ERROR

    def closed():
        socks = _sockets(emu)
        return [s for s in reads + writes + excepts if s not in socks]

    def ready_sets():
        socks = _sockets(emu)
        return ([s for s in reads if s in socks and (socks[s].incoming or socks[s].shut or socks[s].datagrams)],
                [s for s in writes if s in socks and socks[s].server is not None and not socks[s].shut], [])

    if p_timeout:
        seconds, micro = struct.unpack("<ii", emu.read(p_timeout, 8))
        ms = max(0, seconds * 1000 + micro // 1000)
    else:
        ms = 0xFFFFFFFF
    # A socket another thread closes ends the wait (AFD's poll completes with AFD_EVENT_CLOSE), and select then
    # fails with WSAENOTSOCK, as for a set holding something that isn't a socket (ReactOS msafd's WSPSelect).
    threads.wait(emu, lambda: any(ready_sets()) or bool(closed()), ms, "select")
    if closed():
        emu.last_error = WSAENOTSOCK
        return SOCKET_ERROR
    r, w, x = ready_sets()
    _put_fd_set(emu, p_read, r)
    _put_fd_set(emu, p_write, w)
    _put_fd_set(emu, p_except, x)
    return len(r) + len(w) + len(x)


@api("__WSAFDIsSet", 2)
def WSAFDIsSet(emu, s, p_set):
    """FD_ISSET: whether the socket is in the fd_set."""
    return 1 if s in _fd_set(emu, p_set) else 0
