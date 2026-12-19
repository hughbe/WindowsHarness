"""The machine's network and Windows Sockets 1.1 on it (network.py), with the POP3 and SMTP server
(mailserver.py), driven through the WSOCK32 calls as a program makes them."""

import struct

import pytest

from windowsharness import mailserver, network
from windowsharness.emu import Emulator


@pytest.fixture
def emu():
    emu = Emulator()
    data = emu.alloc(400)
    assert network.WSAStartup(emu, 0x0101, data) == 0
    return emu


@pytest.fixture
def server(emu):
    server = mailserver.install(emu, mailserver.MailServer())
    server.add_mailbox("pat", "secret", "pat@example.com")
    return server


def _text(emu, text: str) -> int:
    return emu.alloc_bytes(text.encode() + b"\0")


def _sockaddr(emu, address: str, port: int) -> int:
    return emu.alloc_bytes(struct.pack("<H", network.AF_INET) + struct.pack(">H", port)
                           + struct.pack("<I", network.inet_addr(emu, _text(emu, address))) + bytes(8))


def _connect(emu, address: str, port: int) -> int:
    s = network.socket(emu, network.AF_INET, network.SOCK_STREAM, 0)
    assert network.connect(emu, s, _sockaddr(emu, address, port), 16) == 0
    return s


def _send(emu, s, line: str) -> None:
    data = (line + "\r\n").encode()
    assert network.send(emu, s, emu.alloc_bytes(data), len(data), 0) == len(data)


def _recv(emu, s) -> bytes:
    buf = emu.alloc(4096)
    n = network.recv(emu, s, buf, 4096, 0)
    return emu.read(buf, n)


# ----- Windows Sockets ------------------------------------------------------------------------------------------


def test_start_up_fills_wsadata_as_wine_does_and_refuses_major_version_0():
    """Wine's WSAStartup: major version 0 is refused and nothing works until a start-up succeeds; 1.0 is given 1.0,
    2.2 is given 2.2, with wHighVersion 2.2, "WinSock 2.0", "Running", and the 1.x limits only for 1.x."""
    emu = Emulator()
    data = emu.alloc(400)
    assert network.WSAStartup(emu, 0x0100, data) == network.WSAVERNOTSUPPORTED
    assert network.socket(emu, network.AF_INET, network.SOCK_STREAM, 0) == network.INVALID_SOCKET
    assert network.WSAGetLastError(emu) == network.WSANOTINITIALISED
    assert network.WSAStartup(emu, 0x0001, data) == 0
    assert struct.unpack("<HH", emu.read(data, 4)) == (0x0001, 0x0202)
    assert emu.cstr(data + 4) == b"WinSock 2.0" and emu.cstr(data + 4 + 257) == b"Running"
    assert struct.unpack_from("<HH", emu.read(data + 390, 4)) == (32767, 65467)
    assert network.WSAStartup(emu, 0x0202, data) == 0
    assert struct.unpack("<HH", emu.read(data, 4)) == (0x0202, 0x0202)
    assert struct.unpack_from("<HH", emu.read(data + 390, 4)) == (0, 0)


def test_names_and_addresses(emu, server):
    assert network.inet_addr(emu, _text(emu, "10.0.0.2")) == struct.unpack("<I", bytes([10, 0, 0, 2]))[0]
    assert network.inet_addr(emu, _text(emu, "mail.example.com")) == network.INADDR_NONE
    assert network.htons(emu, 110) == 0x6E00
    entry = network.gethostbyname(emu, _text(emu, "MAIL.example.com"))  # names ignore case
    p_list = emu.u32(entry + 12)
    assert struct.unpack("<hh", emu.read(entry + 8, 4)) == (network.AF_INET, 4)
    assert emu.read(emu.u32(p_list), 4) == bytes([10, 0, 0, 2]) and emu.u32(p_list + 4) == 0
    assert network.gethostbyname(emu, _text(emu, "nowhere.example.com")) == 0
    assert network.WSAGetLastError(emu) == network.WSAHOST_NOT_FOUND
    name = emu.alloc(64)
    assert network.gethostname(emu, name, 64) == 0 and emu.cstr(name) == network.LOCAL_HOST.encode()


def test_a_port_with_no_server_refuses_the_connection(emu, server):
    s = network.socket(emu, network.AF_INET, network.SOCK_STREAM, 0)
    assert network.connect(emu, s, _sockaddr(emu, "10.0.0.2", 143), 16) == network.SOCKET_ERROR
    assert network.WSAGetLastError(emu) == network.WSAECONNREFUSED
    assert network.closesocket(emu, s) == 0 and network.closesocket(emu, s) == network.SOCKET_ERROR


def test_select_says_what_is_ready(emu, server):
    s = _connect(emu, "10.0.0.2", mailserver.POP3_PORT)
    reads, writes = emu.alloc_bytes(struct.pack("<II", 1, s)), emu.alloc_bytes(struct.pack("<II", 1, s))
    no_wait = emu.alloc_bytes(struct.pack("<ii", 0, 0))
    assert network.select(emu, 0, reads, writes, 0, no_wait) == 2  # the greeting waits, and it is connected
    _recv(emu, s)
    emu.write(reads, struct.pack("<II", 1, s))
    assert network.select(emu, 0, reads, 0, 0, no_wait) == 0 and emu.u32(reads) == 0


# ----- POP3 and SMTP --------------------------------------------------------------------------------------------


def test_pop3_gives_the_mailbox_and_deletes_on_quit(emu, server):
    text = mailserver.message("Kim <kim@example.com>", ["pat@example.com"], "Hello", "Hi\n.dot line")
    server.deliver("pat", text)
    s = _connect(emu, "10.0.0.2", mailserver.POP3_PORT)
    assert _recv(emu, s).startswith(b"+OK")
    _send(emu, s, "USER pat")
    _recv(emu, s)
    _send(emu, s, "PASS wrong")
    assert _recv(emu, s).startswith(b"-ERR")
    _send(emu, s, "USER pat")
    _recv(emu, s)
    _send(emu, s, "PASS secret")
    assert _recv(emu, s).startswith(b"+OK")
    _send(emu, s, "STAT")
    assert _recv(emu, s) == b"+OK 1 %d\r\n" % len(text)
    _send(emu, s, "RETR 1")
    got = _recv(emu, s)
    assert got.startswith(b"+OK\r\n") and got.endswith(b"\r\n..dot line\r\n.\r\n")  # the dot is doubled
    _send(emu, s, "DELE 1")
    _recv(emu, s)
    assert server.mailboxes["pat"].messages  # deleted only when the session ends
    _send(emu, s, "QUIT")
    assert _recv(emu, s) == b"+OK bye\r\n" and _recv(emu, s) == b""  # then the server closes
    assert server.mailboxes["pat"].messages == []


def test_smtp_takes_a_message_and_delivers_it_here(emu, server):
    s = _connect(emu, "10.0.0.2", mailserver.SMTP_PORT)
    assert _recv(emu, s).startswith(b"220 ")
    for line, reply in (("HELO workstation", b"250"), ("RCPT TO:<pat@example.com>", b"503"),
                        ("MAIL FROM:<kim@example.com>", b"250"), ("RCPT TO:<pat@example.com>", b"250"),
                        ("DATA", b"354")):
        _send(emu, s, line)
        assert _recv(emu, s).startswith(reply)
    data = b"Subject: Hi\r\n\r\n..dot line\r\n.\r\n"
    network.send(emu, s, emu.alloc_bytes(data), len(data), 0)
    assert _recv(emu, s).startswith(b"250")
    assert server.sent == [("kim@example.com", ["pat@example.com"], b"Subject: Hi\r\n\r\n.dot line\r\n")]
    assert server.mailboxes["pat"].messages == [b"Subject: Hi\r\n\r\n.dot line\r\n"]


# ----- other calls Internet Mail makes ---------------------------------------------------------------------------


def test_time_and_ctime_read_the_machine_s_clock(emu):
    from windowsharness import clock, msvcrt

    p = emu.alloc(4)
    first = msvcrt.time(emu, p)
    assert emu.u32(p) == first and first > 0
    clock.advance(emu, 61_000_000)
    assert msvcrt.time(emu, 0) == first + 61
    emu.put_u32(p, 0)
    assert emu.cstr(msvcrt.ctime(emu, p)) == b"Thu Jan 01 00:00:00 1970\n"
    emu.put_u32(p, 0xFFFFFFFF)
    assert msvcrt.ctime(emu, p) == 0


def test_memicmp_and_get_file_title(emu):
    from windowsharness import msvcrt, other

    assert msvcrt._memicmp(emu, _text(emu, "ABCx"), _text(emu, "abcy"), 3) == 0
    assert msvcrt._memicmp(emu, _text(emu, "abd"), _text(emu, "ABC"), 3) == 1
    buf = emu.alloc(32)
    assert other.GetFileTitleA(emu, _text(emu, "C:\\MAIL\\NOTE.TXT"), buf, 32) == 0 and emu.cstr(buf) == b"NOTE.TXT"
    assert other.GetFileTitleA(emu, _text(emu, "C:\\MAIL\\NOTE.TXT"), buf, 4) == 9
    assert other.GetFileTitleA(emu, _text(emu, "C:\\MAIL\\"), buf, 32) == 0xFFFFFFFF


def test_a_thread_s_call_back_into_the_program_keeps_its_registers(emu):
    """A thread run from the driver (or in another process) calls a stub that calls back into the program, as
    DispatchMessage calls a window procedure: the thread's EBP is as it was when the stub returns."""
    from windowsharness import threads

    callback = emu.alloc_bytes(b"\x31\xED\xC3")  # xor ebp, ebp; ret
    stub = emu.add_stub("TEST", "CallBack", lambda e: e.call(callback), 0)
    pointer = emu.alloc_bytes(struct.pack("<I", stub))
    code = emu.alloc_bytes(b"\xBD\x78\x56\x34\x12" + b"\xFF\x15" + struct.pack("<I", pointer)
                           + b"\x89\xE8\xC2\x04\x00")  # mov ebp, 0x12345678; call [pointer]; mov eax, ebp; ret 4
    t = threads.create(emu, code, 0, 0)
    threads.run_thread(emu, t)
    assert t.state == "done" and t.exit_code == 0x12345678
