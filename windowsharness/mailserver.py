"""An Internet mail server on the machine's network (network.py): POP3 (RFC 1939) for collecting mail, and SMTP
(RFC 821) for sending it.

`MailServer` holds the mailboxes. `install(emu, server)` puts it on the network under its host name: POP3 on port
110 and SMTP on port 25. Mail waiting in a mailbox is RFC 822 text (`deliver`, or `message` to build one). Mail a
program sends by SMTP is kept in `server.sent` as (sender, recipients, text), and is delivered to any recipient
with a mailbox here.

It answers each command at once, as a server on the same network would; its replies follow the RFCs."""

from __future__ import annotations

import zlib
from dataclasses import dataclass, field
from typing import Dict, List, Optional, Sequence, Tuple

from . import network

POP3_PORT, SMTP_PORT = 110, 25


@dataclass
class Mailbox:
    password: str
    address: str
    messages: List[bytes] = field(default_factory=list)


@dataclass
class MailServer:
    host: str = "mail.example.com"
    address: str = "10.0.0.2"
    mailboxes: Dict[str, Mailbox] = field(default_factory=dict)
    sent: List[Tuple[str, List[str], bytes]] = field(default_factory=list)
    log: List[Tuple[str, str]] = field(default_factory=list)  # (protocol, what the program sent), in order

    def add_mailbox(self, account: str, password: str, address: str) -> Mailbox:
        box = self.mailboxes[account.lower()] = Mailbox(password, address)
        return box

    def deliver(self, account: str, text: bytes) -> None:
        self.mailboxes[account.lower()].messages.append(_crlf(text))

    def mailbox_for(self, address: str) -> Optional[Mailbox]:
        address = address.strip("<>").lower()
        return next((b for b in self.mailboxes.values() if b.address.lower() == address), None)


def install(emu, server: MailServer) -> MailServer:
    network.add_host(emu, server.host, server.address)
    network.listen(emu, server.address, POP3_PORT, lambda: Pop3Session(server))
    network.listen(emu, server.address, SMTP_PORT, lambda: SmtpSession(server))
    return server


def message(sender: str, to: Sequence[str], subject: str, body: str, date: str = "Thu, 2 Jan 1997 09:00:00 +0000",
            cc: Sequence[str] = (), headers: Sequence[Tuple[str, str]] = ()) -> bytes:
    """An RFC 822 message in plain text."""
    lines = [f"From: {sender}", "To: " + ", ".join(to)]
    if cc:
        lines.append("Cc: " + ", ".join(cc))
    lines += [f"Subject: {subject}", f"Date: {date}", "Message-ID: <%08X@example.com>" % zlib.crc32(f"{sender}\n{subject}\n{body}".encode())]
    lines += [f"{name}: {value}" for name, value in headers]
    return _crlf(("\n".join(lines) + "\n\n" + body).encode("cp1252"))


def _crlf(text: bytes) -> bytes:
    text = text.replace(b"\r\n", b"\n").replace(b"\n", b"\r\n")
    return text if text.endswith(b"\r\n") else text + b"\r\n"


class _LineSession:
    """A connection that takes commands a line at a time."""

    protocol = ""

    def __init__(self, server: MailServer):
        self.server, self.pending, self.closed = server, b"", False

    def received(self, data: bytes) -> bytes:
        self.pending += data
        out = b""
        while not self.closed:
            reply = self.take()
            if reply is None:
                break
            out += reply
        return out

    def take(self) -> Optional[bytes]:
        if b"\r\n" not in self.pending:
            return None
        line, self.pending = self.pending.split(b"\r\n", 1)
        text = line.decode("cp1252", "replace")
        self.server.log.append((self.protocol, text))
        return self.command(text)

    def command(self, line: str) -> bytes:
        raise NotImplementedError

    def close(self) -> None:
        self.closed = True


class Pop3Session(_LineSession):
    protocol = "POP3"

    def __init__(self, server: MailServer):
        super().__init__(server)
        self.user: Optional[str] = None
        self.box: Optional[Mailbox] = None
        self.deleted: set = set()

    def opened(self) -> bytes:
        return b"+OK POP3 server ready\r\n"

    def command(self, line: str) -> bytes:
        verb, _, arg = line.partition(" ")
        verb = verb.upper()
        if verb == "QUIT":
            if self.box is not None:  # the UPDATE state: deleted messages go
                self.box.messages[:] = [m for k, m in enumerate(self.box.messages) if k + 1 not in self.deleted]
            self.closed = True
            return b"+OK bye\r\n"
        if self.box is None:
            if verb == "USER":
                self.user = arg.strip()
                return b"+OK\r\n"
            if verb == "PASS" and self.user is not None:
                box = self.server.mailboxes.get(self.user.lower())
                if box is None or box.password != arg:
                    self.user = None
                    return b"-ERR invalid user or password\r\n"
                self.box = box
                return b"+OK mailbox ready\r\n"
            return b"-ERR not logged on\r\n"
        live = [(k + 1, m) for k, m in enumerate(self.box.messages) if k + 1 not in self.deleted]
        number = int(arg.split()[0]) if arg.split() and arg.split()[0].isdigit() else None
        found = dict(live).get(number) if number is not None else None
        if verb == "STAT":
            return b"+OK %d %d\r\n" % (len(live), sum(len(m) for _, m in live))
        if verb in ("LIST", "UIDL"):
            def item(k, m):
                return b"%d %s" % (k, b"%d" % len(m) if verb == "LIST" else b"%08X" % zlib.crc32(m))
            if number is not None:
                return b"+OK " + item(number, found) + b"\r\n" if found is not None else b"-ERR no such message\r\n"
            return b"+OK\r\n" + b"".join(item(k, m) + b"\r\n" for k, m in live) + b".\r\n"
        if verb in ("RETR", "TOP"):
            if found is None:
                return b"-ERR no such message\r\n"
            text = found
            if verb == "TOP":
                head, _, body = found.partition(b"\r\n\r\n")
                count = int(arg.split()[1]) if len(arg.split()) > 1 else 0
                text = head + b"\r\n\r\n" + b"".join(l + b"\r\n" for l in body.split(b"\r\n")[:count] if l or count)
            return b"+OK\r\n" + _stuff(text) + b".\r\n"
        if verb == "DELE":
            if found is None:
                return b"-ERR no such message\r\n"
            self.deleted.add(number)
            return b"+OK deleted\r\n"
        if verb == "NOOP":
            return b"+OK\r\n"
        if verb == "RSET":
            self.deleted.clear()
            return b"+OK\r\n"
        return b"-ERR unknown command\r\n"


class SmtpSession(_LineSession):
    protocol = "SMTP"

    def __init__(self, server: MailServer):
        super().__init__(server)
        self.sender: Optional[str] = None
        self.recipients: List[str] = []
        self.data: Optional[bytearray] = None

    def opened(self) -> bytes:
        return b"220 %s SMTP ready\r\n" % self.server.host.encode()

    def take(self) -> Optional[bytes]:
        if self.data is None:
            return super().take()
        end = self.pending.find(b"\r\n.\r\n")
        if end < 0 and not self.pending.startswith(b".\r\n"):
            return None
        if self.pending.startswith(b".\r\n"):
            body, self.pending = b"", self.pending[3:]
        else:
            body, self.pending = self.pending[:end + 2], self.pending[end + 5:]
        text = b"\r\n".join(l[1:] if l.startswith(b".") else l for l in body.split(b"\r\n"))
        self.server.sent.append((self.sender, list(self.recipients), text))
        self.server.log.append((self.protocol, f"<{len(text)} bytes of message>"))
        for r in self.recipients:
            box = self.server.mailbox_for(r)
            if box is not None:
                box.messages.append(text)
        self.data, self.sender, self.recipients = None, None, []
        return b"250 OK\r\n"

    def command(self, line: str) -> bytes:
        verb = line[:4].upper()
        if verb in ("HELO", "EHLO"):
            return b"250 %s\r\n" % self.server.host.encode()
        if verb == "MAIL" and line[4:].strip().upper().startswith("FROM:"):
            self.sender, self.recipients = _path(line), []
            return b"250 OK\r\n"
        if verb == "RCPT" and line[4:].strip().upper().startswith("TO:"):
            if self.sender is None:
                return b"503 need MAIL first\r\n"
            self.recipients.append(_path(line))
            return b"250 OK\r\n"
        if verb == "DATA":
            if not self.recipients:
                return b"503 need RCPT first\r\n"
            self.data = bytearray()
            return b"354 end data with <CR><LF>.<CR><LF>\r\n"
        if verb == "RSET":
            self.sender, self.recipients = None, []
            return b"250 OK\r\n"
        if verb == "NOOP":
            return b"250 OK\r\n"
        if verb == "QUIT":
            self.closed = True
            return b"221 bye\r\n"
        return b"500 unknown command\r\n"


def _path(line: str) -> str:
    """The address in "MAIL FROM:<a@b>" or "RCPT TO: <a@b>"."""
    text = line.split(":", 1)[1].strip()
    return text[1:text.index(">")] if text.startswith("<") and ">" in text else text


def _stuff(text: bytes) -> bytes:
    """Lines that start with a dot get another, as RFC 1939 and RFC 821 say."""
    return b"".join((b"." + l if l.startswith(b".") else l) + b"\r\n" for l in text.split(b"\r\n")[:-1])
