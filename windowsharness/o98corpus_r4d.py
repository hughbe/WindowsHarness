"""Mail exactly at the bounds of "with a size in a specific range" (0x00E0) and its exception (0x020C), run by Outlook 98:
the cases of o98corpus_r4's SizeBounds section.

In Personal Folders MSPST32.DLL gives each message its PR_MESSAGE_SIZE, which the check reads back. A message's size is made
with PR_TRANSPORT_MESSAGE_HEADERS, each character of which adds one byte. On the server, the message comes with the
PR_MESSAGE_SIZE the server reports for it, since how a server counts a message's size isn't documented."""

from __future__ import annotations

from typing import Callable, List, Sequence

from . import o97corpus as c
from .o97corpus import Case, RuleSpec
from .o97corpus_file import every
from .o97corpus_run import BUSINESS, after_ok
from .o98corpus_r2 import PR_TRANSPORT_MESSAGE_HEADERS, Mail, deliveries, holds, mailbox_messages, pst_messages, server_rows
from .o98corpus_r3 import noting, remember

SECTION = "SizeBounds"
PR_MESSAGE_SIZE = 0x0E080003
LEAST, MOST = 10, 12  # kilobytes
EMPTY = 1320  # the size MSPST32 gives the message below with no headers
SIZES = [n * 1024 + more for n, more in ((LEAST, -1), (LEAST, 0), (LEAST, 1), (LEAST, 1023), (LEAST + 1, 0), (MOST, -1), (MOST, 0),
                                         (MOST, 1), (MOST, 1023), (MOST + 1, 0), (MOST + 1, 1))]
ARCHIVE = ["Personal Folders", "Archive"]


def name_of(size: int) -> str:
    return f"Size {size:05d}"


def mail(size: int, pst: bool) -> Mail:
    if pst:
        return Mail(name_of(size), props={PR_TRANSPORT_MESSAGE_HEADERS: "h" * (size - EMPTY)})
    return Mail(name_of(size), props={PR_MESSAGE_SIZE: size})


def sizes_are(pst: bool):
    """A check: the store reports for each message the PR_MESSAGE_SIZE its subject says."""
    def check(emu, built) -> List[str]:
        got = {name_of(n): [m["props"].get(f"{PR_MESSAGE_SIZE:08X}") for m in (pst_messages if pst else mailbox_messages)(emu, name_of(n))]
               for n in SIZES}
        remember(emu, sizes=got)
        return [f"{name_of(n)} is {got[name_of(n)]} bytes" for n in SIZES if got[name_of(n)] != [n]]
    return check


def assigned(wanted: Sequence[int]):
    """A check: these messages in the mailbox have a category, and the others none."""
    def check(emu, built) -> List[str]:
        got = [n for n in SIZES for m in mailbox_messages(emu, name_of(n)) if any(isinstance(v, list) for v in m["props"].values())]
        remember(emu, matched=got)
        return [] if got == list(wanted) else [f"the messages with a category are {got}, not {list(wanted)}"]
    return check


def cases() -> List[Case]:
    out: List[Case] = []
    inside = [n for n in SIZES if LEAST <= n // 1024 <= MOST]
    outside = [n for n in SIZES if n not in inside]
    what = f"{len(SIZES)} messages from {SIZES[0]} to {SIZES[-1]} bytes, their subjects the PR_MESSAGE_SIZE the store reports"
    between = c.size(LEAST, MOST)

    def pst_case(name: str, covers: str, conditions, exceptions, matched: Sequence[int]) -> None:
        spec = RuleSpec(conditions, [(0x12C, c.folder(ARCHIVE))], exceptions, name="Size")
        steps: List[Callable] = deliveries([mail(n, True) for n in SIZES], True)
        out.append(Case(name, SECTION, f"Personal Folders the default store, Update server Manually: \"{covers}, move it to Archive\"; "
                        + what, [spec], after_ok(*steps, manually=True), check=every(sizes_are(True), holds(
                            True, Archive=[name_of(n) for n in matched], Inbox=[name_of(n) for n in SIZES if n not in matched])),
                        profile_setup=c.personal_folders_default))
    pst_case("Size", f"with a size at least {LEAST} and at most {MOST} kilobytes", [(0xE0, between)], [], inside)
    pst_case("Size_Except", f"except with a size at least {LEAST} and at most {MOST} kilobytes", [], [(0x20C, between)], outside)
    pst_case("Size_AtLeast", f"with a size at least {LEAST} and at most 999999 kilobytes, the most the dialog takes",
             [(0xE0, c.size(LEAST, 999999))], [],
             [n for n in SIZES if n // 1024 >= LEAST])
    pst_case("Size_AtMost", f"with a size at most {MOST} kilobytes, and no lower bound", [(0xE0, c.size(None, MOST))], [],
             [n for n in SIZES if n // 1024 <= MOST])

    def server_case(name: str, covers: str, conditions, exceptions, matched: Sequence[int]) -> None:
        spec = RuleSpec(conditions, [BUSINESS], exceptions, name="Size")
        out.append(Case(name, SECTION, f"the mailbox the default store: \"{covers}, assign it to the Business category\", which only the "
                        "client can do, uploaded; " + what, [spec],
                        after_ok(noting("uploaded", server_rows), *deliveries([mail(n, False) for n in SIZES], False)),
                        check=every(sizes_are(False), assigned(matched))))
    exact = [n for n in SIZES if LEAST * 1024 < n < MOST * 1024]  # the uploaded restriction's own bounds
    server_case("Size_Server", f"with a size at least {LEAST} and at most {MOST} kilobytes", [(0xE0, between)], [], exact)
    server_case("Size_Except_Server", f"except with a size at least {LEAST} and at most {MOST} kilobytes", [], [(0x20C, between)], outside)
    return out
