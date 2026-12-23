"""Which of Windows' functions read and write a program's memory themselves, for Emulator._fault_in_stub.

KERNEL32, NTDLL, the C runtime, OLE and most other DLLs run in the program's process and use its pointers directly, so a
bad one is an access violation inside the call, which the program's exception handlers can catch. USER32, GDI32 and
ADVAPI32 pass most of theirs on to the system, which looks at a pointer before it uses it and returns an error. Which
error each function returns isn't modelled, so a bad pointer to one of those still ends the run as the harness's own
error. The functions of USER32 below do their work in the program's process: strings and rectangles."""

from __future__ import annotations

SYSTEM_DLLS = ("USER32", "GDI32", "ADVAPI32", "WIN32U", "EXT-MS-WIN-NTUSER", "EXT-MS-WIN-RTCORE-NTUSER",
               "API-MS-WIN-NTUSER", "EXT-MS-WIN-GDI", "API-MS-WIN-GDI", "API-MS-WIN-CORE-REGISTRY",
               "API-MS-WIN-SECURITY", "SEH", "?")  # SEH: the harness's own stubs for dispatching exceptions
IN_PROCESS = frozenset(name + letter for name in ("wsprintf", "wvsprintf", "CharUpperBuff", "CharLowerBuff", "CharNext",
                                                  "CharPrev") for letter in "AW") | {
    "CharNextExA", "CharPrevExA", "CopyRect", "EqualRect", "InflateRect", "IntersectRect", "IsRectEmpty", "OffsetRect",
    "PtInRect", "SetRect", "SetRectEmpty", "SubtractRect", "UnionRect"}


def checks_pointers(dll: str, name: str) -> bool:
    """Whether the system, and not the program's process, is given the pointers of this function."""
    return str(name) not in IN_PROCESS and dll.upper().startswith(SYSTEM_DLLS)
