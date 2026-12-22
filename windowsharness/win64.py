"""What differs in 64-bit Windows' functions, for a 64-bit machine (arch.X64). Most stand-ins serve both: they are given
the low 32 bits of each argument, which is all there is of a pointer or handle here."""

from typing import Callable, Dict, Tuple

# Stand-ins that replace the shared one on a 64-bit machine: {name: (function, number of arguments)}. These are given
# their arguments whole, so one that takes a 64-bit number can use it.
HANDLERS: Dict[str, Tuple[Callable, int]] = {}

# Functions that return a handle or another pointer-sized value that can be negative (INVALID_HANDLE_VALUE is -1, and
# GetCurrentProcess returns -1): 0xFFFFFFFF from the shared stand-in is that value's low half, so it is sign-extended.
SIGNED_RESULTS = {
    "CreateFileA", "CreateFileW", "CreateFileMappingA", "CreateFileMappingW", "CreateIoCompletionPort",
    "CreateMailslotA", "CreateMailslotW", "CreateNamedPipeA", "CreateNamedPipeW", "FindFirstChangeNotificationA",
    "FindFirstChangeNotificationW", "FindFirstFileA", "FindFirstFileW", "FindFirstFileExA", "FindFirstFileExW",
    "GetCurrentProcess", "GetCurrentThread", "GetStdHandle", "HeapSize", "GlobalSize", "LocalSize", "_get_osfhandle",
}


def api64(name: str, nargs: int):
    def register(fn: Callable) -> Callable:
        HANDLERS[name] = (fn, nargs)
        return fn

    return register
