"""What differs in 64-bit Windows' functions, for a 64-bit machine (arch.X64). Most stand-ins serve both: they are given
the low 32 bits of each argument, which is all there is of a pointer or handle here. The high half of a 32-bit
parameter's register or stack slot means nothing: the calling convention lets the caller leave anything there."""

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

# Arguments that are given whole to a shared stand-in: {name: their numbers, from 1}. They are sizes, and values the
# program gets back as it gave them (a thread's parameter, a callback's), which can be any 64-bit number.
WHOLE_ARGUMENTS = {
    "CreateIoCompletionPort": (3,), "PostQueuedCompletionStatus": (3,),
    "CreateThread": (4,), "QueueUserWorkItem": (2,), "QueueUserAPC": (3,),
    "CreateThreadpoolWait": (2,), "CreateThreadpoolTimer": (2,),
    "EnumWindows": (2,), "EnumChildWindows": (3,), "EnumThreadWindows": (3,),
    "InternetConnectA": (8,), "HttpOpenRequestA": (8,),
    "HeapAlloc": (3,), "HeapReAlloc": (4,), "VirtualAlloc": (2,),
}


def api64(name: str, nargs: int):
    def register(fn: Callable) -> Callable:
        HANDLERS[name] = (fn, nargs)
        return fn

    return register


@api64("EncodePointer", 1)
def EncodePointer(emu, pointer):
    """The 32-bit encoding (other.EncodePointer) over 64 bits: the pointer XORed with the process's cookie, then
    rotated right by the cookie's low 6 bits."""
    from .other import POINTER_COOKIE

    value, shift = pointer ^ POINTER_COOKIE, POINTER_COOKIE & 0x3F
    return ((value >> shift) | (value << (64 - shift))) & (1 << 64) - 1


@api64("DecodePointer", 1)
def DecodePointer(emu, pointer):
    from .other import POINTER_COOKIE

    shift = POINTER_COOKIE & 0x3F
    return (((pointer << shift) | (pointer >> (64 - shift))) & (1 << 64) - 1) ^ POINTER_COOKIE
