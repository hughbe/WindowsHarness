"""64-bit machine code for the calls a 64-bit program makes most, as winapi._leaf_routines has for 32-bit ones.

Each answers a call that only reads and writes its arguments, the TEB or the machine's clock (Emulator.add_routine): it
gives exactly what the Python handler gives, leaves every register but RAX and the status flags as they were, writes
nothing to the stack, and goes on to the Python handler for a call it doesn't answer. The handlers take a pointer's low
32 bits, since everything here is mapped below 4 GB, so a pointer above that is left to them as well.

An x64 call passes its first four arguments in RCX, RDX, R8 and R9, and the caller removes the others."""

from __future__ import annotations

import struct
from typing import Callable, Dict

from .winapi import JBE, JE, JNE, _Asm

JB, JAE = "0f82", "0f83"


def _word(k: int) -> int:
    from .emu import ROUTINE_SCRATCH

    return ROUTINE_SCRATCH + 8 * k


RCX, RDX, RAX, FLAGS, RESULT = (_word(k) for k in range(5))


def _leaf(body: Callable[[_Asm], None]) -> Callable[[int, int], bytes]:
    """A routine that keeps RCX, RDX and the flags: `body(asm)` sets RAX and jumps to "return", or to "python" for the
    Python handler. R8 to R11 are the body's to leave alone."""

    def restore_flags(a):
        a("8b0425", FLAGS)  # mov eax, [FLAGS]: AH from lahf, AL from seto
        a("047f")("9e")  # add al, 0x7F: overflow just when OF was set; sahf

    def build(address: int, slot: int) -> bytes:
        a = _Asm(address)
        a("48890c25", RCX)("48891425", RDX)("48890425", RAX)  # mov [RCX], rcx; mov [RDX], rdx; mov [RAX], rax
        a("9f0f90c0")("890425", FLAGS)  # lahf; seto al; mov [FLAGS], eax
        body(a)
        for end, saved in (("return", RESULT), ("python", RAX)):
            a.label(end)
            if end == "return":
                a("48890425", RESULT)  # mov [RESULT], rax
            restore_flags(a)
            a("488b0425", saved)("488b0c25", RCX)("488b1425", RDX)  # mov rax, ...; mov rcx, [RCX]; mov rdx, [RDX]
            if end == "return":
                a("c3")
            else:
                a.jump("e9", slot)  # on to the Python handler, as if called there
        return a.bytes()

    return build


def _plain(code: str) -> Callable[[int, int], bytes]:
    """A routine of moves alone, which change no flag."""
    return lambda address, slot: bytes.fromhex(code)


def constant(emu, name: str, value: int) -> Callable[[int, int], bytes]:
    """The routine of a call that always gives `value`, extended to RAX as Emulator._on_stub extends a result."""
    value &= emu.arch.mask
    if value >> 31 == 1 and name in emu.signed_results:
        value |= 0xFFFFFFFF00000000
    if value >> 32:
        return _plain("48b8" + struct.pack("<Q", value).hex() + "c3")  # mov rax, value; ret
    return _plain("b8" + struct.pack("<I", value).hex() + "c3")  # mov eax, value; ret


POINTERS = {"rcx": ("4889c8", "4885c9"), "r8": ("4c89c0", "4d85c0"), "r9": ("4c89c8", "4d85c9")}


def _pointer(a, register: str, optional: bool = False):
    """Leave the call to Python when the pointer in `register` is above 4 GB, or NULL unless it is `optional`."""
    move, test = POINTERS[register]
    a(move)("48c1e820").jump(JNE, "python")  # mov rax, register; shr rax, 32
    if not optional:
        a(test).jump(JE, "python")  # test register, register


def _tls_get(a):
    from .emu import TLS_MINIMUM_AVAILABLE

    a("89c8")("3d", TLS_MINIMUM_AVAILABLE).jump(JAE, "python")  # mov eax, ecx; cmp eax, 64
    a("65c7042568000000", 0)  # mov dword gs:[0x68], 0: the last error cleared
    a("65488b04c580140000").jump("e9", "return")  # mov rax, gs:[0x1480 + rax*8]


def _tls_set(a):
    from .emu import TLS_MINIMUM_AVAILABLE

    a("89c8")("3d", TLS_MINIMUM_AVAILABLE).jump(JAE, "python")
    a("65488914c580140000")("b8", 1).jump("e9", "return")  # mov gs:[0x1480 + rax*8], rdx; mov eax, 1


def _enter(a):
    """A section that is free, or already the caller's, as threads._try_enter enters it: LockCount at 8,
    RecursionCount at 12, OwningThread at 16. A section another thread holds goes on to Python, which waits."""
    _pointer(a, "rcx")
    a("658b142548000000")  # mov edx, gs:[0x48]: the caller's thread ID
    a("488b4110")("4885c0").jump(JE, "take")  # mov rax, [rcx+16]; test rax, rax: no owner
    a("4839d0").jump(JE, "take")  # cmp rax, rdx: the caller's own
    a("83790c00").jump(JNE, "python")  # cmp dword [rcx+12], 0: held by another
    a.label("take")("ff4108")("ff410c")("48895110")  # inc dword [rcx+8]; inc dword [rcx+12]; mov [rcx+16], rdx
    a("31c0").jump("e9", "return")


def _leave(a):
    _pointer(a, "rcx")
    a("658b142548000000")("48395110").jump(JNE, "done")  # mov edx, gs:[0x48]; cmp [rcx+16], rdx: not the owner
    a("83790c00").jump(JE, "done")  # cmp dword [rcx+12], 0: not entered
    a("ff4908")("ff490c").jump(JNE, "done")  # dec dword [rcx+8]; dec dword [rcx+12]: still entered
    a("48c74110", 0)  # mov qword [rcx+16], 0: free
    a.label("done")("31c0").jump("e9", "return")


def _begin_once(a):
    """InitOnceBeginInitialize for a set-up that is done (the INIT_ONCE's low bits are 2): nothing is pending, and the
    context is given. INIT_ONCE_CHECK_ONLY with INIT_ONCE_ASYNC, which fails, goes on to Python."""
    _pointer(a, "rcx"), _pointer(a, "r8"), _pointer(a, "r9", optional=True)
    a("8b01")("83e003")("83f802").jump(JNE, "python")  # mov eax, [rcx]; and eax, 3; cmp eax, 2
    a("89d0")("83e003")("83f803").jump(JE, "python")  # mov eax, edx; and eax, 3; cmp eax, 3
    a("41c700", 0)  # mov dword [r8], 0
    a("4d85c9").jump(JE, "done")  # test r9, r9
    a("488b01")("4883e0fc")("498901")  # mov rax, [rcx]; and rax, -4; mov [r9], rax
    a.label("done")("b8", 1).jump("e9", "return")


def _char_next(a):
    """CharNextA in a single-byte code page (codepages.DBCS_ROUTINES takes it away in a double-byte one)."""
    _pointer(a, "rcx")
    a("4889c8")("803900").jump(JE, "return")  # mov rax, rcx; cmp byte [rcx], 0: the end stays where it is
    a("48ffc0").jump("e9", "return")  # inc rax


def _bad_block(emu):
    """As winapi._bad_block_routine: a block in the heap's first mapping or the first thread's stack is good."""
    from .emu import HEAP_BASE, HEAP_SIZE, STACK_SIZE

    def body(a):
        _pointer(a, "rcx", optional=True)
        a("89d2")("85d2").jump(JE, "good")  # mov edx, edx: the size's low half, as the handler takes; test edx, edx
        for k, (begin, end) in enumerate([(HEAP_BASE, HEAP_BASE + HEAP_SIZE),
                                          (emu.stack_base, emu.stack_base + STACK_SIZE)]):
            a("81f9", begin).jump(JB, f"out{k}")("81f9", end).jump(JAE, f"out{k}")  # cmp ecx, begin; cmp ecx, end
            a("b8", end)("29c8")("39c2").jump(JBE, "good")  # mov eax, end; sub eax, ecx; cmp edx, eax: it fits
            a.label(f"out{k}")
        a.jump("e9", "python")
        a.label("good")("31c0").jump("e9", "return")
    return _leaf(body)


# ----- the clock (clock.py): whole milliseconds as 64 bits, then the microseconds left over as 32 ---------------------

def _clock_read(a):
    from .emu import CLOCK_WORDS

    a("48830425", CLOCK_WORDS)("01")  # add qword [CLOCK_WORDS], 1: clock.READ_COST


def _now(a):
    """RAX = the clock in microseconds; RDX is used."""
    from .emu import CLOCK_WORDS

    a("48690425", CLOCK_WORDS, 1000)  # imul rax, [ms], 1000
    a("8b1425", CLOCK_WORDS + 8)("4801d0")  # mov edx, [µs]; add rax, rdx


def _tick_count(a):
    from .emu import CLOCK_WORDS

    a("8b0425", CLOCK_WORDS)  # mov eax, [CLOCK_WORDS]: the milliseconds modulo 2^32, as the handlers give both counts
    _clock_read(a)
    a.jump("e9", "return")


def _unbiased_time(a):
    from .emu import CLOCK_WORDS

    _pointer(a, "rcx")
    a("8b0425", CLOCK_WORDS)("4869c0", 10000)("488901")  # mov eax, [ms]; imul rax, rax, 10000; mov [rcx], rax
    _clock_read(a)
    a("b8", 1).jump("e9", "return")


def _performance_counter(a):
    from .clock import PERFORMANCE_FREQUENCY

    _pointer(a, "rcx")
    _now(a)
    a("ba", PERFORMANCE_FREQUENCY)("48f7e2")  # mov edx, PERFORMANCE_FREQUENCY; mul rdx
    a("b9", 1_000_000)("48f7f1")  # mov ecx, 1000000; div rcx
    a("488b0c25", RCX)("488901")  # mov rcx, [RCX]; mov [rcx], rax
    _clock_read(a)
    a("b8", 1).jump("e9", "return")


def _file_time(a):
    """The wall clock as winapi.now_filetime gives it, in steps of 10 ms."""
    from .clock import START_US
    from .winapi import FIXED_SYSTEMTIME, _filetime_of

    _pointer(a, "rcx")
    _now(a)
    a("482d", START_US).jump(JB, "python")  # sub rax, START_US
    a("31d2")("b9", 10_000)("48f7f1")("4869c0", 100_000)  # xor edx, edx; mov ecx, 10000; div rcx; imul rax, rax, 100000
    a("48ba" + struct.pack("<Q", _filetime_of(FIXED_SYSTEMTIME)).hex())("4801d0")  # mov rdx, ...; add rax, rdx
    a("488b0c25", RCX)("488901")  # mov rcx, [RCX]; mov [rcx], rax
    a("31c0").jump("e9", "return")


# The routines that read the machine's clock in their own process's memory
CLOCK_ROUTINES = {"GetTickCount": _tick_count, "timeGetTime": _tick_count, "GetTickCount64": _tick_count,
                  "QueryUnbiasedInterruptTime": _unbiased_time, "QueryPerformanceCounter": _performance_counter,
                  "GetSystemTimeAsFileTime": _file_time, "GetSystemTimePreciseAsFileTime": _file_time}


def routines(emu) -> Dict[str, Callable[[int, int], bytes]]:
    from . import processes, winapi

    def process_id(address: int, slot: int) -> bytes:  # made at the first call, when a new process has its ID
        return constant(emu, "GetCurrentProcessId", processes.process_id(emu))(address, slot)

    never = _plain("b800000000c3")  # mov eax, 0; ret
    return {
        "GetCurrentThreadId": _plain("658b042548000000c3"),  # mov eax, gs:[0x48]; ret
        "GetCurrentProcessId": process_id,
        "GetLastError": _plain("658b042568000000c3"),  # mov eax, gs:[0x68]; ret
        "SetLastError": _plain("65890c2568000000b800000000c3"),  # mov gs:[0x68], ecx; mov eax, 0; ret
        "IsDBCSLeadByte": never, "IsDBCSLeadByteEx": never,  # a single-byte code page has no lead bytes
        "CharNextA": _leaf(_char_next),
        "TlsGetValue": _leaf(_tls_get), "FlsGetValue": _leaf(_tls_get),
        "TlsSetValue": _leaf(_tls_set), "FlsSetValue": _leaf(_tls_set),
        "EnterCriticalSection": _leaf(_enter), "LeaveCriticalSection": _leaf(_leave),
        "InitOnceBeginInitialize": _leaf(_begin_once),
        "GetProcessHeap": constant(emu, "GetProcessHeap", winapi.process_heap(emu)),
        **{name: _bad_block(emu) for name in ("IsBadReadPtr", "IsBadWritePtr", "IsBadHugeReadPtr", "IsBadHugeWritePtr")},
        **{name: _leaf(body) for name, body in CLOCK_ROUTINES.items()},
    }


def install(emu) -> None:
    from . import codepages, winapi

    lead_bytes = codepages.ansi(emu) in codepages.LEAD_BYTES
    for name, build in routines(emu).items():
        if not (lead_bytes and name in codepages.DBCS_ROUTINES):
            emu.add_routine(name, emu.handlers[name][0], build)
    for name, (handler, _, value) in winapi.CONSTS.items():
        if emu.handlers[name][0] is handler:  # not replaced since by a handler of its own
            emu.add_routine(name, handler, constant(emu, name, value))
