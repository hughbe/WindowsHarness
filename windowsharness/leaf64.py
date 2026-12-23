"""64-bit machine code for the calls a 64-bit program makes most, as winapi._leaf_routines has for 32-bit ones.

Each answers a call that only reads and writes its arguments, the TEB or the machine's clock (Emulator.add_routine): it
gives exactly what the Python handler gives, leaves every register but RAX and the status flags as they were, writes
nothing to the stack, and goes on to the Python handler for a call it doesn't answer. The handlers take a pointer's low
32 bits, since everything here is mapped below 4 GB, so a pointer above that is left to them as well.

An x64 call passes its first four arguments in RCX, RDX, R8 and R9, and the caller removes the others."""

from __future__ import annotations

import struct
from typing import Callable, Dict

from . import smallblocks
from .winapi import JBE, JE, JNE, _Asm

JA, JB, JAE, JNS = "0f87", "0f82", "0f83", "0f89"


def _word(k: int) -> int:
    from .emu import ROUTINE_SCRATCH

    return ROUTINE_SCRATCH + 8 * k


RCX, RDX, RAX, FLAGS, RESULT, RDI, SIZE, BLOCK = (_word(k) for k in range(8))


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


def _try_enter(a):
    """TryEnterCriticalSection: _enter, or 0 for a section another thread holds."""
    _pointer(a, "rcx")
    a("658b142548000000")("488b4110")("4885c0").jump(JE, "take")
    a("4839d0").jump(JE, "take")("83790c00").jump(JE, "take")
    a("31c0").jump("e9", "return")
    a.label("take")("ff4108")("ff410c")("48895110")("b8", 1).jump("e9", "return")


def _init_section(result: int):
    """InitializeCriticalSection and kin, as threads.InitializeCriticalSection."""
    def body(a):
        _pointer(a, "rcx")
        a("48c701", 0)("c74108", 0xFFFFFFFF)("c7410c", 0)  # mov qword [rcx], 0; mov dword [rcx+8], -1; ... [rcx+12], 0
        a("48c74110", 0)("48c74118", 0)("48c74120", 0)  # mov qword [rcx+16], 0; ... [rcx+24]; ... [rcx+32]
        a("b8", result).jump("e9", "return")
    return body


def _srw(shared: bool, release: bool):
    """The slim locks, as threads._try_srw and _release_srw: 1 while held alone, twice the number that share it. A lock
    that isn't free goes on to Python, which waits."""
    def body(a):
        _pointer(a, "rcx")
        a("8b01")  # mov eax, [rcx]
        if release and not shared:
            a("c701", 0)  # mov dword [rcx], 0
        elif release:
            a("83f802").jump(JB, "python")("832902")  # cmp eax, 2; sub dword [rcx], 2
        elif shared:
            a("a801").jump(JNE, "python")("830102")  # test al, 1; add dword [rcx], 2
        else:
            a("85c0").jump(JNE, "python")("c701", 1)  # test eax, eax; mov dword [rcx], 1
        a("31c0").jump("e9", "return")
    return body


def _init_srw(a):
    _pointer(a, "rcx")
    a("48c701", 0)("31c0").jump("e9", "return")  # mov qword [rcx], 0


# A list's head is 16 bytes (other._slist): its depth in 16 bits and a sequence number in 48, then the first entry.

def _init_slist(a):
    _pointer(a, "rcx")
    a("48c701", 0)("48c74108", 0)("31c0").jump("e9", "return")


def _push_slist(a):
    _pointer(a, "rcx")
    a("4889d0")("48c1e820").jump(JNE, "python")("85d2").jump(JE, "python")  # as _pointer, for RDX
    a("488b4108")("4883e0f0")("488902")  # mov rax, [rcx+8]; and rax, -16; mov [rdx], rax
    a("66ff01")("488101", 0x10000)("48895108")  # inc word [rcx]; add qword [rcx], 10000h; mov [rcx+8], rdx
    a.jump("e9", "return")


def _pop_slist(a):
    _pointer(a, "rcx")
    a("488b4108")("4883e0f0").jump(JE, "return")  # mov rax, [rcx+8]; and rax, -16: an empty list gives NULL
    a("4889c2")("48c1ea20").jump(JNE, "python")  # mov rdx, rax; shr rdx, 32
    a("488b10")("48895108")  # mov rdx, [rax]; mov [rcx+8], rdx
    a("66ff09")("488101", 0x10000).jump("e9", "return")  # dec word [rcx]; add qword [rcx], 10000h


def _depth_slist(a):
    _pointer(a, "rcx")
    a("0fb701").jump("e9", "return")  # movzx eax, word [rcx]


def _frequency(a):
    from .clock import PERFORMANCE_FREQUENCY

    _pointer(a, "rcx")
    a("48c701", PERFORMANCE_FREQUENCY)("b8", 1).jump("e9", "return")  # mov qword [rcx], frequency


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
    """As winapi._bad_block_routine: a block in the heap's first mapping or the first thread's stack is good, and so is
    one in a range the handler has found mapped (Emulator.note_good)."""
    from .emu import GOOD_COUNT, GOOD_RANGES, HEAP_BASE, HEAP_SIZE, STACK_SIZE

    def body(a):
        _pointer(a, "rcx", optional=True)
        a("89d2")("85d2").jump(JE, "good")  # mov edx, edx: the size's low half, as the handler takes; test edx, edx
        for k, (begin, end) in enumerate([(HEAP_BASE, HEAP_BASE + HEAP_SIZE),
                                          (emu.stack_base, emu.stack_base + STACK_SIZE)]):
            a("81f9", begin).jump(JB, f"out{k}")("81f9", end).jump(JAE, f"out{k}")  # cmp ecx, begin; cmp ecx, end
            a("b8", end)("29c8")("39c2").jump(JBE, "good")  # mov eax, end; sub eax, ecx; cmp edx, eax: it fits
            a.label(f"out{k}")
        for at in range(GOOD_RANGES, GOOD_RANGES + 8 * GOOD_COUNT, 8):  # (0, 0) holds no address
            a("3b0c25", at).jump(JB, f"not{at}")("8b0425", at + 4)  # cmp ecx, [start]; mov eax, [end]
            a("29c8").jump(JBE, f"not{at}")("39c2").jump(JBE, "good")  # sub eax, ecx: past it; cmp edx, eax: it fits
            a.label(f"not{at}")
        a.jump("e9", "python")
        a.label("good")("31c0").jump("e9", "return")
    return _leaf(body)


# ----- the heap's small blocks (smallblocks.py) ----------------------------------------------------------------------
# These do what Emulator.alloc and Emulator.free do with the same tables, so a run's blocks are where they would be with
# Python. The table is above 2 GB, where a 64-bit address's 32-bit displacement can't reach: 67h before an instruction
# makes its address 32-bit.

def _in_heap(a):
    """Leave the call to Python unless the address in ECX is in the heap's first mapping."""
    from .emu import HEAP_BASE, HEAP_SIZE

    a("81f9", HEAP_BASE).jump(JB, "python")("81f9", HEAP_BASE + HEAP_SIZE).jump(JAE, "python")


def _entries() -> int:
    """What to add to an address's quarter for the address of its entry."""
    from .emu import HEAP_BASE

    return smallblocks.ENTRIES - HEAP_BASE // 4


def _heap_alloc(a):
    """HeapAlloc for up to SMALL bytes: the block of that room freed last, or the next one at the heap's top, with its
    `size` bytes zeroed."""
    from .emu import HEAP_BASE, HEAP_SIZE

    table = smallblocks.HEAP_TABLE
    a("67833c25", table + 4)("00").jump(JNE, "python")  # cmp dword [table+4], 0: the heap may hold code
    a("4981f8", smallblocks.SMALL).jump(JA, "python")  # cmp r8, SMALL
    a("4489c2")("85d2").jump(JNE, "size")("ba", 1).label("size")  # mov edx, r8d; test edx, edx; mov edx, 1
    a("891425", SIZE)("83c20f")("83e2f0")  # mov [SIZE], edx; add edx, 15; and edx, -16: the room
    a("678b8a", table)("85c9").jump(JE, "top")  # mov ecx, [edx+table]; test ecx, ecx
    _in_heap(a)
    a("89c8")("c1e802")("678b80", _entries())  # mov eax, ecx; shr eax, 2; mov eax, [eax+entries]: the one before it
    a("678982", table).jump("e9", "got")  # mov [edx+table], eax
    a.label("top")("678b0c25", table)  # mov ecx, [table]
    _in_heap(a)
    a("8d0411")("3d", HEAP_BASE + HEAP_SIZE).jump(JA, "python")  # lea eax, [rcx+rdx]; cmp eax, end
    a("67890425", table)  # mov [table], eax
    a.label("got")("c1e20c")("0b1425", SIZE)("81ca", smallblocks.LIVE)  # shl edx, 12; or edx, [SIZE]; or edx, LIVE
    a("89c8")("c1e802")("678990", _entries())  # mov eax, ecx; shr eax, 2; mov [eax+entries], edx
    a("48893c25", RDI)("890c25", BLOCK)("89cf")  # mov [RDI], rdi; mov [BLOCK], ecx; mov edi, ecx
    a("8b0c25", SIZE)("89ca")("c1e903")("31c0")("f348ab")  # mov ecx, [SIZE]; mov edx, ecx; shr ecx, 3; xor eax, eax; rep stosq
    a("89d1")("83e107")("f3aa")  # mov ecx, edx; and ecx, 7; rep stosb
    a("488b3c25", RDI)("8b0425", BLOCK).jump("e9", "return")  # mov rdi, [RDI]; mov eax, [BLOCK]


def _heap_free(a):
    table = smallblocks.HEAP_TABLE
    _pointer(a, "r8")
    a("4489c1")  # mov ecx, r8d
    _in_heap(a)
    a("f6c10f").jump(JNE, "python")  # test cl, 15
    a("89c8")("c1e802")("678b90", _entries())  # mov eax, ecx; shr eax, 2; mov edx, [eax+entries]
    a("85d2").jump(JNS, "python")  # test edx, edx: no small block in use
    a("c1ea0c")("81e2", 0x1FF0)  # shr edx, 12; and edx, 1FF0h: its room
    a("8d0411")("673b0425", table).jump(JNE, "list")  # lea eax, [rcx+rdx]; cmp eax, [table]
    a("67890c25", table)("31d2").jump("e9", "entry")  # mov [table], ecx: the heap's last block; xor edx, edx
    a.label("list")("678b82", table)("67898a", table)("89c2")  # mov eax, [edx+table]; mov [edx+table], ecx; mov edx, eax
    a.label("entry")("89c8")("c1e802")("678990", _entries())  # mov eax, ecx; shr eax, 2; mov [eax+entries], edx
    a("b8", 1).jump("e9", "return")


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


# ----- mutexes (system.MUTEX_TABLE) ----------------------------------------------------------------------------------

def _mutex_cell(a):
    """ECX = where the state of the mutex with the handle in RCX is; any other object goes on to Python."""
    from .system import FIRST_HANDLE, MUTEX_CELLS, MUTEX_TABLE

    a("89c8")("2d", FIRST_HANDLE)  # mov eax, ecx; sub eax, FIRST_HANDLE
    a("3d", MUTEX_CELLS - MUTEX_TABLE).jump(JAE, "python")("a803").jump(JNE, "python")  # cmp eax, ...; test al, 3
    a("8b88", MUTEX_TABLE)("85c9").jump(JE, "python")  # mov ecx, [rax+MUTEX_TABLE]; test ecx, ecx


def _wait_mutex(a):
    _mutex_cell(a)
    a("8b01")("85c0").jump(JE, "take")  # mov eax, [rcx]: the owner; none
    a("653b042548000000").jump(JNE, "python")  # cmp eax, gs:[0x48]: another thread's
    a.label("take")("658b042548000000")("8901")("ff4104")  # mov eax, gs:[0x48]; mov [rcx], eax; inc dword [rcx+4]
    a("31c0").jump("e9", "return")


def _release_mutex(a):
    _mutex_cell(a)
    a("658b042548000000")("3901").jump(JNE, "python")  # mov eax, gs:[0x48]; cmp [rcx], eax: not the owner
    a("ff4904").jump(JNE, "done")("c701", 0)  # dec dword [rcx+4]: still held; mov dword [rcx], 0
    a.label("done")("b8", 1).jump("e9", "return")


def routines(emu) -> Dict[str, Callable[[int, int], bytes]]:
    from . import processes, winapi

    def process_id(address: int, slot: int) -> bytes:  # made at the first call, when a new process has its ID
        return constant(emu, "GetCurrentProcessId", processes.process_id(emu))(address, slot)

    never = _plain("b800000000c3")  # mov eax, 0; ret
    from . import codepages

    return {
        "HeapAlloc": _leaf(_heap_alloc), "HeapFree": _leaf(_heap_free),
        "TryEnterCriticalSection": _leaf(_try_enter), "InitializeCriticalSection": _leaf(_init_section(0)),
        "InitializeCriticalSectionAndSpinCount": _leaf(_init_section(1)),
        "InitializeCriticalSectionEx": _leaf(_init_section(1)), "DeleteCriticalSection": never,
        "QueryPerformanceFrequency": _leaf(_frequency), "GetACP": constant(emu, "GetACP", codepages.ansi(emu)),
        "InitializeSRWLock": _leaf(_init_srw),
        "AcquireSRWLockExclusive": _leaf(_srw(False, False)), "ReleaseSRWLockExclusive": _leaf(_srw(False, True)),
        "AcquireSRWLockShared": _leaf(_srw(True, False)), "ReleaseSRWLockShared": _leaf(_srw(True, True)),
        "InitializeSListHead": _leaf(_init_slist), "InterlockedPushEntrySList": _leaf(_push_slist),
        "InterlockedPopEntrySList": _leaf(_pop_slist), "QueryDepthSList": _leaf(_depth_slist),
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
        "WaitForSingleObject": _leaf(_wait_mutex), "ReleaseMutex": _leaf(_release_mutex),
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
