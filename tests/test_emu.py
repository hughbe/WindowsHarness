import random
import struct

import pytest

from windowsharness.emu import HEAP_BASE, PEB_BASE, STACK_SIZE, EmuError


@pytest.fixture
def emu(emulator):
    if not hasattr(emulator, "_clean"):
        emulator._clean = emulator.snapshot()
    emulator.restore(emulator._clean)
    return emulator


def call_import(emu, name, *args):
    slot = next(addr for addr, (_, n) in emu.imports.items() if n == name)
    code = b"".join(b"\x68" + struct.pack("<I", a) for a in reversed(args))
    code += b"\xb8" + struct.pack("<I", slot) + b"\xff\xd0\xc3"  # mov eax, slot; call eax; ret
    return emu.call(emu.alloc_bytes(code))


def test_the_process_heap_s_handle_can_be_read_as_memory(emu):
    """Wine's heap handle is its HEAP structure's address, which starts with zeroed fields: a program that passes it
    where a string is wanted (Microsoft's AdContac sample does, on a message being sent) reads an empty string, as
    from the PEB's ProcessHeap."""
    from windowsharness import winapi

    assert emu.u32(PEB_BASE + 0x18) == winapi.PROCESS_HEAP
    assert emu.read(winapi.PROCESS_HEAP, 4) == bytes(4)
    out = emu.alloc(8)
    assert winapi.HANDLERS["MultiByteToWideChar"][0](emu, 0, 0, winapi.PROCESS_HEAP, 0xFFFFFFFF, out, 4) == 1


def test_teb_is_reachable_through_fs(emu):
    assert emu.call(emu.alloc_bytes(bytes.fromhex("64a118000000c3"))) == 0x7FFD0000


def test_string_resources_are_loaded(emu):
    assert "OPX" in emu.strings[0x5DD]


def test_stub_pops_arguments(emu):
    text = emu.alloc_bytes(b"hello\0")
    assert call_import(emu, "lstrlenA", text) == 5
    assert emu.api_log[-1].name == "lstrlenA"


def test_message_box_is_recorded(emu):
    text = emu.alloc_bytes(b"Bad CRC\0")
    call_import(emu, "MessageBoxA", 0, text, 0, 0)
    assert emu.messages == ["Bad CRC"]


def test_virtual_files(emu):
    emu.files["C:\\A.OPX"] = bytearray(b"UOCF1234")
    name = emu.alloc_bytes(b"c:\\a.opx\0")
    handle = call_import(emu, "CreateFileA", name, 0x80000000, 0, 0, 3, 0, 0)
    buf = emu.alloc(8)
    assert call_import(emu, "_lread", handle, buf, 8) == 8
    assert emu.read(buf, 4) == b"UOCF"


def test_unhandled_import_names_the_call(emu):
    saved = emu.handlers.pop("GetVersion")
    try:
        with pytest.raises(EmuError, match="GetVersion"):
            call_import(emu, "GetVersion")
    finally:
        emu.handlers["GetVersion"] = saved


def test_every_import_has_a_stub(emu):
    assert [name for _, name in emu.imports.values() if name not in emu.handlers] == []


def test_runaway_loop_hits_budget(emu):
    with pytest.raises(EmuError) as info:
        emu.call(emu.alloc_bytes(b"\xeb\xfe"), budget=10_000)
    assert info.value.kind == "budget"


def test_an_uncounted_runaway_is_stopped_by_the_watchdog(emu, monkeypatch):
    from windowsharness import emu as emu_module

    monkeypatch.setattr(emu_module, "WATCHDOG_SECONDS", 2.0)
    emu.uncounted_over = 1_000_000
    with pytest.raises(EmuError, match="without calling Windows") as info:
        emu.call(emu.alloc_bytes(b"\xeb\xfe"), budget=100_000_000)
    assert info.value.kind == "budget"
    assert emu.call(emu.alloc_bytes(b"\xb8\x07\x00\x00\x00\xc3"), budget=100_000_000) == 7  # the next run is fine


def test_an_uncounted_runaway_calling_windows_uses_up_its_stub_calls(emu):
    emu.uncounted_over = 1_000_000
    slot = emu.add_stub("TEST", "Nothing", lambda emu: 0, 0)
    loop = emu.alloc_bytes(b"\xb8" + struct.pack("<I", slot) + b"\xff\xd0\xeb\xf7")  # mov eax, slot; call eax; jmp
    before = emu.stub_calls
    with pytest.raises(EmuError, match="calls to Windows") as info:
        emu.call(loop, budget=4_000_000)
    assert info.value.kind == "budget"
    assert emu.stub_calls - before == 4_000_000 // emu_module_constant("BLOCKS_PER_STUB_CALL") + 1


def test_a_run_past_its_deadline_stops_at_a_call_to_windows(emu):
    """Emulator.set_deadline: a program that keeps calling Windows stops once the wall-clock limit has passed, with
    EmuError "limit" naming what was limited and the call it was in; with no limit the same loop runs until its
    budget is used up."""
    emu.uncounted_over = 1_000_000
    slot = emu.add_stub("TEST", "Nothing", lambda emu: 0, 0)
    loop = emu.alloc_bytes(b"\xb8" + struct.pack("<I", slot) + b"\xff\xd0\xeb\xf7")  # mov eax, slot; call eax; jmp
    emu.set_deadline(0, "case Loop")
    try:
        before = emu.stub_calls
        with pytest.raises(EmuError, match=r"case Loop ran past its time limit, in TEST!Nothing called from ") as info:
            emu.call(loop, budget=100_000_000)
        assert info.value.kind == "limit"
        assert emu.stub_calls - before <= emu_module_constant("DEADLINE_CHECK_CALLS")
    finally:
        emu.set_deadline(None)
    with pytest.raises(EmuError) as info:
        emu.call(loop, budget=40_000)
    assert info.value.kind == "budget"


def test_a_small_budget_is_still_counted_when_large_ones_are_not(emu):
    emu.uncounted_over = 1_000_000
    with pytest.raises(EmuError, match="stopped after 10000 blocks"):
        emu.call(emu.alloc_bytes(b"\xeb\xfe"), budget=10_000)


def emu_module_constant(name):
    from windowsharness import emu as emu_module

    return getattr(emu_module, name)


def test_null_read_is_reported(emu):
    with pytest.raises(EmuError) as info:
        emu.call(emu.alloc_bytes(b"\xa1\x00\x00\x00\x00\xc3"))
    assert info.value.kind == "bad-memory"


def test_restore_undoes_writes(emu):
    snap = emu.snapshot()
    addr = emu.alloc_bytes(b"dirty")
    emu.files["X"] = bytearray(b"1")
    emu.restore(snap)
    assert "X" not in emu.files
    assert emu.alloc(5) == addr and emu.read(addr, 5) == bytes(5)


def test_moveable_handle_survives_realloc(emu):
    handle = call_import(emu, "GlobalAlloc", 2, 16)
    ptr = call_import(emu, "GlobalLock", handle)
    assert handle != ptr
    emu.write(ptr, b"abcd")
    assert call_import(emu, "GlobalReAlloc", handle, 4096, 2) == handle
    moved = call_import(emu, "GlobalLock", handle)
    assert emu.read(moved, 4) == b"abcd"
    assert call_import(emu, "GlobalSize", handle) == 4096
    assert call_import(emu, "GlobalHandle", moved) == handle


@pytest.mark.parametrize("flags", [2, 0])  # GMEM_MOVEABLE, GMEM_FIXED
def test_realloc_shrinks_in_place(emu, flags):
    # Windows' heap shrinks a block where it is; ORGCHART's box delete (0x4294D2) keeps a pointer across such a shrink.
    handle = call_import(emu, "GlobalAlloc", flags, 64)
    ptr = call_import(emu, "GlobalLock", handle)
    emu.write(ptr, b"abcd")
    assert call_import(emu, "GlobalReAlloc", handle, 16, 2) == handle
    assert call_import(emu, "GlobalLock", handle) == ptr and emu.read(ptr, 4) == b"abcd"
    assert call_import(emu, "GlobalSize", handle) == 16


def test_crt_realloc_shrinks_in_place_and_frees_at_zero(emu):
    from windowsharness import msvcrt

    block = emu.alloc(64)
    emu.write(block, b"abcd")
    assert msvcrt.realloc(emu, block, 16) == block and msvcrt._msize(emu, block) == 16
    assert msvcrt.realloc(emu, block, 128) == block  # the heap's last block grows where it is
    emu.alloc(16)
    grown = msvcrt.realloc(emu, block, 256)  # no longer last: it moves
    assert grown != block and emu.read(grown, 4) == b"abcd"
    assert msvcrt.realloc(emu, grown, 0) == 0


def test_discarded_block_reports_it(emu):
    handle = call_import(emu, "GlobalAlloc", 0x102, 16)
    call_import(emu, "GlobalReAlloc", handle, 0, 2)
    assert call_import(emu, "GlobalFlags", handle) & 0x4000
    assert call_import(emu, "GlobalLock", handle) == 0


def test_a_freed_moveable_handle_cannot_be_locked(emu):
    # Windows' GlobalLock gives NULL and ERROR_INVALID_HANDLE for a freed handle. ORGCHART's drag (0x479491) locks a
    # handle it has freed and goes on when the lock fails; a pointer would send it into memory that isn't there.
    handle = call_import(emu, "GlobalAlloc", 2, 16)
    assert call_import(emu, "GlobalFree", handle) == 0
    assert call_import(emu, "GlobalLock", handle) == 0 and emu.last_error == 6
    assert call_import(emu, "GlobalFlags", handle) == 0 and call_import(emu, "GlobalSize", handle) == 0
    fixed = call_import(emu, "GlobalAlloc", 0, 16)
    assert call_import(emu, "GlobalLock", fixed) == fixed  # a fixed block's handle is its address


def test_zero_byte_moveable_block_is_discarded_until_realloc(emu):
    # GlobalAlloc's documentation: GMEM_MOVEABLE with 0 bytes gives a handle to a block marked discarded, which
    # GlobalLock can't lock (Outlook 98 reads an empty nickname file this way and treats the NULL as a failure)
    handle = call_import(emu, "GlobalAlloc", 2, 0)
    assert handle and call_import(emu, "GlobalFlags", handle) & 0x4000
    assert call_import(emu, "GlobalLock", handle) == 0 and call_import(emu, "GlobalSize", handle) == 0
    assert call_import(emu, "GlobalReAlloc", handle, 8, 2) == handle
    assert call_import(emu, "GlobalLock", handle) and call_import(emu, "GlobalSize", handle) == 8


def _program_calls(emu, calls):
    """Make each (name, args) call as the program does, through the import's pointer, with ECX and the flags
    set; return what each returned, with ECX and the status flags after it."""
    out = emu.alloc(12 * len(calls))
    code = bytearray()
    for k, (name, args) in enumerate(calls):
        pointer = emu.iat[name][0][0]
        code += b"\xb9" + struct.pack("<I", 0x1234567 + k)  # mov ecx, ...
        code += [b"\xb0\x7f\x04\x01", b"\x31\xc0", b"\xf9"][k % 3]  # OF, SF and AF; or ZF and PF; or CF
        for a in reversed(args):
            code += b"\x68" + struct.pack("<I", a)  # push
        code += b"\xff\x15" + struct.pack("<I", pointer)  # call [pointer]
        code += b"\x9c\x5a"  # pushfd; pop edx
        for i, reg in enumerate((b"\xa3", b"\x89\x0d", b"\x89\x15")):  # mov [out], eax / ecx / edx
            code += reg + struct.pack("<I", out + 12 * k + 4 * i)
    emu.call(emu.alloc_bytes(bytes(code) + b"\xc3"))
    results = struct.unpack(f"<{3 * len(calls)}I", emu.read(out, 12 * len(calls)))
    return [(eax, ecx, flags & 0x8D5) for eax, ecx, flags in zip(results[::3], results[1::3], results[2::3])]


def test_memory_routines_answer_as_the_handlers_do(emu):
    """GlobalLock, GlobalUnlock, GlobalFlags and GlobalSize are x86 routines while nothing observes the stubs
    (winapi.install). Random calls get the same answers, registers and flags from them as from the Python
    handlers, and leave the same handle table, heap and stack: a program may read stack it never wrote (ORGCHART.EXE
    does), so a routine mustn't write even below ESP."""
    from windowsharness import winapi

    rng = random.Random(7)
    start = emu.snapshot()
    runs = {}
    for fast in (True, False):
        emu.restore(start)
        emu.fast_routines = fast
        rng.seed(7)
        handles, answers = [], []
        try:
            for _ in range(40):
                calls = []
                for _ in range(rng.randrange(1, 12)):
                    pick = rng.random()
                    count = winapi._handle_count(emu)
                    junk = [0, winapi.HANDLE_BASE, winapi.HANDLE_BASE + 4, winapi.HANDLE_BASE + 8 * (count + 1),
                            0xFFFFFFF8, emu.heap_top - 16]
                    handle = rng.choice(handles + junk) if handles and rng.random() < 0.8 else rng.choice(junk)
                    if pick < 0.08:
                        calls.append(("GlobalAlloc", (rng.choice([0, 2, 0x42, 0x102]), rng.randrange(1, 64))))
                    elif pick < 0.14:
                        calls.append(("GlobalReAlloc", (handle, rng.choice([0, 8, 128]), rng.choice([2, 0x80, 0x182]))))
                    elif pick < 0.17:
                        calls.append(("GlobalFree", (handle,)))
                    else:
                        calls.append((rng.choice(["GlobalLock", "GlobalUnlock", "GlobalFlags", "GlobalSize"]), (handle,)))
                got = _program_calls(emu, calls)
                for (name, _), (eax, _, _) in zip(calls, got):
                    if name == "GlobalAlloc":
                        handles.append(eax)
                answers.append(got)
            routed = sum(call.name in winapi.ROUTINES for call in emu.api_log)
            table = emu.read(winapi.HANDLE_TABLE, 32 * (winapi._handle_count(emu) + 1))
            table = table[:4] + table[32:]  # not the words where a routine keeps registers
            memory = emu.read(HEAP_BASE, emu.heap_top - HEAP_BASE) + emu.read(emu.stack_base, STACK_SIZE)
            runs[fast] = (answers, table, memory, routed)
        finally:
            emu.fast_routines = True
    assert runs[True][:3] == runs[False][:3]  # the flags too: a Python handler leaves them as they were
    assert runs[False][3] > 0 and runs[True][3] < runs[False][3]  # the routines answered most calls
    assert all(ecx == 0x1234567 + k for got in runs[True][0] for k, (_, ecx, _) in enumerate(got))


LEAF_CALLS = {"GetLastError": 0, "SetLastError": 1, "IsDBCSLeadByte": 1, "TlsGetValue": 1, "TlsSetValue": 2,
              "MulDiv": 3, "SetRect": 5, "OffsetRect": 3, "IntersectRect": 3, "InterlockedIncrement": 1,
              "InterlockedDecrement": 1, "OpenThreadToken": 4, "OpenProcessToken": 3, "GetTokenInformation": 5,
              "CloseHandle": 1, "EnterCriticalSection": 1, "LeaveCriticalSection": 1, "GetLengthSid": 1,
              "IsBadReadPtr": 2, "IsBadWritePtr": 2, "GetCurrentThread": 0, "IsDBCSLeadByteEx": 2,
              "GetCurrentThreadId": 0, "GetTickCount": 0, "timeGetTime": 0, "GetTickCount64": 0,
              "QueryUnbiasedInterruptTime": 1, "QueryPerformanceCounter": 1, "CharNextA": 1,
              "WaitForSingleObject": 2, "ReleaseMutex": 1, "FlsGetValue": 1, "FlsSetValue": 2, "GetACP": 0,
              "GetCurrentProcessId": 0}


def _imported(emu, name):
    """An import pointer for `name`, as the loader makes for a program that imports it (_bind_imports)."""
    if name not in emu.iat:
        slot = emu.import_slot("KERNEL32.dll", name)
        emu._write_slot(slot, emu.handlers[name][1])
        pointer = emu.alloc_bytes(struct.pack("<I", slot))
        emu.iat[name] = [(pointer, slot)]


def test_leaf_routines_answer_as_the_handlers_do(emu):
    """The leaf calls in x86 (winapi._leaf_routines) give the answers, registers, flags, last error, TLS values and
    memory the Python handlers give, for random arguments: MulDiv's rounding, its zero and overflowing quotients,
    TLS indexes past the 64 slots, rectangles that overlap or don't, a destination that is also a source, and the
    process's token handles opened, read (TokenUser, into buffers too small or not) and closed, more than the pool
    holds and some twice, and critical sections entered and left, more often than entered, and mutexes likewise."""
    added = [name for name in LEAF_CALLS if name not in emu.iat]
    for name in added:
        _imported(emu, name)
    try:
        _compare_leaf_routines(emu)
    finally:  # the emulator is shared with other tests, and its import table outlives a restore
        for name in added:
            del emu.iat[name]
        emu._routed = None


def _compare_leaf_routines(emu):
    from windowsharness import clock, security, system
    from windowsharness.emu import TEB_BASE

    rects = emu.alloc(16 * 6)
    word, times = emu.alloc(8), emu.alloc(16)
    tokens = emu.alloc(0x40)  # handles written, and TokenUser read
    sections = emu.alloc(24 * 3)
    pool = [security._pool(emu) + 4 * k for k in range(security.TOKEN_POOL)]
    mutexes = [system.CreateMutexA(emu, 0, k == 1, 0) for k in range(3)] + [system.CreateEventA(emu, 0, 1, 1, 0)]
    system._hold(emu, system.objects(emu)[mutexes[2]], 0x999, 1)  # another thread's
    start = emu.snapshot()
    edge = [0, 1, 2, 3, 0xFFFFFFFF, 0xFFFFFFFE, 0x7FFFFFFF, 0x80000000, 0x80000001, 0x40000000, 0xC0000000, 65536]
    runs = {}
    for fast in (True, False):
        emu.restore(start)
        clock.set_now(emu, 0xFFFFFFF0 * 1000 + 250)  # about to pass 2^32 ms; a snapshot doesn't keep the clock
        emu.fast_routines = fast
        rng = random.Random(11)
        emu.write(rects, bytes(rng.randrange(256) if k % 4 == 0 else rng.choice([0, 0xFF]) for k in range(96)))
        # Three critical sections: free, and two held by the first thread (the caller), twice and once
        emu.write(sections, struct.pack("<6I", 0, 0xFFFFFFFF, 0, 0, 0, 0) + struct.pack("<6I", 0, 1, 2, 0x104, 0, 0) +
                  struct.pack("<6I", 0, 0, 1, 0x104, 0, 0))
        answers = []
        try:
            for _ in range(60):
                calls = []
                for _ in range(rng.randrange(1, 12)):
                    name = rng.choice(list(LEAF_CALLS))
                    if name == "MulDiv":
                        args = tuple(rng.choice(edge) if rng.random() < 0.3 else rng.randrange(-5000, 5000) & 0xFFFFFFFF
                                     for _ in range(3))
                    elif name[:3] in ("Tls", "Fls"):
                        args = (rng.choice([0, 1, 5, 63, 64, 100]), rng.randrange(1 << 32))[:LEAF_CALLS[name]]
                    elif name.endswith("Rect"):
                        pick = [rects + 16 * rng.randrange(6) for _ in range(3)]
                        small = [rng.randrange(-40, 40) & 0xFFFFFFFF for _ in range(4)]
                        args = {"SetRect": (pick[0], *small), "OffsetRect": (pick[0], *small[:2]),
                                "IntersectRect": tuple(pick)}[name]
                    elif name.startswith("Query"):
                        args = (times + 8 * rng.randrange(2),)
                    elif name.startswith("Interlocked"):
                        args = (word + rng.choice([0, 4]),)
                    elif name == "OpenThreadToken":
                        args = (0xFFFFFFFE, 8, rng.randrange(2), tokens)
                    elif name == "OpenProcessToken":
                        args = (0xFFFFFFFF, 8, tokens + 4 * rng.randrange(2))
                    elif name == "GetTokenInformation":
                        args = (rng.choice(pool), rng.choice([1, 1, 1, 2]), rng.choice([tokens + 8, 0]),
                                rng.choice([0, 35, 36, 37, 48]), rng.choice([tokens + 4, 0]))
                    elif name == "GetLengthSid":
                        args = (tokens + 0x10 + 4 * rng.randrange(4),)
                    elif name.startswith("IsBad"):
                        from windowsharness.emu import HEAP_BASE, HEAP_SIZE

                        args = (rng.choice([0, rects, HEAP_BASE + HEAP_SIZE - 8, 0x7FF00000, emu.stack_base + 0x100,
                                            emu.base + 0x10]),
                                rng.choice([0, 1, 8, 9, 0x10000, 0xFFFFFFFF]))
                    elif name.endswith("CriticalSection"):
                        args = (sections + 24 * rng.randrange(3),)
                    elif name in ("WaitForSingleObject", "ReleaseMutex"):
                        args = (rng.choice(mutexes[:2] * 4 + mutexes[2:] + [0, mutexes[0] + 1]), 0)[:LEAF_CALLS[name]]
                    elif name == "CharNextA":
                        args = (rects + rng.randrange(94),)
                    elif name == "CloseHandle":
                        args = (rng.choice(pool[:4] + [pool[-1], pool[0] + 2]),)
                    else:
                        args = tuple(rng.randrange(1 << 32) for _ in range(LEAF_CALLS[name]))
                    calls.append((name, args))
                answers.append(_program_calls(emu, calls))
                runs.setdefault("calls", []).append(calls) if fast else None
            routed = sum(call.name in LEAF_CALLS for call in emu.api_log)
            memory = emu.read(rects, 96) + emu.read(word, 8) + emu.read(times, 16) + emu.read(TEB_BASE, 0x1000) + emu.read(tokens, 0x40) + \
                emu.read(security.TOKENS_FREE, 4) + emu.read(sections, 24 * 3) + emu.read(system.MUTEX_CELLS, 0x100)
            runs[fast] = (answers, (memory, clock.now(emu)), routed)
        finally:
            emu.fast_routines = True
    for a, b, c in zip(runs[True][0], runs[False][0], runs.get("calls", [])):
        assert a == b, [(x, y, z) for x, y, z in zip(a, b, c) if x != y]
    assert runs[True][:2] == runs[False][:2]
    assert runs[False][2] > 0 and runs[True][2] < runs[False][2] / 4  # the routines answered most calls


def test_the_heap_s_routines_give_the_blocks_python_gives(emu):
    """Random HeapAlloc and HeapFree calls, answered in x86 and in Python: the same blocks, zeroed as far as asked, the
    same sizes and registers, and the same heap afterwards. Blocks are freed twice, too large for the routine, or from
    Python's own allocator."""
    from windowsharness import winapi

    names = [name for name in ("HeapAlloc", "HeapFree") if name not in emu.iat]
    for name in ("HeapAlloc", "HeapFree"):
        _imported(emu, name)
    start, heap, runs = emu.snapshot(), winapi.GetProcessHeap(emu), []
    try:
        for fast in (True, False):
            emu.restore(start)
            emu.fast_routines, rng, blocks, seen = fast, random.Random(3), [], []
            for step in range(250):
                calls = []
                for _ in range(rng.randrange(1, 8)):
                    if rng.random() < 0.55 or not blocks:
                        size = rng.choice([0, 1, 3, 4, 7, 15, 16, 17, 40, 100, 1000, 4080, 4095, 4096, 4097, 9000])
                        calls.append(("HeapAlloc", (heap, rng.choice([0, 8]), size)))
                    else:
                        block = rng.choice(blocks) if rng.random() < 0.2 else blocks.pop(rng.randrange(len(blocks)))
                        calls.append(("HeapFree", (heap, 0, rng.choice([block, block, block, block + 4, 0]))))
                before = emu.heap_top
                got = _program_calls(emu, calls)
                for (name, args), (eax, _, _) in zip(calls, got):
                    if name == "HeapAlloc" and emu.heap_sizes.get(eax) == max(args[2], 1):  # not freed again since
                        seen.append(emu.read(eax, args[2]))
                        emu.write(eax, bytes([step % 255 + 1]) * args[2])
                        blocks.append(eax)
                blocks.append(emu.alloc(rng.choice([24, 4096])))
                seen.append((got, emu.heap_top - before, [emu.heap_sizes.get(b) for b in blocks]))
            for name in ("HeapAlloc", "HeapFree"):
                emu.write(emu.iat[name][0][0], bytes(4))  # where the import leads, which is what differs
            runs.append((seen, emu.read(HEAP_BASE, emu.heap_top - HEAP_BASE),
                         sum(call.name in ("HeapAlloc", "HeapFree") for call in emu.api_log)))
        assert runs[0][0] == runs[1][0] and runs[0][1] == runs[1][1]
        # Python still gives the blocks in the pages where _program_calls has put code, and the large ones
        assert 0 < runs[0][2] < runs[1][2] * 0.75
    finally:  # the emulator is shared with other tests
        emu.fast_routines, emu._routed = True, None
        emu.restore(start)
        for name in names:
            del emu.iat[name]


def test_new_memory_fills_what_windows_leaves_undefined():
    """Emulator.new_memory: a program's new blocks hold that byte unless the call promises zeros, and so do the bytes a
    block grows by; without it they are zeros. The program's own calls, which machine code answers otherwise, too."""
    from windowsharness import msvcrt, winapi
    from windowsharness.emu import Emulator

    emu = Emulator()
    heap = winapi.GetProcessHeap(emu)
    for name in ("HeapAlloc", "HeapFree"):
        _imported(emu, name)
    assert emu.read(_program_calls(emu, [("HeapAlloc", (heap, 0, 40))])[0][0], 40) == bytes(40)
    emu.new_memory = 0xCD
    junk = b"\xCD" * 40
    for flags, wanted in ((0, junk), (winapi.HEAP_ZERO_MEMORY, bytes(40))):
        block = _program_calls(emu, [("HeapAlloc", (heap, flags, 40))])[0][0]
        assert emu.read(block, 40) == wanted
        emu.write(block, b"a" * 40)
        moved = winapi.HeapReAlloc(emu, heap, flags, block, 80)
        assert emu.read(moved, 80) == b"a" * 40 + wanted
    assert emu.read(winapi.GlobalAlloc(emu, 0, 40), 40) == junk
    assert emu.read(winapi.GlobalAlloc(emu, winapi.GMEM_ZEROINIT, 40), 40) == bytes(40)
    handle = winapi.GlobalAlloc(emu, winapi.GMEM_MOVEABLE | winapi.GMEM_ZEROINIT, 40)
    assert emu.read(winapi.GlobalLock(emu, handle), 40) == bytes(40)
    grown = winapi.GlobalReAlloc(emu, handle, 80, 0)
    assert emu.read(winapi.GlobalLock(emu, grown), 80) == bytes(40) + junk
    assert emu.read(msvcrt.malloc(emu, 40), 40) == junk
    assert emu.read(msvcrt.calloc(emu, 4, 10), 40) == bytes(40)
    assert emu.read(winapi.HANDLERS["CoTaskMemAlloc"][0](emu, 40), 40) == junk
    assert emu.read(emu.alloc(40), 40) == bytes(40)  # the harness's own blocks are still zeroed
    with pytest.raises(ValueError):
        emu.new_memory = 256


def test_a_block_where_code_has_run_is_python_s_to_give(emu):
    """Emulator.alloc drops the translations of what was there, on every engine of the process; the routine can't."""
    from windowsharness import winapi

    added = "HeapAlloc" not in emu.iat
    _imported(emu, "HeapAlloc")
    start, heap = emu.snapshot(), winapi.GetProcessHeap(emu)
    try:
        ask = lambda size: _program_calls(emu, [("HeapAlloc", (heap, 0, size))])[0][0]
        python = lambda: sum(call.name == "HeapAlloc" for call in emu.api_log)
        emu.alloc(-emu.heap_top % 0x1000 + 0x3000)  # past the pages where _program_calls puts its code
        page = emu.alloc(0x1000 - 16) & ~0xFFF
        code = emu.alloc_bytes(b"\xb8\x07\x00\x00\x00\xc3" + bytes(294))  # mov eax, 7; ret: a size no other block has
        emu.alloc(16)  # so that the freed block isn't the heap's last, which would join the space after it
        assert emu.call(code) == 7
        emu.free(code)
        before = python()
        assert ask(300) == code and python() == before + 1
        assert emu.read(code, 6) == bytes(6)
        emu.write(code, b"\xb8\x09\x00\x00\x00\xc3")
        assert emu.call(code) == 9 and page <= code
    finally:
        emu.restore(start)
        emu._routed = None
        if added:
            del emu.iat["HeapAlloc"]


def test_the_character_routines_answer_as_the_handlers_do_for_every_byte(emu):
    """CharNextA with each byte value at the pointer and each of a few after it, and the lead-byte calls with each byte
    in each code page, in x86 and in Python: the same result for each."""
    text = emu.alloc(0x208)
    calls = [("CharNextA", (text + k,)) for k in range(0x206)]
    calls += [("IsDBCSLeadByte", (byte,)) for byte in range(256)]
    calls += [("IsDBCSLeadByteEx", (cp, byte)) for cp in (0, 1, 437, 932, 1252) for byte in range(256)]
    added = [name for name in dict(calls) if name not in emu.iat]
    for name in added:
        _imported(emu, name)
    try:
        for after in (0, 1, 0x40, 0x81, 0xFF):
            emu.write(text, b"".join(bytes([byte, after]) for byte in range(256)) + b"a\0\0\0")
            answers = []
            for fast in (True, False):
                emu.fast_routines, before = fast, len(emu.api_log)
                answers.append([_program_calls(emu, calls[at:at + 12]) for at in range(0, len(calls), 12)])
                assert (len(emu.api_log) == before) is fast  # no call reached Python, or each did
            assert answers[0] == answers[1]
    finally:  # the emulator is shared with other tests
        emu.fast_routines, emu._routed = True, None
        for name in added:
            del emu.iat[name]


def test_the_performance_counter_s_routine_computes_as_the_handler_does(emu):
    from windowsharness import clock

    out = emu.alloc(8)
    added = "QueryPerformanceCounter" not in emu.iat
    if added:
        _imported(emu, "QueryPerformanceCounter")
    rng = random.Random(3)
    before = clock.now(emu)
    try:
        for ms in [0, 1, 0xFFFFFFFF, 1 << 32] + [rng.randrange(1 << 32) for _ in range(30)]:
            now = ms * 1000 + rng.randrange(1000)
            clock.set_now(emu, now)
            assert _program_calls(emu, [("QueryPerformanceCounter", (out,))])[0][0] == 1
            assert struct.unpack("<Q", emu.read(out, 8))[0] == now * clock.PERFORMANCE_FREQUENCY // 1_000_000
            assert clock.now(emu) == now + clock.READ_COST
    finally:  # the emulator is shared with other tests
        clock.set_now(emu, before)
        if added:
            del emu.iat["QueryPerformanceCounter"]


def test_replacing_a_handler_sends_its_import_to_python_again(emu):
    """route_fast does nothing while the handlers and imports are the ones it last saw. A handler replaced after that
    is called at once, and so is the routine again when the handler is put back."""
    added = "GetTickCount" not in emu.iat
    if added:
        _imported(emu, "GetTickCount")
    handler = emu.handlers["GetTickCount"]
    try:
        first = _program_calls(emu, [("GetTickCount", ())])[0][0]
        emu.handlers["GetTickCount"] = (lambda e: 77, 0)
        assert _program_calls(emu, [("GetTickCount", ())])[0][0] == 77
        emu.handlers["GetTickCount"] = handler
        assert _program_calls(emu, [("GetTickCount", ())])[0][0] == first + 1
    finally:  # the emulator is shared with other tests
        emu.handlers["GetTickCount"] = handler
        if added:
            del emu.iat["GetTickCount"]


def test_a_snapshot_leaves_the_clock_alone(emu):
    from windowsharness import clock

    start = emu.snapshot()
    before = clock.now(emu)
    clock.advance(emu, 1_234_567)
    emu.restore(start)
    assert clock.now(emu) == before + 1_234_567


@pytest.mark.parametrize("uncounted", [False, True])
def test_a_second_thread_sends_the_memory_calls_to_python(emu, uncounted, monkeypatch):
    """A thread's slice counts instructions, which an x86 routine would change, so once a second thread exists the
    routines stand aside (Emulator.route_fast). An emulator whose slices run uncounted (Outlook's) keeps them."""
    from windowsharness import threads

    monkeypatch.setattr(emu, "uncounted_over", 20_000_000 if uncounted else None)
    handle = call_import(emu, "GlobalAlloc", 2, 16)
    before = len(emu.api_log)
    call_import(emu, "GlobalLock", handle)
    assert len(emu.api_log) == before + 1  # call_import goes through the slot, so the handler logs it
    pointer, slot = emu.iat["GlobalLock"][0]
    assert emu.u32(pointer) != slot
    saved = emu.__dict__.get("_threads")
    try:
        threads.create(emu, emu.alloc_bytes(b"\xc3"), 0, threads.CREATE_SUSPENDED)
        assert (emu.u32(pointer) == slot) != uncounted
    finally:  # the emulator is shared with other tests
        emu.__dict__.pop("_threads", None)
        if saved is not None:
            emu._threads = saved
        emu.route_fast()


def test_a_hook_added_after_its_code_ran_is_called(emu):
    """Translations outlive a restore, so a hook added after the code it watches has run must drop them: probes
    add theirs between runs of the same emulator."""
    from unicorn import UC_HOOK_CODE, UC_HOOK_MEM_READ

    word = emu.alloc_bytes(struct.pack("<I", 5))
    code = emu.alloc_bytes(b"\xa1" + struct.pack("<I", word) + b"\x40\xc3")  # mov eax, [word]; inc eax; ret
    start = emu.snapshot()
    assert emu.call(code) == 6
    emu.restore(start)
    ran, read = [], []
    near = emu.uc.hook_add(UC_HOOK_CODE, lambda uc, address, size, _: ran.append(address), begin=code + 5, end=code + 5)
    anywhere = emu.uc.hook_add(UC_HOOK_MEM_READ, lambda uc, access, address, size, value, _: read.append(address))
    try:
        assert emu.call(code) == 6
    finally:
        emu.uc.hook_del(near)
        emu.uc.hook_del(anywhere)
    assert ran == [code + 5] and word in read


def test_a_hook_added_while_code_runs_is_called_on_code_that_ran_before(emu):
    """A probe may add a hook from inside another, as a call runs: on the return address a function was called from
    (test_ruleswiz.py's ScDupPropset probe). Code translated by an earlier call must call it too, in the same run."""
    from unicorn import UC_HOOK_CODE

    inner = emu.alloc_bytes(b"\xb8\x07\x00\x00\x00\xc3")  # mov eax, 7; ret
    outer = emu.alloc_bytes(b"\xb8" + struct.pack("<I", inner) + b"\xff\xd0\x40\xc3")  # call inner; inc eax; ret
    back = outer + 7
    assert emu.call(outer) == 8
    ran, added = [], []

    def on_inner(uc, address, size, _):
        if not added:
            added.append(emu.uc.hook_add(UC_HOOK_CODE, lambda uc, a, s, _: ran.append(a), begin=back, end=back))

    first = emu.uc.hook_add(UC_HOOK_CODE, on_inner, begin=inner, end=inner)
    try:
        assert emu.call(outer) == 8
    finally:
        emu.uc.hook_del(first)
        for handle in added:
            emu.uc.hook_del(handle)
    assert ran == [back]


def test_a_runaway_spends_the_same_blocks_every_time(emu):
    loop = emu.alloc_bytes(b"\x49\x75\xfd\xeb\xfb")  # dec ecx; jnz back; jmp back
    stops = []
    for _ in range(2):
        with pytest.raises(EmuError, match="stopped after 5000 blocks") as info:
            emu.call(loop, budget=5000, this=1000)
        stops.append((info.value.eip, emu.reg("ecx"), emu._counter.used))
    assert stops[0] == stops[1]


def test_a_call_nested_with_no_call_running_counts_its_own_blocks(emu):
    """Another process's window procedure is called nested (its thread's run left the depth set) while no call runs
    in that process's emulator, so nothing has set the block count for it: it counts its own blocks from its start.
    MAPISP32.EXE's spooler window stopped on its first block (test_exchange.py's back-patch test)."""
    from unicorn.x86_const import UC_X86_REG_ESP

    from windowsharness.emu import STACK_SIZE

    seven = emu.alloc_bytes(b"\xb8\x07\x00\x00\x00\xc3")  # mov eax, 7; ret
    emu.uc.reg_write(UC_X86_REG_ESP, emu.stack_base + STACK_SIZE - 0x100)
    emu.depth = 1
    try:
        assert emu.call(seven) == 7
    finally:
        emu.depth = 0


def test_temp_file_name_creates_the_file(emu):
    buf = emu.alloc(260)
    call_import(emu, "GetTempFileNameA", emu.alloc_bytes(b"C:\\TEMP\\\0"), emu.alloc_bytes(b"OPW\0"), 0, buf)
    assert emu.cstr(buf).decode().upper() in emu.files


def test_wsprintf(emu):
    import struct as s

    slot = next(addr for addr, (_, n) in emu.imports.items() if n == "wsprintfA")
    buf = emu.alloc(64)
    fmt = emu.alloc_bytes(b"%s=%04d %x %-3c|\0")
    word = emu.alloc_bytes(b"id\0")
    args = [buf, fmt, word, 42, 255, ord("z")]
    code = b"".join(b"\x68" + s.pack("<I", a) for a in reversed(args))
    code += b"\xb8" + s.pack("<I", slot) + b"\xff\xd0" + b"\x83\xc4" + bytes([4 * len(args)]) + b"\xc3"
    emu.call(emu.alloc_bytes(code))
    assert emu.cstr(buf) == b"id=0042 ff z  |"


def test_nested_call_from_a_stub(emu):
    from windowsharness.winapi import HANDLERS

    inner = emu.alloc_bytes(b"\xb8\x07\x00\x00\x00\xc3")  # mov eax, 7; ret
    emu.handlers["GetVersion"] = (lambda e: e.call(inner) * 10, 0)
    try:
        assert call_import(emu, "GetVersion") == 70
    finally:
        emu.handlers["GetVersion"] = HANDLERS["GetVersion"]


def test_write_watch_sees_the_program_and_its_stubs(emu):
    rect = emu.alloc(16)
    seen = []
    stop = emu.watch_writes(rect, rect + 16, lambda pc, address, data, stub: seen.append((address - rect, data, stub)))
    call_import(emu, "SetRect", rect, 1, 2, 3, 4)  # a stub's write, which Unicorn's hooks don't see
    store = emu.alloc_bytes(b"\xc7\x05" + struct.pack("<II", rect + 4, 7) + b"\xc3")  # mov dword [rect+4], 7; ret
    emu.call(store)
    stop()
    emu.call(store)
    assert seen == [(0, b"", "SetRect"), (4, struct.pack("<I", 7), None)]



def test_the_heap_goes_on_in_a_new_segment_when_something_is_mapped_after_it():
    """A Windows heap that can't grow where it is reserves a new segment at a free address (RtlpExtendHeap). The
    emulated heap does the same when a DLL is mapped after it, keeps the old segment's blocks, and a snapshot taken
    before the new segment gets it back: the chunk is used again rather than mapped twice."""
    from unicorn import UC_PROT_ALL

    from windowsharness import emu as emu_module
    from windowsharness.emu import Emulator

    emu = Emulator()
    first_end = emu_module.HEAP_BASE + emu_module.HEAP_SIZE
    emu.uc.mem_map(first_end, 0x10000, UC_PROT_ALL)  # a DLL's image right after the first 64 MB
    old = emu.alloc(0x100)
    emu.write(old, b"old block")
    before = emu.snapshot()
    emu.alloc(first_end - emu.heap_top - 0x100)
    block = emu.alloc(0x1000)  # doesn't fit, and the heap can't grow over the image
    assert emu.heap_segment <= block and block + 0x1000 <= emu.heap_end and emu.read(old, 9) == b"old block"
    assert not any(b < block + 0x1000 and block <= last for b, last, _ in emu.uc.mem_regions()
                   if not emu.heap_segment <= b < emu.heap_end)
    emu.write(block, b"new segment")
    after = emu.snapshot()
    emu.restore(before)
    assert emu.heap_top == old + 0x100
    emu.restore(after)
    assert emu.read(block, 11) == b"new segment" and emu.read(old, 9) == b"old block"
    mapped = len(list(emu.uc.mem_regions()))
    emu.restore(before)
    emu.alloc(first_end - emu.heap_top - 0x100)
    assert emu.alloc(0x1000) == block and len(list(emu.uc.mem_regions())) == mapped


def test_a_block_too_big_for_the_heap_gets_the_lowest_free_range_that_holds_it():
    """A block bigger than the room left gets a reservation of its own at the lowest 64 KB boundary where it fits,
    as NtAllocateVirtualMemory gives one, wherever DLLs leave such a range: here only above two images that split
    the low address space, at an address that isn't on a 64 MB boundary."""
    from unicorn import UC_PROT_ALL

    from windowsharness.emu import Emulator

    emu = Emulator()
    emu.uc.mem_map(0x08000000, 0x10000, UC_PROT_ALL)  # a DLL at 128 MB
    image_end = 0x30A63000
    emu.uc.mem_map(0x30000000, image_end - 0x30000000, UC_PROT_ALL)  # one ending off a 64 MB boundary
    size = 0x10104800  # 257 MB: more than any range below 0x30000000 holds
    block = emu.alloc(size)
    assert block == (image_end + 0xFFFF) & ~0xFFFF
    emu.write(block + size - 4, b"last")
    assert emu.read(block + size - 4, 4) == b"last"


def test_a_growing_block_at_the_top_stays_where_it_is():
    """A Windows heap grows a block into the free space after it, and merges a freed block with the free space that
    follows (Wine's HeapReAlloc and HEAP_MakeInUseBlockFree). A buffer grown a little at a time, as MFC's CMemFile
    grows, so takes the heap it holds and not the sum of every size it had."""
    from windowsharness.emu import Emulator

    emu = Emulator()
    top = emu.heap_top
    block = emu.alloc(0x100)
    emu.write(block, b"kept")
    for size in range(0x200, 0x100000, 0x400):
        assert emu.resize(block, size) == block
    assert emu.read(block, 4) == b"kept" and emu.heap_top == block + 0xFFE00
    other = emu.alloc(0x10)  # now the block isn't last, so growing it moves it
    moved = emu.resize(block, 0x100000)
    assert moved > other and emu.read(moved, 4) == b"kept"
    emu.free(moved)  # the last block: the heap's top goes back to where it began
    assert emu.heap_top == moved
    emu.free(other)  # last now too
    assert emu.heap_top == other and emu.alloc(0x40) == other and other > top


def test_the_heap_grows_past_its_first_64_mb_and_snapshots_keep_it():
    """As a Windows heap grows while the process has address space, the emulated heap maps more after its first
    64 MB; a request past HEAP_LIMIT fails with nothing taken. A snapshot taken after growing restores the blocks."""
    from windowsharness import emu as emu_module
    from windowsharness.emu import Emulator

    emu = Emulator()  # its own: the shared one should keep only its first 64 MB mapped
    first_end = emu_module.HEAP_BASE + emu_module.HEAP_SIZE
    emu.alloc(first_end - emu.heap_top - 0x100)
    block = emu.alloc(0x1000)  # doesn't fit in the first 64 MB
    assert block >= first_end - 0x100 and emu.heap_end == first_end + emu_module.HEAP_SIZE
    emu.write(block + 0x800, b"kept")
    snap = emu.snapshot()
    assert all(len(data) <= emu_module.HEAP_SIZE for _, data in snap.regions)
    emu.write(block + 0x800, b"gone")
    emu.restore(snap)
    assert emu.read(block + 0x800, 4) == b"kept"
    top = emu.heap_top
    with pytest.raises(MemoryError):
        emu.alloc(emu_module.HEAP_LIMIT)
    assert emu.heap_top == top


def test_freed_heap_blocks_are_reused_as_a_windows_heap_reuses_them(emu):
    """A freed block is reused by a later request with the same room (its size rounded up to 16), the most recently
    freed first, and comes back zeroed; a request with other room takes new memory. Freeing NULL, an address inside
    a block or a block already freed does nothing. HeapFree, GlobalFree and LocalFree of a fixed block, a moveable
    block's memory, free, CoTaskMemFree and a block moved by HeapReAlloc all give their block back. A snapshot keeps
    which blocks are free."""
    from windowsharness import msvcrt, other, winapi

    a, b = emu.alloc(40), emu.alloc(40)
    emu.alloc(16)  # so neither is the heap's last block, which would go back to the space after it instead
    emu.write(a, b"old data")
    top = emu.heap_top
    assert emu.free(a) and emu.free(b)
    assert not emu.free(a) and not emu.free(0) and not emu.free(b + 4)
    snap = emu.snapshot()
    assert emu.alloc(33) == b and emu.alloc(48) == a and emu.read(a, 8) == bytes(8)
    assert emu.alloc(49) == top and emu.heap_top == top + 64
    emu.restore(snap)
    assert emu.heap_top == top and emu.alloc(40) == b

    def reused(free):
        block = emu.alloc(100)
        free(block)
        return emu.alloc(100) == block

    assert reused(lambda p: winapi.HeapFree(emu, 0, 0, p))
    assert reused(lambda p: winapi.GlobalFree(emu, p))
    assert reused(lambda p: winapi.HANDLERS["LocalFree"][0](emu, p))
    assert reused(lambda p: msvcrt.free(emu, p))
    assert reused(lambda p: other.CoTaskMemFree(emu, p))
    assert reused(lambda p: (emu.alloc(16), winapi.HeapReAlloc(emu, 0, 0, p, 200)))  # not last, so it moves
    handle = winapi.GlobalAlloc(emu, winapi.GMEM_MOVEABLE, 100)
    memory = winapi.GlobalLock(emu, handle)
    winapi.GlobalUnlock(emu, handle)
    winapi.GlobalFree(emu, handle)
    assert emu.alloc(100) == memory


def test_a_string_is_read_to_its_nul_however_long_it_is(emu):
    text = b"a long body " * 10000
    p = emu.alloc_bytes(text + b"\0after")
    assert emu.cstr(p) == text
    assert emu.handlers["lstrlenA"][0](emu, p) == len(text)


def test_lstrlen_is_0_for_a_string_that_runs_into_missing_memory(emu):
    """lstrlenA and lstrlenW catch the access violation and return 0 (ReactOS's kernel32); a string whose NUL comes
    just before missing memory still has its length."""
    from windowsharness import winapi
    from windowsharness.emu import HEAP_BASE

    end = emu.heap_end
    assert all(not (b <= end <= e) for b, e, _ in emu.uc.mem_regions())  # nothing mapped after the heap
    emu.write(end - 8, b"abcdefgh")
    assert winapi.lstrlenA(emu, end - 8) == 0 and winapi.lstrlenW(emu, end - 8) == 0
    emu.write(end - 4, b"xyz\0")
    assert winapi.lstrlenA(emu, end - 4) == 3
    emu.write(end - 4, "z\0".encode("utf-16-le"))
    assert winapi.lstrlenW(emu, end - 4) == 1
    assert winapi.lstrlenA(emu, 0) == 0 and HEAP_BASE < end


def test_a_region_mapped_after_a_larger_one_keeps_its_translated_code():
    """Unicorn 2.1.4 can give a region the RAM of a larger region mapped before it (unicorn-engine/unicorn#2523),
    after which dropping the larger region's code drops the smaller one's too. new_engine avoids that."""
    from unicorn import UC_HOOK_EDGE_GENERATED
    from unicorn.x86_const import UC_X86_REG_ESP

    from windowsharness.emu import new_engine

    stack, data, code = 0x10000000, 0x20000000, 0x30000000
    uc = new_engine()
    uc.mem_map(stack, 0x100000)
    uc.mem_map(data, 0x1000000)
    uc.mem_map(code, 0x1000)
    uc.mem_write(code, bytes.fromhex("90eb0d"))  # nop; jmp +0x10
    uc.mem_write(code + 0x10, bytes.fromhex("90eb0d"))  # nop; jmp +0x20
    uc.mem_write(code + 0x20, bytes.fromhex("f4"))  # hlt, where the run ends
    uc.reg_write(UC_X86_REG_ESP, stack + 0x80000)
    translated = []
    uc.hook_add(UC_HOOK_EDGE_GENERATED, lambda uc, cur, prev, data: translated.append(cur.pc))
    uc.emu_start(code, code + 0x20)
    uc.ctl_remove_cache(data, data + 4)
    del translated[:]
    uc.emu_start(code, code + 0x20)
    # The block before the end address is always translated again; the block at `code` should not be.
    assert code not in translated


def test_virtual_alloc_reserves_at_the_address_asked_for():
    """Outlook 2013's MSO.DLL asks for executable memory from 0x3F000000 up, and tries every free address in turn
    until it gets some. VirtualFree gives the range back."""
    from windowsharness import winapi
    from windowsharness.emu import Emulator

    emu = Emulator()
    alloc, reserve, commit = winapi.VirtualAlloc, winapi.MEM_RESERVE, winapi.MEM_COMMIT
    assert alloc(emu, 0x3F000000, 0x10000, reserve | commit, 0x40) == 0x3F000000
    assert emu.read(0x3F000000, 0x10000) == bytes(0x10000)
    emu.write(0x3F000000, b"\xb8\x07\x00\x00\x00\xc3")  # mov eax, 7; ret
    assert emu.call(0x3F000000) == 7
    emu.write(0x3F000001, b"\x08")
    assert winapi.HANDLERS["FlushInstructionCache"][0](emu, 0xFFFFFFFF, 0x3F000000, 6) == 1
    assert emu.call(0x3F000000) == 8
    out = emu.alloc(28)
    assert winapi.VirtualQuery(emu, 0x3F001000, out, 28) == 28
    assert struct.unpack("<7I", emu.read(out, 28)) == (0x3F001000, 0x3F000000, 0x40, 0xF000, commit, 0x40,
                                                       winapi.MEM_PRIVATE)
    # A reservation starts on a 64 KB boundary, and fails where something in its range is taken or no reservation is.
    assert alloc(emu, 0x3F028000, 0x1000, reserve, 4) == 0x3F028000
    assert winapi._region(emu, 0x3F028000)[:2] == [0x3F020000, 0x9000]
    for address, size, kind in ((0x3EFF0000, 0x20000, reserve), (HEAP_BASE, 0x1000, reserve), (0x7FFF0000, 0x1000, reserve),
                                (0x3F100000, 0x1000, commit)):
        assert alloc(emu, address, size, kind, 4) == 0
        assert emu.last_error == 487
    assert winapi.VirtualFree(emu, 0x3F000000, 0, winapi.MEM_RELEASE) == 1
    assert all(not b <= 0x3F000000 <= e for b, e, _ in emu.uc.mem_regions())
    assert alloc(emu, 0x3F000000, 0x10000, reserve | commit, 0x40) == 0x3F000000
    assert emu.read(0x3F000000, 6) == bytes(6)


def test_a_snapshot_keeps_the_reservations_it_had():
    from windowsharness import winapi
    from windowsharness.emu import Emulator

    emu = Emulator()
    both = winapi.MEM_RESERVE | winapi.MEM_COMMIT
    before = emu.snapshot()
    winapi.VirtualAlloc(emu, 0x3F000000, 0x10000, both, 4)
    emu.write(0x3F000000, b"kept")
    kept = emu.snapshot()
    winapi.VirtualFree(emu, 0x3F000000, 0, winapi.MEM_RELEASE)
    emu.restore(kept)
    assert emu.read(0x3F000000, 4) == b"kept"
    emu.restore(before)
    assert winapi.VirtualAlloc(emu, 0x3F000000, 0x10000, both, 4) == 0x3F000000
    assert emu.read(0x3F000000, 4) == bytes(4)


def test_wide_string_functions_take_each_wchar_t_as_it_is(emulator):
    """wcsncpy and wcsrchr take each wchar_t for a character, among them half of a surrogate pair, which data that isn't text can hold."""
    from windowsharness import msvcrt

    emu = emulator
    source, copy = emu.alloc(16), emu.alloc(16)
    emu.write(source, b"A\0\x00\xd8B\0\0\0")
    assert msvcrt.wcsncpy(emu, copy, source, 4) == copy and emu.read(copy, 8) == b"A\0\x00\xd8B\0\0\0"
    assert msvcrt.wcsrchr(emu, source, 0xD800) == source + 2
