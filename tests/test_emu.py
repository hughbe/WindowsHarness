import os
import struct

import pytest

from orgharness import opx, routines
from orgharness.emu import EmuError

from conftest import read, sample_files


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


@pytest.mark.parametrize("path", sample_files(), ids=os.path.basename)
def test_program_checksum_matches_spec(emu, path):
    body = read(path)[: -opx.FOOTER_SIZE]
    assert routines.checksum(emu, body) == opx.checksum(body)


def test_checksum_over_several_chunks(emu):
    body = bytes(range(256)) * 600  # longer than one 0xFFFE chunk
    assert routines.checksum(emu, body) == opx.checksum(body)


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
    from orgharness import emu as emu_module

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
    assert emu.stub_calls - before == 4_000_000 // emu_module_constant("INSTRUCTIONS_PER_STUB_CALL") + 1


def test_a_small_budget_is_still_counted_when_large_ones_are_not(emu):
    emu.uncounted_over = 1_000_000
    with pytest.raises(EmuError, match="stopped after 10000 instructions"):
        emu.call(emu.alloc_bytes(b"\xeb\xfe"), budget=10_000)


def emu_module_constant(name):
    from orgharness import emu as emu_module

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
    from orgharness import msvcrt

    block = emu.alloc(64)
    emu.write(block, b"abcd")
    assert msvcrt.realloc(emu, block, 16) == block and msvcrt._msize(emu, block) == 16
    grown = msvcrt.realloc(emu, block, 256)
    assert grown != block and emu.read(grown, 4) == b"abcd"
    assert msvcrt.realloc(emu, grown, 0) == 0


def test_discarded_block_reports_it(emu):
    handle = call_import(emu, "GlobalAlloc", 0x102, 16)
    call_import(emu, "GlobalReAlloc", handle, 0, 2)
    assert call_import(emu, "GlobalFlags", handle) & 0x4000
    assert call_import(emu, "GlobalLock", handle) == 0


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
    from orgharness.winapi import HANDLERS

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



def test_the_heap_grows_past_its_first_64_mb_and_snapshots_keep_it():
    """As a Windows heap grows while the process has address space, the emulated heap maps more after its first
    64 MB; a request past HEAP_LIMIT fails with nothing taken. A snapshot taken after growing restores the blocks."""
    from orgharness import emu as emu_module
    from orgharness.emu import Emulator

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


def test_lstrlen_is_0_for_a_string_that_runs_into_missing_memory(emu):
    """lstrlenA and lstrlenW catch the access violation and return 0 (ReactOS's kernel32); a string whose NUL comes
    just before missing memory still has its length."""
    from orgharness import winapi
    from orgharness.emu import HEAP_BASE

    end = emu.heap_end
    assert all(not (b <= end <= e) for b, e, _ in emu.uc.mem_regions())  # nothing mapped after the heap
    emu.write(end - 8, b"abcdefgh")
    assert winapi.lstrlenA(emu, end - 8) == 0 and winapi.lstrlenW(emu, end - 8) == 0
    emu.write(end - 4, b"xyz\0")
    assert winapi.lstrlenA(emu, end - 4) == 3
    emu.write(end - 4, "z\0".encode("utf-16-le"))
    assert winapi.lstrlenW(emu, end - 4) == 1
    assert winapi.lstrlenA(emu, 0) == 0 and HEAP_BASE < end
