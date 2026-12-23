"""Many pieces of work from one started emulator (forks.py), and the new engines it gets first."""
import os
import struct

import pytest

from windowsharness import checkpoint, forks, threads
from windowsharness import emu as emu_module
from test_emu import call_import

COUNTER = bytes.fromhex("8b442404 ff00 8b00 c3")  # mov eax, [esp+4]; inc dword [eax]; mov eax, [eax]; ret


@pytest.fixture
def emu():
    return emu_module.Emulator()


def test_each_piece_starts_from_the_parent_s_state(emu):
    code, cell = emu.alloc_bytes(COUNTER), emu.alloc_bytes(struct.pack("<I", 40))
    emu.call(code, cell)

    def work(item):
        return item, [emu.call(code, cell) for _ in range(item)], os.getpid()

    found = sorted(outcome for _, outcome in forks.each(range(1, 7), work, workers=2))
    assert [(item, values) for item, values, _ in found] == [(n, list(range(42, 42 + n))) for n in range(1, 7)]
    assert len({pid for _, _, pid in found} | {os.getpid()}) == 7
    assert emu.u32(cell) == 41


def test_a_piece_that_fails_or_ends_its_process_is_reported(emu):
    def work(item):
        if item == "raise":
            raise ValueError("no")
        if item == "exit":
            os._exit(3)
        return item

    found = dict(forks.each(["raise", "exit", "fine"], work))
    assert found["fine"] == "fine"
    assert isinstance(found["raise"], forks.ChildError) and str(found["raise"]) == "ValueError: no"
    assert isinstance(found["exit"], forks.ChildError)


def test_new_engines_carry_on_where_the_old_one_was(emu):
    code, cell = emu.alloc_bytes(COUNTER), emu.alloc_bytes(struct.pack("<I", 7))
    text = emu.alloc_bytes(b"hello\0")
    assert emu.call(code, cell) == 8 and call_import(emu, "lstrlenA", text) == 5
    old, regions, sp = emu.uc, list(emu.uc.mem_regions()), emu.reg("esp")
    teb = emu.call(emu.alloc_bytes(bytes.fromhex("64a118000000c3")))
    assert emu.renew_engines(forks.WORK_CODE_BUFFER)
    assert emu.uc is not old and emu.engine_set.engines == [emu.uc]
    assert list(emu.uc.mem_regions()) == regions and emu.reg("esp") == sp
    assert emu.call(code, cell) == 9 and call_import(emu, "lstrlenA", text) == 5
    assert emu.call(emu.alloc_bytes(bytes.fromhex("64a118000000c3"))) == teb
    assert emu.renew_engines() and emu.call(code, cell) == 10  # and again


def test_code_changed_after_new_engines_runs_as_changed(emu):
    code = emu.alloc_bytes(bytes.fromhex("b801000000c3"))  # mov eax, 1; ret
    assert emu.call(code) == 1
    emu.renew_engines()
    emu.write(code + 1, b"\x02")
    assert emu.call(code) == 2
    emu.write(code + 1, b"\x03")
    assert emu.call(code) == 3


def test_new_engines_still_report_a_bad_access(emu):
    emu.renew_engines()
    with pytest.raises(emu_module.EmuError) as error:
        emu.call(emu.alloc_bytes(bytes.fromhex("a100000000c3")))  # mov eax, [0]
    assert error.value.kind == "bad-memory"
    emu.map_memory(0x66000000, 0x1000)
    emu.write(0x66000000, b"\x09")
    assert emu.call(emu.alloc_bytes(bytes.fromhex("a100000066c3"))) == 9


def test_a_checkpoint_made_after_new_engines_is_restored(emu):
    code, cell = emu.alloc_bytes(COUNTER), emu.alloc_bytes(struct.pack("<I", 7))
    emu.renew_engines()
    saved = checkpoint.Checkpoint(emu)
    assert emu.call(code, cell) == 8 and not saved.unchanged()
    saved.restore()
    assert saved.unchanged() and emu.call(code, cell) == 8


def test_threads_run_on_new_engines(emu):
    """A second thread's worker goes with the engines, and the next one gets a worker of its own."""
    code, cell = emu.alloc_bytes(COUNTER), emu.alloc_bytes(struct.pack("<I", 0))
    for count in (1, 2):
        t = threads.create(emu, code, cell, 0)
        threads.run_all(emu)
        assert t.state == "done" and emu.u32(cell) == count
        assert emu.renew_engines() and len(emu.engine_set.engines) == 1 and not emu.engine_set.workers


def test_the_engines_stay_while_code_runs_or_a_hook_was_added(emu):
    from unicorn import UC_HOOK_CODE

    seen = []
    name = "lstrlenA"
    real, count = emu.handlers[name]
    emu.handlers[name] = (lambda e, *args: seen.append(e.renew_engines()) or real(e, *args), count)
    old = emu.uc
    assert call_import(emu, name, emu.alloc_bytes(b"abc\0")) == 3
    assert seen == [False] and emu.uc is old
    emu.handlers[name] = (real, count)
    emu.uc.hook_add(UC_HOOK_CODE, lambda *a: None, begin=1, end=2)
    assert not emu.renew_engines() and emu.uc is old


def test_views_mapped_again_and_again_in_one_run_change_nothing(emu, monkeypatch):
    """An engine that has deleted many hooks in a run is started again where the stub returns to
    (emu.DEAD_HOOKS): the program sees the same registers and results, however often that happens."""
    from windowsharness import winapi

    section = winapi.CreateFileMappingA(emu, 0xFFFFFFFF, 0, 4, 0, 0x20000, 0)
    slot = {name: emu.entry_stub("KERNEL32.dll", name) for name in ("MapViewOfFile", "UnmapViewOfFile")}
    call = lambda name: b"\xb8" + struct.pack("<I", slot[name]) + b"\xff\xd0"
    push = lambda value: b"\x68" + struct.pack("<I", value)
    body = (push(0) * 3 + push(2) + push(section) + call("MapViewOfFile") + b"\x89\xc7"  # mov edi, eax
            # inc dword [edi]; add ebx, [edi]; push edi; the call; add ebx, eax
            + b"\xff\x07\x03\x1f\x57" + call("UnmapViewOfFile") + b"\x01\xc3")
    loop = b"\x53\x56\x57\x31\xdb\xbe" + struct.pack("<I", 300) + body + b"\x4e"  # push ebx, esi, edi; xor ebx, ebx
    loop += b"\x0f\x85" + struct.pack("<i", -(len(body) + 1 + 6)) + b"\x89\xd8\x5f\x5e\x5b\xc3"
    emu.uncounted_over = 1_000_000
    found = {}
    for limit in (1 << 30, 100, 0):
        monkeypatch.setattr(emu_module, "DEAD_HOOKS", limit)
        view = winapi.MapViewOfFile(emu, section, 2, 0, 0, 0)
        emu.put_u32(view, 0)
        winapi.UnmapViewOfFile(emu, view)
        found[limit] = emu.call(emu.alloc_bytes(loop)), emu.uc.dead_hooks
    assert {value for value, _ in found.values()} == {sum(range(1, 301)) + 300}
    assert found[1 << 30][1] > 100 >= found[100][1]  # the engine was started again
