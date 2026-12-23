"""Checkpoints of a running setup (windowsharness.checkpoint) and resuming a run stopped idle (Emulator.resume)."""
import struct

import pytest

from windowsharness import checkpoint
from windowsharness.emu import Emulator, Files, HostFile


class Slotted:
    __slots__ = ("value",)

    def __init__(self, value):
        self.value = value


def test_a_checkpoint_puts_python_state_back_into_the_same_objects():
    """Dicts, lists, sets, bytearrays, closure cells and slots get their contents back, in the objects that held
    them; objects made since are dropped by whatever held them."""
    from windowsharness.checkpoint import Checkpoint

    inner = {"a": 1}
    counter = [0]
    slotted = Slotted(5)
    data = bytearray(b"abc")
    tags = {"x"}

    def bump():
        counter[0] += 1
        return counter[0]

    root = {"inner": inner, "list": [inner, 2], "bump": bump, "slotted": slotted, "data": data, "tags": tags}
    saved = Checkpoint(root)
    assert saved.unchanged()
    inner["a"], inner["b"] = 2, []
    root["list"].append("new")
    root["extra"] = object()
    bump()
    slotted.value = 6
    data[:] = b"xyzzy"
    tags.add("y")
    assert not saved.unchanged()
    saved.restore()
    assert saved.unchanged()
    assert root["inner"] is inner and inner == {"a": 1} and root["list"] == [inner, 2] and "extra" not in root
    assert counter == [0] and bump() == 1
    assert slotted.value == 5 and data == b"abc" and tags == {"x"}


def test_unchanged_can_ignore_an_attribute():
    from windowsharness.checkpoint import Checkpoint

    class Thing:
        pass

    thing = Thing()
    thing.kept = 1
    saved = Checkpoint(thing)
    thing.on_idle = lambda emu: False
    assert not saved.unchanged() and saved.unchanged(ignore=((thing, "on_idle"),))
    thing.kept = 2
    assert not saved.unchanged(ignore=((thing, "on_idle"),))


def test_a_checkpoint_puts_an_emulator_s_memory_and_hooks_back():
    """Memory written, memory mapped and hooks added since the checkpoint: restore() undoes each, and the
    registers come back too."""
    from unicorn import UC_HOOK_CODE
    from unicorn.x86_const import UC_X86_REG_EBX

    from windowsharness.checkpoint import Checkpoint
    from windowsharness.emu import Emulator

    emu = Emulator()
    block = emu.alloc_bytes(b"before")
    emu.uc.reg_write(UC_X86_REG_EBX, 0x1234)
    saved = Checkpoint(emu)
    assert saved.unchanged()
    emu.write(block, b"after!")
    emu.uc.mem_map(0x50000000, 0x1000)
    emu.uc.hook_add(UC_HOOK_CODE, lambda *a: None, None, 1, 0)
    emu.uc.reg_write(UC_X86_REG_EBX, 0)
    assert not saved.unchanged()
    saved.restore()
    assert saved.unchanged()
    assert bytes(emu.read(block, 6)) == b"before" and emu.uc.reg_read(UC_X86_REG_EBX) == 0x1234
    assert all(begin != 0x50000000 for begin, _, _ in emu.uc.mem_regions())


def test_reuse_makes_once_and_puts_back_as_made():
    from windowsharness import checkpoint

    made = []

    def make():
        made.append(1)
        return ({"mail": []},)

    (state,) = checkpoint.reuse(("test", "reuse"), make)
    state["mail"].append("hello")
    state["new"] = True
    (again,) = checkpoint.reuse(("test", "reuse"), make)
    assert made == [1] and again is state and state == {"mail": []}


def _get_message(emu):
    """Code that calls GetMessageA(msg, 0, 0, 0) and returns what it returns."""
    slot = next(addr for addr, (_, n) in emu.imports.items() if n == "GetMessageA")
    msg = emu.alloc(28)
    code = b"\x6a\x00" * 3 + b"\x68" + struct.pack("<I", msg)  # push 0 x3; push msg
    code += b"\xb8" + struct.pack("<I", slot) + b"\xff\xd0\xc3"  # mov eax, slot; call eax; ret
    return emu.alloc_bytes(code)


def test_a_run_stopped_idle_in_getmessage_resumes_where_it_stopped():
    """GetMessageA with nothing queued and no driver stops the run, idle, in the main thread's outermost call;
    resume() runs the stub again, which now takes the WM_QUIT posted meanwhile, and the call returns 0."""
    from windowsharness import user32
    from windowsharness.emu import Emulator, EmuError

    emu = Emulator()
    code = _get_message(emu)
    with pytest.raises(EmuError) as stopped:
        emu.call(code)
    assert stopped.value.kind == "idle" and emu.resumable_stop
    user32.PostQuitMessage(emu, 7)
    emu.resume()
    from unicorn.x86_const import UC_X86_REG_EAX

    assert emu.uc.reg_read(UC_X86_REG_EAX) == 0 and not emu.resumable_stop
    with pytest.raises(ValueError):
        emu.resume()  # the run has ended: nothing to resume


def test_a_file_mapping_s_views_stay_shared_after_restores():
    """Views of one section show the same host buffer (winapi.MapViewOfFileEx). A checkpoint made before the views
    unmaps them; one made with them maps each onto the buffer again, so a write through one still shows in the
    other, and the buffer's contents come back too."""
    from windowsharness import winapi
    from windowsharness.checkpoint import Checkpoint
    from windowsharness.emu import Emulator

    emu = Emulator()
    before = Checkpoint(emu)
    section = winapi.CreateFileMappingA(emu, 0xFFFFFFFF, 0, 4, 0, 0x10000, 0)  # PAGE_READWRITE, no file
    one = winapi.MapViewOfFile(emu, section, 2, 0, 0, 0)
    two = winapi.MapViewOfFile(emu, section, 2, 0, 0, 0)
    emu.write(one, b"shared")
    mapped = Checkpoint(emu)
    emu.write(one, b"later!")
    before.restore()
    assert all(not b <= one <= e and not b <= two <= e for b, e, _ in emu.uc.mem_regions())
    mapped.restore()
    assert bytes(emu.read(two, 6)) == b"shared"
    emu.write(two, b"again!")
    assert bytes(emu.read(one, 6)) == b"again!"


def _call_through_import(emu, name, *args):
    """Call `name` as a program does, through an import pointer (made on the first call), and return EAX."""
    if name not in emu.iat:
        slot = emu.import_slot("KERNEL32.dll", name)
        emu._write_slot(slot, emu.handlers[name][1])
        emu.iat[name] = [(emu.alloc_bytes(struct.pack("<I", slot)), slot)]
    code = b"".join(b"\x68" + struct.pack("<I", a) for a in reversed(args))  # push
    code += b"\xff\x15" + struct.pack("<I", emu.iat[name][0][0]) + b"\xc3"  # call [pointer]; ret
    return emu.call(emu.alloc_bytes(code))


def test_a_checkpoint_keeps_the_x86_routines_built_before_it():
    """An import answered by an x86 routine (Emulator.add_routine) has its routine built when it is first called, at
    the routines' top. A checkpoint puts back which routine is at which address and the top, so it keeps their code
    too: a run from an earlier checkpoint that builds another routine first writes that one's code at the same
    address."""
    from windowsharness.checkpoint import Checkpoint
    from windowsharness.emu import Emulator

    emu = Emulator()
    before = Checkpoint(emu)
    assert _call_through_import(emu, "MulDiv", 6, 7, 2) == 21
    after = Checkpoint(emu)
    before.restore()
    assert _call_through_import(emu, "TlsGetValue", 5) == 0
    after.restore()
    assert _call_through_import(emu, "MulDiv", 6, 7, 2) == 21


def test_state_a_hook_keeps_comes_back():
    """A hook's callback is held only by Unicorn; the emulator records it (hook_callbacks), so what its closure
    keeps is put back too."""
    from unicorn import UC_HOOK_CODE

    from windowsharness.checkpoint import Checkpoint
    from windowsharness.emu import Emulator

    emu = Emulator()
    seen = []
    emu.uc.hook_add(UC_HOOK_CODE, lambda uc, address, size, data: seen.append(address), None, 1, 0)
    saved = Checkpoint(emu)
    seen.append(0x1234)
    assert not saved.unchanged()
    saved.restore()
    assert seen == []


def test_reuse_keeps_the_last_two_setups():
    """Each setup holds its emulators, so only the two used last are kept: a third makes the oldest again."""
    from windowsharness import checkpoint

    made = []

    def maker(name):
        return lambda: (made.append(name) or {"name": name},)

    for name in ("a", "b", "a", "c", "a", "b"):
        checkpoint.reuse(("test", "keep", name), maker(name))
    assert made == ["a", "b", "c", "b"]


@pytest.mark.parametrize("how", ["checkpoint", "snapshot"])
def test_a_restore_zeroes_what_a_later_run_wrote_above_the_heap_top(how):
    """A checkpoint or snapshot keeps the heap only up to its top. What a later run wrote above that top is zeroed
    by a restore, as a fresh run has it: a program that reads past the end of the block it allocated last (a string
    its block doesn't end) sees the same zeros after a restore as at first."""
    from windowsharness.checkpoint import Checkpoint
    from windowsharness.emu import Emulator

    emu = Emulator()
    top = emu.heap_top
    saved = Checkpoint(emu) if how == "checkpoint" else emu.snapshot()
    for size in (0x2000, 0x10):
        emu.write(emu.alloc(size, zero=False), b"\xF5" * size)
    saved.restore() if how == "checkpoint" else emu.restore(saved)
    assert emu.heap_top == top and emu.read(top, 0x2010) == bytes(0x2010)


def test_a_checkpoint_puts_the_clock_back():
    from windowsharness import clock
    from windowsharness.checkpoint import Checkpoint
    from windowsharness.emu import Emulator

    emu = Emulator()
    clock.advance(emu, 1_500)
    saved, before = Checkpoint(emu), clock.now(emu)
    clock.advance(emu, 5_250)
    assert not saved.unchanged()
    saved.restore()
    assert clock.now(emu) == before and saved.unchanged()


def test_a_checkpoint_s_pages_come_back_whether_kept_or_not():
    """Pages of zeros and pages as in the program's image aren't kept (checkpoint._Region)."""
    emu = Emulator()
    block = emu.alloc(0x5000)
    page = (block + 0xFFF) & ~0xFFF
    emu.write(page, b"kept")
    code = emu.base + 0x1000
    was = {at: bytes(emu.read(at, 0x1000)) for at in (page, page + 0x1000, code, emu.base + 0x2000)}
    emu.write(emu.base + 0x2000, b"not as in the file")
    was[emu.base + 0x2000] = bytes(emu.read(emu.base + 0x2000, 0x1000))
    saved = checkpoint.Checkpoint(emu)
    region = next(r for begin, _, _, r in saved.memories[0].regions if begin == emu.base)
    assert region.pages[0x1000] is None and region.pages[0x2000] is not None
    for at in was:
        for change in (b"changed", bytes(0x1000)):
            emu.write(at + 0x10, change[:0x1000 - 0x10])
            assert saved.unchanged() == (bytes(emu.read(at, 0x1000)) == was[at])
            saved.restore()
            assert {a: bytes(emu.read(a, 0x1000)) for a in was} == was and saved.unchanged()


def test_a_region_cut_in_two_since_the_checkpoint_is_whole_again():
    emu = Emulator()
    emu.map_memory(0x66000000, 0x4000)
    emu.write(0x66003000, b"end")
    saved = checkpoint.Checkpoint(emu)
    emu.unmap_memory(0x66002000, 0x1000)
    emu.write(0x66003000, b"new")
    saved.restore()
    assert saved.unchanged() and bytes(emu.read(0x66002FFE, 5)) == b"\0\0end"


def test_a_file_read_from_the_host_comes_back_from_there(tmp_path):
    """Its bytes aren't kept in the checkpoint until the program changes them."""
    (tmp_path / "a.txt").write_bytes(b"as on the host")
    files = Files({"C:\\A.TXT": HostFile(str(tmp_path / "a.txt")), "C:\\B.TXT": HostFile(str(tmp_path / "a.txt"))})
    files["C:\\A.TXT"], files["C:\\B.TXT"][:2]
    files["C:\\B.TXT"][:2] = b"AS"
    one, two = files["C:\\A.TXT"], files["C:\\B.TXT"]
    saved = checkpoint.Checkpoint(files)
    assert sorted(kind for kind, *_ in saved.contents) == ["bytearray", "dict", "host copy"]
    assert saved.unchanged()
    one[3:5], two[3:5] = b"IN", b"IN"
    assert not saved.unchanged()
    saved.restore()
    assert saved.unchanged() and (one, two) == (b"as on the host", b"AS on the host")
    del files["C:\\A.TXT"]
    saved.restore()
    assert files["C:\\A.TXT"] is one
    unread = Files({"C:\\A.TXT": HostFile(str(tmp_path / "a.txt"))})
    saved = checkpoint.Checkpoint(unread)
    assert type(unread.unread()["C:\\A.TXT"]) is HostFile and saved.unchanged()  # not read for the checkpoint
    unread["C:\\A.TXT"]
    assert saved.unchanged()
    unread["C:\\A.TXT"][0] = 0
    assert not saved.unchanged()
    saved.restore()
    assert unread["C:\\A.TXT"] == b"as on the host"
    import copy

    again = checkpoint.Checkpoint(copy.deepcopy(one))  # which doesn't say where it is on the host
    assert again.unchanged()
