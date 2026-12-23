"""The shortcuts that make runs quick change nothing a program can see: calls answered in 64-bit machine code (leaf64),
stores that skip Unicorn's search for translated code (pages), the block hook taken off uncounted runs, files and
resources read only when they are asked for, and children forked from an emulator that has started."""

import gc
import os
import random
import struct
import weakref

import pefile
import pytest

from test_win64 import DATA, image
from windowsharness import clock, forks, leaf64, native, pages, winapi
from windowsharness import emu as emu_module
from windowsharness.emu import HEAP_BASE, HEAP_SIZE, PAGE, TEB_BASE, Emulator, EmuError, Files, HostFile, host_file
from windowsharness.threads import MAIN_THREAD_ID

ROUTINES = ("GetCurrentThreadId", "GetCurrentProcessId", "GetLastError", "SetLastError", "IsDBCSLeadByte",
            "IsDBCSLeadByteEx", "CharNextA", "TlsGetValue", "FlsGetValue", "TlsSetValue", "FlsSetValue",
            "EnterCriticalSection", "LeaveCriticalSection", "InitOnceBeginInitialize", "GetProcessHeap", "IsBadReadPtr",
            "IsBadWritePtr", "IsBadHugeReadPtr", "IsBadHugeWritePtr", *leaf64.CLOCK_ROUTINES)


def small(functions=("GetLastError",)) -> Emulator:
    return Emulator(data=image(0x140000000, functions=functions, dll=False))


def pointer(emu, functions, name: str) -> int:
    return emu.base + DATA + 0x100 + 8 * functions.index(name)


class Probe:
    """Calls an import with four arguments and given flags, and reads back every register the call may use."""

    SAVES = ("48890425", "48890c25", "48891425", "4c890425", "4c890c25", "4c891425", "4c891c25")  # rax rcx rdx r8-r11

    def __init__(self, emu, functions):
        self.emu, self.functions, self.out, self.code = emu, functions, emu.alloc(0x60), {}
        for name in functions:
            at = lambda k: struct.pack("<I", self.out + 8 * k).hex()
            text = "4883ec28" + "ff3425" + at(8) + "9d"  # sub rsp, 28h; push [flags]; popfq
            text += "49ba" + "1122334455667788" + "49bb" + "99aabbccddeeff00"  # mov r10, ...; mov r11, ...
            text += "ff1425" + struct.pack("<I", pointer(emu, functions, name)).hex()  # call [import]
            text += "".join(save + at(k) for k, save in enumerate(self.SAVES))
            text += "9c58" + "48890425" + at(7) + "4883c428c3"  # pushfq; pop rax; mov [out+38h], rax; add rsp, 28h; ret
            self.code[name] = emu.alloc_bytes(bytes.fromhex(text))

    def __call__(self, name, args, flags):
        self.emu.write(self.out + 0x40, struct.pack("<Q", flags))
        self.emu.call(self.code[name], *args, *[0x5A5A] * (4 - len(args)))
        return self.emu.read(self.out, 0x40)


def compare(functions, arguments, prepare=lambda emu: None, rounds=400):
    """The same random calls with the routines and without: the same registers, flags, TEB, memory and clock."""
    runs = []
    for fast in (True, False):
        emu = small(functions)
        emu.fast_routines, emu.log_apis = fast, True
        probe, area = Probe(emu, functions), emu.alloc(0x200)
        prepare(emu, area)
        clock.set_now(emu, 0xFFFFFFF0 * 1000 + 250)  # about to pass 2^32 ms
        rng, seen = random.Random(5), []
        for _ in range(rounds):
            name = rng.choice(functions)
            args = arguments(rng, name, area)
            flags = 0x202 | rng.choice([0, 0x8D5]) & rng.randrange(1 << 12)  # CF PF AF ZF SF OF, in any mixture
            seen.append((name, args, probe(name, args, flags), emu.read(TEB_BASE, 2 * PAGE), emu.read(area, 0x200),
                         clock.now(emu)))
        runs.append((seen, len(emu.api_log)))
    for quick, slow in zip(runs[0][0], runs[1][0]):
        assert quick == slow, quick[:2]
    return runs[0][1], runs[1][1]


def test_the_64_bit_routines_answer_as_the_handlers_do():
    edge = [0, 1, 0x7FFFFFFF, 0x80000000, 0xFFFFFFFF, 1 << 32, 0x1122334455667788, (1 << 64) - 1]

    def prepare(emu, area):
        emu.write(area, b"ab\0\0\0\0\0\0" + bytes(range(1, 0x79)))
        # Three critical sections: one free, two held by the caller, twice and once
        for k, (locks, count, owner) in enumerate(((-1, 0, 0), (1, 2, MAIN_THREAD_ID), (0, 1, MAIN_THREAD_ID))):
            emu.write(area + 0x80 + 40 * k, struct.pack("<QiIQQQ", 0, locks, count, owner, 0, 0))
        emu.write(area + 0x100, struct.pack("<2Q", 0x12345672, 2))  # two set-ups done, with a context and with none

    def arguments(rng, name, area):
        if name in ("TlsGetValue", "FlsGetValue", "TlsSetValue", "FlsSetValue"):
            return rng.choice([0, 1, 5, 63]), rng.choice(edge + [rng.randrange(1 << 64)])
        if name.endswith("CriticalSection"):
            return (area + 0x80 + 40 * rng.randrange(3),)
        if name == "InitOnceBeginInitialize":
            return area + 0x100 + 8 * rng.randrange(2), rng.choice([0, 1, 2]), area + 0x120, rng.choice([0, area + 0x128])
        if name.startswith("IsBad"):
            return (rng.choice([0, area, HEAP_BASE + HEAP_SIZE - 8, 0x7FF00000]),
                    rng.choice([0, 1, 8, 9, 0x10000, 0xFFFFFFFF, 1 << 32, (1 << 32) + 8]))
        if name == "CharNextA":
            return (area + rng.randrange(4),)
        if name in leaf64.CLOCK_ROUTINES:
            return (area + 0x180 + 8 * rng.randrange(4),)
        return rng.choice(edge), rng.choice(edge)

    quick, slow = compare(ROUTINES, arguments, prepare, 1500)
    assert quick < slow / 5  # nearly every call was answered without Python


def test_the_routines_of_constant_calls_answer_as_the_handlers_do():
    emu = small()
    names = [name for name, (handler, _, _) in winapi.CONSTS.items()
             # an ordinal isn't imported by name, and a function programs patch keeps its stub
             if emu.handlers[name][0] is handler and "#" not in name and name not in emu_module.HOOKED_BY_PROGRAMS]
    signed = [name for name in names if name in emu.signed_results]
    names = tuple(random.Random(3).sample([n for n in names if len(n) < 26 and n not in signed], 40) + signed[:20])
    for functions in (names[:30], names[30:]):
        quick, _ = compare(functions, lambda rng, name, area: (rng.randrange(1 << 64),), lambda *_: None, 200)
        assert quick == 0


def test_a_routine_leaves_a_pointer_it_can_t_use_to_the_handler():
    functions = ("QueryPerformanceCounter", "EnterCriticalSection")
    emu = small(functions)
    seen = []
    for name in functions:
        assert name in emu.fast_routes
    emu.handlers["QueryPerformanceCounter"] = (lambda emu, *a: seen.append(a) or 5, 1)
    assert Probe(emu, functions)("QueryPerformanceCounter", (1 << 32,), 0x202)[:8] == struct.pack("<Q", 5)
    assert len(seen) == 1  # a replaced handler is called, whatever its routine would have done


def test_a_function_a_program_looks_up_is_answered_by_its_routine():
    functions = ("GetProcAddress", "LoadLibraryA", "GetLastError")
    emu = small(functions)
    emu.log_apis = True
    call = lambda name, *args: emu.handlers[name][0](emu, *args)
    text = lambda value: emu.alloc_bytes(value + b"\0")
    before = emu.snapshot()
    kernel = call("LoadLibraryA", text(b"KERNEL32.dll"))
    find = lambda name: call("GetProcAddress", kernel, text(name))
    set_error, next_char = find(b"SetLastError"), call("GetProcAddress", call("LoadLibraryA", text(b"USER32.dll")),
                                                       text(b"CharNextA"))
    assert find(b"SetLastError") == set_error
    word = text(b"ab")

    def check(logged):
        emu.api_log = []
        emu.call(set_error, 77)
        assert emu.last_error == 77 and emu.call(next_char, word) == word + 1
        assert [entry.name for entry in emu.api_log] == logged

    check([])
    emu.fast_routines = False
    check(["SetLastError", "CharNextA"])
    emu.fast_routines = True
    check([])
    emu.restore(before)  # taken before either was looked up
    word = text(b"ab")
    check([])
    seen = []
    emu.call_observers.append(lambda name, *_: seen.append(name))
    emu.call(set_error, 5)
    assert seen == ["SetLastError"]


def test_a_stream_over_a_block_reads_and_writes_as_it_would_whole():
    """Short writes and reads anywhere in a stream, past its end too, against a model of its bytes; and the block's
    lock count is left alone."""
    from windowsharness import ole32

    emu = small()
    call = lambda name, *args: emu.handlers[name][0](emu, *args)
    block = call("GlobalAlloc", 2, 0)
    stream, model, at = ole32.HGlobalStream(emu, block, True), bytearray(), 0
    buffer, count, rng = emu.alloc(256), emu.alloc(8), random.Random(2)
    for _ in range(600):
        action = rng.choice(["Write", "Write", "Read", "Seek", "SetSize"] if rng.random() < 0.5 else ["Write", "Read"])
        size = rng.choice([0, 1, 4, 16, rng.randrange(200)])
        if action == "Write":
            data = rng.randbytes(size)
            emu.write(buffer, data)
            assert stream.Write(emu, buffer, size, count) == 0 and emu.u32(count) == size
            model.extend(bytes(max(0, at + size - len(model))))
            model[at:at + size] = data
            at += size
        elif action == "Read":
            assert stream.Read(emu, buffer, size, count) == 0
            expected = bytes(model[at:at + size])
            assert emu.u32(count) == len(expected) and bytes(emu.read(buffer, len(expected))) == expected
            at += len(expected)
        elif action == "Seek":
            at = rng.randrange(len(model) + 40)
            assert stream.Seek(emu, at, 0, 0, 0) == 0
        else:
            size = rng.randrange(len(model) + 40)
            assert stream.SetSize(emu, size, 0) == 0
            model = model[:size] + bytes(max(0, size - len(model)))
        assert stream.size == len(model) and bytes(stream._get()) == bytes(model)
    assert call("GlobalFlags", block) & 0xFF == 0


def test_a_64_bit_tls_value_is_kept_whole():
    for fast in (True, False):
        emu = small(("TlsSetValue", "TlsGetValue"))
        emu.fast_routines = fast
        probe = Probe(emu, ("TlsSetValue", "TlsGetValue"))
        probe("TlsSetValue", (3, 0x1122334455667788), 0x202)
        assert probe("TlsGetValue", (3,), 0x202)[:8] == struct.pack("<Q", 0x1122334455667788)


# ----- stores (pages.py) -------------------------------------------------------------------------------------------

STORE = "8811c3"  # mov [rcx], dl; ret


@pytest.fixture(params=[True, False], ids=["compiler", "no compiler"])
def emu(request, monkeypatch):
    if not request.param:
        monkeypatch.setattr(pages.native, "function", lambda *_: None)
    return small()


def room(emu, text: str, pages_of: int = 2) -> int:
    """The code at the start of a page of its own."""
    at = (emu.alloc(PAGE * (pages_of + 1)) + PAGE - 1) & ~(PAGE - 1)
    emu.write(at, bytes.fromhex(text))
    return at


def test_code_a_program_changes_runs_as_changed(emu):
    store = room(emu, STORE)
    answer = room(emu, "b801000000c3")  # mov eax, 1; ret
    for value in (1, 2, 3):
        emu.call(store, answer + 1, value)
        assert emu.call(answer) == value


def test_code_a_program_writes_to_a_page_it_only_stored_to_before_runs(emu):
    store, page = room(emu, STORE), room(emu, "")
    for value in (7, 8):
        for k, byte in enumerate(bytes.fromhex(f"b8{value:02x}000000c3")):
            emu.call(store, page + k, byte)
        assert emu.call(page) == value


def test_code_that_changes_the_page_it_runs_in(emu):
    # mov byte [rip+3], dl; mov al, 0; movzx eax, al; ret: it stores the operand of the instruction that follows
    code = room(emu, "881501000000 b000 0fb6c0 c3".replace(" ", ""))
    assert [emu.call(code, 0, value) for value in (5, 6, 5)] == [5, 6, 5]


def test_a_change_the_host_makes_to_code_is_run(emu):
    answer = room(emu, "b801000000c3")
    assert emu.call(answer) == 1
    emu.write(answer + 1, b"\x09")
    assert emu.call(answer) == 9


def test_a_page_made_read_only_or_unmapped_after_a_store_can_t_be_stored_to(emu):
    from unicorn import UC_PROT_EXEC, UC_PROT_READ

    store = room(emu, STORE)
    base = 0x30000000
    emu.map_memory(base, 2 * PAGE)
    for page in (base, base + PAGE):
        emu.call(store, page, 1)
    emu.protect_memory(base, PAGE, UC_PROT_READ | UC_PROT_EXEC)
    emu.unmap_memory(base + PAGE, PAGE)
    for page in (base, base + PAGE):
        with pytest.raises(EmuError, match="bad-memory|0xC0000005|30000000|30001000"):
            emu.call(store, page, 2)
    assert emu.read(base, 1) == b"\x01"


def test_a_write_watch_sees_a_page_that_was_stored_to_before_it(emu):
    store, page = room(emu, STORE), room(emu, "")
    emu.call(store, page, 1)
    seen = []
    stop = emu.watch_writes(page, page + 16, lambda pc, address, data, stub: seen.append((address, data)))
    emu.call(store, page + 4, 2)
    stop()
    emu.call(store, page + 5, 3)
    assert seen == [(page + 4, b"\x02")]


# ----- the block hook ----------------------------------------------------------------------------------------------


def test_the_block_hook_is_off_only_while_runs_are_uncounted():
    emu = small()
    emu.uncounted_over = 1_000_000
    answer, loop = room(emu, "b801000000c3"), room(emu, "ebfe")  # mov eax, 1; ret, and jmp $
    assert emu.call(answer, budget=5_000_000) == 1 and not emu.engine_set.counting
    with pytest.raises(EmuError) as stopped:
        emu.call(loop, budget=1000)
    assert stopped.value.kind == "budget" and emu.engine_set.counting
    assert emu.call(answer, budget=5_000_000) == 1


def test_a_library_is_compiled_once(tmp_path, monkeypatch):
    source = "int three(void) { return 3; }"
    first = native.library_path("three", source)
    assert first == native.library_path("three", source) != native.library_path("three", source + " ")


# ----- memory and files --------------------------------------------------------------------------------------------


def test_a_view_s_memory_is_freed_when_it_is_unmapped():
    emu = small()
    call = lambda name, *args: emu.handlers[name][0](emu, *args)
    section = call("CreateFileMappingA", 0xFFFFFFFF, 0, 4, 0, 0x100000, 0)
    view = call("MapViewOfFile", section, 2, 0, 0, 0)
    kept = weakref.ref(emu.engine_set.host[view][3])
    emu.write(view, b"abc")
    assert call("UnmapViewOfFile", view) and call("CloseHandle", section)
    gc.collect()
    assert kept() is None


def test_a_file_on_the_host_is_read_when_it_is_first_asked_for(tmp_path):
    path = tmp_path / "A.DLL"
    path.write_bytes(b"contents")
    files = Files({"C:\\A.DLL": HostFile(str(path))})
    assert files.size("C:\\A.DLL") == 8 and isinstance(dict.__getitem__(files, "C:\\A.DLL"), HostFile)
    assert bytes(files.contents("C:\\A.DLL")) == b"contents"
    files["C:\\A.DLL"][:3] = b"CON"  # the emulated file changes, and the host's doesn't
    assert bytes(files["C:\\A.DLL"]) == b"CONtents" and path.read_bytes() == b"contents"


def test_a_file_replaced_on_the_host_is_another_file(tmp_path):
    path = tmp_path / "A.DLL"
    path.write_bytes(b"one")
    first = host_file(str(path)).identity
    assert host_file(str(path)).identity == first
    os.replace(_written(tmp_path / "B.DLL", b"two"), path)
    assert host_file(str(path)).identity != first


def _written(path, data):
    path.write_bytes(data)
    return path


def resources() -> bytes:
    """A 64-bit image whose resources are two of type 6 (one with two languages), and one of type 16."""
    data = bytearray(image())
    leaves = {(6, 1): (0, 0x409), (6, 7): (0x409,), (16, 1): (0,)}
    tree, table = bytearray(0x200), {}
    for kind, name in leaves:
        table.setdefault(kind, []).append(name)
    top = 16 + 8 * len(table)

    def put(at, entries):
        struct.pack_into("<IIHHHH", tree, at, 0, 0, 0, 0, 0, len(entries))
        for k, entry in enumerate(entries):
            struct.pack_into("<II", tree, at + 16 + 8 * k, *entry)

    roots = []
    for kind, names in table.items():
        roots.append((kind, top | 1 << 31))
        at, top = top, top + 16 + 8 * len(names)
        below = []
        for name in names:
            below.append((name, top | 1 << 31))
            here, top = top, top + 16 + 8 * len(leaves[kind, name])
            languages = []
            for language in leaves[kind, name]:
                languages.append((language, top))
                struct.pack_into("<4I", tree, top, 0x2000 + kind + language, 4 * name, 0, 0)
                top += 16
            put(here, languages)
        put(at, below)
    put(0, roots)
    at = 0x200 + 0x1000 + 0x400  # in the data section, past what the import table needs
    data[at:at + len(tree)] = tree
    struct.pack_into("<II", data, 0x58 + 112 + 2 * 8, DATA + 0x400, len(tree))
    struct.pack_into("<II", data, 0x58 + 112 + 1 * 8, 0, 0)
    return bytes(data)


def _flat(entries):
    return [(e.id, [(l.id, l.data.struct.OffsetToData, l.data.struct.Size) for l in e.directory.entries])
            for e in entries]


def test_one_type_of_resource_is_read_as_the_whole_tree_has_it():
    data = resources()
    pe = emu_module._parse_pe(data)
    assert "DIRECTORY_ENTRY_RESOURCE" not in pe.__dict__
    quick = {kind: _flat(emu_module.resource_type(pe, kind)) for kind in (6, 16, 3)}
    assert "DIRECTORY_ENTRY_RESOURCE" not in pe.__dict__ and quick[3] == []
    whole = {k.id: _flat(k.directory.entries) for k in pe.DIRECTORY_ENTRY_RESOURCE.entries}  # parsed now
    assert whole == {kind: quick[kind] for kind in (6, 16)} and [n for n, _ in quick[6]] == [1, 7]
    assert {kind: _flat(emu_module.resource_type(pe, kind)) for kind in (6, 16)} == whole
    assert not hasattr(emu_module._parse_pe(image()), "DIRECTORY_ENTRY_RESOURCE")


def test_a_forked_child_goes_on_from_the_started_emulator_and_changes_nothing_in_it():
    emu = small()
    store, page = room(emu, STORE), room(emu, "")
    emu.call(store, page, 1)
    before = emu.read(page, 16)
    pid = os.fork()
    if not pid:
        try:
            emu.call(store, page + 1, 2)
            code = room(emu, "b804000000c3")
            os._exit(0 if emu.read(page, 2) == b"\x01\x02" and emu.call(code) == 4 else 1)
        except BaseException:
            os._exit(2)
    assert os.waitpid(pid, 0)[1] == 0
    assert emu.read(page, 16) == before


def test_each_piece_of_work_has_a_child_of_its_own():
    emu = small()
    add, count = room(emu, "8b0101d0890189c0c3"), room(emu, "")  # [rcx] += edx, and the sum in eax

    def work(n):
        if n == 3:
            raise ValueError("three")
        if n == 4:
            os._exit(7)
        return emu.call(add, count, n)

    for workers in (1, 3):
        found = dict(forks.each(range(1, 8), work, workers))
        assert {n: value for n, value in found.items() if n not in (3, 4)} == {n: n for n in (1, 2, 5, 6, 7)}
        assert isinstance(found[3], forks.ChildError) and str(found[3]) == "ValueError: three"
        assert isinstance(found[4], forks.ChildError)
    assert emu.u32(count) == 0


def test_work_that_is_not_ready_for_more_children_goes_on_one_at_a_time():
    assert sorted(forks.each([1, 2, 3], lambda n: n * n, 4, ready=lambda: False)) == [(1, 1), (2, 4), (3, 9)]
    other = os.fork()
    if not other:
        os._exit(5)
    assert list(forks.each([1], lambda n: n, 2)) == [(1, 1)] and list(forks.each([], lambda n: n)) == []
    assert os.waitpid(other, 0)[1] == 5 << 8  # a child of the caller's own is left for the caller
    pieces = forks.each(range(50), lambda n: n, 2)
    next(pieces)
    pieces.close()
    with pytest.raises(ChildProcessError):
        os.waitpid(-1, os.WNOHANG)  # none left behind


def _imports(pe):
    return [(dll.dll, [(i.name, i.ordinal, i.address) for i in dll.imports])
            for dll in getattr(pe, "DIRECTORY_ENTRY_IMPORT", [])]


def test_the_import_reader_gives_what_pefile_gives(tmp_path):
    data = image(functions=("GetLastError", "TlsGetValue", "Sleep"))
    whole = pefile.PE(data=bytes(data), fast_load=True)
    whole.parse_data_directories([pefile.DIRECTORY_ENTRY["IMAGE_DIRECTORY_ENTRY_IMPORT"]])
    pe = emu_module._parse_pe(bytes(data))
    assert emu_module._read_imports(pe) is not None and _imports(pe) == _imports(whole) != []
    path = _written(tmp_path / "A.DLL", bytes(data))
    assert emu_module.imported_dlls(str(path)) == [dll.dll.decode() for dll in whole.DIRECTORY_ENTRY_IMPORT]


def test_imports_a_linker_would_not_write_are_left_to_pefile():
    data = bytearray(image(functions=("GetLastError", "Sleep")))
    at = data.index(b"GetLastError")
    data[at + 3] = 0xE9
    pe = emu_module._parse_pe(bytes(data))
    assert emu_module._read_imports(pe) is None


def test_the_compiled_relocation_moves_an_image_as_the_python_loop_does():
    rng = random.Random(4)
    for _ in range(20):
        size, delta = 0x9000, rng.randrange(-1 << 40, 1 << 40) & ~0xFFFF
        table = b""
        for page in (0x1000, 0x2000, 0x3000):
            entries = [rng.choice((0, 3, 10)) << 12 | rng.randrange(0xFF8) for _ in range(2 * rng.randrange(1, 40))]
            table += struct.pack(f"<II{len(entries)}H", page, 8 + 2 * len(entries), *entries)
        quick = bytearray(rng.randbytes(size) if hasattr(rng, "randbytes") else os.urandom(size))
        quick[0x8000:0x8000 + len(table)] = table
        slow = bytearray(quick)
        emu_module._relocate(quick, 0x8000, 0x8000 + len(table), delta)
        emu_module._relocate_in_python(slow, 0x8000, 0x8000 + len(table), delta)
        assert quick == slow
    for entry, error in ((5 << 12, NotImplementedError), (10 << 12 | 0xFFF, struct.error)):
        block = bytearray(struct.pack("<IIHH", 0x8000, 12, entry, 0) + bytes(0x100))
        for relocate in (emu_module._relocate, emu_module._relocate_in_python):
            with pytest.raises(error):
                relocate(bytearray(block), 0, 12, 0x1000)


def test_an_engine_that_fills_its_code_buffer_goes_on_with_an_empty_one(monkeypatch):
    # 6,000 pieces of code, each `add eax, n; jmp next`: several times what 1 MB holds once translated
    pieces = b"".join(b"\x05" + struct.pack("<I", n) + b"\xeb\x00" for n in range(6000)) + b"\xc3"
    code = b"\x31\xc0" + pieces
    results = []
    for size in (None, 1 << 20):
        monkeypatch.setattr(emu_module, "CODE_BUFFER", size)
        emu = small()
        at = emu.alloc_bytes(code)
        results.append([emu.call(at) for _ in range(3)])
    assert results == [[sum(range(6000))] * 3] * 2
