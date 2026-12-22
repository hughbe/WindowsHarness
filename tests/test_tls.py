"""Static thread-local storage (tls.py): a module's __declspec(thread) data, which its TLS directory describes, gets
an index and a copy in each thread, reached through fs:[0x2C], and its TLS callbacks run before its entry point, as
Wine's loader does it (loader.c: alloc_tls_slot, alloc_thread_tls, call_tls_callbacks)."""

import struct

from windowsharness import threads, tls
from windowsharness.arch import X86
from windowsharness.emu import TEB_BASE, Emulator

BASE = 0x60000000
TEMPLATE = b"TLSDATA!"
ZERO_FILL = 8
INDEX, REASON, CALLS, SEEN = BASE + 0x1050, BASE + 0x1070, BASE + 0x1074, BASE + 0x1078


def _dll(base: int = BASE, callbacks: bool = True) -> bytes:
    """A DLL with no imports and no entry point whose one section holds its TLS directory (at 0x1000), the
    template (0x1040), the index (0x1050, -1 until the loader writes it) and the callback list (0x1060). The
    callback (0x1080) records its reason, counts its calls and reads the first four bytes of the running thread's
    block through fs:[0x2C]."""
    optional = bytearray(224)
    struct.pack_into("<H", optional, 0, 0x10B)
    struct.pack_into("<IIIHHHHHH", optional, 28, base, 0x1000, 0x200, 4, 0, 0, 0, 4, 0)
    struct.pack_into("<IIIH", optional, 56, 0x2000, 0x200, 0, 2)
    struct.pack_into("<I", optional, 92, 16)
    struct.pack_into("<II", optional, 96 + 9 * 8, 0x1000, 24)  # IMAGE_DIRECTORY_ENTRY_TLS
    section = b".data\0\0\0" + struct.pack("<IIIIIIHHI", 0x200, 0x1000, 0x200, 0x200, 0, 0, 0, 0, 0xE0000060)
    headers = bytearray(0x200)
    headers[:2] = b"MZ"
    struct.pack_into("<I", headers, 0x3C, 0x40)
    # IMAGE_FILE_DLL | IMAGE_FILE_32BIT_MACHINE | IMAGE_FILE_EXECUTABLE_IMAGE | IMAGE_FILE_RELOCS_STRIPPED
    pe = b"PE\0\0" + struct.pack("<HHIIIHH", 0x14C, 1, 0, 0, 0, 224, 0x2103) + bytes(optional) + section
    headers[0x40:0x40 + len(pe)] = pe
    data = bytearray(0x200)
    struct.pack_into("<6I", data, 0, base + 0x1040, base + 0x1048, base + 0x1050,
                     base + 0x1060 if callbacks else 0, ZERO_FILL, 0)
    data[0x40:0x48] = TEMPLATE
    struct.pack_into("<I", data, 0x50, 0xFFFFFFFF)
    struct.pack_into("<II", data, 0x60, base + 0x1080, 0)
    code = (b"\x8B\x44\x24\x08"  # mov eax, [esp+8]: the reason
            + b"\xA3" + struct.pack("<I", base + 0x1070)  # mov [reason], eax
            + b"\xFF\x05" + struct.pack("<I", base + 0x1074)  # inc dword [calls]
            + b"\x64\xA1\x2C\x00\x00\x00"  # mov eax, fs:[0x2C]
            + b"\x8B\x0D" + struct.pack("<I", base + 0x1050)  # mov ecx, [index]
            + b"\x8B\x04\x88"  # mov eax, [eax+ecx*4]
            + b"\x8B\x00"  # mov eax, [eax]
            + b"\xA3" + struct.pack("<I", base + 0x1078)  # mov [seen], eax
            + b"\xC2\x0C\x00")  # ret 12
    data[0x80:0x80 + len(code)] = code
    return bytes(headers) + bytes(data)


def _load(emu: Emulator, tmp_path, name: str, base: int = BASE, callbacks: bool = True) -> int:
    path = tmp_path / name
    path.write_bytes(_dll(base, callbacks))
    return emu.load_module(str(path), (name.upper().rsplit(".", 1)[0],))


def _array(teb: bytes) -> int:
    return struct.unpack_from("<I", teb, X86.tls_pointer)[0]


def test_a_module_s_thread_data_gets_an_index_and_a_copy_for_each_thread(tmp_path):
    """Loading the DLL writes index 0 to its AddressOfIndex and gives the running thread a block holding the
    template and the zero fill. Its TLS callback runs with DLL_PROCESS_ATTACH, though the DLL has no entry point,
    and reads its data through fs:[0x2C]. A thread started later gets its own copy of the template, not the first
    thread's block."""
    emu = Emulator()
    assert emu.u32(TEB_BASE + X86.tls_pointer) == 0
    base = _load(emu, tmp_path, "first.dll")
    assert emu.u32(INDEX) == 0
    block = tls.blocks(emu)[0]
    assert emu.read(block, len(TEMPLATE) + ZERO_FILL) == TEMPLATE + bytes(ZERO_FILL)

    emu.write(block, b"MAIN")  # the first thread's own copy changes; the template doesn't
    assert emu.dll_main(1, base) == 1
    assert (emu.u32(REASON), emu.u32(CALLS)) == (1, 1)
    assert emu.read(SEEN, 4) == b"MAIN"

    t = threads.create(emu, base + 0x1080, 0, 0, 0)
    other = emu.u32(_array(t.teb))
    assert other not in (0, block)
    assert emu.read(other, len(TEMPLATE) + ZERO_FILL) == TEMPLATE + bytes(ZERO_FILL)


def test_a_module_loaded_later_gets_the_next_index_in_every_running_thread(tmp_path):
    """A second DLL with TLS data gets index 1, and a block in the running thread and in a thread already
    started; the first DLL's blocks stay where they were."""
    emu = Emulator()
    _load(emu, tmp_path, "first.dll")
    t = threads.create(emu, BASE + 0x1080, 0, 0, 0)
    mine, theirs = tls.blocks(emu)[0], emu.u32(_array(t.teb))
    _load(emu, tmp_path, "second.dll", base=0x61000000, callbacks=False)
    assert emu.u32(0x61000000 + 0x1050) == 1
    assert tls.blocks(emu)[0] == mine
    assert emu.read(tls.blocks(emu)[1], len(TEMPLATE)) == TEMPLATE
    array = _array(t.teb)
    assert emu.u32(array) == theirs
    second = emu.u32(array + 4)
    assert second not in (0, tls.blocks(emu)[1]) and emu.read(second, len(TEMPLATE)) == TEMPLATE


def test_with_no_module_with_thread_data_no_thread_gets_an_array():
    """A process none of whose modules has a TLS directory leaves ThreadLocalStoragePointer 0, in the first
    thread and in a new one."""
    emu = Emulator()
    t = threads.create(emu, 0x1000, 0, 0, 0)
    assert emu.u32(TEB_BASE + X86.tls_pointer) == 0 and _array(t.teb) == 0
    assert tls.blocks(emu) == {}
