"""64-bit programs (arch.X64): how they are loaded, called and call Windows, with small programs made here."""

import struct
from types import SimpleNamespace

import pytest

from windowsharness import directx, shell32, threads, user32, winapi
from windowsharness.arch import X64
from windowsharness.emu import MODULES_64, PEB_BASE, PROGRAM_64, TEB_BASE, Emulator, EmuError

CODE, DATA, RELOCS, TLS_INDEX, PDATA, UNWIND = 0x1000, 0x2000, 0x3000, 0x2F00, 0x2A00, 0x2B00
FUNCTIONS = ("GetLastError", "SetLastError", "TlsAlloc", "TlsSetValue", "TlsGetValue", "CreateFileW", "Take6",
             "TakeAny", "ExitThread", "RaiseException", "RtlUnwindEx", "RtlCaptureStackBackTrace")


def image(base: int = 0x180000000, functions=FUNCTIONS, tls: bytes = b"", dll: bool = True, pdata: bytes = b"",
          library: bytes = b"KERNEL32.dll") -> bytes:
    """A 64-bit image: its code section is empty, for a test to write to, its data section holds an import table for
    `functions` of `library` and, at 0x2E00, a pointer to itself that its one base relocation moves. With `tls`, it has
    a TLS directory with that template, and `pdata` is its exception directory, at 0x2A00."""
    data = bytearray(0x1000)
    lookup, names = 0x100, 0x400
    struct.pack_into("<5I", data, 0, DATA + lookup, 0, 0, DATA + 0x80, DATA + lookup)
    data[0x80:0x81 + len(library)] = library + b"\0"
    data[PDATA - DATA:PDATA - DATA + len(pdata)] = pdata
    for i, name in enumerate(functions):
        struct.pack_into("<Q", data, lookup + 8 * i, DATA + names)
        data[names + 2:names + 3 + len(name)] = name.encode() + b"\0"
        names += 2 * ((len(name) + 4) // 2)
    struct.pack_into("<Q", data, 0xE00, base + DATA + 0xE00)
    relocated = [0xE00]
    if tls:
        data[0xD00:0xD00 + len(tls)] = tls
        struct.pack_into("<4Q2I", data, 0xC00, base + DATA + 0xD00, base + DATA + 0xD00 + len(tls), base + TLS_INDEX, 0,
                         8, 0)
        relocated += [0xC00, 0xC08, 0xC10]
    relocated += [0] * (len(relocated) % 2)
    relocs = struct.pack("<II", DATA, 8 + 2 * len(relocated)) + b"".join(
        struct.pack("<H", 0xA000 | r if r else 0) for r in relocated)
    optional = bytearray(240)
    struct.pack_into("<H", optional, 0, 0x20B)
    struct.pack_into("<QIIHHHHHH", optional, 24, base, 0x1000, 0x200, 6, 0, 0, 0, 6, 0)
    struct.pack_into("<IIIH", optional, 56, 0x4000, 0x200, 0, 2)
    struct.pack_into("<I", optional, 108, 16)
    struct.pack_into("<II", optional, 112 + 1 * 8, DATA, 40)
    struct.pack_into("<II", optional, 112 + 3 * 8, PDATA if pdata else 0, len(pdata))
    struct.pack_into("<II", optional, 112 + 5 * 8, RELOCS, len(relocs))
    if tls:
        struct.pack_into("<II", optional, 112 + 9 * 8, DATA + 0xC00, 40)
    headers = bytearray(0x200)
    headers[:2] = b"MZ"
    struct.pack_into("<I", headers, 0x3C, 0x40)
    headers[0x40:0x44] = b"PE\0\0"
    struct.pack_into("<HHIIIHH", headers, 0x44, 0x8664, 3, 0, 0, 0, len(optional), 0x2022 if dll else 0x22)
    headers[0x58:0x58 + 240] = optional
    at, contents = 0x200, b""
    for i, (name, address, raw) in enumerate(((b".text", CODE, bytes(0x1000)), (b".data", DATA, bytes(data)),
                                              (b".reloc", RELOCS, relocs.ljust(0x200, b"\0")))):
        struct.pack_into("<8sIIIIIIHHI", headers, 0x148 + 40 * i, name, 0x1000, address, len(raw), at, 0, 0, 0, 0,
                         0xE0000060)
        at += len(raw)
        contents += raw
    return bytes(headers) + contents


@pytest.fixture
def emu():
    return Emulator(data=image(0x140000000, dll=False))


def slot(emu, name: str) -> int:
    """Where the program's pointer to an imported function is."""
    return emu.base + DATA + 0x100 + 8 * FUNCTIONS.index(name)


def code(emu, text: str, at: int = 0) -> int:
    """Put machine code at an address, or in the heap, with `{Name}` for the address of an import's pointer, and return
    where it is."""
    for name in FUNCTIONS:
        text = text.replace("{" + name + "}", struct.pack("<I", slot(emu, name)).hex())
    data = bytes.fromhex(text)
    if not at:
        return emu.alloc_bytes(data)
    emu.write(at, data)
    return at


def number(value: int) -> str:
    return struct.pack("<I", value).hex()


def test_a_program_and_a_dll_that_ask_for_addresses_above_4_gb_are_moved_below(emu, tmp_path):
    assert emu.arch is X64 and emu.base == PROGRAM_64
    path = tmp_path / "A.DLL"
    path.write_bytes(image())
    base = emu.load_module(str(path), ("A",))
    assert MODULES_64 <= base < 1 << 32
    for at in (emu.base, base):
        assert emu.ptr(at + DATA + 0xE00) == at + DATA + 0xE00  # the base relocation is 64-bit


@pytest.mark.parametrize("bits", (32, 64))
def test_the_processor_does_not_have_sse4_2(bits):
    """The C runtime's wcsstr uses PCMPISTRI on a processor with SSE4.2, and Unicorn's misses a word that starts in one
    16 bytes and ends in the next: "invoice" in "from invoice"."""
    emu = Emulator(data=image(0x140000000, dll=False)) if bits == 64 else Emulator()
    code = emu.alloc_bytes(b"\x31\xC9\xB8\x01\0\0\0\x53\x0F\xA2\x89\xC8\x5B\xC3")
    features = emu.call(code)
    assert features & (1 << 9) and features & (1 << 19)  # SSSE3 and SSE4.1
    assert not features & (1 << 20)


def test_arguments_go_in_registers_and_then_on_the_stack(emu):
    # rax = rcx + 2 rdx + 4 r8 + 8 r9 + 16 [rsp+28h] + 32 [rsp+30h]
    add = code(emu, "488b442430 48d1e0 4803442428 48d1e0 4c01c8 48d1e0 4c01c0 48d1e0 4801d0 48d1e0 4801c8 c3")
    assert emu.call(add, 1, 2, 3, 4, 5, 6) == 1 + 2 * 2 + 4 * 3 + 8 * 4 + 16 * 5 + 32 * 6
    aligned = code(emu, "4889e0 83e00f c3")  # RSP is 8 past a multiple of 16 where a function starts
    assert [emu.call(aligned, *range(n)) for n in range(8)] == [8] * 8


def test_a_stand_in_gets_the_low_half_of_each_argument(emu):
    seen = []
    emu.handlers["Take6"] = (lambda emu, *args: seen.append(args) or 7, 6)
    # sub rsp, 38h; mov qword [rsp+20h], 5; mov qword [rsp+28h], -1; mov rcx, 1111111100000001h; mov edx, 2;
    # mov r8d, 3; mov r9, -1; call [Take6]; add rsp, 38h; ret
    run = code(emu, "4883ec38 48c744242005000000 48c7442428ffffffff 48b90100000011111111 ba02000000 41b803000000"
                    "49c7c1ffffffff ff1425{Take6} 4883c438 c3")
    assert emu.call(run) == 7
    assert seen == [(1, 2, 3, 0xFFFFFFFF, 5, 0xFFFFFFFF)]


def test_a_variadic_stand_in_reads_its_arguments_eight_bytes_apart(emu):
    seen = []
    emu.handlers["TakeAny"] = (lambda emu, at: seen.append(emu.pointers(at, 5)), None)
    # sub rsp, 38h; mov qword [rsp+20h], 5; mov ecx, 1; mov edx, 2; mov r8d, 3; mov r9d, 4; call [TakeAny]; ...
    run = code(emu, "4883ec38 48c744242005000000 b901000000 ba02000000 41b803000000 41b904000000 ff1425{TakeAny}"
                    "4883c438 c3")
    emu.call(run)
    assert seen == [(1, 2, 3, 4, 5)]


def test_a_callback_leaves_the_registers_of_the_code_it_interrupts(emu):
    square = code(emu, "4889c8 480fafc1 31c9 31d2 4d31c0 c3")
    emu.handlers["Take6"] = (lambda emu, value, *_: emu.call(square, value), 6)
    # push rbx; sub rsp, 30h; mov ebx, 100; mov ecx, 9; call [Take6]; add rax, rbx; add rsp, 30h; pop rbx; ret
    run = code(emu, "53 4883ec30 bb64000000 b909000000 ff1425{Take6} 4801d8 4883c430 5b c3")
    assert emu.call(run) == 181


def test_the_thread_block_is_reached_through_gs(emu):
    assert emu.call(code(emu, "65488b042530000000 c3")) == TEB_BASE
    assert emu.call(code(emu, "65488b042560000000 c3")) == PEB_BASE
    assert emu.ptr(PEB_BASE + 0x10) == emu.base
    emu.last_error = 1234
    assert emu.call(code(emu, "65 8b042568000000 c3")) == 1234
    assert emu.call(code(emu, "4883ec28 ff1425{GetLastError} 4883c428 c3")) == 1234


def test_a_thread_local_value_keeps_eight_bytes_apart_from_the_next(emu):
    alloc = code(emu, "ff2425{TlsAlloc}")
    set_value, get_value = code(emu, "ff2425{TlsSetValue}"), code(emu, "ff2425{TlsGetValue}")
    first, second = emu.call(alloc), emu.call(alloc)
    emu.call(set_value, first, 0x11111111)
    emu.call(set_value, second, 0x22222222)
    assert (emu.call(get_value, first), emu.call(get_value, second)) == (0x11111111, 0x22222222)
    assert emu.ptr(TEB_BASE + 0x1480 + 8 * second) == 0x22222222


def test_a_handle_that_is_minus_one_is_sign_extended(emu):
    emu.handlers["CreateFileW"] = (lambda emu, *args: 0xFFFFFFFF, 7)
    # sub rsp, 48h; call [CreateFileW]; add rsp, 48h; cmp rax, -1; sete al; movzx eax, al; ret
    assert emu.call(code(emu, "4883ec48 ff1425{CreateFileW} 4883c448 4883f8ff 0f94c0 0fb6c0 c3")) == 1


def test_a_thread_starts_with_its_parameter_and_its_own_thread_block(emu):
    out = emu.alloc(24)
    # mov [rcx], rcx; mov rax, gs:[48h]; mov [rcx+8], rax; lea rax, [rsp]; and eax, 15; mov [rcx+16], rax; mov eax, 5; ret
    start = code(emu, "488909 65488b042548000000 48894108 4889e0 83e00f 48894110 b805000000 c3")
    thread = threads.create(emu, start, out, 0)
    threads.run_all(emu)
    assert thread.state == "done" and thread.exit_code == 5
    assert emu.pointers(out, 3) == (out, thread.id, 8)


def test_a_dll_s_thread_local_data_is_found_through_gs(emu, tmp_path):
    path = tmp_path / "T.DLL"
    path.write_bytes(image(tls=b"TLSDATA!"))
    base = emu.load_module(str(path), ("T",))
    index = emu.u32(base + TLS_INDEX)
    # mov rax, gs:[58h]; mov rax, [rax + 8*index]; ret
    block = emu.call(code(emu, "65488b042558000000 488b80" + struct.pack("<I", 8 * index).hex() + "c3"))
    assert emu.read(block, 16) == b"TLSDATA!" + bytes(8)


def test_a_method_is_called_through_a_vtable_of_eight_byte_pointers(emu):
    methods = [code(emu, "b8" + number(n) + "4801c8 c3") for n in (100, 200, 300)]  # mov eax, n; add rax, rcx; ret
    p_object = emu.alloc_bytes(struct.pack("<Q", emu.alloc_bytes(struct.pack("<3Q", *methods))))
    assert [emu.vcall(p_object, i) - p_object for i in range(3)] == [100, 200, 300]


def test_an_import_from_a_stand_in_dll_reaches_the_stand_in(tmp_path):
    emu = Emulator(data=image(0x140000000, dll=False))
    path = tmp_path / "G.DLL"
    path.write_bytes(image(functions=("CreateDXGIFactory",), library=b"DXGI.dll"))
    base = emu.load_module(str(path), ("G",))
    p_iid, out = emu.alloc_bytes(directx.INTERFACES["IDXGIFactory"][0]), emu.alloc_bytes(b"\xFF" * 8)
    assert emu.call(emu.ptr(base + DATA + 0x100), p_iid, out) == 0
    assert emu.vcall(emu.ptr(out), 1) == 2  # AddRef


def test_window_data_is_read_and_written_eight_bytes_at_a_time(emu):
    window = SimpleNamespace(extra=bytearray(12), user_data=5)
    user32.windows(emu)[0x99] = window
    get, set_ = emu.handlers["GetWindowLongPtrW"][0], emu.handlers["SetWindowLongPtrA"][0]
    assert set_(emu, 0x99, 0, 0x1122334455667788) == 0 and get(emu, 0x99, 0) == 0x1122334455667788
    assert get(emu, 0x99, 8) == set_(emu, 0x99, 8, 1) == 0 and len(window.extra) == 12  # past the end


WM_CREATE, WM_WINDOWPOSCHANGED, WM_NCCALCSIZE, WM_COMMAND, WM_QUIT = 0x1, 0x47, 0x83, 0x111, 0x12


def test_what_messages_point_to_has_64_bit_fields(emu):
    """The offsets are those of WINUSER.H's structures in a 64-bit program."""
    seen = {}

    def proc(emu, win, msg, wparam, lparam):
        if msg == WM_CREATE:  # CREATESTRUCT: lpCreateParams, hMenu, cy, cx, y, x and style
            seen["create"] = (emu.ptr(lparam), emu.ptr(lparam + 16), struct.unpack("<4iI", emu.read(lparam + 32, 20)))
            seen["class"] = emu.cstr(emu.ptr(lparam + 64))
        elif msg == WM_WINDOWPOSCHANGED:  # WINDOWPOS: hwnd, x, y, cx and cy
            seen["position"] = (emu.ptr(lparam), struct.unpack("<4i", emu.read(lparam + 16, 16)))
        elif msg == WM_NCCALCSIZE and wparam:  # NCCALCSIZE_PARAMS: three rectangles, then the WINDOWPOS
            seen["frame"] = struct.unpack("<4i", emu.read(emu.ptr(lparam + 48) + 16, 16))
        elif msg == WM_COMMAND:
            seen["command"] = (wparam, lparam)
        return user32.default_proc(emu, win.hwnd, msg, wparam, lparam)

    user32._state(emu)["classes"]["REC"] = user32.WindowClass("REC", 0, 0, python_proc=proc)
    hwnd = user32.create_window(emu, 0, emu.alloc_bytes(b"REC\0"), 0, 0x10000000, 3, 4, 100, 20, 0, 0x77, 0, 0x1234)
    assert seen["create"] == (0x1234, 0x77, (20, 100, 4, 3, 0x10000000)) and seen["class"] == b"REC"

    user32.set_window_pos(emu, hwnd, 0, 5, 6, 50, 60, 0)
    assert seen["position"] == (hwnd, (5, 6, 50, 60)) and seen["frame"] == (5, 6, 50, 60)

    call = lambda name, *args: emu.handlers[name][0](emu, *args)  # noqa: E731
    paint = emu.alloc_bytes(b"\xFF" * 80)  # PAINTSTRUCT: hdc, fErase, rcPaint, and 72 bytes in all
    update = tuple(user32.windows(emu)[hwnd].update)
    hdc = call("BeginPaint", hwnd, paint)
    assert emu.ptr(paint) == hdc and struct.unpack("<4i", emu.read(paint + 12, 16)) == update
    assert emu.read(paint + 64, 16) == bytes(8) + b"\xFF" * 8

    msg = emu.alloc_bytes(b"\xFF" * 56)  # MSG: hwnd, message, wParam, lParam, time and pt, and 48 bytes in all
    call("PostMessageA", hwnd, WM_COMMAND, 0x3F3, 0x123456789A)
    assert call("GetMessageA", msg, 0, 0, 0) == 1
    assert emu.ptr(msg) == hwnd and emu.u32(msg + 8) == WM_COMMAND
    assert (emu.ptr(msg + 16), emu.ptr(msg + 24)) == (0x3F3, 0x123456789A) and emu.read(msg + 48, 8) == b"\xFF" * 8
    call("DispatchMessageA", msg)
    assert seen["command"] == (0x3F3, 0x123456789A)
    call("PostQuitMessage", 7)
    assert call("GetMessageA", msg, 0, 0, 0) == 0 and (emu.u32(msg + 8), emu.ptr(msg + 16)) == (WM_QUIT, 7)


# ----- exceptions ------------------------------------------------------------------------------------------------------
# Unwind information for a function that starts with sub rsp, 28h or sub rsp, 38h.
FRAME_28, FRAME_38 = bytes.fromhex("01040100 04420000"), bytes.fromhex("01040100 04620000")


def program(functions, unwind: bytes) -> Emulator:
    """A program with an exception directory: `functions` are (start, end, unwind information's address)."""
    emu = Emulator(data=image(0x140000000, dll=False, pdata=b"".join(struct.pack("<3I", *f) for f in functions)))
    emu.write(emu.base + UNWIND, unwind)
    return emu


def test_the_stack_is_walked_by_the_exception_directory():
    """A part of a function placed away from the rest has an entry that leads to the function's own, even where the
    part comes before the function's beginning."""
    part, outer, function = CODE, CODE + 0x40, CODE + 0x80
    emu = program([(part, outer, PDATA + 24 + 1), (outer, function, UNWIND), (function, function + 0x40, UNWIND + 8)],
                  FRAME_28 + FRAME_38)
    frames = emu.alloc(8 * 8)
    # sub rsp, 38h; mov ecx, skip; mov edx, 8; mov r8d, frames; xor r9d, r9d; call [...]; mov eax, eax; add rsp, 38h; ret
    text = "4883ec38 b9%s ba08000000 41b8" + number(frames) + "4531c9 ff1425{RtlCaptureStackBackTrace} 89c0 4883c438 c3"
    start = code(emu, "4883ec28 e8" + struct.pack("<i", -0x49).hex() + "89c0 4883c428 c3", emu.base + outer)
    for skip, expected in ((0, (emu.base + part + 0x1E, emu.base + outer + 9)), (1, (emu.base + outer + 9,))):
        code(emu, text % number(skip), emu.base + part)
        assert emu.call(start) == len(expected)
        assert emu.pointers(frames, len(expected)) == expected


def test_an_exception_unwinds_to_the_frame_whose_handler_takes_it():
    function, handler = CODE, CODE + 0x40
    unwind = bytes.fromhex("19040100 04420000") + struct.pack("<I", handler) + bytes.fromhex("010A0100 0A620000")
    emu = program([(function, handler, UNWIND), (handler, handler + 0x40, UNWIND + 12)], unwind)
    # sub rsp, 28h; mov ecx, E0000001h; xor edx, edx; xor r8d, r8d; xor r9d, r9d; call [RaiseException];
    # mov eax, 5; add rsp, 28h; ret
    code(emu, "4883ec28 b9010000e0 31d2 4531c0 4531c9 ff1425{RaiseException} b805000000 4883c428 c3",
         emu.base + function)
    target = emu.base + function + 0x1D
    # test byte [rcx+4], 6 (unwinding); jnz: mov eax, 1 (ExceptionContinueSearch); ret
    # else RtlUnwindEx(frame, target, record, 77h, context, NULL)
    code(emu, "f6410406 752f 4883ec38 4989c8 4889d1 ba" + number(target) + "41b977000000 48c7442420"
         + number(emu.alloc(1232)) + "48c744242800000000 ff1425{RtlUnwindEx} cc b801000000 c3", emu.base + handler)
    assert emu.call(emu.base + function) == 0x77


def test_a_breakpoint_is_an_exception_that_a_handler_can_take():
    """DebugBreak's exception reaches the frame's handler with its code, and the handler unwinds to the frame."""
    function, handler = CODE, CODE + 0x40
    unwind = bytes.fromhex("19040100 04420000") + struct.pack("<I", handler) + bytes.fromhex("010A0100 0A620000")
    emu = program([(function, handler, UNWIND), (handler, handler + 0x40, UNWIND + 12)], unwind)
    breaks = emu.add_stub("TEST", "DebugBreak", *emu.handlers["DebugBreak"])
    # sub rsp, 28h; call [DebugBreak]; mov eax, 5; add rsp, 28h; ret
    code(emu, "4883ec28 ff1425" + number(emu.alloc_bytes(struct.pack("<Q", breaks))) + "b805000000 4883c428 c3",
         emu.base + function)
    target, seen = emu.base + function + 0x10, emu.alloc(8)
    # test byte [rcx+4], 6; jnz: mov eax, 1; ret; else mov eax, [rcx]; mov [seen], eax;
    # RtlUnwindEx(frame, target, record, 77h, context, NULL)
    code(emu, "f6410406 7538 8b01 890425" + number(seen) + "4883ec38 4989c8 4889d1 ba" + number(target)
         + "41b977000000 48c7442420" + number(emu.alloc(1232)) + "48c744242800000000 ff1425{RtlUnwindEx} cc b801000000 c3",
         emu.base + handler)
    assert emu.call(emu.base + function) == 0x77
    assert emu.u32(seen) == 0x80000003  # STATUS_BREAKPOINT


@pytest.mark.parametrize("pointer", [0x1000, 0x3030303030001000])
def test_a_bad_pointer_in_a_call_is_an_access_violation_that_a_handler_can_take(pointer):
    """lstrcmpiA reads memory that isn't there: the exception reaches the frame of the function that called it, with the
    whole of the pointer, though a stand-in gets its low half. Without the handler it ends the process."""
    function, handler = CODE, CODE + 0x40
    unwind = bytes.fromhex("19040100 04420000") + struct.pack("<I", handler) + bytes.fromhex("010A0100 0A620000")
    emu = program([(function, handler, UNWIND), (handler, handler + 0x40, UNWIND + 12)], unwind)
    emu.hardware_exceptions = True
    compare = emu.add_stub("KERNEL32.dll", "lstrcmpiA", *emu.handlers["lstrcmpiA"])
    # sub rsp, 28h; mov rcx, pointer; mov rdx, rcx; call [lstrcmpiA]; mov eax, 5; add rsp, 28h; ret
    code(emu, "4883ec28 48b9" + struct.pack("<Q", pointer).hex() + "4889ca ff1425"
         + number(emu.alloc_bytes(struct.pack("<Q", compare))) + "b805000000 4883c428 c3", emu.base + function)
    target, seen = emu.base + function + 0x1D, emu.alloc(8)
    # as the breakpoint's handler above
    code(emu, "f6410406 7538 8b01 890425" + number(seen) + "4883ec38 4989c8 4889d1 ba" + number(target)
         + "41b977000000 48c7442420" + number(emu.alloc(1232)) + "48c744242800000000 ff1425{RtlUnwindEx} cc b801000000 c3",
         emu.base + handler)
    assert emu.call(emu.base + function) == 0x77
    assert emu.u32(seen) == 0xC0000005 and ("AccessViolation", compare, pointer) in emu.events
    emu.write(emu.base + UNWIND, FRAME_28)  # the function has no handler now
    with pytest.raises(EmuError, match="unhandled exception 0xC0000005 .*in KERNEL32.dll!lstrcmpiA"):
        emu.call(emu.base + function)


def test_a_singly_linked_list_has_a_16_byte_header(emu):
    """SLIST_HEADER is the depth and a sequence number in one 8-byte half, and the first entry in the other."""
    head, a, b = emu.alloc(16), emu.alloc(16), emu.alloc(16)
    call = lambda name, *args: emu.handlers[name][0](emu, *args)  # noqa: E731
    emu.write(head, b"\xCC" * 16)
    call("InitializeSListHead", head)
    assert emu.uc.read_bytes(head, 16) == bytes(16)
    assert call("InterlockedPushEntrySList", head, a) == 0
    assert call("InterlockedPushEntrySList", head, b) == a
    assert emu.unpack("P", b) == (a,)
    depth, first = struct.unpack("<2Q", emu.uc.read_bytes(head, 16))
    assert (depth & 0xFFFF, depth >> 16, first) == (2, 2, b)
    assert call("InterlockedPopEntrySList", head) == b
    assert call("QueryDepthSList", head) == 1
    assert call("InterlockedFlushSList", head) == a
    assert call("InterlockedPopEntrySList", head) == 0


def test_a_critical_section_has_64_bit_pointers(emu):
    """RTL_CRITICAL_SECTION: DebugInfo, LockCount, RecursionCount, OwningThread, LockSemaphore and SpinCount."""
    section = emu.alloc(48)
    emu.write(section, b"\xCC" * 48)
    call = lambda name: emu.handlers[name][0](emu, section)  # noqa: E731
    call("InitializeCriticalSection")
    assert struct.unpack("<QiiQQQ", emu.uc.read_bytes(section, 40))[1:] == (-1, 0, 0, 0, 0)
    assert emu.uc.read_bytes(section + 40, 8) == b"\xCC" * 8
    call("EnterCriticalSection")
    call("EnterCriticalSection")
    assert struct.unpack("<QiiQQQ", emu.uc.read_bytes(section, 40))[1:4] == (1, 2, threads.current_id(emu))
    call("LeaveCriticalSection")
    call("LeaveCriticalSection")
    assert struct.unpack("<QiiQQQ", emu.uc.read_bytes(section, 40))[1:4] == (-1, 0, 0)


def test_the_user_in_a_token_follows_a_64_bit_pointer(emu):
    """TOKEN_USER is a SID_AND_ATTRIBUTES, 16 bytes, and the SID it points to follows it."""
    call = lambda *args: emu.handlers["GetTokenInformation"][0](emu, 0, 1, *args)  # noqa: E731
    needed = emu.alloc(4)
    assert call(0, 0, needed) == 0
    size = emu.u32(needed)
    buf = emu.alloc(size)
    assert call(buf, size, needed) == 1
    sid, attributes = struct.unpack("<QI", emu.uc.read_bytes(buf, 12))
    assert (sid, attributes) == (buf + 16, 0)
    assert emu.handlers["GetLengthSid"][0](emu, sid) == size - 16


def test_a_c_runtime_api_set_is_ucrtbase():
    assert winapi.api_set_host("api-ms-win-crt-runtime-l1-1-0.dll") == "UCRTBASE.DLL"
    assert winapi.api_set_host("KERNEL32.dll") == "KERNEL32.dll"


def test_a_module_s_name_is_found_through_kernel32_s_psapi_functions(emu):
    buf = emu.alloc(520)
    name = emu.handlers["GetModuleFileNameW"][0](emu, 0, buf, 260), emu.uc.read_bytes(buf, 520)
    emu.write(buf, bytes(520))
    call = emu.handlers["K32GetModuleFileNameExW"][0]
    assert (call(emu, 0xFFFFFFFF, 0, buf, 260), emu.uc.read_bytes(buf, 520)) == name
    with pytest.raises(NotImplementedError):
        call(emu, 0x1234, 0, buf, 260)


def test_a_user_outside_a_domain_has_no_display_name(emu):
    size = emu.alloc_bytes(struct.pack("<I", 100))
    assert emu.handlers["GetUserNameExW"][0](emu, 3, emu.alloc(200), size) == 0  # NameDisplay
    assert emu.last_error == 1332  # ERROR_NONE_MAPPED


def test_a_user_outside_a_domain_has_the_machine_s_name_before_theirs(emu):
    call, name = emu.handlers["GetUserNameExW"][0], emu.alloc(200)
    size = emu.alloc_bytes(struct.pack("<I", 2))
    assert call(emu, 2, name, size) == 0 and emu.last_error == 234  # NameSamCompatible, ERROR_MORE_DATA
    needed = emu.u32(size)
    assert call(emu, 2, name, size) == 1 and emu.u32(size) == needed - 1
    assert emu.read(name, 2 * needed).decode("utf-16-le") == "COMPUTER\\User\0"


def test_a_path_becomes_an_item_list(emu):
    parse, path_of = (emu.handlers[name][0] for name in ("SHParseDisplayName", "SHGetPathFromIDListW"))
    emu.files["C:\\NOTES.TXT"] = bytearray(b"notes")
    p_list, attributes, path = emu.alloc_bytes(b"\xff" * 8), emu.alloc(4), emu.alloc(520)
    name = emu.alloc_bytes("C:\\NOTES.TXT\0".encode("utf-16-le"))
    assert parse(emu, name, 0, p_list, 0x60000000, attributes) == 0
    assert emu.u32(attributes) == 0x40000000  # SFGAO_FILESYSTEM, and not SFGAO_FOLDER
    assert path_of(emu, emu.ptr(p_list), path) == 1
    assert emu.read(path, 26).decode("utf-16-le").upper() == "C:\\NOTES.TXT\0"
    name = emu.alloc_bytes("C:\\MISSING.TXT\0".encode("utf-16-le"))
    assert parse(emu, name, 0, p_list, 0, 0) == 0x80070002 and emu.ptr(p_list) == 0
    assert parse(emu, 0, 0, p_list, 0, 0) == 0x80070057


def test_a_program_can_put_its_own_code_in_front_of_a_function(emu):
    from windowsharness import emu as machine

    handler, nargs = emu.handlers["SysAllocStringByteLen"]
    function = emu.add_stub("OLEAUT32.DLL", "SysAllocStringByteLen", handler, nargs)
    assert function == emu.add_stub("OLEAUT32.DLL", "SysAllocStringByteLen", handler, nargs)
    text = emu.alloc_bytes(b"abcd")
    assert emu.read(emu.call(function, text, 4), 4) == b"abcd"
    first = emu.read(function, 5)
    # The function's first instruction, then a jump to the rest of it
    copy = emu.alloc_bytes(first + b"\xFF\x25\0\0\0\0" + struct.pack("<Q", function + 5))
    # Asks for two bytes rather than four, then goes on to the function: MOV EDX, 2; JMP copy
    own = emu.alloc_bytes(b"\xBA\2\0\0\0\xFF\x25\0\0\0\0" + struct.pack("<Q", copy))
    emu.write(function, b"\xE9" + struct.pack("<i", own - (function + 5)))
    string = emu.call(function, text, 4)
    assert emu.u32(string - 4) == 2 and emu.read(string, 2) == b"ab"
    assert machine.STUB_BASE <= function < machine.RETURN_FLOOR


def test_a_program_s_jump_over_a_function_runs_whole(emu):
    """Office 2016's MSO99LWIN32CLIENT.DLL writes MOV RAX, address; JMP RAX over SetUnhandledExceptionFilter."""
    name = "SetUnhandledExceptionFilter"
    function = emu.add_stub("KERNEL32.dll", name, *emu.handlers[name])
    calls = []
    after = emu.add_stub("KERNEL32.dll", "After", lambda emu: calls.append(1) or 5, 0)
    assert emu.handlers["VirtualProtect"][0](emu, function, 12, 0x40, emu.alloc(4)) == 1
    mine = emu.alloc_bytes(b"\xB8\x2A\0\0\0\xC3")  # MOV EAX, 42; RET
    emu.write(function, b"\x48\xB8" + struct.pack("<Q", mine) + b"\xFF\xE0")
    assert emu.call(function, 0) == 42
    assert emu.call(after) == 5 and calls == [1]


@pytest.mark.parametrize("name", ["GetTempPathW", "OleLoadFromStream", "OleRun", "OleLoad", "MkParseDisplayName",
                                  "MkParseDisplayNameEx"])
def test_a_function_a_program_asks_for_by_name_has_room_for_its_code(emu, name):
    """With or without a handler: Office 2019's and 2021's MSO.DLL stops the program if one of these can't be patched."""
    from windowsharness import emu as machine

    assert name in machine.HOOKED_BY_PROGRAMS
    address = emu.import_slot("A.DLL", name)
    assert emu.read(address, len(X64.entry)) == X64.entry
    assert emu.imports[address + len(X64.entry)] == ("A.DLL", name)
    assert emu.import_slot("A.DLL", name) == address


MINUS_ONE = (1 << 64) - 1


def ask(emu, name: str, *args: int) -> int:
    """What a stand-in answers a call by the program."""
    fn, nargs = emu.handlers[name]
    return emu.call(emu.add_stub("KERNEL32.dll", name, fn, nargs), *args)


@pytest.mark.parametrize("value", [MINUS_ONE, 0x8000000000000001, 0x1234, 0])
def test_a_value_the_program_gets_back_is_whole(emu, value):
    """A completion key and a thread's, a callback's and an enumeration's parameter come back as they were given."""
    port, out = ask(emu, "CreateIoCompletionPort", MINUS_ONE, 0, 0, 0), emu.alloc(32)
    assert ask(emu, "PostQueuedCompletionStatus", port, 5, value, 0) == 1
    assert ask(emu, "GetQueuedCompletionStatus", port, out, out + 8, out + 16, 0) == 1
    assert emu.read(out, 16) == struct.pack("<IIQ", 5, 0, value)

    seen = []
    emu.handlers["Seen"] = (lambda e, a, b: seen.append((a, b)) or 1, 2)
    emu.handlers["Seen"][0].whole_arguments = True
    callback = emu.add_stub("TEST", "Seen", *emu.handlers["Seen"])
    ask(emu, "CreateThread", 0, 0, callback, value, 0, 0)
    ask(emu, "QueueUserWorkItem", callback, value, 0)
    threads.Sleep(emu, 1)
    assert [a for a, _ in seen] == [value, value]
    del seen[:]
    user32.CreateWindowExA(emu, 0, emu.alloc_bytes(b"STATIC\0"), 0, 0, 0, 0, 1, 1, 0, 0, 0, 0)
    ask(emu, "EnumWindows", callback, value)
    assert [b for _, b in seen] == [value]


@pytest.mark.parametrize("value", [MINUS_ONE, 0x8000000000000001, 0x140001234, 0])
def test_an_encoded_pointer_decodes_to_the_whole_of_it(emu, value):
    out = emu.alloc(8)
    encode, decode = (emu.add_stub("KERNEL32.dll", n, *emu.handlers[n]) for n in ("EncodePointer", "DecodePointer"))
    # sub rsp, 28h; mov rcx, value; mov eax, encode; call rax; mov rcx, rax; mov eax, decode; call rax; mov ecx, out;
    # mov [rcx], rax; add rsp, 28h; ret
    emu.call(code(emu, f"4883ec28 48b9{struct.pack('<Q', value).hex()} b8{number(encode)} ffd0 4889c1 b8{number(decode)}"
                       f"ffd0 b9{number(out)} 488901 4883c428 c3"))
    assert emu.read(out, 8) == struct.pack("<Q", value)


def test_a_block_larger_than_4_gb_is_refused(emu):
    """Its size isn't cut to its low half, which would give the program a block far smaller than it asked for."""
    heap, small = winapi.GetProcessHeap(emu), ask(emu, "HeapAlloc", 0, 0, 8)
    for name, args in (("HeapAlloc", (heap, 0, 0x100000010)), ("HeapReAlloc", (heap, 0, small, 0x100000010)),
                       ("VirtualAlloc", (0, 0x100000010, 0x3000, 4))):
        assert ask(emu, name, *args) == 0, name
    assert ask(emu, "HeapSize", heap, 0, small) == 8


def test_what_is_above_a_32_bit_parameter_is_ignored(emu):
    """The caller leaves anything in the high half of its register or stack slot. The calls and the values are Outlook
    2019's: a count of -1, a BOOL and a flag. emu.cut_arguments counts such arguments."""
    from collections import Counter

    a, b = emu.alloc_bytes("Ab\0".encode("utf-16-le")), emu.alloc_bytes("aB\0".encode("utf-16-le"))
    emu.cut_arguments = Counter()
    assert ask(emu, "CompareStringOrdinal", a, 0x30343030FFFFFFFF, b, MINUS_ONE, 0x8C8E00000001) == 2  # CSTR_EQUAL
    assert ask(emu, "CompareStringOrdinal", a, 0x30343030FFFFFFFF, b, MINUS_ONE, 0x8C8E00000000) != 2
    assert emu.cut_arguments[("CompareStringOrdinal", 2, 0x30343030FFFFFFFF)] == 2
    event = ask(emu, "CreateEventW", 0, 1, 1, 0)
    assert ask(emu, "WaitForMultipleObjectsEx", 1, emu.alloc_bytes(struct.pack("<Q", event)), 0, 0,
               0x3A3A3A3A00000000) == 0


@pytest.mark.parametrize("bits", [32, 64])
def test_shell_execute_ex_reads_the_program_s_own_layout(bits):
    """SHELLEXECUTEINFO's handles and pointers are 8 bytes in a 64-bit program."""
    emu = Emulator(data=image(0x140000000, dll=False)) if bits == 64 else Emulator()
    emu.files["C:\\RUN.EXE"] = bytearray(b"MZ")
    text = emu.alloc_bytes("C:\\RUN.EXE\0".encode("utf-16-le"))
    layout, instance = ("<2I5QI", 56) if bits == 64 else ("<8I", 32)
    info = emu.alloc(112)
    emu.write(info, struct.pack(layout, 112, 0, 0, 0, text, 0, 0, 5))
    assert shell32.HANDLERS["ShellExecuteExW"][0](emu, info) == 1
    assert ("ShellExecute", "open", "C:\\RUN.EXE", "", "", 5) in emu.events and emu.ptr(info + instance) == 33


def test_play_sound_takes_unicode_names():
    emu = Emulator(data=image(0x140000000, dll=False))
    text = emu.alloc_bytes("C:\\Ding.wav\0".encode("utf-16-le"))
    assert winapi.FAKE_MODULES["WINMM.DLL"]["PlaySoundW"][0](emu, text, 0, 0x20001) == 1
    assert emu.state["sounds_played"] == [("C:\\Ding.wav", 0x20001)]
