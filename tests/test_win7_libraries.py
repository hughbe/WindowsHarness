"""What Office 2013 and 2016 use of newer Windows: activation contexts, Direct3D's software device and the rest, on a
32-bit and on a 64-bit machine."""

import struct

import pytest

from test_win64 import image
from windowsharness import com, directx, shlwapi, standin, user32, winapi
from windowsharness.emu import PEB_BASE, EmuError, Emulator

S_FALSE = 1


@pytest.fixture(params=[32, 64])
def emu(request):
    emu = Emulator(data=image(0x140000000, dll=False)) if request.param == 64 else Emulator()
    winapi.report_windows(emu, winapi.WIN7_SP1)
    return emu


def call(emu, name: str, *args) -> int:
    return emu.handlers[name][0](emu, *args)


def text(emu, value: str) -> int:
    return emu.alloc_bytes(value.encode("utf-16-le") + b"\0\0")


def test_an_activation_context_names_the_dlls_in_side_by_side_folders(emu):
    emu.files["C:\\WINDOWS\\WINSXS\\X86_AN.ASSEMBLY_1.0\\BESIDE.DLL"] = emu.files["C:\\WINDOWS\\SYSTEM32\\PLAIN.DLL"] = bytearray(1)
    dlls, classes = 2, 3
    assert call(emu, "FindActCtxSectionStringW", 0, 0, dlls, text(emu, "beside.dll"), 0) == 1
    assert call(emu, "FindActCtxSectionStringA", 0, 0, dlls, emu.alloc_bytes(b"Beside.dll\0"), 0) == 1
    for section, name in ((dlls, "plain.dll"), (dlls, "side.dll"), (classes, "beside.dll")):
        emu.last_error = 0
        assert call(emu, "FindActCtxSectionStringW", 0, 0, section, text(emu, name), 0) == 0 and emu.last_error == 14007


def test_an_activation_context_is_active_until_its_cookie_is_given_back(emu):
    context, cookies, out = call(emu, "CreateActCtxW", 0), emu.alloc(32), emu.alloc(16)
    size = emu.pointer_size
    assert call(emu, "ActivateActCtx", context, cookies) == call(emu, "ActivateActCtx", 0, cookies + size) == 1
    assert call(emu, "GetCurrentActCtx", out) == 1 and emu.ptr(out) == 0
    assert call(emu, "DeactivateActCtx", 0, emu.ptr(cookies + size)) == 1
    assert call(emu, "QueryActCtxW", 4, 0, 0, 1, out, 16, 0) == 1 and emu.unpack("PI", out) == (context, 0)
    assert call(emu, "DeactivateActCtx", 0, emu.ptr(cookies)) == 1
    assert call(emu, "DeactivateActCtx", 0, emu.ptr(cookies)) == 0 and emu.last_error == 87  # already given back
    assert call(emu, "QueryActCtxW", 4, 0, 0, 1, out, 4, 0) == 0 and emu.last_error == 122  # too small


def test_direct3d_gives_a_software_device_at_a_level_windows_7_has(emu):
    out, level = emu.alloc(24), emu.alloc(4)
    create = directx.FAKE_MODULES["D3D11.DLL"]["D3D11CreateDevice"][0]
    hardware, software = 1, 5
    levels = emu.alloc_bytes(struct.pack("<2I", 0xB000, 0xA100))
    assert create(emu, 0, hardware, 0, 0, levels, 2, 7, out, level, 0) == directx.DXGI_ERROR_UNSUPPORTED
    assert create(emu, 0, software, 0, 0, levels, 1, 7, out, level, 0) == directx.DXGI_ERROR_UNSUPPORTED  # 11.0
    assert create(emu, 0, software, 0, 0, levels, 2, 7, out, level, out + 8) == 0 and emu.u32(level) == 0xA100
    device = standin.objects(emu)[emu.ptr(out)]
    # The device's DXGI side is the same object, and leads to an adapter.
    dxgi, adapter = emu.alloc(8), emu.alloc(8)
    assert emu.vcall(device.address, 0, emu.alloc_bytes(directx.INTERFACES["IDXGIDevice"][0]), dxgi) == 0
    before = device.refs
    emu.vcall(emu.ptr(dxgi), 2)
    assert device.refs == before - 1
    assert device.sides[directx.DXGIDevice].GetAdapter(emu, adapter) == 0
    description = emu.alloc(400)
    standin.objects(emu)[emu.ptr(adapter)].GetDesc(emu, description)
    assert emu.unpack("4I3P2I", description + 256)[:2] == (0x1414, 0x8C)


def test_a_direct3d_object_keeps_its_description_and_drawing_goes_nowhere(emu):
    device = directx.D3D11Device(emu, 0xA100, 0)
    description, out, copy = emu.alloc_bytes(bytes(range(24))), emu.alloc(8), emu.alloc(24)
    assert device.CreateBuffer(emu, description, 0, 0) == S_FALSE
    assert device.CreateBuffer(emu, description, 0, out) == 0
    standin.objects(emu)[emu.ptr(out)].GetDesc(emu, copy)
    assert emu.read(copy, 24) == bytes(range(24))
    device.GetImmediateContext(emu, out)
    context = standin.objects(emu)[emu.ptr(out)]
    assert context.OMSetBlendState(emu, 0, 0, 0) == context.Draw(emu, 3, 0) == 0
    with pytest.raises(AttributeError):
        context.Map


def test_a_direct3d_device_knows_windows_7_s_features_only(emu):
    device, data = directx.D3D11Device(emu, 0xA100, 0), emu.alloc_bytes(b"\xFF" * 8)
    assert device.CheckFeatureSupport(emu, 0, data, 8) == 0 and emu.read(data, 8) == bytes(8)
    assert device.CheckFeatureSupport(emu, 0, data, 4) == device.CheckFeatureSupport(emu, 5, data, 8) == 0x80070057


def test_a_view_with_no_description_is_of_the_whole_texture(emu):
    device, out = directx.D3D11Device(emu, 0xA100, 0), emu.alloc(24)
    device.CreateTexture2D(emu, emu.alloc_bytes(struct.pack("<11I", 32, 16, 1, 1, 87, 1, 0, 0, 0x20, 0, 0)), 0, out)
    texture = emu.ptr(out)
    for create, size, expected in ((device.CreateRenderTargetView, 20, (87, 4, 0, 0)),
                                   (device.CreateShaderResourceView, 24, (87, 4, 0, 1))):
        assert create(emu, texture, 0, out) == 0
        view = standin.objects(emu)[emu.ptr(out)]
        view.GetDesc(emu, out)
        assert struct.unpack("<4I", emu.read(out, 16)) == expected and len(view.description) == size
        view.GetResource(emu, out)
        assert emu.ptr(out) == texture
    assert standin.objects(emu)[texture].refs == 5


def test_private_data_holds_a_reference_to_an_interface(emu):
    device = directx.D3D11Device(emu, 0xA100, 0)
    side, kept = directx.DXGIDevice(emu, device), directx.D3D11Device(emu, 0xA100, 0)
    guid, size, out = emu.alloc_bytes(b"G" * 16), emu.alloc_bytes(struct.pack("<I", 8)), emu.alloc(8)
    assert side.GetPrivateData(emu, guid, size, out) == directx.DXGI_ERROR_NOT_FOUND
    side.SetPrivateDataInterface(emu, guid, kept.address)
    emu.put_u32(size, 8)
    assert side.GetPrivateData(emu, guid, size, out) == 0 and emu.ptr(out) == kept.address and kept.refs == 3
    side.SetPrivateDataInterface(emu, guid, 0)
    assert kept.refs == 2


def test_gdi_plus_reads_its_input_by_the_machine_s_pointer_size(emu):
    start = directx.FAKE_MODULES["GDIPLUS.DLL"]["GdiplusStartup"][0]
    token, given, hooks = emu.alloc(8), emu.alloc(32), emu.alloc(16)
    emu.put("IPii", given, 2, 0, 1, 0)  # with no background thread
    assert start(emu, token, given, 0) == 2  # InvalidParameter: the hooks have nowhere to go
    assert start(emu, token, given, hooks) == 0 and all(emu.pointers(hooks, 2))


def test_the_w_functions_take_wide_strings(emu):
    atom = call(emu, "SetPropW", 1, text(emu, "Name"), 7)
    assert call(emu, "GetPropA", 1, emu.alloc_bytes(b"Name\0")) == (7 if atom else 0)


def test_wsprintf_reads_an_argument_from_each_pointer_sized_slot(emu):
    out, narrow = emu.alloc(64), lambda value: emu.alloc_bytes(value + b"\0")
    high = 0xDEADBEEF00000000 if emu.pointer_size == 8 else 0  # what is left over in an int's slot
    for name, fmt, string, decode in (("wsprintfA", narrow(b"%d %s %04X"), narrow(b"five"), "cp1252"),
                                      ("wsprintfW", text(emu, "%d %s %04X"), text(emu, "five"), "utf-16-le")):
        arguments = emu.alloc_bytes(emu.arch.pack(out, fmt, high | 0xFFFFFFFF, string, high | 0xAB))
        assert call(emu, name, arguments) == 12
        assert emu.read(out, 26).decode(decode, "replace").startswith("-1 five 00AB\0")


def test_format_message_reads_its_arguments_and_gives_a_buffer_it_allocated(emu):
    narrow = lambda value: emu.alloc_bytes(value.encode("cp1252") + b"\0")
    high = 0xDEADBEEF00000000 if emu.pointer_size == 8 else 0  # what is left over in an int's slot
    for name, string, decode in (("FormatMessageA", narrow, "cp1252"),
                                 ("FormatMessageW", lambda value: text(emu, value), "utf-16-le")):
        array = emu.alloc_bytes(emu.arch.pack(string("page"), high | 0xAB))
        arguments = emu.alloc_bytes(emu.arch.pack(array))  # a pointer to a va_list
        out = emu.alloc_bytes(b"\xFF" * 8)
        message, expected = string("%2!04X!: %1%n100%%%0 more"), "00AB: page\r\n100%"
        assert call(emu, name, 0x500, message, 0, 0, out, 0, arguments) == len(expected)
        assert emu.read(emu.ptr(out), len(expected.encode(decode))).decode(decode) == expected
        buf = emu.alloc(64)
        assert call(emu, name, 0x2400, message, 0, 0, buf, len(expected) + 1, array) == len(expected)
        assert emu.read(buf, len(expected.encode(decode))).decode(decode) == expected
        assert call(emu, name, 0x2400, message, 0, 0, buf, len(expected), array) == 0 and emu.last_error == 122


def test_a_fail_fast_exception_ends_the_process_with_the_record_s_code(emu):
    emu.uc.reg_write(emu.arch.sp, emu.alloc(16))
    for record, code in ((emu.alloc_bytes(struct.pack("<I", 0x80040813) + bytes(0x94)), 0x80040813), (0, 0xC0000602)):
        with pytest.raises(EmuError, match=f"fail fast exception 0x{code:08X}"):
            call(emu, "RaiseFailFastException", record, 0, 1)
        assert emu.exit_code == code


def test_strings_compare_by_code_units(emu):
    compare = lambda a, b, ignore=0: call(emu, "CompareStringOrdinal", text(emu, a), 0xFFFFFFFF, text(emu, b), len(b), ignore)
    assert [compare("a", "B"), compare("a", "B", 1), compare("a", "A", 1), compare("b", "A")] == [3, 1, 2, 3]


def test_the_user_has_no_saved_credentials(emu):
    out = emu.alloc_bytes(b"\xFF" * 8)
    assert call(emu, "CredEnumerateW", 0, 0, out, out) == 0 and emu.last_error == 1168 and emu.ptr(out) == 0


def test_shlwapi_s_wide_functions_follow_the_ansi_ones_rules(emu):
    shell = shlwapi.FAKE_MODULES["SHLWAPI.DLL"]
    wide = lambda p: shlwapi._wide(emu, p)
    run = lambda name, *args: shell[name][0](emu, *args)
    path = text(emu, "C:\\Päth\\Ωfile.pst")
    assert wide(run("PathFindFileNameW", path)) == "Ωfile.pst"
    assert run("PathRemoveFileSpecW", path) == 1 and wide(path) == "C:\\Päth"
    run("PathStripPathW", path)
    assert wide(path) == "Päth"
    slash = text(emu, "C:\\Päth\\")
    assert run("PathRemoveBackslashW", slash) == slash + 14 and wide(slash) == "C:\\Päth"
    assert [run("PathIsNetworkPathW", text(emu, p)) for p in ("\\\\server\\share", "C:\\a", "")] == [1, 0, 0]
    assert run("StrChrW", slash, ord("ä")) == slash + 8 and run("StrChrW", slash, ord("z")) == 0
    copy = run("StrDupW", slash)
    assert copy != slash and wide(copy) == "C:\\Päth" and emu.cstr(run("StrDupA", emu.alloc_bytes(b"ab\0"))) == b"ab"
    out = emu.alloc(16)
    number = lambda value, flags: (run("StrToIntExA", emu.alloc_bytes(value + b"\0"), flags, out), emu.u32(out))
    assert [number(b" -2", 0), number(b"0x1F", 1), number(b"0x1F", 0), number(b"x", 0)[0]] == [
        (1, 0xFFFFFFFE), (1, 31), (1, 0), 0]
    arguments = lambda size: emu.alloc_bytes(emu.arch.pack(out, size, text(emu, "%d!"), 123))
    assert run("wnsprintfW", arguments(5)) == 4 and wide(out) == "123!"
    assert run("wnsprintfW", arguments(4)) == 0xFFFFFFFF and wide(out) == "123"


def test_a_read_with_an_overlapped_starts_at_its_offset(emu):
    emu.files["C:\\A.BIN"] = bytearray(range(100))
    handle = call(emu, "CreateFileW", text(emu, "C:\\A.BIN"), 0x80000000, 0, 0, 3, 0, 0) & 0xFFFFFFFF
    event = call(emu, "CreateEventA", 0, 1, 0, 0)
    out, overlapped = emu.alloc(8), emu.alloc(32)
    emu.put("PPIIP", overlapped, 0, 0, 40, 0, event)
    assert call(emu, "ReadFile", handle, out, 8, 0, overlapped) == 1
    assert emu.read(out, 8) == bytes(range(40, 48)) and emu.unpack("PP", overlapped) == (0, 8)
    moved = emu.alloc(4)
    assert call(emu, "GetOverlappedResult", handle, overlapped, moved, 0) == 1 and emu.u32(moved) == 8
    assert call(emu, "WaitForSingleObject", event, 0) == 0  # the read set it


def test_a_storage_describes_itself_in_the_machine_s_layout(emu):
    """The mode is at 40 in a 32-bit STATSTG and at 48 in a 64-bit one; IEnumSTATSTG gives them one after another."""
    out, stat = emu.alloc_bytes(b"\xFF" * 8), emu.alloc(200)
    share_exclusive_write = 0x1012
    assert call(emu, "StgCreateDocfile", text(emu, "C:\\A.MSG"), share_exclusive_write, 0, out) == 0
    storage = emu.ptr(out)
    for name in ("A", "B"):
        assert emu.vcall(storage, 3, text(emu, name), 0x12, 0, 0, out) == 0  # CreateStream
    assert emu.vcall(storage, 17, stat, 1) == 0  # Stat
    mode = {4: 40, 8: 48}[emu.pointer_size]
    assert emu.u32(stat + emu.pointer_size) == 1 and emu.u32(stat + mode) & 0x12 == 0x12  # STGTY_STORAGE
    assert emu.vcall(storage, 11, 0, 0, 0, out) == 0  # EnumElements
    assert emu.vcall(emu.ptr(out), 3, 2, stat, 0) == 0  # Next
    size = {4: 72, 8: 80}[emu.pointer_size]
    assert [shlwapi._wide(emu, emu.ptr(stat + size * i)) for i in range(2)] == ["A", "B"]


def test_a_stream_and_lock_bytes_take_64_bit_numbers(emu):
    """In two arguments from a 32-bit program, and in one from a 64-bit one."""
    quad, out, moved = emu.arch.quad, emu.alloc(8), emu.alloc(8)
    data, buffer = emu.alloc_bytes(b"0123456789"), emu.alloc(16)
    assert call(emu, "CreateStreamOnHGlobal", 0, 1, out) == 0
    stream = emu.ptr(out)
    assert emu.vcall(stream, 4, data, 10, 0) == 0  # Write
    assert emu.vcall(stream, 5, *quad(0xFFFFFFFFFFFFFFFD), 2, moved) == 0  # Seek, 3 before the end
    assert struct.unpack("<Q", emu.read(moved, 8)) == (7,)
    assert emu.vcall(stream, 6, *quad(9)) == 0  # SetSize
    assert emu.vcall(stream, 3, buffer, 16, moved) in (0, S_FALSE) and emu.read(buffer, emu.u32(moved)) == b"78"
    assert call(emu, "CreateILockBytesOnHGlobal", 0, 1, out) == 0
    lock = emu.ptr(out)
    assert emu.vcall(lock, 4, *quad(2), data, 10, moved) == 0 and emu.u32(moved) == 10  # WriteAt
    assert emu.vcall(lock, 3, *quad(4), buffer, 3, moved) == 0 and emu.read(buffer, 3) == b"234"  # ReadAt


def test_the_process_heap_is_below_a_program_that_covers_its_usual_address():
    """Outlook 2013's image is 17 MB from 0x400000."""
    emu = Emulator(data=image(winapi.PROCESS_HEAP, dll=False))
    assert call(emu, "GetProcessHeap") == winapi.PROCESS_HEAP_LOW
    assert emu.ptr(PEB_BASE + emu.arch.peb_heap) == winapi.PROCESS_HEAP_LOW
    assert emu.read(winapi.PROCESS_HEAP_LOW, 4) == bytes(4)
    assert call(Emulator(), "GetProcessHeap") == winapi.PROCESS_HEAP


def test_a_function_a_program_writes_over_runs_the_program_s_code():
    """Office 2013's MSO.DLL puts a jump at the start of SetUnhandledExceptionFilter."""
    emu = Emulator()
    calls = []
    function = emu.add_stub("KERNEL32.dll", "Patched", lambda emu, argument: calls.append(argument) or 7, 1)
    emu.add_stub("KERNEL32.dll", "After", lambda emu: 0, 0)
    assert emu.call(function, 1) == 7
    old = emu.alloc(4)
    assert call(emu, "VirtualProtect", function, 5, 0x40, old) == 1
    assert emu.call(function, 2) == 7 and calls == [1, 2]  # writable, and not written to
    mine = emu.alloc_bytes(bytes.fromhex("b82a000000c20400"))  # mov eax, 42; ret 4
    emu.write(function, b"\xe9" + struct.pack("<i", mine - function - 5))
    emu.drop_code(function, function + 5)
    assert emu.call(function, 3) == 42 and calls == [1, 2]


def test_a_program_s_place_in_the_shutdown_order_is_kept(emu):
    level, flags = emu.alloc(4), emu.alloc(4)
    assert call(emu, "GetProcessShutdownParameters", level, flags) == 1
    assert (emu.u32(level), emu.u32(flags)) == (0x280, 0)
    assert call(emu, "SetProcessShutdownParameters", 0x3FF, 1) == 1
    assert call(emu, "GetProcessShutdownParameters", level, flags) == 1
    assert (emu.u32(level), emu.u32(flags)) == (0x3FF, 1)


def test_clipboard_listeners_hear_of_a_change_when_the_clipboard_closes(emu):
    windows = user32._state(emu)["windows"]
    windows[0x20010] = windows[0x20020] = None
    queue = user32._state(emu)["queue"]
    assert call(emu, "AddClipboardFormatListener", 0x20010) == 1
    assert call(emu, "AddClipboardFormatListener", 0x20010) == 0 and emu.last_error == 87
    assert call(emu, "AddClipboardFormatListener", 0x20099) == 0 and emu.last_error == 1400
    assert call(emu, "AddClipboardFormatListener", 0x20020) == 1
    assert call(emu, "RemoveClipboardFormatListener", 0x20020) == 1
    assert call(emu, "RemoveClipboardFormatListener", 0x20020) == 0
    call(emu, "OpenClipboard", 0)
    call(emu, "CloseClipboard")
    assert not queue  # nothing changed
    call(emu, "OpenClipboard", 0)
    call(emu, "EmptyClipboard")
    assert not queue
    call(emu, "CloseClipboard")
    assert [tuple(message[:4]) for message in queue] == [(0x20010, 0x31D, 0, 0)]


def test_a_server_s_classes_are_suspended_when_its_last_reference_goes():
    emu = Emulator()
    winapi.report_windows(emu, winapi.WIN7_SP1)
    methods = [emu.add_stub("test", f"Method{i}", lambda emu, *a: 1, n) for i, n in enumerate((3, 1, 1))]
    unknown = emu.alloc_bytes(struct.pack("<I", emu.alloc_bytes(struct.pack("<3I", *methods))))
    clsid = com.guid_bytes("{0006F033-0000-0000-C000-000000000046}")
    com.register(emu, clsid, unknown, com.CLSCTX_LOCAL_SERVER, com.REGCLS_SUSPENDED)
    assert com._registered(emu, clsid) is None
    assert call(emu, "CoResumeClassObjects") == 0 and com._registered(emu, clsid)["object"] == unknown
    assert [call(emu, "CoAddRefServerProcess"), call(emu, "CoAddRefServerProcess")] == [1, 2]
    assert call(emu, "CoReleaseServerProcess") == 1 and com._registered(emu, clsid)
    assert call(emu, "CoReleaseServerProcess") == 0 and com._registered(emu, clsid) is None
