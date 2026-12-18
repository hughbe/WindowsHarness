"""A machine that reports Windows 95 (winapi.report_windows with WIN95): the version calls, the W functions Windows 95
only has as stubs, what GetProcAddress doesn't find there, its time zones' key, the password cache (mpr.py), the
RPC calls its OLE32 makes (rpcrt4.py), and Outlook 97 as setup installs it on Windows 95 (outlook97.py)."""

import struct

import pytest

from windowsharness import mpr, processes, registry, rpcrt4, threads, user32, winapi
from windowsharness.emu import Emulator


@pytest.fixture
def emu():
    emu = Emulator()
    winapi.report_windows(emu, winapi.WIN95)
    return emu


def handler(emu, name):
    return emu.handlers[name][0]


# ----- the version ----------------------------------------------------------------------------------------------


def test_get_version_has_the_top_bits_set_and_no_build(emu):
    assert handler(emu, "GetVersion")(emu) == 0xC0000004
    assert handler(Emulator(), "GetVersion")(Emulator()) == 0x05650004  # NT 4.0: build 1381 in the high word


def test_get_version_ex_gives_the_windows_platform_and_the_version_in_the_build_number(emu):
    info = emu.alloc(148)
    emu.put_u32(info, 148)
    assert handler(emu, "GetVersionExA")(emu, info) == 1
    major, minor, build, platform = struct.unpack("<IIII", emu.read(info + 4, 16))
    assert (major, minor, build, platform) == (4, 0, 0x040003B6, winapi.VER_PLATFORM_WIN32_WINDOWS)
    assert emu.read(info + 20, 1) == b"\0"  # no service pack


def test_get_version_ex_has_no_osversioninfoex_on_windows_95(emu):
    info = emu.alloc(156)
    emu.put_u32(info, 156)
    assert handler(emu, "GetVersionExA")(emu, info) == 0 and emu.last_error == winapi.ERROR_INSUFFICIENT_BUFFER


def test_nt_keeps_its_platform():
    nt = Emulator()
    info = nt.alloc(156)
    nt.put_u32(info, 156)
    assert handler(nt, "GetVersionExA")(nt, info) == 1
    assert struct.unpack("<IIII", nt.read(info + 4, 16)) == (4, 0, 1381, winapi.VER_PLATFORM_WIN32_NT)
    assert not winapi.is_windows95(nt)


# ----- Unicode functions ----------------------------------------------------------------------------------------


def test_w_functions_windows_95_lacks_are_stubs_that_fail(emu):
    out = emu.alloc(64)
    assert handler(emu, "GetLocaleInfoW")(emu, 0x400, 1, out, 32) == 0
    assert emu.last_error == winapi.ERROR_CALL_NOT_IMPLEMENTED
    assert handler(emu, "GetEnvironmentStringsW")(emu) == 0
    assert handler(emu, "PeekMessageW")(emu, out, 0, 0, 0, 0) == 0
    assert handler(emu, "CreateFileW")(emu, out, 0, 0, 0, 3, 0, 0) == 0xFFFFFFFF
    assert handler(emu, "RegOpenKeyExW")(emu, 0x80000002, out, 0, 0, out) == winapi.ERROR_CALL_NOT_IMPLEMENTED
    assert ("Windows95Stub", "GetLocaleInfoW") in emu.events


def test_the_w_functions_windows_95_implements_still_work(emu):
    text = emu.alloc_bytes("abc".encode("utf-16-le") + b"\0\0")
    assert handler(emu, "lstrlenW")(emu, text) == 3
    assert not getattr(handler(emu, "GetTextExtentPoint32W"), "windows95_stub", False)
    # other DLLs' W functions are not KERNEL32's, USER32's, GDI32's or ADVAPI32's
    assert not getattr(handler(emu, "RpcStringBindingComposeW"), "windows95_stub", False)
    assert not getattr(handler(emu, "ShellExecuteW"), "windows95_stub", False)


def test_nt_s_w_functions_are_left_alone():
    nt = Emulator()
    assert not getattr(handler(nt, "GetLocaleInfoW"), "windows95_stub", False)


def test_get_proc_address_finds_no_function_windows_95_lacks(emu):
    kernel32 = winapi.system_module_handle("KERNEL32.DLL")
    name = emu.alloc_bytes(b"GetFileAttributesExW\0")
    assert winapi.GetProcAddress(emu, kernel32, name) == 0 and emu.last_error == winapi.ERROR_PROC_NOT_FOUND
    nt = Emulator()
    assert winapi.GetProcAddress(nt, kernel32, nt.alloc_bytes(b"GetFileAttributesExW\0")) != 0


# ----- time zones -----------------------------------------------------------------------------------------------


def test_time_zones_are_under_windows_own_key(emu):
    winapi.install_time_zones(emu)
    keys = [k[1] for k in registry.table(emu) if k[1].lower().startswith(winapi.TIME_ZONES_95.lower() + "\\")]
    assert keys and not any(k[1].startswith(winapi.TIME_ZONES + "\\") for k in registry.table(emu))


# ----- the password cache ---------------------------------------------------------------------------------------


def test_a_cached_password_is_found_enumerated_and_removed(emu):
    resource, password = emu.alloc_bytes(b"MAPI:profile"), emu.alloc_bytes(b"secret")
    assert mpr.WNetCachePassword(emu, resource, 12, password, 6, 6, 0) == mpr.WN_SUCCESS
    out, size = emu.alloc(16), emu.alloc_bytes(struct.pack("<H", 16))
    assert mpr.WNetGetCachedPassword(emu, resource, 12, out, size, 6) == mpr.WN_SUCCESS
    assert emu.read(out, 6) == b"secret" and emu.u16(size) == 6
    assert mpr.WNetGetCachedPassword(emu, resource, 12, out, size, 7) == mpr.WN_CANCEL  # another type
    small = emu.alloc_bytes(struct.pack("<H", 2))
    assert mpr.WNetGetCachedPassword(emu, resource, 12, out, small, 6) == mpr.WN_CANCEL and emu.u16(small) == 6
    seen = []

    def callback(emu, entry, param):
        size, n_resource, n_password, _, kind = struct.unpack("<HHHBB", emu.read(entry, 8))
        seen.append((emu.read(entry + 8, n_resource), emu.read(entry + 8 + n_resource, n_password), kind, param))
        return 1
    proc = emu.add_stub("TEST", "EnumPasswords", callback, 2)
    assert mpr.WNetEnumCachedPasswords(emu, emu.alloc_bytes(b"MAPI"), 4, 6, proc, 9) == mpr.WN_SUCCESS
    assert seen == [(b"MAPI:profile", b"secret", 6, 9)]
    assert mpr.WNetRemoveCachedPassword(emu, resource, 12, 6) == mpr.WN_SUCCESS
    assert mpr.WNetRemoveCachedPassword(emu, resource, 12, 6) == mpr.WN_ACCESS_DENIED


# ----- RPC ------------------------------------------------------------------------------------------------------


def _w(emu, text):
    return emu.alloc_bytes(text.encode("utf-16-le") + b"\0\0")


def _read_w(emu, p):
    from windowsharness.mapi import _wstr

    return _wstr(emu, p)


def test_mswmsg_is_windows_95_s_and_string_bindings_compose_and_parse(emu):
    out = emu.alloc(4)
    assert rpcrt4.RpcStringBindingComposeW(emu, 0, _w(emu, "mswmsg"), 0, _w(emu, "SCM"), 0, out) == 0
    assert _read_w(emu, emu.u32(out)) == "mswmsg:[SCM]"
    text = emu.u32(out)
    handle = emu.alloc(4)
    assert rpcrt4.RpcBindingFromStringBindingW(emu, text, handle) == 0
    nt = Emulator()
    assert rpcrt4.RpcBindingFromStringBindingW(nt, _w(nt, "mswmsg:[SCM]"), nt.alloc(4)) \
        == rpcrt4.RPC_S_PROTSEQ_NOT_SUPPORTED  # NT's RPC has no mswmsg
    parts = [emu.alloc(4) for _ in range(5)]
    assert rpcrt4.RpcStringBindingParseW(emu, _w(emu, "mswmsg:host[OLE1,opt]"), *parts) == 0
    assert [_read_w(emu, emu.u32(p)) for p in parts] == ["", "mswmsg", "host", "OLE1", "opt"]


def test_a_program_listens_on_an_endpoint_and_lists_its_bindings(emu):
    protseq, endpoint = _w(emu, "mswmsg"), _w(emu, "OLE00000001")
    assert rpcrt4.RpcServerListen(emu, 1, 10, 1) == rpcrt4.RPC_S_NO_PROTSEQS_REGISTERED
    assert rpcrt4.RpcServerUseProtseqEpW(emu, protseq, 10, endpoint, 0) == 0
    interface = emu.alloc(68)
    emu.write(interface + 4, bytes(range(16)) + struct.pack("<HH", 1, 0))
    assert rpcrt4.RpcServerRegisterIf(emu, interface, 0, 0) == 0
    assert rpcrt4.RpcMgmtIsServerListening(emu, 0) == rpcrt4.RPC_S_NOT_LISTENING
    assert rpcrt4.RpcServerListen(emu, 1, 10, 1) == 0
    assert rpcrt4.RpcServerListen(emu, 1, 10, 1) == rpcrt4.RPC_S_ALREADY_LISTENING
    assert rpcrt4.RpcMgmtIsServerListening(emu, 0) == 0
    out = emu.alloc(4)
    assert rpcrt4.RpcServerInqBindings(emu, out) == 0
    vector = emu.u32(out)
    assert emu.u32(vector) == 1
    text = emu.alloc(4)
    assert rpcrt4.RpcBindingToStringBindingW(emu, emu.u32(vector + 4), text) == 0
    assert _read_w(emu, emu.u32(text)) == "mswmsg:[OLE00000001]"
    assert rpcrt4.RpcBindingVectorFree(emu, out) == 0 and emu.u32(out) == 0
    assert rpcrt4.RpcMgmtStopServerListening(emu, 0) == 0 and rpcrt4.RpcMgmtWaitServerListen(emu) == 0
    assert rpcrt4.RpcServerUnregisterIf(emu, interface, 0, 0) == 0
    assert rpcrt4.RpcServerUnregisterIf(emu, interface, 0, 0) == rpcrt4.RPC_S_UNKNOWN_IF_SERVER


def test_two_programs_cannot_have_one_endpoint(emu):
    protseq, endpoint = _w(emu, "mswmsg"), _w(emu, "SCM")
    assert rpcrt4.RpcServerUseProtseqEpW(emu, protseq, 10, endpoint, 0) == 0
    rpcrt4._endpoints(emu)[("mswmsg", "scm")] = 2  # another process has it
    assert rpcrt4.RpcServerUseProtseqEpW(emu, protseq, 10, endpoint, 0) == rpcrt4.RPC_S_DUPLICATE_ENDPOINT
    assert rpcrt4.I_RpcServerUnregisterEndpointW(emu, protseq, endpoint) == 0
    assert rpcrt4.RpcServerUseProtseqEpW(emu, protseq, 10, endpoint, 0) == 0


def test_each_thread_has_one_hidden_rpc_window(emu):
    out = emu.alloc(4)
    assert rpcrt4.I_RpcGetThreadWindowHandle(emu, out) == 0
    hwnd = emu.u32(out)
    win = user32.windows(emu)[hwnd]
    assert not win.visible and win.cls.name == rpcrt4.RPC_WINDOW_CLASS == "" and win.style == 0
    assert rpcrt4.I_RpcGetThreadWindowHandle(emu, out) == 0 and emu.u32(out) == hwnd


# ----- USER32 ---------------------------------------------------------------------------------------------------


def test_no_shell_window_runs(emu):
    assert user32.GetShellWindow(emu) == 0


def test_in_send_message_is_true_only_for_a_message_another_process_sent(emu):
    assert user32.InSendMessage(emu) == 0 and user32.ReplyMessage(emu, 5) == 0
    emu.state.setdefault("sent_from_other_thread", {})[threads.current_id(emu)] = 1
    assert user32.InSendMessage(emu) == 1 and user32.ReplyMessage(emu, 5) == 1


# ----- processes and Outlook's install --------------------------------------------------------------------------


def test_a_started_process_reports_the_machine_s_windows(emu):
    from test_processes import CHILD, CHILD_DATA, IMPORTS_USED, make_program

    emu.files["C:\\WINDOWS\\CHILD.EXE"] = bytearray(make_program(CHILD, IMPORTS_USED, CHILD_DATA))
    emu.programs = {"CHILD.EXE"}
    emu.system_directory = "C:\\WINDOWS\\SYSTEM"
    processes.create(emu, "C:\\WINDOWS\\CHILD.EXE", "CHILD.EXE")
    child = processes.processes(emu)[2]
    assert winapi.is_windows95(child) and child.system_directory == "C:\\WINDOWS\\SYSTEM"
    assert getattr(handler(child, "GetLocaleInfoW"), "windows95_stub", False)


def test_outlook_97_on_windows_95_gets_the_win95_copies_and_the_cd_s_ole32():
    from windowsharness import outlook97

    emu = Emulator()
    winapi.report_windows(emu, winapi.WIN95)
    assert outlook97.installed_copy(emu, "MAPI32.DLL") == "MAPI3295.DLL"
    assert outlook97.installed_copy(emu, "EMSUIX32.DLL") == "EMSUIX32.DLL"
    assert outlook97.installed_copy(emu, "CONTAB32.DLL") == "CONTAB32.DLL"
    assert {"OLE32.DLL", "MSVCRT20.DLL"} <= set(outlook97.cd_libraries(emu))
    nt = Emulator()
    assert outlook97.installed_copy(nt, "MAPI32.DLL") == "MAPI32.DLL"
    assert outlook97.installed_copy(nt, "EMSUIX32.DLL") == "EMSUIX32NT.DLL"
    assert "OLE32.DLL" not in outlook97.cd_libraries(nt)


# ----- a full disk ----------------------------------------------------------------------------------------------


def _full_disk_write(emu):
    from windowsharness import filesystem

    emu.files["C:\\FULL.TXT"] = bytearray(b"x" * 100)
    filesystem.set_free_space(emu, 0)
    handle = winapi.new_handle(emu)
    emu.handles[handle] = ["C:\\FULL.TXT", 100]
    written = emu.alloc(4)
    emu.last_error = 0
    data = emu.alloc_bytes(b"y" * filesystem.CLUSTER)
    return handler(emu, "WriteFile")(emu, handle, data, filesystem.CLUSTER, written, 0), emu.u32(written)


def test_windows_95_writes_what_fits_on_a_full_disk_and_succeeds_with_the_shorter_count(emu):
    from windowsharness import filesystem

    assert _full_disk_write(emu) == (1, filesystem.CLUSTER - 100)  # the rest of the file's one cluster
    assert len(emu.files["C:\\FULL.TXT"]) == filesystem.CLUSTER and emu.last_error == 0


def test_nt_fails_the_whole_write_on_a_full_disk():
    from windowsharness import filesystem

    nt = Emulator()
    assert _full_disk_write(nt) == (0, 0) and nt.last_error == filesystem.ERROR_DISK_FULL
    assert len(nt.files["C:\\FULL.TXT"]) == 100


def test_the_file_functions_take_ansi_names(emu):
    assert handler(emu, "AreFileApisANSI")(emu) == 1


# ----- the registry ---------------------------------------------------------------------------------------------


HKCU = 0x80000001


def _key_with_a_subkey(emu):
    out = emu.alloc(4)
    assert handler(emu, "RegCreateKeyA")(emu, HKCU, emu.alloc_bytes(b"Software\\W95\\Sub\0"),
                                         out) == 0
    return emu.alloc_bytes(b"Software\\W95\0")


def test_reg_delete_key_on_windows_95_deletes_the_subkeys_too(emu):
    name = _key_with_a_subkey(emu)
    assert handler(emu, "RegDeleteKeyA")(emu, HKCU, name) == 0
    out = emu.alloc(4)
    assert handler(emu, "RegOpenKeyA")(emu, HKCU, emu.alloc_bytes(b"Software\\W95\\Sub\0"),
                                       out) == registry.ERROR_FILE_NOT_FOUND


def test_reg_delete_key_on_nt_refuses_a_key_with_subkeys():
    nt = Emulator()
    name = _key_with_a_subkey(nt)
    assert handler(nt, "RegDeleteKeyA")(nt, HKCU, name) == registry.ERROR_ACCESS_DENIED


# ----- the shared heap ------------------------------------------------------------------------------------------


def test_a_shared_heap_s_blocks_are_seen_by_every_process(emu):
    from test_processes import CHILD, CHILD_DATA, IMPORTS_USED, make_program

    heap = handler(emu, "HeapCreate")(emu, winapi.HEAP_SHARED, 0, 0)
    assert heap == winapi.SYSTEM_HEAP and handler(emu, "HeapCreate")(emu, 0, 0, 0) == winapi.PROCESS_HEAP
    block = handler(emu, "HeapAlloc")(emu, heap, 0, 12)
    assert winapi.SYSTEM_HEAP <= block < winapi.SYSTEM_HEAP + winapi.SYSTEM_HEAP_SIZE
    assert handler(emu, "HeapSize")(emu, heap, 0, block) == 12
    emu.write(block, b"shared")
    emu.files["C:\\WINDOWS\\CHILD.EXE"] = bytearray(make_program(CHILD, IMPORTS_USED, CHILD_DATA))
    emu.programs = {"CHILD.EXE"}
    processes.create(emu, "C:\\WINDOWS\\CHILD.EXE", "CHILD.EXE")
    child = processes.processes(emu)[2]
    assert child.read(block, 6) == b"shared"  # the same memory, at the same address, before the child asks for it
    assert handler(child, "HeapCreate")(child, winapi.HEAP_SHARED, 0, 0) == heap
    other = handler(child, "HeapAlloc")(child, heap, 0, 4)
    assert other != block and handler(emu, "HeapSize")(emu, heap, 0, other) == 4
    grown = handler(emu, "HeapReAlloc")(emu, heap, 0, block, 100)
    assert grown != block and emu.read(grown, 6) == b"shared"
    assert handler(emu, "HeapFree")(emu, heap, 0, grown) == 1 and handler(emu, "HeapFree")(emu, heap, 0, grown) == 0


def test_nt_has_no_shared_heap():
    nt = Emulator()
    assert handler(nt, "HeapCreate")(nt, winapi.HEAP_SHARED, 0, 0) == winapi.PROCESS_HEAP



# ----- shared sections ------------------------------------------------------------------------------------------


def _shared_section_dll(tmp_path) -> str:
    """test_processes' program, moved to 0x30000000 with its one section marked IMAGE_SCN_MEM_SHARED."""
    from test_processes import CHILD, CHILD_DATA, IMPORTS_USED, make_program

    image = bytearray(make_program(CHILD, IMPORTS_USED, CHILD_DATA))
    struct.pack_into("<I", image, 0x74, 0x30000000)  # OptionalHeader.ImageBase
    struct.pack_into("<I", image, 0x15C, 0xF0000060)  # the section's Characteristics, with 0x10000000
    path = tmp_path / "SHARED.DLL"
    path.write_bytes(bytes(image))
    return str(path)


def _two_processes(emu):
    from test_processes import CHILD, CHILD_DATA, IMPORTS_USED, make_program

    emu.files["C:\\WINDOWS\\CHILD.EXE"] = bytearray(make_program(CHILD, IMPORTS_USED, CHILD_DATA))
    emu.programs = {"CHILD.EXE"}
    processes.create(emu, "C:\\WINDOWS\\CHILD.EXE", "CHILD.EXE")
    return processes.processes(emu)[2]


def test_a_shared_section_has_the_same_memory_in_every_process(emu, tmp_path):
    path = _shared_section_dll(tmp_path)
    child = _two_processes(emu)
    emu.load_module(path, ("SHARED",))
    emu.write(0x30001300, b"written")
    child.load_module(path, ("SHARED",))
    assert child.read(0x30001300, 7) == b"written"  # not the image's "Child r"
    child.write(0x30001310, b"back")
    assert emu.read(0x30001310, 4) == b"back"


def test_nt_keeps_a_shared_section_per_process_for_now(tmp_path):
    nt = Emulator()
    path = _shared_section_dll(tmp_path)
    child = _two_processes(nt)
    nt.load_module(path, ("SHARED",))
    nt.write(0x30001300, b"written")
    child.load_module(path, ("SHARED",))
    assert child.read(0x30001300, 9) == b"Child ran"


def test_get_open_clipboard_window_names_the_window_that_opened_it(emu):
    assert handler(emu, "GetOpenClipboardWindow")(emu) == 0
    assert handler(emu, "OpenClipboard")(emu, 0x10010) == 1
    assert handler(emu, "GetOpenClipboardWindow")(emu) == 0x10010
    assert handler(emu, "CloseClipboard")(emu) == 1
    assert handler(emu, "GetOpenClipboardWindow")(emu) == 0


def test_wsprintf_takes_a_wide_string_with_w_or_l_and_a_number_s_precision_as_its_digits(emu):
    from windowsharness import user32

    name = emu.alloc_bytes("mswmsg".encode("utf-16-le") + b"\0\0")
    fmt = emu.alloc_bytes(b"%ws:%ls[OLE%-08.8X]\0")
    args = emu.alloc_bytes(struct.pack("<3I", name, name, 1))
    out = emu.alloc(64)
    assert user32.wvsprintfA(emu, out, fmt, args) == 26
    assert emu.cstr(out) == b"mswmsg:mswmsg[OLE00000001]"
    fmt = emu.alloc_bytes(b"%.3d|%5.3d|%-6.2x|%hs\0")
    args = emu.alloc_bytes(struct.pack("<4I", 0xFFFFFFFB, 7, 10, emu.alloc_bytes(b"ansi\0")))
    user32.wvsprintfA(emu, out, fmt, args)
    assert emu.cstr(out) == b"-005|  007|0a    |ansi"


# ----- RPC calls to a program's own server ----------------------------------------------------------------------


def _listening_interface(emu, procedure):
    """A program that listens on mswmsg's OLE00000001 with one interface, whose one procedure is `procedure`."""
    assert rpcrt4.RpcServerUseProtseqEpW(emu, _w(emu, "mswmsg"), 10, _w(emu, "OLE00000001"), 0) == 0
    interface = emu.alloc(0x44)
    emu.write(interface, struct.pack("<I", 0x44) + bytes(range(16)) + struct.pack("<HH", 1, 0))
    table = emu.alloc(8)
    emu.write(table, struct.pack("<II", 1, emu.alloc_bytes(struct.pack("<I", emu.add_stub(
        "TEST", "s_procedure", procedure, 1)))))
    emu.put_u32(interface + 0x2C, table)
    assert rpcrt4.RpcServerRegisterIf(emu, interface, 0, 0) == 0
    assert rpcrt4.RpcServerListen(emu, 1, 10, 1) == 0
    bind = emu.alloc(4)
    assert rpcrt4.RpcBindingFromStringBindingW(emu, _w(emu, "mswmsg:[OLE00000001]"), bind) == 0
    return interface, emu.u32(bind)


def _reversing(emu, message):
    """A server stub: the reply is the request backwards, in a buffer from I_RpcGetBuffer."""
    request = emu.read(emu.u32(message + 8), emu.u32(message + 0x0C))
    assert emu.u32(message + 0x10) == 0 and emu.u32(message + 4) == 0x10  # ProcNum, NDR's data representation
    assert rpcrt4.I_RpcGetBuffer(emu, message) == 0
    emu.write(emu.u32(message + 8), bytes(reversed(request)))
    return 0


def test_a_call_to_an_endpoint_a_program_listens_on_runs_its_server_stub(emu):
    interface, bind = _listening_interface(emu, _reversing)
    # the thread that made the endpoint serves it (its window gets the call)
    assert rpcrt4._server(emu)["endpoint_threads"] == {("mswmsg", "ole00000001"): threads.current_id(emu)}
    assert rpcrt4.transact(emu, bind, interface, 0, b"hello") == b"olleh"
    with pytest.raises(rpcrt4.RpcFault) as fault:
        rpcrt4.transact(emu, bind, interface, 1, b"")
    assert fault.value.status == rpcrt4.RPC_S_PROCNUM_OUT_OF_RANGE
    other = emu.alloc(0x44)
    emu.write(other + 4, bytes(16) + struct.pack("<HH", 1, 0))
    with pytest.raises(rpcrt4.RpcFault) as fault:
        rpcrt4.transact(emu, bind, other, 0, b"")
    assert fault.value.status == rpcrt4.RPC_S_UNKNOWN_IF


def test_i_rpc_async_send_receive_puts_the_reply_in_the_message(emu):
    interface, bind = _listening_interface(emu, _reversing)
    assert rpcrt4.I_RpcBindingSetAsync(emu, bind, 0x1234) == 0
    assert rpcrt4.I_RpcBindingSetAsync(emu, 0x99, 0x1234) == rpcrt4.RPC_S_INVALID_BINDING
    message = emu.alloc(0x2C)
    emu.write(message, struct.pack("<IIIIIIII", bind, 0, emu.alloc_bytes(b"abc"), 3, 0x8000, 0, interface, 0))
    assert rpcrt4.I_RpcAsyncSendReceive(emu, message, 0) == 0
    assert emu.read(emu.u32(message + 8), emu.u32(message + 0x0C)) == b"cba"
    emu.put_u32(message + 0x10, 5)
    assert rpcrt4.I_RpcAsyncSendReceive(emu, message, 0) == rpcrt4.RPC_S_PROCNUM_OUT_OF_RANGE


def test_a_server_stub_reads_its_request_through_the_stub_message(emu):
    from windowsharness import ndr

    rpc_msg, msg, desc = emu.alloc(0x2C), emu.alloc(0x80), emu.alloc(0x40)
    emu.write(desc + 4, struct.pack("<II", 0x111, 0x222))  # pfnAllocate, pfnFree
    emu.write(rpc_msg, struct.pack("<IIII", 0x77, 0x10, 0x5000, 12))
    assert ndr.NdrServerInitializeNew(emu, rpc_msg, msg, desc) == 0
    fields = {name: emu.u32(msg + at) for name, at in (("RpcMsg", 0), ("Buffer", 4), ("BufferStart", 8),
                                                       ("BufferEnd", 0x0C), ("BufferLength", 0x14), ("IsClient", 0x20),
                                                       ("pfnAllocate", 0x48), ("pfnFree", 0x4C), ("StubDesc", 0x60))}
    assert fields == {"RpcMsg": rpc_msg, "Buffer": 0x5000, "BufferStart": 0x5000, "BufferEnd": 0x500C,
                      "BufferLength": 12, "IsClient": 0, "pfnAllocate": 0x111, "pfnFree": 0x222, "StubDesc": desc}


def test_ndr_map_comm_and_fault_status_sorts_a_status_into_one_of_the_two(emu):
    from windowsharness import ndr

    comm, fault = emu.alloc(4), emu.alloc(4)
    assert ndr.NdrMapCommAndFaultStatus(emu, 0, comm, fault, rpcrt4.RPC_S_SERVER_UNAVAILABLE) == 0
    assert (emu.u32(comm), emu.u32(fault)) == (rpcrt4.RPC_S_SERVER_UNAVAILABLE, 0)
    assert ndr.NdrMapCommAndFaultStatus(emu, 0, comm, fault, 0x80070005) == 0
    assert (emu.u32(comm), emu.u32(fault)) == (0, 0x80070005)


def test_a_server_context_handle_has_a_uuid_until_its_user_context_is_cleared(emu):
    fresh = rpcrt4.NDRSContextUnmarshall(emu, 0, 0x10)
    assert emu.read(fresh, 12) == bytes(12)
    emu.put_u32(fresh + rpcrt4.SCONTEXT_USER, 0xABC)
    wire = emu.alloc(20)
    rpcrt4.NDRSContextMarshall(emu, fresh, wire, 0)
    sent = emu.read(wire, 20)
    assert sent[:4] == bytes(4) and sent[4:] != bytes(16)
    assert rpcrt4.NDRSContextUnmarshall(emu, wire, 0x10) == fresh
    emu.put_u32(fresh + rpcrt4.SCONTEXT_USER, 0)  # the manager closed it
    rpcrt4.NDRSContextMarshall(emu, fresh, wire, 0)
    assert emu.read(wire, 20) == bytes(20)
    with pytest.raises(rpcrt4.RpcFault):
        rpcrt4.server_context_from_wire(emu, sent)


def test_a_small_varying_array_marshals_its_offset_length_and_elements(emu):
    from windowsharness import ndr

    # FC_SMVARRAY, alignment 0, 8 bytes, 8 elements of 1 byte, length_is a constant 3, FC_CHAR, FC_END
    types = emu.alloc_bytes(bytes([0x1F, 0, 8, 0, 8, 0, 1, 0, 0x48, 0, 3, 0, 0x02, 0x5B]))
    desc = emu.alloc(0x40)
    emu.put_u32(desc + 0x20, types)
    engine = ndr.Engine(emu, desc)
    assert engine.memory_size(0) == 8
    parts = engine.array(0)
    assert (parts["count"], parts["size"], parts["variance"], parts["element"]) == (8, 1, 8, ("base", 0x02))
    w = ndr.Writer()
    engine.marshal(w, 0, emu.alloc_bytes(b"abcdefgh"))
    assert bytes(w.data) == struct.pack("<II", 0, 3) + b"abc"
    out = emu.alloc(8)
    engine.unmarshal(ndr.Reader(bytes(w.data)), 0, out)
    assert emu.read(out, 3) == b"abc"


def test_windows_registers_ole_automation_s_interfaces_with_their_proxy_classes():
    emu = Emulator()
    registry.install_windows_keys(emu)
    found = registry.table(emu)
    def default(key):
        values = found.get(registry._find(emu, (0x80000000, key)) or (0x80000000, key), {})
        return values.get("", (None, b""))[1].rstrip(b"\0").decode()
    assert default("Interface\\{00020400-0000-0000-C000-000000000046}\\ProxyStubClsid32") \
        == "{00020420-0000-0000-C000-000000000046}"
    assert default("Interface\\{00020400-0000-0000-C000-000000000046}\\NumMethods") == "7"


def test_a_server_stub_marshals_a_context_handle_at_its_reply_s_buffer(emu):
    from windowsharness import ndr

    context = rpcrt4.NDRSContextUnmarshall(emu, 0, 0x10)
    emu.put_u32(context + rpcrt4.SCONTEXT_USER, 1)
    msg, reply = emu.alloc(0x80), emu.alloc(32)
    emu.put_u32(msg + 0x04, reply + 2)  # Buffer, past a short; BufferStart is still the request's
    emu.put_u32(msg + 0x08, reply + 0x1000)
    assert ndr.NdrServerContextMarshall(emu, msg, context, 0) == 0
    assert emu.u32(msg + 0x04) == reply + 24
    assert rpcrt4.NDRSContextUnmarshall(emu, reply + 4, 0x10) == context


def test_a_server_stub_marshals_its_reply_aligned_by_the_reply_buffer_s_address(emu):
    from windowsharness import ndr

    msg, reply = emu.alloc(0x80), emu.alloc(32)
    emu.put_u32(msg + 0x04, reply + 1)  # Buffer, after one byte; BufferStart is still the request's
    emu.put_u32(msg + 0x08, reply + 0x1000)
    emu.put_u32(msg + 0x60, emu.alloc(0x40))  # StubDesc
    emu.put_u32(msg, emu.alloc(0x2C))  # RpcMsg
    ndr._marshalling(emu, msg, lambda engine, w: (w.align(4), w.u32(0x11223344)))
    assert emu.read(reply + 4, 4) == struct.pack("<I", 0x11223344) and emu.u32(msg + 0x04) == reply + 8
