"""What Office 2019 uses of Windows 10: the Windows Runtime, questions about the machine, and the network, which it
hasn't got. On a 32-bit and on a 64-bit machine."""

import struct

import pytest

from test_win7_libraries import text
from test_win64 import image
from windowsharness import directx, standin, threads, urlmon, winapi, winhttp, winrt
from windowsharness.emu import Emulator


@pytest.fixture(params=[32, 64])
def emu(request):
    emu = Emulator(data=image(0x140000000, dll=False)) if request.param == 64 else Emulator()
    winapi.report_windows(emu, winapi.WIN10)
    return emu


def call(emu, name: str, *args) -> int:
    return emu.handlers[name][0](emu, *args)


def wide(emu, address: int, count: int) -> str:
    return emu.read(address, 2 * count).decode("utf-16-le")


# ----- the Windows Runtime ----------------------------------------------------------------------------------------


def test_the_runtimes_api_sets_are_combase(emu):
    name = emu.alloc_bytes(b"api-ms-win-core-winrt-string-l1-1-0.dll\0")
    assert call(emu, "LoadLibraryA", name) == winapi._fake_module_handle("COMBASE.DLL") != 0
    winapi.report_windows(emu, winapi.WIN7_SP1)
    assert call(emu, "LoadLibraryA", name) == 0


def test_a_runtime_string_is_shared_until_its_last_reference_goes(emu):
    out, length = emu.alloc(8), emu.alloc(4)
    assert winrt.WindowsCreateString(emu, text(emu, "Rules"), 5, out) == 0
    string = emu.ptr(out)
    assert winrt.text(emu, string) == "Rules" and winrt.WindowsGetStringLen(emu, string) == 5
    assert wide(emu, winrt.WindowsGetStringRawBuffer(emu, string, length), 6) == "Rules\0" and emu.u32(length) == 5
    assert winrt.WindowsDuplicateString(emu, string, out) == 0 and emu.ptr(out) == string
    winrt.WindowsDeleteString(emu, string)
    assert string in emu.state["hstrings"]
    winrt.WindowsDeleteString(emu, string)
    assert string not in emu.state["hstrings"]


def test_the_empty_runtime_string_is_null(emu):
    out = emu.alloc(8)
    assert winrt.WindowsCreateString(emu, 0, 0, out) == 0 and emu.ptr(out) == 0
    assert winrt.WindowsIsStringEmpty(emu, 0) == 1 and winrt.WindowsGetStringLen(emu, 0) == 0
    assert wide(emu, winrt.WindowsGetStringRawBuffer(emu, 0, 0), 1) == "\0"


def test_a_string_reference_uses_the_callers_text_and_a_copy_does_not(emu):
    words, header, out = text(emu, "Mail"), emu.alloc(24), emu.alloc(8)
    assert winrt.WindowsCreateStringReference(emu, words, 3, header, out) == winrt.E_INVALIDARG  # no NUL after 3
    assert winrt.WindowsCreateStringReference(emu, words, 4, header, out) == 0 and emu.ptr(out) == header
    assert winrt.WindowsGetStringRawBuffer(emu, header, 0) == words
    assert winrt.WindowsDuplicateString(emu, header, out) == 0
    emu.write(words, "Fail".encode("utf-16-le"))
    assert (winrt.text(emu, header), winrt.text(emu, emu.ptr(out))) == ("Fail", "Mail")


def test_no_organisation_protects_the_machine(emu):
    name = winrt.new_string(emu, "Windows.Security.EnterpriseData.ProtectionPolicyManager")
    iid = emu.alloc_bytes(standin.INTERFACES["IProtectionPolicyManagerStatics2"][0])
    out, value = emu.alloc(8), emu.alloc_bytes(b"\xff")
    assert winrt.RoGetActivationFactory(emu, name, iid, out) == 0
    assert emu.vcall(emu.ptr(out), 14, value) == 0 and emu.read(value, 1) == b"\0"
    unknown = winrt.new_string(emu, "Windows.System.Profile.RetailInfo")
    assert winrt.RoGetActivationFactory(emu, unknown, iid, out) == winrt.REGDB_E_CLASSNOTREG and emu.ptr(out) == 0


# ----- the network ------------------------------------------------------------------------------------------------


def test_a_request_fails_because_no_name_can_be_looked_up(emu):
    session = winhttp.WinHttpOpen(emu, 0, 0, 0, 0, 0x10000000)
    connection = winhttp.WinHttpConnect(emu, session, text(emu, "example.com"), 443, 0)
    request = winhttp.WinHttpOpenRequest(emu, connection, 0, text(emu, "/rules"), 0, 0, 0, 0)
    assert session and connection and request
    assert winhttp.WinHttpSendRequest(emu, request, 0, 0, 0, 0, 0, 0) == 0 and emu.last_error == 12007
    assert ("WinHttpSendRequest", "example.com", 443, "/rules") in emu.events
    assert winhttp.WinHttpCloseHandle(emu, request) == 1
    assert winhttp.WinHttpCloseHandle(emu, request) == 0 and emu.last_error == 6


def test_an_option_that_was_set_can_be_read(emu):
    session, size, out = winhttp.WinHttpOpen(emu, 0, 0, 0, 0, 0), emu.alloc_bytes(struct.pack("<I", 2)), emu.alloc(8)
    assert winhttp.WinHttpSetOption(emu, session, 45, emu.alloc_bytes(b"\7\0\0\0"), 4) == 1
    assert winhttp.WinHttpQueryOption(emu, session, 45, out, size) == 0 and emu.last_error == 122
    assert emu.u32(size) == 4
    assert winhttp.WinHttpQueryOption(emu, session, 45, out, size) == 1 and emu.u32(out) == 7


def test_an_address_is_in_a_security_zone(emu):
    out = emu.alloc(8)
    assert urlmon.CoInternetCreateSecurityManager(emu, 0, out, 0) == 0
    manager = standin.objects(emu)[emu.ptr(out)]
    for url, zone, policy in (("https://example.com/x", 3, 0x20000), ("http://server/x", 1, 0), ("file:///C:/x", 0, 0)):
        assert manager.MapUrlToZone(emu, text(emu, url), out, 0) == 0 and emu.u32(out) == zone
        assert manager.ProcessUrlAction(emu, text(emu, url), 0x1A00, out, 4, 0, 0, 0, 0) == 0 and emu.u32(out) == policy


def test_an_ascii_host_name_is_its_own_encoding(emu):
    encode, out = winapi.FAKE_MODULES["NORMALIZ.DLL"]["IdnToAscii"][0], emu.alloc(32)
    name = text(emu, "example")
    assert encode(emu, 0, name, 0xFFFFFFFF, 0, 0) == 8 and encode(emu, 0, name, 7, out, 16) == 7
    assert wide(emu, out, 7) == "example"
    assert encode(emu, 0, name, 7, out, 3) == 0 and emu.last_error == 122


# ----- the machine ------------------------------------------------------------------------------------------------


def test_the_windows_version_from_ntdll(emu):
    info = emu.alloc_bytes(struct.pack("<I", 276) + bytes(272))
    assert call(emu, "RtlGetVersion", info) == 0 and emu.unpack("3I", info + 4) == (10, 0, 17763)


def test_the_machine_has_one_processor_and_2_gb(emu):
    size, out, p = emu.alloc_bytes(bytes(4)), emu.alloc(96), emu.pointer_size
    assert call(emu, "GetLogicalProcessorInformation", 0, size) == 0 and emu.last_error == 122
    assert emu.u32(size) == 3 * (2 * p + 16)
    assert call(emu, "GetLogicalProcessorInformation", out, size) == 1
    assert [emu.u32(out + i * (2 * p + 16) + p) for i in range(3)] == [0, 1, 3]
    assert call(emu, "GetPhysicallyInstalledSystemMemory", out) == 1 and emu.unpack("Q", out) == (2 << 20,)
    assert call(emu, "NtQuerySystemInformation", 201, out, 4, size) == 0 and (emu.u32(out), emu.u32(size)) == (0, 4)


def test_the_programs_path_and_an_open_files(emu):
    size, out = emu.alloc_bytes(struct.pack("<I", 260)), emu.alloc(600)
    process = call(emu, "GetCurrentProcess")
    assert call(emu, "QueryFullProcessImageNameW", process, 0, out, size) == 1
    path = wide(emu, out, emu.u32(size))
    assert path == winapi.module_file_name(emu, 0).decode("cp1252") and wide(emu, out + 2 * len(path), 1) == "\0"
    emu.put_u32(size, len(path))
    assert call(emu, "QueryFullProcessImageNameW", process, 0, out, size) == 0 and emu.last_error == 122
    emu.files["C:\\MAIL.PST"] = bytearray(1)
    handle = call(emu, "CreateFileW", text(emu, "C:\\Mail.pst"), 0x80000000, 0, 0, 3, 0, 0)
    assert call(emu, "GetFinalPathNameByHandleW", handle, 0, 0, 0) == 16
    assert call(emu, "GetFinalPathNameByHandleW", handle, out, 16, 0) == 15
    assert wide(emu, out, 16).upper() == "\\\\?\\C:\\MAIL.PST\0"


def test_the_user_interface_languages_are_us_english(emu):
    count, size, out = emu.alloc(4), emu.alloc_bytes(bytes(4)), emu.alloc(32)
    for flags, expected in ((8, "en-US\0\0"), (4, "0409\0\0")):
        emu.put_u32(size, 0)
        assert call(emu, "GetUserPreferredUILanguages", flags, count, 0, size) == 1
        assert (emu.u32(count), emu.u32(size)) == (1, len(expected))
        assert call(emu, "GetUserPreferredUILanguages", flags, count, out, size) == 1
        assert wide(emu, out, len(expected)) == expected


def test_a_mitigation_policy_is_kept(emu):
    process, value, out = call(emu, "GetCurrentProcess"), emu.alloc_bytes(struct.pack("<I", 1)), emu.alloc(4)
    assert call(emu, "GetProcessMitigationPolicy", process, 8, out, 4) == 1 and emu.u32(out) == 0
    assert call(emu, "SetProcessMitigationPolicy", 8, value, 4) == 1
    assert call(emu, "GetProcessMitigationPolicy", process, 8, out, 4) == 1 and emu.u32(out) == 1


def test_a_global_atom_is_found_by_its_name(emu):
    assert call(emu, "GlobalFindAtomW", text(emu, "OutlookRules")) == 0
    atom = call(emu, "GlobalAddAtomA", emu.alloc_bytes(b"OutlookRules\0"))
    assert atom and call(emu, "GlobalFindAtomW", text(emu, "outlookrules")) == atom
    assert call(emu, "GlobalFindAtomA", emu.alloc_bytes(b"OUTLOOKRULES\0")) == atom


def test_the_software_adapter_says_it_is_software(emu):
    adapter, out = directx.SoftwareAdapter(emu), emu.alloc_bytes(b"\xff" * 320)
    assert adapter.GetDesc1(emu, out) == 0
    assert emu.u32(out + 256 + 16 + 3 * emu.pointer_size + 8) == 2
    winapi.report_windows(emu, winapi.WIN7_SP1)
    assert adapter.GetDesc1(emu, out) == 0 and emu.u32(out + 256 + 16 + 3 * emu.pointer_size + 8) == 0


# ----- threads and waits ------------------------------------------------------------------------------------------


def test_a_first_time_set_up_runs_once(emu):
    once, out, ran = emu.alloc_bytes(bytes(8)), emu.alloc(8), []

    def set_up(emu, p_once, parameter, p_context):
        ran.append(parameter)
        emu.put_ptr(p_context, 0x1230)
        return len(ran) > 1  # it fails the first time

    routine = winapi.stub(emu, "TEST", "set_up", set_up, 3)
    assert call(emu, "InitOnceExecuteOnce", once, routine, 5, out) == 0
    for _ in range(2):
        assert call(emu, "InitOnceExecuteOnce", once, routine, 5, out) == 1 and emu.ptr(out) == 0x1230
    assert ran == [5, 5]


def test_a_queued_work_item_gets_a_thread(emu):
    before = len(threads._state(emu).threads) if hasattr(threads._state(emu), "threads") else None
    routine = winapi.stub(emu, "TEST", "item", lambda emu, context: 0, 1)
    assert call(emu, "QueueUserWorkItem", routine, 9, 0) == 1
    assert [event for event in emu.events if event[0] == "CreateThread"][-1][3] == "0x9"
    assert before is None or len(threads._state(emu).threads) == before + 1


def test_a_thread_pool_wait_calls_back_once_when_its_event_is_set(emu):
    from windowsharness import system

    calls = []
    callback = winapi.stub(emu, "TEST", "wait", lambda emu, instance, *rest: calls.append(rest) or 0, 4)
    event = call(emu, "CreateEventA", 0, 0, 0, 0)
    wait = call(emu, "CreateThreadpoolWait", callback, 7, 0)
    call(emu, "SetThreadpoolWait", wait, event, 0)
    call(emu, "Sleep", 50)
    assert not calls
    call(emu, "SetEvent", event)
    call(emu, "Sleep", 50)
    assert calls == [(7, wait, 0)] and not system.signalled(emu, event)
    # a time limit, then a wait that is cancelled
    call(emu, "SetThreadpoolWait", wait, event, emu.alloc_bytes(struct.pack("<q", -100000)))
    call(emu, "Sleep", 50)
    assert calls[1:] == [(7, wait, 0x102)]
    call(emu, "SetThreadpoolWait", wait, event, 0)
    call(emu, "SetThreadpoolWait", wait, 0, 0)
    call(emu, "WaitForThreadpoolWaitCallbacks", wait, 1)
    call(emu, "CloseThreadpoolWait", wait)
    call(emu, "SetEvent", event)
    call(emu, "Sleep", 50)
    assert len(calls) == 2


def test_an_alertable_wait_for_input_ends_with_a_queued_call(emu):
    ran = []
    routine = winapi.stub(emu, "TEST", "apc", lambda emu, argument: ran.append(argument) or 0, 1)
    assert call(emu, "MsgWaitForMultipleObjectsEx", 0, 0, 0, 0x4FF, 0) == 0x102
    call(emu, "QueueUserAPC", routine, call(emu, "GetCurrentThread"), 7)
    assert call(emu, "MsgWaitForMultipleObjectsEx", 0, 0, 0, 0x4FF, 0) == 0x102 and not ran
    assert call(emu, "MsgWaitForMultipleObjectsEx", 0, 0, 0, 0x4FF, 2) == 0xC0 and ran == [7]


def test_input_already_seen_counts_only_when_asked_for(emu):
    window, message = 0, emu.alloc(64)
    call(emu, "PostThreadMessageA", call(emu, "GetCurrentThreadId"), 0x500, 0, 0)
    call(emu, "PeekMessageA", message, window, 0, 0, 0)  # looks, and leaves it there
    assert call(emu, "MsgWaitForMultipleObjectsEx", 0, 0, 0, 0x4FF, 0) == 0x102
    assert call(emu, "MsgWaitForMultipleObjectsEx", 0, 0, 0, 0x4FF, 4) == 0


def test_spaces_around_a_path_go(emu):
    from windowsharness import shlwapi

    path = text(emu, "  C:\\My File  ")
    shlwapi.FAKE_MODULES["SHLWAPI.DLL"]["PathRemoveBlanksW"][0](emu, path)
    assert wide(emu, path, 11) == "C:\\My File\0"
