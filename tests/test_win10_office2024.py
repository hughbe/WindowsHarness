"""What Office 2024 uses of Windows beyond what Office 2021 does. On a 32-bit and on a 64-bit machine."""

import pytest

from test_win10_libraries import call, emu  # noqa: F401 - the machine
from windowsharness.emu import PEB_BASE, EmuError


def test_the_process_isn_t_a_secure_one(emu):
    """The Universal C Runtime reads the sign bit of the process parameters' Flags when a thread starts."""
    parameters = emu.ptr(PEB_BASE + emu.arch.peb_parameters)
    size, flags = emu.u32(parameters + 4), emu.u32(parameters + 8)
    assert flags == 1  # RTL_USER_PROC_PARAMS_NORMALIZED
    assert parameters + size <= PEB_BASE + 0x1000


def test_exceptions_in_a_timer_s_callback_can_be_let_through(emu):
    off, on = emu.alloc_bytes(bytes(4)), emu.alloc_bytes(b"\1\0\0\0")
    assert call(emu, "SetUserObjectInformationW", 0xFFFFFFFF, 7, off, 4) == 1
    with pytest.raises(EmuError):
        call(emu, "SetUserObjectInformationW", 0xFFFFFFFF, 7, on, 4)


def test_a_process_has_one_activation_filter(emu):
    """Outlook 2024's Inbox Repair Tool registers one as it starts. COM keeps a reference to it."""
    calls = []
    add_ref = emu.add_stub("TEST", "AddRef", lambda emu, this: calls.append(this) or 2, 1)
    activation_filter, table = emu.alloc(16), emu.alloc(64)
    emu.put_ptr(activation_filter, table)
    emu.put_ptr(table + emu.arch.pointer, add_ref)
    assert call(emu, "CoRegisterActivationFilter", activation_filter) == 0 and calls == [activation_filter]
    with pytest.raises(EmuError):
        call(emu, "CoRegisterActivationFilter", activation_filter)
