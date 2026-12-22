"""IMM32 on a machine with a US layout and no input method editor (imm32.py), as Microsoft documents the calls and
Wine's imm32/imm.c answers them."""

import pytest

from windowsharness import imm32
from windowsharness.emu import Emulator


@pytest.fixture
def emu():
    return Emulator()


def test_a_window_has_the_thread_s_default_context_until_another_is_associated(emu):
    from windowsharness import user32

    user32._state(emu)["classes"]["PLAIN"] = user32.WindowClass("PLAIN", 0, 0, python_proc=lambda *a: 0)
    hwnd = user32.create_window(emu, 0, emu.alloc_bytes(b"PLAIN\0"), 0, 0x80000000, 0, 0, 10, 10, 0, 0, 0, 0)
    default = imm32.ImmGetContext(emu, hwnd)
    assert default and imm32.ImmReleaseContext(emu, hwnd, default) == 1
    made = imm32.ImmCreateContext(emu)
    assert made not in (0, default)
    assert imm32.ImmAssociateContext(emu, hwnd, made) == default and imm32.ImmGetContext(emu, hwnd) == made
    assert imm32.ImmAssociateContext(emu, hwnd, 0) == made and imm32.ImmGetContext(emu, hwnd) == 0


def test_a_context_keeps_its_open_and_conversion_status_and_is_destroyed_once(emu):
    himc, conversion, sentence = imm32.ImmCreateContext(emu), emu.alloc(4), emu.alloc(4)
    assert imm32.ImmGetOpenStatus(emu, himc) == 0
    assert imm32.ImmSetOpenStatus(emu, himc, 1) == 1 and imm32.ImmGetOpenStatus(emu, himc) == 1
    assert imm32.ImmSetConversionStatus(emu, himc, 9, 8) == 1
    assert imm32.ImmGetConversionStatus(emu, himc, conversion, sentence) == 1
    assert (emu.u32(conversion), emu.u32(sentence)) == (9, 8)
    assert imm32.ImmDestroyContext(emu, himc) == 1 and imm32.ImmDestroyContext(emu, himc) == 0
