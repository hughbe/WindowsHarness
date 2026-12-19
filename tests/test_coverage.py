"""Branch coverage (windowsharness.coverage): the blocks a run takes, kept through checkpoint restores, and the hooks
for a loaded module's or a binary's .text."""

import os

import pytest

from windowsharness import binary


def _branch(emu):
    """Code with one conditional branch: `cmp ecx, 1; jne skip; inc eax; skip: ret`. Returns its address and the
    two successors' addresses (fall-through, jump target)."""
    code = emu.alloc_bytes(b"\x83\xf9\x01\x75\x01\x40\xc3")
    return code, code + 5, code + 6


def test_blocks_run_before_a_restore_are_still_counted():
    """A checkpoint made while the hook is in place puts back every object reachable from the emulator and its
    hooks. The blocks recorded aren't among them: the side taken before the restore is still counted after it."""
    from unicorn.x86_const import UC_X86_REG_ECX

    from windowsharness import coverage
    from windowsharness.checkpoint import Checkpoint
    from windowsharness.emu import Emulator

    emu = Emulator()
    code, fall_through, target = _branch(emu)
    cov = coverage.BranchCoverage(emu, code, code + 7)
    saved = Checkpoint(emu)
    emu.uc.reg_write(UC_X86_REG_ECX, 1)
    emu.call(code)
    assert cov.blocks == {code: 5, fall_through: 2}  # the fall-through's block runs on into the jump's target
    saved.restore()
    assert cov.blocks == {code: 5, fall_through: 2}
    emu.uc.reg_write(UC_X86_REG_ECX, 2)
    emu.call(code)  # the hook is still there after the restore
    cov.stop()
    assert cov.data() == {"blocks": {str(code): 5, str(fall_through): 2, str(target): 1}}


@pytest.mark.skipif(not os.path.exists(os.path.join(binary.CACHE_DIR, "EMSUIX32NT.DLL")),
                    reason="needs EMSUIX32NT.DLL from the Outlook 97 CD")
def test_of_binary_hooks_the_text_at_its_preferred_base_and_of_module_a_loaded_copy():
    """of_binary hooks a binary's .text where its preferred base puts it, before it is loaded; of_module hooks a
    loaded module's .text, recorded at its preferred base even when the loader moved it."""
    from windowsharness import coverage, disasm
    from windowsharness.emu import Emulator

    _, base, _, _, _, (start, size) = disasm._load("EMSUIX32NT.DLL")
    emu = Emulator()
    cov = coverage.of_binary(emu, "EMSUIX32NT.DLL")
    assert emu.hook_callbacks[cov.handle] and (start, size) == (base + 0x1000, 0x74459)
    cov.stop()
    emu.uc.mem_map(base, 0x10000)  # the preferred base taken: the loader moves the DLL
    moved = emu.load_module(binary.path("EMSUIX32NT.DLL"), ("EMSUIX32.DLL",))
    assert moved != base
    module = emu.module(moved)
    cov = coverage.of_module(emu, module)
    entry = module.pe.OPTIONAL_HEADER.AddressOfEntryPoint
    emu.uc.mem_write(moved + entry, b"\xc3")  # its entry point, cut down to a ret, run at the moved address
    emu.call(moved + entry)
    cov.stop()
    assert list(cov.blocks) == [base + entry]


@pytest.mark.skipif(not os.path.exists(os.path.join(binary.CACHE_DIR, "EMSUIX32NT.DLL")),
                    reason="needs EMSUIX32NT.DLL from the Outlook 97 CD")
def test_a_moved_module_is_counted_at_the_base_its_own_file_asks_for():
    """The loader keeps the ImageBase the module's file asks for (Module.preferred_base), and coverage counts the
    module's blocks from there, not from another binary that has the same file name."""
    from windowsharness import coverage, disasm
    from windowsharness.emu import Emulator

    _, base, _, _, _, _ = disasm._load("EMSUIX32NT.DLL")
    emu = Emulator()
    emu.uc.mem_map(base, 0x10000)
    moved = emu.load_module(binary.path("EMSUIX32NT.DLL"), ("EMSUIX32.DLL",))
    module = emu.module(moved)
    assert module.preferred_base == base and module.base == moved
    module.file_name = "NOT-THIS-ONE.DLL"  # a name that no binary has: the base comes from the module
    cov = coverage.of_module(emu, module)
    entry = module.pe.OPTIONAL_HEADER.AddressOfEntryPoint
    emu.uc.mem_write(moved + entry, b"\xc3")
    emu.call(moved + entry)
    cov.stop()
    assert list(cov.blocks) == [base + entry]
