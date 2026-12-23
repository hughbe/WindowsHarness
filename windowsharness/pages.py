"""Which pages of a process's memory code has run in, so that stores to the others are quick.

Unicorn 2.1.4 sends a store down a slow path, which looks for translated code to drop, for as long as the page's entry in
its TLB says that code may run there. Its x86 paging says so of every page, so every store took that path: about 40 ns
more than a load. Its other kind of TLB asks a hook (UC_HOOK_TLB_FILL) what each page allows. The hook here answers that
code may run in a page once some has, from the instruction fetch on, and until then only that it can be read and
written. A store to a page of code still finds the code to drop, and the entry a page had before its first fetch is
replaced by the fetch.

What the program may do with a page is unchanged: Unicorn checks each region's own permissions, whatever its TLB says,
when an entry is first used."""

from __future__ import annotations

import ctypes
import mmap
from typing import Optional

from unicorn import UcError
from unicorn.unicorn_const import UC_CTL_IO_WRITE, UC_CTL_TLB_FLUSH, UC_HOOK_TLB_FILL, UC_MEM_FETCH, UC_PROT_ALL
from unicorn.unicorn_const import UC_PROT_READ, UC_PROT_WRITE, UC_TLB_VIRTUAL
from unicorn.unicorn_py3.unicorn import uclib

from . import native

SOURCE = f"""
#include <stdbool.h>
#include <stdint.h>
struct entry {{ uint64_t paddr; uint32_t perms; }};
bool fill_page(void *uc, uint64_t address, int access, struct entry *entry, uint8_t *code) {{
    uint64_t page = address >> 12;
    entry->paddr = address;
    entry->perms = {UC_PROT_ALL};
    if (page >> 20) return true;
    if (access == {UC_MEM_FETCH}) code[page >> 3] |= 1 << (page & 7);
    else if (!(code[page >> 3] >> (page & 7) & 1)) entry->perms = {UC_PROT_READ | UC_PROT_WRITE};
    return true;
}}
"""


def forget(uc) -> None:
    """Have the engine ask for every page again (the binding has no method for it)."""
    status = uclib.uc_ctl(uc._uch, UC_CTL_IO_WRITE << 30 | UC_CTL_TLB_FLUSH)
    if status:
        raise UcError(status)


class CodePages:
    """The pages below 4 GB that code has run in, one bit each, kept by every engine of a process."""

    def __init__(self) -> None:
        self.fill: Optional[ctypes.c_void_p] = native.function("pages", SOURCE, "fill_page")
        # in whole pages of its own, so that a 32-bit program's HeapAlloc can read it (smallblocks.CODE_BITS); private, so
        # that a forked child has its own
        self.memory = mmap.mmap(-1, 1 << 17, flags=mmap.MAP_PRIVATE)
        self.bits = (ctypes.c_uint8 * (1 << 17)).from_buffer(self.memory)

    def install(self, uc) -> None:
        """Have the engine ask for each page. Without a C compiler it keeps its own TLB, with every store slow."""
        if self.fill is None:
            return
        uc.ctl_set_tlb_mode(UC_TLB_VIRTUAL)
        handle = ctypes.c_size_t()
        status = uclib.uc_hook_add(uc._uch, ctypes.byref(handle), UC_HOOK_TLB_FILL, self.fill, ctypes.byref(self.bits),
                                   ctypes.c_uint64(1), ctypes.c_uint64(0))
        if status:
            raise UcError(status)

    def clear(self) -> None:
        """Forget every page, for engines that have run nothing (Emulator.renew_engines)."""
        ctypes.memset(self.bits, 0, len(self.bits))

    def any(self, begin: int, end: int) -> bool:
        """Whether code may have been translated from [begin, end)."""
        if self.fill is None or end > 1 << 32:
            return True
        bits, page = self.bits, begin >> 12
        if (end - 1) >> 12 == page:
            return bool(bits[page >> 3] >> (page & 7) & 1)
        return any(bits[page >> 3] >> (page & 7) & 1 for page in range(begin >> 12, ((end - 1) >> 12) + 1))
