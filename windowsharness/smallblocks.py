"""Where a 64-bit machine's heap keeps its small blocks' sizes and its lists of freed ones: in the machine's memory, so
that leaf64's machine code for HeapAlloc and HeapFree works on them as Emulator.alloc and Emulator.free do. Which block
an allocation gets doesn't depend on which of the two serves it.

The table starts with the heap's top. The next word isn't 0 once the program has made a heap whose blocks may hold code,
or let code run in the heap's memory (VirtualProtect): code that has run where a block goes has to be dropped from every
thread's engine, which Emulator.alloc does and the machine code can't. After them, at HEAP_TABLE + room, is the address
of the block with that room freed last, or 0. From ENTRIES on, each 16 bytes of the heap's first mapping have an entry
of 4 bytes: for a block in use, LIVE with its room and its size (entry()), and for a freed one the block with the same
room freed before it, or 0. The entries of blocks elsewhere (the heap grew) are in the dict `far`, and are left to
Python."""

from __future__ import annotations

from typing import Dict, Optional, Tuple

SMALL = 0x1000  # the largest room, a block's size rounded up to 16, kept here
HEAP_TABLE = 0xA0000000  # above every address a process can have, so nothing a program does can want it
ENTRIES = HEAP_TABLE + 0x2000
LIVE = 0x80000000


def entry(room: int, size: int) -> int:
    return LIVE | room << 12 | size


class SmallBlocks:
    # The table is the machine's memory, which a checkpoint keeps with the rest, and `far` is the emulator's.
    checkpoint_opaque = True

    def __init__(self, emu, begin: int, size: int) -> None:
        self.begin, self.end = begin, begin + size
        length = ENTRIES - HEAP_TABLE + size // 4
        emu.map_memory(HEAP_TABLE, length)
        self.words = memoryview(emu.engine_set.host[HEAP_TABLE][3]).cast("I")
        self.first = (ENTRIES - HEAP_TABLE) // 4 - (begin >> 4)  # an address's entry is at first + (address >> 4)
        self.words[0] = begin
        emu.region_ends[HEAP_TABLE] = self._table_end

    def _table_end(self) -> int:
        """Past the entries of the blocks below the heap's top: those above it are 0."""
        top = self.words[0]
        return ENTRIES + ((top if self.begin <= top <= self.end else self.end) - self.begin) // 4

    def may_hold_code(self, begin: Optional[int] = None, end: int = 0) -> None:
        """The program may run code in [begin, end), or in any block: if that is in the heap's first mapping, every
        later HeapAlloc goes to Python."""
        if begin is None or begin < self.end and end > self.begin:
            self.words[1] = 1

    def _get(self, far: Dict[int, int], address: int) -> int:
        if address & 15:
            return 0
        if self.begin <= address < self.end:
            return self.words[self.first + (address >> 4)]
        return far.get(address, 0)

    def _set(self, far: Dict[int, int], address: int, value: int) -> None:
        if self.begin <= address < self.end:
            self.words[self.first + (address >> 4)] = value
        elif value:
            far[address] = value
        else:
            far.pop(address, None)

    def pop(self, far: Dict[int, int], room: int) -> int:
        """The block with this room freed last, taken off its list, or 0."""
        head = room >> 2
        address = self.words[head]
        if address:
            self.words[head] = self._get(far, address)
        return address

    def push(self, far: Dict[int, int], address: int, room: int) -> None:
        head = room >> 2
        self._set(far, address, self.words[head])
        self.words[head] = address

    def put(self, far: Dict[int, int], address: int, room: int, size: int) -> None:
        self._set(far, address, entry(room, size))

    def get(self, far: Dict[int, int], address: int) -> Optional[Tuple[int, int]]:
        """(room, size) of a block in use here, else None."""
        value = self._get(far, address)
        return ((value >> 12) & 0x1FF0, value & 0x1FFF) if value & LIVE else None

    def clear(self, far: Dict[int, int], address: int) -> None:
        self._set(far, address, 0)


class Sizes:
    """The size of each block in use, by its address (Emulator.heap_sizes on a 64-bit machine): the small ones' from
    their table, the others' from the dict."""

    def __init__(self, emu) -> None:
        self.emu = emu

    def get(self, address: int, default=None):
        emu = self.emu
        found = emu.small_blocks.get(emu.heap_far, address)
        return emu.large_sizes.get(address, default) if found is None else found[1]

    def __contains__(self, address: int) -> bool:
        return self.get(address) is not None

    def __getitem__(self, address: int) -> int:
        size = self.get(address)
        if size is None:
            raise KeyError(address)
        return size

    def __setitem__(self, address: int, size: int) -> None:
        emu = self.emu
        found = emu.small_blocks.get(emu.heap_far, address)
        if found is None:
            emu.large_sizes[address] = size
        else:
            emu.small_blocks.put(emu.heap_far, address, found[0], size)
