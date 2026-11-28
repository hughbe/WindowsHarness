"""Probes that watch what the program does while it opens a file.

ReadTrace records which bytes of the file the program's code actually looks
at. Every `_lread` from the file maps the destination buffer back to file
offsets. A memory hook on those bytes then records each instruction that
reads one, until the program overwrites it. The result says, for every file
offset, which functions read it.

Copies are followed when they are made with a string move (`movs`, as in
`rep movsd` and the C runtime's memcpy): the destination then stands for the
same file bytes, and the function that reads the copy gets the credit. A
copy made through a register (`mov eax, [esi]; mov [edi], eax`) is not
followed, so the function that made it is recorded as the reader.

    trace = ReadTrace()
    chart.open(data, probes=[trace])
    trace.reads[offset]   # {function address, ...}
"""

from __future__ import annotations

from collections import defaultdict
from dataclasses import dataclass, field
from typing import Dict, List, Optional, Set, Tuple

from unicorn import UC_HOOK_MEM_READ, UC_HOOK_MEM_WRITE

from . import disasm, opx
from .emu import HEAP_BASE, HEAP_SIZE, STACK_BASE, STACK_SIZE

CHECKSUM = 0x4C0880  # the footer checksum reads every byte; reported apart from the real readers
# Library routines that only move bytes: a read inside one is put down to the function that called it.
COPIERS = {0x522244: "memcpy"}


class ReadTrace:
    def __init__(self, path: str = "C:\\CHART.OPX"):
        self.path = path.upper()
        self.reads: Dict[int, Set[int]] = defaultdict(set)  # file offset -> functions that read it
        self.copied: Dict[int, Set[int]] = defaultdict(set)  # file offset -> functions that copied it with movs
        self.checksummed: Set[int] = set()
        self._live: Dict[int, int] = {}  # emulated address -> file offset it holds
        self._handles: List[int] = []
        self._functions: Dict[int, int] = {}
        self._copied_to: Set[int] = set()  # addresses the current movs is about to write
        self._is_movs: Dict[int, bool] = {}
        self.copies = 0

    # ----- attaching -----------------------------------------------------

    def start(self, emu) -> None:
        self.emu = emu
        self._saved = emu.handlers["_lread"]
        fn, nargs = self._saved

        def traced_lread(e, handle, buf, count):
            entry = e.handles.get(handle)
            pos = entry[1] if entry else None
            n = fn(e, handle, buf, count)
            if entry and entry[0] == self.path and n not in (0, 0xFFFFFFFF):
                self._map(buf, pos, n)
            return n

        emu.handlers["_lread"] = (traced_lread, nargs)
        emu.stub_readers.append(self._on_stub_read)
        # One pair of hooks over the stack and the heap, added before the run
        # starts: adding hooks or flushing translated code during a run can
        # restart a `rep movs` from the beginning.
        uc = emu.uc
        for begin, size in ((STACK_BASE, STACK_SIZE), (HEAP_BASE, HEAP_SIZE)):
            self._handles.append(uc.hook_add(UC_HOOK_MEM_READ, self._on_read, begin=begin, end=begin + size - 1))
            self._handles.append(uc.hook_add(UC_HOOK_MEM_WRITE, self._on_write, begin=begin, end=begin + size - 1))
        uc.ctl_flush_tb()  # code translated before the hooks existed would not call them

    def stop(self, emu) -> None:
        emu.handlers["_lread"] = self._saved
        emu.stub_readers.remove(self._on_stub_read)
        for handle in self._handles:
            emu.uc.hook_del(handle)
        self._handles = []
        emu.uc.ctl_flush_tb()
        self._live = {}
        self._copied_to = set()

    # ----- hooks ---------------------------------------------------------

    def _map(self, buf: int, pos: int, n: int) -> None:
        self._map_bytes(buf, range(pos, pos + n))

    def _map_bytes(self, buf: int, offsets) -> None:
        for i, off in enumerate(offsets):
            self._live[buf + i] = off

    def _movs(self, eip: int) -> bool:
        known = self._is_movs.get(eip)
        if known is None:
            code = self.emu.read(eip, 4) if self.emu.in_stub is None else bytes(self.emu.uc.mem_read(eip, 4))
            i = 0
            while i < 3 and code[i] in (0xF2, 0xF3, 0x66):
                i += 1
            known = self._is_movs[eip] = code[i] in (0xA4, 0xA5)
        return known

    def _function(self, eip: int) -> int:
        f = self._functions.get(eip)
        if f is None:
            try:
                f = disasm.function_start(eip)
            except ValueError:
                f = eip
            self._functions[eip] = f
        return f

    def _on_read(self, uc, access, address, size, value, _user) -> None:
        live = self._live
        if address not in live and address + size - 1 not in live and not (size > 2 and address + 1 in live):
            return
        hits = [live[a] for a in range(address, address + size) if a in live]
        if not hits:
            return
        eip = self.emu.reg("eip")
        if self._movs(eip):
            # a string move: ESI is the address being read and EDI where it goes
            dest = self.emu.reg("edi") + (address - self.emu.reg("esi"))
            offs = [live.get(a) for a in range(address, address + size)]
            for i, off in enumerate(offs):
                if off is not None:
                    self._copied_to.add(dest + i)
            self._map_copy(dest, offs)
            self.copies += 1
            func = self._function(eip)
            if func in COPIERS:
                func = self._function(self.emu.u32(self.emu.reg("ebp") + 4))
            for off in offs:
                if off is not None:
                    self.copied[off].add(func)
            return
        func = self._function(eip)
        if func in COPIERS:
            # the frame is set up (push ebp; mov ebp, esp), so [ebp+4] is the return address
            func = self._function(self.emu.u32(self.emu.reg("ebp") + 4))
        if func == CHECKSUM:
            self.checksummed.update(hits)
            return
        for off in hits:
            self.reads[off].add(func)

    def _on_stub_read(self, stub, address, size) -> None:
        live = self._live
        hits = [live[a] for a in range(address, address + size) if a in live]
        if hits:
            func = self._function(stub[1])
            for off in hits:
                self.reads[off].add(func)

    def _map_copy(self, dest: int, offs) -> None:
        i = 0
        while i < len(offs):
            if offs[i] is None:
                self._live.pop(dest + i, None)
                i += 1
                continue
            j = i
            while j < len(offs) and offs[j] is not None:
                j += 1
            self._map_bytes(dest + i, offs[i:j])
            i = j

    def _on_write(self, uc, access, address, size, value, _user) -> None:
        live = self._live
        if address not in live and address + size - 1 not in live and not (size > 2 and address + 1 in live):
            return
        for a in range(address, address + size):
            if a in self._copied_to:
                self._copied_to.discard(a)  # the movs that mapped it is writing it
            else:
                self._live.pop(a, None)

    # ----- results -------------------------------------------------------

    def record_reads(self, data: bytes) -> List["RecordReads"]:
        """For each record in the file, which payload offsets were read and by what."""
        out = []
        for item, path in _records_with_paths(opx.parse(data)):
            start = item.payload_offset
            read: Dict[int, Set[int]] = {}
            copied: Dict[int, Set[int]] = {}
            for i in range(len(item.payload)):
                funcs = self.reads.get(start + i)
                if funcs:
                    read[i] = set(funcs)
                funcs = self.copied.get(start + i)
                if funcs:
                    copied[i] = set(funcs)
            header = any(self.reads.get(off) for off in range(item.offset, start))
            out.append(RecordReads(item.id, item.offset, len(item.payload), header, read, path, copied))
        return out


def _records_with_paths(tree: opx.OpxFile):
    """Yield (record, section path) in file order. The path leaves out the root 0x4001."""
    def walk(item, path):
        for child in item.children:
            if child.is_section:
                yield from walk(child, path if child.id == opx.ROOT_START else path + [f"{child.id:04X}"])
            else:
                yield child, "/".join(path) or "-"
    yield from walk(tree.root, [])


@dataclass
class RecordReads:
    id: int
    offset: int  # file offset of the record
    length: int
    header_read: bool  # the program read this record's id and length
    read: Dict[int, Set[int]]  # payload offset -> functions that read it
    path: str = ""  # the sections the record is in, such as "4003/4006"
    copied: Dict[int, Set[int]] = field(default_factory=dict)  # payload offset -> functions that copied it

    def unread(self) -> List[int]:
        """Offsets the program neither read nor copied."""
        return [i for i in range(self.length) if i not in self.read and i not in self.copied]

    def copied_only(self) -> List[int]:
        """Offsets copied somewhere but not read during the open."""
        return [i for i in sorted(self.copied) if i not in self.read]

    def readers(self) -> Set[int]:
        return set().union(*self.read.values()) if self.read else set()


def ranges(offsets) -> str:
    """Compress [0, 1, 2, 5, 6] to '0-2, 5-6'."""
    offsets = sorted(offsets)
    parts = []
    i = 0
    while i < len(offsets):
        j = i
        while j + 1 < len(offsets) and offsets[j + 1] == offsets[j] + 1:
            j += 1
        parts.append(str(offsets[i]) if i == j else f"{offsets[i]}-{offsets[j]}")
        i = j + 1
    return ", ".join(parts) if parts else "-"


@dataclass
class FieldUse:
    """What the program read of one record id in one place, over many files."""

    id: int
    path: str
    lengths: Set[int]
    seen: int  # how many records of this id were traced here
    header_read: int  # in how many of them the program read the header
    read: Dict[int, Set[int]]  # payload offset -> functions that read it in any file
    present: Dict[int, int]  # payload offset -> in how many records it existed
    copied: Dict[int, Set[int]] = field(default_factory=lambda: defaultdict(set))

    def never_read(self) -> List[int]:
        """Offsets that no file had read or copied."""
        return [i for i in sorted(self.present) if i not in self.read and i not in self.copied]

    def copied_only(self) -> List[int]:
        return [i for i in sorted(self.copied) if i not in self.read]


def summarise(traces: List[List[RecordReads]]) -> Dict[Tuple[int, str], FieldUse]:
    """Combine record_reads() of many files, by record id and section path."""
    out: Dict[Tuple[int, str], FieldUse] = {}
    for records in traces:
        for r in records:
            key = (r.id, r.path)
            use = out.get(key)
            if use is None:
                use = out[key] = FieldUse(r.id, r.path, set(), 0, 0, defaultdict(set), defaultdict(int))
            use.lengths.add(r.length)
            use.seen += 1
            use.header_read += r.header_read
            for i in range(r.length):
                use.present[i] += 1
            for i, funcs in r.read.items():
                use.read[i] |= funcs
            for i, funcs in r.copied.items():
                use.copied[i] |= funcs
    return dict(sorted(out.items()))
