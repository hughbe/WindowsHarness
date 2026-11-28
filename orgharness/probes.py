"""Probes that watch what the program does while it opens a file.

ReadTrace records which bytes of the file the program's code looks at. Every
`_lread` from the file maps the destination buffer back to file offsets.
Memory hooks on the stack, the heap and the program's global data then see
each instruction that touches a mapped byte.

Copies are followed, so the function that finally looks at a value gets the
credit rather than the one that moved it:

- string moves (`movs`, as in `rep movsd` and the C runtime's memcpy);
- copies through a register: `mov reg, [file bytes]` then `mov [dest], reg`
  (or `push reg`). The store counts only when nothing between the two
  instructions can change the register (straight-line code, checked by
  disassembling it) and the stored value is the one loaded;
- copies made by Python stubs (lstrcpyA, GlobalReAlloc moving a block);
- bytes the program pages out to its own temporary files and reads back.

A load whose register is then only stored counts as a copy; any other
instruction that reads a mapped byte (a compare, arithmetic, a load that is
used) counts as a read.

    trace = ReadTrace()
    chart.open(data, probes=[trace], paint=True)
    trace.reads[offset]    # {function address, ...}
    trace.copied[offset]   # functions that only moved it
    trace.painted          # offsets read while the chart was painted

With paint=True the trace carries on while the chart window is painted, so
offsets read only by the loader ("loaded") can be told from those the
painter uses.
"""

from __future__ import annotations

from collections import defaultdict
from dataclasses import dataclass, field
from typing import Dict, List, Optional, Set, Tuple

import capstone
from capstone import x86_const as cx
from unicorn import UC_HOOK_MEM_READ, UC_HOOK_MEM_WRITE

from . import disasm, opx
from .emu import HEAP_BASE, HEAP_SIZE, STACK_BASE, STACK_SIZE

CHECKSUM = 0x4C0880  # the footer checksum reads every byte; reported apart from the real readers
# Library routines that only move bytes: a read inside one is put down to the function that called it.
COPIERS = {0x522244: "memcpy"}
GLOBALS = (0x52C000, 0x536000)  # .bss, .rdata and .data

_MD = capstone.Cs(capstone.CS_ARCH_X86, capstone.CS_MODE_32)
_MD.detail = True

# capstone register -> (family, byte position of its low byte)
_FAMILY: Dict[int, Tuple[str, int]] = {}
for _fam, _regs in {
    "a": ("EAX", "AX", "AL"), "b": ("EBX", "BX", "BL"), "c": ("ECX", "CX", "CL"), "d": ("EDX", "DX", "DL"),
    "si": ("ESI", "SI"), "di": ("EDI", "DI"), "bp": ("EBP", "BP"),
}.items():
    for _r in _regs:
        _FAMILY[getattr(cx, f"X86_REG_{_r}")] = (_fam, 0)
for _fam, _r in (("a", "AH"), ("b", "BH"), ("c", "CH"), ("d", "DH")):
    _FAMILY[getattr(cx, f"X86_REG_{_r}")] = (_fam, 1)


@dataclass
class _Insn:
    kind: str  # "movs", "load", "store", "other"
    family: Optional[str] = None
    pos: int = 0  # byte position of the register part in its family (1 for AH)
    size: int = 0
    extend: Optional[str] = None  # "zx" or "sx" for movzx and movsx
    writes: Tuple[str, ...] = ()  # register families the instruction changes
    straight: bool = True  # not a jump, call or return


def _decode(code: bytes, eip: int) -> Tuple[_Insn, int]:
    insn = next(_MD.disasm(code, eip, 1), None)
    if insn is None:
        return _Insn("other", straight=False), 1
    try:
        _, written = insn.regs_access()
    except capstone.CsError:
        written = ()
    writes = tuple(sorted({_FAMILY[r][0] for r in written if r in _FAMILY}))
    straight = not (insn.group(capstone.CS_GRP_JUMP) or insn.group(capstone.CS_GRP_CALL)
                    or insn.group(capstone.CS_GRP_RET) or insn.group(capstone.CS_GRP_INT))
    ops = insn.operands
    name = insn.mnemonic
    if name.startswith(("movs", "rep movs")) and not name.startswith(("movsx", "movss", "movsd x")):
        if insn.id in (cx.X86_INS_MOVSB, cx.X86_INS_MOVSW, cx.X86_INS_MOVSD):
            return _Insn("movs", writes=writes), insn.size
    if insn.id in (cx.X86_INS_MOV, cx.X86_INS_MOVZX, cx.X86_INS_MOVSX) and len(ops) == 2:
        dst, src = ops
        if dst.type == cx.X86_OP_REG and src.type == cx.X86_OP_MEM and dst.reg in _FAMILY:
            fam, pos = _FAMILY[dst.reg]
            ext = {cx.X86_INS_MOVZX: "zx", cx.X86_INS_MOVSX: "sx"}.get(insn.id)
            return _Insn("load", fam, pos, src.size, ext, writes), insn.size
        if dst.type == cx.X86_OP_MEM and src.type == cx.X86_OP_REG and src.reg in _FAMILY:
            fam, pos = _FAMILY[src.reg]
            return _Insn("store", fam, pos, src.size, None, writes), insn.size
    if insn.id == cx.X86_INS_PUSH and len(ops) == 1 and ops[0].type == cx.X86_OP_REG and ops[0].reg in _FAMILY:
        fam, pos = _FAMILY[ops[0].reg]
        return _Insn("store", fam, pos, 4, None, writes), insn.size
    return _Insn("other", writes=writes, straight=straight), insn.size


@dataclass
class _Load:
    """A register that holds file bytes: what it was loaded from and where."""

    eip: int
    func: int
    offs: List[Optional[int]]  # file offset of each byte of the family (low byte first)
    values: List[Optional[int]]
    phase: str
    stored: bool = False


class ReadTrace:
    def __init__(self, path: str = "C:\\CHART.OPX"):
        self.path = path.upper()
        self.reads: Dict[int, Set[int]] = defaultdict(set)  # file offset -> functions that read it
        self.copied: Dict[int, Set[int]] = defaultdict(set)  # file offset -> functions that only moved it
        self.checksummed: Set[int] = set()
        self.copies = 0
        self._live: Dict[int, int] = {}  # emulated address -> file offset it holds
        self._regs: Dict[str, _Load] = {}
        self._loads: List[_Load] = []
        self._handles: List[int] = []
        self._functions: Dict[int, int] = {}
        self._insns: Dict[int, _Insn] = {}
        self._paths: Dict[Tuple[int, int, str], bool] = {}
        self._copied_to: Set[int] = set()  # addresses the current instruction is about to write
        self._disk: Dict[str, Dict[int, int]] = {}  # the program's own files: position -> file offset
        self._quiet = False
        self.current = "open"
        self.painted: Set[int] = set()  # file offsets read during the paint phase

    def phase(self, name: str) -> None:
        self.current = name

    # ----- attaching -----------------------------------------------------

    def start(self, emu) -> None:
        self.emu = emu
        self._saved = {name: emu.handlers[name] for name in ("_lread", "_lwrite")}
        lread, n_lread = self._saved["_lread"]
        lwrite, n_lwrite = self._saved["_lwrite"]

        def traced_lread(e, handle, buf, count):
            entry = e.handles.get(handle)
            path, pos = (entry[0], entry[1]) if entry else (None, None)
            n = lread(e, handle, buf, count)
            if entry and n not in (0, 0xFFFFFFFF):
                if path == self.path:
                    self._map_bytes(buf, range(pos, pos + n))
                elif path in self._disk:
                    # bytes the program paged out to one of its own files and is reading back
                    disk = self._disk[path]
                    self._map_bytes(buf, [disk.get(pos + i) for i in range(n)])
            return n

        def traced_lwrite(e, handle, buf, count):
            entry = e.handles.get(handle)
            path, pos = (entry[0], entry[1]) if entry else (None, None)
            offs = [self._live.get(a) for a in range(buf, buf + count)]
            self._quiet = True  # writing to a file moves the bytes; it doesn't read them
            try:
                n = lwrite(e, handle, buf, count)
            finally:
                self._quiet = False
            if entry and path != self.path and n not in (0, 0xFFFFFFFF):
                disk = self._disk.setdefault(path, {})
                func = self._function(e.in_stub[1]) if e.in_stub else 0
                for i, off in enumerate(offs[:n]):
                    if off is None:
                        disk.pop(pos + i, None)
                    else:
                        disk[pos + i] = off
                        self.copied[off].add(func)
            return n

        emu.handlers["_lread"] = (traced_lread, n_lread)
        emu.handlers["_lwrite"] = (traced_lwrite, n_lwrite)
        emu.stub_readers.append(self._on_stub_read)
        emu.stub_writers.append(self._on_stub_write)
        emu.copy_observers.append(self._on_stub_copy)
        # Hooks over the stack, the heap and the globals, added before the run
        # starts: adding hooks or flushing translated code during a run can
        # restart a `rep movs` from the beginning.
        uc = emu.uc
        for begin, end in ((STACK_BASE, STACK_BASE + STACK_SIZE), (HEAP_BASE, HEAP_BASE + HEAP_SIZE), GLOBALS):
            self._handles.append(uc.hook_add(UC_HOOK_MEM_READ, self._on_read, begin=begin, end=end - 1))
            self._handles.append(uc.hook_add(UC_HOOK_MEM_WRITE, self._on_write, begin=begin, end=end - 1))
        uc.ctl_flush_tb()  # code translated before the hooks existed would not call them

    def stop(self, emu) -> None:
        emu.handlers.update(self._saved)
        emu.stub_readers.remove(self._on_stub_read)
        emu.stub_writers.remove(self._on_stub_write)
        emu.copy_observers.remove(self._on_stub_copy)
        for handle in self._handles:
            emu.uc.hook_del(handle)
        self._handles = []
        emu.uc.ctl_flush_tb()
        # A load whose value was stored somewhere was a copy; any other was a read.
        for load in self._loads:
            target = self.copied if load.stored else self.reads
            for off in load.offs:
                if off is not None:
                    target[off].add(load.func)
                    if load.phase == "paint" and not load.stored:
                        self.painted.add(off)
        self._loads = []
        self._regs = {}
        self._live = {}
        self._copied_to = set()

    # ----- helpers -------------------------------------------------------

    def _map_bytes(self, buf: int, offsets) -> None:
        for i, off in enumerate(offsets):
            if off is None:
                self._live.pop(buf + i, None)
            else:
                self._live[buf + i] = off

    def _insn(self, eip: int) -> _Insn:
        info = self._insns.get(eip)
        if info is None:
            info, _ = _decode(bytes(self.emu.uc.mem_read(eip, 16)), eip)
            self._insns[eip] = info
        return info

    def _unchanged(self, start: int, end: int, family: str) -> bool:
        """Whether straight-line code from start (exclusive) to end leaves family alone."""
        key = (start, end, family)
        known = self._paths.get(key)
        if known is None:
            known = False
            if 0 < end - start < 256:
                code = bytes(self.emu.uc.mem_read(start, end - start + 16))
                at = start
                _, n = _decode(code, at)
                at += n
                while at < end:
                    info, n = _decode(code[at - start:], at)
                    if not info.straight or family in info.writes:
                        break
                    at += n
                known = at == end
            self._paths[key] = known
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

    def _credit(self, eip: int) -> int:
        func = self._function(eip)
        if func in COPIERS:
            # the frame is set up (push ebp; mov ebp, esp), so [ebp+4] is the return address
            func = self._function(self.emu.u32(self.emu.reg("ebp") + 4))
        return func

    def _touches(self, address: int, size: int) -> bool:
        live = self._live
        return address in live or address + size - 1 in live or (size > 2 and (address + 1 in live or address + 2 in live))

    # ----- hooks ---------------------------------------------------------

    def _on_read(self, uc, access, address, size, value, _user) -> None:
        if not self._touches(address, size):
            return
        live = self._live
        offs = [live.get(a) for a in range(address, address + size)]
        eip = self.emu.reg("eip")
        func = self._credit(eip)
        if func == CHECKSUM:
            self.checksummed.update(o for o in offs if o is not None)
            return
        info = self._insn(eip)
        if info.kind == "movs":
            # a string move: ESI is the address being read and EDI where it goes
            dest = self.emu.reg("edi") + (address - self.emu.reg("esi"))
            for i, off in enumerate(offs):
                if off is not None:
                    self._copied_to.add(dest + i)
                    self.copied[off].add(func)
            self._map_bytes(dest, offs)
            self.copies += 1
            return
        if info.kind == "load" and info.extend != "sx" or (info.kind == "load" and size == 4):
            data = bytes(self.emu.uc.mem_read(address, size))
            reg_offs: List[Optional[int]] = [None] * 4
            reg_vals: List[Optional[int]] = [None] * 4
            for i in range(size):
                if info.pos + i < 4:
                    reg_offs[info.pos + i] = offs[i]
                    reg_vals[info.pos + i] = data[i]
            if info.extend == "zx":
                for i in range(size, 4):
                    reg_vals[i] = 0
            load = _Load(eip, func, reg_offs, reg_vals, self.current)
            self._loads.append(load)
            self._regs[info.family] = load
            return
        for off in offs:
            if off is not None:
                self.reads[off].add(func)
                if self.current == "paint":
                    self.painted.add(off)

    def _on_write(self, uc, access, address, size, value, _user) -> None:
        eip = self.emu.reg("eip")
        new: Optional[List[Optional[int]]] = None
        if self._regs:
            info = self._insn(eip)
            load = self._regs.get(info.family) if info.kind == "store" else None
            if load is not None and self._unchanged(load.eip, eip, info.family):
                written = (value & ((1 << (8 * size)) - 1)).to_bytes(size, "little")
                new = []
                for i in range(size):
                    j = info.pos + i
                    ok = j < 4 and load.offs[j] is not None and load.values[j] == written[i]
                    new.append(load.offs[j] if ok else None)
                if any(o is not None for o in new):
                    load.stored = True
                    self.copies += 1
                else:
                    new = None
        if new is None and not self._touches(address, size):
            return
        for i in range(size):
            a = address + i
            if a in self._copied_to:
                self._copied_to.discard(a)  # the movs that mapped it is writing it
            elif new is not None and new[i] is not None:
                self._live[a] = new[i]
            else:
                self._live.pop(a, None)

    def _on_stub_read(self, stub, address, size) -> None:
        if self._quiet:
            return
        live = self._live
        hits = [live[a] for a in range(address, address + size) if a in live]
        if hits:
            func = self._function(stub[1])
            for off in hits:
                self.reads[off].add(func)
                if self.current == "paint":
                    self.painted.add(off)

    def _on_stub_write(self, stub, address, size) -> None:
        for a in range(address, address + size):
            self._live.pop(a, None)

    def _on_stub_copy(self, stub, src, dst, size) -> None:
        offs = [self._live.get(a) for a in range(src, src + size)]
        if any(o is not None for o in offs):
            self._map_bytes(dst, offs)
            func = self._function(stub[1]) if stub else 0
            for off in offs:
                if off is not None:
                    self.copied[off].add(func)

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
            painted = {i for i in range(len(item.payload)) if start + i in self.painted}
            out.append(RecordReads(item.id, item.offset, len(item.payload), header, read, path, copied, painted))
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
    painted: Set[int] = field(default_factory=set)  # payload offsets read while the chart was painted

    def loaded_only(self) -> List[int]:
        """Offsets read (or copied) but not used by the painter."""
        return [i for i in range(self.length) if (i in self.read or i in self.copied) and i not in self.painted]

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
    painted: Set[int] = field(default_factory=set)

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
            use.painted |= r.painted
    return dict(sorted(out.items()))
