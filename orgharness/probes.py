"""Probes that watch what the program does while it opens a file.

ReadTrace follows every byte of the file through the program (taint
tracking). Every `_lread` from the file marks the bytes it fills with the
file offsets they came from. From then on, each instruction passes the
marks on:

- a move (`mov`, `movzx`, `push`, `pop`, `movs`, `stos`, `lods`, `xchg`)
  carries them byte for byte, so copies are followed wherever they go;
- any other instruction (arithmetic, shifts, logic) gives every byte it
  writes the union of its inputs' marks, so values the program computes
  from file bytes (a colour rebuilt from three bytes, a size scaled by a
  factor) stay connected to those bytes;
- constants and `xor r, r` clear what they write; `lea` is arithmetic on
  its base and index registers.

An offset counts as *read* (used) when a value derived from it decides
something the program does:

- a branch, `setcc`, `cmovcc` or `adc` consumes flags that were computed from
  it (so `cmp [x], 3; jne …` uses x);
- it forms part of a memory address (an index, or a pointer taken from the
  file);
- it is passed to a Win32 call (`calls` says which, such as CreatePen) or a
  stub reads it (lstrcmpA, TextOutA).

Moving or converting a value (a unit conversion, rebuilding a colour from
three bytes) isn't a use: the result just carries the marks on. An offset
that was moved or converted but never used is *copied* ("kept"). Copies a
stub makes, and bytes the program pages out to its own temporary files, are
followed.

Pointers don't pass marks on: `mov eax, [ebx]` with a marked ebx is a use
of ebx, and gives eax the marks of the bytes it loads, not those of ebx. A
lookup in one of the program's tables (`[table + ecx*4]`, `[ecx + table]`)
does: the entry carries the index's marks too.

Control flow is followed within a function: after a conditional branch on
marked flags, writes in that function's frame take the condition's marks
until the paths meet again (the branch's post-dominator, from orgharness.cfg).
Loop exits, branches over more than MAX_CONDITION records, and record
headers don't take part, and a callee's writes aren't marked. The program's
two flag-bit helpers (FLAG_HELPERS) pass a value's marks to the flag word;
a constant `or`/`and`/`xor` on a flag word changes only the bits it touches.

    trace = ReadTrace()
    chart.open(data, probes=[trace], paint=True)
    trace.reads[offset]    # {function address, ...}
    trace.copied[offset]   # functions that only moved it
    trace.calls[offset]    # Win32 calls that received a value derived from it
    trace.painted          # offsets used while the chart was painted
    trace.printed          # offsets used drawing the metafile (what an OLE host prints)
    trace.saved[offset]    # where the program wrote it back in the saved file
"""

from __future__ import annotations

import bisect
from collections import defaultdict
from dataclasses import dataclass, field
from typing import Dict, FrozenSet, List, Optional, Set, Tuple

import capstone
from capstone import x86_const as cx
from unicorn import UC_HOOK_CODE, UC_HOOK_MEM_READ, UC_HOOK_MEM_WRITE

from . import cfg, disasm, opx
from .emu import STUB_BASE, STUB_SIZE

CHECKSUM = 0x4C0880  # the footer checksum reads every byte; reported apart from the real readers
# SetFlag(ptr, mask, value): sets mask in *ptr when value is non-zero, clears it otherwise.
# address -> size of the flag word
FLAG_HELPERS = {0x4E43FC: 4, 0x4E443E: 2}
IMAGE = (0x400000, 0x563000)  # a displacement in here is a table in the program
EMPTY: FrozenSet[int] = frozenset()
MAX_MARKS = 256  # a byte derived from more file bytes than this keeps only the first ones
MAX_CONDITION = 3  # implicit flows: branches decided by bytes of more records than this mark nothing

_MD = capstone.Cs(capstone.CS_ARCH_X86, capstone.CS_MODE_32)
_MD.detail = True

# capstone register -> (family, byte position, size)
_REG: Dict[int, Tuple[str, int, int]] = {}
for _fam, (_r32, _r16, _r8, _r8h) in {
    "a": ("EAX", "AX", "AL", "AH"), "b": ("EBX", "BX", "BL", "BH"),
    "c": ("ECX", "CX", "CL", "CH"), "d": ("EDX", "DX", "DL", "DH"),
    "si": ("ESI", "SI", None, None), "di": ("EDI", "DI", None, None), "bp": ("EBP", "BP", None, None),
}.items():
    _REG[getattr(cx, f"X86_REG_{_r32}")] = (_fam, 0, 4)
    _REG[getattr(cx, f"X86_REG_{_r16}")] = (_fam, 0, 2)
    if _r8:
        _REG[getattr(cx, f"X86_REG_{_r8}")] = (_fam, 0, 1)
        _REG[getattr(cx, f"X86_REG_{_r8h}")] = (_fam, 1, 1)

_MOVES = {cx.X86_INS_MOV, cx.X86_INS_MOVZX, cx.X86_INS_MOVSX, cx.X86_INS_PUSH, cx.X86_INS_POP}
_STRING = {
    cx.X86_INS_MOVSB: "movs", cx.X86_INS_MOVSW: "movs", cx.X86_INS_MOVSD: "movs",
    cx.X86_INS_STOSB: "stos", cx.X86_INS_STOSW: "stos", cx.X86_INS_STOSD: "stos",
    cx.X86_INS_LODSB: "lods", cx.X86_INS_LODSW: "lods", cx.X86_INS_LODSD: "lods",
}

Reg = Tuple[str, int, int]  # family, position, size


@dataclass
class _Insn:
    kind: str  # move, movs, stos, lods, xchg, clear, other
    src: List[Reg]  # registers whose value the instruction uses as data
    dst: List[Reg]  # registers it writes
    mem_read: bool = False
    mem_write: bool = False
    imm: bool = False  # a move whose source is a constant
    extend: Optional[str] = None  # "zx" or "sx"
    size: int = 4  # operand size of string ops and memory moves
    reads_flags: bool = False
    writes_flags: bool = False
    addr: Tuple[str, ...] = ()  # register families used to form a memory address
    mask: Optional[int] = None  # the constant of a `test`, `and`, `or` or `xor`
    op: Optional[str] = None  # "test", "and", "or" or "xor" when mask is set
    index: Tuple[str, ...] = ()  # registers that index a table in the image ([table + ecx*4], [ecx + table])
    branch: Optional[int] = None  # target of a conditional jump
    jump: Optional[int] = None  # target of an unconditional direct jump
    length: int = 0


def _decode(code: bytes, eip: int) -> _Insn:
    insn = next(_MD.disasm(code, eip, 1), None)
    if insn is None:
        return _Insn("other", [], [], length=1)
    info = _decode_kind(insn)
    info.length = insn.size
    if info.kind == "other":
        sizes = [o.size for o in insn.operands if o.type == cx.X86_OP_MEM]
        if sizes:
            info.size = sizes[0]
    if insn.group(capstone.CS_GRP_JUMP) and insn.operands and insn.operands[0].type == cx.X86_OP_IMM:
        if insn.id == cx.X86_INS_JMP:
            info.jump = insn.operands[0].imm
        elif cx.X86_REG_EFLAGS in insn.regs_read:
            info.branch = insn.operands[0].imm
    info.reads_flags = cx.X86_REG_EFLAGS in insn.regs_read
    info.writes_flags = cx.X86_REG_EFLAGS in insn.regs_write
    ops_by_id = {cx.X86_INS_TEST: "test", cx.X86_INS_AND: "and", cx.X86_INS_OR: "or", cx.X86_INS_XOR: "xor"}
    if insn.id in ops_by_id:
        imms = [o.imm for o in insn.operands if o.type == cx.X86_OP_IMM]
        if imms:
            info.mask = imms[0] & 0xFFFFFFFF
            info.op = ops_by_id[insn.id]
    if insn.id != cx.X86_INS_LEA and info.kind not in ("movs", "stos", "lods"):
        addr = set()
        for o in insn.operands:
            if o.type == cx.X86_OP_MEM:
                for r in (o.mem.base, o.mem.index):
                    if r in _REG:
                        addr.add(_REG[r][0])
        info.addr = tuple(sorted(addr))
        index = set()
        for o in insn.operands:
            if o.type == cx.X86_OP_MEM:
                if o.mem.index in _REG:
                    index.add(_REG[o.mem.index][0])
                elif o.mem.base in _REG and IMAGE[0] <= (o.mem.disp & 0xFFFFFFFF) < IMAGE[1]:
                    index.add(_REG[o.mem.base][0])  # [ecx + table]
        info.index = tuple(sorted(index))
    return info


def _decode_kind(insn) -> _Insn:
    eip = insn.address
    ops = insn.operands
    explicit_r = [_REG[o.reg] for o in ops if o.type == cx.X86_OP_REG and o.access & capstone.CS_AC_READ and o.reg in _REG]
    explicit_w = [_REG[o.reg] for o in ops if o.type == cx.X86_OP_REG and o.access & capstone.CS_AC_WRITE and o.reg in _REG]
    mem_read = any(o.type == cx.X86_OP_MEM and o.access & capstone.CS_AC_READ for o in ops)
    mem_write = any(o.type == cx.X86_OP_MEM and o.access & capstone.CS_AC_WRITE for o in ops)
    imm = any(o.type == cx.X86_OP_IMM for o in ops)

    string = _STRING.get(insn.id)
    if string:
        size = max((o.size for o in ops), default=4)
        if string == "stos":
            return _Insn("stos", [("a", 0, size)], [], False, True, size=size)
        if string == "lods":
            return _Insn("lods", [], [("a", 0, size)], True, False, size=size)
        return _Insn("movs", [], [], True, True, size=size)
    if insn.id in (cx.X86_INS_CMPSB, cx.X86_INS_CMPSW, cx.X86_INS_CMPSD, cx.X86_INS_SCASB,
                   cx.X86_INS_SCASW, cx.X86_INS_SCASD):
        src = [("a", 0, 4)] if insn.id in (cx.X86_INS_SCASB, cx.X86_INS_SCASW, cx.X86_INS_SCASD) else []
        return _Insn("other", src, [], True, False)

    implicit_r = [(_REG[r][0], 0, 4) for r in insn.regs_read if r in _REG and _REG[r][0] in "abcd"]
    implicit_w = [(_REG[r][0], 0, 4) for r in insn.regs_write if r in _REG and _REG[r][0] in "abcd"]

    if insn.id == cx.X86_INS_LEA:
        # lea is arithmetic on its base and index registers (`lea eax, [eax + eax*8]` is eax * 9)
        mem = next(o for o in ops if o.type == cx.X86_OP_MEM)
        regs = [_REG[r] for r in (mem.mem.base, mem.mem.index) if r in _REG]
        return _Insn("other", [(f, 0, 4) for f, _, _ in regs], explicit_w)
    if insn.id in (cx.X86_INS_XOR, cx.X86_INS_SUB, cx.X86_INS_SBB) and len(ops) == 2 \
            and all(o.type == cx.X86_OP_REG for o in ops) and ops[0].reg == ops[1].reg:
        return _Insn("clear" if insn.id != cx.X86_INS_SBB else "other", [] if insn.id != cx.X86_INS_SBB else explicit_r,
                     explicit_w)
    if insn.id == cx.X86_INS_XCHG:
        if all(o.type == cx.X86_OP_REG for o in ops):
            return _Insn("xchg", explicit_r, explicit_w)
        return _Insn("other", explicit_r, explicit_w, mem_read, mem_write)
    if insn.id in _MOVES:
        size = max((o.size for o in ops), default=4)
        ext = {cx.X86_INS_MOVZX: "zx", cx.X86_INS_MOVSX: "sx"}.get(insn.id)
        if insn.id == cx.X86_INS_PUSH:
            return _Insn("move", explicit_r, [], mem_read, True, imm, size=4)
        if insn.id == cx.X86_INS_POP:
            return _Insn("move", [], explicit_w, True, mem_write, size=4)
        return _Insn("move", explicit_r, explicit_w, mem_read, mem_write, imm, ext, size)
    if insn.group(capstone.CS_GRP_CALL):
        return _Insn("other", [], [], False, True)  # pushes the return address
    if insn.group(capstone.CS_GRP_JUMP) or insn.group(capstone.CS_GRP_RET):
        return _Insn("other", explicit_r, [], mem_read, False)
    if insn.id == cx.X86_INS_LEAVE:
        return _Insn("move", [], [("bp", 0, 4)], True, False)
    return _Insn("other", explicit_r + implicit_r, explicit_w + implicit_w, mem_read, mem_write)


# Shared by every trace: the program's code doesn't change.
_FUNCTIONS: Dict[int, int] = {}
_INSNS: Dict[int, "_Insn"] = {}


def _union(sets) -> FrozenSet[int]:
    out: Set[int] = set()
    for s in sets:
        if s:
            out |= s
            if len(out) > MAX_MARKS:
                return frozenset(sorted(out)[:MAX_MARKS])
    return frozenset(out) if out else EMPTY


class ReadTrace:
    def __init__(self, path: str = "C:\\CHART.OPX", save_path: str = "C:\\SAVED.OPX"):
        self.path = path.upper()
        self.save_path = save_path.upper()
        self.reads: Dict[int, Set[int]] = defaultdict(set)  # file offset -> functions that used it (not saving)
        self.copied: Dict[int, Set[int]] = defaultdict(set)  # file offset -> functions that moved it
        self.calls: Dict[int, Set[str]] = defaultdict(set)  # file offset -> Win32 calls given a value from it
        self.used_in: Dict[str, Set[int]] = defaultdict(set)  # phase -> file offsets used in it
        self.saved: Dict[int, Set[int]] = defaultdict(set)  # file offset -> where it went in the saved file
        self.checksummed: Set[int] = set()
        self.current = "open"
        self._mem: Dict[int, FrozenSet[int]] = {}  # address -> file offsets its byte came from
        self._regs: Dict[str, List[FrozenSet[int]]] = {}  # register family -> marks of its 4 bytes
        self._flags: FrozenSet[int] = EMPTY  # marks of the values the last flag-setting instruction used
        # Flag words set by the helpers, bit by bit: word address -> {mask: marks of the value that set it}
        self._bits: Dict[int, Dict[int, FrozenSet[int]]] = {}
        self._regbits: Dict[str, Dict[int, FrozenSet[int]]] = {}  # the same, for a word loaded into a register
        self._cur = None  # [eip, insn, function, src marks, bytes read, union read]
        self._handles: List[int] = []
        self._functions = _FUNCTIONS
        self._insns = _INSNS
        self._disk: Dict[str, Dict[int, FrozenSet[int]]] = {}  # the program's own files: position -> marks
        self._quiet = False
        self._flag = None  # inside a flag helper: (return address, flag word address, size, value marks, caller)
        self._regions: List[Tuple[int, int, FrozenSet[int]]] = []  # (join address, frame ebp, marks)
        self._implicit: Dict[int, FrozenSet[int]] = {}  # frame ebp -> marks of its open regions
        self._joins: Dict[int, Optional[int]] = {}
        self._record_starts: List[int] = []
        self._headers: FrozenSet[int] = frozenset()

    def phase(self, name: str) -> None:
        self.current = name

    @property
    def painted(self) -> Set[int]:
        return self.used_in["paint"]

    @property
    def printed(self) -> Set[int]:
        return self.used_in["metafile"]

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
                    for i in range(n):
                        self._mem[buf + i] = frozenset((pos + i,))
                else:
                    disk = self._disk.get(path, {})
                    for i in range(n):
                        self._set(buf + i, disk.get(pos + i, EMPTY))
            return n

        def traced_lwrite(e, handle, buf, count):
            entry = e.handles.get(handle)
            path, pos = (entry[0], entry[1]) if entry else (None, None)
            marks = [self._mem.get(a, EMPTY) for a in range(buf, buf + count)]
            self._quiet = True  # writing to a file moves the bytes; it doesn't use them
            try:
                n = lwrite(e, handle, buf, count)
            finally:
                self._quiet = False
            if entry and path == self.save_path and n not in (0, 0xFFFFFFFF):
                for i, m in enumerate(marks[:n]):
                    for off in m:
                        self.saved[off].add(pos + i)
            if entry and path != self.path and n not in (0, 0xFFFFFFFF):
                disk = self._disk.setdefault(path, {})
                func = self._function(e.in_stub[1]) if e.in_stub else 0
                for i, m in enumerate(marks[:n]):
                    if m:
                        disk[pos + i] = m
                        for off in m:
                            self.copied[off].add(func)
                    else:
                        disk.pop(pos + i, None)
            return n

        # where each record starts, and its header bytes, for the implicit-flow rules
        self._record_starts, self._headers = [], frozenset()
        try:
            tree = opx.parse(bytes(emu.files[self.path]))
        except (KeyError, opx.OpxError):
            tree = None
        if tree is not None:
            headers = set(range(0, 4))
            for item, _ in tree.root.walk():
                if item is tree.root:
                    continue
                self._record_starts.append(item.offset)
                headers.update(range(item.offset, item.payload_offset))
                if item.end_offset is not None:
                    headers.update(range(item.end_offset, item.end_offset + 2))
            self._record_starts.sort()
            self._headers = frozenset(headers)
        emu.handlers["_lread"] = (traced_lread, n_lread)
        emu.handlers["_lwrite"] = (traced_lwrite, n_lwrite)
        emu.stub_readers.append(self._on_stub_read)
        emu.stub_writers.append(self._on_stub_write)
        emu.copy_observers.append(self._on_stub_copy)
        emu.call_observers.append(self._on_call)
        # All hooks are added before the run starts: adding hooks or flushing
        # translated code during a run can restart a `rep movs` from the beginning.
        uc = emu.uc
        self._handles += [
            uc.hook_add(UC_HOOK_CODE, self._on_code),
            uc.hook_add(UC_HOOK_MEM_READ, self._on_read),
            uc.hook_add(UC_HOOK_MEM_WRITE, self._on_write),
        ]
        uc.ctl_flush_tb()  # code translated before the hooks existed would not call them

    def stop(self, emu) -> None:
        self._finish()
        emu.handlers.update(self._saved)
        emu.stub_readers.remove(self._on_stub_read)
        emu.stub_writers.remove(self._on_stub_write)
        emu.copy_observers.remove(self._on_stub_copy)
        emu.call_observers.remove(self._on_call)
        for handle in self._handles:
            emu.uc.hook_del(handle)
        self._handles = []
        emu.uc.ctl_flush_tb()
        self._mem = {}
        self._regs = {}
        self._flags = EMPTY
        self._bits = {}
        self._regbits = {}
        self._regions = []
        self._implicit = {}

    # ----- helpers -------------------------------------------------------

    def _set(self, address: int, marks: FrozenSet[int]) -> None:
        if marks:
            self._mem[address] = marks
        else:
            self._mem.pop(address, None)

    def _reg(self, r: Reg) -> List[FrozenSet[int]]:
        fam, pos, size = r
        bytes_ = self._regs.get(fam)
        return bytes_[pos:pos + size] if bytes_ else [EMPTY] * size

    def _set_reg(self, r: Reg, marks: List[FrozenSet[int]]) -> None:
        fam, pos, size = r
        if self._implicit:
            extra = self._implicit.get(self.emu.reg("ebp"))
            if extra:
                marks = [_union((m, extra)) for m in list(marks) + [EMPTY] * (size - len(marks))]
        bytes_ = self._regs.get(fam)
        if bytes_ is None:
            if not any(marks):
                return
            bytes_ = self._regs[fam] = [EMPTY] * 4
        bytes_[pos:pos + size] = marks[:size] + [EMPTY] * (size - len(marks))
        if not any(bytes_):
            del self._regs[fam]

    def _insn(self, eip: int) -> _Insn:
        info = self._insns.get(eip)
        if info is None:
            info = self._insns[eip] = _decode(bytes(self.emu.uc.mem_read(eip, 16)), eip)
        return info

    def _function(self, eip: int) -> int:
        f = self._functions.get(eip)
        if f is None:
            try:
                f = disasm.function_start(eip)
            except ValueError:
                f = eip
            self._functions[eip] = f
        return f

    def _use(self, marks, func: int) -> None:
        if self._flag is not None:
            return  # the helper testing its value is plumbing, not a use
        self.used_in[self.current].update(marks)
        if self.current == "save":
            return  # the saver testing a value to write it back isn't a use of it
        for off in marks:
            self.reads[off].add(func)

    # ----- instructions --------------------------------------------------

    def _on_code(self, uc, address, size, _user) -> None:
        if STUB_BASE <= address < STUB_BASE + STUB_SIZE:
            return  # a stub or a return to the emulator; _on_call handles stubs
        self._finish()
        if self._regions:
            self._close_regions(address)
        flag = self._flag
        if flag is not None and address == flag[0]:
            self._flag = None  # back from the helper
        if address in FLAG_HELPERS and self._flag is None:
            esp = self.emu.reg("esp")
            ret, ptr, mask, _ = (self.emu.u32(esp + 4 * i) for i in range(4))
            marks = _union(self._mem.get(a, EMPTY) for a in range(esp + 12, esp + 16))
            caller = self._function(ret)
            for off in marks:
                self.copied[off].add(caller)
            self._flag = (ret, ptr, FLAG_HELPERS[address], marks, caller)
            if marks:
                # mark the flag word now: when the bit already has the right value the helper writes nothing
                for a in range(ptr, ptr + FLAG_HELPERS[address]):
                    self._set(a, _union((self._mem.get(a, EMPTY), marks)))
            bits = self._bits.setdefault(ptr, {})
            bits[mask & 0xFFFF] = marks
        if not self._mem and not self._regs and not self._flags and self._flag is None and not self._regions:
            return  # nothing is marked anywhere, so nothing can change
        info = self._insn(address)
        src = [self._reg(r) for r in info.src]
        bits = [self._regbits.get(r[0]) for r in info.src] if self._regbits else None
        index = _union(_union(self._reg((f, 0, 4))) for f in info.index) if info.index and self._regs else EMPTY
        self._cur = [address, info, None, src, [], EMPTY, None, bits, index]
        if info.addr and self._regs:
            # a marked value used to form an address: an index or a pointer the file chose
            marks = _union(_union(self._reg((f, 0, 4))) for f in info.addr)
            if marks:
                self._use(marks, self._function(address))

    def _finish(self) -> None:
        """Apply the instruction that just ran to the registers it wrote."""
        cur = self._cur
        if cur is None:
            return
        self._cur = None
        eip, info, func, src, read_bytes, read_union = cur[:6]
        if func is None:
            func = cur[2] = self._function(eip)
        if func == CHECKSUM:
            self.checksummed.update(read_union)
            return
        kind = info.kind
        for r in info.dst:
            self._regbits.pop(r[0], None)
        if kind == "move" and info.dst and info.mem_read and cur[6] is not None:
            word, shift = cur[6]
            if shift == 0:
                self._regbits[info.dst[0][0]] = self._bits[word]
        if kind == "move" or kind == "lods":
            if info.dst:
                dst = info.dst[0]
                if info.mem_read:
                    marks = read_bytes[: info.size]
                elif info.imm or not src:
                    marks = []
                else:
                    marks = src[0]
                marks = list(marks)
                if cur[8] and info.mem_read:
                    marks = [_union((m, cur[8])) for m in marks]  # a table entry the index chose
                if info.extend and marks:
                    high = marks[-1] if info.extend == "sx" else EMPTY
                    marks = marks + [high] * (dst[2] - len(marks))
                self._set_reg(dst, marks)
                moved = _union(marks)
                if moved:
                    for off in moved:
                        self.copied[off].add(func)
            return
        if kind == "xchg":
            if len(info.dst) == 2:
                a, b = (self._reg(r) for r in info.dst)
                self._set_reg(info.dst[0], b)
                self._set_reg(info.dst[1], a)
            return
        if kind == "clear":
            for r in info.dst:
                self._set_reg(r, [])
            return
        if kind in ("movs", "stos"):
            return
        # anything else combines its inputs: what it writes, flags included, gets their union
        marks = _union([_union(s) for s in src] + [read_union, cur[8]])
        if info.mask is not None and info.op in ("test", "and"):
            marks = self._select_bits(cur, info, marks)
        if info.reads_flags and self._flags:
            self._use(self._flags, func)  # a branch, setcc, cmovcc or adc decided by marked values
            if info.branch is not None:
                self._open_region(eip, info, self._flags)
            if not info.writes_flags:
                marks = _union((marks, self._flags))
        for r in info.dst:
            self._set_reg(r, [marks] * r[2])
        if info.writes_flags:
            self._flags = marks
        if marks:
            for off in marks:
                self.copied[off].add(func)

    # ----- control flow --------------------------------------------------

    def _record_of(self, off: int) -> int:
        i = bisect.bisect_right(self._record_starts, off) - 1
        return self._record_starts[i] if i >= 0 else -1

    def _join(self, eip: int, info: _Insn) -> Optional[int]:
        """Where the two paths of a conditional branch meet: its block's immediate
        post-dominator (cfg.EXIT when they only meet by returning), or None for a
        loop exit, whose loop body would otherwise all depend on the loop's bound."""
        if eip in self._joins:
            return self._joins[eip]
        join, loop_exit = cfg.branch_info(eip)
        if loop_exit:
            join = None
        self._joins[eip] = join
        return join

    def _open_region(self, eip: int, info: _Insn, marks: FrozenSet[int]) -> None:
        marks = marks - self._headers  # record ids and lengths are structure, not data
        if not marks:
            return
        records = {self._record_of(off) for off in marks}
        if len(records) > MAX_CONDITION:
            return  # decided by many records at once: a reading loop, a search
        join = self._join(eip, info)
        if join is None:
            return
        self._regions.append((join, self.emu.reg("ebp"), marks))
        self._rebuild_implicit()

    def _close_regions(self, address: int) -> None:
        ebp, esp = self.emu.reg("ebp"), self.emu.reg("esp")
        kept = [r for r in self._regions if not (r[0] == address and r[1] == ebp) and esp < r[1]]
        if len(kept) != len(self._regions):
            self._regions = kept
            self._rebuild_implicit()

    def _rebuild_implicit(self) -> None:
        frames: Dict[int, List[FrozenSet[int]]] = defaultdict(list)
        for _, ebp, marks in self._regions:
            frames[ebp].append(marks)
        self._implicit = {ebp: _union(ms) for ebp, ms in frames.items()}

    def _change_bits(self, word: int, address: int, info: _Insn, src) -> None:
        """`or`/`and`/`xor` of a constant into a tracked flag word: only the bits it can
        change get new marks, those of whatever decided the change."""
        shift = 8 * (address - word)
        width = 8 * (info.size or 4)
        mask = (info.mask & ((1 << width) - 1)) << shift
        if info.op == "and":
            mask = ~mask & (((1 << width) - 1) << shift)
        mask &= 0xFFFFFFFF
        if not mask:
            return
        marks = _union([_union(s) for s in src] + [self._implicit.get(self.emu.reg("ebp"), EMPTY)])
        bits = self._bits[word]
        for key in list(bits):
            if key & mask:
                if key & ~mask:
                    rest = bits.pop(key)
                    bits[key & ~mask] = rest  # the bits this write doesn't touch keep their marks
                else:
                    del bits[key]
        bits[mask] = marks

    def _select_bits(self, cur, info, marks: FrozenSet[int]) -> FrozenSet[int]:
        """`test`/`and` with a constant on a flag word: keep the marks of the bits it selects."""
        bits = None
        shift = 0
        if cur[6] is not None:  # the word is in memory: test byte ptr [x + 1], 4
            word, offset = cur[6]
            bits, shift = self._bits.get(word), 8 * offset
        elif cur[7]:
            bits = next((b for b in cur[7] if b), None)
        if not bits:
            return marks
        mask = info.mask << shift
        from_bits = _union(bits.values())
        chosen = [m for bit, m in bits.items() if bit & mask]
        return _union([marks - from_bits] + chosen)

    def _on_read(self, uc, access, address, size, value, _user) -> None:
        cur = self._cur
        if cur is None:
            return
        mem = self._mem
        marks = [mem.get(a, EMPTY) for a in range(address, address + size)]
        if self._bits:
            for word in self._bits:
                if word <= address < word + 4:
                    cur[6] = (word, address - word)
                    break
        if cur[1].kind == "movs":
            cur[4] = marks  # the element being moved; the write that follows uses it
        else:
            cur[4] = cur[4] + marks
        if any(marks):
            cur[5] = _union([cur[5]] + marks)

    def _on_write(self, uc, access, address, size, value, _user) -> None:
        cur = self._cur
        if cur is None:
            if self._mem:
                for a in range(address, address + size):
                    self._mem.pop(a, None)
            return
        eip, info, func, src, read_bytes, read_union = cur[:6]
        kind = info.kind
        if self._bits and self._flag is None:
            for word in [w for w in self._bits if w < address + size and address < w + 4]:
                if info.op in ("or", "and", "xor") and info.mask is not None and info.mem_write:
                    self._change_bits(word, address, info, src)
                else:
                    del self._bits[word]  # overwritten some other way: the bits are unknown
        if kind == "movs":
            marks = list(read_bytes[:size])
        elif kind == "stos":
            marks = list(src[0][:size]) if src else []
        elif kind == "move":
            if info.imm:
                marks = []
            elif info.mem_read:  # push [mem]
                marks = list(read_bytes[:size])
                if cur[8]:
                    marks = [_union((m, cur[8])) for m in marks]
            else:
                marks = list(src[0][:size]) if src else []
        else:
            m = _union([_union(s) for s in src] + [read_union])
            marks = [m] * size
        marks += [EMPTY] * (size - len(marks))
        flag = self._flag
        if flag is not None and flag[1] <= address < flag[1] + flag[2]:
            marks = [_union((m, flag[3])) for m in marks]
        if self._implicit:
            extra = self._implicit.get(self.emu.reg("ebp"))
            if extra:
                marks = [_union((m, extra)) for m in marks]
        moved = False
        for i in range(size):
            self._set(address + i, marks[i])
            moved = moved or bool(marks[i])
        if moved and kind in ("move", "movs", "stos"):
            if cur[2] is None:
                cur[2] = self._function(eip)
            for m in marks:
                for off in m:
                    self.copied[off].add(cur[2])

    # ----- stubs ---------------------------------------------------------

    def _on_call(self, name, args, caller, esp) -> None:
        self._finish()
        marks = _union(self._mem.get(a, EMPTY) for a in range(esp + 4, esp + 4 + 4 * len(args)))
        if marks and name not in ("_lwrite", "_lread", "GlobalReAlloc", "GlobalAlloc", "GlobalLock",
                                  "GlobalUnlock", "GlobalFree", "GlobalSize", "GlobalHandle", "GlobalFlags"):
            func = self._function(caller)
            self._use(marks, func)
            for off in marks:
                self.calls[off].add(name)
        # the stub's return value and the registers it may change carry no marks
        for fam in ("a", "c", "d"):
            self._regs.pop(fam, None)

    def _on_stub_read(self, stub, address, size) -> None:
        if self._quiet:
            return
        marks = _union(self._mem.get(a, EMPTY) for a in range(address, address + size))
        if marks:
            self._use(marks, self._function(stub[1]))
            for off in marks:
                self.calls[off].add(stub[0])

    def _on_stub_write(self, stub, address, size) -> None:
        for a in range(address, address + size):
            self._mem.pop(a, None)

    def _on_stub_copy(self, stub, src, dst, size) -> None:
        marks = [self._mem.get(a, EMPTY) for a in range(src, src + size)]
        func = self._function(stub[1]) if stub else 0
        for i, m in enumerate(marks):
            self._set(dst + i, m)
            for off in m:
                self.copied[off].add(func)

    # ----- results -------------------------------------------------------

    def record_reads(self, data: bytes) -> List["RecordReads"]:
        """For each record in the file, which payload offsets were used and by what."""
        out = []
        for item, path in _records_with_paths(opx.parse(data)):
            start = item.payload_offset
            read: Dict[int, Set[int]] = {}
            copied: Dict[int, Set[int]] = {}
            calls: Dict[int, Set[str]] = {}
            for i in range(len(item.payload)):
                if self.reads.get(start + i):
                    read[i] = set(self.reads[start + i])
                if self.copied.get(start + i):
                    copied[i] = set(self.copied[start + i])
                if self.calls.get(start + i):
                    calls[i] = set(self.calls[start + i])
            header = any(self.reads.get(off) for off in range(item.offset, start))
            painted = {i for i in range(len(item.payload)) if start + i in self.painted}
            printed = {i for i in range(len(item.payload)) if start + i in self.printed}
            saved = {i: set(self.saved[start + i]) for i in range(len(item.payload)) if self.saved.get(start + i)}
            out.append(RecordReads(item.id, item.offset, len(item.payload), header, read, path, copied,
                                   painted, calls, printed, saved))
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
    header_read: bool  # the program used this record's id or length
    read: Dict[int, Set[int]]  # payload offset -> functions that used it
    path: str = ""  # the sections the record is in, such as "4003/4006"
    copied: Dict[int, Set[int]] = field(default_factory=dict)  # payload offset -> functions that moved it
    painted: Set[int] = field(default_factory=set)  # payload offsets used while the chart was painted
    calls: Dict[int, Set[str]] = field(default_factory=dict)  # payload offset -> Win32 calls given it
    printed: Set[int] = field(default_factory=set)  # payload offsets used drawing the metafile
    saved: Dict[int, Set[int]] = field(default_factory=dict)  # payload offset -> positions in the saved file

    def unread(self) -> List[int]:
        """Offsets the program neither used, moved nor saved."""
        return [i for i in range(self.length) if i not in self.read and i not in self.copied and i not in self.saved]

    def copied_only(self) -> List[int]:
        """Offsets moved or converted, but never used, and not written to the saved file."""
        return [i for i in sorted(self.copied) if i not in self.read and i not in self.saved]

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
    """What the program did with one record id in one place, over many files."""

    id: int
    path: str
    lengths: Set[int]
    seen: int  # how many records of this id were traced here
    header_read: int  # in how many of them the program used the header
    read: Dict[int, Set[int]]  # payload offset -> functions that used it in any file
    present: Dict[int, int]  # payload offset -> in how many records it existed
    copied: Dict[int, Set[int]] = field(default_factory=lambda: defaultdict(set))
    painted: Set[int] = field(default_factory=set)
    calls: Dict[int, Set[str]] = field(default_factory=lambda: defaultdict(set))
    printed: Set[int] = field(default_factory=set)
    saved: Set[int] = field(default_factory=set)  # payload offsets that reached the saved file

    def never_read(self) -> List[int]:
        """Offsets that no file had used, moved or saved."""
        return [i for i in sorted(self.present) if i not in self.read and i not in self.copied and i not in self.saved]

    def copied_only(self) -> List[int]:
        """Offsets kept in memory but never used, and not written to the saved file."""
        return [i for i in sorted(self.copied) if i not in self.read and i not in self.saved]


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
            for i, names in r.calls.items():
                use.calls[i] |= names
            use.painted |= r.painted
            use.printed |= r.printed
            use.saved |= set(r.saved)
    return dict(sorted(out.items()))
