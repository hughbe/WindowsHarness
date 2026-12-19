"""NDR, the data representation of DCE RPC, as Windows NT 4.0's RPC run-time (RPCRT4.DLL) marshals it for the stubs
MIDL generates: the interpreted ones (NdrClientCall, with an Oi procedure format string) and the inline ones, which
call the run-time's helpers for each type (NdrPointerMarshall, NdrGetBuffer, NdrSendReceive and the rest).

Both are driven by the stub's type format string (MIDL's `__MIDL_TypeFormatString`): a description of each type
in format characters (FC_*). Marshalling reads the program's memory and writes NDR; unmarshalling reads NDR and
writes the program's memory, allocating what an [out] pointer points to with the stub's MIDL_user_allocate. The
wire data is little-endian NDR 2.0, aligned from the start of the call's data.

`Writer` and `Reader` are the same representation for Python: a server (rpcrt4.serve) reads its request and writes
its reply with them."""

from __future__ import annotations

import struct
from typing import List, Optional

from .winapi import HANDLERS

# format characters
FC_BYTE, FC_CHAR, FC_SMALL, FC_USMALL, FC_WCHAR, FC_SHORT, FC_USHORT = 0x01, 0x02, 0x03, 0x04, 0x05, 0x06, 0x07
FC_LONG, FC_ULONG, FC_FLOAT, FC_HYPER, FC_DOUBLE, FC_ENUM16, FC_ENUM32 = 0x08, 0x09, 0x0A, 0x0B, 0x0C, 0x0D, 0x0E
FC_IGNORE, FC_ERROR_STATUS_T = 0x0F, 0x10
FC_RP, FC_UP, FC_OP, FC_FP = 0x11, 0x12, 0x13, 0x14
FC_STRUCT, FC_PSTRUCT, FC_CSTRUCT, FC_CPSTRUCT, FC_CVSTRUCT, FC_BOGUS_STRUCT = 0x15, 0x16, 0x17, 0x18, 0x19, 0x1A
FC_CARRAY, FC_CVARRAY, FC_SMFARRAY, FC_LGFARRAY, FC_SMVARRAY, FC_LGVARRAY, FC_BOGUS_ARRAY = (
    0x1B, 0x1C, 0x1D, 0x1E, 0x1F, 0x20, 0x21)
FC_C_CSTRING, FC_C_WSTRING = 0x22, 0x25
FC_IP, FC_CONSTANT_IID = 0x2F, 0x5A  # an interface pointer, and the form whose IID follows it
FC_CSTRING, FC_WSTRING = 0x26, 0x29
FC_ENCAPSULATED_UNION, FC_NON_ENCAPSULATED_UNION = 0x2A, 0x2B
FC_BIND_CONTEXT, FC_BIND_GENERIC, FC_BIND_PRIMITIVE, FC_AUTO_HANDLE, FC_CALLBACK_HANDLE = 0x30, 0x31, 0x32, 0x33, 0x34
FC_POINTER, FC_ALIGNM2, FC_ALIGNM4, FC_ALIGNM8 = 0x36, 0x37, 0x38, 0x39
FC_STRUCTPAD1, FC_STRUCTPAD7 = 0x3D, 0x43
FC_NO_REPEAT, FC_FIXED_REPEAT, FC_VARIABLE_REPEAT = 0x46, 0x47, 0x48
FC_FIXED_OFFSET, FC_VARIABLE_OFFSET, FC_PP = 0x49, 0x4A, 0x4B
FC_EMBEDDED_COMPLEX = 0x4C
FC_IN_PARAM, FC_IN_PARAM_BASETYPE, FC_IN_PARAM_NO_FREE_INST, FC_IN_OUT_PARAM = 0x4D, 0x4E, 0x4F, 0x50
FC_OUT_PARAM, FC_RETURN_PARAM, FC_RETURN_PARAM_BASETYPE = 0x51, 0x52, 0x53
FC_DEREFERENCE, FC_DIV_2, FC_MULT_2, FC_ADD_1, FC_SUB_1 = 0x54, 0x55, 0x56, 0x57, 0x58
FC_END, FC_PAD = 0x5B, 0x5C

# pointer attributes
FC_ALLOCATE_ALL_NODES, FC_DONT_FREE, FC_ALLOCED_ON_STACK, FC_SIMPLE_POINTER, FC_POINTER_DEREF = 1, 2, 4, 8, 0x10

# a base type's size and struct format
BASE = {FC_BYTE: "B", FC_CHAR: "B", FC_SMALL: "b", FC_USMALL: "B", FC_WCHAR: "H", FC_SHORT: "h", FC_USHORT: "H",
        FC_LONG: "i", FC_ULONG: "I", FC_FLOAT: "f", FC_HYPER: "q", FC_DOUBLE: "d", FC_ENUM16: "H", FC_ENUM32: "I",
        FC_ERROR_STATUS_T: "I"}

IID_IUNKNOWN = bytes(8) + bytes.fromhex("c000000000000046")

# the conformance kinds of a correlation descriptor's first byte
FC_NORMAL_CONFORMANCE, FC_POINTER_CONFORMANCE, FC_TOP_LEVEL_CONFORMANCE, FC_CONSTANT_CONFORMANCE = 0, 0x10, 0x20, 0x40


def size_of(fc: int) -> int:
    return struct.calcsize("<" + BASE[fc])


class StubDataError(Exception):
    """The NDR data doesn't match the type: RPC_X_BAD_STUB_DATA."""


# ----- NDR in Python --------------------------------------------------------------------------------------------


class Writer:
    """NDR data being written, with the 4-byte referent IDs of unique pointers counted from 0x20000."""

    code_page = 1252  # the code page of the call's 8-bit strings, where the protocol gives one (MS-OXNSPI 3.1.4.3)

    def __init__(self):
        self.data = bytearray()
        self.referent = 0x20000

    def align(self, n: int) -> None:
        self.data += bytes(-len(self.data) % n)

    def put(self, fc: int, value) -> None:
        code = BASE[fc]
        self.align(struct.calcsize(code))
        self.data += struct.pack("<" + code, value)

    def u8(self, v): self.put(FC_BYTE, v)
    def u16(self, v): self.put(FC_USHORT, v)
    def u32(self, v): self.put(FC_ULONG, v & 0xFFFFFFFF)
    def i32(self, v): self.put(FC_LONG, v)

    def bytes(self, raw: bytes) -> None:
        self.data += raw

    def pointer(self, present: bool) -> bool:
        """A unique or full pointer's referent ID: 0 for NULL."""
        if present:
            self.u32(self.referent)
            self.referent += 4
        else:
            self.u32(0)
        return present

    def cstring(self, text: Optional[bytes]) -> None:
        """A conformant varying string ([string] char*), its NUL included."""
        raw = text + b"\0"
        self.u32(len(raw)), self.u32(0), self.u32(len(raw))
        self.bytes(raw)

    def wstring(self, text: str) -> None:
        raw = (text + "\0").encode("utf-16-le")
        self.u32(len(raw) // 2), self.u32(0), self.u32(len(raw) // 2)
        self.bytes(raw)

    def context(self, wire: bytes) -> None:
        self.align(4)
        self.bytes(wire)


class Reader:
    code_page = 1252  # the code page of the call's 8-bit strings, where the protocol gives one (MS-OXNSPI 3.1.4.3)

    def __init__(self, data: bytes):
        self.data, self.at = bytes(data), 0

    def align(self, n: int) -> None:
        self.at += -self.at % n

    def get(self, fc: int):
        code = BASE[fc]
        size = struct.calcsize(code)
        self.align(size)
        if self.at + size > len(self.data):
            raise StubDataError(f"NDR data ends at {self.at:#x}")
        (value,) = struct.unpack_from("<" + code, self.data, self.at)
        self.at += size
        return value

    def u8(self): return self.get(FC_BYTE)
    def u16(self): return self.get(FC_USHORT)
    def u32(self): return self.get(FC_ULONG)
    def i32(self): return self.get(FC_LONG)

    def bytes(self, n: int) -> bytes:
        if self.at + n > len(self.data):
            raise StubDataError(f"NDR data ends at {self.at:#x}")
        raw = self.data[self.at:self.at + n]
        self.at += n
        return raw

    def pointer(self) -> bool:
        return self.u32() != 0

    def cstring(self) -> bytes:
        maximum, offset, actual = self.u32(), self.u32(), self.u32()
        raw = self.bytes(actual)
        return raw[:-1] if raw.endswith(b"\0") else raw

    def wstring(self) -> str:
        maximum, offset, actual = self.u32(), self.u32(), self.u32()
        text = self.bytes(2 * actual).decode("utf-16-le")
        return text[:-1] if text.endswith("\0") else text

    def context(self) -> bytes:
        self.align(4)
        return self.bytes(20)


# ----- the program's memory <-> NDR, by the type format string ---------------------------------------------------


class Engine:
    """One call's marshalling: the stub descriptor's type format string, the call's stack (for top-level
    conformance), and the binding the call goes on (for the context handles it unmarshals)."""

    def __init__(self, emu, stub_desc: int, stack: int = 0, bind: int = 0, absolute: bool = False,
                 counts: Optional[tuple] = None):
        """`absolute`: type offsets are addresses (an inline stub passes the helpers a pointer into the format
        string). `counts`: the stub message's MaxCount and ActualCount, which an inline stub sets for a top-level
        array in place of a stack."""
        self.emu, self.desc, self.stack, self.bind, self.counts = emu, stub_desc, stack, bind, counts
        self.types = 0 if absolute else emu.u32(stub_desc + 0x20)  # MIDL_STUB_DESC.pFormatTypes
        self.allocate = emu.u32(stub_desc + 4)  # pfnAllocate (MIDL_user_allocate)
        self.deferred: List = []
        # An interface pointer (FC_IP) is marshalled by OLE (ndrole.py): the call's `ole`, with marshal, unmarshal and
        # size_max for the process. `sizing`: only the buffer's size is wanted (NdrInterfacePointerBufferSize).
        self.ole = None
        self.sizing = False
        # The struct that holds the pointer whose pointee is being marshalled: an FC_POINTER_CONFORMANCE
        # descriptor's offset is from it (Wine's ComputeConformance with pStubMsg->Memory).
        self.container: Optional[int] = None

    def fc(self, off: int) -> int:
        return self.emu.read(self.types + off, 1)[0]

    def s16(self, off: int) -> int:
        return struct.unpack("<h", self.emu.read(self.types + off, 2))[0]

    def u16(self, off: int) -> int:
        return struct.unpack("<H", self.emu.read(self.types + off, 2))[0]

    def target(self, off: int) -> int:
        """The type an offset field at `off` names (offsets are relative to themselves)."""
        return off + self.s16(off)

    def alloc(self, size: int) -> int:
        if self.allocate:
            return self.emu.call(self.allocate, max(size, 1))
        return self.emu.alloc(max(size, 1))

    # correlation descriptors (size_is, length_is)

    def correlation(self, off: int, memory: int, variance: str = "size") -> int:
        """The value a 4-byte correlation descriptor at `off` gives, relative to `memory` (the struct, for normal
        conformance) or the stack (top-level)."""
        emu = self.emu
        kind, op, offset = self.fc(off), self.fc(off + 1), self.s16(off + 2)
        if kind & 0xF0 == FC_CONSTANT_CONFORMANCE:
            return (op << 16) | (offset & 0xFFFF)
        if kind & 0xF0 == FC_TOP_LEVEL_CONFORMANCE and not self.stack and self.counts is not None:
            return self.counts[0 if variance == "size" else 1]
        base = self.stack if kind & 0xF0 == FC_TOP_LEVEL_CONFORMANCE else memory
        if kind & 0xF0 == FC_POINTER_CONFORMANCE and self.container is not None:
            base = self.container  # the value is in the struct holding the pointer, not where it points
        address = base + offset
        fc = kind & 0x0F
        if op == FC_DEREFERENCE or (kind & 0xF0 == FC_POINTER_CONFORMANCE and self.container is None):
            address = emu.u32(address)
        code = BASE.get(fc, "I")
        value = struct.unpack("<" + code, emu.read(address, struct.calcsize(code)))[0]
        return {FC_DIV_2: value // 2, FC_MULT_2: value * 2, FC_ADD_1: value + 1, FC_SUB_1: value - 1}.get(op, value)

    # ----- the shape of types ----------------------------------------------------------------------------------

    def is_pointer(self, off: int) -> bool:
        return self.fc(off) in (FC_RP, FC_UP, FC_OP, FC_FP)

    def pointee_type(self, off: int) -> int:
        return off + 2 if self.fc(off + 1) & FC_SIMPLE_POINTER else self.target(off + 2)

    def pointer_layout(self, at: int) -> tuple:
        """An FC_PP pointer layout at `at`: its entries, and where the layout ends. Each entry is (iterations or None
        for an array's element count, increment, offset of the first element, [(offset in memory, pointer type)]);
        a pointer that doesn't repeat has one iteration."""
        entries = []
        at += 2  # FC_PP, FC_PAD
        while self.fc(at) != FC_END:
            kind = self.fc(at)
            if kind == FC_NO_REPEAT:
                entries.append((1, 0, 0, [(self.s16(at + 2), at + 6)]))
                at += 10
            elif kind in (FC_FIXED_REPEAT, FC_VARIABLE_REPEAT):
                if kind == FC_FIXED_REPEAT:
                    iterations, at = self.u16(at + 2), at + 4
                else:
                    iterations, at = None, at + 2
                increment, first, count = self.u16(at), self.u16(at + 2), self.u16(at + 4)
                at += 6
                entries.append((iterations, increment, first, [(self.s16(at + 8 * i), at + 8 * i + 4)
                                                               for i in range(count)]))
                at += 8 * count
            else:
                raise NotImplementedError(f"pointer layout {kind:#04x} at {at:#x}")
        return entries, at + 1

    def layout_pointers(self, entries: list, memory: int, elements: int = 1) -> List[tuple]:
        """Where the pointers of a pointer layout are, for a struct or array at `memory`: (field address, type). A
        pointer's offset is from `memory` to the pointer in the first element: it already counts the array's own
        offset in the struct."""
        out = []
        for iterations, increment, first, pointers in entries:
            for i in range(elements if iterations is None else iterations):
                for offset, desc in pointers:
                    out.append((memory + i * increment + offset, desc))
        return out

    def array(self, off: int) -> dict:
        """An array type's parts: alignment, element size, conformance and variance descriptors (or None), fixed
        count, pointer layout entries and the element (("base", fc) or ("complex", type offset))."""
        fc = self.fc(off)
        out = {"align": self.fc(off + 1) + 1, "conformance": None, "variance": None, "count": None, "layout": []}
        if fc in (FC_SMFARRAY, FC_LGFARRAY):
            total = self.u16(off + 2) if fc == FC_SMFARRAY else struct.unpack(
                "<I", self.emu.read(self.types + off + 2, 4))[0]
            at = off + (4 if fc == FC_SMFARRAY else 6)
        elif fc in (FC_SMVARRAY, FC_LGVARRAY):
            # alignment, total size and element count (2 bytes each in a small one, 4 in a large one), the
            # element size (2), the variance descriptor (4), then the element
            wide = 4 if fc == FC_LGVARRAY else 2
            out["count"] = self.u16(off + 2 + wide) if wide == 2 else struct.unpack(
                "<I", self.emu.read(self.types + off + 6, 4))[0]
            out["element_size"] = self.u16(off + 2 + 2 * wide)
            out["variance"], at = off + 4 + 2 * wide, off + 8 + 2 * wide
        elif fc == FC_CARRAY:
            out["conformance"], at = off + 4, off + 8
        elif fc == FC_CVARRAY:
            out["conformance"], out["variance"], at = off + 4, off + 8, off + 12
        elif fc == FC_BOGUS_ARRAY:
            count = self.u16(off + 2)
            if self.emu.read(self.types + off + 4, 4) != b"\xff\xff\xff\xff":
                out["conformance"] = off + 4
            else:
                out["count"] = count
            if self.emu.read(self.types + off + 8, 4) != b"\xff\xff\xff\xff":
                out["variance"] = off + 8
            at = off + 12
        else:
            raise NotImplementedError(f"array {fc:#04x} at {off:#x}")
        if self.fc(at) == FC_PP:
            out["layout"], at = self.pointer_layout(at)
        if self.fc(at) == FC_EMBEDDED_COMPLEX:
            out["element"] = ("complex", self.target(at + 2))
            out["size"] = self.memory_size(out["element"][1])
        else:
            out["element"] = ("base", self.fc(at))
            out["size"] = size_of(self.fc(at)) if self.fc(at) in BASE else 4
        if fc == FC_CARRAY or fc == FC_CVARRAY:
            out["size"] = self.u16(off + 2)
        if "element_size" in out:
            out["size"] = out.pop("element_size")
        if fc in (FC_SMFARRAY, FC_LGFARRAY):
            out["count"] = total // max(out["size"], 1)
        return out

    def conformant_array(self, off: int) -> Optional[int]:
        """The conformant array of a conformant or bogus struct, or None."""
        fc = self.fc(off)
        if fc in (FC_CSTRUCT, FC_CPSTRUCT, FC_CVSTRUCT):
            return self.target(off + 4)
        if fc == FC_BOGUS_STRUCT and self.s16(off + 4):
            return self.target(off + 4)
        return None

    def memory_size(self, off: int) -> int:
        fc = self.fc(off)
        if fc in BASE:
            return size_of(fc)
        if fc in (FC_RP, FC_UP, FC_OP, FC_FP, FC_BIND_CONTEXT, FC_IP):
            return 4
        if fc in (FC_STRUCT, FC_PSTRUCT, FC_CSTRUCT, FC_CPSTRUCT, FC_CVSTRUCT, FC_BOGUS_STRUCT, FC_SMFARRAY):
            return self.u16(off + 2)
        if fc == FC_NON_ENCAPSULATED_UNION:
            return self.u16(self.target(off + 6))
        if fc == FC_BOGUS_ARRAY:
            parts = self.array(off)
            return parts["size"] * (parts["count"] or 0)
        if fc == FC_SMVARRAY:
            return self.u16(off + 2)
        if fc == FC_LGVARRAY:
            return struct.unpack("<I", self.emu.read(self.types + off + 2, 4))[0]
        raise NotImplementedError(f"memory size of {fc:#04x} at {off:#x}")

    def members(self, off: int) -> List[tuple]:
        """A bogus struct's members: (kind, offset in memory, base type, type offset or pointer type)."""
        out, memory = [], 0
        at = off + 8
        pointers = self.target(off + 6) if self.s16(off + 6) else 0
        while True:
            fc = self.fc(at)
            if fc == FC_END:
                return out
            if fc in BASE:
                memory += -memory % size_of(fc)
                out.append(("base", memory, fc))
                memory += size_of(fc)
                at += 1
            elif fc == FC_POINTER:
                memory += -memory % 4
                out.append(("pointer", memory, pointers))
                pointers += 4
                memory += 4
                at += 1
            elif fc == FC_EMBEDDED_COMPLEX:
                memory += self.fc(at + 1)
                out.append(("complex", memory, self.target(at + 2)))
                memory += self.memory_size(self.target(at + 2))
                at += 4
            elif fc in (FC_ALIGNM2, FC_ALIGNM4, FC_ALIGNM8):
                memory += -memory % {FC_ALIGNM2: 2, FC_ALIGNM4: 4, FC_ALIGNM8: 8}[fc]
                at += 1
            elif FC_STRUCTPAD1 <= fc <= FC_STRUCTPAD7:
                memory += fc - FC_STRUCTPAD1 + 1
                at += 1
            elif fc == FC_PAD:
                at += 1
            else:
                raise NotImplementedError(f"struct member {fc:#04x} at {at:#x}")

    def union_arm(self, off: int, discriminant: int) -> Optional[int]:
        """A non-encapsulated union's arm for `discriminant`: 0x80xx for a base type xx, a type offset, or None for
        an empty arm."""
        arms = self.target(off + 6)
        count = self.u16(arms + 2) & 0x0FFF
        at = arms + 4
        for _ in range(count):
            case = struct.unpack("<i", self.emu.read(self.types + at, 4))[0]
            if case & 0xFFFFFFFF == discriminant & 0xFFFFFFFF:
                return self.arm_type(at + 4)
            at += 6
        if self.u16(at) == 0xFFFF:
            from . import rpcrt4

            raise rpcrt4.RpcFault(1734)  # RPC_S_INVALID_TAG
        return self.arm_type(at)

    def arm_type(self, at: int) -> Optional[int]:
        desc = self.u16(at)
        if desc & 0xFF00 == 0x8000:
            return desc
        return None if desc == 0 else at + self.s16(at)

    def evaluate(self, off: int, container: int) -> int:
        """A correlation descriptor that is a callback (FC_CALLBACK): MIDL's expression routine, given a stub
        message whose StackTop is the union (or array) itself, finds the struct's field before it and leaves the
        value in MaxCount."""
        routines = self.emu.u32(self.desc + 0x18)  # apfnExprEval
        routine = self.emu.u32(routines + 4 * self.u16(off + 2))
        msg = self.emu.alloc(0x80)
        self.emu.write(msg, bytes(0x80))
        self.emu.put_u32(msg + 0x50, container)  # StackTop
        self.emu.put_u32(msg + 0x60, self.desc)
        self.emu.call(routine, msg)
        return self.emu.u32(msg + 0x3C)  # MaxCount

    # ----- marshalling: memory -> NDR ---------------------------------------------------------------------------

    def marshal(self, w: Writer, off: int, memory: int, container: int = 0) -> None:
        """The type at `off`, as it is in memory at `memory` (a pointer type: the pointer is at `memory`).
        `container` is the struct a union is in, for its discriminant."""
        emu = self.emu
        fc = self.fc(off)
        if fc in BASE:
            w.put(fc, struct.unpack("<" + BASE[fc], emu.read(memory, size_of(fc)))[0])
        elif self.is_pointer(off):
            self.marshal_pointer(w, off, emu.u32(memory))
        elif fc in (FC_C_CSTRING, FC_C_WSTRING):
            if fc == FC_C_CSTRING:
                raw, width = emu.cstr(memory) + b"\0", 1
            else:
                from .winapi import lstrlenW

                raw, width = emu.read(memory, 2 * lstrlenW(emu, memory)) + b"\0\0", 2
            w.u32(len(raw) // width), w.u32(0), w.u32(len(raw) // width)
            w.bytes(raw)
        elif fc in (FC_SMFARRAY, FC_LGFARRAY, FC_CARRAY, FC_CVARRAY, FC_BOGUS_ARRAY, FC_SMVARRAY, FC_LGVARRAY):
            parts = self.array(off)
            count = self.correlation(parts["conformance"], memory) if parts["conformance"] else parts["count"]
            if parts["conformance"]:
                w.u32(count)
            self.marshal_array_body(w, parts, memory, count)
        elif fc in (FC_STRUCT, FC_PSTRUCT):
            size = self.u16(off + 2)
            w.align(self.fc(off + 1) + 1)
            w.bytes(emu.read(memory, size))
            if fc == FC_PSTRUCT:
                self.defer_layout(self.pointer_layout(off + 4)[0], memory)
        elif fc in (FC_CSTRUCT, FC_CPSTRUCT, FC_CVSTRUCT):
            size, array = self.u16(off + 2), self.conformant_array(off)
            parts = self.array(array)
            count = self.correlation(parts["conformance"], memory + size)
            w.u32(count)
            w.align(self.fc(off + 1) + 1)
            w.bytes(emu.read(memory, size))
            if fc == FC_CPSTRUCT:
                # The layout's variable repeat is over the conformant array: as many elements as its conformance
                # (Wine's EmbeddedPointerMarshall repeats MaxCount times).
                self.defer_layout(self.pointer_layout(off + 6)[0], memory, count)
            self.marshal_array_body(w, parts, memory + size, count)
        elif fc == FC_BOGUS_STRUCT:
            array = self.conformant_array(off)
            size = self.u16(off + 2)
            if array is not None:
                parts = self.array(array)
                count = self.correlation(parts["conformance"], memory + size)
                w.u32(count)
            w.align(self.fc(off + 1) + 1)
            for kind, at, what in self.members(off):
                if kind == "base":
                    w.put(what, struct.unpack("<" + BASE[what], emu.read(memory + at, size_of(what)))[0])
                elif kind == "pointer":
                    self.marshal_pointer(w, what, emu.u32(memory + at), embedded=True, container=memory)
                else:
                    self.marshal(w, what, memory + at, container=memory)
            if array is not None:
                self.marshal_array_body(w, parts, memory + size, count)
        elif fc == FC_NON_ENCAPSULATED_UNION:
            switch = self.fc(off + 1) & 0x0F
            if self.fc(off + 3) == 0x59:  # FC_CALLBACK
                discriminant = self.evaluate(off + 2, memory)
            else:
                discriminant = self.correlation(off + 2, memory)
            w.put(switch, discriminant)
            arm = self.union_arm(off, discriminant)
            if arm is None:
                return
            if arm & 0xFF00 == 0x8000:
                base = arm & 0xFF
                w.put(base, struct.unpack("<" + BASE[base], emu.read(memory, size_of(base)))[0])
            elif self.is_pointer(arm):
                self.marshal_pointer(w, arm, emu.u32(memory), embedded=True, container=memory)
            else:
                self.marshal(w, arm, memory)
        elif fc == FC_BIND_CONTEXT:
            from . import rpcrt4

            w.context(rpcrt4.context_wire(emu, emu.u32(memory)))
        elif fc == FC_IP:
            self.marshal_ip(w, off, emu.u32(memory), container)
        else:
            raise NotImplementedError(f"marshalling format character {fc:#04x} at type offset {off:#x}")

    def marshal_array_body(self, w: Writer, parts: dict, memory: int, count: int) -> None:
        """An array's elements, after its conformance: its variance, then the elements, whose pointees wait."""
        if parts["variance"]:
            length = self.correlation(parts["variance"], memory, "length")
            w.u32(0), w.u32(length)
        else:
            length = count
        kind, what = parts["element"]
        if kind == "base" or parts["layout"]:
            # Flat elements: an array with a pointer layout (structs without one of their own that counts) is
            # copied as it is, and the layout gives its pointers (Wine's NdrConformantArrayMarshall).
            w.align(parts["align"])
            w.bytes(self.emu.read(memory, parts["size"] * length))
        else:
            for i in range(length):
                self.marshal(w, what, memory + i * parts["size"])
        self.defer_layout(parts["layout"], memory, length)

    def defer_layout(self, entries: list, memory: int, elements: int = 1) -> None:
        """The pointers a struct's or array's flat part held: their referent IDs are in it already; their pointees
        come after it."""
        for iterations, increment, first, pointers in entries:
            for i in range(elements if iterations is None else iterations):
                base = memory + i * increment  # each element's: as Wine's EmbeddedPointerMarshall sets Memory
                for offset, desc in pointers:
                    pointer = self.emu.u32(base + offset)
                    if pointer:
                        self.deferred.append((desc, pointer, base))

    def marshal_pointer(self, w: Writer, off: int, pointer: int, embedded: bool = False,
                        container: Optional[int] = None) -> None:
        """A pointer: its referent ID (none for a top-level reference pointer), then what it points to, which waits
        until the struct or array the pointer is in has been marshalled when it is `embedded`."""
        from . import rpcrt4

        if self.fc(off) == FC_RP:
            if not pointer:
                raise rpcrt4.RpcFault(rpcrt4.RPC_X_NULL_REF_POINTER)
            if embedded:
                w.u32(pointer)
        elif not w.pointer(pointer != 0):
            return
        if embedded:
            self.deferred.append((off, pointer, container))
        else:
            self.marshal_pointee(w, off, pointer)

    def marshal_pointee(self, w: Writer, off: int, pointer: int, container: Optional[int] = None) -> None:
        outer, self.deferred = self.deferred, []  # what this pointee points to goes right after it
        outer_container, self.container = self.container, container
        pointee = self.pointee_type(off)
        if self.fc(off + 1) & FC_POINTER_DEREF:
            if self.is_pointer(pointee):
                self.marshal_pointer(w, pointee, self.emu.u32(pointer))
            elif self.fc(pointee) == FC_IP:  # [out] IUnknown **: the interface pointer it points to
                self.marshal_ip(w, pointee, self.emu.u32(pointer), container)
        else:
            self.marshal(w, pointee, pointer)
        self.flush(w)
        self.deferred, self.container = outer, outer_container

    def marshal_any(self, w: Writer, off: int, memory: int) -> None:
        """What an inline stub's Marshall helper is given: a pointer type with the pointer's value, or any other
        type with its address."""
        if self.is_pointer(off):
            self.marshal_pointer(w, off, memory)
        else:
            self.marshal(w, off, memory)
        self.flush(w)

    def flush(self, w: Writer) -> None:
        """Marshal the pointees deferred while marshalling a struct or array, in order."""
        while self.deferred:
            off, pointer, container = self.deferred.pop(0)
            self.marshal_pointee(w, off, pointer, container)

    # ----- unmarshalling: NDR -> memory -------------------------------------------------------------------------

    def unmarshal(self, r: Reader, off: int, memory: int) -> None:
        """The type at `off` into memory at `memory`, which is there already (a pointer type: the pointer is
        written at `memory`)."""
        emu = self.emu
        fc = self.fc(off)
        if fc in BASE:
            emu.write(memory, struct.pack("<" + BASE[fc], r.get(fc)))
        elif self.is_pointer(off):
            self.unmarshal_pointer(r, off, memory)
        elif fc in (FC_C_CSTRING, FC_C_WSTRING):
            width = 1 if fc == FC_C_CSTRING else 2
            maximum, offset, actual = r.u32(), r.u32(), r.u32()
            emu.write(memory + width * offset, r.bytes(width * actual))
        elif fc in (FC_SMFARRAY, FC_LGFARRAY, FC_CARRAY, FC_CVARRAY, FC_BOGUS_ARRAY, FC_SMVARRAY, FC_LGVARRAY):
            parts = self.array(off)
            count = r.u32() if parts["conformance"] else parts["count"]
            self.unmarshal_array_body(r, parts, memory, count)
        elif fc in (FC_STRUCT, FC_PSTRUCT):
            r.align(self.fc(off + 1) + 1)
            emu.write(memory, r.bytes(self.u16(off + 2)))
            if fc == FC_PSTRUCT:
                self.defer_fields(self.pointer_layout(off + 4)[0], memory)
        elif fc in (FC_CSTRUCT, FC_CPSTRUCT, FC_CVSTRUCT):
            size, parts = self.u16(off + 2), self.array(self.conformant_array(off))
            count = r.u32()
            r.align(self.fc(off + 1) + 1)
            emu.write(memory, r.bytes(size))
            if fc == FC_CPSTRUCT:
                self.defer_fields(self.pointer_layout(off + 6)[0], memory, count)  # as marshal: count elements
            self.unmarshal_array_body(r, parts, memory + size, count)
        elif fc == FC_BOGUS_STRUCT:
            array = self.conformant_array(off)
            count = r.u32() if array is not None else 0
            r.align(self.fc(off + 1) + 1)
            for kind, at, what in self.members(off):
                if kind == "base":
                    emu.write(memory + at, struct.pack("<" + BASE[what], r.get(what)))
                elif kind == "pointer":
                    self.unmarshal_pointer(r, what, memory + at, embedded=True)
                else:
                    self.unmarshal(r, what, memory + at)
            if array is not None:
                self.unmarshal_array_body(r, self.array(array), memory + self.u16(off + 2), count)
        elif fc == FC_NON_ENCAPSULATED_UNION:
            discriminant = r.get(self.fc(off + 1) & 0x0F)
            arm = self.union_arm(off, discriminant)
            if arm is None:
                return
            if arm & 0xFF00 == 0x8000:
                base = arm & 0xFF
                emu.write(memory, struct.pack("<" + BASE[base], r.get(base)))
            elif self.is_pointer(arm):
                self.unmarshal_pointer(r, arm, memory, embedded=True)
            else:
                self.unmarshal(r, arm, memory)
        elif fc == FC_BIND_CONTEXT:
            from . import rpcrt4

            emu.put_u32(memory, rpcrt4.context_from_wire(emu, r.context(), emu.u32(memory), self.bind))
        elif fc == FC_IP:
            self.unmarshal_ip(r, off, memory)
        else:
            raise NotImplementedError(f"unmarshalling format character {fc:#04x} at type offset {off:#x}")

    def unmarshal_array_body(self, r: Reader, parts: dict, memory: int, count: int) -> None:
        offset, length = (r.u32(), r.u32()) if parts["variance"] else (0, count)
        memory += offset * parts["size"]
        kind, what = parts["element"]
        if kind == "base" or parts["layout"]:  # flat, its pointers from the layout (as marshal_array_body)
            r.align(parts["align"])
            self.emu.write(memory, r.bytes(parts["size"] * length))
        else:
            for i in range(length):
                self.unmarshal(r, what, memory + i * parts["size"])
        self.defer_fields(parts["layout"], memory, length)

    def defer_fields(self, entries: list, memory: int, elements: int = 1) -> None:
        """The pointers in a struct's or array's flat part, as read: their referent IDs; each pointee comes after
        the flat part, into memory allocated for it."""
        for field_address, desc in self.layout_pointers(entries, memory, elements):
            referent = self.emu.u32(field_address)
            self.emu.put_u32(field_address, 0)
            if referent or self.fc(desc) == FC_RP:
                self.deferred.append((desc, field_address))

    def unmarshal_pointer(self, r: Reader, off: int, memory: int, embedded: bool = False) -> None:
        """A pointer (at `memory`) and what it points to. A top-level reference pointer's memory is the caller's,
        as is a unique pointer's the caller set ([in, out]); otherwise it is allocated. An embedded pointer's
        pointee waits until the struct or array it is in has been unmarshalled."""
        emu = self.emu
        if self.fc(off) != FC_RP or embedded:
            if not r.pointer() and self.fc(off) != FC_RP:
                emu.put_u32(memory, 0)
                return
        if embedded:
            emu.put_u32(memory, 0)
            self.deferred.append((off, memory))
        else:
            self.unmarshal_pointee(r, off, memory)

    def unmarshal_pointee(self, r: Reader, off: int, memory: int) -> None:
        emu = self.emu
        pointee = self.pointee_type(off)
        pointer = emu.u32(memory)
        if not pointer:
            pointer = self.alloc(self.peek_size(r, pointee))
            emu.put_u32(memory, pointer)
        outer, self.deferred = self.deferred, []  # what this pointee points to comes right after it
        self.unmarshal(r, pointee, pointer)
        while self.deferred:
            inner, at = self.deferred.pop(0)
            self.unmarshal_pointee(r, inner, at)
        self.deferred = outer

    def unmarshal_any(self, r: Reader, off: int, p_memory: int, must_alloc: int) -> None:
        """What an inline stub's Unmarshall helper is given: where to put the pointer (a pointer type), or where the
        pointer to the memory is, which is allocated when it's NULL or `must_alloc`."""
        emu = self.emu
        if self.is_pointer(off):
            self.unmarshal_pointer(r, off, p_memory)
        else:
            if must_alloc or not emu.u32(p_memory):
                emu.put_u32(p_memory, self.alloc(self.peek_size(r, off)))
            self.unmarshal(r, off, emu.u32(p_memory))
        while self.deferred:
            pointee_off, memory = self.deferred.pop(0)
            self.unmarshal_pointee(r, pointee_off, memory)

    # ----- interface pointers -------------------------------------------------------------------------------------
    # An interface pointer goes on the wire as DCOM's PMInterfacePointer, a [unique] pointer to MInterfacePointer
    # ([MS-DCOM] 2.2.14 and 2.2.14.1): a referent ID (0 for NULL), then the conformant struct (its size as the
    # conformance, ulCntData, and abData, the OBJREF that OLE's CoMarshalInterface writes). Which interface: the 16
    # bytes after FC_IP FC_CONSTANT_IID, or the IID its correlation descriptor points to (iid_is), IUnknown for none
    # (Microsoft's "Pointers" page of the MIDL type format strings; Wine's get_ip_iid).

    def ip_iid(self, off: int, container: Optional[int]) -> bytes:
        if self.fc(off + 1) == FC_CONSTANT_IID:
            return bytes(self.emu.read(self.types + off + 2, 16))
        p_iid = self.correlation(off + 2, container or 0) & 0xFFFFFFFF
        return bytes(self.emu.read(p_iid, 16)) if p_iid else IID_IUNKNOWN

    def marshal_ip(self, w: Writer, off: int, unknown: int, container: Optional[int] = None) -> None:
        """NdrInterfacePointerMarshall (or, when `sizing`, NdrInterfacePointerBufferSize, which asks OLE for the
        most the OBJREF can take: CoGetMarshalSizeMax)."""
        iid = self.ip_iid(off, container)
        if not w.pointer(unknown != 0):
            return
        data = bytes(self.ole.size_max(iid, unknown)) if self.sizing else self.ole.marshal(iid, unknown)
        w.u32(len(data))
        w.u32(len(data))
        w.bytes(data)

    def unmarshal_ip(self, r: Reader, off: int, memory: int) -> None:
        """NdrInterfacePointerUnmarshall: the interface pointer at `memory`, from CoUnmarshalInterface for the
        interface the format names. A client's pointer there already is released first, so an [in, out] pointer that
        changes isn't leaked (Wine)."""
        old = self.emu.u32(memory)
        if old and self.ole.client:
            self.ole.release(old)
        self.emu.put_u32(memory, 0)
        if not r.pointer():
            return
        r.u32()  # the conformance
        data = r.bytes(r.u32())
        self.emu.put_u32(memory, self.ole.unmarshal(self.ip_iid(off, None), data))

    def peek_size(self, r: Reader, off: int) -> int:
        """The memory the type at `off` needs, from the NDR about to be read (for an allocation)."""
        fc = self.fc(off)
        at = r.at + (-r.at % 4)
        count = struct.unpack_from("<I", r.data, at)[0] if at + 4 <= len(r.data) else 0
        if fc in (FC_C_CSTRING, FC_C_WSTRING):
            return count * (1 if fc == FC_C_CSTRING else 2)
        if fc in (FC_CARRAY, FC_CVARRAY, FC_BOGUS_ARRAY):
            parts = self.array(off)
            return parts["size"] * (count if parts["conformance"] else parts["count"])
        if fc in (FC_CSTRUCT, FC_CPSTRUCT, FC_CVSTRUCT):
            return self.u16(off + 2) + self.array(self.conformant_array(off))["size"] * count
        if fc == FC_BOGUS_STRUCT and self.conformant_array(off) is not None:
            return self.u16(off + 2) + self.array(self.conformant_array(off))["size"] * count
        return self.memory_size(off)


# ----- NdrClientCall: the interpreted stub ----------------------------------------------------------------------


def _params(emu, p: int, stack_size: int):
    """An Oi procedure's parameters after its header: (kind, stack offset, type offset or base type)."""
    out, at = [], 0
    while True:
        kind = emu.read(p, 1)[0]
        if kind in (FC_IN_PARAM_BASETYPE, FC_RETURN_PARAM_BASETYPE):
            base = emu.read(p + 1, 1)[0]
            out.append((kind, at, base))
            p += 2
            if kind == FC_RETURN_PARAM_BASETYPE:
                return out
            at += 8 if base in (FC_HYPER, FC_DOUBLE) else 4
        elif kind in (FC_IN_PARAM, FC_IN_PARAM_NO_FREE_INST, FC_IN_OUT_PARAM, FC_OUT_PARAM, FC_RETURN_PARAM):
            words, off = emu.read(p + 1, 1)[0], struct.unpack("<H", emu.read(p + 2, 2))[0]
            out.append((kind, at, off))
            p += 4
            if kind == FC_RETURN_PARAM:
                return out
            at += 4 * max(words, 1)
        else:  # FC_END or the next procedure: a procedure with no return value
            return out
        if at >= stack_size and stack_size:
            return out


def client_call(emu, argp: int) -> int:
    """NdrClientCall(stub descriptor, procedure format, the stub's parameters): marshal the [in] parameters,
    send the call on its binding, unmarshal the [out] ones and return the procedure's result."""
    from . import rpcrt4

    desc, proc = emu.u32(argp), emu.u32(argp + 4)
    stack = emu.u32(argp + 8)
    handle_type, flags = emu.read(proc, 2)
    if flags & 0x04:  # Oi_OBJECT_PROC: a COM proxy's method, which goes through its channel (ndrole.py)
        from . import ndrole

        return ndrole.object_client_call(emu, desc, proc, stack)
    p = proc + 2 + (4 if flags & 0x08 else 0)
    opnum, stack_size = struct.unpack("<HH", emu.read(p, 4))
    p += 4
    try:
        if handle_type == 0:  # an explicit handle
            kind, handle_flags, offset = emu.read(p, 1)[0], emu.read(p + 1, 1)[0], struct.unpack(
                "<H", emu.read(p + 2, 2))[0]
            if kind == FC_BIND_PRIMITIVE:
                bind = emu.u32(stack + offset)
                p += 4
            elif kind == FC_BIND_CONTEXT:
                handle = emu.u32(stack + offset)
                if handle_flags & 0x80:  # the parameter is a pointer to the handle
                    handle = emu.u32(handle)
                bind = rpcrt4.context_binding(emu, handle)
                p += 6
            else:
                raise NotImplementedError(f"explicit handle {kind:#04x}")
        else:  # the implicit handle the stub descriptor names
            bind = emu.u32(emu.u32(desc + 0x0C))
        params = _params(emu, p, stack_size)
        engine = Engine(emu, desc, stack, bind)
        w = Writer()
        for kind, at, off in params:
            if kind == FC_IN_PARAM_BASETYPE:
                if off != FC_IGNORE:
                    w.put(off, struct.unpack("<" + BASE[off], emu.read(stack + at, size_of(off)))[0])
            elif kind in (FC_IN_PARAM, FC_IN_PARAM_NO_FREE_INST, FC_IN_OUT_PARAM):
                engine.marshal(w, off, _top_level(engine, off, stack + at))
        reply = Reader(rpcrt4.transact(emu, bind, emu.u32(desc), opnum, bytes(w.data)))
        result = 0
        for kind, at, off in params:
            if kind in (FC_IN_OUT_PARAM, FC_OUT_PARAM):
                engine.unmarshal(reply, off, _top_level(engine, off, stack + at))
            elif kind == FC_RETURN_PARAM_BASETYPE:
                result = reply.get(off) & 0xFFFFFFFF
        return result
    except rpcrt4.RpcFault as fault:
        return rpcrt4.raise_status(emu, fault.status)
    except StubDataError:
        return rpcrt4.raise_status(emu, rpcrt4.RPC_X_BAD_STUB_DATA)


def _top_level(engine: Engine, off: int, slot: int) -> int:
    """Where a top-level parameter's value is, for marshal and unmarshal: arrays and strings are passed as a pointer
    to them, so the array is where the stack slot points; a pointer is in the slot itself."""
    fc = engine.fc(off)
    if fc in (FC_C_CSTRING, FC_C_WSTRING, FC_CARRAY, FC_CVARRAY, FC_SMFARRAY, FC_LGFARRAY, FC_BOGUS_ARRAY,
              FC_SMVARRAY, FC_LGVARRAY, FC_CSTRUCT, FC_CPSTRUCT, FC_CVSTRUCT, FC_BOGUS_STRUCT, FC_STRUCT, FC_PSTRUCT):
        return engine.emu.u32(slot)
    return slot


HANDLERS["NdrClientCall"] = (client_call, None)


# ----- the helpers inline stubs call -----------------------------------------------------------------------------
# MIDL_STUB_MESSAGE: RpcMsg 0x00, Buffer 0x04, BufferStart 0x08, BufferEnd 0x0C, BufferMark 0x10, BufferLength 0x14,
# MemorySize 0x18, Memory 0x1C, IsClient 0x20, ReuseBuffer 0x24, ..., MaxCount 0x3C, Offset 0x40, ActualCount 0x44,
# pfnAllocate 0x48, pfnFree 0x4C, StackTop 0x50, ..., SavedHandle 0x5C, StubDesc 0x60.
# RPC_MESSAGE: Handle 0x00, DataRepresentation 0x04, Buffer 0x08, BufferLength 0x0C, ProcNum 0x10, TransferSyntax
# 0x14, RpcInterfaceInformation 0x18, ..., RpcFlags 0x28.

SM_RPCMSG, SM_BUFFER, SM_START, SM_END, SM_LENGTH = 0x00, 0x04, 0x08, 0x0C, 0x14
SM_MAXCOUNT, SM_OFFSET, SM_ACTUAL, SM_ALLOCATE, SM_FREE, SM_STACKTOP, SM_HANDLE, SM_DESC = (
    0x3C, 0x40, 0x44, 0x48, 0x4C, 0x50, 0x5C, 0x60)
NDR_LOCAL_DATA_REPRESENTATION = 0x10
SLACK = 0x100  # what NdrGetBuffer adds to the length the stub sized, for the stub's own alignment


def _engine(emu, msg: int) -> Engine:
    from . import rpcrt4

    counts = (emu.u32(msg + SM_MAXCOUNT), emu.u32(msg + SM_ACTUAL))
    handle = emu.u32(emu.u32(msg + SM_RPCMSG))
    return Engine(emu, emu.u32(msg + SM_DESC), emu.u32(msg + SM_STACKTOP), handle, absolute=True, counts=counts)


def _marshalling(emu, msg: int, work) -> None:
    """Run `work(engine, writer)` at the stub message's Buffer, aligned by the buffer's address as NDR aligns (Wine's
    ALIGN_POINTER on Buffer), and move Buffer on. A server stub's reply buffer comes from I_RpcGetBuffer after
    BufferStart was set to the request's, so the alignment is counted from Buffer's own 8-byte boundary."""
    at = emu.u32(msg + SM_BUFFER)
    start = at & ~7
    w = Writer()
    w.data = bytearray(at - start)
    work(_engine(emu, msg), w)
    emu.write(at, bytes(w.data[at - start:]))
    emu.put_u32(msg + SM_BUFFER, start + len(w.data))


def _sizing(emu, msg: int, work) -> None:
    """What BufferSize helpers do: add what `work` would marshal, with room for its alignment."""
    w = Writer()
    w.data = bytearray(emu.u32(msg + SM_LENGTH))
    work(_engine(emu, msg), w)
    emu.put_u32(msg + SM_LENGTH, len(w.data) + 8)


def _unmarshalling(emu, msg: int, work) -> None:
    start, at, end = emu.u32(msg + SM_START), emu.u32(msg + SM_BUFFER), emu.u32(msg + SM_END)
    r = Reader(emu.read(start, end - start))
    r.at = at - start
    work(_engine(emu, msg), r)
    emu.put_u32(msg + SM_BUFFER, start + r.at)


def NdrClientInitializeNew(emu, rpc_msg, msg, desc, procnum):
    emu.write(msg, bytes(0x80))
    emu.write(rpc_msg, bytes(0x2C))
    emu.put_u32(rpc_msg + 0x10, procnum)
    emu.put_u32(rpc_msg + 0x18, emu.u32(desc))
    emu.put_u32(msg + SM_RPCMSG, rpc_msg)
    emu.put_u32(msg + 0x20, 1)  # IsClient
    emu.put_u32(msg + SM_ALLOCATE, emu.u32(desc + 4))
    emu.put_u32(msg + SM_FREE, emu.u32(desc + 8))
    emu.put_u32(msg + SM_DESC, desc)
    return 0


def NdrServerInitializeNew(emu, rpc_msg, msg, desc):
    """A server stub's start: the stub message reads the request in the RPC_MESSAGE's Buffer (Wine's
    NdrServerInitializeNew, which returns NULL)."""
    buf, length = emu.u32(rpc_msg + 0x08), emu.u32(rpc_msg + 0x0C)
    emu.write(msg, bytes(0x80))
    for field, value in ((SM_RPCMSG, rpc_msg), (SM_BUFFER, buf), (SM_START, buf), (SM_END, buf + length),
                         (SM_LENGTH, length), (SM_ALLOCATE, emu.u32(desc + 4)), (SM_FREE, emu.u32(desc + 8)),
                         (SM_HANDLE, emu.u32(rpc_msg)), (SM_DESC, desc)):
        emu.put_u32(msg + field, value)
    return 0


# The statuses NdrMapCommAndFaultStatus gives as communication failures; any other is a fault (Wine's list):
# ERROR_INVALID_HANDLE, RPC_S_INVALID_BINDING, RPC_S_UNKNOWN_IF, RPC_S_SERVER_UNAVAILABLE, RPC_S_SERVER_TOO_BUSY,
# RPC_S_CALL_FAILED_DNE, RPC_S_PROTOCOL_ERROR, RPC_S_UNSUPPORTED_TRANS_SYN, RPC_S_UNSUPPORTED_TYPE,
# RPC_S_PROCNUM_OUT_OF_RANGE, EPT_S_NOT_REGISTERED, RPC_S_COMM_FAILURE.
COMM_STATUSES = {6, 1702, 1717, 1722, 1723, 1727, 1728, 1730, 1732, 1745, 1753, 1820}


def NdrServerContextUnmarshall(emu, msg):
    """A server stub's [in] context handle, from the request (4-byte aligned): its NDR_SCONTEXT."""
    from . import rpcrt4

    out = []
    try:
        _unmarshalling(emu, msg, lambda engine, r: out.append(rpcrt4.server_context_from_wire(emu, r.context())))
    except rpcrt4.RpcFault as fault:
        return rpcrt4.raise_status(emu, fault.status)
    return out[0]


def NdrServerContextMarshall(emu, msg, context, rundown):
    """The context handle's 20 bytes at the reply's Buffer, aligned to 4, as Wine's NdrServerContextMarshall writes
    them: the reply buffer is a new one (I_RpcGetBuffer), so BufferStart doesn't describe it."""
    from . import rpcrt4

    at = (emu.u32(msg + SM_BUFFER) + 3) & ~3
    emu.write(at, rpcrt4.server_context_wire(emu, context))
    emu.put_u32(msg + SM_BUFFER, at + 20)
    return 0


def NdrMapCommAndFaultStatus(emu, msg, p_comm, p_fault, status):
    """A stub with [comm_status] and [fault_status] parameters: the status the call raised goes in one of them."""
    emu.put_u32(p_comm, status if status in COMM_STATUSES else 0)
    emu.put_u32(p_fault, 0 if status in COMM_STATUSES else status)
    return 0


def NdrPointerFree(emu, msg, memory, fmt):
    """A server stub frees what it unmarshalled. The emulated heap keeps it [the harness frees nothing here]."""
    return 0


def NdrGetBuffer(emu, msg, length, handle):
    rpc_msg = emu.u32(msg + SM_RPCMSG)
    size = length + SLACK
    buf = emu.alloc(size)
    emu.write(buf, bytes(size))
    emu.put_u32(rpc_msg + 0x00, handle)
    emu.put_u32(rpc_msg + 0x08, buf)
    emu.put_u32(rpc_msg + 0x0C, length)
    for field, value in ((SM_BUFFER, buf), (SM_START, buf), (SM_END, buf + size), (SM_LENGTH, length),
                         (SM_HANDLE, handle)):
        emu.put_u32(msg + field, value)
    return buf


def NdrSendReceive(emu, msg, end):
    """Send what the stub marshalled, up to `end`; the reply becomes the stub message's buffer."""
    from . import rpcrt4

    rpc_msg = emu.u32(msg + SM_RPCMSG)
    start = emu.u32(msg + SM_START)
    try:
        reply = rpcrt4.transact(emu, emu.u32(rpc_msg), emu.u32(rpc_msg + 0x18), emu.u32(rpc_msg + 0x10),
                                emu.read(start, end - start))
    except rpcrt4.RpcFault as fault:
        return rpcrt4.raise_status(emu, fault.status)
    buf = emu.alloc(len(reply) + 8)
    emu.write(buf, reply)
    emu.put_u32(rpc_msg + 0x04, NDR_LOCAL_DATA_REPRESENTATION)
    emu.put_u32(rpc_msg + 0x08, buf)
    emu.put_u32(rpc_msg + 0x0C, len(reply))
    for field, value in ((SM_BUFFER, buf), (SM_START, buf), (SM_END, buf + len(reply))):
        emu.put_u32(msg + field, value)
    return buf


def NdrFreeBuffer(emu, msg):
    return 0


def NdrConvert(emu, msg, fmt):
    return 0  # the reply is in this machine's representation already


def NdrClientContextMarshall(emu, msg, handle, check):
    from . import rpcrt4

    try:
        wire = rpcrt4.context_wire(emu, handle)
    except rpcrt4.RpcFault as fault:
        return rpcrt4.raise_status(emu, fault.status)
    _marshalling(emu, msg, lambda engine, w: w.context(wire))
    return 0


def NdrClientContextUnmarshall(emu, msg, p_handle, bind):
    from . import rpcrt4

    def work(engine, r):
        emu.put_u32(p_handle, rpcrt4.context_from_wire(emu, r.context(), emu.u32(p_handle), bind))

    _unmarshalling(emu, msg, work)
    return 0


def _helpers():
    """BufferSize, Marshall and Unmarshall for the kinds of type an inline stub hands the run-time."""
    def size(emu, msg, memory, fmt):
        from . import rpcrt4

        try:
            _sizing(emu, msg, lambda engine, w: engine.marshal_any(w, fmt, memory))
        except rpcrt4.RpcFault as fault:
            return rpcrt4.raise_status(emu, fault.status)
        return 0

    def marshall(emu, msg, memory, fmt):
        from . import rpcrt4

        try:
            _marshalling(emu, msg, lambda engine, w: engine.marshal_any(w, fmt, memory))
        except rpcrt4.RpcFault as fault:
            return rpcrt4.raise_status(emu, fault.status)
        return 0

    def unmarshall(emu, msg, p_memory, fmt, must_alloc):
        _unmarshalling(emu, msg, lambda engine, r: engine.unmarshal_any(r, fmt, p_memory, must_alloc))
        return 0

    for kind in ("Pointer", "SimpleStruct", "ConformantStruct", "ConformantVaryingStruct", "ComplexStruct",
                 "ConformantArray", "ConformantVaryingArray", "FixedArray", "ConformantString", "ComplexArray",
                 "NonConformantString", "VaryingArray"):
        HANDLERS[f"Ndr{kind}BufferSize"] = (size, 3)
        HANDLERS[f"Ndr{kind}Marshall"] = (marshall, 3)
        HANDLERS[f"Ndr{kind}Unmarshall"] = (unmarshall, 4)


_helpers()
for _name, _fn, _n in (("NdrClientInitializeNew", NdrClientInitializeNew, 4), ("NdrGetBuffer", NdrGetBuffer, 3),
                       ("NdrSendReceive", NdrSendReceive, 2), ("NdrFreeBuffer", NdrFreeBuffer, 1),
                       ("NdrConvert", NdrConvert, 2), ("NdrClientContextMarshall", NdrClientContextMarshall, 3),
                       ("NdrClientContextUnmarshall", NdrClientContextUnmarshall, 3),
                       ("NdrServerInitializeNew", NdrServerInitializeNew, 3),
                       ("NdrServerContextUnmarshall", NdrServerContextUnmarshall, 1),
                       ("NdrServerContextMarshall", NdrServerContextMarshall, 3),
                       ("NdrMapCommAndFaultStatus", NdrMapCommAndFaultStatus, 4), ("NdrPointerFree", NdrPointerFree, 3)):
    HANDLERS[_name] = (_fn, _n)
