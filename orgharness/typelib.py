"""Type libraries (OLEAUT32's LoadTypeLib, RegisterTypeLib, ITypeLib and ITypeInfo), read from the MSFT format.

A type library is a file of its own (.tlb), or a TYPELIB resource in a DLL or .olb (resource 1 unless the path
ends in \\n). It is read from the emulated disk (emu.files), from a DLL the emulator has loaded (by the path
GetModuleFileName gives for it), or from a file named in emu.type_libraries ({full path: host path}), the way
emu.data_libraries names DLLs to load as data.

The MSFT layout followed here is the one Wine's typelib.c documents: a header, the offsets of the type infos, a
directory of 15 segments (type infos, import infos, import files, reference table, hash table, GUIDs, names,
strings, type descriptions, array descriptions, custom data, ...), then each type's records.

ITypeLib and ITypeInfo are COM objects whose methods run in Python, with every structure they hand out
(TLIBATTR, TYPEATTR, FUNCDESC, VARDESC, TYPEDESC, ...) built in emulated memory in Windows' own layout.
ITypeInfo::Invoke calls the member through the object's vtable, as OLE Automation's DispInvoke does.
"""

from __future__ import annotations

import struct
from dataclasses import dataclass, field
from typing import Dict, List, Optional, Tuple

from .winapi import api

S_OK, S_FALSE, E_INVALIDARG, E_NOTIMPL, E_NOINTERFACE = 0, 1, 0x80070057, 0x80004001, 0x80004002
TYPE_E_ELEMENTNOTFOUND, TYPE_E_LIBNOTREGISTERED, TYPE_E_CANTLOADLIBRARY = 0x8002802B, 0x8002801D, 0x80029C4A
TYPE_E_BADMODULEKIND, TYPE_E_INVALIDSTATE, TYPE_E_REGISTRYACCESS = 0x800288BD, 0x80028029, 0x8002801C
DISP_E_UNKNOWNNAME, DISP_E_MEMBERNOTFOUND, DISP_E_BADPARAMCOUNT = 0x80020006, 0x80020003, 0x8002000E
DISP_E_PARAMNOTFOUND, DISP_E_TYPEMISMATCH, DISP_E_PARAMNOTOPTIONAL = 0x80020004, 0x80020005, 0x8002000F
MEMBERID_NIL = 0xFFFFFFFF
DISPID_PROPERTYPUT = 0xFFFFFFFD

TKIND_ENUM, TKIND_RECORD, TKIND_MODULE, TKIND_INTERFACE, TKIND_DISPATCH, TKIND_COCLASS, TKIND_ALIAS, TKIND_UNION = \
    range(8)
TYPEFLAG_FDUAL, TYPEFLAG_FOLEAUTOMATION = 0x40, 0x100
FUNC_VIRTUAL, FUNC_PUREVIRTUAL, FUNC_NONVIRTUAL, FUNC_STATIC, FUNC_DISPATCH = range(5)
INVOKE_FUNC, INVOKE_PROPERTYGET, INVOKE_PROPERTYPUT, INVOKE_PROPERTYPUTREF = 1, 2, 4, 8
PARAMFLAG_FIN, PARAMFLAG_FOUT, PARAMFLAG_FLCID, PARAMFLAG_FRETVAL, PARAMFLAG_FOPT, PARAMFLAG_FHASDEFAULT = \
    1, 2, 4, 8, 0x10, 0x20
VAR_PERINSTANCE, VAR_STATIC, VAR_CONST, VAR_DISPATCH = range(4)
SYS_WIN16, SYS_WIN32, SYS_MAC = 0, 1, 2

VT_EMPTY, VT_I2, VT_I4, VT_R4, VT_R8, VT_CY, VT_DATE, VT_BSTR, VT_DISPATCH, VT_ERROR, VT_BOOL, VT_VARIANT = \
    0, 2, 3, 4, 5, 6, 7, 8, 9, 10, 11, 12
VT_UNKNOWN, VT_I1, VT_UI1, VT_UI2, VT_UI4, VT_INT, VT_UINT, VT_VOID, VT_HRESULT = 13, 16, 17, 18, 19, 22, 23, 24, 25
VT_PTR, VT_SAFEARRAY, VT_CARRAY, VT_USERDEFINED, VT_LPSTR, VT_LPWSTR = 26, 27, 28, 29, 30, 31
VT_BYREF = 0x4000

PS_DISPATCH = "{00020420-0000-0000-C000-000000000046}"
PS_OA_INTERFACE = "{00020424-0000-0000-C000-000000000046}"

# a type description: ("vt", n), ("ptr", td), ("safearray", td), ("carray", td, [(count, low)]), ("user", href)
TypeDesc = tuple


@dataclass
class Param:
    name: str
    tdesc: TypeDesc
    flags: int
    default: Optional[Tuple[int, object]] = None  # (vt, value)


@dataclass
class Func:
    memid: int
    name: str
    funckind: int
    invkind: int
    callconv: int
    params: List[Param]
    optional: int
    ret: TypeDesc
    vft: int
    flags: int
    doc: str = ""
    help_context: int = 0
    entry: object = None


@dataclass
class Var:
    memid: int
    name: str
    tdesc: TypeDesc
    flags: int
    varkind: int
    value: object = None  # (vt, value) for VAR_CONST, else the instance offset
    doc: str = ""
    help_context: int = 0


@dataclass
class TypeInfoData:
    index: int
    kind: int
    guid: bytes
    name: str
    flags: int
    major: int
    minor: int
    size: int
    alignment: int
    vft_size: int
    doc: str = ""
    help_context: int = 0
    impl: List[Tuple[int, int]] = field(default_factory=list)  # (href, IMPLTYPEFLAGS)
    alias: Optional[TypeDesc] = None
    funcs: List[Func] = field(default_factory=list)
    vars: List[Var] = field(default_factory=list)


@dataclass
class Import:
    guid: bytes
    lcid: int
    major: int
    minor: int
    file: str


@dataclass
class LibraryData:
    guid: bytes
    lcid: int
    syskind: int
    major: int
    minor: int
    flags: int
    name: str
    doc: str
    help_context: int
    help_file: str
    infos: List[TypeInfoData]
    imports: Dict[int, Tuple[Import, bool, object]]  # href offset → (file, by GUID?, GUID or index)


# ----- reading the MSFT format -----------------------------------------------------------------------------------

TYPEINFO_SIZE = 0x64


def parse(data: bytes) -> LibraryData:
    if data[:4] == b"SLTG":
        return parse_sltg(data)
    if data[:4] != b"MSFT":
        raise ValueError("not an MSFT or SLTG type library")
    h = struct.unpack_from("<4s20i", data)
    (_, _, posguid, lcid, _, varflags, version, flags, count, helpstring, _, helpcontext, _, _, name_offset,
     helpfile, _, _, _, _, _) = h
    pos = 0x54 + (4 if varflags & 0x100 else 0)
    offsets = struct.unpack_from(f"<{count}i", data, pos)
    pos += 4 * count
    seg = [struct.unpack_from("<ii", data, pos + 16 * i) for i in range(15)]
    (typeinfo_seg, impinfo_seg, impfile_seg, ref_seg, _, guid_seg, _, name_seg, string_seg, typdesc_seg,
     arraydesc_seg, custdata_seg, _, _, _) = seg

    def i32(off):
        return struct.unpack_from("<i", data, off)[0]

    def name(off):
        if off < 0:
            return ""
        p = name_seg[0] + off
        length = i32(p + 8) & 0xFF
        return data[p + 12:p + 12 + length].decode("cp1252", "replace")

    def string(off):
        if off < 0:
            return ""
        p = string_seg[0] + off
        length = struct.unpack_from("<H", data, p)[0]
        return data[p + 2:p + 2 + length].decode("cp1252", "replace")

    def guid(off):
        return bytes(16) if off < 0 else data[guid_seg[0] + off:guid_seg[0] + off + 16]

    # the table of type descriptions, each 8 bytes: four INT16s
    descs: List[list] = []
    for i in range(typdesc_seg[1] // 8 if typdesc_seg[0] > 0 else 0):
        descs.append(list(struct.unpack_from("<4h", data, typdesc_seg[0] + 8 * i)))

    def tdesc(t: int, depth: int = 0) -> TypeDesc:
        if t < 0:
            return ("vt", t & 0xFFF)
        if depth > 16 or t // 8 >= len(descs):
            return ("vt", VT_EMPTY)
        td = descs[t // 8]
        vt = td[0] & 0xFFF
        inner = (td[2] & 0xFFFF) | (td[3] << 16)
        if vt == VT_PTR or vt == VT_SAFEARRAY:
            elem = ("vt", td[2] & 0xFFF) if td[3] < 0 else tdesc(inner, depth + 1)
            return ("ptr" if vt == VT_PTR else "safearray", elem)
        if vt == VT_USERDEFINED:
            return ("user", inner & 0xFFFFFFFF)
        if vt == VT_CARRAY and arraydesc_seg[0] > 0:
            p = arraydesc_seg[0] + (td[2] & 0xFFFF)
            a = struct.unpack_from("<4h", data, p)
            elem_int = (a[0] & 0xFFFF) | (a[1] << 16)
            elem = ("vt", a[0] & 0xFFF) if a[1] < 0 else tdesc(elem_int, depth + 1)
            bounds = [struct.unpack_from("<Ii", data, p + 8 + 8 * j) for j in range(a[2])]
            return ("carray", elem, bounds)
        return ("vt", vt)

    def value(off):
        """A constant: packed in the offset when it is negative, else a VARTYPE and the value in custom data."""
        if off < 0:
            return ((off & 0x7C000000) >> 26, off & 0x3FFFFFF)
        p = custdata_seg[0] + off
        vt = struct.unpack_from("<H", data, p)[0]
        if vt in (VT_EMPTY, 1):
            return (vt, None)
        if vt == VT_BSTR:
            size = i32(p + 2)
            return (vt, None if size < 0 else data[p + 6:p + 6 + size].decode("cp1252", "replace"))
        if vt in (VT_R8, VT_CY, VT_DATE, 20, 21):
            return (vt, struct.unpack_from("<d" if vt in (VT_R8, VT_DATE) else "<q", data, p + 2)[0])
        if vt == VT_R4:
            return (vt, struct.unpack_from("<f", data, p + 2)[0])
        return (vt, i32(p + 2))

    imports: Dict[int, Tuple[Import, bool, object]] = {}
    if impinfo_seg[0] > 0:
        for k in range(impinfo_seg[1] // 12):
            iflags, o_file, o_guid = struct.unpack_from("<iii", data, impinfo_seg[0] + 12 * k)
            p = impfile_seg[0] + o_file
            g, ilcid, iversion, isize = struct.unpack_from("<iiiH", data, p)
            fname = data[p + 14:p + 14 + (isize >> 2)].decode("cp1252", "replace")
            imp = Import(guid(g), ilcid, iversion & 0xFFFF, (iversion >> 16) & 0xFFFF, fname)
            by_guid = bool(iflags & 0x10000)
            imports[12 * k] = (imp, by_guid, guid(o_guid) if by_guid else o_guid)

    infos = []
    for index in range(count):
        p = typeinfo_seg[0] + TYPEINFO_SIZE * index
        b = struct.unpack_from("<19i2h5i", data, p)
        (kindword, memoffset, _, _, _, _, elements, _, _, _, _, tposguid, tflags, tname, tversion, tdoc, _,
         thelp, _, impl_count, vft, size, datatype1, _, _, _) = b
        kind = kindword & 0xF
        info = TypeInfoData(index, kind, guid(tposguid), name(tname), tflags & 0xFFFF, tversion & 0xFFFF,
                            (tversion >> 16) & 0xFFFF, size, (kindword >> 11) & 0x1F, vft & 0xFFFF, string(tdoc),
                            thelp)
        if kind == TKIND_COCLASS:
            ref = datatype1
            for _ in range(impl_count):
                if ref < 0:
                    break
                reftype, rflags, _, onext = struct.unpack_from("<iiii", data, ref_seg[0] + ref)
                info.impl.append((reftype & 0xFFFFFFFF, rflags))
                ref = onext
        elif impl_count and kind in (TKIND_INTERFACE, TKIND_DISPATCH):
            info.impl.append((datatype1 & 0xFFFFFFFF, 0))
        elif kind == TKIND_ALIAS:
            info.alias = tdesc(datatype1)
        cfuncs, cvars = elements & 0xFFFF, (elements >> 16) & 0xFFFF
        if cfuncs or cvars:
            infolen = i32(memoffset)
            ids = memoffset + infolen + 4
            rec = memoffset + 4
            previous = None
            for i in range(cfuncs):
                info_word = i32(rec)
                reclen = info_word & 0xFFFF
                datatype, fflags, vtoff, _, fkccic, nargs, nopt = struct.unpack_from("<iihhihh", data, rec + 4)
                optional = reclen - nargs * 12 - (nargs * 4 if fkccic & 0x1000 else 0)
                fields = [i32(rec + 24 + 4 * j) for j in range(max(0, (optional - 24) // 4))]
                memid = i32(ids + 4 * i) & 0xFFFFFFFF
                fname = name(i32(ids + 4 * (cfuncs + cvars + i)))
                if not fname and previous is not None and previous.memid == memid:
                    fname = previous.name  # the second of a property's get/put pair often has no name of its own
                params = []
                pinfo = rec + reclen - nargs * 12
                defaults = rec + reclen - nargs * 16
                for j in range(nargs):
                    pdt, pname, pflags = struct.unpack_from("<iii", data, pinfo + 12 * j)
                    default = None
                    if pflags & PARAMFLAG_FHASDEFAULT and fkccic & 0x1000:
                        default = value(i32(defaults + 4 * j))
                    params.append(Param(name(pname), tdesc(pdt), pflags & 0xFFFF, default))
                entry = None
                if len(fields) > 2:
                    entry = fields[2] if fkccic & 0x2000 else (string(fields[2]) if fields[2] != -1 else None)
                func = Func(memid, fname, fkccic & 7, (fkccic >> 3) & 0xF, (fkccic >> 8) & 0xF, params, nopt,
                            tdesc(datatype), vtoff & 0xFFFC, fflags & 0xFFFF,
                            string(fields[1]) if len(fields) > 1 else "", fields[0] if fields else 0, entry)
                info.funcs.append(func)
                previous = func
                rec += reclen
            for i in range(cvars):
                info_word = i32(rec)
                reclen = info_word & 0xFFFF
                datatype, vflags, varkind, _, offsvalue = struct.unpack_from("<iihhi", data, rec + 4)
                memid = i32(ids + 4 * (cfuncs + i)) & 0xFFFFFFFF
                vname = name(i32(ids + 4 * (2 * cfuncs + cvars + i)))
                var = Var(memid, vname, tdesc(datatype), vflags & 0xFFFF, varkind,
                          value(offsvalue) if varkind == VAR_CONST else offsvalue,
                          string(i32(rec + 24)) if reclen > 24 else "", i32(rec + 20) if reclen > 20 else 0)
                info.vars.append(var)
                rec += reclen
        infos.append(info)
    return LibraryData(guid(posguid), lcid, varflags & 0xF, version & 0xFFFF, (version >> 16) & 0xFFFF,
                       flags & 0xFFFF, name(name_offset), string(helpstring), helpcontext, string(helpfile),
                       infos, imports)


# ----- reading the SLTG format ----------------------------------------------------------------------------------
# The older layout (MkTypLib's), which Office 97's .olb files use. Followed as Wine's typelib.c reads it: a header,
# block entries chaining the blocks, "\1CompObj" "dir", index strings, then the blocks: one per type info, and
# the library block last. After the library block come the other type infos (name, GUID, kind), the help-string
# table and the name table. A type info block has a header (0x0501), a reference table (each "*\R<lib>*#<n>"),
# a member header and the members: functions, variables and implemented interfaces, at offsets from the
# members' start. Type descriptions are WORDs, and a parameter's WORD carries its IN/OUT/LCID/RETVAL flags.


def _sltg_help(table: bytes, at: int, stream: bytes) -> str:
    """A help string, Huffman-coded against the library's word table (Wine's decode_string)."""
    if not stream or len(table) < at + 6:
        return ""
    size = struct.unpack_from("<I", table, at + 2)[0]
    t = table[at + 6:at + 6 + size]
    pos, current, words = 0, 0, []
    while True:
        p = 0
        while p < len(t) and t[p] == 0x80:
            if p + 2 >= len(t):
                return " ".join(words)
            if not current & 0xFF:
                if pos >= len(stream):
                    return " ".join(words)
                current = (stream[pos] << 8) | 1
                pos += 1
            p = p + 3 if current & 0x8000 else (t[p + 2] | (t[p + 1] << 8))
            current = (current << 1) & 0xFFFF
        if not (p + 1 < len(t) and t[p + 1]):
            return " ".join(words)
        end = t.find(b"\0", p + 1)
        if end < 0:
            return " ".join(words)
        words.append(t[p + 1:end].decode("cp1252", "replace"))
        if len(words) > 200:
            return " ".join(words)


def parse_sltg(data: bytes) -> LibraryData:
    def u16(o):
        return struct.unpack_from("<H", data, o)[0]

    def u32(o):
        return struct.unpack_from("<I", data, o)[0]

    blocks, first = u16(4), u16(10)
    entries = [struct.unpack_from("<IHH", data, 0x24 + 8 * i) for i in range(blocks - 1)]
    magic = 0x24 + 8 * (blocks - 1)
    if data[magic:magic + 8] != b"\x01CompObj" or data[magic + 9:magic + 12] != b"dir":
        raise ValueError("bad SLTG directory")
    pos = magic + 13 + 11 * (blocks - 2) + 9
    chain, order = [], first - 1
    while True:
        chain.append((pos, entries[order]))
        if entries[order][2] == 0:
            break
        pos += entries[order][0]
        order = entries[order][2] - 1
    lib = chain[-1][0]
    if u16(lib) != 0x51CC:
        raise ValueError("bad SLTG library block")
    lib_name = u16(lib + 4)
    p = lib + 6
    if u16(p) != 0xFFFF:
        p += u16(p)
    p += 2

    def lstring(o):
        n = u16(o)
        return ("", o + 2) if n == 0xFFFF else (data[o + 2:o + 2 + n].decode("cp1252", "replace"), o + 2 + n)

    doc, p = lstring(p)
    help_file, p = lstring(p)
    help_context, syskind, lcid = u32(p), u16(p + 4), u16(p + 6)
    p += 12
    libflags, major, minor = u16(p), u16(p + 2), u16(p + 4)
    lib_guid = data[p + 6:p + 22]
    p += 22 + 0x40
    count = u16(p)
    p += 2
    others = []
    for _ in range(count):
        length = 0
        w = u16(p)
        index_name = None
        if w != 0xFFFF:
            index_name = data[p + 2:p + 2 + w]
            length += w
        w = u16(p + 2 + length)
        if w != 0xFFFF:
            length += w
        name_offs = u16(p + length + 6)
        extra = u16(p + length + 8)
        help_bytes = data[p + 10 + length:p + 10 + length + extra]
        length += extra
        others.append({"index": index_name, "name": name_offs, "help": help_bytes,
                       "context": u32(p + 12 + length), "guid": data[p + 18 + length:p + 34 + length],
                       "kind": u16(p + 34 + length)})
        p += length + 36
    help_table = p + 4
    names = lib + u32(p)
    if u16(names) == 0x0200:
        names += 0x20
    names += 0x216 + 2

    def name(off):
        if off in (0xFFFF, 0xFFFE):
            return ""
        end = data.index(b"\0", names + off)
        return data[names + off:end].decode("cp1252", "replace")

    def helptext(group, off):
        return _sltg_help(data, help_table, data[group + off:names]) if off != 0xFFFF else ""

    imports: Dict[int, Tuple[Import, bool, object]] = {}
    import_libs: Dict[int, Import] = {}

    def refs_of(header: int) -> List[int]:
        """The type info's reference table, as HREFTYPEs: this library's type n is n * TYPEINFO_SIZE, another's an
        entry of `imports` with the low bit set."""
        table = u32(header + 2)
        if table == 0xFFFFFFFF:
            return []
        r = header + table
        if data[r] != 0xDF:
            return []
        number = u32(r + 0x44)
        q = r + 0x4F + number  # after the 8-byte records for each reference and 7 more bytes
        out = []
        for _ in range(number >> 3):
            text, q = lstring(q)
            try:
                lib_part, type_part = text[3:].split("*#", 1)
                lib_offs, type_num = int(lib_part, 16), int(type_part, 16)
            except ValueError:
                out.append(0xFFFFFFFF)
                continue
            if lib_offs == 0xFFFF:
                out.append(type_num * TYPEINFO_SIZE)
                continue
            if lib_offs not in import_libs:
                spec = data[names + lib_offs:data.index(b"\0", names + lib_offs)].decode("cp1252", "replace")
                # "*\G{guid}#maj.min#lcid#path#"
                body = spec[spec.index("{"):]
                guid_part, rest = body[:38], body[39:].split("#")
                vmaj, _, vmin = rest[0].partition(".")
                import_libs[lib_offs] = Import(_guid_from_text(guid_part), int(rest[1], 16), int(vmaj, 16),
                                               int(vmin or "0", 16), rest[2] if len(rest) > 2 else "")
            key = 12 * len(imports)
            imports[key] = (import_libs[lib_offs], False, type_num)
            out.append(key | 1)
        return out

    def do_type(o: int, group: int, refs: List[int]) -> Tuple[TypeDesc, int]:
        w = u16(o)
        wrap = (w & 0xE00) == 0xE00
        kind = w & 0x3F
        if kind == VT_PTR:
            inner, o = do_type(o + 2, group, refs)
            td = ("ptr", inner)
        elif kind == VT_USERDEFINED:
            index = u16(o + 2) // 4
            td, o = ("user", refs[index] if index < len(refs) else 0xFFFFFFFF), o + 4
        elif kind == VT_CARRAY:
            sa = group + u16(o + 2)
            dims = struct.unpack_from("<h", data, sa)[0]
            bounds = [struct.unpack_from("<Ii", data, sa + 16 + 8 * j) for j in range(dims)]
            inner, o = do_type(o + 4, group, refs)
            td = ("carray", inner, bounds)
        elif kind == VT_SAFEARRAY:
            inner, o = do_type(o + 4, group, refs)
            td = ("safearray", inner)
        else:
            td, o = ("vt", kind), o + 2
        return (("ptr", td) if wrap else td), o

    def elem_flags(w: int) -> int:
        if (w & 0xC000) == 0xC000:
            flags = 0
        elif w & 0x8000:
            flags = PARAMFLAG_FIN | PARAMFLAG_FOUT
        elif w & 0x4000:
            flags = PARAMFLAG_FOUT
        else:
            flags = PARAMFLAG_FIN
        if w & 0x2000:
            flags |= PARAMFLAG_FLCID
        if w & 0x80:
            flags |= PARAMFLAG_FRETVAL
        return flags

    def do_funcs(group: int, at: int, n: int, refs: List[int]) -> List[Func]:
        funcs = []
        f = group + at
        for _ in range(n):
            fmagic = data[f] & ~0x20
            kind = {0x4C: FUNC_PUREVIRTUAL, 0xCB: FUNC_DISPATCH, 0x8B: FUNC_STATIC}.get(fmagic)
            inv, nxt, fname, memid = data[f + 1], u16(f + 2), name(u16(f + 4)), u32(f + 6)
            hstring, arg_off, nacc, opt = u16(f + 12), u16(f + 14), data[f + 16], data[f + 17]
            rettype, vtblpos = u16(f + 18), u16(f + 20)
            fflags = u16(f + 22) if data[f] & 0x20 else 0
            ret, _ = do_type(f + 18 if opt & 0x80 else group + rettype, group, refs)
            nparams, noptional = nacc >> 3, (opt & 0x7E) >> 1
            params = []
            a = group + arg_off
            for j in range(nparams):
                w = u16(a)
                pname = fname if (w & ~1) == 0xFFFE else name(w & ~1)
                a += 2
                t = group + u16(a) if not w & 1 else a
                pflags = elem_flags(u16(t))
                td, after = do_type(t, group, refs)
                a = a + 2 if not w & 1 else after
                params.append(Param(pname, td, pflags))
            # The last `noptional` parameters are optional, not counting a final [retval] (Wine counts it, which
            # makes CreateItemFromTemplate's retval optional and its InFolder not).
            listed = [q for q in params if not q.flags & (PARAMFLAG_FRETVAL | PARAMFLAG_FLCID)]
            for q in listed[len(listed) - noptional:] if noptional else []:
                q.flags |= PARAMFLAG_FOPT
            if kind is not None:
                funcs.append(Func(memid, fname, kind, inv >> 4, nacc & 7, params, noptional, ret,
                                  0 if kind == FUNC_DISPATCH else vtblpos & ~1, fflags, helptext(group, hstring)))
            if nxt == 0xFFFF:
                break
            f = group + nxt
        return funcs

    def do_vars(group: int, at: int, n: int, refs: List[int]) -> List[Var]:
        out: List[Var] = []
        v = group + at
        for _ in range(n):
            vmagic, vflags = data[v], data[v + 1]
            if vmagic not in (0x0A, 0x2A):
                break
            nxt, wname, offs, vtype, memid = u16(v + 2), u16(v + 4), u16(v + 6), u16(v + 8), u32(v + 10)
            vname = out[-1].name if wname == 0xFFFE and out else name(wname)
            td, _ = do_type(v + 8 if vflags & 0x02 else group + vtype, group, refs)
            flags = u16(v + 18) if vmagic == 0x2A else 0
            if vflags & 0x80:
                flags |= 1  # VARFLAG_FREADONLY
            if vflags & 0x40:
                kind, value = VAR_DISPATCH, 0
            elif vflags & 0x10:
                kind = VAR_CONST
                if vflags & 0x08:
                    value = (VT_I4, offs)
                elif td in (("vt", VT_BSTR), ("vt", VT_LPSTR), ("vt", VT_LPWSTR)):
                    text, _ = lstring(group + offs)
                    value = (VT_BSTR, text if u16(group + offs) != 0xFFFF else None)
                else:
                    value = (VT_I4, struct.unpack_from("<i", data, group + offs)[0])
            else:
                kind, value = VAR_PERINSTANCE, offs
            out.append(Var(memid, vname, td, flags, kind, value, helptext(group, u16(v + 16))))
            if nxt == 0xFFFF:
                break
            v = group + nxt
        return out

    def do_impls(base: int, refs: List[int]) -> List[Tuple[int, int]]:
        out = []
        i = base
        while True:
            ref = u16(i + 10)
            out.append((refs[ref] if ref < len(refs) else 0xFFFFFFFF, data[i + 6]))
            if u16(i + 2) == 0xFFFF:
                return out
            i = base + u16(i + 2)

    infos = []
    for index, (block, entry) in enumerate(chain[:-1]):
        other = others[index]
        if u16(block) != 0x0501:
            raise ValueError("bad SLTG type info block")
        tmajor, tminor = u16(block + 0x12), u16(block + 0x14)
        flags1, flags2, kind = data[block + 0x1A], data[block + 0x1B], data[block + 0x1D]
        tflags = (flags1 >> 3) | (flags2 << 5)
        members = block + u32(block + 0x0A)
        group = members + 9
        tail = group + u32(members + 5)
        (cfuncs, cvars, _, _, funcs_off, vars_off, impls_off, _, _, _, alias_vt, _, _, _, simple_alias, _,
         size, alignment, _, _, vft) = struct.unpack_from("<21H", data, tail)
        refs = refs_of(block)
        info = TypeInfoData(index, TKIND_DISPATCH if tflags & TYPEFLAG_FDUAL else kind, other["guid"],
                            name(other["name"]), tflags, tmajor, tminor, size, alignment, vft,
                            _sltg_help(data, help_table, other["help"]), other["context"])
        if kind in (TKIND_INTERFACE, TKIND_COCLASS) and u16(group) == 0x004A:
            info.impl = do_impls(group, refs)
        if kind == TKIND_DISPATCH and impls_off != 0xFFFF:
            info.impl = do_impls(group + impls_off, refs)
        if kind == TKIND_ALIAS:
            info.alias = ("vt", alias_vt) if simple_alias else do_type(group + alias_vt, group, refs)[0]
        if kind in (TKIND_ENUM, TKIND_RECORD, TKIND_UNION, TKIND_DISPATCH, TKIND_MODULE) and vars_off != 0xFFFF:
            info.vars = do_vars(group, vars_off, cvars, refs)
        if kind in (TKIND_INTERFACE, TKIND_DISPATCH, TKIND_MODULE) and funcs_off != 0xFFFF:
            info.funcs = do_funcs(group, funcs_off, cfuncs, refs)
        infos.append(info)
    return LibraryData(lib_guid, lcid, syskind, major, minor, libflags, name(lib_name), doc, help_context,
                       help_file, infos, imports)


def _guid_from_text(text: str) -> bytes:
    t = text.strip("{}")
    a, b, c, d, e = t.split("-")
    return struct.pack("<IHH", int(a, 16), int(b, 16), int(c, 16)) + bytes.fromhex(d + e)


def resource_typelib(pe_bytes: bytes, number: int = 1) -> Optional[bytes]:
    import pefile

    pe = pefile.PE(data=pe_bytes, fast_load=True)
    pe.parse_data_directories([pefile.DIRECTORY_ENTRY["IMAGE_DIRECTORY_ENTRY_RESOURCE"]])
    for e in getattr(pe, "DIRECTORY_ENTRY_RESOURCE", type("R", (), {"entries": []})).entries:
        if e.name is not None and str(e.name).upper() == "TYPELIB":
            for n in e.directory.entries:
                if n.id == number:
                    lang = n.directory.entries[0]
                    return pe.get_data(lang.data.struct.OffsetToData, lang.data.struct.Size)
    return None


# ----- GUIDs and text ---------------------------------------------------------------------------------------------

def guid_text(g: bytes) -> str:
    a, b, c = struct.unpack_from("<IHH", g)
    return "{%08X-%04X-%04X-%s-%s}" % (a, b, c, g[8:10].hex().upper(), g[10:16].hex().upper())


def _wide(emu, p) -> str:
    out = bytearray()
    while p:
        ch = emu.read(p + len(out), 2)
        if ch == b"\0\0":
            break
        out += ch
    return out.decode("utf-16-le", "replace")


def _bstr(emu, text: Optional[str]) -> int:
    from .other import alloc_bstr

    return alloc_bstr(emu, text) if text else 0


# ----- the COM objects --------------------------------------------------------------------------------------------

_UNKNOWN = [("QueryInterface", 3), ("AddRef", 1), ("Release", 1)]


def _install_interfaces():
    from . import mapi

    mapi.INTERFACES.setdefault("ITypeLib", _UNKNOWN + [
        ("GetTypeInfoCount", 1), ("GetTypeInfo", 3), ("GetTypeInfoType", 3), ("GetTypeInfoOfGuid", 3),
        ("GetLibAttr", 2), ("GetTypeComp", 2), ("GetDocumentation", 6), ("IsName", 4), ("FindName", 6),
        ("ReleaseTLibAttr", 2)])
    mapi.INTERFACES.setdefault("ITypeInfo", _UNKNOWN + [
        ("GetTypeAttr", 2), ("GetTypeComp", 2), ("GetFuncDesc", 3), ("GetVarDesc", 3), ("GetNames", 5),
        ("GetRefTypeOfImplType", 3), ("GetImplTypeFlags", 3), ("GetIDsOfNames", 4), ("Invoke", 8),
        ("GetDocumentation", 6), ("GetDllEntry", 6), ("GetRefTypeInfo", 3), ("AddressOfMember", 4),
        ("CreateInstance", 4), ("GetMops", 3), ("GetContainingTypeLib", 3), ("ReleaseTypeAttr", 2),
        ("ReleaseFuncDesc", 2), ("ReleaseVarDesc", 2)])
    mapi.INTERFACES.setdefault("ITypeComp", _UNKNOWN + [("Bind", 7), ("BindType", 5)])


_install_interfaces()

IID_IUNKNOWN = bytes(8) + bytes.fromhex("C000000000000046")
IID_ITYPELIB = bytes.fromhex("0204020000000000C000000000000046")
IID_ITYPEINFO = bytes.fromhex("0104020000000000C000000000000046")
IID_ITYPECOMP = bytes.fromhex("0304020000000000C000000000000046")
IID_IDISPATCH = bytes.fromhex("0004020000000000C000000000000046")


def _classes():
    from .mapi import MapiObject

    class TypeLib(MapiObject):
        interface = "ITypeLib"

        def __init__(self, emu, data: LibraryData, path: str):
            super().__init__(emu)
            self.data, self.path = data, path
            self.infos: Dict[int, "TypeInfo"] = {}

        def QueryInterface(self, emu, iid, p_out):
            if emu.read(iid, 16) in (IID_IUNKNOWN, IID_ITYPELIB):
                emu.put_u32(p_out, self.address)
                self.refs += 1
                return S_OK
            emu.put_u32(p_out, 0)
            return E_NOINTERFACE

        def info(self, index: int) -> "TypeInfo":
            if index not in self.infos:
                self.infos[index] = TypeInfo(self.emu, self, self.data.infos[index])
            return self.infos[index]

        def GetTypeInfoCount(self, emu):
            return len(self.data.infos)

        def GetTypeInfo(self, emu, index, p_out):
            if index >= len(self.data.infos):
                emu.put_u32(p_out, 0)
                return TYPE_E_ELEMENTNOTFOUND
            ti = self.info(index)
            ti.refs += 1
            emu.put_u32(p_out, ti.address)
            return S_OK

        def GetTypeInfoType(self, emu, index, p_kind):
            if index >= len(self.data.infos):
                return TYPE_E_ELEMENTNOTFOUND
            emu.put_u32(p_kind, self.data.infos[index].kind)
            return S_OK

        def GetTypeInfoOfGuid(self, emu, p_guid, p_out):
            g = emu.read(p_guid, 16)
            for info in self.data.infos:
                if info.guid == g:
                    return self.GetTypeInfo(emu, info.index, p_out)
            emu.put_u32(p_out, 0)
            return TYPE_E_ELEMENTNOTFOUND

        def GetLibAttr(self, emu, p_out):
            d = self.data
            block = emu.alloc(32)
            emu.write(block, d.guid + struct.pack("<IIHHH", d.lcid, d.syskind, d.major, d.minor, d.flags))
            emu.put_u32(p_out, block)
            return S_OK

        def ReleaseTLibAttr(self, emu, p):
            return 0

        def GetTypeComp(self, emu, p_out):
            emu.put_u32(p_out, TypeComp(emu, self, None).address)
            return S_OK

        def GetDocumentation(self, emu, index, p_name, p_doc, p_context, p_file):
            if index == MEMBERID_NIL:
                d = self.data
                texts = (d.name, d.doc, d.help_context, d.help_file)
            elif index < len(self.data.infos):
                info = self.data.infos[index]
                texts = (info.name, info.doc, info.help_context, self.data.help_file)
            else:
                return TYPE_E_ELEMENTNOTFOUND
            _documentation(emu, texts, p_name, p_doc, p_context, p_file)
            return S_OK

        def _names(self):
            for info in self.data.infos:
                yield info, None, info.name
                for f in info.funcs:
                    yield info, f.memid, f.name
                for v in info.vars:
                    yield info, v.memid, v.name

        def IsName(self, emu, p_name, hash_value, p_found):
            wanted = _wide(emu, p_name).lower()
            for _, _, n in self._names():
                if n and n.lower() == wanted:
                    emu.write(p_name, n.encode("utf-16-le"))  # the name as the library spells it
                    emu.put_u32(p_found, 1)
                    return S_OK
            emu.put_u32(p_found, 0)
            return S_OK

        def FindName(self, emu, p_name, hash_value, p_infos, p_memids, p_count):
            wanted = _wide(emu, p_name).lower()
            room, found = emu.u32(p_count), 0
            for info, memid, n in self._names():
                if found >= room:
                    break
                if n and n.lower() == wanted:
                    ti = self.info(info.index)
                    ti.refs += 1
                    emu.put_u32(p_infos + 4 * found, ti.address)
                    emu.put_u32(p_memids + 4 * found, MEMBERID_NIL if memid is None else memid)
                    found += 1
            emu.put_u32(p_count, found)
            return S_OK

    class TypeInfo(MapiObject):
        interface = "ITypeInfo"

        def __init__(self, emu, lib: TypeLib, data: TypeInfoData, dual_interface: bool = False):
            super().__init__(emu)
            self.lib, self.data = lib, data
            # a dual interface's TKIND_DISPATCH and TKIND_INTERFACE views share one entry in the file
            self.dual_interface = dual_interface
            self._interface_view: Optional["TypeInfo"] = None

        @property
        def kind(self) -> int:
            return TKIND_INTERFACE if self.dual_interface else self.data.kind

        def QueryInterface(self, emu, iid, p_out):
            if emu.read(iid, 16) in (IID_IUNKNOWN, IID_ITYPEINFO):
                emu.put_u32(p_out, self.address)
                self.refs += 1
                return S_OK
            emu.put_u32(p_out, 0)
            return E_NOINTERFACE

        def interface_view(self) -> "TypeInfo":
            if self._interface_view is None:
                self._interface_view = TypeInfo(self.emu, self.lib, self.data, True)
            return self._interface_view

        def GetTypeAttr(self, emu, p_out):
            d = self.data
            block = emu.alloc(0x4C)
            funcs, vft, flags = len(d.funcs), d.vft_size, d.flags
            if self.kind == TKIND_DISPATCH:
                funcs, vft = len(d.funcs), 7 * 4  # a dispinterface's vtable is IDispatch's
                flags &= ~TYPEFLAG_FOLEAUTOMATION
            alias = _write_tdesc(emu, d.alias) if d.alias else bytes(8)
            emu.write(block, d.guid + struct.pack("<IIiiIII", self.lib.data.lcid, 0, -1, -1, 0, d.size, self.kind)
                      + struct.pack("<8H", funcs, len(d.vars), len(d.impl), vft, d.alignment, flags, d.major,
                                    d.minor) + alias + bytes(8))
            emu.put_u32(p_out, block)
            return S_OK

        def ReleaseTypeAttr(self, emu, p):
            return 0

        def ReleaseFuncDesc(self, emu, p):
            return 0

        def ReleaseVarDesc(self, emu, p):
            return 0

        def GetTypeComp(self, emu, p_out):
            emu.put_u32(p_out, TypeComp(emu, self.lib, self).address)
            return S_OK

        def GetFuncDesc(self, emu, index, p_out):
            if index >= len(self.data.funcs):
                return TYPE_E_ELEMENTNOTFOUND
            emu.put_u32(p_out, _write_funcdesc(emu, self.data.funcs[index], self.kind == TKIND_DISPATCH))
            return S_OK

        def GetVarDesc(self, emu, index, p_out):
            if index >= len(self.data.vars):
                return TYPE_E_ELEMENTNOTFOUND
            emu.put_u32(p_out, _write_vardesc(emu, self.data.vars[index]))
            return S_OK

        def _member(self, memid):
            for f in self.data.funcs:
                if f.memid == memid:
                    return f
            for v in self.data.vars:
                if v.memid == memid:
                    return v
            return None

        def GetNames(self, emu, memid, p_names, room, p_count):
            m = self._member(memid)
            if m is None:
                for base in self._bases():
                    if base._member(memid) is not None:
                        return base.GetNames(emu, memid, p_names, room, p_count)
                emu.put_u32(p_count, 0)
                return TYPE_E_ELEMENTNOTFOUND
            names = [m.name] + ([p.name for p in m.params] if isinstance(m, Func) else [])
            if isinstance(m, Func) and m.params and m.params[-1].flags & PARAMFLAG_FRETVAL:
                names = names[:-1]
            names = names[:room]
            for i, n in enumerate(names):
                emu.put_u32(p_names + 4 * i, _bstr(emu, n) if n else 0)
            emu.put_u32(p_count, len(names))
            return S_OK

        def _bases(self):
            for href, _ in self.data.impl:
                base = self.lib_ref(href)
                if base is not None:
                    yield base

        def lib_ref(self, href) -> Optional["TypeInfo"]:
            """The type info an HREFTYPE names: one of this library's (its offset in the type info table), or
            one imported from another library (low bit set)."""
            if href == 0xFFFFFFFE:
                return self.interface_view()
            if href & 1:
                entry = self.lib.data.imports.get(href & ~3)
                if entry is None:
                    return None
                imp, by_guid, key = entry
                other = load_registered(self.emu, imp.guid, imp.major, imp.minor, imp.lcid) or \
                    load_path(self.emu, imp.file)
                if other is None:
                    return None
                if by_guid:
                    for info in other.data.infos:
                        if info.guid == key:
                            return other.info(info.index)
                    return None
                return other.info(key) if key < len(other.data.infos) else None
            index = href // TYPEINFO_SIZE
            return self.lib.info(index) if index < len(self.lib.data.infos) else None

        def GetRefTypeOfImplType(self, emu, index, p_href):
            if index == MEMBERID_NIL:
                if self.data.kind == TKIND_DISPATCH and self.data.flags & TYPEFLAG_FDUAL:
                    emu.put_u32(p_href, 0xFFFFFFFE)
                    return S_OK
                return TYPE_E_ELEMENTNOTFOUND
            if index >= len(self.data.impl):
                return TYPE_E_ELEMENTNOTFOUND
            emu.put_u32(p_href, self.data.impl[index][0])
            return S_OK

        def GetImplTypeFlags(self, emu, index, p_flags):
            if index >= len(self.data.impl):
                return TYPE_E_ELEMENTNOTFOUND
            emu.put_u32(p_flags, self.data.impl[index][1])
            return S_OK

        def find_member(self, wanted: str):
            for f in self.data.funcs:
                if f.name.lower() == wanted:
                    return self, f
            for v in self.data.vars:
                if v.name.lower() == wanted:
                    return self, v
            for base in self._bases():
                found = base.find_member(wanted)
                if found:
                    return found
            return None

        def GetIDsOfNames(self, emu, p_names, count, p_ids):
            names = [_wide(emu, emu.u32(p_names + 4 * i)) for i in range(count)]
            found = self.find_member(names[0].lower()) if names else None
            if found is None:
                for i in range(count):
                    emu.put_u32(p_ids + 4 * i, MEMBERID_NIL)
                return DISP_E_UNKNOWNNAME
            _, m = found
            emu.put_u32(p_ids, m.memid)
            result = S_OK
            params = [p.name.lower() for p in m.params] if isinstance(m, Func) else []
            for i, n in enumerate(names[1:], 1):
                if n.lower() in params:
                    emu.put_u32(p_ids + 4 * i, params.index(n.lower()))
                else:
                    emu.put_u32(p_ids + 4 * i, MEMBERID_NIL)
                    result = DISP_E_UNKNOWNNAME
            return result

        def GetDocumentation(self, emu, memid, p_name, p_doc, p_context, p_file):
            if memid == MEMBERID_NIL:
                texts = (self.data.name, self.data.doc, self.data.help_context, self.lib.data.help_file)
            else:
                m = self._member(memid)
                if m is None:
                    for base in self._bases():
                        if base._member(memid) is not None:
                            return base.GetDocumentation(emu, memid, p_name, p_doc, p_context, p_file)
                    return TYPE_E_ELEMENTNOTFOUND
                texts = (m.name, m.doc, m.help_context, self.lib.data.help_file)
            _documentation(emu, texts, p_name, p_doc, p_context, p_file)
            return S_OK

        def GetDllEntry(self, emu, memid, invkind, p_dll, p_name, p_ordinal):
            if self.data.kind != TKIND_MODULE:
                return TYPE_E_BADMODULEKIND
            for f in self.data.funcs:
                if f.memid == memid and f.invkind & invkind:
                    if p_dll:
                        emu.put_u32(p_dll, 0)
                    if isinstance(f.entry, str):
                        if p_name:
                            emu.put_u32(p_name, _bstr(emu, f.entry))
                        if p_ordinal:
                            emu.write(p_ordinal, b"\0\0")
                    else:
                        if p_name:
                            emu.put_u32(p_name, 0)
                        if p_ordinal:
                            emu.write(p_ordinal, struct.pack("<H", (f.entry or 0) & 0xFFFF))
                    return S_OK
            return TYPE_E_ELEMENTNOTFOUND

        def GetRefTypeInfo(self, emu, href, p_out):
            ti = self.lib_ref(href)
            if ti is None:
                emu.put_u32(p_out, 0)
                return TYPE_E_ELEMENTNOTFOUND
            ti.refs += 1
            emu.put_u32(p_out, ti.address)
            return S_OK

        def AddressOfMember(self, emu, memid, invkind, p_out):
            return TYPE_E_BADMODULEKIND

        def CreateInstance(self, emu, outer, p_iid, p_out):
            if self.data.kind != TKIND_COCLASS:
                return TYPE_E_BADMODULEKIND
            create = emu.handlers.get("CoCreateInstance")
            if create is None:
                return E_NOTIMPL
            clsid = emu.alloc(16)
            emu.write(clsid, self.data.guid)
            return create[0](emu, clsid, outer, 0x17, p_iid, p_out)  # CLSCTX_ALL

        def GetMops(self, emu, memid, p_out):
            emu.put_u32(p_out, 0)
            return S_OK

        def GetContainingTypeLib(self, emu, p_lib, p_index):
            if p_lib:
                self.lib.refs += 1
                emu.put_u32(p_lib, self.lib.address)
            if p_index:
                emu.put_u32(p_index, self.data.index)
            return S_OK

        def Invoke(self, emu, instance, memid, flags, p_params, p_result, p_excep, p_argerr):
            return invoke(emu, self, instance, memid, flags, p_params, p_result, p_excep, p_argerr)

    class TypeComp(MapiObject):
        """Binding names to members (ITypeComp), for a whole library or one type."""
        interface = "ITypeComp"

        def __init__(self, emu, lib: TypeLib, info: Optional[TypeInfo]):
            super().__init__(emu)
            self.lib, self.info = lib, info

        def Bind(self, emu, p_name, hash_value, flags, p_info, p_kind, p_bind):
            wanted = _wide(emu, p_name).lower()
            scopes = [self.info] if self.info else [self.lib.info(i) for i in range(len(self.lib.data.infos))]
            for scope in scopes:
                found = scope.find_member(wanted)
                if found is None:
                    continue
                owner, m = found
                owner.refs += 1
                emu.put_u32(p_info, owner.address)
                if isinstance(m, Func):
                    emu.put_u32(p_kind, 1)  # DESCKIND_FUNCDESC
                    emu.put_u32(p_bind, _write_funcdesc(emu, m, False))
                else:
                    emu.put_u32(p_kind, 2)  # DESCKIND_VARDESC
                    emu.put_u32(p_bind, _write_vardesc(emu, m))
                return S_OK
            if not self.info:
                for i, data in enumerate(self.lib.data.infos):
                    if data.name.lower() == wanted:
                        ti = self.lib.info(i)
                        ti.refs += 1
                        emu.put_u32(p_info, ti.address)
                        emu.put_u32(p_kind, 4)  # DESCKIND_TYPECOMP
                        emu.put_u32(p_bind, TypeComp(emu, self.lib, ti).address)
                        return S_OK
            emu.put_u32(p_info, 0)
            emu.put_u32(p_kind, 0)  # DESCKIND_NONE
            emu.put_u32(p_bind, 0)
            return S_OK

        def BindType(self, emu, p_name, hash_value, p_info, p_comp):
            wanted = _wide(emu, p_name).lower()
            for i, data in enumerate(self.lib.data.infos):
                if data.name.lower() == wanted:
                    ti = self.lib.info(i)
                    ti.refs += 1
                    emu.put_u32(p_info, ti.address)
                    if p_comp:
                        emu.put_u32(p_comp, 0)
                    return S_OK
            emu.put_u32(p_info, 0)
            if p_comp:
                emu.put_u32(p_comp, 0)
            return S_OK

    return TypeLib, TypeInfo


_CLASSES = None


def classes():
    global _CLASSES
    if _CLASSES is None:
        _CLASSES = _classes()
    return _CLASSES


def _documentation(emu, texts, p_name, p_doc, p_context, p_file):
    name, doc, context, help_file = texts
    if p_name:
        emu.put_u32(p_name, _bstr(emu, name))
    if p_doc:
        emu.put_u32(p_doc, _bstr(emu, doc))
    if p_context:
        emu.put_u32(p_context, context & 0xFFFFFFFF)
    if p_file:
        emu.put_u32(p_file, _bstr(emu, help_file))


# ----- structures in emulated memory -------------------------------------------------------------------------------

def _write_tdesc(emu, td: TypeDesc) -> bytes:
    """A TYPEDESC's 8 bytes; what it points to is allocated."""
    kind = td[0]
    if kind == "vt":
        return struct.pack("<IHH", 0, td[1], 0)
    if kind in ("ptr", "safearray"):
        inner = emu.alloc(8)
        emu.write(inner, _write_tdesc(emu, td[1]))
        return struct.pack("<IHH", inner, VT_PTR if kind == "ptr" else VT_SAFEARRAY, 0)
    if kind == "user":
        return struct.pack("<IHH", td[1], VT_USERDEFINED, 0)
    if kind == "carray":
        bounds = td[2]
        block = emu.alloc(12 + 8 * max(1, len(bounds)))
        emu.write(block, _write_tdesc(emu, td[1]) + struct.pack("<HH", len(bounds), 0)
                  + b"".join(struct.pack("<Ii", c, low) for c, low in bounds))
        return struct.pack("<IHH", block, VT_CARRAY, 0)
    return bytes(8)


def _paramdesc(emu, p: Param) -> bytes:
    ex = 0
    if p.default is not None and p.flags & PARAMFLAG_FHASDEFAULT:
        ex = emu.alloc(24)
        emu.write(ex, struct.pack("<I", 24) + bytes(4) + _variant_bytes(emu, *p.default))
    return struct.pack("<IHH", ex, p.flags, 0)


def _variant_bytes(emu, vt: int, value) -> bytes:
    if value is None:
        return struct.pack("<HHHH", vt, 0, 0, 0) + bytes(8)
    if vt == VT_BSTR:
        return struct.pack("<HHHHI", vt, 0, 0, 0, _bstr(emu, value)) + bytes(4)
    if vt in (VT_R8, VT_DATE):
        return struct.pack("<HHHHd", vt, 0, 0, 0, value)
    if vt == VT_R4:
        return struct.pack("<HHHHf", vt, 0, 0, 0, value) + bytes(4)
    if vt == VT_CY:
        return struct.pack("<HHHHq", vt, 0, 0, 0, value)
    return struct.pack("<HHHHI", vt, 0, 0, 0, value & 0xFFFFFFFF) + bytes(4)


def _dispatch_view(f: Func) -> Tuple[List[Param], TypeDesc]:
    """A dual interface's method as its dispinterface shows it: the [retval] parameter becomes the result."""
    params, ret = list(f.params), ("vt", VT_VOID)
    if params and params[-1].flags & PARAMFLAG_FRETVAL and params[-1].tdesc[0] == "ptr":
        ret = params[-1].tdesc[1]
        params = params[:-1]
    params = [p for p in params if not p.flags & PARAMFLAG_FLCID]
    return params, ret


def _write_funcdesc(emu, f: Func, dispatch: bool) -> int:
    params, ret, funckind, callconv, vft = f.params, f.ret, f.funckind, f.callconv, f.vft
    if dispatch and f.funckind != FUNC_DISPATCH:
        params, ret = _dispatch_view(f)
        funckind, vft = FUNC_DISPATCH, 0
    elems = emu.alloc(16 * max(1, len(params)))
    for i, p in enumerate(params):
        emu.write(elems + 16 * i, _write_tdesc(emu, p.tdesc) + _paramdesc(emu, p))
    block = emu.alloc(0x34)
    emu.write(block, struct.pack("<IIIIII4H", f.memid, 0, elems if params else 0, funckind, f.invkind, callconv,
                                 len(params), min(f.optional, len(params)), vft, 0)
              + _write_tdesc(emu, ret) + bytes(8) + struct.pack("<HH", f.flags, 0))
    return block


def _write_vardesc(emu, v: Var) -> int:
    block = emu.alloc(0x24)
    if v.varkind == VAR_CONST:
        value = emu.alloc(16)
        emu.write(value, _variant_bytes(emu, *v.value))
        third = value
    else:
        third = (v.value or 0) & 0xFFFFFFFF
    emu.write(block, struct.pack("<III", v.memid, 0, third) + _write_tdesc(emu, v.tdesc) + bytes(8)
              + struct.pack("<HHI", v.flags, 0, v.varkind))
    return block


# ----- Invoke -----------------------------------------------------------------------------------------------------

def _resolve(info, td: TypeDesc) -> TypeDesc:
    """Follow a user-defined type to what it stands for: an alias's type, an enum's I4, an interface's pointer."""
    for _ in range(8):
        if td[0] != "user":
            return td
        ref = info.lib_ref(td[1])
        if ref is None:
            return ("vt", VT_I4)
        k = ref.data.kind
        if k == TKIND_ALIAS and ref.data.alias:
            td, info = ref.data.alias, ref
            continue
        if k == TKIND_ENUM:
            return ("vt", VT_I4)
        if k in (TKIND_INTERFACE, TKIND_DISPATCH, TKIND_COCLASS):
            return ("vt", VT_DISPATCH if k != TKIND_INTERFACE else VT_UNKNOWN)
        return ("vt", VT_I4)
    return td


def _arg_value(emu, info, td: TypeDesc, p_variant: int) -> Optional[List[int]]:
    """The stack words for one argument of type `td` taken from a VARIANT, converting it as DispInvoke does."""
    from .other import VariantChangeType

    td = _resolve(info, td)
    vt = emu.u16(p_variant)
    if td[0] == "ptr":
        inner = _resolve(info, td[1])
        if vt & VT_BYREF:
            return [emu.u32(p_variant + 8)]
        if inner == ("vt", VT_VARIANT):
            return [p_variant]
        if inner[0] == "vt" and inner[1] in (VT_DISPATCH, VT_UNKNOWN) and vt in (VT_DISPATCH, VT_UNKNOWN):
            return [emu.u32(p_variant + 8)]
        return [p_variant + 8]
    if td == ("vt", VT_VARIANT):
        return list(struct.unpack("<4I", emu.read(p_variant, 16)))
    want = td[1] if td[0] == "vt" else VT_I4
    if vt & VT_BYREF:
        target = emu.u32(p_variant + 8)
        vt &= ~VT_BYREF
        temp = emu.alloc(16)
        emu.write(temp, struct.pack("<HHHH", vt, 0, 0, 0) + emu.read(target, 8))
        p_variant = temp
    if vt != want and want not in (VT_INT, VT_UINT, VT_HRESULT):
        temp = emu.alloc(16)
        if VariantChangeType(emu, temp, p_variant, 0, want) != S_OK:
            return None
        p_variant = temp
    if want in (VT_R8, VT_DATE, VT_CY):
        return list(struct.unpack("<II", emu.read(p_variant + 8, 8)))
    return [emu.u32(p_variant + 8)]


def invoke(emu, info, instance, memid, flags, p_params, p_result, p_excep, p_argerr) -> int:
    """ITypeInfo::Invoke: find the member (here or in a base interface), turn DISPPARAMS into arguments in the
    member's order (they come last first, named ones by position), call it through the instance's vtable, and turn
    an [out, retval] parameter or the return value into the result variant."""
    target = None
    if info.data.kind == TKIND_DISPATCH and info.data.flags & TYPEFLAG_FDUAL:
        info = info.interface_view()
    stack = [info]
    seen = set()
    while stack and target is None:
        ti = stack.pop(0)
        if id(ti) in seen:
            continue
        seen.add(id(ti))
        for f in ti.data.funcs:
            if f.memid == memid and f.invkind & flags:
                target = (ti, f)
                break
        stack.extend(ti._bases())
    if target is None:
        return DISP_E_MEMBERNOTFOUND
    ti, f = target
    if f.funckind == FUNC_DISPATCH:
        return DISP_E_MEMBERNOTFOUND  # a pure dispinterface member has no vtable slot to call
    args_ptr, count, named_ptr, named = (struct.unpack("<IIII", emu.read(p_params, 16)) if p_params
                                         else (0, 0, 0, 0))
    positions = {}
    for i in range(named):
        positions[emu.u32(named_ptr + 4 * i)] = i
    params = [p for p in f.params if not p.flags & PARAMFLAG_FRETVAL]
    has_retval = len(params) < len(f.params)
    unnamed = count - named
    words: List[int] = []
    for j, p in enumerate(params):
        if p.flags & PARAMFLAG_FLCID:
            words.append(0x409)
            continue
        source = None
        if j in positions:
            source = args_ptr + 16 * positions[j]
        elif flags & (INVOKE_PROPERTYPUT | INVOKE_PROPERTYPUTREF) and j == len(params) - 1 \
                and DISPID_PROPERTYPUT in positions:
            source = args_ptr + 16 * positions[DISPID_PROPERTYPUT]
        elif j < unnamed:
            source = args_ptr + 16 * (count - 1 - j)
        if source is None:
            if not p.flags & PARAMFLAG_FOPT:
                return DISP_E_PARAMNOTOPTIONAL
            missing = emu.alloc(16)
            if p.default is not None:
                emu.write(missing, _variant_bytes(emu, *p.default))
            else:
                emu.write(missing, struct.pack("<HHHHI", VT_ERROR, 0, 0, 0, 0x80020004) + bytes(4))
            source = missing
        value = _arg_value(emu, ti, p.tdesc, source)
        if value is None:
            if p_argerr:
                emu.put_u32(p_argerr, count - 1 - j if j < unnamed else 0)
            return DISP_E_TYPEMISMATCH
        words.extend(value)
    retval_slot = 0
    if has_retval:
        retval_slot = emu.alloc(16)
        words.append(retval_slot if _resolve(ti, f.params[-1].tdesc[1]) == ("vt", VT_VARIANT)
                     else retval_slot + 8)
    fn = emu.u32(emu.u32(instance) + f.vft)
    result = emu.call(fn, instance, *words)
    ret = _resolve(ti, f.ret)
    if ret == ("vt", VT_HRESULT) and result & 0x80000000:
        if p_excep:
            emu.write(p_excep, bytes(32))
            emu.put_u32(p_excep + 28, result)  # EXCEPINFO.scode
        return 0x80020009  # DISP_E_EXCEPTION
    if p_result:
        if has_retval:
            rt = _resolve(ti, f.params[-1].tdesc[1])
            if rt == ("vt", VT_VARIANT):
                emu.write(p_result, emu.read(retval_slot, 16))
            else:
                vt = rt[1] if rt[0] == "vt" else VT_I4
                emu.write(p_result, struct.pack("<HHHH", vt, 0, 0, 0) + emu.read(retval_slot + 8, 8))
        elif ret not in (("vt", VT_VOID), ("vt", VT_HRESULT)):
            vt = ret[1] if ret[0] == "vt" else VT_I4
            emu.write(p_result, struct.pack("<HHHHI", vt, 0, 0, 0, result) + bytes(4))
    return S_OK


# ----- loading and registering ------------------------------------------------------------------------------------

def _cache(emu) -> Dict[str, object]:
    return emu.__dict__.setdefault("_type_libraries", {})


def _bytes_for(emu, path: str) -> Optional[bytes]:
    """The library's bytes: from the emulated disk, a loaded DLL, or emu.type_libraries; a PE file gives its
    TYPELIB resource (1, or the number after a final backslash)."""
    from . import filesystem
    from .winapi import module_file_name

    number = 1
    full = filesystem.full_path(emu, path)
    candidates = [(full, 1)]
    head, _, tail = full.rpartition("\\")
    if tail.isdigit():
        candidates.append((head, int(tail)))
    for candidate, number in candidates:
        raw = None
        if candidate in emu.files:
            raw = bytes(emu.files[candidate])
        elif candidate in {k.upper(): v for k, v in getattr(emu, "type_libraries", {}).items()}:
            host = {k.upper(): v for k, v in emu.type_libraries.items()}[candidate]
            with open(host, "rb") as f:
                raw = f.read()
        else:
            for base, module in emu.modules.items():
                if module_file_name(emu, base).decode("cp1252").upper() == candidate:
                    raw = bytes(module.pe.__data__)
                    break
        if raw is None:
            continue
        if raw[:2] == b"MZ":
            return resource_typelib(raw, number)
        return raw
    return None


def load_path(emu, path: str):
    """The ITypeLib for a file, loaded once per path as OLE Automation caches them; None if it can't be read."""
    from . import filesystem

    key = filesystem.full_path(emu, path)
    cache = _cache(emu)
    if key in cache:
        return cache[key]
    raw = _bytes_for(emu, path)
    if raw is None:
        if "\\" not in path:  # a bare name is looked for along the search path too
            from .filesystem import search_path
            libraries = {k.upper() for k in getattr(emu, "type_libraries", {})}
            found = search_path(emu, "", path, "", lambda c: c in emu.files or c in libraries)
            if found and found.upper() != key:
                return load_path(emu, found)
        return None
    try:
        data = parse(raw)
    except (ValueError, struct.error, IndexError):
        return None
    TypeLib, _ = classes()
    lib = TypeLib(emu, data, key)
    cache[key] = lib
    return lib


def _reg_get(emu, root: int, path: str, name: str = "") -> Optional[str]:
    from . import registry

    key = registry._find(emu, (root, path))
    if key is None:
        return None
    _, entry = registry._value(registry._values(emu, key), name)
    if entry is None:
        return None
    return entry[1].split(b"\0", 1)[0].decode("cp1252", "replace")


HKCR = 0x80000000


def query_path(emu, guid: bytes, major: int, minor: int, lcid: int) -> Optional[str]:
    """QueryPathOfRegTypeLib: HKCR\\TypeLib\\{guid}\\major.minor (the highest minor at or above the one asked
    for), then the locale, its primary language, or 0, then win32."""
    from . import registry

    base = "TypeLib\\" + guid_text(guid)
    if registry._find(emu, (HKCR, base)) is None:
        return None
    best = None
    for name in registry._subkeys(emu, (HKCR, base)):
        try:
            ma, mi = (int(x, 16) for x in name.split("."))
        except ValueError:
            continue
        if ma == major and mi >= minor and (best is None or mi > best[1]):
            best = (ma, mi, name)
    if best is None:
        return None
    for code in (lcid, lcid & 0x3FF, 0):
        path = _reg_get(emu, HKCR, f"{base}\\{best[2]}\\{code:x}\\win32")
        if path:
            return path
    return None


def load_registered(emu, guid: bytes, major: int, minor: int, lcid: int):
    path = query_path(emu, guid, major, minor, lcid)
    return load_path(emu, path) if path else None


def register(emu, lib, path: str, help_dir: Optional[str]) -> int:
    """RegisterTypeLib: the library's own key, then one under Interface for each Automation interface."""
    from . import registry

    d = lib.data
    version = f"{d.major:x}.{d.minor:x}"
    base = f"TypeLib\\{guid_text(d.guid)}\\{version}"

    def put(sub: str, text: str, name: str = ""):
        key = (HKCR, sub)
        found = registry._find(emu, key)
        values = registry.table(emu).setdefault(found or key, {})
        old, _ = registry._value(values, name)
        if old is not None:
            del values[old]
        values[name] = (registry.REG_SZ, (text + "\0").encode("cp1252", "replace"))

    put(base, d.doc or d.name)
    syskind = {SYS_WIN16: "win16", SYS_WIN32: "win32", SYS_MAC: "mac"}.get(d.syskind, "win32")
    put(f"{base}\\{d.lcid:x}\\{syskind}", path)
    put(f"{base}\\FLAGS", str(d.flags))
    if help_dir:
        put(f"{base}\\HELPDIR", help_dir)
    for info in d.infos:
        if not (info.kind == TKIND_DISPATCH or (info.kind == TKIND_INTERFACE
                                                 and info.flags & TYPEFLAG_FOLEAUTOMATION)):
            continue
        key = f"Interface\\{guid_text(info.guid)}"
        put(key, info.name)
        proxy = PS_DISPATCH if info.kind == TKIND_DISPATCH and not info.flags & TYPEFLAG_FDUAL else PS_OA_INTERFACE
        put(key + "\\ProxyStubClsid", proxy)
        put(key + "\\ProxyStubClsid32", proxy)
        put(key + "\\TypeLib", guid_text(d.guid))
        put(key + "\\TypeLib", version, "Version")
    registry.log(emu, "RegisterTypeLib", path)
    return S_OK


def _lib_object(emu, address):
    from .mapi import objects

    obj = objects(emu).get(address)
    TypeLib, _ = classes()
    return obj if isinstance(obj, TypeLib) else None


@api("LoadTypeLib", 2)
def LoadTypeLib(emu, p_path, p_out):
    return LoadTypeLibEx(emu, p_path, 0, p_out)


REGKIND_DEFAULT, REGKIND_REGISTER, REGKIND_NONE = 0, 1, 2


@api("LoadTypeLibEx", 3)
def LoadTypeLibEx(emu, p_path, regkind, p_out):
    path = _wide(emu, p_path)
    lib = load_path(emu, path)
    emu.events.append(("LoadTypeLib", path, bool(lib)))
    if lib is None:
        emu.put_u32(p_out, 0)
        return TYPE_E_CANTLOADLIBRARY
    lib.refs += 1
    emu.put_u32(p_out, lib.address)
    full = len(path) > 1 and (path[1] == ":" or path.startswith("\\\\"))
    if regkind == REGKIND_REGISTER or (regkind == REGKIND_DEFAULT and not full):
        register(emu, lib, lib.path, None)
    return S_OK


@api("LoadRegTypeLib", 5)
def LoadRegTypeLib(emu, p_guid, major, minor, lcid, p_out):
    guid = emu.read(p_guid, 16)
    path = query_path(emu, guid, major & 0xFFFF, minor & 0xFFFF, lcid)
    emu.events.append(("LoadRegTypeLib", guid_text(guid), path))
    if path is None:
        emu.put_u32(p_out, 0)
        return TYPE_E_LIBNOTREGISTERED
    lib = load_path(emu, path)
    if lib is None:
        emu.put_u32(p_out, 0)
        return TYPE_E_CANTLOADLIBRARY
    lib.refs += 1
    emu.put_u32(p_out, lib.address)
    return S_OK


@api("QueryPathOfRegTypeLib", 5)
def QueryPathOfRegTypeLib(emu, p_guid, major, minor, lcid, p_out):
    path = query_path(emu, emu.read(p_guid, 16), major & 0xFFFF, minor & 0xFFFF, lcid)
    if path is None:
        return TYPE_E_LIBNOTREGISTERED
    emu.put_u32(p_out, _bstr(emu, path))
    return S_OK


@api("RegisterTypeLib", 3)
def RegisterTypeLib(emu, p_lib, p_path, p_help):
    lib = _lib_object(emu, p_lib)
    if lib is None:
        emu.events.append(("RegisterTypeLib", "not one of ours", p_lib))
        return E_INVALIDARG
    return register(emu, lib, _wide(emu, p_path), _wide(emu, p_help) if p_help else None)


@api("UnRegisterTypeLib", 5)
def UnRegisterTypeLib(emu, p_guid, major, minor, lcid, syskind):
    from . import registry

    base = f"TypeLib\\{guid_text(emu.read(p_guid, 16))}\\{major & 0xFFFF:x}.{minor & 0xFFFF:x}"
    gone = [k for k in registry.table(emu) if k[0] == HKCR and (k[1].lower() == base.lower()
                                                                or k[1].lower().startswith(base.lower() + "\\"))]
    if not gone:
        return TYPE_E_REGISTRYACCESS
    for k in gone:
        del registry.table(emu)[k]
    return S_OK


@api("DispGetIDsOfNames", 4)
def DispGetIDsOfNames(emu, p_info, p_names, count, p_ids):
    from .mapi import objects

    info = objects(emu).get(p_info)
    if info is None or not hasattr(info, "GetIDsOfNames"):
        return E_INVALIDARG
    return info.GetIDsOfNames(emu, p_names, count, p_ids)


@api("DispInvoke", 8)
def DispInvoke(emu, this, p_info, memid, flags, p_params, p_result, p_excep, p_argerr):
    from .mapi import objects

    info = objects(emu).get(p_info)
    if info is None or not hasattr(info, "Invoke"):
        return E_INVALIDARG
    return invoke(emu, info, this, memid, flags, p_params, p_result, p_excep, p_argerr)
