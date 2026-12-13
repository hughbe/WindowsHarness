"""Log the calls a module makes through vtables and function pointers: COM and MAPI interface calls into other
emulated DLLs, which never pass through a stub and so never reach Emulator.call_observers.

    log = comtrace.trace(emu, "DLGSETP")
    ...run...
    for line in comtrace.lines(log): print(line)

Every indirect `call` in the module's code (`call [reg+disp]`, `call reg`) is watched. A call logs where it came
from, what it reached (module+offset, or the stub's name), `this` and the arguments, and on return EAX. Calls
through an import slot (`call [abs]`) are left to the stub log, unless the slot was linked to another emulated
module's export: those are logged by the export's name.

Methods are named when the object's interface is known, from mapi.INTERFACES. An interface becomes known:
  - for the harness's own objects (mapi.objects);
  - from QueryInterface with an IID mapi.INTERFACE_IIDS knows;
  - from the methods that give an object back: OpenEntry's object type, OpenProperty's and CreateMessage's
    interface, the tables of Get*Table, OpenMsgStore, OpenAddressBook, GetSession, MAPILogonEx;
  - from `name(emu, address, interface)`, for an object the module was handed.
An object's vtable is remembered with its interface, so every object of the same class is named.
"""

from __future__ import annotations

import struct
from dataclasses import dataclass, field
from typing import Dict, List, Optional, Tuple

import capstone
from capstone import x86_const as cx

from . import mapi

# MAPI object types (MAPIDEFS.H) -> interface
OBJECT_TYPES = {1: "IMsgStore", 2: "IAddrBook", 3: "IMAPIFolder", 4: "IABContainer", 5: "IMessage",
                6: "IMailUser", 7: "IAttach", 8: "IDistList", 9: "IProfSect", 10: "IMAPIStatus",
                11: "IMAPISession"}

# method -> (index of the out pointer among the arguments after `this`, how its interface is known):
# a name, ("iid", argument index) or ("objtype", argument index). An IID argument that is NULL falls back to
# the object type or the name given after it.
RETURNS = {
    "QueryInterface": (1, ("iid", 0)),
    "OpenEntry": (5, ("iid", 2), ("objtype", 4)),
    "OpenProperty": (4, ("iid", 1)),
    "CreateMessage": (2, ("iid", 0), "IMessage"),
    "CreateFolder": (5, ("iid", 3), "IMAPIFolder"),
    "OpenMsgStore": (5, ("iid", 3), "IMsgStore"),
    "OpenAddressBook": (3, ("iid", 1), "IAddrBook"),
    "OpenAttach": (2, ("iid", 1), "IAttach"),
    "CreateAttach": (2, ("iid", 0), "IAttach"),
    "GetContentsTable": (1, "IMAPITable"),
    "GetHierarchyTable": (1, "IMAPITable"),
    "GetRecipientTable": (1, "IMAPITable"),
    "GetAttachmentTable": (1, "IMAPITable"),
    "GetMsgStoresTable": (1, "IMAPITable"),
    "GetStatusTable": (1, "IMAPITable"),
    "GetReceiveFolderTable": (1, "IMAPITable"),
    "GetOutgoingQueue": (1, "IMAPITable"),
    "GetTable": (1, "IMAPITable"),
    "GetSession": (0, "IMAPISession"),
}
# exports of emulated DLLs: name -> (argument count, out pointer index, interface)
EXPORTS = {
    "MAPILogonEx": (5, 4, "IMAPISession"),
    "MAPIOpenFormMgr": (2, 1, "IMAPIFormMgr"),
}

MAPI_IID_NAMES = {iid: name for name, (iid, _) in mapi.INTERFACE_IIDS.items()}


@dataclass
class Call:
    site: int  # the call instruction
    target: int
    where: str  # what the target is: module+offset, a stub's name, an export
    this: int
    args: Tuple[int, ...]
    interface: Optional[str] = None
    method: Optional[str] = None
    slot: Optional[int] = None
    detail: str = ""
    result: Optional[int] = None
    depth: int = 0


@dataclass
class Log:
    module: str
    base: int
    calls: List[Call] = field(default_factory=list)
    vtables: Dict[int, str] = field(default_factory=dict)  # vtable address -> interface
    live: bool = False  # print each call as it returns


def _module_of(emu, address: int) -> Optional[Tuple[str, int]]:
    for m in emu.modules.values():
        size = m.pe.OPTIONAL_HEADER.SizeOfImage
        if m.base <= address < m.base + size:
            return m.names[0], address - m.base
    return None


def _where(emu, address: int) -> str:
    if address in emu.imports:
        dll, name = emu.imports[address]
        return f"{dll}!{name}"
    found = _module_of(emu, address)
    if found:
        mod, offset = found
        export = next((n for m in emu.modules.values() if mod in m.names
                       for n, a in m.exports.items() if a == address and isinstance(n, str)), None)
        return f"{mod}!{export}" if export else f"{mod}+0x{offset:X}"
    return f"0x{address:08X}"


def interface_of(emu, log: Log, this: int) -> Optional[str]:
    obj = mapi.objects(emu).get(this)
    if obj is not None:
        return obj.interface
    try:
        return log.vtables.get(emu.u32(this))
    except Exception:
        return None


def name(emu, log: Log, address: int, interface: str) -> None:
    """Say that the object at `address` has `interface` (and so has every object sharing its vtable)."""
    log.vtables[emu.u32(address)] = interface


def _iid_name(emu, p: int) -> Optional[str]:
    if not p:
        return None
    iid = emu.read(p, 16)
    return MAPI_IID_NAMES.get(iid) or "{" + iid.hex() + "}"


def _tags(emu, p: int) -> str:
    if not p:
        return "NULL"
    n = emu.u32(p)
    return "[" + ", ".join(f"0x{t:08X}" for t in struct.unpack(f"<{min(n, 64)}I", emu.read(p + 4, 4 * min(n, 64)))) + "]"


def _props(emu, count: int, p: int) -> str:
    out = []
    for i in range(min(count, 64)):
        try:
            tag, value = mapi.read_prop(emu, p + 16 * i)
        except Exception as e:  # a type read_prop doesn't read
            tag, value = emu.u32(p + 16 * i), f"<{type(e).__name__}>"
        if isinstance(value, (bytes, bytearray)) and len(value) > 48:
            value = bytes(value[:48]).hex() + f"...({len(value)} bytes)"
        elif isinstance(value, (bytes, bytearray)):
            value = bytes(value).hex()
        out.append(f"0x{tag:08X}={value!r}")
    return "{" + ", ".join(out) + "}"


def _detail(emu, method: str, args: Tuple[int, ...]) -> str:
    """The arguments of the methods worth reading, decoded."""
    try:
        if method == "QueryInterface":
            return _iid_name(emu, args[0]) or ""
        if method == "GetProps":
            return _tags(emu, args[0])
        if method == "SetProps":
            return _props(emu, args[0], args[1])
        if method == "DeleteProps":
            return _tags(emu, args[0])
        if method == "OpenProperty":
            return f"0x{args[0]:08X} {_iid_name(emu, args[1])}"
        if method in ("SetColumns", "QueryColumns") and method == "SetColumns":
            return _tags(emu, args[0])
        if method in ("Restrict", "FindRow"):
            return repr(mapi.read_restriction(emu, args[0])) if args[0] else "NULL"
        if method == "ModifyTable":  # ROWLIST: cEntries, then ROWENTRY {ulRowFlags, cValues, lpProps}
            p = args[1]
            rows = []
            for i in range(emu.u32(p)):
                flags, count, props = struct.unpack("<III", emu.read(p + 4 + 12 * i, 12))
                rows.append(f"row(flags=0x{flags:X}) {_props(emu, count, props)}")
            return f"flags=0x{args[0]:X} " + "; ".join(rows)
        if method in ("OpenEntry", "CompareEntryIDs") and args[0] and args[1]:
            return emu.read(args[1], min(args[0], 96)).hex()
    except Exception as e:
        return f"<{type(e).__name__}: {e}>"
    return ""


def _returned(emu, log: Log, call: Call) -> None:
    """Learn the interface of an object the call gave back."""
    if call.result != 0:
        return
    spec = None
    if call.method:
        spec = RETURNS.get(call.method)
    elif call.where.split("!")[-1] in EXPORTS:
        _, out, iface = EXPORTS[call.where.split("!")[-1]]
        spec = (out - 1, iface)  # call.args here are all the arguments; shift for `this`
        args = (call.this,) + call.args
        try:
            obj = emu.u32(args[out])
            if obj:
                log.vtables.setdefault(emu.u32(obj), iface)
        except Exception:
            pass
        return
    if spec is None:
        return
    out, *how = spec
    try:
        p = call.args[out]
        obj = emu.u32(p) if p else 0
        if not obj:
            return
        iface = None
        for h in how:
            if isinstance(h, str):
                iface = h
            elif h[0] == "iid" and call.args[h[1]]:
                iface = MAPI_IID_NAMES.get(emu.read(call.args[h[1]], 16))
            elif h[0] == "objtype" and call.args[h[1]]:
                iface = OBJECT_TYPES.get(emu.u32(call.args[h[1]]))
            if iface:
                break
        if iface:
            log.vtables[emu.u32(obj)] = iface
    except Exception:
        pass


def _operand_address(emu, ins) -> Optional[int]:
    op = ins.operands[0]
    if op.type == cx.X86_OP_REG:
        return None
    mem = op.mem
    address = mem.disp
    if mem.base:
        address += emu.uc.reg_read(_UC_REGS[mem.base])
    if mem.index:
        address += emu.uc.reg_read(_UC_REGS[mem.index]) * mem.scale
    return address & 0xFFFFFFFF


def _reg_map():
    from unicorn import x86_const as ux

    names = ("EAX", "EBX", "ECX", "EDX", "ESI", "EDI", "EBP", "ESP")
    return {getattr(cx, f"X86_REG_{n}"): getattr(ux, f"UC_X86_REG_{n}") for n in names}


_UC_REGS = _reg_map()


def trace(emu, module: str, live: bool = False) -> Log:
    """Watch every indirect call in `module`'s code (a name emu.module_named knows)."""
    m = emu.module_named(module)
    if m is None:
        raise KeyError(module)
    log = Log(m.names[0], m.base, live=live)
    md = capstone.Cs(capstone.CS_ARCH_X86, capstone.CS_MODE_32)
    md.detail = True
    md.skipdata = True
    pending: Dict[int, List[Call]] = {}
    for section in m.pe.sections:
        if not section.Characteristics & 0x20000000:  # IMAGE_SCN_MEM_EXECUTE
            continue
        start = m.base + section.VirtualAddress
        code = emu.read(start, section.Misc_VirtualSize)
        for ins in md.disasm(code, start):
            if ins.id != cx.X86_INS_CALL or not ins.operands:
                continue
            op = ins.operands[0]
            if op.type == cx.X86_OP_IMM:
                continue
            absolute = op.type == cx.X86_OP_MEM and not op.mem.base and not op.mem.index
            slot = op.mem.disp // 4 if op.type == cx.X86_OP_MEM and op.mem.base and not op.mem.index else None
            reg = _UC_REGS.get(op.reg) if op.type == cx.X86_OP_REG else None

            def on_call(uc, address, size, _, ins=ins, absolute=absolute, slot=slot, reg=reg):
                target = uc.reg_read(reg) if reg is not None else emu.u32(_operand_address(emu, ins))
                if absolute and target in emu.imports:
                    return  # an import stub: Emulator.call_observers sees it
                esp = uc.reg_read(_UC_REGS[cx.X86_REG_ESP])
                where = _where(emu, target)
                export = where.split("!")[-1]
                this = emu.u32(esp)
                iface = None if absolute else interface_of(emu, log, this)
                method, nargs = None, 4
                if iface and slot is not None and slot < len(mapi.INTERFACES.get(iface, [])):
                    method, nargs = mapi.INTERFACES[iface][slot]
                    nargs -= 1
                elif export in EXPORTS:
                    nargs = EXPORTS[export][0] - 1
                args = struct.unpack(f"<{nargs}I", emu.read(esp + 4, 4 * nargs)) if nargs else ()
                call = Call(address, target, where, this, args, iface, method, slot,
                            depth=sum(len(v) for v in pending.values()))
                if method:
                    call.detail = _detail(emu, method, args)
                log.calls.append(call)
                pending.setdefault(address + size, []).append(call)

            def on_return(uc, address, size, _):
                stack = pending.get(address)
                if not stack:
                    return
                call = stack.pop()
                call.result = uc.reg_read(_UC_REGS[cx.X86_REG_EAX])
                _returned(emu, log, call)
                if log.live:
                    print(line(call))

            emu.uc.hook_add(0x4, on_call, begin=ins.address, end=ins.address)  # UC_HOOK_CODE
            emu.uc.hook_add(0x4, on_return, begin=ins.address + ins.size, end=ins.address + ins.size)
    return log


def line(call: Call) -> str:
    what = f"{call.interface}::{call.method}" if call.method else (
        f"{call.interface or '?'}[slot {call.slot}]" if call.slot is not None else "")
    args = ", ".join(f"0x{a:X}" for a in call.args)
    result = "?" if call.result is None else f"0x{call.result:X}"
    detail = f"  {call.detail}" if call.detail else ""
    return (f"{'  ' * call.depth}0x{call.site:08X} {what} -> {call.where}(this=0x{call.this:X}, {args})"
            f" = {result}{detail}")


def lines(log: Log, internal: bool = False) -> List[str]:
    """The calls, without those into the traced module's own code unless `internal`."""
    return [line(c) for c in log.calls if internal or not c.where.startswith(log.module + "+")]
