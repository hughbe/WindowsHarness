"""OLE Automation (OLEAUT32) beyond BSTRs and variants: safe arrays, date conversions, error objects.

A SAFEARRAY is laid out as Windows lays it out: cDims (2 bytes), fFeatures (2), cbElements (4), cLocks (4),
pvData (4), then one SAFEARRAYBOUND (cElements, lLbound) per dimension, the last dimension first. An array made by
SafeArrayCreate has FADF_HAVEVARTYPE set and its VARTYPE in the 4 bytes before the descriptor, as OLEAUT32 2.20
(Windows NT 4.0) and later keep it. Elements that own something (BSTR, VARIANT, interface pointers) are copied,
cleared and released as Windows does: a BSTR is copied with SysAllocString, a VARIANT with VariantCopy, an
interface is AddRef'd and Released through its own vtable.
"""

from __future__ import annotations

import struct

from .winapi import HANDLERS, api, const

S_OK, E_INVALIDARG, E_OUTOFMEMORY, E_UNEXPECTED = 0, 0x80070057, 0x8007000E, 0x8000FFFF
DISP_E_BADINDEX, DISP_E_ARRAYISLOCKED, DISP_E_TYPEMISMATCH, DISP_E_OVERFLOW = (0x8002000B, 0x8002000D, 0x80020005,
                                                                            0x8002000A)
DISP_E_BADVARTYPE = 0x80020008

FADF_AUTO, FADF_STATIC, FADF_EMBEDDED, FADF_FIXEDSIZE = 0x1, 0x2, 0x4, 0x10
FADF_HAVEVARTYPE, FADF_BSTR, FADF_UNKNOWN, FADF_DISPATCH, FADF_VARIANT = 0x80, 0x100, 0x200, 0x400, 0x800

VT_EMPTY, VT_NULL, VT_I2, VT_I4, VT_R4, VT_R8, VT_CY, VT_DATE, VT_BSTR, VT_DISPATCH = range(10)
VT_ERROR, VT_BOOL, VT_VARIANT, VT_UNKNOWN, VT_DECIMAL = 10, 11, 12, 13, 14
VT_I1, VT_UI1, VT_UI2, VT_UI4, VT_I8, VT_UI8, VT_INT, VT_UINT = 16, 17, 18, 19, 20, 21, 22, 23
VT_BYREF = 0x4000

ELEMENT_SIZE = {VT_I2: 2, VT_I4: 4, VT_R4: 4, VT_R8: 8, VT_CY: 8, VT_DATE: 8, VT_BSTR: 4, VT_DISPATCH: 4,
                VT_ERROR: 4, VT_BOOL: 2, VT_VARIANT: 16, VT_UNKNOWN: 4, VT_DECIMAL: 16, VT_I1: 1, VT_UI1: 1,
                VT_UI2: 2, VT_UI4: 4, VT_INT: 4, VT_UINT: 4}
FEATURES = {VT_BSTR: FADF_BSTR, VT_VARIANT: FADF_VARIANT, VT_UNKNOWN: FADF_UNKNOWN, VT_DISPATCH: FADF_DISPATCH}


# ----- interface pointers --------------------------------------------------------------------------------------------

def add_ref(emu, obj: int) -> None:
    if obj:
        emu.call(emu.u32(emu.u32(obj) + 4), obj)


def release(emu, obj: int) -> None:
    if obj:
        emu.call(emu.u32(emu.u32(obj) + 8), obj)


# ----- safe arrays ---------------------------------------------------------------------------------------------------

def _header(emu, psa):
    dims, features, size, locks, data = struct.unpack("<HHIII", emu.read(psa, 16))
    return dims, features, size, locks, data


def _bounds(emu, psa, dims):
    """The bounds in dimension order (first dimension first): [(count, lower bound)]."""
    raw = [struct.unpack("<Ii", emu.read(psa + 16 + 8 * i, 8)) for i in range(dims)]
    return list(reversed(raw))


def _count(bounds) -> int:
    n = 1
    for count, _ in bounds:
        n *= count
    return n


def _vartype(emu, psa, features) -> int:
    if features & FADF_HAVEVARTYPE:
        return emu.u32(psa - 4)
    for vt, flag in FEATURES.items():
        if features & flag:
            return vt
    return VT_EMPTY


def _clear_element(emu, features, p):
    from .other import VariantClear

    if features & FADF_BSTR:
        emu.put_u32(p, 0)
    elif features & FADF_VARIANT:
        VariantClear(emu, p)
    elif features & (FADF_UNKNOWN | FADF_DISPATCH):
        release(emu, emu.u32(p))
        emu.put_u32(p, 0)


def _copy_element(emu, features, size, dst, src):
    from .other import VariantCopy, alloc_bstr, read_bstr

    if features & FADF_BSTR:
        value = emu.u32(src)
        emu.put_u32(dst, alloc_bstr(emu, read_bstr(emu, value)) if value else 0)
    elif features & FADF_VARIANT:
        VariantCopy(emu, dst, src)
    elif features & (FADF_UNKNOWN | FADF_DISPATCH):
        value = emu.u32(src)
        add_ref(emu, value)
        emu.put_u32(dst, value)
    else:
        emu.write(dst, emu.read(src, size))


def _descriptor(emu, dims: int, with_vartype: bool) -> int:
    block = emu.alloc(4 + 16 + 8 * dims)
    psa = block + 4
    emu.write(psa, struct.pack("<HH", dims, FADF_HAVEVARTYPE if with_vartype else 0))
    return psa


def create(emu, vt: int, bounds) -> int:
    """A new array of `vt` with `bounds` [(count, lower bound)], first dimension first."""
    size = ELEMENT_SIZE.get(vt)
    if size is None or not bounds:
        return 0
    psa = _descriptor(emu, len(bounds), True)
    emu.put_u32(psa - 4, vt)
    emu.write(psa, struct.pack("<HHIII", len(bounds), FADF_HAVEVARTYPE | FEATURES.get(vt, 0), size, 0, 0))
    for i, (count, low) in enumerate(reversed(bounds)):
        emu.write(psa + 16 + 8 * i, struct.pack("<Ii", count, low))
    emu.put_u32(psa + 12, emu.alloc(max(1, size * _count(bounds))))
    return psa


@api("SafeArrayCreate", 3)
def SafeArrayCreate(emu, vt, dims, p_bounds):
    if not p_bounds or not dims:
        return 0
    bounds = [struct.unpack("<Ii", emu.read(p_bounds + 8 * i, 8)) for i in range(dims)]
    return create(emu, vt, bounds)


@api("SafeArrayCreateVector", 3)
def SafeArrayCreateVector(emu, vt, low, count):
    low = low - (1 << 32) if low & 0x80000000 else low
    return create(emu, vt, [(count, low)])


@api("SafeArrayAllocDescriptor", 2)
def SafeArrayAllocDescriptor(emu, dims, p_out):
    if not dims or dims > 0xFFFF:
        return E_INVALIDARG
    emu.put_u32(p_out, _descriptor(emu, dims, False))
    return S_OK


@api("SafeArrayAllocDescriptorEx", 3)
def SafeArrayAllocDescriptorEx(emu, vt, dims, p_out):
    if not dims or dims > 0xFFFF:
        return E_INVALIDARG
    psa = _descriptor(emu, dims, True)
    emu.put_u32(psa - 4, vt)
    emu.write(psa + 2, struct.pack("<HI", FADF_HAVEVARTYPE | FEATURES.get(vt, 0), ELEMENT_SIZE.get(vt, 0)))
    emu.put_u32(p_out, psa)
    return S_OK


@api("SafeArrayAllocData", 1)
def SafeArrayAllocData(emu, psa):
    if not psa:
        return E_INVALIDARG
    dims, _, size, _, _ = _header(emu, psa)
    emu.put_u32(psa + 12, emu.alloc(max(1, size * _count(_bounds(emu, psa, dims)))))
    return S_OK


def _destroy_data(emu, psa) -> int:
    dims, features, size, locks, data = _header(emu, psa)
    if locks:
        return DISP_E_ARRAYISLOCKED
    if data:
        for i in range(_count(_bounds(emu, psa, dims))):
            _clear_element(emu, features, data + i * size)
        if not features & (FADF_STATIC | FADF_AUTO | FADF_EMBEDDED):
            emu.put_u32(psa + 12, 0)
    return S_OK


@api("SafeArrayDestroyData", 1)
def SafeArrayDestroyData(emu, psa):
    return _destroy_data(emu, psa) if psa else E_INVALIDARG


@api("SafeArrayDestroyDescriptor", 1)
def SafeArrayDestroyDescriptor(emu, psa):
    if psa and emu.u32(psa + 8):
        return DISP_E_ARRAYISLOCKED
    return S_OK


@api("SafeArrayDestroy", 1)
def SafeArrayDestroy(emu, psa):
    if not psa:
        return S_OK
    return _destroy_data(emu, psa)


@api("SafeArrayGetDim", 1)
def SafeArrayGetDim(emu, psa):
    return emu.u16(psa) if psa else 0


@api("SafeArrayGetElemsize", 1)
def SafeArrayGetElemsize(emu, psa):
    return emu.u32(psa + 4) if psa else 0


@api("SafeArrayGetVartype", 2)
def SafeArrayGetVartype(emu, psa, p_vt):
    if not psa or not p_vt:
        return E_INVALIDARG
    vt = _vartype(emu, psa, emu.u16(psa + 2))
    if vt == VT_EMPTY:
        return DISP_E_BADVARTYPE
    emu.write(p_vt, struct.pack("<H", vt))
    return S_OK


def _bound(emu, psa, dim):
    if not psa:
        return None
    dims = emu.u16(psa)
    if not 1 <= dim <= dims:
        return None
    return _bounds(emu, psa, dims)[dim - 1]


@api("SafeArrayGetLBound", 3)
def SafeArrayGetLBound(emu, psa, dim, p_out):
    b = _bound(emu, psa, dim)
    if b is None:
        return DISP_E_BADINDEX if psa else E_INVALIDARG
    emu.put_u32(p_out, b[1] & 0xFFFFFFFF)
    return S_OK


@api("SafeArrayGetUBound", 3)
def SafeArrayGetUBound(emu, psa, dim, p_out):
    b = _bound(emu, psa, dim)
    if b is None:
        return DISP_E_BADINDEX if psa else E_INVALIDARG
    emu.put_u32(p_out, (b[1] + b[0] - 1) & 0xFFFFFFFF)
    return S_OK


@api("SafeArrayLock", 1)
def SafeArrayLock(emu, psa):
    if not psa:
        return E_INVALIDARG
    emu.put_u32(psa + 8, emu.u32(psa + 8) + 1)
    return S_OK


@api("SafeArrayUnlock", 1)
def SafeArrayUnlock(emu, psa):
    if not psa:
        return E_INVALIDARG
    locks = emu.u32(psa + 8)
    if not locks:
        return E_UNEXPECTED
    emu.put_u32(psa + 8, locks - 1)
    return S_OK


@api("SafeArrayAccessData", 2)
def SafeArrayAccessData(emu, psa, p_out):
    if not psa or not p_out:
        return E_INVALIDARG
    SafeArrayLock(emu, psa)
    emu.put_u32(p_out, emu.u32(psa + 12))
    return S_OK


@api("SafeArrayUnaccessData", 1)
def SafeArrayUnaccessData(emu, psa):
    return SafeArrayUnlock(emu, psa)


def _offset(emu, psa, p_indices):
    """The byte offset of the element at the indices (first dimension first), or None when one is out of range."""
    dims, _, size, _, _ = _header(emu, psa)
    bounds = _bounds(emu, psa, dims)
    index, stride = 0, 1
    for d, (count, low) in enumerate(bounds):
        i = struct.unpack("<i", emu.read(p_indices + 4 * d, 4))[0] - low
        if not 0 <= i < count:
            return None
        index += i * stride
        stride *= count
    return index * size


@api("SafeArrayPtrOfIndex", 3)
def SafeArrayPtrOfIndex(emu, psa, p_indices, p_out):
    if not psa or not p_indices:
        return E_INVALIDARG
    offset = _offset(emu, psa, p_indices)
    if offset is None:
        return DISP_E_BADINDEX
    emu.put_u32(p_out, emu.u32(psa + 12) + offset)
    return S_OK


@api("SafeArrayGetElement", 3)
def SafeArrayGetElement(emu, psa, p_indices, p_out):
    if not psa or not p_indices or not p_out:
        return E_INVALIDARG
    offset = _offset(emu, psa, p_indices)
    if offset is None:
        return DISP_E_BADINDEX
    _, features, size, _, data = _header(emu, psa)
    _copy_element(emu, features, size, p_out, data + offset)
    return S_OK


@api("SafeArrayPutElement", 3)
def SafeArrayPutElement(emu, psa, p_indices, value):
    from .other import VariantCopy, alloc_bstr, read_bstr

    if not psa or not p_indices:
        return E_INVALIDARG
    offset = _offset(emu, psa, p_indices)
    if offset is None:
        return DISP_E_BADINDEX
    _, features, size, _, data = _header(emu, psa)
    p = data + offset
    _clear_element(emu, features, p)
    if features & FADF_BSTR:  # a BSTR is passed itself, and copied
        emu.put_u32(p, alloc_bstr(emu, read_bstr(emu, value)) if value else 0)
    elif features & FADF_VARIANT:
        VariantCopy(emu, p, value)
    elif features & (FADF_UNKNOWN | FADF_DISPATCH):  # an interface pointer is passed itself, and AddRef'd
        add_ref(emu, value)
        emu.put_u32(p, value)
    else:
        emu.write(p, emu.read(value, size))
    return S_OK


@api("SafeArrayRedim", 2)
def SafeArrayRedim(emu, psa, p_bound):
    """Only the last dimension changes, as in Windows; elements past a smaller end are cleared."""
    if not psa or not p_bound:
        return E_INVALIDARG
    dims, features, size, locks, data = _header(emu, psa)
    if locks:
        return DISP_E_ARRAYISLOCKED
    if features & FADF_FIXEDSIZE:
        return E_INVALIDARG
    bounds = _bounds(emu, psa, dims)
    old = _count(bounds)
    count, low = struct.unpack("<Ii", emu.read(p_bound, 8))
    bounds[-1] = (count, low)
    new = _count(bounds)
    for i in range(new, old):
        _clear_element(emu, features, data + i * size)
    block = emu.alloc(max(1, new * size))
    if data:
        emu.write(block, emu.read(data, min(old, new) * size))
    emu.put_u32(psa + 12, block)
    emu.write(psa + 16, struct.pack("<Ii", count, low))  # the last dimension is stored first
    return S_OK


@api("SafeArrayCopy", 2)
def SafeArrayCopy(emu, psa, p_out):
    if not p_out:
        return E_INVALIDARG
    if not psa:
        emu.put_u32(p_out, 0)
        return S_OK
    dims, features, size, _, data = _header(emu, psa)
    has_vt = bool(features & FADF_HAVEVARTYPE)
    copy = _descriptor(emu, dims, has_vt)
    if has_vt:
        emu.put_u32(copy - 4, emu.u32(psa - 4))
    kept = features & ~(FADF_AUTO | FADF_STATIC | FADF_EMBEDDED)
    emu.write(copy, struct.pack("<HHIII", dims, kept, size, 0, 0) + emu.read(psa + 16, 8 * dims))
    n = _count(_bounds(emu, psa, dims))
    block = emu.alloc(max(1, n * size))
    if data:
        for i in range(n):
            _copy_element(emu, features, size, block + i * size, data + i * size)
    emu.put_u32(copy + 12, block)
    emu.put_u32(p_out, copy)
    return S_OK


@api("SafeArrayCopyData", 2)
def SafeArrayCopyData(emu, src, dst):
    if not src or not dst:
        return E_INVALIDARG
    dims, features, size, _, data = _header(emu, src)
    if emu.read(src + 16, 8 * dims) != emu.read(dst + 16, 8 * dims) or emu.u16(dst) != dims:
        return E_INVALIDARG
    target = emu.u32(dst + 12)
    for i in range(_count(_bounds(emu, src, dims))):
        _clear_element(emu, features, target + i * size)
        _copy_element(emu, features, size, target + i * size, data + i * size)
    return S_OK


# ----- variants --------------------------------------------------------------------------------------------------

@api("VariantChangeTypeEx", 5)
def VariantChangeTypeEx(emu, dst, src, lcid, flags, vt):
    """English (United States) is the only locale, so the LCID changes nothing."""
    from .other import VariantChangeType

    return VariantChangeType(emu, dst, src, flags, vt)


@api("VariantCopyInd", 2)
def VariantCopyInd(emu, dst, src):
    """Copy a variant, following one VT_BYREF to the value it points at."""
    from .other import VariantCopy

    vt = emu.u16(src)
    if not vt & VT_BYREF:
        return VariantCopy(emu, dst, src)
    base = vt & ~VT_BYREF
    target = emu.u32(src + 8)
    if base == VT_VARIANT:
        return VariantCopy(emu, dst, target)
    size = ELEMENT_SIZE.get(base)
    if size is None:
        return DISP_E_BADVARTYPE
    temp = emu.alloc(16)
    emu.write(temp, struct.pack("<HHHH", base, 0, 0, 0) + emu.read(target, size).ljust(8, b"\0"))
    return VariantCopy(emu, dst, temp)


# ----- dates -----------------------------------------------------------------------------------------------------
# An OLE date is days since 1899-12-30 as a double; a DOS date is (year-1980)<<9 | month<<5 | day, a DOS time
# hour<<11 | minute<<5 | second/2.

def _ole_from_parts(year, month, day, hour, minute, second) -> float:
    import datetime

    when = datetime.datetime(year, month, day, hour, minute, second)
    delta = when - datetime.datetime(1899, 12, 30)
    days = delta.days
    fraction = delta.seconds / 86400
    return days + fraction if days >= 0 else days - fraction  # before 1899-12-30 the time still counts forward


def _parts_from_ole(value: float):
    import datetime
    import math

    days = math.trunc(value)
    seconds = round(abs(value - days) * 86400)
    when = datetime.datetime(1899, 12, 30) + datetime.timedelta(days=days, seconds=seconds)
    return when


def _put_double(emu, p, value: float):
    emu.write(p, struct.pack("<d", value))


@api("DosDateTimeToVariantTime", 3)
def DosDateTimeToVariantTime(emu, date, time, p_out):
    year, month, day = 1980 + (date >> 9), (date >> 5) & 0xF, date & 0x1F
    hour, minute, second = time >> 11, (time >> 5) & 0x3F, (time & 0x1F) * 2
    try:
        _put_double(emu, p_out, _ole_from_parts(year, month, day, hour, minute, second))
    except ValueError:
        return 0
    return 1


@api("VariantTimeToDosDateTime", 3)
def VariantTimeToDosDateTime(emu, low, high, p_date, p_time):
    value = struct.unpack("<d", struct.pack("<II", low, high))[0]
    try:
        when = _parts_from_ole(value)
    except (OverflowError, ValueError):
        return 0
    if not 1980 <= when.year <= 2107:
        return 0
    emu.write(p_date, struct.pack("<H", ((when.year - 1980) << 9) | (when.month << 5) | when.day))
    emu.write(p_time, struct.pack("<H", (when.hour << 11) | (when.minute << 5) | (when.second // 2)))
    return 1


HANDLERS["VariantTimeToDosDateTime"] = (VariantTimeToDosDateTime, 4)  # the double takes two argument slots


@api("SystemTimeToVariantTime", 2)
def SystemTimeToVariantTime(emu, p_st, p_out):
    year, month, _, day, hour, minute, second, _ = struct.unpack("<8H", emu.read(p_st, 16))
    try:
        _put_double(emu, p_out, _ole_from_parts(year, month, day, hour, minute, second))
    except ValueError:
        return 0
    return 1


@api("VariantTimeToSystemTime", 3)
def VariantTimeToSystemTime(emu, low, high, p_st):
    value = struct.unpack("<d", struct.pack("<II", low, high))[0]
    try:
        when = _parts_from_ole(value)
    except (OverflowError, ValueError):
        return 0
    weekday = (when.weekday() + 1) % 7
    emu.write(p_st, struct.pack("<8H", when.year, when.month, weekday, when.day, when.hour, when.minute,
                                when.second, 0))
    return 1


# ----- error objects ---------------------------------------------------------------------------------------------
# CreateErrorInfo gives an object with both ICreateErrorInfo and IErrorInfo; SetErrorInfo keeps one per thread
# (there is one thread), and GetErrorInfo hands it over and clears it, as Windows does.

def _install_interfaces():
    from . import mapi

    unknown = [("QueryInterface", 3), ("AddRef", 1), ("Release", 1)]
    mapi.INTERFACES.setdefault("IErrorInfo", unknown + [
        ("GetGUID", 2), ("GetSource", 2), ("GetDescription", 2), ("GetHelpFile", 2), ("GetHelpContext", 2)])
    mapi.INTERFACES.setdefault("ICreateErrorInfo", unknown + [
        ("SetGUID", 2), ("SetSource", 2), ("SetDescription", 2), ("SetHelpFile", 2), ("SetHelpContext", 2)])


_install_interfaces()

def _make_error_objects():
    from .mapi import MapiObject, objects

    class ErrorInfo(MapiObject):
        interface = "IErrorInfo"

        def __init__(self, emu):
            super().__init__(emu)
            self.guid, self.source, self.description, self.help_file, self.context = bytes(16), "", "", "", 0
            self.creator = CreateErrorInfoObject(emu, self)

        def QueryInterface(self, emu, iid, p_out):
            # One object with two interfaces: IErrorInfo here, ICreateErrorInfo on `creator`.
            if self.creator.supports(emu.read(iid, 16)) and not self.supports(emu.read(iid, 16)):
                emu.put_u32(p_out, self.creator.address)
                self.refs += 1
                return S_OK
            return super().QueryInterface(emu, iid, p_out)

        def _bstr(self, emu, p_out, text):
            from .other import alloc_bstr

            emu.put_u32(p_out, alloc_bstr(emu, text) if text else 0)
            return S_OK

        def GetGUID(self, emu, p_out):
            emu.write(p_out, self.guid)
            return S_OK

        def GetSource(self, emu, p_out):
            return self._bstr(emu, p_out, self.source)

        def GetDescription(self, emu, p_out):
            return self._bstr(emu, p_out, self.description)

        def GetHelpFile(self, emu, p_out):
            return self._bstr(emu, p_out, self.help_file)

        def GetHelpContext(self, emu, p_out):
            emu.put_u32(p_out, self.context)
            return S_OK

    class CreateErrorInfoObject(MapiObject):
        interface = "ICreateErrorInfo"

        def __init__(self, emu, info):
            super().__init__(emu)
            self.info = info

        def QueryInterface(self, emu, iid, p_out):
            return self.info.QueryInterface(emu, iid, p_out)

        def AddRef(self, emu):
            return self.info.AddRef(emu)

        def Release(self, emu):
            return self.info.Release(emu)

        def _wide(self, emu, p):
            from .registry import _text

            return _text(emu, p, True)

        def SetGUID(self, emu, p_guid):
            self.info.guid = emu.read(p_guid, 16)
            return S_OK

        def SetSource(self, emu, p):
            self.info.source = self._wide(emu, p)
            return S_OK

        def SetDescription(self, emu, p):
            self.info.description = self._wide(emu, p)
            return S_OK

        def SetHelpFile(self, emu, p):
            self.info.help_file = self._wide(emu, p)
            return S_OK

        def SetHelpContext(self, emu, context):
            self.info.context = context
            return S_OK

    return ErrorInfo, objects


@api("CreateErrorInfo", 1)
def CreateErrorInfo(emu, p_out):
    ErrorInfo, _ = _make_error_objects()
    info = ErrorInfo(emu)
    emu.put_u32(p_out, info.creator.address)
    return S_OK


@api("SetErrorInfo", 2)
def SetErrorInfo(emu, reserved, info):
    old = emu.state.get("error_info", 0)
    if info:
        add_ref(emu, info)
    emu.state["error_info"] = info
    if old:
        release(emu, old)
    return S_OK


S_FALSE = 1


@api("GetErrorInfo", 2)
def GetErrorInfo(emu, reserved, p_out):
    info = emu.state.pop("error_info", 0)
    emu.put_u32(p_out, info)
    return S_OK if info else S_FALSE


# ----- the running object table, as far as one process sees it -----------------------------------------------------

@api("RegisterActiveObject", 4)
def RegisterActiveObject(emu, unknown, p_clsid, flags, p_register):
    table = emu.state.setdefault("active_objects", {})
    cookie = len(table) + 1
    add_ref(emu, unknown)
    table[cookie] = (emu.read(p_clsid, 16), unknown)
    if p_register:
        emu.put_u32(p_register, cookie)
    return S_OK


@api("RevokeActiveObject", 2)
def RevokeActiveObject(emu, cookie, reserved):
    entry = emu.state.setdefault("active_objects", {}).pop(cookie, None)
    if entry is None:
        return E_INVALIDARG
    release(emu, entry[1])
    return S_OK


MK_E_UNAVAILABLE = 0x800401E3


@api("GetActiveObject", 3)
def GetActiveObject(emu, p_clsid, reserved, p_out):
    clsid = emu.read(p_clsid, 16)
    for c, unknown in emu.state.get("active_objects", {}).values():
        if c == clsid:
            add_ref(emu, unknown)
            emu.put_u32(p_out, unknown)
            return S_OK
    emu.put_u32(p_out, 0)
    return MK_E_UNAVAILABLE


const("OaBuildVersion", 0, (20 << 16) | 4054)  # OLE Automation 2.20.4054, as NT 4.0 SP3 has it
