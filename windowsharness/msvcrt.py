"""Python stand-ins for the Microsoft C runtime (MSVCRT.DLL) calls a program imports.

These functions are cdecl: the caller pops the arguments. Each is registered with no argument count, so it gets
the address of its first argument, and `crt` reads as many as the function takes. Memory comes from the
emulator's heap, as HeapAlloc's does; `free` releases nothing, which keeps runs reproducible.

Written for Exchange's client extension EMSUIX32.DLL (5.0.1457.3, on the Outlook 97 CD), which holds the Inbox
Assistant and the Out of Office Assistant.
"""

from __future__ import annotations

import inspect
import struct
from typing import Callable

from .emu import EmuError, Redirect
from .winapi import HANDLERS, _signed, data


def crt(*names: str):
    """Register a cdecl function under each of `names`, reading its arguments from the stack."""

    def register(fn: Callable) -> Callable:
        count = len(inspect.signature(fn).parameters) - 1

        def handler(emu, argp):
            args = struct.unpack(f"<{count}I", emu.read(argp, 4 * count)) if count else ()
            return fn(emu, *args)

        handler.__name__ = fn.__name__
        for name in names:
            HANDLERS[name] = (handler, None)
        return fn

    return register


def _variadic(*names: str):
    def register(fn: Callable) -> Callable:
        for name in names:
            HANDLERS[name] = (fn, None)
        return fn

    return register


def _wstr(emu, addr: int) -> str:
    """A string of wchar_t, each a character of the result. The C functions take a wchar_t for what it is ("Copy characters
    of one string to another", wcsncpy), so half of a surrogate pair is one too."""
    out = bytearray()
    while True:
        ch = emu.read(addr + len(out), 2)
        if ch == b"\0\0":
            return "".join(map(chr, struct.unpack(f"<{len(out) // 2}H", out)))
        out += ch


# ----- memory -----------------------------------------------------------------


@crt("malloc", "??2@YAPAXI@Z")
def malloc(emu, size):
    return emu.alloc_new(size)


@crt("free", "??3@YAXPAX@Z")
def free(emu, block):
    emu.free(block)
    return 0


@crt("_msize")
def _msize(emu, block):
    return emu.heap_sizes.get(block, 0)


@crt("_expand")
def _expand(emu, block, size):
    """Grow or shrink in place: only within the block's own size, as the bump allocator can't grow one."""
    if not block or size > emu.heap_sizes.get(block, 0):
        return 0
    emu.heap_sizes[block] = size
    return block


@crt("memmove", "memcpy")
def memmove(emu, dst, src, size):
    """memcpy too: a copy between blocks that don't overlap is the same either way."""
    if size:
        emu.copy(src, dst, size)
    return dst


@crt("memcmp")
def memcmp(emu, a, b, size):
    """The bytes compared as unsigned, NULs and all."""
    return _compare(emu.read(a, size), emu.read(b, size)) & 0xFFFFFFFF if size else 0


@crt("memset")
def memset(emu, dst, value, size):
    if size:
        emu.write(dst, bytes([value & 0xFF]) * size)
    return dst


@crt("strcpy")
def strcpy(emu, dst, src):
    emu.write(dst, emu.cstr(src) + b"\0")
    return dst


@crt("strcat")
def strcat(emu, dst, src):
    emu.write(dst + len(emu.cstr(dst)), emu.cstr(src) + b"\0")
    return dst


@crt("?_set_new_handler@@YAP6AHI@ZP6AHI@Z@Z")
def _set_new_handler(emu, handler):
    previous = emu.state.get("crt_new_handler", 0)
    emu.state["crt_new_handler"] = handler
    return previous


# ----- strings ----------------------------------------------------------------


def _fold(data: bytes) -> bytes:
    return data.lower()


def _compare(a: bytes, b: bytes) -> int:
    return (a > b) - (a < b)


@crt("strncmp")
def strncmp(emu, a, b, count):
    return _compare(emu.cstr(a)[:count], emu.cstr(b)[:count]) & 0xFFFFFFFF


@crt("_stricmp")
def _stricmp(emu, a, b):
    return _compare(_fold(emu.cstr(a)), _fold(emu.cstr(b))) & 0xFFFFFFFF


@crt("_strnicmp")
def _strnicmp(emu, a, b, count):
    return _compare(_fold(emu.cstr(a)[:count]), _fold(emu.cstr(b)[:count])) & 0xFFFFFFFF


@crt("_memicmp")
def _memicmp(emu, a, b, count):
    return _compare(_fold(emu.read(a, count)), _fold(emu.read(b, count))) & 0xFFFFFFFF


@crt("strchr")
def strchr(emu, s, ch):
    data = emu.cstr(s) + b"\0"
    i = data.find(bytes([ch & 0xFF]))
    return s + i if i >= 0 else 0


@crt("strrchr")
def strrchr(emu, s, ch):
    data = emu.cstr(s) + b"\0"
    i = data.rfind(bytes([ch & 0xFF]))
    return s + i if i >= 0 else 0


@crt("strncpy")
def strncpy(emu, dst, src, count):
    data = emu.cstr(src)[:count]
    emu.write(dst, data + bytes(count - len(data)))
    return dst


@crt("strncat")
def strncat(emu, dst, src, count):
    end = dst + len(emu.cstr(dst))
    emu.write(end, emu.cstr(src)[:count] + b"\0")
    return dst


@crt("strspn")
def strspn(emu, s, accept):
    data, chars = emu.cstr(s), set(emu.cstr(accept))
    n = 0
    while n < len(data) and data[n] in chars:
        n += 1
    return n


@crt("strtok")
def strtok(emu, s, delims):
    """Keeps its place in emu.state, as the C runtime keeps it per thread."""
    chars = set(emu.cstr(delims))
    p = s or emu.state.get("crt_strtok", 0)
    if not p:
        return 0
    data = emu.cstr(p)
    start = 0
    while start < len(data) and data[start] in chars:
        start += 1
    if start == len(data):
        emu.state["crt_strtok"] = 0
        return 0
    end = start
    while end < len(data) and data[end] not in chars:
        end += 1
    if end < len(data):
        emu.write(p + end, b"\0")
        emu.state["crt_strtok"] = p + end + 1
    else:
        emu.state["crt_strtok"] = 0
    return p + start


@crt("_strupr")
def _strupr(emu, s):
    emu.write(s, emu.cstr(s).upper())
    return s


@crt("wcslen")
def wcslen(emu, s):
    return len(_wstr(emu, s))


@crt("wcscmp")
def wcscmp(emu, a, b):
    x, y = _wstr(emu, a), _wstr(emu, b)
    return ((x > y) - (x < y)) & 0xFFFFFFFF


@crt("wcsncmp")
def wcsncmp(emu, a, b, count):
    x, y = _wstr(emu, a)[:count], _wstr(emu, b)[:count]
    return ((x > y) - (x < y)) & 0xFFFFFFFF


@crt("_wcsnicmp")
def _wcsnicmp(emu, a, b, count):
    x, y = _wstr(emu, a)[:count].lower(), _wstr(emu, b)[:count].lower()
    return ((x > y) - (x < y)) & 0xFFFFFFFF


@crt("wcschr")
def wcschr(emu, s, ch):
    i = (_wstr(emu, s) + "\0").find(chr(ch & 0xFFFF))
    return s + 2 * i if i >= 0 else 0


@crt("wcscpy")
def wcscpy(emu, dst, src):
    emu.write(dst, _wstr(emu, src).encode("utf-16-le", "surrogatepass") + b"\0\0")
    return dst


@_variadic("sprintf")
def sprintf(emu, argp):
    """The formats wsprintfA knows, and the C runtime's %e, %f and %g."""
    from .user32 import _format

    buf, fmt = emu.u32(argp), emu.u32(argp + 4)
    text = _format(emu, emu.cstr(fmt), argp + 8, crt=True)
    emu.write(buf, text + b"\0")
    return len(text)


# ----- characters and numbers -------------------------------------------------


@crt("isdigit")
def isdigit(emu, ch):
    return 4 if 0x30 <= ch <= 0x39 else 0  # _DIGIT


@crt("isspace")
def isspace(emu, ch):
    return 8 if ch in (0x20, 0x09, 0x0A, 0x0B, 0x0C, 0x0D) else 0  # _SPACE


@crt("toupper")
def toupper(emu, ch):
    return ch - 0x20 if 0x61 <= ch <= 0x7A else ch


def _parse_long(data: bytes, base: int):
    """strtol: leading white space, a sign, then digits; base 0 reads 0x and 0 prefixes. Returns (value, used)."""
    i = 0
    while i < len(data) and data[i] in b" \t\n\v\f\r":
        i += 1
    sign = 1
    if i < len(data) and data[i] in b"+-":
        sign = -1 if data[i] == 0x2D else 1
        i += 1
    if base in (0, 16) and data[i:i + 2].lower() == b"0x":
        i, base = i + 2, 16
    elif base == 0:
        base = 8 if data[i:i + 1] == b"0" else 10
    start, value = i, 0
    while i < len(data):
        c = data[i]
        digit = c - 0x30 if 0x30 <= c <= 0x39 else (c | 0x20) - 0x61 + 10 if 0x61 <= (c | 0x20) <= 0x7A else 99
        if digit >= base:
            break
        value, i = value * base + digit, i + 1
    if i == start:
        return 0, 0
    value = max(-0x80000000, min(0x7FFFFFFF, sign * value))  # LONG_MIN / LONG_MAX on overflow
    return value, i


@crt("atoi", "atol")
def atoi(emu, s):
    return _parse_long(emu.cstr(s), 10)[0] & 0xFFFFFFFF


@crt("strtol")
def strtol(emu, s, p_end, base):
    value, used = _parse_long(emu.cstr(s), base)
    if p_end:
        emu.put_u32(p_end, s + used)
    return value & 0xFFFFFFFF


@crt("_ltoa")
def _ltoa(emu, value, buf, radix):
    n = _signed(value) if radix == 10 else value
    digits, sign = "", "-" if n < 0 else ""
    n = abs(n)
    while True:
        digits = "0123456789abcdefghijklmnopqrstuvwxyz"[n % radix] + digits
        n //= radix
        if not n:
            break
    emu.write(buf, (sign + digits).encode() + b"\0")
    return buf


# ----- files and paths --------------------------------------------------------


@crt("_getcwd")
def _getcwd(emu, buf, size):
    path = b"C:\\"
    if not buf:
        buf = emu.alloc(max(size, len(path) + 1))
    emu.write(buf, path + b"\0")
    return buf


@crt("remove")
def remove(emu, path):
    key = emu.cstr(path).decode("cp1252").upper()
    if key in emu.files:
        del emu.files[key]
        return 0
    return 0xFFFFFFFF


@crt("_splitpath")
def _splitpath(emu, path, p_drive, p_dir, p_fname, p_ext):
    text = emu.cstr(path)
    drive = text[:2] if text[1:2] == b":" else b""
    rest = text[len(drive):]
    cut = max(rest.rfind(b"\\"), rest.rfind(b"/")) + 1
    folder, name = rest[:cut], rest[cut:]
    dot = name.rfind(b".")
    fname, ext = (name[:dot], name[dot:]) if dot >= 0 else (name, b"")
    for p, part in ((p_drive, drive), (p_dir, folder), (p_fname, fname), (p_ext, ext)):
        if p:
            emu.write(p, part + b"\0")
    return 0


# ----- sorting ----------------------------------------------------------------


@crt("qsort")
def qsort(emu, base, count, width, compare):
    """An insertion sort calling the program's compare(a, b): stable, which the C runtime's isn't promised to be."""
    items = [emu.read(base + i * width, width) for i in range(count)]
    scratch = emu.alloc(2 * width)
    for i in range(1, count):
        j = i
        while j > 0:
            emu.write(scratch, items[j - 1])
            emu.write(scratch + width, items[j])
            if _signed(emu.call(compare, scratch, scratch + width)) <= 0:
                break
            items[j - 1], items[j] = items[j], items[j - 1]
            j -= 1
    for i, item in enumerate(items):
        emu.write(base + i * width, item)
    return 0


# ----- start-up, exit and jumps -----------------------------------------------


@crt("_initterm")
def _initterm(emu, start, end):
    """Run each non-null function pointer in [start, end): the program's static constructors."""
    for p in range(start, end, 4):
        fn = emu.u32(p)
        if fn:
            emu.call(fn)
    return 0


@crt("__dllonexit")
def __dllonexit(emu, fn, p_begin, p_end):
    emu.state.setdefault("crt_onexit", []).append(fn)
    return fn


@crt("_onexit")
def _onexit(emu, fn):
    emu.state.setdefault("crt_onexit", []).append(fn)
    return fn


@crt("_purecall")
def _purecall(emu):
    raise EmuError("purecall", "a pure virtual function was called", emu.u32(emu.reg("esp")))


@crt("abort")
def abort(emu):
    raise EmuError("abort", "the program called abort", emu.u32(emu.reg("esp")))


# jmp_buf as Visual C++ lays it out: Ebp, Ebx, Edi, Esi, Esp, Eip, Registration (the head of the SEH chain), TryLevel,
# Cookie ("VC20" when the next two are set), UnwindFunc, UnwindData[6].
JMP_COOKIE = 0x56433230


@_variadic("_setjmp3")
def _setjmp3(emu, argp):
    from .emu import TEB_BASE

    buf, count = emu.u32(argp), emu.u32(argp + 4)
    regs = [emu.reg(r) for r in ("ebp", "ebx", "edi", "esi")]
    esp, eip = argp, emu.u32(argp - 4)  # ESP once the call has returned, and where it returns to
    registration = emu.u32(TEB_BASE)
    try_level = 0xFFFFFFFF if registration == 0xFFFFFFFF else emu.u32(registration + 0xC)
    unwind, cookie, extra = 0, 0, b""
    if count:
        unwind = emu.u32(argp + 8)
        if count > 1:
            try_level = emu.u32(argp + 12)
            cookie = JMP_COOKIE
            extra = emu.read(argp + 16, 4 * min(count - 2, 6))
    emu.write(buf, struct.pack("<10I", *regs, esp, eip, registration, try_level, cookie, unwind) + extra)
    return 0


@crt("longjmp")
def longjmp(emu, buf, value):
    """Back to the matching _setjmp3, as the C runtime does it: the SEH frames above the one saved are unwound
    (their handlers run with EXCEPTION_UNWINDING), then the saved frame's own __finally blocks inside the saved try
    level run, through the jmp_buf's unwind function when it has one."""
    from .emu import TEB_BASE
    from . import seh

    ebp, ebx, edi, esi, esp, eip, registration, try_level, cookie, unwind = struct.unpack("<10I", emu.read(buf, 40))
    if registration != emu.u32(TEB_BASE):
        seh.global_unwind(emu, registration)
    if registration not in (0, 0xFFFFFFFF):
        if cookie == JMP_COOKIE and unwind:
            emu.call(unwind, buf)
        else:
            seh.local_unwind(emu, registration, try_level)
    return Redirect(eip=eip, esp=esp, regs={"eax": value or 1, "ebp": ebp, "ebx": ebx, "edi": edi, "esi": esi})


@crt("_seh_longjmp_unwind")
def _seh_longjmp_unwind(emu, buf):
    from . import seh

    registration, try_level = struct.unpack("<2I", emu.read(buf + 24, 8))
    seh.local_unwind(emu, registration, try_level)
    return 0


# ----- for WMSUI32.DLL (the Exchange client's user interface) ------------------------------------------------
@crt("srand")
def srand(emu, seed):
    emu.state["crt_rand"] = seed


@crt("rand")
def rand(emu):
    """The C runtime's linear congruential generator."""
    seed = (emu.state.get("crt_rand", 1) * 214013 + 2531011) & 0xFFFFFFFF
    emu.state["crt_rand"] = seed
    return (seed >> 16) & 0x7FFF


@crt("strstr")
def strstr(emu, s, sub):
    at = emu.cstr(s).find(emu.cstr(sub))
    return s + at if at >= 0 else 0


@crt("strcspn")
def strcspn(emu, s, reject):
    data, chars = emu.cstr(s), set(emu.cstr(reject))
    n = 0
    while n < len(data) and data[n] not in chars:
        n += 1
    return n


# ----- multibyte strings ---------------------------------------------------------------------------------------
# The code page is Windows' 1252, which has no lead bytes, so each _mbs function is its single-byte str
# counterpart.
for _mbs, _str in (("_mbschr", "strchr"), ("_mbsrchr", "strrchr"), ("_mbsicmp", "_stricmp"),
                   ("_mbsnicmp", "_strnicmp"), ("_mbsnbicmp", "_strnicmp"), ("_mbsncmp", "strncmp"),
                   ("_mbsnbcmp", "strncmp"), ("_mbsnbcat", "strncat"),
                   ("_mbsstr", "strstr"), ("_mbsspn", "strspn"),
                   ("_mbscspn", "strcspn"), ("_mbstok", "strtok"), ("_mbsupr", "_strupr")):
    HANDLERS[_mbs] = HANDLERS[_str]


@crt("_setmbcp")
def _setmbcp(emu, codepage):
    emu.state["mbcp"] = codepage
    return 0


@crt("_getmbcp")
def _getmbcp(emu):
    return 1252


@crt("_ismbblead")
def _ismbblead(emu, ch):
    return 0


@crt("_mbsinc")
def _mbsinc(emu, p):
    return p + 1


@crt("_mbsdec")
def _mbsdec(emu, start, p):
    return p - 1 if p > start else 0


@crt("_mbslen", "_mbstrlen")
def _mbslen(emu, s):
    return len(emu.cstr(s))


@crt("_mbsnextc")
def _mbsnextc(emu, p):
    return emu.read(p, 1)[0]


# ----- exported variables and character classes ----------------------------------------------------------------
# The "C" locale's classification table, as `_ctype` holds it: one 16-bit flag word per character, after one for
# EOF. Characters 128–255 have no flags in the "C" locale.
_UPPER, _LOWER, _DIGIT, _SPACE, _PUNCT, _CONTROL, _BLANK, _HEX, _ALPHA = 0x1, 0x2, 0x4, 0x8, 0x10, 0x20, 0x40, 0x80, 0x100


def ctype_flags(ch: int) -> int:
    if ch < 0 or ch > 0x7F:
        return 0
    flags = 0
    if ch < 0x20 or ch == 0x7F:
        flags |= _CONTROL
    if ch in (0x09, 0x0A, 0x0B, 0x0C, 0x0D, 0x20):
        flags |= _SPACE
    if ch == 0x20:
        flags |= _BLANK
    if 0x41 <= ch <= 0x5A:
        flags |= _UPPER | _ALPHA
    if 0x61 <= ch <= 0x7A:
        flags |= _LOWER | _ALPHA
    if 0x30 <= ch <= 0x39:
        flags |= _DIGIT | _HEX
    if 0x41 <= ch <= 0x46 or 0x61 <= ch <= 0x66:
        flags |= _HEX
    if 0x21 <= ch <= 0x7E and not flags & (_ALPHA | _DIGIT):
        flags |= _PUNCT
    return flags


def _ctype_table() -> bytes:
    return struct.pack("<257H", 0, *(ctype_flags(c) for c in range(256)))


@data("_ctype")
def _ctype_data(emu) -> bytes:
    return _ctype_table()


@data("_pctype")
def _pctype_data(emu) -> bytes:
    return struct.pack("<I", emu.data_import("_ctype") + 2)  # indexed by character, so _pctype[-1] is EOF's


@data("_mbctype")
def _mbctype_data(emu) -> bytes:
    return bytes(257)  # code page 1252: no lead or trail bytes


@data("__mb_cur_max")
def _mb_cur_max_data(emu) -> bytes:
    return struct.pack("<i", 1)


@data("_adjust_fdiv")
def _adjust_fdiv_data(emu) -> bytes:
    return struct.pack("<i", 0)  # the processor has no Pentium FDIV flaw


@data("_fmode", "_commode")
def _zero_int(emu) -> bytes:
    return struct.pack("<i", 0)


@data("_HUGE")
def _huge_data(emu) -> bytes:
    return struct.pack("<d", float("inf"))


@crt("__p___mb_cur_max")
def __p___mb_cur_max(emu):
    return emu.data_import("__mb_cur_max")


@crt("__p__pctype")
def __p__pctype(emu):
    return emu.data_import("_pctype")


@crt("__p__mbctype")
def __p__mbctype(emu):
    return emu.data_import("_mbctype")


@crt("_isctype")
def _isctype(emu, ch, mask):
    return ctype_flags(_signed(ch)) & mask if _signed(ch) >= -1 else 0


for _name, _mask in (("isalpha", _ALPHA), ("isupper", _UPPER), ("islower", _LOWER), ("isxdigit", _HEX),
                     ("isalnum", _ALPHA | _DIGIT), ("ispunct", _PUNCT), ("iscntrl", _CONTROL),
                     ("isprint", _BLANK | _PUNCT | _ALPHA | _DIGIT), ("isgraph", _PUNCT | _ALPHA | _DIGIT)):
    HANDLERS[_name] = ((lambda mask: lambda emu, argp: ctype_flags(_signed(emu.u32(argp))) & mask)(_mask), None)


@crt("tolower")
def tolower(emu, ch):
    return ch + 0x20 if 0x41 <= ch <= 0x5A else ch


@crt("_ismbcdigit")
def _ismbcdigit(emu, ch):
    return 1 if 0x30 <= ch <= 0x39 else 0


@crt("_ismbcspace")
def _ismbcspace(emu, ch):
    return 1 if ch in (0x09, 0x0A, 0x0B, 0x0C, 0x0D, 0x20) else 0


@crt("_mbclen")
def _mbclen(emu, p):
    return 1


@crt("_errno")
def _errno(emu):
    """The address of this thread's errno."""
    if "crt_errno" not in emu.state:
        emu.state["crt_errno"] = emu.alloc(4)
    return emu.state["crt_errno"]


def set_errno(emu, value: int) -> None:
    emu.put_u32(_errno(emu), value)


EDOM, ERANGE, EINVAL, ENOENT = 33, 34, 22, 2


# ----- strings, more -------------------------------------------------------------------------------------------


@crt("strlen")
def strlen(emu, s):
    return len(emu.cstr(s))


@crt("strcmp", "_mbscmp")
def strcmp(emu, a, b):
    return _compare(emu.cstr(a), emu.cstr(b)) & 0xFFFFFFFF


@crt("strpbrk", "_mbspbrk")
def strpbrk(emu, s, accept):
    data, chars = emu.cstr(s), set(emu.cstr(accept))
    for i, c in enumerate(data):
        if c in chars:
            return s + i
    return 0


@crt("_mbsnbcpy")
def _mbsnbcpy(emu, dst, src, count):
    """As strncpy: at most `count` bytes, padded with NULs when the source is shorter."""
    data = emu.cstr(src)[:count]
    emu.write(dst, data + bytes(count - len(data)))
    return dst


@crt("_strdup")
def _strdup(emu, s):
    if not s:
        return 0
    return emu.alloc_bytes(emu.cstr(s) + b"\0")


@crt("realloc")
def realloc(emu, block, size):
    """As Windows' CRT does: no block allocates one, size 0 frees the block and returns NULL, and otherwise the block
    is resized with HeapReAlloc, which keeps it where it is when it can (Emulator.resize)."""
    if not block:
        return emu.alloc_new(size)
    if not size:
        free(emu, block)
        return 0
    if block not in emu.heap_sizes:
        new = emu.alloc_new(size)
        free(emu, block)
        return new
    try:
        return emu.resize(block, size)
    except MemoryError:
        return 0  # NULL, with the block left as it was


@crt("calloc")
def calloc(emu, count, size):
    return emu.alloc(count * size)


@crt("strtoul")
def strtoul(emu, s, p_end, base):
    data = emu.cstr(s)
    i = 0
    while i < len(data) and data[i] in b" \t\n\v\f\r":
        i += 1
    negative = data[i:i + 1] == b"-"
    if data[i:i + 1] in (b"+", b"-"):
        i += 1
    if base in (0, 16) and data[i:i + 2].lower() == b"0x":
        i, base = i + 2, 16
    elif base == 0:
        base = 8 if data[i:i + 1] == b"0" else 10
    start, value = i, 0
    while i < len(data):
        c = data[i] | 0x20
        digit = c - 0x30 if 0x30 <= c <= 0x39 else c - 0x61 + 10 if 0x61 <= c <= 0x7A else 99
        if digit >= base:
            break
        value, i = value * base + digit, i + 1
    if i == start:
        value, i = 0, 0
    elif value > 0xFFFFFFFF:
        value = 0xFFFFFFFF
        set_errno(emu, ERANGE)
    elif negative:
        value = -value & 0xFFFFFFFF
    if p_end:
        emu.put_u32(p_end, s + i)
    return value


@crt("_rotl")
def _rotl(emu, value, shift):
    shift &= 31
    return ((value << shift) | (value >> (32 - shift))) & 0xFFFFFFFF


@crt("_rotr")
def _rotr(emu, value, shift):
    shift &= 31
    return ((value >> shift) | (value << (32 - shift))) & 0xFFFFFFFF


@crt("wcsncpy")
def wcsncpy(emu, dst, src, count):
    text = _wstr(emu, src)[:count]
    emu.write(dst, text.encode("utf-16-le", "surrogatepass") + bytes(2 * (count - len(text))))
    return dst


@crt("wcsrchr")
def wcsrchr(emu, s, ch):
    i = (_wstr(emu, s) + "\0").rfind(chr(ch & 0xFFFF))
    return s + 2 * i if i >= 0 else 0


@crt("_wcsicmp")
def _wcsicmp(emu, a, b):
    x, y = _wstr(emu, a).lower(), _wstr(emu, b).lower()
    return ((x > y) - (x < y)) & 0xFFFFFFFF


@crt("_makepath")
def _makepath(emu, buf, drive, folder, name, ext):
    out = b""
    if drive:
        d = emu.cstr(drive)
        if d:
            out += d[:1] + b":"
    if folder:
        f = emu.cstr(folder)
        if f:
            out += f if f[-1:] in (b"\\", b"/") else f + b"\\"
    if name:
        out += emu.cstr(name)
    if ext:
        e = emu.cstr(ext)
        if e:
            out += e if e[:1] == b"." else b"." + e
    emu.write(buf, out + b"\0")
    return 0


@_variadic("vsprintf")
def vsprintf(emu, argp):
    from .user32 import _format

    buf, fmt, args = struct.unpack("<3I", emu.read(argp, 12))
    text = _format(emu, emu.cstr(fmt), args, crt=True)
    emu.write(buf, text + b"\0")
    return len(text)


def scan(emu, data: bytes, fmt: bytes, out_args: list) -> int:
    """The C runtime's scanf over `data`: returns the number of fields stored, or -1 (EOF) when the input ends
    before the first conversion. `out_args` gives each pointer in order."""
    i = j = stored = 0
    args = iter(out_args)
    started = False
    while j < len(fmt):
        f = fmt[j]
        if f in b" \t\n\v\f\r":
            while i < len(data) and data[i] in b" \t\n\v\f\r":
                i += 1
            j += 1
            continue
        if f != 0x25:
            if i >= len(data) or data[i] != f:
                break
            i, j = i + 1, j + 1
            continue
        j += 1
        if fmt[j:j + 1] == b"%":
            while i < len(data) and data[i] in b" \t\n\v\f\r":
                i += 1
            if i >= len(data) or data[i] != 0x25:
                break
            i, j = i + 1, j + 1
            continue
        skip = fmt[j:j + 1] == b"*"
        if skip:
            j += 1
        width = 0
        while j < len(fmt) and 0x30 <= fmt[j] <= 0x39:
            width, j = width * 10 + fmt[j] - 0x30, j + 1
        size = b""
        while j < len(fmt) and fmt[j:j + 1] in (b"h", b"l", b"L", b"I"):
            size += fmt[j:j + 1]
            j += 1
        conv = fmt[j:j + 1]
        j += 1
        if conv == b"n":
            if not skip:
                emu.put_u32(next(args), i)
            continue
        if conv not in (b"c", b"["):
            while i < len(data) and data[i] in b" \t\n\v\f\r":
                i += 1
        if i >= len(data):
            return -1 if not started and stored == 0 else stored
        started = True
        limit = width or (1 if conv == b"c" else 1 << 30)
        if conv in (b"d", b"i", b"u", b"x", b"X", b"o"):
            base = {b"d": 10, b"u": 10, b"i": 0, b"x": 16, b"X": 16, b"o": 8}[conv]
            k = i
            if k < len(data) and data[k] in b"+-" and k - i < limit:
                k += 1
            if base in (0, 16) and data[k:k + 2].lower() == b"0x" and k + 2 - i <= limit:
                k, base = k + 2, 16
            elif base == 0:
                base = 8 if data[k:k + 1] == b"0" else 10
            digits = "0123456789abcdef"[:base]
            d0 = k
            while k < len(data) and k - i < limit and chr(data[k]).lower() in digits:
                k += 1
            if k == d0:
                break
            text = data[i:k].decode().lower()
            value = int(text.replace("0x", "") if base == 16 else text, base) if text not in ("+", "-") else 0
            i = k
            if not skip:
                p = next(args)
                if size == b"h":
                    emu.write(p, struct.pack("<H", value & 0xFFFF))
                else:
                    emu.put_u32(p, value & 0xFFFFFFFF)
                stored += 1
        elif conv in (b"e", b"E", b"f", b"g", b"G"):
            import re as _re

            m = _re.match(rb"[+-]?(\d+\.?\d*|\.\d+)([eE][+-]?\d+)?", data[i:i + limit])
            if not m:
                break
            value = float(m.group(0))
            i += m.end()
            if not skip:
                p = next(args)
                emu.write(p, struct.pack("<d", value) if size in (b"l", b"L") else struct.pack("<f", value))
                stored += 1
        elif conv == b"s":
            k = i
            while k < len(data) and k - i < limit and data[k] not in b" \t\n\v\f\r":
                k += 1
            if not skip:
                emu.write(next(args), data[i:k] + b"\0")
                stored += 1
            i = k
        elif conv == b"c":
            k = min(len(data), i + limit)
            if not skip:
                emu.write(next(args), data[i:k])
                stored += 1
            i = k
        elif conv == b"[":
            negate = fmt[j:j + 1] == b"^"
            if negate:
                j += 1
            end = fmt.index(b"]", j + 1)
            spec, chars = fmt[j:end], set()
            n = 0
            while n < len(spec):
                if n + 2 < len(spec) and spec[n + 1] == 0x2D:
                    chars.update(range(spec[n], spec[n + 2] + 1))
                    n += 3
                else:
                    chars.add(spec[n])
                    n += 1
            j = end + 1
            k = i
            while k < len(data) and k - i < limit and ((data[k] in chars) != negate):
                k += 1
            if k == i:
                break
            if not skip:
                emu.write(next(args), data[i:k] + b"\0")
                stored += 1
            i = k
        else:
            raise EmuError("crt", f"scanf conversion %{conv.decode(errors='replace')} isn't supported", 0)
    return stored


@_variadic("sscanf")
def sscanf(emu, argp):
    s, fmt = emu.u32(argp), emu.u32(argp + 4)
    fmt_bytes = emu.cstr(fmt)
    count = fmt_bytes.count(b"%") + 1
    pointers = [emu.u32(argp + 8 + 4 * k) for k in range(count)]
    return scan(emu, emu.cstr(s), fmt_bytes, pointers) & 0xFFFFFFFF


# ----- floating point ------------------------------------------------------------------------------------------
# A function returning a double leaves it on the x87 stack. The value is put in a scratch slot and loaded by a
# two-instruction thunk (`fld qword ptr [slot]; ret`), so the FPU's stack and tags change as they would on Windows.


def return_double(emu, value: float) -> Redirect:
    slot = emu.state.get("crt_double_slot")
    if slot is None:
        slot = emu.state["crt_double_slot"] = emu.alloc(8)
    emu.write(slot, struct.pack("<d", value))
    thunk = emu.native("fld-return", b"\xDD\x05" + struct.pack("<I", slot) + b"\xC3")
    return Redirect(thunk, emu.reg("esp"))


def _double(emu, argp: int, k: int = 0) -> float:
    return struct.unpack("<d", emu.read(argp + 8 * k, 8))[0]


def _math(name: str, nargs: int, fn: Callable):
    def handler(emu, argp):
        import math

        values = [_double(emu, argp, k) for k in range(nargs)]
        try:
            result = fn(math, *values)
        except ValueError:
            set_errno(emu, EDOM)
            result = float("nan")
        except (OverflowError, ZeroDivisionError):
            set_errno(emu, ERANGE)
            result = float("inf")
        return return_double(emu, result)

    HANDLERS[name] = (handler, None)


def _log10(math, x):
    if x == 0:
        raise OverflowError
    if x < 0:
        raise ValueError
    return math.log10(x)


def _fmod(math, x, y):
    if y == 0:
        raise ValueError
    return math.fmod(x, y)


_math("ceil", 1, lambda m, x: float(m.ceil(x)) if m.isfinite(x) else x)
_math("floor", 1, lambda m, x: float(m.floor(x)) if m.isfinite(x) else x)
_math("fabs", 1, lambda m, x: abs(x))
_math("sqrt", 1, lambda m, x: m.sqrt(x))
_math("fmod", 2, _fmod)
_math("log10", 1, _log10)
def _ln(math, x):
    _log10(math, x)  # the same domain and range errors
    return math.log(x)


_math("log", 1, _ln)
_math("exp", 1, lambda m, x: m.exp(x))
_math("pow", 2, lambda m, x, y: m.pow(x, y))
_math("sin", 1, lambda m, x: m.sin(x))
_math("cos", 1, lambda m, x: m.cos(x))
_math("tan", 1, lambda m, x: m.tan(x))
_math("atan", 1, lambda m, x: m.atan(x))
_math("atan2", 2, lambda m, y, x: m.atan2(y, x))


@_variadic("atof")
def atof(emu, argp):
    import re as _re

    m = _re.match(rb"\s*([+-]?(\d+\.?\d*|\.\d+)([eE][+-]?\d+)?)", emu.cstr(emu.u32(argp)))
    return return_double(emu, float(m.group(1)) if m else 0.0)


# _ftol as the C runtime has it: ST(0) truncated to a 64-bit integer in EDX:EAX, and popped.
_FTOL = bytes.fromhex("558BEC83C4F4D97DFE9B668B45FE80CC0C668945FCD96DFCDF7DF4D96DFE8B45F48B55F8C9C3")


@_variadic("_ftol")
def _ftol(emu, argp):
    return Redirect(emu.native("_ftol", _FTOL), emu.reg("esp"))


@crt("_finite")
def _finite(emu, low, high):
    import math

    return 1 if math.isfinite(struct.unpack("<d", struct.pack("<II", low, high))[0]) else 0


@crt("_isnan")
def _isnan(emu, low, high):
    import math

    return 1 if math.isnan(struct.unpack("<d", struct.pack("<II", low, high))[0]) else 0


# The x87 status word's exception bits, and the C runtime's names for them (_SW_…).
_X87_TO_SW = ((0x01, 0x10), (0x02, 0x80000), (0x04, 0x08), (0x08, 0x04), (0x10, 0x02), (0x20, 0x01))


def _status(emu) -> int:
    from unicorn.x86_const import UC_X86_REG_FPSW

    sw = emu.uc.reg_read(UC_X86_REG_FPSW)
    return sum(c for x, c in _X87_TO_SW if sw & x)


@crt("_statusfp")
def _statusfp(emu):
    return _status(emu)


@crt("_clearfp")
def _clearfp(emu):
    from unicorn.x86_const import UC_X86_REG_FPSW

    status = _status(emu)
    emu.uc.reg_write(UC_X86_REG_FPSW, emu.uc.reg_read(UC_X86_REG_FPSW) & ~0x80FF)  # fnclex
    return status


# ----- streams -------------------------------------------------------------------------------------------------
# A FILE is a 32-byte block the program only passes back; the stream's state is Python's, over emu.files.

def _streams(emu) -> dict:
    return emu.state.setdefault("crt_streams", {})


@crt("fopen")
def fopen(emu, p_path, p_mode):
    path = emu.cstr(p_path).decode("cp1252").upper()
    mode = emu.cstr(p_mode).decode("ascii", "replace")
    if mode.startswith("r") and path not in emu.files:
        set_errno(emu, ENOENT)
        return 0
    if mode.startswith("w") or path not in emu.files:
        emu.files[path] = bytearray()
    stream = emu.alloc(32)
    _streams(emu)[stream] = {"path": path, "pos": len(emu.files[path]) if mode.startswith("a") else 0,
                             "mode": mode, "eof": False}
    return stream


@crt("fclose")
def fclose(emu, stream):
    return 0 if _streams(emu).pop(stream, None) is not None else 0xFFFFFFFF


@crt("fgets")
def fgets(emu, buf, size, stream):
    s = _streams(emu)[stream]
    data = emu.files[s["path"]]
    if size <= 0 or s["pos"] >= len(data):
        s["eof"] = True
        return 0
    end = data.find(b"\n", s["pos"], s["pos"] + size - 1)
    end = min(len(data), s["pos"] + size - 1) if end < 0 else end + 1
    line = bytes(data[s["pos"]:end])
    if "b" not in s["mode"]:
        line = line.replace(b"\r\n", b"\n")
    s["pos"] = end
    emu.write(buf, line + b"\0")
    return buf


@crt("rewind")
def rewind(emu, stream):
    s = _streams(emu).get(stream)
    if s:
        s["pos"], s["eof"] = 0, False
    return 0


@crt("feof")
def feof(emu, stream):
    return 0x10 if _streams(emu)[stream]["eof"] else 0


@crt("fread")
def fread(emu, buf, size, count, stream):
    s = _streams(emu)[stream]
    data = bytes(emu.files[s["path"]][s["pos"]:s["pos"] + size * count])
    emu.write(buf, data)
    s["pos"] += len(data)
    if len(data) < size * count:
        s["eof"] = True
    return len(data) // size if size else 0


@crt("fwrite")
def fwrite(emu, buf, size, count, stream):
    from . import filesystem

    s = _streams(emu)[stream]
    file = emu.files[s["path"]]
    data = emu.read(buf, size * count)
    if not filesystem.room_to_grow(emu, s["path"], len(file), max(len(file), s["pos"] + len(data))):
        return 0  # the disk is full: nothing is written
    file[s["pos"]:s["pos"] + len(data)] = data
    s["pos"] += len(data)
    return count


@crt("fseek")
def fseek(emu, stream, offset, origin):
    s = _streams(emu)[stream]
    base = {0: 0, 1: s["pos"], 2: len(emu.files[s["path"]])}[origin]
    s["pos"], s["eof"] = base + _signed(offset), False
    return 0


@crt("ftell")
def ftell(emu, stream):
    return _streams(emu)[stream]["pos"]


# The user's locale on the emulated machine, as the C runtime names it (US English, the ANSI code page 1252)
NATIVE_LOCALE = "English_United States.1252"


@crt("setlocale")
def setlocale(emu, category, p_locale):
    """Sets a category's locale (LC_ALL 0) and returns its name: "C" as every program starts, "" for the user's
    locale; NULL only asks. A locale the machine doesn't have gives NULL and changes nothing (Microsoft's setlocale
    documentation). Wine's setlocale finds a name among the machine's locales (locale_to_sname, through
    EnumSystemLocalesEx, in dlls/msvcrt/locale.c), and this machine has only US English (IsValidLocale), so "C"
    and US English's names are the ones it takes."""
    current = emu.state.setdefault("crt_locale", {})
    if p_locale:
        asked = emu.cstr(p_locale).decode("cp1252")
        name = NATIVE_LOCALE if asked == "" else asked
        if name.upper() not in ("C", NATIVE_LOCALE.upper(), "ENGLISH_UNITED STATES"):
            return 0
        name = "C" if name.upper() == "C" else NATIVE_LOCALE
        for cat in (range(6) if category == 0 else (category,)):
            current[cat] = name
    name = current.get(category if category else 0, "C")
    if category == 0 and len({current.get(c, "C") for c in range(1, 6)}) > 1:
        name = ";".join(f"LC_{k}={current.get(c, 'C')}" for c, k in
                        ((1, "COLLATE"), (2, "CTYPE"), (3, "MONETARY"), (4, "NUMERIC"), (5, "TIME")))
    return emu.alloc_bytes(name.encode("cp1252") + b"\0")


# ----- time -------------------------------------------------------------------
# Local time is UTC less the machine's time-zone bias (winapi.time_zone_bias), as the C run-time takes it from
# GetTimeZoneInformation.

UNIX_EPOCH_FILETIME = 116444736000000000


@crt("time")
def time(emu, p):
    """Seconds since 1 January 1970, from the machine's wall clock; also stored at `p` when it isn't NULL."""
    from .winapi import now_filetime

    seconds = (now_filetime(emu) - UNIX_EPOCH_FILETIME) // 10_000_000
    if p:
        emu.put_u32(p, seconds)
    return seconds & 0xFFFFFFFF


@crt("ctime")
def ctime(emu, p):
    """The time at `p` as "Wed Jan 02 02:03:55 1980\\n", in the thread's one buffer (as asctime's), or NULL for a
    time before 1970."""
    import datetime

    from .winapi import time_zone_bias

    seconds = _signed(emu.u32(p))
    if seconds < 0:
        return 0
    t = datetime.datetime(1970, 1, 1) + datetime.timedelta(seconds=seconds - 60 * time_zone_bias(emu))
    text = t.strftime("%a %b %d %H:%M:%S %Y\n").encode() + b"\0"
    from .threads import current

    buffers = emu.state.setdefault("ctime_buffers", {})
    buf = buffers.get(current(emu).id)
    if buf is None:
        buf = buffers[current(emu).id] = emu.alloc(26)
    emu.write(buf, text)
    return buf
