"""Windows NT's security calls (ADVAPI32): access tokens, SIDs, security descriptors and ACLs, for one interactive
user. Programs mostly use them to find who the user is and to make objects only that user can open; nothing here
checks access, as one user owns everything in the emulated machine."""

from __future__ import annotations

import re
import struct

from . import winapi
from .winapi import FAKE_MODULES, HANDLERS, api

ERROR_NO_TOKEN = 1008
ERROR_INSUFFICIENT_BUFFER = 122
ERROR_INVALID_PARAMETER = 87
ERROR_NONE_MAPPED = 1332

# The user: S-1-5-21-…-1000, a local account, as a Windows NT 4.0 machine gives its first user.
USER_NAME, DOMAIN_NAME = "User", "COMPUTER"
USER_SID = (5, (21, 1004336348, 1177238915, 682003330, 1000))
SIDS = {
    USER_SID: (USER_NAME, DOMAIN_NAME, 1),  # SidTypeUser
    (1, (0,)): ("Everyone", "", 5),  # S-1-1-0, SidTypeWellKnownGroup
    (5, (32, 544)): ("Administrators", "BUILTIN", 4),  # S-1-5-32-544, SidTypeAlias
    (5, (32, 545)): ("Users", "BUILTIN", 4),  # S-1-5-32-545
    (5, (4,)): ("INTERACTIVE", "NT AUTHORITY", 5),  # S-1-5-4
    (5, (11,)): ("Authenticated Users", "NT AUTHORITY", 5),  # S-1-5-11
    (5, (18,)): ("SYSTEM", "NT AUTHORITY", 5),  # S-1-5-18
}
LOGON_SID = (5, (5, 0, 0x1A3B4))  # S-1-5-5-0-…: this logon session
# The groups of an interactive logon's token. Programs tell a desktop user from a service by INTERACTIVE (MAPI
# treats a process without it as an NT service and refuses logon UI).
SE_GROUP_DEFAULT = 7  # SE_GROUP_MANDATORY | ENABLED_BY_DEFAULT | ENABLED
SE_GROUP_OWNER, SE_GROUP_LOGON_ID = 8, 0xC0000000
TOKEN_GROUP_LIST = [
    ((1, (0,)), SE_GROUP_DEFAULT),
    ((5, (32, 544)), SE_GROUP_DEFAULT | SE_GROUP_OWNER),
    ((5, (32, 545)), SE_GROUP_DEFAULT),
    ((5, (4,)), SE_GROUP_DEFAULT),
    ((5, (11,)), SE_GROUP_DEFAULT),
    (LOGON_SID, SE_GROUP_DEFAULT | SE_GROUP_LOGON_ID),
]

TOKEN_USER, TOKEN_GROUPS, TOKEN_OWNER, TOKEN_PRIMARY_GROUP, TOKEN_DEFAULT_DACL = 1, 2, 4, 5, 6
TOKEN_STATISTICS = 10


def sid_bytes(authority: int, subauthorities) -> bytes:
    """A SID's binary form: revision 1, the count, the 6-byte authority (big-endian) and the subauthorities."""
    return struct.pack("<BB", 1, len(subauthorities)) + authority.to_bytes(6, "big") + \
        struct.pack(f"<{len(subauthorities)}I", *subauthorities)


def read_sid(emu, p: int):
    """(authority, subauthorities) of the SID at p, or None if it isn't one."""
    if not p:
        return None
    revision, count = emu.read(p, 2)
    if revision != 1 or count > 15:
        return None
    authority = int.from_bytes(emu.read(p + 2, 6), "big")
    return authority, struct.unpack(f"<{count}I", emu.read(p + 8, 4 * count))


def _sid_length(emu, p: int) -> int:
    return 8 + 4 * emu.read(p + 1, 1)[0]


class Token:
    """An access token: the process's (OpenProcessToken). It holds no file position, unlike a file handle."""

    def __init__(self, access: int, impersonation: bool = False):
        self.access, self.impersonation = access, impersonation


def _new_handle(emu, obj) -> int:
    handle = winapi.new_handle(emu)
    emu.handles[handle] = obj
    return handle


# The process's token handles. EMSMDB32 and MAPI32 check the caller's account on every call (OpenThreadToken twice,
# OpenProcessToken, GetTokenInformation for TokenUser, CloseHandle): tens of thousands of times in one Outlook run.
# So those calls are x86 routines (install_routines), which need token handles they can give out and take back
# without Python: TOKEN_POOL kernel handle numbers, taken from the machine's counter once per process, with a bitmap
# of the free ones in the handle table's header (saved with it at a checkpoint). Each open still gets a handle no
# other open object has, as on Windows; once all are open, OpenProcessToken gives ordinary handles.
TOKEN_POOL = 32
TOKENS_FREE = 0x7F200004  # winapi.HANDLE_TABLE + 4: bit k set while pool handle k is free


def _pool(emu) -> int:
    """The first of this process's pool token handles (the rest follow, 4 apart)."""
    return emu.token_pool


def _pool_index(emu, handle: int):
    k, rest = divmod(handle - _pool(emu), 4)
    return k if not rest and 0 <= k < TOKEN_POOL else None


def _free_bits(emu) -> int:
    return emu.u32(TOKENS_FREE)


def make_pool(emu) -> None:
    """Take this process's pool token handles from the machine's counter, all free."""
    first = winapi.new_handle(emu)
    for k in range(1, TOKEN_POOL):
        assert winapi.new_handle(emu) == first + 4 * k
    emu.token_pool = first
    for k in range(TOKEN_POOL):
        emu.handles[first + 4 * k] = Token(0)
    emu.put_u32(TOKENS_FREE, (1 << TOKEN_POOL) - 1)


def close_pooled(emu, handle: int):
    """CloseHandle of a pool token handle: 1 when it was open, 0 (ERROR_INVALID_HANDLE) when it wasn't; None for a
    handle not in the pool."""
    k = _pool_index(emu, handle) if getattr(emu, "token_pool", None) else None
    if k is None:
        return None
    bits = _free_bits(emu)
    if bits >> k & 1:
        emu.last_error = 6  # ERROR_INVALID_HANDLE
        return 0
    emu.put_u32(TOKENS_FREE, bits | 1 << k)
    return 1


@api("OpenProcessToken", 3)
def OpenProcessToken(emu, process, access, p_token):
    """A handle to the process's token: a free pool handle while there is one, else a new handle."""
    bits = _free_bits(emu) if getattr(emu, "token_pool", None) else 0
    if bits:
        k = (bits & -bits).bit_length() - 1
        emu.put_u32(TOKENS_FREE, bits & ~(1 << k))
        emu.put_ptr(p_token, _pool(emu) + 4 * k)
    else:
        emu.put_ptr(p_token, _new_handle(emu, Token(access)))
    return 1


@api("OpenThreadToken", 4)
def OpenThreadToken(emu, thread, access, open_as_self, p_token):
    """No thread impersonates anyone, so a thread has no token of its own."""
    emu.put_ptr(p_token, 0)
    emu.last_error = ERROR_NO_TOKEN
    return 0


@api("DuplicateTokenEx", 6)
def DuplicateTokenEx(emu, token, access, attributes, level, kind, p_token):
    """A new handle to a copy of the token: a primary token (kind 1) or an impersonation token (kind 2). `access` 0
    asks for the same rights as the token's handle has. Windows 2000 and later."""
    original = emu.handles.get(token)
    if not isinstance(original, Token):
        emu.last_error = 6  # ERROR_INVALID_HANDLE
        return 0
    emu.put_ptr(p_token, _new_handle(emu, Token(access or original.access, kind == 2)))
    return 1


def _routines(emu) -> dict:
    """x86 routines that answer as OpenThreadToken, OpenProcessToken, GetTokenInformation (TokenUser) and
    CloseHandle (a pool token handle) do, for winapi's leaf-routine set; anything else goes on to the handler."""
    from .winapi import JE, JNE, _leaf

    base, free = _pool(emu), TOKENS_FREE
    user = sid_bytes(*USER_SID)
    size = 8 + len(user)

    def open_thread(a):
        a("8b4c2410")("85c9").jump(JE, "python")  # mov ecx, [esp+16]: p_token
        a("c701", 0)  # mov dword [ecx], 0
        a("64c70534000000", ERROR_NO_TOKEN)  # mov dword fs:[0x34]: the last error
        a("31c0").jump("e9", "return")  # xor eax, eax

    def open_process(a):
        a("8b4c240c")("85c9").jump(JE, "python")  # mov ecx, [esp+12]: p_token
        a("a1", free)("0fbcd0").jump(JE, "python")  # mov eax, [free]; bsf edx, eax: none free
        a("0fb315", free)  # btr [free], edx: taken
        a("8d0495", base)("8901")  # lea eax, [base + edx*4]; mov [ecx], eax
        a("b8", 1).jump("e9", "return")

    def pool_index(a, arg):  # eax = the pool index of the handle at [esp+arg], else on to Python
        a("8b4424" + f"{arg:02x}")("2d", base)  # mov eax, [esp+arg]; sub eax, base
        a("3d", 4 * TOKEN_POOL).jump("0f83", "python")  # cmp; jae
        a("a803").jump(JNE, "python")("c1e802")  # test al, 3; jne; shr eax, 2

    def close(a):
        pool_index(a, 4)
        a("0fab05", free).jump("0f82", "closed")  # bts [free], eax; jc: it wasn't open
        a("b8", 1).jump("e9", "return")
        a.label("closed")("64c70534000000", 6)("31c0").jump("e9", "return")  # ERROR_INVALID_HANDLE; 0

    def token_user(a):
        a("837c240801").jump(JNE, "python")  # cmp dword [esp+8], TokenUser
        pool_index(a, 4)
        a("0fa305", free).jump("0f82", "python")  # bt [free], eax; jc: not open
        a("8b4c2414")("85c9").jump(JE, "needed")  # mov ecx, [esp+20]: p_needed
        a("c701", size)  # mov dword [ecx], size
        a.label("needed")("8b4c240c")("85c9").jump(JE, "small")  # mov ecx, [esp+12]: the buffer
        a("817c2410", size).jump("0f82", "small")  # cmp dword [esp+16], size; jb
        a("8d4108")("8901")("c74104", 0)  # lea eax, [ecx+8]; mov [ecx], eax: the SID's address; Attributes 0
        for k in range(0, len(user), 4):
            a("c741" + f"{8 + k:02x}", struct.unpack_from("<I", user, k)[0])  # mov dword [ecx+8+k], ...
        a("b8", 1).jump("e9", "return")
        a.label("small")("64c70534000000", ERROR_INSUFFICIENT_BUFFER)("31c0").jump("e9", "return")

    def sid_length(a):
        a("8b4c2404")("85c9").jump(JE, "python")  # mov ecx, [esp+4]: the SID
        a("0fb64101")("8d048508000000").jump("e9", "return")  # movzx eax, byte [ecx+1]; lea eax, [eax*4+8]

    return {"OpenThreadToken": _leaf(16, open_thread), "OpenProcessToken": _leaf(12, open_process),
            "GetTokenInformation": _leaf(20, token_user), "CloseHandle": _leaf(4, close),
            "GetLengthSid": _leaf(4, sid_length)}


def _token_info(emu, cls: int, at: int):
    """The bytes of a token's information class, laid out to be written at `at` (pointers inside point into it)."""
    user = sid_bytes(*USER_SID)
    if cls in (TOKEN_USER, TOKEN_OWNER):
        layout = emu.arch.layout("PI" if cls == TOKEN_USER else "P")
        return layout.pack(at + layout.size, *([0] if cls == TOKEN_USER else [])) + user
    if cls == TOKEN_PRIMARY_GROUP:
        return emu.arch.pack(at + emu.pointer_size) + user
    if cls == TOKEN_GROUPS:
        groups = TOKEN_GROUP_LIST
        entry = emu.arch.layout("PI")
        head = emu.pointer_size + entry.size * len(groups)
        sids, entries = b"", b""
        for sid, attributes in groups:
            entries += entry.pack(at + head + len(sids), attributes)
            sids += sid_bytes(*sid)
        return emu.arch.pack(len(groups)) + entries + sids
    if cls == TOKEN_DEFAULT_DACL:
        return emu.arch.pack(0)  # no default DACL
    if cls == TOKEN_STATISTICS:
        # TokenId and AuthenticationId (LUIDs), ExpirationTime, type (primary), impersonation level, sizes, counts
        return struct.pack("<IIIIqIIIIII", 0x1000, 0, 0x3E7 + 0x1000, 0, 0x7FFFFFFFFFFFFFFF, 1, 0, 500, 500, 2, 0) + \
            struct.pack("<II", 0x2000, 0)
    return None


@api("GetTokenInformation", 5)
def GetTokenInformation(emu, token, cls, buf, size, p_needed):
    data = _token_info(emu, cls, buf)
    if data is None:
        emu.last_error = ERROR_INVALID_PARAMETER
        return 0
    if p_needed:
        emu.put_u32(p_needed, len(data))
    if size < len(data) or not buf:
        emu.last_error = ERROR_INSUFFICIENT_BUFFER
        return 0
    emu.write(buf, data)
    return 1


# ----- SIDs ----------------------------------------------------------------------------------------------------


@api("GetLengthSid", 1)
def GetLengthSid(emu, p):
    return _sid_length(emu, p)


@api("CheckTokenMembership", 3)
def CheckTokenMembership(emu, token, p_sid, p_member):
    """Whether the SID is the user's or one of the enabled groups' in the token's group list (TOKEN_GROUP_LIST).
    Every token is the process's, so `token` (NULL for the thread's) isn't looked at. Windows 2000 and later."""
    sid = read_sid(emu, p_sid)
    if sid is None:
        emu.last_error = 87  # ERROR_INVALID_PARAMETER
        return 0
    member = sid == USER_SID or any(group == sid for group, _ in TOKEN_GROUP_LIST)
    emu.put_u32(p_member, int(member))
    return 1


@api("IsValidSid", 1)
def IsValidSid(emu, p):
    return int(read_sid(emu, p) is not None)


@api("EqualSid", 2)
def EqualSid(emu, a, b):
    return int(read_sid(emu, a) == read_sid(emu, b) and read_sid(emu, a) is not None)


@api("CopySid", 3)
def CopySid(emu, size, dest, src):
    n = _sid_length(emu, src)
    if size < n:
        emu.last_error = ERROR_INSUFFICIENT_BUFFER
        return 0
    emu.write(dest, emu.read(src, n))
    return 1


def _sid_string(emu, p: int):
    """A SID as text, S-1-<authority>-<subauthority>..., as ConvertSidToStringSid writes it: the authority in
    decimal, or in hexadecimal (0x and 12 digits) when it is 2**32 or more."""
    sid = read_sid(emu, p)
    if sid is None:
        return None
    authority, subauthorities = sid
    text = f"S-1-{authority}" if authority < 1 << 32 else f"S-1-0x{authority:012X}"
    return text + "".join(f"-{value}" for value in subauthorities)


def _convert_sid_to_string(wide: bool):
    def fn(emu, p_sid, p_out):
        """The text in a LocalAlloc block, which the caller frees with LocalFree."""
        text = _sid_string(emu, p_sid)
        if text is None:
            emu.last_error = 1337  # ERROR_INVALID_SID
            return 0
        data = text.encode("utf-16-le") + b"\0\0" if wide else text.encode("ascii") + b"\0"
        block = HANDLERS["LocalAlloc"][0](emu, 0, len(data))
        emu.write(block, data)
        emu.put_ptr(p_out, block)
        return 1
    return fn


HANDLERS["ConvertSidToStringSidA"] = (_convert_sid_to_string(False), 2)
HANDLERS["ConvertSidToStringSidW"] = (_convert_sid_to_string(True), 2)


@api("GetSidLengthRequired", 1)
def GetSidLengthRequired(emu, count):
    return 8 + 4 * (count & 0xFF)


@api("AllocateAndInitializeSid", 11)
def AllocateAndInitializeSid(emu, p_authority, count, s0, s1, s2, s3, s4, s5, s6, s7, p_sid):
    authority = int.from_bytes(emu.read(p_authority, 6), "big")
    emu.put_ptr(p_sid, emu.alloc_bytes(sid_bytes(authority, (s0, s1, s2, s3, s4, s5, s6, s7)[:count & 0xFF])))
    return 1


@api("FreeSid", 1)
def FreeSid(emu, p):
    return 0  # returns NULL on success


@api("InitializeSid", 3)
def InitializeSid(emu, p, p_authority, count):
    emu.write(p, struct.pack("<BB", 1, count & 0xFF) + emu.read(p_authority, 6) + bytes(4 * (count & 0xFF)))
    return 1


# WELL_KNOWN_SID_TYPE's values (winnt.h) from WinNullSid (0) to WinBuiltinNetworkConfigurationOperatorsSid (37):
# each SID's identifier authority and subauthorities. The types after these are relative to a domain's SID, which
# CreateWellKnownSid then needs; this machine is in no domain.
WELL_KNOWN_SIDS = [(0, (0,)), (1, (0,)), (2, (0,)), (3, (0,)), (3, (1,)), (3, (2,)), (3, (3,)), (5, ()),
                   (5, (1,)), (5, (2,)), (5, (3,)), (5, (4,)), (5, (6,)), (5, (7,)), (5, (8,)), (5, (9,)),
                   (5, (10,)), (5, (11,)), (5, (12,)), (5, (13,)), (5, (14,)), (5, (5,)), (5, (18,)), (5, (19,)),
                   (5, (20,)), (5, (32,))] + [(5, (32, rid)) for rid in range(544, 553)] \
                  + [(5, (32, 554)), (5, (32, 555)), (5, (32, 556))]
ERROR_INVALID_PARAMETER = 87


@api("CreateWellKnownSid", 4)
def CreateWellKnownSid(emu, kind, p_domain, p_sid, p_size):
    """One of the SIDs WELL_KNOWN_SIDS lists, written to p_sid when *p_size holds it; *p_size becomes its size.
    Windows XP and later."""
    if kind >= len(WELL_KNOWN_SIDS):
        emu.last_error = ERROR_INVALID_PARAMETER
        return 0
    data = sid_bytes(*WELL_KNOWN_SIDS[kind])
    size = emu.u32(p_size)
    emu.put_u32(p_size, len(data))
    if not p_sid or size < len(data):
        emu.last_error = ERROR_INSUFFICIENT_BUFFER
        return 0
    emu.write(p_sid, data)
    return 1


# ----- the event log ---------------------------------------------------------------------------------------------
# The machine's Application log: each ReportEvent is recorded as ("ReportEvent", source, type, category, event ID,
# strings) and kept in emu.state["event_log"], so a run can show what a program logged.


def _event_text(emu, p: int, wide: bool):
    from .kernel import _a, _w

    return (_w if wide else _a)(emu, p)


def _register_event_source(wide: bool):
    def handler(emu, p_server, p_source):
        """A handle for the source, which ReportEvent names in what it records."""
        source = _event_text(emu, p_source, wide) or ""
        sources = emu.state.setdefault("event_sources", [])
        sources.append(source)
        return 0x7B000 + len(sources)
    return handler


def _report_event(wide: bool):
    def handler(emu, handle, kind, category, event_id, p_user, count, data_size, p_strings, p_data):
        sources = emu.state.get("event_sources", [])
        index = handle - 0x7B001
        source = sources[index] if 0 <= index < len(sources) else None
        strings = []
        for i in range(count & 0xFFFF):
            p = emu.u32(p_strings + 4 * i)
            strings.append(_event_text(emu, p, wide))
        entry = ("ReportEvent", source, kind & 0xFFFF, category & 0xFFFF, event_id, tuple(strings))
        emu.state.setdefault("event_log", []).append(entry)
        emu.events.append(entry)
        return 1
    return handler


HANDLERS["RegisterEventSourceA"] = (_register_event_source(False), 2)
HANDLERS["RegisterEventSourceW"] = (_register_event_source(True), 2)
HANDLERS["ReportEventA"] = (_report_event(False), 9)
HANDLERS["ReportEventW"] = (_report_event(True), 9)
HANDLERS["DeregisterEventSource"] = (lambda emu, handle: 1, 1)


# ----- the Service Control Manager ------------------------------------------------------------------------------
# The machine has no services that programs ask about: OpenSCManager gives a handle, and OpenService fails with
# ERROR_SERVICE_DOES_NOT_EXIST, recording ("OpenService", name).
SC_MANAGER_HANDLE = 0x7C000
ERROR_SERVICE_DOES_NOT_EXIST = 1060

HANDLERS["OpenSCManagerA"] = (lambda emu, p_machine, p_database, access: SC_MANAGER_HANDLE, 3)
HANDLERS["OpenSCManagerW"] = (lambda emu, p_machine, p_database, access: SC_MANAGER_HANDLE, 3)


def _open_service(wide: bool):
    def handler(emu, manager, p_name, access):
        emu.events.append(("OpenService", _event_text(emu, p_name, wide)))
        emu.last_error = ERROR_SERVICE_DOES_NOT_EXIST
        return 0
    return handler


HANDLERS["OpenServiceA"] = (_open_service(False), 3)
HANDLERS["OpenServiceW"] = (_open_service(True), 3)
HANDLERS["CloseServiceHandle"] = (lambda emu, handle: 1, 1)


@api("GetSidSubAuthority", 2)
def GetSidSubAuthority(emu, p, index):
    return p + 8 + 4 * index


@api("GetSidSubAuthorityCount", 1)
def GetSidSubAuthorityCount(emu, p):
    return p + 1


@api("GetSidIdentifierAuthority", 1)
def GetSidIdentifierAuthority(emu, p):
    return p + 2


def _put_name(emu, text: str, buf: int, p_size: int) -> bool:
    """Write text (NUL-terminated) if *p_size holds it; *p_size becomes the size needed (with the NUL) when it
    doesn't, or the length written (without it) when it does."""
    need = len(text) + 1
    if emu.u32(p_size) < need or not buf:
        emu.put_u32(p_size, need)
        return False
    emu.write(buf, text.encode("cp1252") + b"\0")
    emu.put_u32(p_size, len(text))
    return True


@api("LookupAccountSidA", 7)
def LookupAccountSidA(emu, system, p_sid, name, p_name_size, domain, p_domain_size, p_use):
    known = SIDS.get(read_sid(emu, p_sid))
    if known is None:
        emu.last_error = ERROR_NONE_MAPPED
        return 0
    account, dom, use = known
    fits = _put_name(emu, account, name, p_name_size)
    fits = _put_name(emu, dom, domain, p_domain_size) and fits
    if not fits:
        emu.last_error = ERROR_INSUFFICIENT_BUFFER
        return 0
    if p_use:
        emu.put_u32(p_use, use)
    return 1


def _get_user_name(wide: bool):
    def handler(emu, buf, p_size):
        need = len(USER_NAME) + 1  # in characters, and GetUserName counts the NUL
        if emu.u32(p_size) < need:
            emu.put_u32(p_size, need)
            emu.last_error = ERROR_INSUFFICIENT_BUFFER
            return 0
        emu.write(buf, (USER_NAME + "\0").encode("utf-16-le" if wide else "cp1252"))
        emu.put_u32(p_size, need)
        return 1
    return handler


GetUserNameA = _get_user_name(False)
HANDLERS["GetUserNameA"] = (GetUserNameA, 2)
HANDLERS["GetUserNameW"] = (_get_user_name(True), 2)


# ----- security descriptors and ACLs ---------------------------------------------------------------------------
# A security descriptor in absolute form: revision 1, Sbz1, Control, then pointers to the owner, group, SACL and
# DACL. SE_DACL_PRESENT 0x4, SE_DACL_DEFAULTED 0x8.

SECURITY_DESCRIPTOR_REVISION, SE_DACL_PRESENT, SE_DACL_DEFAULTED = 1, 0x4, 0x8


def _absolute_field(emu, p, field: int) -> int:
    """Where an absolute descriptor keeps the pointer to its owner (0), group (1), SACL (2) or DACL (3)."""
    return p + (8 if emu.pointer_size == 8 else 4) + emu.pointer_size * field


@api("InitializeSecurityDescriptor", 2)
def InitializeSecurityDescriptor(emu, p, revision):
    if revision != SECURITY_DESCRIPTOR_REVISION:
        emu.last_error = 1305  # ERROR_UNKNOWN_REVISION
        return 0
    emu.put("BBH4P", p, 1, 0, 0, 0, 0, 0, 0)
    return 1


@api("SetSecurityDescriptorDacl", 4)
def SetSecurityDescriptorDacl(emu, p, present, acl, defaulted):
    control = struct.unpack_from("<H", emu.read(p + 2, 2))[0] & ~(SE_DACL_PRESENT | SE_DACL_DEFAULTED)
    control |= (SE_DACL_PRESENT if present else 0) | (SE_DACL_DEFAULTED if defaulted and present else 0)
    emu.write(p + 2, struct.pack("<H", control))
    emu.put_ptr(_absolute_field(emu, p, 3), acl if present else 0)
    return 1


@api("SetSecurityDescriptorOwner", 3)
def SetSecurityDescriptorOwner(emu, p, sid, defaulted):
    emu.put_ptr(_absolute_field(emu, p, 0), sid)
    return 1


@api("SetSecurityDescriptorGroup", 3)
def SetSecurityDescriptorGroup(emu, p, sid, defaulted):
    emu.put_ptr(_absolute_field(emu, p, 1), sid)
    return 1


SE_OWNER_DEFAULTED, SE_GROUP_DEFAULTED, SE_SELF_RELATIVE = 0x0001, 0x0002, 0x8000


def _descriptor_field(emu, p, field: int) -> int:
    """The owner (0), group (1), SACL (2) or DACL (3) of a descriptor: an absolute one has its address, a self-relative
    one a 32-bit offset from the descriptor."""
    if struct.unpack("<H", emu.read(p + 2, 2))[0] & SE_SELF_RELATIVE:
        offset = emu.u32(p + 4 + 4 * field)
        return p + offset if offset else 0
    return emu.ptr(_absolute_field(emu, p, field))


@api("GetSecurityDescriptorDacl", 4)
def GetSecurityDescriptorDacl(emu, p, p_present, p_acl, p_defaulted):
    control = struct.unpack("<H", emu.read(p + 2, 2))[0]
    emu.put_u32(p_present, int(bool(control & SE_DACL_PRESENT)))
    if control & SE_DACL_PRESENT:
        emu.put_ptr(p_acl, _descriptor_field(emu, p, 3))
        emu.put_u32(p_defaulted, int(bool(control & SE_DACL_DEFAULTED)))
    return 1


@api("GetSecurityDescriptorOwner", 3)
def GetSecurityDescriptorOwner(emu, p, p_sid, p_defaulted):
    emu.put_ptr(p_sid, _descriptor_field(emu, p, 0))
    emu.put_u32(p_defaulted, int(bool(struct.unpack("<H", emu.read(p + 2, 2))[0] & SE_OWNER_DEFAULTED)))
    return 1


@api("GetSecurityDescriptorGroup", 3)
def GetSecurityDescriptorGroup(emu, p, p_sid, p_defaulted):
    emu.put_ptr(p_sid, _descriptor_field(emu, p, 1))
    emu.put_u32(p_defaulted, int(bool(struct.unpack("<H", emu.read(p + 2, 2))[0] & SE_GROUP_DEFAULTED)))
    return 1


@api("IsValidSecurityDescriptor", 1)
def IsValidSecurityDescriptor(emu, p):
    return int(emu.read(p, 1)[0] == SECURITY_DESCRIPTOR_REVISION)


# An ACL: revision 2, Sbz1, AclSize, AceCount, Sbz2, then the ACEs: type, flags, size, mask, SID.
ACL_REVISION = 2


@api("InitializeAcl", 3)
def InitializeAcl(emu, p, size, revision):
    emu.write(p, struct.pack("<BBHHH", revision, 0, size, 0, 0))
    return 1


def _acl_end(emu, p: int) -> int:
    """The offset after the ACL's last ACE."""
    count = struct.unpack("<H", emu.read(p + 4, 2))[0]
    offset = 8
    for _ in range(count):
        offset += struct.unpack("<H", emu.read(p + offset + 2, 2))[0]
    return offset


def _add_ace(emu, p, ace_type, flags, mask, sid) -> int:
    size = struct.unpack("<H", emu.read(p + 2, 2))[0]
    end = _acl_end(emu, p)
    sid_data = emu.read(sid, _sid_length(emu, sid))
    ace = struct.pack("<BBHI", ace_type, flags, 8 + len(sid_data), mask) + sid_data
    if end + len(ace) > size:
        emu.last_error = 1344  # ERROR_ALLOTTED_SPACE_EXCEEDED
        return 0
    emu.write(p + end, ace)
    count = struct.unpack("<H", emu.read(p + 4, 2))[0]
    emu.write(p + 4, struct.pack("<H", count + 1))
    return 1


@api("AddAccessAllowedAce", 4)
def AddAccessAllowedAce(emu, p, revision, mask, sid):
    return _add_ace(emu, p, 0, 0, mask, sid)


@api("AddAccessDeniedAce", 4)
def AddAccessDeniedAce(emu, p, revision, mask, sid):
    return _add_ace(emu, p, 1, 0, mask, sid)


@api("AddAccessAllowedAceEx", 5)
def AddAccessAllowedAceEx(emu, p, revision, flags, mask, sid):
    """AddAccessAllowedAce with the ACE's inheritance flags. Windows 2000 and later."""
    return _add_ace(emu, p, 0, flags, mask, sid)


@api("AddAccessDeniedAceEx", 5)
def AddAccessDeniedAceEx(emu, p, revision, flags, mask, sid):
    return _add_ace(emu, p, 1, flags, mask, sid)


# ----- security descriptors as text (SDDL) ------------------------------------------------------------------------
# The two letters that stand for a well-known SID ([MS-DTYP] 2.5.1.1), and those for access rights and ACE flags.
_SDDL_SIDS = {
    "AN": "S-1-5-7", "AO": "S-1-5-32-548", "AU": "S-1-5-11", "BA": "S-1-5-32-544", "BG": "S-1-5-32-546",
    "BO": "S-1-5-32-551", "BU": "S-1-5-32-545", "CG": "S-1-3-1", "CO": "S-1-3-0", "IU": "S-1-5-4", "LS": "S-1-5-19",
    "NS": "S-1-5-20", "NU": "S-1-5-2", "OW": "S-1-3-4", "PO": "S-1-5-32-550", "PS": "S-1-5-10", "PU": "S-1-5-32-547",
    "RC": "S-1-5-12", "SO": "S-1-5-32-549", "SU": "S-1-5-6", "SY": "S-1-5-18", "WD": "S-1-1-0",
}
_SDDL_RIGHTS = {
    "GA": 0x10000000, "GX": 0x20000000, "GW": 0x40000000, "GR": 0x80000000, "RC": 0x20000, "SD": 0x10000,
    "WD": 0x40000, "WO": 0x80000, "CC": 0x1, "DC": 0x2, "LC": 0x4, "SW": 0x8, "RP": 0x10, "WP": 0x20, "DT": 0x40,
    "LO": 0x80, "CR": 0x100, "FA": 0x1F01FF, "FR": 0x120089, "FW": 0x120116, "FX": 0x1200A0, "KA": 0xF003F,
    "KR": 0x20019, "KW": 0x20006, "KX": 0x20019,
}
_SDDL_ACE_FLAGS = {"OI": 0x1, "CI": 0x2, "NP": 0x4, "IO": 0x8, "ID": 0x10, "SA": 0x40, "FA": 0x80}
_SDDL_ACE_TYPES = {"A": 0, "D": 1, "AU": 2}
# A list's own flags, for the DACL: protected, auto-inherit requested and auto-inherited. The SACL's are twice each.
_SDDL_LIST_FLAGS = {"P": 0x1000, "AR": 0x100, "AI": 0x400}
ERROR_INVALID_SECURITY_DESCR = 1338


def _sddl_sid(text: str) -> bytes:
    parts = _SDDL_SIDS.get(text, text).split("-")
    if len(parts) < 4 or parts[0] != "S":
        raise ValueError(text)
    subs = [int(x) for x in parts[3:]]
    return struct.pack("<BB", int(parts[1]), len(subs)) + int(parts[2]).to_bytes(6, "big") + struct.pack(
        f"<{len(subs)}I", *subs)


def _sddl_letters(text: str, table: dict) -> int:
    value, at = 0, 0
    while at < len(text):
        name = next(n for n in (text[at:at + 2], text[at:at + 1]) if n in table)
        value |= table[name]
        at += len(name)
    return value


def _sddl_list(text: str) -> tuple:
    """An ACL written as its flags and its ACEs, "(type;flags;rights;object;inherited object;SID)" each: its bytes, and
    the flags for the descriptor's control field."""
    flags = text.split("(")[0]
    aces = b""
    entries = re.findall(r"\(([^()]*)\)", text)
    for entry in entries:
        kind, ace_flags, rights, guid, inherited, sid = entry.split(";")
        if guid or inherited:
            raise ValueError(entry)
        mask = int(rights, 0) if rights[:1].isdigit() else _sddl_letters(rights, _SDDL_RIGHTS)
        data = struct.pack("<I", mask) + _sddl_sid(sid)
        aces += struct.pack("<BBH", _SDDL_ACE_TYPES[kind], _sddl_letters(ace_flags, _SDDL_ACE_FLAGS), 4 + len(data)) + data
    return (struct.pack("<BBHHH", ACL_REVISION, 0, 8 + len(aces), len(entries), 0) + aces,
            _sddl_letters(flags, _SDDL_LIST_FLAGS))


def security_descriptor(text: str) -> bytes:
    """The self-relative descriptor that an SDDL string describes: "O:owner G:group D:flags(ace)... S:flags(ace)...",
    each part optional. Raises ValueError for text that isn't one, and for object ACEs, which aren't modelled."""
    if text and not re.match(r"\s*[OGDS]:", text):
        raise ValueError(text)
    parts = dict(re.findall(r"([OGDS]):((?:(?![OGDS]:).)*)", text, re.S))
    control, offsets, data = SE_SELF_RELATIVE, [0, 0, 0, 0], b""
    try:
        for field, letter in ((3, "D"), (2, "S"), (0, "O"), (1, "G")):
            if letter not in parts:
                continue
            value = "".join(parts[letter].split())
            if letter in "DS":
                item, flags = _sddl_list(value)
                control |= (SE_DACL_PRESENT | flags) if letter == "D" else (0x10 | flags << 1)
            else:
                item = _sddl_sid(value)
            offsets[field] = 20 + len(data)
            data += item
    except (StopIteration, KeyError) as error:
        raise ValueError(text) from error
    return struct.pack("<BBH4I", SECURITY_DESCRIPTOR_REVISION, 0, control, *offsets) + data


@api("ConvertStringSecurityDescriptorToSecurityDescriptorW", 4)
def ConvertStringSecurityDescriptorToSecurityDescriptorW(emu, p_text, revision, p_descriptor, p_size):
    """The descriptor in memory that the caller frees with LocalFree. Windows 2000 and later."""
    from .winapi import lstrlenW

    text = emu.read(p_text, 2 * lstrlenW(emu, p_text)).decode("utf-16-le")
    emu.events.append(("ConvertStringSecurityDescriptor", text))
    if revision != 1:
        emu.last_error = 1305  # ERROR_UNKNOWN_REVISION
        return 0
    try:
        data = security_descriptor(text)
    except ValueError:
        emu.last_error = ERROR_INVALID_SECURITY_DESCR
        return 0
    memory = HANDLERS["LocalAlloc"][0](emu, 0, len(data))
    emu.write(memory, data)
    emu.put_ptr(p_descriptor, memory)
    if p_size:
        emu.put_u32(p_size, len(data))
    return 1


MAXDWORD = 0xFFFFFFFF


@api("AddAce", 5)
def AddAce(emu, p, revision, start, p_aces, length):
    """Puts a list of ACEs, `length` bytes of them, into the ACL before its ACE number `start`, or after its last
    when `start` is MAXDWORD or past the last."""
    size, count = struct.unpack("<HH", emu.read(p + 2, 4))
    end = _acl_end(emu, p)
    if end + length > size:
        emu.last_error = 1344  # ERROR_ALLOTTED_SPACE_EXCEEDED
        return 0
    aces = emu.read(p_aces, length)
    added, offset = 0, 0
    while offset < length:
        offset += struct.unpack("<H", aces[offset + 2:offset + 4])[0]
        added += 1
    at = 8
    for _ in range(min(start, count) if start != MAXDWORD else count):
        at += struct.unpack("<H", emu.read(p + at + 2, 2))[0]
    after = emu.read(p + at, end - at)
    emu.write(p + at, aces + after)
    emu.write(p + 4, struct.pack("<H", count + added))
    return 1


@api("SetSecurityInfo", 7)
def SetSecurityInfo(emu, handle, object_type, information, owner, group, dacl, sacl):
    """The machine has one user, who may do anything, so an object's security isn't kept: setting it succeeds and
    changes nothing. Returns a Windows error code (ERROR_SUCCESS)."""
    emu.events.append(("SetSecurityInfo", handle, object_type, information))
    return 0


SE_FILE_OBJECT = 1


@api("GetNamedSecurityInfoW", 8)
def GetNamedSecurityInfoW(emu, name, object_type, information, p_owner, p_group, p_dacl, p_sacl, p_descriptor):
    """A file's or folder's security. The machine's drives are FAT, which keeps none, so Windows gives every file the
    same descriptor: Everyone owns it, and it has no DACL, which allows everyone everything. The caller frees the
    descriptor with LocalFree. Returns a Windows error code."""
    from . import filesystem

    if object_type != SE_FILE_OBJECT:
        from .emu import EmuError

        raise EmuError("unsupported", f"GetNamedSecurityInfoW of object type {object_type}", 0)
    path = filesystem.full_path(emu, filesystem._text(emu, name, True))
    if path not in emu.files and not filesystem.is_dir(emu, path):
        return 2  # ERROR_FILE_NOT_FOUND
    everyone = sid_bytes(1, (0,))
    data = struct.pack("<BBH4I", SECURITY_DESCRIPTOR_REVISION, 0, SE_SELF_RELATIVE | SE_DACL_PRESENT,
                       20, 20 + len(everyone), 0, 0) + everyone * 2
    memory = HANDLERS["LocalAlloc"][0](emu, 0, len(data))
    emu.write(memory, data)
    for pointer, address in ((p_owner, memory + 20), (p_group, memory + 20 + len(everyone)), (p_dacl, 0), (p_sacl, 0),
                             (p_descriptor, memory)):
        if pointer:
            emu.put_ptr(pointer, address)
    return 0


MAXIMUM_ALLOWED, GENERIC = 0x02000000, (0x80000000, 0x40000000, 0x20000000, 0x10000000)  # read, write, execute, all
READ_CONTROL, WRITE_DAC = 0x00020000, 0x00040000


def _mapped(emu, mask: int, p_mapping: int) -> int:
    """An access mask with its generic rights replaced by what the object's GENERIC_MAPPING says they are."""
    for k, right in enumerate(GENERIC):
        if mask & right:
            mask = mask & ~right | emu.u32(p_mapping + 4 * k)
    return mask


@api("AccessCheck", 8)
def AccessCheck(emu, p, token, desired, p_mapping, p_privileges, p_size, p_granted, p_status):
    """Whether the descriptor lets the token's user have the access asked for. The descriptor's owner may always read
    it and change its DACL. No DACL allows everything; in a DACL the entries count in order, until one denies a right
    that is still missing or none is missing."""
    owner, group = _descriptor_field(emu, p, 0), _descriptor_field(emu, p, 1)
    if not owner or not group:
        emu.last_error = ERROR_INVALID_SECURITY_DESCR
        return 0
    if not isinstance(emu.handles.get(token), Token):
        emu.last_error = 6  # ERROR_INVALID_HANDLE
        return 0
    if not emu.handles[token].impersonation:
        emu.last_error = 1309  # ERROR_NO_IMPERSONATION_TOKEN
        return 0
    if emu.u32(p_size) < 20:  # a PRIVILEGE_SET with one privilege
        emu.put_u32(p_size, 20)
        emu.last_error = ERROR_INSUFFICIENT_BUFFER
        return 0
    emu.write(p_privileges, bytes(20))
    who = {USER_SID, *(sid for sid, _ in TOKEN_GROUP_LIST)}
    dacl = _descriptor_field(emu, p, 3) if struct.unpack("<H", emu.read(p + 2, 2))[0] & SE_DACL_PRESENT else 0
    every = emu.u32(p_mapping + 12)
    wanted = _mapped(emu, desired & ~MAXIMUM_ALLOWED, p_mapping)
    allowed = (READ_CONTROL | WRITE_DAC) if read_sid(emu, owner) in who else 0
    denied, at = 0, 8
    if not dacl:
        allowed = every | wanted
    for _ in range(struct.unpack("<H", emu.read(dacl + 4, 2))[0] if dacl else 0):
        kind, flags, size = struct.unpack("<BBH", emu.read(dacl + at, 4))
        if kind in (0, 1) and not flags & 8 and read_sid(emu, dacl + at + 8) in who:  # 8: INHERIT_ONLY_ACE
            mask = _mapped(emu, emu.u32(dacl + at + 4), p_mapping)
            if kind == 0:
                allowed |= mask & ~denied
            else:
                denied |= mask & ~allowed
        at += size
    granted = allowed if desired & MAXIMUM_ALLOWED else wanted
    status = not wanted & ~allowed and bool(granted)
    emu.put_u32(p_granted, granted if status else 0)
    emu.put_u32(p_status, int(status))
    if not status:
        emu.last_error = 5  # ERROR_ACCESS_DENIED
    return 1


@api("IsValidAcl", 1)
def IsValidAcl(emu, p):
    return int(emu.read(p, 1)[0] in (2, 4))


HANDLERS["ImpersonateSelf"] = (lambda emu, level: 1, 1)
HANDLERS["RevertToSelf"] = (lambda emu: 1, 0)


# ----- Credential Manager (Windows XP and later) ---------------------------------------------------------------
ERROR_NOT_FOUND = 1168


def _no_credentials(count: int, outputs: tuple):
    """CredRead and CredEnumerate: the user has no saved credentials."""

    def find(emu, *args):
        for i in outputs:
            emu.put_ptr(args[i], 0)
        emu.last_error = ERROR_NOT_FOUND
        return 0

    return find, count


for _letter in "AW":
    HANDLERS["CredRead" + _letter] = _no_credentials(4, (3,))
    HANDLERS["CredEnumerate" + _letter] = _no_credentials(4, (3,))
HANDLERS["CredFree"] = (lambda emu, p: 0, 1)


ERROR_NONE_MAPPED = 1332
_NAME_SAM_COMPATIBLE = 2
ERROR_MORE_DATA = 234


@api("GetUserNameExW", 3)
def GetUserNameExW(emu, name_format, p_name, p_size):
    """The user's name in a format. The machine isn't in a domain, so there is only DOMAIN\\user (NameSamCompatible).
    The size is in characters: the buffer's with room for the NUL, then the name's without it, or the size needed with
    it when the name doesn't fit."""
    emu.events.append(("GetUserNameExW", name_format))
    if name_format != _NAME_SAM_COMPATIBLE:
        emu.last_error = ERROR_NONE_MAPPED
        return 0
    name = DOMAIN_NAME + "\\" + USER_NAME
    if emu.u32(p_size) <= len(name):
        emu.put_u32(p_size, len(name) + 1)
        emu.last_error = ERROR_MORE_DATA
        return 0
    emu.write(p_name, (name + "\0").encode("utf-16-le"))
    emu.put_u32(p_size, len(name))
    return 1


FAKE_MODULES["SECUR32.DLL"] = {"GetUserNameExW": (GetUserNameExW, 3)}
