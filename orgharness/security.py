"""Windows NT's security calls (ADVAPI32): access tokens, SIDs, security descriptors and ACLs, for one interactive
user. Programs mostly use them to find who the user is and to make objects only that user can open; nothing here
checks access, as one user owns everything in the emulated machine."""

from __future__ import annotations

import struct

from . import winapi
from .winapi import HANDLERS, api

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

    def __init__(self, access: int):
        self.access = access


def _new_handle(emu, obj) -> int:
    handle = winapi.new_handle(emu)
    emu.handles[handle] = obj
    return handle


@api("OpenProcessToken", 3)
def OpenProcessToken(emu, process, access, p_token):
    emu.put_u32(p_token, _new_handle(emu, Token(access)))
    return 1


@api("OpenThreadToken", 4)
def OpenThreadToken(emu, thread, access, open_as_self, p_token):
    """No thread impersonates anyone, so a thread has no token of its own."""
    emu.put_u32(p_token, 0)
    emu.last_error = ERROR_NO_TOKEN
    return 0


def _token_info(emu, cls: int, at: int):
    """The bytes of a token's information class, laid out to be written at `at` (pointers inside point into it)."""
    user = sid_bytes(*USER_SID)
    if cls in (TOKEN_USER, TOKEN_OWNER):
        head = struct.pack("<II", at + 8, 0) if cls == TOKEN_USER else struct.pack("<I", at + 4)
        return head + user
    if cls == TOKEN_PRIMARY_GROUP:
        return struct.pack("<I", at + 4) + user
    if cls == TOKEN_GROUPS:
        groups = TOKEN_GROUP_LIST
        head = 4 + 8 * len(groups)
        sids, entries = b"", b""
        for sid, attributes in groups:
            entries += struct.pack("<II", at + head + len(sids), attributes)
            sids += sid_bytes(*sid)
        return struct.pack("<I", len(groups)) + entries + sids
    if cls == TOKEN_DEFAULT_DACL:
        return struct.pack("<I", 0)  # no default DACL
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


@api("GetSidLengthRequired", 1)
def GetSidLengthRequired(emu, count):
    return 8 + 4 * (count & 0xFF)


@api("AllocateAndInitializeSid", 11)
def AllocateAndInitializeSid(emu, p_authority, count, s0, s1, s2, s3, s4, s5, s6, s7, p_sid):
    authority = int.from_bytes(emu.read(p_authority, 6), "big")
    emu.put_u32(p_sid, emu.alloc_bytes(sid_bytes(authority, (s0, s1, s2, s3, s4, s5, s6, s7)[:count & 0xFF])))
    return 1


@api("FreeSid", 1)
def FreeSid(emu, p):
    return 0  # returns NULL on success


@api("InitializeSid", 3)
def InitializeSid(emu, p, p_authority, count):
    emu.write(p, struct.pack("<BB", 1, count & 0xFF) + emu.read(p_authority, 6) + bytes(4 * (count & 0xFF)))
    return 1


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


@api("GetUserNameA", 2)
def GetUserNameA(emu, buf, p_size):
    need = len(USER_NAME) + 1
    if emu.u32(p_size) < need:
        emu.put_u32(p_size, need)
        emu.last_error = ERROR_INSUFFICIENT_BUFFER
        return 0
    emu.write(buf, USER_NAME.encode() + b"\0")
    emu.put_u32(p_size, need)  # GetUserName counts the NUL
    return 1


# ----- security descriptors and ACLs ---------------------------------------------------------------------------
# A security descriptor in absolute form: revision 1, Sbz1, Control, then pointers to the owner, group, SACL and
# DACL. SE_DACL_PRESENT 0x4, SE_DACL_DEFAULTED 0x8.

SECURITY_DESCRIPTOR_REVISION, SE_DACL_PRESENT, SE_DACL_DEFAULTED = 1, 0x4, 0x8


@api("InitializeSecurityDescriptor", 2)
def InitializeSecurityDescriptor(emu, p, revision):
    if revision != SECURITY_DESCRIPTOR_REVISION:
        emu.last_error = 1305  # ERROR_UNKNOWN_REVISION
        return 0
    emu.write(p, struct.pack("<BBHIIII", 1, 0, 0, 0, 0, 0, 0))
    return 1


@api("SetSecurityDescriptorDacl", 4)
def SetSecurityDescriptorDacl(emu, p, present, acl, defaulted):
    control = struct.unpack_from("<H", emu.read(p + 2, 2))[0] & ~(SE_DACL_PRESENT | SE_DACL_DEFAULTED)
    control |= (SE_DACL_PRESENT if present else 0) | (SE_DACL_DEFAULTED if defaulted and present else 0)
    emu.write(p + 2, struct.pack("<H", control))
    emu.put_u32(p + 16, acl if present else 0)
    return 1


@api("SetSecurityDescriptorOwner", 3)
def SetSecurityDescriptorOwner(emu, p, sid, defaulted):
    emu.put_u32(p + 4, sid)
    return 1


@api("SetSecurityDescriptorGroup", 3)
def SetSecurityDescriptorGroup(emu, p, sid, defaulted):
    emu.put_u32(p + 8, sid)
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


@api("IsValidAcl", 1)
def IsValidAcl(emu, p):
    return int(emu.read(p, 1)[0] in (2, 4))


HANDLERS["ImpersonateSelf"] = (lambda emu, level: 1, 1)
HANDLERS["RevertToSelf"] = (lambda emu: 1, 0)
