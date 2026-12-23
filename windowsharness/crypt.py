"""CryptoAPI's hashing calls (ADVAPI32.DLL), as Microsoft's providers answer them: a provider context without a key
container (CRYPT_VERIFYCONTEXT) and hashes. The Base Cryptographic Provider (PROV_RSA_FULL) has MD5 and SHA-1. Windows NT
4.0 and later, and Windows 95 with Internet Explorer 3.02 or later, have it. The Enhanced RSA and AES provider
(PROV_RSA_AES) has the SHA-2 hashes too. Provider and hash handles are the provider's own numbers, not kernel handles,
so they have a table of their own."""

from __future__ import annotations

import hashlib

from .winapi import FAKE_MODULE_FIRST_IN, FAKE_MODULES, api

PROV_RSA_FULL, PROV_RSA_AES = 1, 24
CRYPT_VERIFYCONTEXT = 0xF0000000
CRYPT_SILENT = 0x40  # the provider may not show a window, and none here does
CALG_MD5 = 0x8003
CALG_SHA1 = 0x8004
CALG_SHA_256, CALG_SHA_384, CALG_SHA_512 = 0x800C, 0x800D, 0x800E
HP_ALGID, HP_HASHVAL, HP_HASHSIZE = 1, 2, 4
_BASE = {CALG_MD5: "md5", CALG_SHA1: "sha1"}
ALGORITHMS = {PROV_RSA_FULL: _BASE,
              PROV_RSA_AES: {**_BASE, CALG_SHA_256: "sha256", CALG_SHA_384: "sha384", CALG_SHA_512: "sha512"}}

ERROR_INVALID_HANDLE = 6
ERROR_INVALID_PARAMETER = 87
ERROR_MORE_DATA = 234
NTE_BAD_ALGID = 0x80090008
NTE_BAD_HASH_STATE = 0x8009000C
NTE_BAD_TYPE = 0x8009000A
NTE_BAD_FLAGS = 0x80090009
NTE_BAD_KEYSET = 0x80090016
NTE_PROV_TYPE_NOT_DEF = 0x80090017


def _table(emu) -> dict:
    """Open providers and hashes, by handle: ("provider", its type) or ["hash", provider, algorithm, hashlib object, value]."""
    return emu.state.setdefault("crypt_handles", {})


def _provider(emu, handle: int):
    """The type of an open provider, or None."""
    entry = _table(emu).get(handle)
    return entry[1] if isinstance(entry, tuple) else None


def _new(emu, entry) -> int:
    counter = emu.state.setdefault("crypt_counter", [0x00C0_0000])
    handle = counter[0]
    counter[0] += 8
    _table(emu)[handle] = entry
    return handle


def _fail(emu, error: int) -> int:
    emu.last_error = error
    return 0


def _acquire(emu, p_prov, container, provider, prov_type, flags):
    """Only a verify context: Windows answers NTE_BAD_KEYSET for a key container that doesn't exist, and there are
    none here."""
    if prov_type not in ALGORITHMS:
        return _fail(emu, NTE_PROV_TYPE_NOT_DEF)
    if flags & ~(CRYPT_VERIFYCONTEXT | CRYPT_SILENT):
        return _fail(emu, NTE_BAD_FLAGS)
    if not flags & CRYPT_VERIFYCONTEXT:
        return _fail(emu, NTE_BAD_KEYSET)
    emu.put_ptr(p_prov, _new(emu, ("provider", prov_type)))
    return 1


@api("CryptAcquireContextA", 5)
def CryptAcquireContextA(emu, p_prov, container, provider, prov_type, flags):
    return _acquire(emu, p_prov, container, provider, prov_type, flags)


@api("CryptAcquireContextW", 5)
def CryptAcquireContextW(emu, p_prov, container, provider, prov_type, flags):
    return _acquire(emu, p_prov, container, provider, prov_type, flags)


@api("CryptReleaseContext", 2)
def CryptReleaseContext(emu, prov, flags):
    if _provider(emu, prov) is None:
        return _fail(emu, ERROR_INVALID_HANDLE)
    if flags:
        return _fail(emu, NTE_BAD_FLAGS)
    del _table(emu)[prov]
    return 1


@api("CryptCreateHash", 5)
def CryptCreateHash(emu, prov, algorithm, key, flags, p_hash):
    if _provider(emu, prov) is None:
        return _fail(emu, ERROR_INVALID_HANDLE)
    names = ALGORITHMS[_provider(emu, prov)]
    if algorithm not in names:
        return _fail(emu, NTE_BAD_ALGID)
    if key or flags:
        return _fail(emu, NTE_BAD_FLAGS if flags else NTE_BAD_ALGID)
    emu.put_ptr(p_hash, _new(emu, ["hash", prov, algorithm, hashlib.new(names[algorithm]), None]))
    return 1


def _hash(emu, handle):
    entry = _table(emu).get(handle)
    return entry if isinstance(entry, list) and entry[0] == "hash" else None


@api("CryptHashData", 4)
def CryptHashData(emu, handle, data, size, flags):
    """Once the value has been read, the hash is finished and takes no more data."""
    entry = _hash(emu, handle)
    if entry is None:
        return _fail(emu, ERROR_INVALID_HANDLE)
    if entry[4] is not None:
        return _fail(emu, NTE_BAD_HASH_STATE)
    entry[3].update(bytes(emu.read(data, size)) if size else b"")
    return 1


@api("CryptGetHashParam", 5)
def CryptGetHashParam(emu, handle, param, out, p_size, flags):
    """HP_ALGID, HP_HASHSIZE, or HP_HASHVAL, which finishes the hash. With no buffer, or one too small (then
    ERROR_MORE_DATA), it gives only the size needed."""
    entry = _hash(emu, handle)
    if entry is None:
        return _fail(emu, ERROR_INVALID_HANDLE)
    if flags:
        return _fail(emu, NTE_BAD_FLAGS)
    if param == HP_ALGID:
        value = entry[2].to_bytes(4, "little")
    elif param == HP_HASHSIZE:
        value = entry[3].digest_size.to_bytes(4, "little")
    elif param == HP_HASHVAL:
        value = entry[4] if entry[4] is not None else entry[3].digest()
    else:
        return _fail(emu, NTE_BAD_TYPE)
    room = emu.u32(p_size)
    emu.put_u32(p_size, len(value))
    if not out:
        return 1
    if room < len(value):
        return _fail(emu, ERROR_MORE_DATA)
    emu.write(out, value)
    if param == HP_HASHVAL:
        entry[4] = value
    return 1


@api("CryptDestroyHash", 1)
def CryptDestroyHash(emu, handle):
    if _hash(emu, handle) is None:
        return _fail(emu, ERROR_INVALID_HANDLE)
    del _table(emu)[handle]
    return 1


@api("SystemFunction036", 2)
def SystemFunction036(emu, buf, count):
    """RtlGenRandom, which the C library's rand_s calls: bytes that look random and are the same in every run, as
    CoCreateGuid's GUIDs are. Windows XP and later."""
    _fill_random(emu, buf, count & 0xFFFFFFFF)
    return 1


def _fill_random(emu, buf: int, count: int) -> None:
    blocks = emu.state.get("random_blocks", 0)
    data = b"".join(hashlib.sha256(b"HARNESS%d" % n).digest() for n in range(blocks, blocks + (count + 31) // 32))
    emu.state["random_blocks"] = blocks + (count + 31) // 32
    emu.write(buf, data[:count])


# BCRYPT.DLL. Outlook 2021 and later load it when they first need random bytes.
BCRYPT_USE_SYSTEM_PREFERRED_RNG = 2
STATUS_INVALID_HANDLE, STATUS_INVALID_PARAMETER = 0xC0000008, 0xC000000D


def BCryptGenRandom(emu, algorithm, buf, count, flags):
    """Random bytes as SystemFunction036 makes them, from the system's generator. An algorithm handle comes from
    BCryptOpenAlgorithmProvider, which isn't here, so none is valid."""
    if algorithm or not flags & BCRYPT_USE_SYSTEM_PREFERRED_RNG:
        return STATUS_INVALID_HANDLE
    if not buf:
        return STATUS_INVALID_PARAMETER
    _fill_random(emu, buf, count & 0xFFFFFFFF)
    return 0


# CRYPT32.DLL. Outlook 2019 and later load it when they first need it.
CRYPT_STRING_HEX, CRYPT_STRING_HEXRAW = 4, 12
CRYPT_STRING_NOCRLF, CRYPT_STRING_NOCR = 0x40000000, 0x80000000


def _hex_text(data: bytes, form: int, line_end: str) -> str:
    """CRYPT_STRING_HEXRAW is the digits alone. CRYPT_STRING_HEX has a space between bytes and, where lines are allowed,
    16 bytes to a line with one space more in the middle."""
    if form == CRYPT_STRING_HEXRAW:
        return data.hex() + line_end
    if not line_end:
        return data.hex(" ")
    lines = [data[at:at + 16] for at in range(0, len(data), 16)]
    return "".join("  ".join(part.hex(" ") for part in (line[:8], line[8:]) if part) + line_end for line in lines)


def CryptBinaryToStringW(emu, data, size, flags, out, p_count):
    """The hexadecimal formats, written as Wine's binary_to_hexW and BinaryToHexRawW write them. *p_count is in
    characters: with no buffer the size needed with the NUL, and afterwards the length without it."""
    if not data or not p_count:
        return _fail(emu, ERROR_INVALID_PARAMETER)
    form = flags & 0x0FFFFFFF
    if form not in (CRYPT_STRING_HEX, CRYPT_STRING_HEXRAW):
        from .emu import EmuError

        raise EmuError("unsupported", f"CryptBinaryToString's format {form} isn't modelled", 0)
    line_end = "" if flags & CRYPT_STRING_NOCRLF else "\n" if flags & CRYPT_STRING_NOCR else "\r\n"
    text = _hex_text(bytes(emu.read(data, size)) if size else b"", form, line_end)
    if not out:
        emu.put_u32(p_count, len(text) + 1)
        return 1
    if emu.u32(p_count) <= len(text):
        return _fail(emu, ERROR_MORE_DATA)
    emu.write(out, (text + "\0").encode("utf-16-le"))
    emu.put_u32(p_count, len(text))
    return 1


FAKE_MODULES["CRYPT32.DLL"] = {"CryptBinaryToStringW": (CryptBinaryToStringW, 5)}
FAKE_MODULE_FIRST_IN["CRYPT32.DLL"] = (5, 1)  # the function is in Windows XP and later
FAKE_MODULES["BCRYPT.DLL"] = {"BCryptGenRandom": (BCryptGenRandom, 4)}
FAKE_MODULE_FIRST_IN["BCRYPT.DLL"] = (6, 0)
