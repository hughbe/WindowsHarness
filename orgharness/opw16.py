"""The rest of what Org Plus for Windows 3.0's `OPW.EXE` imports, for `win16`: the common dialogs, OLE 1.0's server
library, the registry, the keyboard's code pages, the floating-point emulator, and the two DLLs it expects that
aren't on its disc (IMGX, OPWFEN).

The DLLs that are on the disc, CTL3DV2 (3-D dialogs) and IMAGEMAN (pictures, with its BMP driver IMGBMP.DIL), run
as they are (`Win16.load_module`). OPWFEN's calls look like a "field entry" table service ❓.
"""

from __future__ import annotations

import struct

from .kernel16 import copy_out, current_dir, full_path
from .win16 import Win16, api16, const16

# ----- the floating-point emulator ------------------------------------------------------
# OPW.EXE's x87 instructions run as they are; __fpMath is the run-time's entry for set-up and for the few things it
# does through the emulator (BX selects the function). 0 initialises, 1 resets the chip, 2 terminates.


@api16("WIN87EM", "__fpMath", None, ret="")
def fpMath(w, sp):
    bx = w.reg("bx")
    if bx not in (0, 1, 2):
        w.events.append(("__fpMath", bx))
    w.set_reg("ax", 0)
    return None


# ----- KEYBOARD: code pages -----------------------------------------------------------------


@api16("KEYBOARD", "AnsiToOem", "pp")
def AnsiToOem(w, src, dst):
    text = w.far_cstr(src).decode("cp1252", "replace").encode("cp437", "replace")
    w.write(w.lin(dst), text + b"\0")
    return 1


@api16("KEYBOARD", "OemToAnsi", "pp")
def OemToAnsi(w, src, dst):
    text = w.far_cstr(src).decode("cp437", "replace").encode("cp1252", "replace")
    w.write(w.lin(dst), text + b"\0")
    return 1


# ----- SHELL: the registration database -------------------------------------------------------


def _registry(w: Win16) -> dict:
    return w.state.setdefault("registry", {"keys": {1: ""}, "values": {}, "next": 0x100})


def _key_path(w: Win16, key: int, sub: int) -> str:
    reg = _registry(w)
    base = reg["keys"].get(key, "") if key != 1 else ""
    name = w.far_cstr(sub).decode("cp1252") if sub >> 16 else ""
    return (base + "\\" + name).strip("\\").upper() if name else base


@api16("SHELL", "RegOpenKey", "lpp", ret="l")
def RegOpenKey(w, key, sub, result):
    reg = _registry(w)
    path = _key_path(w, key, sub)
    if path and path not in reg["values"]:
        return 2  # ERROR_BADKEY... not found
    reg["next"] += 1
    reg["keys"][reg["next"]] = path
    w.write(w.lin(result), struct.pack("<I", reg["next"]))
    return 0


@api16("SHELL", "RegCreateKey", "lpp", ret="l")
def RegCreateKey(w, key, sub, result):
    reg = _registry(w)
    path = _key_path(w, key, sub)
    reg["values"].setdefault(path, b"")
    reg["next"] += 1
    reg["keys"][reg["next"]] = path
    w.write(w.lin(result), struct.pack("<I", reg["next"]))
    return 0


@api16("SHELL", "RegCloseKey", "l", ret="l")
def RegCloseKey(w, key):
    _registry(w)["keys"].pop(key, None)
    return 0


@api16("SHELL", "RegDeleteKey", "lp", ret="l")
def RegDeleteKey(w, key, sub):
    path = _key_path(w, key, sub)
    values = _registry(w)["values"]
    for name in [k for k in values if k == path or k.startswith(path + "\\")]:
        del values[name]
    return 0


@api16("SHELL", "RegSetValue", "lplpl", ret="l")
def RegSetValue(w, key, sub, kind, data, size):
    _registry(w)["values"][_key_path(w, key, sub)] = w.far_cstr(data)
    return 0


@api16("SHELL", "RegQueryValue", "lppp", ret="l")
def RegQueryValue(w, key, sub, buf, psize):
    value = _registry(w)["values"].get(_key_path(w, key, sub))
    if value is None:
        return 2
    size = w.u32(w.lin(psize))
    n = copy_out(w, buf, size, value) if buf >> 16 else len(value)
    w.write(w.lin(psize), struct.pack("<I", n + 1))
    return 0


# ----- OLESVR: OLE 1.0's server library ------------------------------------------------------
# No client ever connects: the program registers itself and its documents, and that's all.


@api16("OLESVR", "OleRegisterServer", "pplww", ret="l")
def OleRegisterServer(w, cls, server, lhserver, inst, use):
    w.write(w.lin(lhserver), struct.pack("<I", 0x5E5E0001))
    w.events.append(("OleRegisterServer", w.far_cstr(cls).decode("cp1252")))
    return 0  # OLE_OK


@api16("OLESVR", "OleRegisterServerDoc", "lppp", ret="l")
def OleRegisterServerDoc(w, server, name, doc, lhdoc):
    count = w.state["ole_docs"] = w.state.get("ole_docs", 0) + 1
    w.write(w.lin(lhdoc), struct.pack("<I", 0x5E5E0100 + count))
    return 0


for _name, _spec in (("OleRevokeServer", "l"), ("OleBlockServer", "l"), ("OleRevokeServerDoc", "l"),
                     ("OleRenameServerDoc", "lp"), ("OleRevertServerDoc", "l"), ("OleSavedServerDoc", "l"),
                     ("OLEREVOKEOBJECT", "p")):
    const16("OLESVR", _name, _spec, 0, ret="l")


@api16("OLESVR", "OleUnblockServer", "lp", ret="l")
def OleUnblockServer(w, server, prequests):
    w.write(w.lin(prequests), struct.pack("<H", 0))
    return 0


# ----- COMMDLG ----------------------------------------------------------------------------------
# The file dialogs answer from w.state["file_dialog"]: a path, or a function (kind, filter) -> path or None.


def _file_dialog(w: Win16, kind: str, p: int) -> int:
    """OPENFILENAME (Windows 3.1): lStructSize, hwndOwner, hInstance, lpstrFilter, lpstrCustomFilter,
    nMaxCustFilter, nFilterIndex, lpstrFile, nMaxFile, lpstrFileTitle, nMaxFileTitle, lpstrInitialDir, lpstrTitle,
    Flags, nFileOffset, nFileExtension, lpstrDefExt, lCustData, lpfnHook, lpTemplateName."""
    at = w.lin(p)
    (size, owner, inst, filt, custom, max_custom, index, file, max_file, title, max_title, initial, caption, flags,
     offset, ext) = struct.unpack("<IHHIIIIIIIIIIIHH", w.read(at, 56))
    answer = w.state.get("file_dialog")
    if callable(answer):
        answer = answer(kind, w.far_cstr(filt) if filt >> 16 else b"")
    w.events.append((kind, answer))
    if not answer:
        return 0
    path = full_path(answer.encode("cp1252") if isinstance(answer, str) else answer, current_dir(w)).encode("cp1252")
    copy_out(w, file, max_file, path)
    name = path.rsplit(b"\\", 1)[-1]
    if title >> 16:
        copy_out(w, title, max_title, name)
    file_offset = len(path) - len(name)
    dot = name.rfind(b".")
    w.write(at + 52, struct.pack("<HH", file_offset, file_offset + dot + 1 if dot >= 0 else len(path)))
    return 1


api16("COMMDLG", "GetOpenFileName", "p")(lambda w, p: _file_dialog(w, "GetOpenFileName", p))
api16("COMMDLG", "GetSaveFileName", "p")(lambda w, p: _file_dialog(w, "GetSaveFileName", p))
const16("COMMDLG", "CommDlgExtendedError", "", 0, ret="l")


@api16("COMMDLG", "ChooseFont", "p")
def ChooseFont(w, p):
    w.events.append(("ChooseFont",))
    return 0


@api16("COMMDLG", "PrintDlg", "p")
def PrintDlg(w, p):
    w.events.append(("PrintDlg",))
    return 0


# ----- OPWFEN: the table of open stores -------------------------------------------------------
# OPWFEN.DLL isn't on the disc; what it does is read from how OPW.EXE uses it (docs/reverse-engineering/program.md).
# FEN_INITTABLE(n) returns a far pointer, kept at DS:40A0, to a zeroed table: a word count n, then n entries of 0xCA
# bytes, one per open object store (the store's 202-byte header, with its file offset at +4, flags at +8 and file
# handle at +0xA); OPW calls it with 18 (17:7596) and takes a null pointer as failure. FEN_KILLTABLE frees it.
# FEN_NOTIFY is installed as the GlobalNotify callback, which Windows calls only when it discards a block: the
# harness never discards one, so it is never called.

ENTRY = 0xCA


@api16("OPWFEN", "FEN_INITTABLE", "w", ret="l")
def FEN_INITTABLE(w, count):
    handle = w.global_alloc(2 + ENTRY * count, owner="OPWFEN table")
    w.write(w.base_of(handle | 1), struct.pack("<H", count))
    w.state["fen_table"] = handle
    return w.far(handle | 1)


@api16("OPWFEN", "FEN_KILLTABLE", "", ret="")
def FEN_KILLTABLE(w):
    handle = w.state.pop("fen_table", None)
    if handle:
        w.global_free(handle)


# ----- IMGX ----------------------------------------------------------------------------------------
# Not on the disc. ❓ #9 and #16 are called from 19:436E-43CA; they are added when a chart reaches them.
