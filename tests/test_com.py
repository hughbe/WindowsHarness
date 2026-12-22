"""COM across processes (com.py): classes found through the registry, local servers, and Automation by name; and
type libraries in the SLTG format, which Office 97's .olb files use (typelib.parse_sltg)."""

import os
import uuid

import pytest

from windowsharness import binary, com, registry, typelib
from windowsharness.emu import Emulator

HKCR = 0x80000000
CLSID = "{0006F033-0000-0000-C000-000000000046}"


def _set(emu, path, value):
    registry.table(emu)[(HKCR, path)] = {"": (1, value.encode("cp1252") + b"\0")}


def test_a_prog_id_and_its_local_server_come_from_the_registry():
    emu = Emulator()
    _set(emu, "Outlook.Application\\CLSID", CLSID)
    _set(emu, f"CLSID\\{CLSID}\\LocalServer32", "C:\\OFFICE\\OUTLOOK.EXE /automation")
    clsid = com.clsid_from_progid(emu, "Outlook.Application")
    assert com.guid_text(clsid) == CLSID
    assert com.local_server(emu, clsid) == "C:\\OFFICE\\OUTLOOK.EXE"
    _set(emu, f"CLSID\\{CLSID}\\LocalServer32", '"C:\\Program Files\\App\\app.exe" -x')
    assert com.local_server(emu, clsid) == "C:\\Program Files\\App\\app.exe"
    assert com.clsid_from_progid(emu, "No.Such") is None


def test_an_unregistered_class_without_a_server_is_not_created():
    emu = Emulator()
    _set(emu, f"CLSID\\{CLSID}\\LocalServer32", "C:\\OFFICE\\OUTLOOK.EXE")
    clsid = com.guid_bytes(CLSID)
    assert com.get_class_object(emu, clsid, com.CLSCTX_INPROC_SERVER) == (com.REGDB_E_CLASSNOTREG, 0)
    # the program isn't on the disk, or the run doesn't let it start
    assert com.get_class_object(emu, clsid, com.CLSCTX_LOCAL_SERVER) == (com.CO_E_SERVER_EXEC_FAILURE, 0)
    assert ("COM", "server not started", "C:\\OFFICE\\OUTLOOK.EXE") in emu.events


needs_cd = pytest.mark.skipif(
    not os.path.exists(os.path.join(binary.CACHE_DIR, "MSOUTL8.OLB")) and not os.path.exists(binary.OUTLOOK97_ISO),
    reason="needs the Outlook 97 CD image (OUTLOOK97_ISO)")


@needs_cd
def test_outlook_97_s_object_library_is_read_from_its_sltg_layout():
    raw = typelib.resource_typelib(open(binary.path("MSOUTL8.OLB"), "rb").read())
    assert raw[:4] == b"SLTG"
    lib = typelib.parse(raw)
    assert (lib.name, lib.doc, lib.help_file) == ("Outlook", "Microsoft Outlook 8.0 Object Library", "VBAOUTL.HLP")
    assert (typelib.guid_text(lib.guid), lib.major, lib.minor, lib.lcid, len(lib.infos)) == (
        "{00062FFF-0000-0000-C000-000000000046}", 8, 0, 0x409, 138)
    by_name = {i.name: i for i in lib.infos}
    items = by_name["OlItems"]
    assert [(v.name, v.value) for v in items.vars][:2] == [("olMailItem", (3, 0)), ("olAppointmentItem", (3, 1))]
    app = by_name["Application"]
    assert (app.kind, typelib.guid_text(app.guid)) == (typelib.TKIND_COCLASS, CLSID)
    # the coclass's default interface is the dispinterface _DApplication, made from the interface _IApplication
    (default, flags), = app.impl
    dispatch = lib.infos[default // typelib.TYPEINFO_SIZE]
    assert (dispatch.name, dispatch.kind, flags) == ("_DApplication", typelib.TKIND_DISPATCH, 1)
    interface = lib.infos[dispatch.impl[1][0] // typelib.TYPEINFO_SIZE]
    assert (interface.name, interface.kind) == ("_IApplication", typelib.TKIND_INTERFACE)
    func = {f.name: f for f in interface.funcs}["CreateItemFromTemplate"]
    assert (func.memid, func.vft, func.funckind, func.invkind) == (0x10B, 44, typelib.FUNC_PUREVIRTUAL, 1)
    assert [(p.name, p.tdesc, p.flags) for p in func.params] == [
        ("TemplatePath", ("vt", typelib.VT_BSTR), typelib.PARAMFLAG_FIN),
        ("InFolder", ("vt", typelib.VT_VARIANT), typelib.PARAMFLAG_FIN | typelib.PARAMFLAG_FOPT),
        ("Item", ("ptr", ("vt", typelib.VT_DISPATCH)), typelib.PARAMFLAG_FOUT | typelib.PARAMFLAG_FRETVAL)]


def test_an_interface_marshalled_for_a_thread_of_its_own_apartment_is_the_object_itself():
    """CoMarshalInterThreadInterfaceInStream and CoGetInterfaceAndReleaseStream (Microsoft): unmarshalled in the
    object's own apartment, the interface is the pointer that was marshalled."""
    from windowsharness import ole32
    from windowsharness.emu import Emulator

    emu = Emulator()
    iid = emu.alloc_bytes(uuid.UUID("0000000c-0000-0000-C000-000000000046").bytes_le)  # IID_IStream
    held = ole32.HGlobalStream(emu, ole32._new_hglobal(emu, 0), True)
    out = emu.alloc(4)
    assert ole32.CoMarshalInterThreadInterfaceInStream(emu, iid, held.address, out) == 0
    stream = emu.u32(out)
    assert stream and ole32.CoGetInterfaceAndReleaseStream(emu, stream, iid, out) == 0
    assert emu.u32(out) == held.address
