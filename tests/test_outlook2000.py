"""Outlook 2000 (outlook2000.py) installed as its Windows Installer package says, and run with its own MAPI: the
Startup wizard leaves what the harness gives a machine where it has run, and Outlook opens its Rules Wizard with the
Office Assistant shown."""

import hashlib

from windowsharness import binary, o97corpus as c, o2000corpus, outlook97, outlook2000, registry, user32
from windowsharness.emu import Emulator


def test_the_package_puts_outlook_s_files_where_setup_does():
    p = outlook2000.package()
    folder = "C:\\Program Files\\Microsoft Office\\Office\\"
    assert p.path("outllib.dll").upper() == (folder + "OUTLLIB.DLL").upper()
    assert p.path("lvreg.dll").upper() == (folder + "1033\\LVREG.DLL").upper()
    installed, advertised = outlook2000.features()
    assert "ProductNonBootFiles" in installed and set(outlook2000.USER_FEATURES) <= set(installed)
    assert not set(installed) & set(advertised)
    assert p.holds("VersionNT") and not p.holds("Version9X") and p.holds("VersionNT>=400 AND NOT Version9X")


def test_install_writes_the_package_s_registry_and_files():
    emu = Emulator()
    outlook2000.install(emu)
    keys = {key[1].upper(): values for key, values in registry.table(emu).items()}
    mail = {k.upper(): v for k, v in keys["SOFTWARE\\MICROSOFT\\OFFICE\\9.0\\OUTLOOK\\SETUP"].items()}
    assert "MAILSUPPORT" in mail
    assert (outlook2000.OFFICE + "\\OUTLOOK.EXE").upper() in {f.upper() for f in emu.files}
    assert (outlook2000.SYSTEM + "\\MAPI32.DLL").upper() in {f.upper() for f in emu.files}


def test_mlang_is_internet_explorer_5_s_own_and_registers_itself():
    """RTFHTML.DLL makes MLang's CMultiLanguage ({275C23E2-3747-11D0-9FEA-00AA003F8646}) when a message is forwarded."""
    with open(binary.path("OL2000/IE5/MLANG.DLL"), "rb") as f:
        assert hashlib.sha256(f.read()).hexdigest() == binary.OUTLOOK2000_IE5_FILES["MLANG.DLL"]
    emu = Emulator()
    outlook2000.install(emu)
    keys = {key[1].upper(): values for key, values in registry.table(emu).items()}
    server = next(v for k, v in keys.items() if k.endswith("{275C23E2-3747-11D0-9FEA-00AA003F8646}\\INPROCSERVER32"))
    assert "MLANG.DLL" in str(server).upper()


def _click(text: bytes):
    def step(emu):
        hwnd = next(h for h, w in user32.windows(emu).items() if w.visible and "BUTTON" in w.cls.name.upper()
                    and w.text.replace(b"&", b"").startswith(text))
        c._click_at(emu, hwnd)
    return step


def _given(text: str) -> dict:
    """{(root, key): {value name: (type, data)}} that registration text gives."""
    emu = Emulator()
    before = {k: dict(v) for k, v in registry.table(emu).items()}
    registry.import_registration(emu, text)
    return {k: {n: x for n, x in v.items() if before.get(k, {}).get(n) != x} for k, v in registry.table(emu).items()}


def test_the_startup_wizard_leaves_corporate_or_workgroup_support():
    """The first start runs STARTWIZ.DLL's wizard. Corporate or Workgroup picked leaves STARTUP_WIZARD's values."""
    emu = outlook2000.emulator(profile=None)
    outlook97.drive(emu, [_click(b"Next"), _click(b"Corporate"), _click(b"Next")])
    outlook97.start(emu)
    held = {(k[0], k[1].upper()): {n.upper() if isinstance(n, str) else n: x[1] for n, x in v.items()}
            for k, v in registry.table(emu).items()}
    for key, values in _given(outlook2000.STARTUP_WIZARD).items():
        for name, value in values.items():
            found = held[(key[0], key[1].upper())]
            assert found[name.upper() if isinstance(name, str) else name] == value[1], (key[1], name)


def test_the_rules_wizard_opens_with_the_assistant_shown():
    """Outlook 2000 reaches its Rules Wizard window with the Assistant shown, and the licence verification, which has no
    registry information to read, says so."""
    c.use(o2000corpus.OUTLOOK2000)
    try:
        built = c.build(c.Case("Plain", "Rules", "one rule", [c.RuleSpec([c.SENT_DIRECTLY], [c.DELETE_IT], name="Plain")]))
    finally:
        c._CURRENT.clear()
        c._WORLD.clear()
    assert built.errors == [] and built.messages == [
        "Required registry information is missing and this application cannot run.  Please rerun setup to correct this "
        "problem."]
    assert built.export[:4] == built.own[:4] == (970812).to_bytes(4, "little")


def test_two_dlls_of_one_name_load_from_their_own_folders():
    """Setup puts an EXSEC32.DLL in Office's folder and another in MAPI's; LoadLibrary with a path takes that one."""
    emu = Emulator()
    outlook2000.install(emu)
    paths = [f for f in emu.files if f.upper().endswith("\\EXSEC32.DLL")]
    assert len(paths) == 2
    assert len({emu.libraries[p.upper()] for p in paths}) == 2
