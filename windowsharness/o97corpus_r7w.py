"""Outlook 97 corpus cases from the seventh coverage round, group w: Outlook 97 on Windows 95
(windowsharness.o97corpus).

Each case runs on a machine that reports Windows 95 (Case.windows95; outlook97.emulator(windows95=True)): Outlook 97
as its setup installs it there, with the CD's Office/WMS/Win95 copies of MAPI32, MSPST32, GAPI32, MAPISP32, RICHED32,
EMSUIX32 and WMSUI32, and the CD's OLE32 with MSVCRT20.

* W95_Rules_EveryAction: every action, on Windows 95. Setup puts AdContac.dll in the system folder, which on
  Windows 95 is C:\\WINDOWS\\SYSTEM, and the custom action's value is "4.0;" and that path.
* W95_Forward_RichBody: Forward_RichBody on Windows 95. The recipient's SPropValues, as Windows 95's MAPI gives
  them, have nonzero bytes where Windows NT's have 0: dwAlignPad, and the unused half of PT_ERROR and PT_LONG values.
* W95_Oof_Custom, W95_Oof_Reply_Template and W95_Inbox_Subject_Delete: round 6 group d's Exchange assistant cases
  with the Win95 build of EMSUIX32.DLL (the Inbox Assistant's other computer on Windows 95 too). The server rules are
  as on Windows NT, apart from the profile's GUID after "MSFT:TDX OOF Rules" in PR_RULE_PROVIDER: its first byte is
  0x32 where Windows NT's MAPI gives 0x2E, and the other 15 bytes are the same.
* Disk full (o97corpus_r6a's steps). Windows 95's WriteFile writes what fits on a full disk and succeeds with the
  shorter count, where Windows NT fails the whole write with ERROR_DISK_FULL:
  - W95_Save_DiskFull_First: the first save on a full disk; the one WriteFile writes 0 bytes and succeeds, and a
    file of 0 bytes is left, as on Windows NT.
  - W95_Save_DiskFull_Grows: a save whose new copy (4506 bytes) needs a cluster more than the old one: the deleted
    old file's cluster takes the copy's first 4096 bytes, and Outlook's own copy is left cut short there.
  - W95_Startup_CutFile: Outlook started with that cut-short copy.
  - W95_Export_DiskFull and W95_Export_DiskFull_CutShort: Export Rules to a full disk, or with room for one cluster.
    CFile::Write's WriteFile succeeds with fewer bytes than asked for, and MFC throws its disk-full file exception
    from the check after it (RULESWIZ.DLL 0x1006114A), where on Windows NT it throws from the failed call.
"""

from __future__ import annotations

import dataclasses
from typing import Callable, List

from .o97corpus import RULES_FILE, Built, Case


def _on_windows95(case: Case, name: str, covers: str, **changes) -> Case:
    return dataclasses.replace(case, name=name, covers=covers, windows95=True, **changes)


def _source(cases: List[Case], name: str) -> Case:
    return next(c for c in cases if c.name == name)


OWN_SIGNATURE = b"\x76\xcd\x0e\x00"  # the first four bytes of every own copy Outlook 97 writes


def own_starts(size: int):
    """A check: Outlook's own copy (RULES_FILE) is `size` bytes and starts as an own copy does (OWN_SIGNATURE)."""
    def check(emu, built: Built) -> List[str]:
        data = emu.files.get(RULES_FILE.upper())
        if data is None:
            return [f"{RULES_FILE} isn't there"]
        if len(data) != size:
            return [f"{RULES_FILE} is {len(data)} bytes, not {size}"]
        return [] if bytes(data[:4]) == OWN_SIGNATURE else [f"{RULES_FILE} doesn't start as an own copy"]
    return check


def _rule_cases() -> List[Case]:
    from . import o97corpus, o97corpus_fwd

    every_action = _source(o97corpus._rule_cases(), "EveryAction")
    rich = _source(o97corpus_fwd.cases(), "Forward_RichBody")
    return [
        _on_windows95(every_action, "W95_Rules_EveryAction", "every action on Windows 95: the custom action's value "
                      "names AdContac.dll in C:\\WINDOWS\\SYSTEM, the system folder there"),
        _on_windows95(rich, "W95_Forward_RichBody", "Forward_RichBody on Windows 95: the recipient's properties, "
                      "as Windows 95's MAPI gives them, have bytes left over in the PT_ERROR and PT_LONG values' "
                      "SPropValue (dwAlignPad and the value's unused half) that Windows NT's MAPI leaves 0"),
    ]


def _assistant_cases() -> List[Case]:
    """Round 6 group d's Exchange assistant cases on Windows 95, which run the Win95 build of EMSUIX32.DLL; the
    Inbox Assistant's "other computer" is on Windows 95 too."""
    from . import o97corpus_r6d

    source = o97corpus_r6d.cases()
    out = []
    for name, covers in (
            ("R6D_Oof_Custom", "the Out of Office Assistant's Custom action (AdContac's) on Windows 95: "
                               "OP_DEFER_ACTION with the action's name, as on Windows NT"),
            ("R6D_Oof_Reply_Template", "the Out of Office Assistant's reply template on Windows 95, written in "
                                       "Outlook's message window, where the CD's OLE32 opens its storage"),
            ("R6D_Inbox_Subject_Delete", "an Inbox Assistant rule made on another computer on Windows 95 (the "
                                         "Win95 EMSUIX32 and WMSUI32); the server's rule is as on Windows NT")):
        case = _source(source, name)
        changes = {"server_setup": _machines_on_windows95(case.server_setup)} if case.server_setup else {}
        out.append(_on_windows95(case, "W95" + name[3:], covers, **changes))
    return out


def _machines_on_windows95(setup: Callable) -> Callable:
    """`setup` (a Case.server_setup), with every Outlook machine it makes on Windows 95: r6d's on_another_computer
    makes its machine with outlook97.emulator, which it is given here with windows95=True."""
    def on_windows95(server):
        from . import outlook97

        made = outlook97.emulator
        outlook97.emulator = lambda *args, **kwargs: made(*args, **{**kwargs, "windows95": True})
        try:
            return setup(server)
        finally:
            outlook97.emulator = made
    return on_windows95


def _disk_full_cases() -> List[Case]:
    from . import o97corpus_r6a as r6a
    from .o97corpus_file import every, not_shown, shown

    source = r6a.cases()
    first, grows = _source(source, "R6a_Save_DiskFull_First"), _source(source, "R6a_Save_DiskFull_Grows")
    export, cut = _source(source, "R6a_Export_DiskFull"), _source(source, "R6a_Export_DiskFull_CutShort")
    return [
        _on_windows95(first, "W95_Save_DiskFull_First", "a rule, and OK on a full disk on Windows 95, the first "
                      "save: Outlook makes the file, its one WriteFile writes 0 bytes and succeeds, nothing is said, "
                      "and a file of 0 bytes is left",
                      check=every(r6a.file_size(RULES_FILE, 0), not_shown("disk", "Disk"),
                                  r6a.noted("W95_Save_DiskFull_First"))),
        _on_windows95(grows, "W95_Save_DiskFull_Grows", f"a rule of 621 bytes, OK; the window opened again, the "
                      f"rule copied {r6a.COPIES} times, the disk filled up, and OK on Windows 95: the old file is "
                      "deleted, and the new one's WriteFile writes the first 4096 of its 4506 bytes into the cluster "
                      "that frees, and succeeds; nothing is said", corpus=False,
                      check=every(own_starts(4096), not_shown("disk", "Disk"), r6a.noted("W95_Save_DiskFull_Grows"))),
        Case("W95_Startup_CutFile", "Window", "Outlook started on Windows 95 with the own copy of 4096 bytes "
             "W95_Save_DiskFull_Grows left, cut short in its eighth rule; then a rule and OK",
             [r6a.FIRST], starts_with="W95_Save_DiskFull_Grows", windows95=True,
             check=every(shown("There was an error reading your rules", "past its end"),
                         r6a.noted("W95_Startup_CutFile"))),
        _on_windows95(export, "W95_Export_DiskFull", "Export Rules on a full disk on Windows 95: CFile::Write's "
                      "WriteFile writes 0 of 108 bytes and succeeds, and MFC throws its disk-full exception from the "
                      "count check after it; its message; then room is made and the rules exported again",
                      check=every(r6a.file_size(r6a.FULL, 0), r6a.noted("W95_Export_DiskFull"))),
        _on_windows95(cut, "W95_Export_DiskFull_CutShort", f"a rule and {r6a.COPIES} copies exported on Windows 95 "
                      "with room for one cluster: the archive's first 4096-byte buffer is written, the next "
                      "WriteFile writes 0 bytes and succeeds, and MFC throws its disk-full exception",
                      check=every(r6a.export_starts(r6a.FULL, 4096), r6a.noted("W95_Export_DiskFull_CutShort"))),
    ]


def cases() -> List[Case]:
    return _rule_cases() + _assistant_cases() + _disk_full_cases()
