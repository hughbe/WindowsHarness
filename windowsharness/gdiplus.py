"""A stand-in for GDI+ (GDIPLUS.DLL) version 1.1, which Windows Vista and 7 have and Office 2013's MSO.DLL starts
whenever it starts. No Outlook image has GDI+ 1.1: Office 2003's GDI+ 1.0 refuses version 2, which MSO asks for.

GdiplusStartup and GdiplusShutdown are modelled, from the Windows SDK's gdiplusinit.h and Microsoft's documentation
of GdiplusStartup. GDI+'s other functions aren't, so a program that calls one stops when it looks the function up,
with its name, and never gets an answer that GDI+ wouldn't give.
"""

from __future__ import annotations

from .winapi import FAKE_MODULE_FIRST_IN, FAKE_MODULES, stub, windows_version

# Status values (gdiplustypes.h).
OK, INVALID_PARAMETER, UNSUPPORTED_GDIPLUS_VERSION = 0, 2, 17


def _versions(emu) -> tuple:
    """The GDI+ versions GdiplusStartup accepts: 1, and 2 from Windows Vista on, which has GDI+ 1.1."""
    return (1, 2) if windows_version(emu)[:2] >= (6, 0) else (1,)


def _notification_hook(emu, p_token):
    """NotificationHook: what a program calls from its own message loop when it has asked GDI+ not to start its
    background thread. It gives a token for NotificationUnhook."""
    emu.put_u32(p_token, 1)
    return OK


def _notification_unhook(emu, token):
    return 0


def GdiplusStartup(emu, p_token, p_input, p_output):
    """Starts GDI+ for one client. The input is a GdiplusStartupInput (GdiplusVersion, DebugEventCallback,
    SuppressBackgroundThread, SuppressExternalCodecs), or for version 2 a GdiplusStartupInputEx, which adds
    StartupParameters. With SuppressBackgroundThread, the output (GdiplusStartupOutput) gets the NotificationHook and
    NotificationUnhook functions the program calls instead, and must be given."""
    if not p_token or not p_input:
        return INVALID_PARAMETER
    version = emu.u32(p_input)
    if version not in _versions(emu):
        emu.events.append(("GdiplusStartup", version))
        return UNSUPPORTED_GDIPLUS_VERSION
    suppress_thread = emu.u32(p_input + 8)
    if suppress_thread and not p_output:
        return INVALID_PARAMETER
    if p_output:
        emu.put_u32(p_output, stub(emu, "GDIPLUS", "GdiplusNotificationHook", _notification_hook, 1)
                    if suppress_thread else 0)
        emu.put_u32(p_output + 4, stub(emu, "GDIPLUS", "GdiplusNotificationUnhook", _notification_unhook, 1)
                    if suppress_thread else 0)
    clients = emu.state.setdefault("gdiplus_clients", [])
    clients.append(len(clients) + 1)
    emu.put_u32(p_token, clients[-1])
    return OK


def GdiplusShutdown(emu, token):
    clients = emu.state.setdefault("gdiplus_clients", [])
    if token in clients:
        clients.remove(token)
    return 0


FAKE_MODULES["GDIPLUS.DLL"] = {"GdiplusStartup": (GdiplusStartup, 3), "GdiplusShutdown": (GdiplusShutdown, 1)}
FAKE_MODULE_FIRST_IN["GDIPLUS.DLL"] = (5, 1)
