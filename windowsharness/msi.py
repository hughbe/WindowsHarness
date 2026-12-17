"""Windows Installer's MSI.DLL, for the calls a program makes to find files that a Windows Installer package
installed. Office 2003's MAPI finds its own files this way: MsiProvideQualifiedComponent gives the path of a
component that a package published under a category GUID and a qualifier, as its PublishComponent table lists.

`publish(emu, category, qualifier, path)` records one such component, as installing the package does. Nothing is
installed on demand: a component that wasn't published is unknown, as on a machine without the package.
"""

from __future__ import annotations

from typing import Dict, Optional, Tuple

from .kernel import _a, _w
from .winapi import FAKE_MODULES

ERROR_SUCCESS = 0
ERROR_MORE_DATA = 234
ERROR_UNKNOWN_COMPONENT = 1607
ERROR_INDEX_ABSENT = 1611


def _published(emu) -> Dict[Tuple[str, str], str]:
    return emu.state.setdefault("published_components", {})


def publish(emu, category: str, qualifier: str, path: str) -> None:
    """Make `path` the file that MsiProvideQualifiedComponent gives for `category` (a GUID in braces) and
    `qualifier`, as a package's PublishComponent row does. Windows Installer compares both without case."""
    _published(emu)[(category.upper(), qualifier.lower())] = path


def _provide(emu, category: Optional[str], qualifier: Optional[str], buffer: int, p_size: int, wide: bool) -> int:
    published = _published(emu)
    emu.events.append(("MsiProvideQualifiedComponent", category, qualifier))
    if category is None or qualifier is None:
        return 87  # ERROR_INVALID_PARAMETER
    path = published.get((category.upper(), qualifier.lower()))
    if path is None:
        known = any(key[0] == category.upper() for key in published)
        return ERROR_INDEX_ABSENT if known else ERROR_UNKNOWN_COMPONENT
    if p_size:
        size = emu.u32(p_size)
        emu.put_u32(p_size, len(path))  # in characters, without the terminator
        if buffer:
            if size <= len(path):
                return ERROR_MORE_DATA
            emu.write(buffer, path.encode("utf-16-le") + b"\0\0" if wide else path.encode("cp1252") + b"\0")
    return ERROR_SUCCESS


def _provide_a(emu, category, qualifier, _mode, buffer, p_size):
    return _provide(emu, _a(emu, category), _a(emu, qualifier), buffer, p_size, wide=False)


def _provide_w(emu, category, qualifier, _mode, buffer, p_size):
    return _provide(emu, _w(emu, category), _w(emu, qualifier), buffer, p_size, wide=True)


def _provide_ex_w(emu, category, qualifier, _mode, _product, _unused1, _unused2, buffer, p_size):
    return _provide(emu, _w(emu, category), _w(emu, qualifier), buffer, p_size, wide=True)


def _get_product_code_w(emu, component, buffer):
    """No product is registered as owning a component, so the component is unknown."""
    emu.events.append(("MsiGetProductCode", _w(emu, component)))
    return ERROR_UNKNOWN_COMPONENT


FAKE_MODULES["MSI.DLL"] = {
    "MsiProvideQualifiedComponentA": (_provide_a, 5),
    "MsiProvideQualifiedComponentW": (_provide_w, 5),
    "MsiProvideQualifiedComponentExW": (_provide_ex_w, 8),
    "MsiGetProductCodeW": (_get_product_code_w, 2),
}

