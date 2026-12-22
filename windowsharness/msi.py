"""Windows Installer's MSI.DLL, for the calls a program makes to find files that a Windows Installer package
installed. Office 2003's MAPI finds its own files this way: MsiProvideQualifiedComponent gives the path of a
component that a package published under a category GUID and a qualifier, as its PublishComponent table lists.

`publish(emu, category, qualifier, path)` records one such component, as installing the package does. Nothing is
installed on demand: a component that wasn't published is unknown, as on a machine without the package.

`install_product(emu, product, components)` records that a product installed components, so that MsiEnumClients and
MsiGetProductCode name the product as their client. Office 2013's MSO.DLL looks up the product that installed the
application it starts for this way.
"""

from __future__ import annotations

from typing import Dict, Optional, Tuple

from .kernel import _a, _w
from .winapi import FAKE_MODULES, HANDLERS, ORDINAL_NAMES

ERROR_SUCCESS = 0
ERROR_MORE_DATA = 234
ERROR_UNKNOWN_COMPONENT = 1607
ERROR_INDEX_ABSENT = 1611


def _published(emu) -> Dict[Tuple[str, str], str]:
    return emu.state.setdefault("published_components", {})


def publish(emu, category: str, qualifier: str, path: str, app_data: str = "") -> None:
    """Make `path` the file that MsiProvideQualifiedComponent gives for `category` (a GUID in braces) and
    `qualifier`, as a package's PublishComponent row does, with the row's AppData. Windows Installer compares both
    without case."""
    _published(emu)[(category.upper(), qualifier.lower())] = path
    emu.state.setdefault("published_app_data", {})[(category.upper(), qualifier.lower())] = app_data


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


def _installed(emu) -> Dict[str, Dict[str, str]]:
    """{product code: {component id: key path}}, both GUIDs in braces and upper case."""
    return emu.state.setdefault("installed_products", {})


def install_product(emu, product: str, components: Dict[str, str], features: Tuple[str, ...] = (),
                    others: Optional[Dict[str, int]] = None, properties: Optional[Dict[str, str]] = None,
                    user: Optional[Tuple[str, str, str]] = None,
                    files: Optional[Dict[str, Tuple[str, ...]]] = None) -> None:
    """Record that `product` (its product code) installed `components`, {component id: the component's key path},
    and `features` on the local disk, as installing its package does. `others` gives the package's other features
    and the state each is in (INSTALLSTATE_ADVERTISED or INSTALLSTATE_ABSENT), `properties` what
    MsiGetProductInfo reports, and `user` the user's name, the organization and the product ID that the product was
    registered to. `files` gives, by feature, the files on the disk that only that feature needs."""
    emu.state.setdefault("feature_files", {}).setdefault(product.upper(), {}).update(files or {})
    emu.state.setdefault("other_features", {}).setdefault(product.upper(), {}).update(others or {})
    emu.state.setdefault("product_properties", {}).setdefault(product.upper(), {}).update(properties or {})
    if user:
        emu.state.setdefault("product_users", {})[product.upper()] = user
    _installed(emu).setdefault(product.upper(), {}).update({c.upper(): path for c, path in components.items()})
    installed = emu.state.setdefault("installed_features", {}).setdefault(product.upper(), [])
    installed.extend(name for name in features if name not in installed)


def _clients(emu, component: Optional[str]) -> list:
    """The products that installed a component, in the order they were installed."""
    if component is None:
        return []
    return [product for product, components in _installed(emu).items() if component.upper() in components]


def _put_guid(emu, buffer: int, guid: str) -> None:
    """A GUID into a buffer of 39 characters, as MSI.DLL's functions that give a product code write it."""
    emu.write(buffer, (guid + "\0").encode("utf-16-le"))


def _get_product_code_w(emu, component, buffer):
    """The product that installed a component; ERROR_UNKNOWN_COMPONENT when none did."""
    name = _w(emu, component)
    emu.events.append(("MsiGetProductCode", name))
    clients = _clients(emu, name)
    if not clients:
        return ERROR_UNKNOWN_COMPONENT
    _put_guid(emu, buffer, clients[0])
    return ERROR_SUCCESS


def _set_external_ui_w(emu, handler, _filter, _context):
    """No external user interface handler was set before, so the previous one is NULL."""
    previous = emu.state.get("msi_external_ui", 0)
    emu.state["msi_external_ui"] = handler
    return previous


INSTALLUILEVEL_NOCHANGE, INSTALLUILEVEL_DEFAULT = 0, 1


def _set_internal_ui(emu, level, p_window):
    """The previous user interface level, INSTALLUILEVEL_DEFAULT until a program sets one."""
    previous = emu.state.get("msi_ui_level", INSTALLUILEVEL_DEFAULT)
    if level != INSTALLUILEVEL_NOCHANGE:
        emu.state["msi_ui_level"] = level
    return previous


# MSI.DLL's ordinals for the functions Office 2010's MSO.DLL imports by ordinal, as Wine's msi.spec numbers them to
# match Windows' MSI.DLL.
ORDINAL_NAMES["MSI"] = {
    14: "MsiConfigureFeatureW", 37: "MsiEnumClientsW", 39: "MsiEnumComponentQualifiersW", 45: "MsiEnumProductsW",
    66: "MsiGetProductCodeW", 70: "MsiGetProductInfoW", 82: "MsiGetUserInfoW", 88: "MsiInstallProductW",
    90: "MsiLocateComponentW", 109: "MsiProvideQualifiedComponentW", 111: "MsiQueryFeatureStateW",
    113: "MsiQueryProductStateW", 129: "MsiReinstallFeatureW", 137: "MsiSetExternalUIW", 141: "MsiSetInternalUI",
    155: "MsiUseFeatureW", 173: "MsiGetComponentPathW", 190: "MsiConfigureProductExW", 193: "MsiUseFeatureExW",
    203: "MsiProvideQualifiedComponentExW"}

FAKE_MODULES["MSI.DLL"] = {
    "MsiProvideQualifiedComponentA": (_provide_a, 5),
    "MsiProvideQualifiedComponentW": (_provide_w, 5),
    "MsiProvideQualifiedComponentExW": (_provide_ex_w, 8),
    "MsiGetProductCodeW": (_get_product_code_w, 2),
}
ERROR_NO_MORE_ITEMS = 259


def _enum_clients_w(emu, component, index, product):
    """The index'th product that installed a component, then ERROR_NO_MORE_ITEMS; ERROR_UNKNOWN_COMPONENT for a
    component no product installed."""
    name = _w(emu, component)
    emu.events.append(("MsiEnumClients", name, index))
    clients = _clients(emu, name)
    if not clients:
        return ERROR_UNKNOWN_COMPONENT
    if index >= len(clients):
        return ERROR_NO_MORE_ITEMS
    _put_guid(emu, product, clients[index])
    return ERROR_SUCCESS


INSTALLSTATE_UNKNOWN, INSTALLSTATE_DEFAULT = 0xFFFFFFFF, 5


def _query_product_state_w(emu, product):
    """INSTALLSTATE_DEFAULT for a product that was installed for the machine, else INSTALLSTATE_UNKNOWN."""
    name = _w(emu, product)
    emu.events.append(("MsiQueryProductState", name))
    return INSTALLSTATE_DEFAULT if name and name.upper() in _installed(emu) else INSTALLSTATE_UNKNOWN


INSTALLSTATE_LOCAL = 3


INSTALLSTATE_ADVERTISED = 1


def _feature_state(emu, product: Optional[str], feature: Optional[str]) -> int:
    """A feature of an installed product: INSTALLSTATE_LOCAL when the product installed it, the state it was left in
    for one of its package's others, else INSTALLSTATE_UNKNOWN. Nothing is installed on demand."""
    product = (product or "").upper()
    if feature in emu.state.get("installed_features", {}).get(product, ()):
        return INSTALLSTATE_LOCAL
    return emu.state.get("other_features", {}).get(product, {}).get(feature, INSTALLSTATE_UNKNOWN)


def _use_feature_ex_w(emu, product, feature, mode, reserved):
    name, wanted = _w(emu, product), _w(emu, feature)
    emu.events.append(("MsiUseFeatureEx", name, wanted, mode))
    return _feature_state(emu, name, wanted)


def _use_feature_w(emu, product, feature):
    return _use_feature_ex_w(emu, product, feature, 0, 0)


def _query_feature_state_w(emu, product, feature):
    """As MsiUseFeatureEx, without counting a use."""
    name, wanted = _w(emu, product), _w(emu, feature)
    emu.events.append(("MsiQueryFeatureState", name, wanted))
    return _feature_state(emu, name, wanted)


USERINFOSTATE_MOREDATA, USERINFOSTATE_UNKNOWN, USERINFOSTATE_ABSENT, USERINFOSTATE_PRESENT = \
    0xFFFFFFFD, 0xFFFFFFFF, 0, 1


def _get_user_info_w(emu, product, user, p_user, organization, p_organization, serial, p_serial):
    """The user, organization and product ID a product was registered to (Microsoft's MsiGetUserInfo)."""
    name = (_w(emu, product) or "").upper()
    if name not in _installed(emu):
        return USERINFOSTATE_UNKNOWN
    info = emu.state.get("product_users", {}).get(name)
    if info is None:
        return USERINFOSTATE_ABSENT
    results = [_put_text(emu, buffer, p_size, text) for buffer, p_size, text in
               zip((user, organization, serial), (p_user, p_organization, p_serial), info)]
    return USERINFOSTATE_MOREDATA if ERROR_MORE_DATA in results else USERINFOSTATE_PRESENT


ERROR_UNKNOWN_PRODUCT, ERROR_UNKNOWN_PROPERTY = 1605, 1608


def _get_product_info_w(emu, product, property_, buffer, p_size):
    """One of an installed product's properties (MsiGetProductInfo's INSTALLPROPERTY names)."""
    name, wanted = (_w(emu, product) or "").upper(), _w(emu, property_)
    emu.events.append(("MsiGetProductInfo", name, wanted))
    if name not in _installed(emu):
        return ERROR_UNKNOWN_PRODUCT
    value = emu.state.get("product_properties", {}).get(name, {}).get(wanted)
    return ERROR_UNKNOWN_PROPERTY if value is None else _put_text(emu, buffer, p_size, value)


def _enum_products_w(emu, index, buffer):
    """The index'th installed product's code, then ERROR_NO_MORE_ITEMS."""
    products = list(_installed(emu))
    if index >= len(products):
        return ERROR_NO_MORE_ITEMS
    _put_guid(emu, buffer, products[index])
    return ERROR_SUCCESS


INSTALLSTATE_ABSENT, INSTALLSTATE_MOREDATA = 2, 0xFFFFFFFD


def _get_component_path_w(emu, product, component, buffer, p_size):
    name, wanted = _w(emu, product), _w(emu, component)
    emu.events.append(("MsiGetComponentPath", name, wanted))
    return _component_path(emu, name, wanted, buffer, p_size)


def _locate_component_w(emu, component, buffer, p_size):
    """MsiGetComponentPathW for the first product that installed the component (MsiEnumClientsW's first)."""
    wanted = _w(emu, component)
    emu.events.append(("MsiLocateComponent", wanted))
    clients = _clients(emu, wanted)
    return _component_path(emu, clients[0] if clients else None, wanted, buffer, p_size)


def _component_path(emu, product: Optional[str], component: Optional[str], buffer: int, p_size: int) -> int:
    """A component's key path: INSTALLSTATE_LOCAL when the file is there, INSTALLSTATE_ABSENT when the product
    installed the component but the file is gone, and INSTALLSTATE_UNKNOWN when the product didn't install it."""
    path = _installed(emu).get((product or "").upper(), {}).get((component or "").upper())
    if path is None:
        return INSTALLSTATE_UNKNOWN
    state = INSTALLSTATE_LOCAL if path.upper() in {key.upper() for key in emu.files} else INSTALLSTATE_ABSENT
    if p_size:
        size = emu.u32(p_size)
        emu.put_u32(p_size, len(path))
        if buffer:
            if size <= len(path):
                return INSTALLSTATE_MOREDATA
            emu.write(buffer, (path + "\0").encode("utf-16-le"))
    return state


def _put_text(emu, buffer: int, p_size: int, text: str) -> int:
    """Text into a buffer whose size in characters is at *p_size, as MSI.DLL's functions give strings:
    ERROR_MORE_DATA when it doesn't fit with its NUL. *p_size becomes the length without the NUL either way."""
    if not p_size:
        return ERROR_SUCCESS
    size = emu.u32(p_size)
    emu.put_u32(p_size, len(text))
    if buffer:
        if size <= len(text):
            return ERROR_MORE_DATA
        emu.write(buffer, (text + "\0").encode("utf-16-le"))
    return ERROR_SUCCESS


def _enum_component_qualifiers_w(emu, category, index, qualifier, p_qualifier_size, data, p_data_size):
    """The index'th qualifier published under a category, in the order they were published, and its application
    data; ERROR_UNKNOWN_COMPONENT for a category nothing was published under."""
    name = (_w(emu, category) or "").upper()
    emu.events.append(("MsiEnumComponentQualifiers", name, index))
    qualifiers = [q for c, q in _published(emu) if c == name]
    if not qualifiers:
        return ERROR_UNKNOWN_COMPONENT
    if index >= len(qualifiers):
        return ERROR_NO_MORE_ITEMS
    result = _put_text(emu, qualifier, p_qualifier_size, qualifiers[index])
    if result != ERROR_SUCCESS:
        return result
    return _put_text(emu, data, p_data_size, emu.state.get("published_app_data", {}).get((name, qualifiers[index]), ""))


ERROR_UNKNOWN_FEATURE, ERROR_INSTALL_SOURCE_ABSENT = 1606, 1612


def _configure_feature_w(emu, product, feature, state):
    """An installed feature made advertised or absent, which takes its files off the disk (Microsoft's
    MsiConfigureFeature). A feature that isn't on the disk can't be put there: the installation source isn't in the
    machine."""
    name, wanted = (_w(emu, product) or "").upper(), _w(emu, feature)
    emu.events.append(("MsiConfigureFeature", name, wanted, state))
    if name not in _installed(emu):
        return ERROR_UNKNOWN_PRODUCT
    now = _feature_state(emu, name, wanted)
    if now == INSTALLSTATE_UNKNOWN:
        return ERROR_UNKNOWN_FEATURE
    if state in (INSTALLSTATE_LOCAL, INSTALLSTATE_DEFAULT) and now != INSTALLSTATE_LOCAL:
        return ERROR_INSTALL_SOURCE_ABSENT
    if state in (INSTALLSTATE_ADVERTISED, INSTALLSTATE_ABSENT):
        if now == INSTALLSTATE_LOCAL:
            emu.state["installed_features"][name].remove(wanted)
            for path in emu.state.get("feature_files", {}).get(name, {}).get(wanted, ()):
                emu.files.pop(path.upper(), None)
        emu.state.setdefault("other_features", {}).setdefault(name, {})[wanted] = state
    return ERROR_SUCCESS


ERROR_INSTALL_USEREXIT, ERROR_FUNCTION_NOT_CALLED = 1602, 1626


def first_run_dialog(emu, product: str, title: str, texts: Tuple[str, ...]) -> None:
    """Record the dialog that a product's package shows for its FirstRun action: its title and its controls' texts."""
    emu.state.setdefault("first_run_dialogs", {})[product.upper()] = (title, tuple(texts))


def _collect_user_info_w(emu, product):
    """Microsoft's MsiCollectUserInfo: the package's FirstRun action, which asks the user for a name, an organization
    and the product key. The user has no product key. The dialog's OK button accepts nothing else, so the user presses
    Cancel, and the call fails as an action that the user ends does. No user information is registered."""
    name = (_w(emu, product) or "").upper()
    if name not in _installed(emu):
        return ERROR_UNKNOWN_PRODUCT
    dialog = emu.state.get("first_run_dialogs", {}).get(name)
    emu.events.append(("MsiCollectUserInfo", name) + ((*dialog, "Cancel") if dialog else ()))
    return ERROR_INSTALL_USEREXIT if dialog else ERROR_FUNCTION_NOT_CALLED  # a package with no FirstRun action


FAKE_MODULES["MSI.DLL"].update({
    "MsiCollectUserInfoW": (_collect_user_info_w, 1),
    "MsiConfigureFeatureW": (_configure_feature_w, 3),
    "MsiLocateComponentW": (_locate_component_w, 3),
    "MsiEnumComponentQualifiersW": (_enum_component_qualifiers_w, 6),
    "MsiGetComponentPathW": (_get_component_path_w, 4),
    "MsiEnumProductsW": (_enum_products_w, 2),
    "MsiQueryFeatureStateW": (_query_feature_state_w, 2),
    "MsiUseFeatureExW": (_use_feature_ex_w, 4),
    "MsiUseFeatureW": (_use_feature_w, 2),
    "MsiGetUserInfoW": (_get_user_info_w, 7),
    "MsiGetProductInfoW": (_get_product_info_w, 4),
    "MsiQueryProductStateW": (_query_product_state_w, 1),
    "MsiEnumClientsW": (_enum_clients_w, 3),
    "MsiSetExternalUIW": (_set_external_ui_w, 3),
    "MsiSetInternalUI": (_set_internal_ui, 2),
})
# A program that imports MSI.DLL, as Office 2010's MSO.DLL does, links to the same functions.
for _name, _entry in FAKE_MODULES["MSI.DLL"].items():
    HANDLERS.setdefault(_name, _entry)
