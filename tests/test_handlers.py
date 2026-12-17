import importlib
import pkgutil

import pytest

import windowsharness
from windowsharness import emu  # noqa: F401  (imports the modules an emulator uses, in its order)
from windowsharness.winapi import HANDLERS, api, const


def test_every_module_imports_with_one_handler_for_each_name():
    """Each module registers its handlers when it's imported, and a name registered a second time raises."""
    for module in pkgutil.iter_modules(windowsharness.__path__):
        importlib.import_module(f"windowsharness.{module.name}")
    assert "CreateFileA" in HANDLERS


def test_a_second_handler_for_a_name_is_refused():
    with pytest.raises(KeyError, match="CreateFileA already has a handler"):
        api("CreateFileA", 7)(lambda *args: 0)
    with pytest.raises(KeyError, match="Sleep already has a handler"):
        const("Sleep", 1, 0)
    with pytest.raises(KeyError, match="GetVersion already has a handler"):
        HANDLERS["GetVersion"] = (lambda emu: 0, 0)
