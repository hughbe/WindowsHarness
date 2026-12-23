"""Small C functions, compiled once into `.cache` with the system's C compiler: hooks that Unicorn calls straight from its
generated code (budget.py, pages.py), and the moving of images (emu.py). Each has a way to do without: no compiler
makes runs slower, not different."""

from __future__ import annotations

import ctypes
import hashlib
import os
import subprocess
import sys
import tempfile
import warnings
from typing import Dict, Optional

from .binary import CACHE_DIR

_functions: Dict[str, Optional[ctypes.c_void_p]] = {}


def library_path(name: str, source: str) -> str:
    digest = hashlib.sha256(source.encode()).hexdigest()[:12]
    return os.path.join(CACHE_DIR, f"{name}-{digest}{'.dylib' if sys.platform == 'darwin' else '.so'}")


def function(name: str, source: str, symbol: str) -> Optional[ctypes.c_void_p]:
    """The address of C function `symbol` in `source`, compiling it the first time; None when it can't be built."""
    if symbol in _functions:
        return _functions[symbol]
    _functions[symbol] = None
    path = library_path(name, source)
    try:
        if not os.path.exists(path):
            os.makedirs(CACHE_DIR, exist_ok=True)
            with tempfile.TemporaryDirectory() as tmp:
                file = os.path.join(tmp, f"{name}.c")
                with open(file, "w") as f:
                    f.write(source)
                built = os.path.join(tmp, os.path.basename(path))
                subprocess.run([os.environ.get("CC", "cc"), "-O2", "-shared", "-fPIC", "-o", built, file],
                               check=True, capture_output=True)
                os.replace(built, path)  # whole, even when another process builds it at the same time
        _functions[symbol] = ctypes.cast(getattr(ctypes.CDLL(path), symbol), ctypes.c_void_p)
    except (OSError, subprocess.CalledProcessError) as exc:
        warnings.warn(f"no C compiler for the emulator's {name} function, so runs are slower: {exc}")
    return _functions[symbol]
