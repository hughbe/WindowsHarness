"""Find ORGCHART.EXE, extracting it from Samples/msoc2.exe the first time.

The program is not committed separately. `msoc2.exe` is a cabinet holding
OFFICE1.CAB, which holds ORGCHART.EXE_1033 and TEMPLATE.MSO_1033. Extraction
needs `cabextract` (brew install cabextract).
"""

from __future__ import annotations

import os
import shutil
import subprocess
import tempfile

HARNESS_DIR = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
REPO_DIR = os.path.dirname(HARNESS_DIR)
CACHE_DIR = os.path.join(HARNESS_DIR, ".cache")
INSTALLER = os.path.join(REPO_DIR, "Samples", "msoc2.exe")

FILES = {"ORGCHART.EXE": "ORGCHART.EXE_1033", "TEMPLATE.MSO": "TEMPLATE.MSO_1033"}


def _extract() -> None:
    if shutil.which("cabextract") is None:
        raise RuntimeError("cabextract is needed to unpack msoc2.exe: brew install cabextract")
    os.makedirs(CACHE_DIR, exist_ok=True)
    with tempfile.TemporaryDirectory() as tmp:
        subprocess.run(["cabextract", "-q", "-d", tmp, "-F", "OFFICE1.CAB", INSTALLER], check=True)
        cab = os.path.join(tmp, "OFFICE1.CAB")
        for name in FILES.values():
            subprocess.run(["cabextract", "-q", "-d", tmp, "-F", name, cab], check=True)
        for final, name in FILES.items():
            shutil.move(os.path.join(tmp, name), os.path.join(CACHE_DIR, final))


def path(name: str = "ORGCHART.EXE") -> str:
    target = os.path.join(CACHE_DIR, name)
    if not os.path.exists(target):
        _extract()
    return target
