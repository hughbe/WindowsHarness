"""Find the programs the harness runs, extracting them the first time.

ORGCHART.EXE is not committed separately. `msoc2.exe` is a cabinet holding
OFFICE1.CAB, which holds ORGCHART.EXE_1033 and TEMPLATE.MSO_1033.

RULESWIZ.DLL is Outlook 97's Rules Wizard (version 97.04.30). It comes from
the Rules Wizard installer `RulesWiz.exe`, a cabinet, which is looked for in
the OutlookRulesReader repository next to this one, or wherever the
RULESWIZ_INSTALLER environment variable points. The extracted DLL must have
the expected SHA-256, so a different build is never run by mistake.

Extraction needs `cabextract` (brew install cabextract).
"""

from __future__ import annotations

import hashlib
import os
import shutil
import subprocess
import tempfile

HARNESS_DIR = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
REPO_DIR = os.path.dirname(HARNESS_DIR)
CACHE_DIR = os.path.join(HARNESS_DIR, ".cache")
INSTALLER = os.path.join(REPO_DIR, "Samples", "msoc2.exe")

FILES = {"ORGCHART.EXE": "ORGCHART.EXE_1033", "TEMPLATE.MSO": "TEMPLATE.MSO_1033"}

RULESWIZ_INSTALLER = os.environ.get(
    "RULESWIZ_INSTALLER",
    os.path.join(os.path.dirname(REPO_DIR), "OutlookRulesReader", "docs", "Internals", "RulesWiz.exe"),
)
RULESWIZ_SHA256 = "c7377434b15940109414a6f82e7b31e7e0e60b562a29054e37b8ce3c05c1cca0"


def _need_cabextract() -> None:
    if shutil.which("cabextract") is None:
        raise RuntimeError("cabextract is needed to unpack the installers: brew install cabextract")


def _extract() -> None:
    _need_cabextract()
    os.makedirs(CACHE_DIR, exist_ok=True)
    with tempfile.TemporaryDirectory() as tmp:
        subprocess.run(["cabextract", "-q", "-d", tmp, "-F", "OFFICE1.CAB", INSTALLER], check=True)
        cab = os.path.join(tmp, "OFFICE1.CAB")
        for name in FILES.values():
            subprocess.run(["cabextract", "-q", "-d", tmp, "-F", name, cab], check=True)
        for final, name in FILES.items():
            shutil.move(os.path.join(tmp, name), os.path.join(CACHE_DIR, final))


def _extract_ruleswiz() -> None:
    _need_cabextract()
    if not os.path.exists(RULESWIZ_INSTALLER):
        raise RuntimeError(f"RulesWiz.exe not found at {RULESWIZ_INSTALLER}: set RULESWIZ_INSTALLER")
    os.makedirs(CACHE_DIR, exist_ok=True)
    with tempfile.TemporaryDirectory() as tmp:
        subprocess.run(["cabextract", "-q", "-d", tmp, "-F", "ruleswiz.dll", RULESWIZ_INSTALLER], check=True)
        extracted = os.path.join(tmp, "ruleswiz.dll")
        with open(extracted, "rb") as f:
            digest = hashlib.sha256(f.read()).hexdigest()
        if digest != RULESWIZ_SHA256:
            raise RuntimeError(f"ruleswiz.dll from {RULESWIZ_INSTALLER} has SHA-256 {digest}, not {RULESWIZ_SHA256}")
        shutil.move(extracted, os.path.join(CACHE_DIR, "RULESWIZ.DLL"))


def path(name: str = "ORGCHART.EXE") -> str:
    target = os.path.join(CACHE_DIR, name)
    if not os.path.exists(target):
        if name == "RULESWIZ.DLL":
            _extract_ruleswiz()
        else:
            _extract()
    return target
