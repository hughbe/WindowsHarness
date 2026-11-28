"""Make sample charts by having the program edit and save them.

Each recipe starts from a sample, runs menu commands through orgharness.ui
(optionally answering dialogs), and saves with the program's own save code.
The files are what the 1995 program writes for each feature, so they
document the format and give the C# reader real files to test against.

    python -m orgharness.generate OUTDIR [--only NAME ...]

OUTDIR gets one .opx per recipe and manifest.json, which records what made
each file, the program's messages and which commands it refused.
"""

from __future__ import annotations

import argparse
import json
import os
import sys
from dataclasses import dataclass, field
from typing import Callable, Dict, List, Optional, Sequence

from .app import OrgChart
from .binary import REPO_DIR
from .emu import EmuError
from .ui import UI, CommandDisabled

SELECT_ALL = 1101
SELECT_LINES = 1109


@dataclass
class Recipe:
    name: str
    base: str  # path relative to the repository
    commands: Sequence[int]
    dialogs: Dict[str, Callable] = field(default_factory=dict)
    note: str = ""


def _menu_recipes() -> List[Recipe]:
    lots = "Samples/Lots.opx"
    one = "Samples/Layout/OneBox.opx"
    out: List[Recipe] = []
    styles = {300: "2", 303: "5", 306: "23", 313: "22", 305: "25", 314: "26", 325: "28", 334: "40"}
    for ident, label in styles.items():
        out.append(Recipe(f"Style/Style{label}", lots, [SELECT_ALL, ident], note=f"Styles > {label}"))
    for n in range(1, 9):
        out.append(Recipe(f"Shadow/Shadow{n}", one, [SELECT_ALL, 1600 + n], note=f"Boxes > Shadow > {n}"))
    borders = [1500, 1502, 1506, 1542, 1562, 1582, 1501, 1504, 1508, 1524, 1526, 1528]
    for n, ident in enumerate(borders, 1):
        out.append(Recipe(f"Border/Border{n}", one, [SELECT_ALL, ident], note=f"Boxes > Border Style > {n}"))
    for ident, label in ((2101, "Solid"), (2102, "Dotted"), (2103, "Dashed")):
        out.append(Recipe(f"Border/BorderLine{label}", one, [SELECT_ALL, ident],
                          note=f"Boxes > Border Line Style > {label}"))
    for ident, label in ((1700, "None"), (1701, "Hairline"), (1702, "1pt"), (1704, "2pt"), (1706, "3pt"),
                         (1708, "4pt"), (1710, "5pt"), (1712, "6pt")):
        out.append(Recipe(f"Lines/Thickness{label}", lots, [SELECT_LINES, ident], note=f"Lines > Thickness > {label}"))
    for ident, label in ((1801, "Solid"), (1802, "Dotted"), (1803, "Dashed")):
        out.append(Recipe(f"Lines/Style{label}", lots, [SELECT_LINES, ident], note=f"Lines > Style > {label}"))
    for ident, label in ((407, "Left"), (408, "Right"), (409, "Center")):
        out.append(Recipe(f"Text/Align{label}", one, [SELECT_ALL, ident], note=f"Text > {label}"))
    for ident, label in ((902, "SizeToWindow"), (903, "Half"), (904, "Actual"), (912, "Double")):
        out.append(Recipe(f"View/{label}", lots, [ident], note=f"View > {label}"))
    return out


RECIPES: List[Recipe] = _menu_recipes()


def make(chart: OrgChart, recipe: Recipe) -> dict:
    with open(os.path.join(REPO_DIR, recipe.base), "rb") as f:
        data = f.read()
    verdict = chart.open(data)
    result = {"name": recipe.name, "base": recipe.base, "commands": list(recipe.commands), "note": recipe.note}
    if not verdict.accepted:
        result["error"] = f"base not accepted: {verdict}"
        return result
    ui = UI(chart)
    for name, script in recipe.dialogs.items():
        ui.answer(name, script)
    refused = []
    try:
        for ident in recipe.commands:
            try:
                ui.command(ident)
            except CommandDisabled as exc:
                refused.append(str(exc))
        saved = chart.save()
    except EmuError as exc:
        result["error"] = str(exc)
        return result
    result.update(refused=refused, messages=list(chart.emu.messages), saved=saved,
                  dialogs=[d[0] for d in chart.emu.state.get("dialogs_run", [])])
    return result


def main(argv: Sequence[str] = None) -> int:
    ap = argparse.ArgumentParser(prog="orgharness.generate", description=__doc__,
                                 formatter_class=argparse.RawDescriptionHelpFormatter)
    ap.add_argument("outdir")
    ap.add_argument("--only", action="append", help="recipe name prefix (repeatable)")
    args = ap.parse_args(argv)
    chart = OrgChart()
    manifest = []
    failed = 0
    for recipe in RECIPES:
        if args.only and not any(recipe.name.startswith(p) for p in args.only):
            continue
        result = make(chart, recipe)
        saved = result.pop("saved", None)
        if saved:
            path = os.path.join(args.outdir, recipe.name + ".opx")
            os.makedirs(os.path.dirname(path), exist_ok=True)
            with open(path, "wb") as f:
                f.write(saved)
            result["file"] = os.path.relpath(path, args.outdir)
        else:
            failed += 1
        manifest.append(result)
        status = result.get("error") or ("refused: " + "; ".join(result["refused"]) if result.get("refused") else "ok")
        print(f"{recipe.name:28} {status}")
    os.makedirs(args.outdir, exist_ok=True)
    with open(os.path.join(args.outdir, "manifest.json"), "w") as f:
        json.dump(manifest, f, indent=2)
    return 1 if failed else 0


if __name__ == "__main__":
    sys.exit(main())
