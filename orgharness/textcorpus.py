"""Make random text files and the chart the program makes of each, to test a reader's import against
(docs/format/text.md).

    python -m orgharness.textcorpus .cache/textcorpus --count 300 --seed 1

Each file is written as NNNN.txt or NNNN.tab with NNNN.json beside it, which says how its columns were matched in the
"Match Information" dialog: `employee` and `manager` are lists of 0-based columns, in the order they were dropped into
place, or both null when the program was told no record names its manager. The chart the program saved after
importing it is NNNN.opx; a file the program refuses or fails on gets none, and `verdicts-SSS.json` says why. The C#
tests read the folder named by ORGPLUS_TEXT_CORPUS (`TextImportTests`).

The program's chart size limit (22 x 17 inches) is lifted while it imports (`NoSizeLimit`): the limit is the
program's, not the format's. A box wider than 32,767 view units then sends the program's text wrapping into an
endless loop (a negative width), which ends the file with a budget error (docs/format/text.md#evidence). Names include letters beyond ASCII, and managers are sometimes named in another spelling
that lstrcmpiA finds equal or not (orgharness/collation.py): in another case, with ß as ss, without an accent, or
without a hyphen.
"""
import argparse
import json
import os
import random
import struct
from typing import Dict, List, Optional, Sequence

from . import user32

LIST = 204  # the OPWPASTELIST control
# The control's state: +0 its DC, +0x10 the slot count, +0x14 an item's height, +0x24 and +0x2C the left and right of
# the items, then 0x1FC-byte slots from +0x238: the number of items and their top, in the DC's logical coordinates.
STATE = 0x5331B4
WM_VSCROLL, SB_LINEUP, SB_LINEDOWN, SB_ENDSCROLL = 0x0115, 0, 1, 8
MANAGER_SLOT, EMPLOYEE_SLOT = 0, 1


class NoSizeLimit:
    """A probe that lifts the 22 x 17 inch chart size limit (docs/format/reading.md#maximum-chart-size) by raising the
    sizes it is tested against."""

    SITES = [(0x4214AF + 1, 0xB40), (0x4214C5 + 1, 0xB40), (0x425405 + 6, 0xB40), (0x435EDE + 3, 0xB40),
             (0x43687F + 3, 0xB40), (0x4368A8 + 3, 0xB40), (0x41E01C + 3, 0x870), (0x46436F + 3, 0x990),
             (0x46441D + 3, 0x990), (0x46442A + 3, 0xC60), (0x425BB1 + 1, 0x870), (0x425BC7 + 1, 0xB40)]

    def start(self, emu) -> None:
        self.old = []
        for address, value in self.SITES:
            old = bytes(emu.read(address, 4))
            assert struct.unpack("<I", old)[0] == value, hex(address)
            self.old.append((address, old))
            emu.write(address, struct.pack("<I", 0x0FFFFFFF))

    def stop(self, emu) -> None:
        for address, old in self.old:
            emu.write(address, old)


def _i32(emu, address: int) -> int:
    return struct.unpack("<i", bytes(emu.read(address, 4)))[0]


def _slots(d) -> List[tuple]:
    """(item count, y) of each slot of the dialog's list, after painting it so that their places are set."""
    emu = d.emu
    control = user32.GetDlgItem(emu, d.hwnd, LIST)
    user32.send(emu, control, 0x000F, 0, 0)  # WM_PAINT
    state = _i32(emu, STATE)
    count = _i32(emu, state + 0x10)
    return [(_i32(emu, state + 0x238 + i * 0x1FC), _i32(emu, state + 0x238 + i * 0x1FC + 8)) for i in range(count)]


def _top(d) -> int:
    """How far the list is scrolled: the top of its client area in the DC's logical coordinates."""
    from . import gdi32

    return -gdi32.dc(d.emu, _i32(d.emu, _i32(d.emu, STATE))).viewport_org[1]


def _scroll_into_view(d, y: int) -> None:
    """Scrolls the list with its scroll bar's arrows until the point at logical y shows. The list may not scroll far
    enough to show the whole of its last item: it takes its window's height for a page."""
    emu = d.emu
    control = user32.GetDlgItem(emu, d.hwnd, LIST)
    height = user32.windows(emu)[control].client_size[1]
    for _ in range(100):
        top = _top(d)
        if y < top:
            line = SB_LINEUP
        elif y >= top + height:
            line = SB_LINEDOWN
        else:
            return
        user32.send(emu, control, WM_VSCROLL, line, 0)
        user32.send(emu, control, WM_VSCROLL, SB_ENDSCROLL, 0)
    raise RuntimeError("the list doesn't scroll")


def drag_column(d, source: int, slot: int) -> None:
    """Drags the item in slot `source` into slot `slot`, as a user does: the scroll bar shows it, the button goes down
    on it, and when the slot is scrolled out of sight the mouse goes above the list, which scrolls it back 16 pixels a
    move (docs/format/text.md#matching-columns), then comes down over the slot and lets go."""
    emu = d.emu
    control = user32.GetDlgItem(emu, d.hwnd, LIST)
    state = _i32(emu, STATE)
    x = _i32(emu, state + 0x24) + 20
    slots = _slots(d)
    _scroll_into_view(d, slots[source][1] + 8)
    top = _top(d)
    ox, oy = user32._screen_origin(emu, control)
    start = slots[source][1] - top + 8
    events = [(ox + x, oy + start, 0x0200, 0), (ox + x, oy + start, 0x0201, 0x0001)]  # WM_MOUSEMOVE, WM_LBUTTONDOWN
    while slots[slot][1] < top:
        events.append((ox + x, oy - 20, 0x0200, 0x0001))
        top = max(top - 16, 0)
    end = slots[slot][1] - top + 8
    events += [(ox + x, oy + end, 0x0200, 0x0001), (ox + x, oy + end, 0x0202, 0)]  # WM_LBUTTONUP
    d.log.append(f"drag {LIST} slot {source} to slot {slot}")
    user32.mouse_input(emu, events)


def match(employee: Sequence[int], manager: Sequence[int]):
    """A PASTEDLG script that drags the columns into the name slots so that they end up in the order given, then
    presses OK. A column dropped on a slot's first item goes in before it, so each list is dropped last first
    (docs/format/text.md#matching-columns)."""

    def script(d) -> None:
        # A data slot per column, in order; a slot that empties leaves the list.
        remaining = [c for c, (count, _) in enumerate(_slots(d)[2:]) if count > 0]
        for slot, columns in ((EMPLOYEE_SLOT, employee), (MANAGER_SLOT, manager)):
            for column in reversed(columns):
                drag_column(d, 2 + remaining.index(column), slot)
                remaining.remove(column)
        d.ok()

    return script


_NAMES = ["Ann", "Bob", "Cy", "Di", "Ed", "Flo", "Gus", "Hal", "Ivy", "Jo", "Kim", "Lu", "Mo", "Ned", "Ola", "Pat",
          "\u00c9mile", "Stra\u00dfe", "\u00deora", "\u0152dipe", "\u0160\u00e1rka", "Zo\u00eb", "\u00c6gir", "Jos\u00e9",
          "O'Neil", "Anne-Marie", "\u00d0an", "Jo\u00b2", "\u00c5sa", "\u00f8ystein"]
# Spellings of a name, some that lstrcmpiA finds equal (case, ß and ss, æ and ae, þ and th, a superscript and its
# digit) and some it doesn't (accents, hyphens and apostrophes).
_SPELLINGS = [str.upper, str.lower, lambda n: n.replace("\u00df", "ss").replace("\u00c6", "AE").replace("\u00de", "TH"),
              lambda n: n.replace("\u00b2", "2"), lambda n: n.replace("\u00e9", "e").replace("\u00c9", "E"),
              lambda n: n.replace("-", "").replace("'", "")]


def _spelling(rng: random.Random, name: str) -> str:
    spelled = rng.choice(_SPELLINGS)(name)
    try:
        spelled.encode("cp1252")
        return spelled
    except UnicodeEncodeError:  # str.upper gives letters code page 1252 lacks
        return name
_WORDS = ["Sales", "Finance", "President", "Manager", "Clerk", "Room 1", "Ext 22", "Head office", "North", ""]
_LONG = "Alexander Maximilian Worthingt"  # 30 characters: names that start with it compare equal


def _cell(rng: random.Random, text: str, tab: bool, odd: bool) -> str:
    """A cell as the file writes it: sometimes quoted in a comma file, and with odd bytes when asked for."""
    if odd and rng.random() < 0.05:
        text = text[:1] + rng.choice(["\n", "\0x", '"', '""']) + text[1:]
    if not tab and ("," in text or rng.random() < 0.1):
        return '"' + text.replace('"', '') + '"'
    return text


def _name(rng: random.Random, names: List[str], k: int, hard: bool) -> str:
    name = names[k]
    if hard and rng.random() < 0.05:
        name = _LONG + rng.choice(["", "on", "QQ", "X"])
    return name


def text_file(rng: random.Random, hard: bool = False) -> Dict:
    """A random file, with the matching to give it. A hard file may be large, with odd bytes and long fields."""
    tab = rng.random() < 0.3
    columns = rng.randint(1, 6) if not hard or rng.random() < 0.9 else rng.choice([29, 30, 31])
    big = hard and rng.random() < 0.3
    count = rng.randint(100, 230) if big else rng.randint(1, 16 if not hard else 40)
    mode = "no" if columns < 2 else rng.choice(["named"] * 8 + ["no", "no"] + (["employee", "manager"] if hard else []))
    readable = min(columns, 30)
    order = list(range(readable))
    rng.shuffle(order)
    employee: Optional[List[int]] = None
    manager: Optional[List[int]] = None
    if mode != "no":
        n_employee = 1 if readable < 3 or rng.random() < 0.8 else rng.choice([2, 2, 3])
        employee = order[:min(n_employee, readable - 1)]
        rest = order[len(employee):]
        manager = rest[:1 if len(rest) < 2 or rng.random() < 0.85 else 2]
        if rng.random() < 0.3:
            employee.sort()
            manager.sort()
        if mode == "employee":
            manager = []  # matched with no manager's name: the records don't name their managers
        elif mode == "manager":
            employee = []
    names = rng.sample(_NAMES, min(len(_NAMES), count)) + [f"N{i}" for i in range(max(0, count - len(_NAMES)))]
    if rng.random() < 0.2:
        names[rng.randrange(count)] = names[rng.randrange(count)]  # a duplicate name
    rows: List[List[str]] = []
    bosses = list(range(min(count, 3)))  # in a big file most records have one of a few managers
    for k in range(count):
        row = [rng.choice(_WORDS) for _ in range(columns)]
        own = [""] * 0
        if employee:
            own = [_name(rng, names, k, hard)] + [rng.choice(["A", "B", ""]) for _ in employee[1:]]
            if hard and rng.random() < 0.03:
                own[0] = rng.choice(["", own[0] + " ", own[0].lower()])
            for c, text in zip(employee, own):
                row[c] = text
        if manager:
            r = rng.random()
            if k == 0 or r < 0.08:
                boss = [""]  # a root
            elif r < 0.13:
                boss = ["Nobody"]  # a manager no record names
            else:
                above = rng.choice(bosses) if big else (rng.randrange(k) if rng.random() < 0.9 else rng.randrange(count))
                if above < k and employee:
                    boss = [rows[above][c] for c in employee]
                else:
                    boss = [names[above]]
                if rng.random() < 0.15:
                    boss[0] = _spelling(rng, boss[0])
            # The manager's name is made of the manager's columns as the employee's is of its own: as many columns as
            # there are, the rest of the parts joined into the last.
            if len(manager) < len(boss):
                boss = boss[:len(manager) - 1] + [" ".join(boss[len(manager) - 1:])]
            boss = boss + [""] * (len(manager) - len(boss))
            for c, text in zip(manager, boss):
                row[c] = text
        rows.append(row)
    if hard and rng.random() < 0.05 and columns >= 3:
        # A long field before the others: the record loses the fields that don't fit in its 3000 bytes.
        c = manager[0] if manager else columns - 1
        for row in rows[1:]:
            if rng.random() < 0.5:
                row[c] = "x" * rng.randint(2900, 3100)
    end = rng.choice(["\r\n"] * 8 + ["\r"] + (["\n\r"] if hard else []))
    sep = "\t" if tab else ","
    # An odd quote in the first record would change its number of fields, and so the columns the dialog shows.
    lines = [sep.join(_cell(rng, cell, tab, hard and k > 0) for cell in row) for k, row in enumerate(rows)]
    if rng.random() < 0.1:
        # a later record with a different number of fields ends the import there
        at = rng.randrange(1, len(lines) + 1)
        lines.insert(at, sep.join(["x"] * (columns + rng.choice([-1, 1]) if columns > 1 else 2)))
    data = (end.join(lines) + end).encode("cp1252")
    if rng.random() < 0.1:
        data += b"Last line without an end"
    return {"tab": tab, "data": data, "employee": employee, "manager": manager}


def main() -> None:
    parser = argparse.ArgumentParser(description=__doc__.splitlines()[0])
    parser.add_argument("out")
    parser.add_argument("--count", type=int, default=200)
    parser.add_argument("--seed", type=int, default=1)
    parser.add_argument("--hard", action="store_true", help="large files, odd bytes and long fields")
    args = parser.parse_args()

    from .app import OrgChart

    os.makedirs(args.out, exist_ok=True)
    rng = random.Random(args.seed)
    verdicts = {}
    app = None
    for n in range(args.count):
        spec = text_file(rng, args.hard)
        ext = "tab" if spec["tab"] else "txt"
        name = f"{args.seed:03d}-{n:04d}"
        with open(os.path.join(args.out, f"{name}.{ext}"), "wb") as f:
            f.write(spec["data"])
        with open(os.path.join(args.out, name + ".json"), "w") as f:
            json.dump({"employee": spec["employee"], "manager": spec["manager"]}, f)
        matched = spec["employee"] is not None
        try:
            app = app or OrgChart()
            verdict = app.open(spec["data"], name=f"C:\\CHART.{ext.upper()}",
                               answers={"name of its manager": 6 if matched else 7, "same number of fields": 6},
                               dialogs={"PASTEDLG": match(spec["employee"], spec["manager"])} if matched else {},
                               probes=[NoSizeLimit()])
            saved = app.save() if verdict.error is None else None
            verdicts[name] = {"error": None if verdict.error is None else str(verdict.error),
                              "shown": [str(m) for m in verdict.shown]}
        except Exception as e:  # the emulation failed: start a fresh program for the next file
            app, saved = None, None
            verdicts[name] = {"error": f"{type(e).__name__}: {e}"}
        if saved:
            with open(os.path.join(args.out, name + ".opx"), "wb") as f:
                f.write(saved)
        print(name, "ok" if saved else verdicts[name], flush=True)
    with open(os.path.join(args.out, f"verdicts-{args.seed:03d}.json"), "w") as f:
        json.dump(verdicts, f, indent=1)


if __name__ == "__main__":
    main()
