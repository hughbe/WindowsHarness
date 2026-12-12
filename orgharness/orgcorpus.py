"""Make random `.ORG` charts and the chart the program makes of each, to test a reader's import against
(docs/format/org.md#importing).

    python -m orgharness.orgcorpus .cache/orgcorpus --count 500 --seed 1

Each chart is written as NNNN.org, and the chart the program saved after importing it as NNNN.opx. A chart
the program refuses or fails on gets no .opx; `verdicts.json` says why. The C# tests read the folder named by
ORGPLUS_ORG_CORPUS (`OrgCorpusTests`).

The charts keep to what the 1995 build imports without crashing or hanging: group style codes up to 15, and no
text in title parts other than part 1.
"""
import argparse
import json
import os
import random
from typing import Dict, List

from . import orgfile

ORG_NAME = "C:\\CHART.ORG"

_WORDS = ["Ann", "Bob", "Cy", "Di", "Ed", "Flo", "Gus", "Hal", "Ivy", "Jo", "Sales", "Finance", "President",
          "Manager", "Clerk", "Room 1", "Ext 22", "Head office", "North", "Planning and budgets",
          "A much longer line of text"]


def _line(rng: random.Random) -> str:
    text = rng.choice(_WORDS)
    if rng.random() < 0.03:
        text += "["
    if rng.random() < 0.03:
        text = rng.choice("@^]>)#") + text
    if rng.random() < 0.02:
        text = "ét£"  # OEM 0x82 and 0x9C
    return text


def _amount(rng: random.Random) -> str:
    return rng.choice(["", str(rng.randint(0, 99999)), f"{rng.uniform(0, 5000):.3f}", "-12.5"])


def chart(rng: random.Random) -> Dict:
    """A random chart, as orgfile.build's arguments."""
    version = rng.choice(["400"] * 6 + ["499"] * 2 + ["300"])
    on = lambda p: "1" if rng.random() < p else rng.choice(["0", ""])
    items: Dict[int, str] = {0x2E: "1"}
    for n in (7, 8, 9, 0x12, 0x13, 0x14):
        items[n] = on(0.6 if n in (7, 8) else 0.25)
    for n in range(0x15, 0x21):
        items[n] = on(0.2)
    for n in (0x29, 0x2A, 0x2B, 0x2C):
        items[n] = on(0.1)
    for i in range(6):
        if rng.random() < 0.3:
            items[0x41 + i] = rng.choice(["1", "1", "4"])
            items[0x35 + i] = on(0.3)
            items[0x3B + i] = str(rng.randint(0, 3))
        if rng.random() < 0.2:
            items[0x75 + i] = str(rng.randint(0, 3))
    items[0x4B] = on(0.3)
    items[0x47] = on(0.2)
    items[0x48] = on(0.3)
    items[0x0F] = str(rng.choice([0] * 4 + list(range(16))))
    if rng.random() < 0.1:
        items[0x74] = str(rng.randint(0, 15))
    items[0x22] = str(rng.randint(0, 8))
    items[0x70] = "".join(str(rng.randint(0, 3)) for _ in range(3)) if rng.random() < 0.3 else ""
    items[0x28] = str(rng.randint(0, 3))
    items[0x49] = on(0.15)
    items[0x0C] = on(0.2)
    items[0x0E] = on(0.2)
    items[0x4C] = str(rng.randint(0, 3))
    if rng.random() < 0.3:
        for n in (0x7B, 0x7C, 0x7D):
            items[n] = rng.choice(["", "Company", "Organization", "1995"])
    if rng.random() < 0.3:
        for n in list(range(0xB4, 0xC0)) + list(range(0xA1, 0xA7)):
            if rng.random() < 0.4:
                items[n] = rng.choice(["Name", "<Name>", "Title", "Phone", "Salary", "Room"])
    if version == "499" and rng.random() < 0.5:
        items[0x55] = str(rng.randint(0, 15))
    items[0x6B] = str(rng.randint(0, 2))
    items[0x6C] = str(rng.randint(0, 8))
    items = {n: v for n, v in items.items() if n in orgfile.item_numbers(version)}

    count = rng.randint(1, 14)
    ids = list(range(1, count + 1))
    if rng.random() < 0.2:
        ids = [i * rng.choice([1, 3, 10]) for i in ids]
    records: List[List[str]] = []
    for k, id_ in enumerate(ids):
        fields: Dict[int, object] = {1: id_}
        if k:
            fields[2] = ids[rng.randrange(k)]
            fields[5] = rng.choice([0] * 8 + [2, 2, 1])
        if rng.random() < 0.4:
            fields[6] = rng.choice(["", 0, 1, 1, 2, 3])
        else:
            fields[6] = 1
        if rng.random() < 0.2:
            fields[7], fields[8] = rng.randint(0, 8), 1
        if rng.random() < 0.05:
            fields[9] = 1
        if rng.random() < 0.15:
            fields[12], fields[13] = rng.randint(0, 7), 1
        if rng.random() < 0.05:
            fields[17] = 1
        lines = [(_line(rng) if rng.random() < (0.9 if i == 0 else 0.3) else "") for i in range(12)]
        amounts = [_amount(rng) for _ in range(6)]
        records.append(orgfile.record(fields, lines, amounts))
    if rng.random() < 0.3:
        first, rest = records[0], records[1:]
        rng.shuffle(rest)
        records = [first] + rest
    return {"version": version, "items": items, "records": records}


def main() -> None:
    parser = argparse.ArgumentParser(description=__doc__.splitlines()[0])
    parser.add_argument("out")
    parser.add_argument("--count", type=int, default=200)
    parser.add_argument("--seed", type=int, default=1)
    args = parser.parse_args()

    from .app import OrgChart

    os.makedirs(args.out, exist_ok=True)
    rng = random.Random(args.seed)
    verdicts = {}
    app = None
    for n in range(args.count):
        spec = chart(rng)
        data = orgfile.build(spec["items"], spec["records"], spec["version"])
        name = f"{args.seed:03d}-{n:04d}"
        with open(os.path.join(args.out, name + ".org"), "wb") as f:
            f.write(data)
        try:
            app = app or OrgChart()
            verdict = app.open(data, name=ORG_NAME)
            saved = app.save() if verdict.error is None else None
            verdicts[name] = {"error": None if verdict.error is None else str(verdict.error), "shown": [str(m) for m in verdict.shown]}
        except Exception as e:  # the emulation failed: start a fresh program for the next chart
            app, saved = None, None
            verdicts[name] = {"error": f"{type(e).__name__}: {e}"}
        if saved:
            with open(os.path.join(args.out, name + ".opx"), "wb") as f:
                f.write(saved)
        print(name, "ok" if saved else verdicts[name]["error"], flush=True)
    with open(os.path.join(args.out, f"verdicts-{args.seed:03d}.json"), "w") as f:
        json.dump(verdicts, f, indent=1)


if __name__ == "__main__":
    main()
