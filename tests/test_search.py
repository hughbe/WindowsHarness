import os
import random

from orgharness import opx, search
from orgharness.app import OrgChart

from conftest import REPO, read, sample_files

ONE_BOX = os.path.join(REPO, "Samples", "Layout", "OneBox.opx")


def test_mutants_stay_well_formed():
    rng = random.Random(7)
    corpus = [read(p) for p in sample_files()[:10]]
    kinds = set()
    for _ in range(200):
        child, what = search.mutate(rng, rng.choice(corpus), corpus)
        assert opx.footer_status(child)[0]
        opx.parse(child)
        kinds.add(what.split()[0])
    assert {"flip", "set", "delete", "duplicate", "insert", "splice"} <= kinds


def test_coverage_sees_new_code_for_a_new_record():
    chart = OrgChart()
    data = read(ONE_BOX)
    _, base = search.run(chart, data)
    tree = opx.parse(data)
    canvas = next(s for s, p in search._sections(tree) if p == "4002/4003")
    canvas.children.insert(1, opx.Item(id=0x0091, offset=0, payload=bytearray(b"\x06\x00\x00\x00\x00\x00")))
    verdict, blocks = search.run(chart, opx.serialize(tree))
    assert verdict.accepted
    assert blocks - base  # the EmbeddedSize reader ran
