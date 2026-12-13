"""The parity fuzzer (windowsharness/rwzparity.py): Outlook 97's Rules Wizard and the OutlookRulesReader library agree on
every Outlook 97 sample as it is, and a change is replayed exactly. Skipped without the library's rwzjson tool
(OutlookRulesReader/Tools/RulesParity: swift build -c release)."""
import os
import random

import pytest

from windowsharness import binary, rwzparity

pytestmark = pytest.mark.skipif(not os.path.exists(rwzparity.RWZJSON) or not os.path.exists(binary.RULESWIZ_INSTALLER),
                                reason="needs the OutlookRulesReader repository and its rwzjson tool")


def test_outlook_97_and_the_library_agree_on_every_sample(tmp_path):
    groups = rwzparity.fuzz(0, str(tmp_path), log=lambda *_: None)
    assert groups == {}


def test_a_change_replays_exactly():
    name, data = rwzparity.seeds()[0]
    ops = rwzparity.mutations(data, random.Random(7), 3)
    assert rwzparity.apply(data, ops) == rwzparity.apply(data, list(ops))
    assert rwzparity.apply(data, []) == data
