import os
import re

from orgharness import svg
from orgharness.app import OrgChart

from conftest import REPO, read

CO6 = os.path.join(REPO, "Samples", "Connectors", "Co6.opx")


def test_metafile_svg_has_every_box_and_its_text():
    verdict = OrgChart().open(read(CO6), metafile=True)
    picture = svg.render(verdict.drawing["metafile"], units="logical")
    texts = re.findall(r">([^<]+)</text>", picture)
    # each box's text once: only the metafile's calls, and the whole page (no box clipped)
    assert texts.count("Name") == 1
    assert {"Co Worker", "Subordinate", "Assistant"} <= set(texts)
    assert "Other Co" in texts
    assert picture.startswith("<svg") and "<line" in picture


def test_colours_are_rgb():
    assert svg.colour(0x0000FF) == "#ff0000"  # a COLORREF is 0x00BBGGRR
    assert svg.colour(0x02808000) == "#008080"  # the palette flag byte is dropped
