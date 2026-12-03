from __future__ import annotations

from pathlib import Path
import sys
import pytest

sys.path.insert(0, str(Path(__file__).resolve().parents[1] / "renumber-compounds/scripts"))
from rc.labels import expand, natural_key, tokens


@pytest.mark.parametrize("text, members", [
    ("7a–c", ["7a", "7b", "7c"]), ("7–9", ["7", "8", "9"]),
    ("12a‑12c", ["12a", "12b", "12c"]), ("S1‒S3", ["S1", "S2", "S3"]),
    ("TS8-10", ["TS8", "TS9", "TS10"]), ("L12b–d", ["L12b", "L12c", "L12d"]),
    ("7a–9c", []), ("S2–L3", []), ("9–7", []), ("7b–a", []), ("2–b", [])])
def test_ranges(text, members):
    token, = tokens("see " + text + ".")
    assert (token.start, token.end, token.text) == (4, 4 + len(text), text)
    assert token.members == expand(text) == members
    assert token.unparsed_range == (not members)


def test_whole_tokens_and_natural_order():
    text = "7 12a S3 L1 TS2 ABC999z 01 ABCD1 3rd 2H PdCl2 μ3 3β x_9_ 1,234,567 7.26 .45 1.0 1000"
    assert [t.text for t in tokens(text)] == ["7", "12a", "S3", "L1", "TS2", "ABC999z", "9"]
    assert sorted(["S10", "11", "7b", "S2", "7a", "7"], key=natural_key) == ["7", "7a", "7b", "11", "S2", "S10"]
    assert [t.text for t in tokens("1,2 3 – 5 1,4-dioxane")] == ["1", "2", "3", "5", "1", "4"]
    assert [t.text for t in tokens("1\u202f234 5,678.90 2H 7mg 7,123a")] == ["7", "123a"]
