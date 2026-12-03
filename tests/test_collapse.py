from pathlib import Path
import sys

import pytest

sys.path.insert(0, str(Path(__file__).resolve().parents[1] / "renumber-compounds/scripts"))
from rc.labels import collapse, expand


@pytest.mark.parametrize("token,values,expected", [
    ("7a–c", ["4a", "4c", "9b"], ["4a", ", ", "4c", " and ", "9b"]),
    ("7a–c", ["4b", "4c", "4a"], ["4a–c"]),
    ("12a–12c", ["4a", "4b", "4c"], ["4a–4c"]),
    ("7a-c", ["4a", "4b", "4c"], ["4a-c"]),
    ("7–9", ["4", "8", "5"], ["4", ", ", "5", " and ", "8"]),
    ("7–9", ["9", "7", "8"], ["7–9"]),
    ("S1–S9", ["S%d" % n for n in range(4, 13)], ["S4–S12"]),
    ("S1–9", ["S%d" % n for n in range(4, 13)], ["S4–12"]),
    ("7a–d", ["9", "4c", "4a", "4b"], ["4a–c", " and ", "9"]),
    ("7–8", ["S4", "S5"], ["S4–5"]),
    ("S1–S2", ["S2", "TS2"], ["S2", " and ", "TS2"]),
    ("7a‑c", ["4b", "4a", "4c"], ["4a‑c"]),
])
def test_collapse_exact_parts_and_member_conservation(token, values, expected):
    parts = collapse(values, like=token)
    assert parts == [dict(text=v, label=v not in (", ", " and ")) for v in expected]
    members = [label for p in parts if p["label"] for label in (expand(p["text"]) or [p["text"]])]
    assert sorted(members) == sorted(values)


def test_single_and_empty():
    assert collapse([], like="7–8") == []
    assert collapse(["S12"], like="S1–S2") == [dict(text="S12", label=True)]
