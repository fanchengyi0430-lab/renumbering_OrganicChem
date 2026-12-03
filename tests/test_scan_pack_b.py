from __future__ import annotations

from test_scan_pack_a import PACK, scan_pack_report


def test_pack_b_acceptance(tmp_path):
    metrics, result = scan_pack_report(PACK.parent / "pack_b", tmp_path)
    assert (metrics["standalone"], metrics["embedded"]) == (3, 4)
    deletions = [i for i in result["items"] if i["kind"] == "tracked_deletion"]
    assert len(deletions) == 1
    assert deletions[0]["detail"] == 'Deleted text " Compound 9 was observed as a byproduct in 9% yield.7" contains 9.'
