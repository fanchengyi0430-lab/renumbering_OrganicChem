# Brief 04a · Amendments to `scan` after the lead's review of brief 03

The lead ran your tests on Python 3.12 (same result as yours) and compared the scans of Pack A and Pack B with `tests/keycheck.py`, the lead's comparator. Pack A: 131 of 131 intended references found, 0 of 152 lookalikes marked as reference, no hard failure. Do these four things before starting brief 04.

## 1. Footnote convention: settled in the comparator, not in the reader

Your reader is right (reference marks are not text; the tab after a footnote's own mark is). The key counts differently. `tests/keycheck.py` accepts both conventions. Do not change the reader or the key.

- Replace the matching logic in `tests/test_scan_pack_a.py` with calls to `keycheck.compare(pack_dir, occurrences_path)` and assert `report["hard_failures"] == {}`. Keep your other assertions (hashes unchanged, determinism, structures linked, all embedded drawings read) and keep writing the metrics file, now from `report["metrics"]` and `report["uncertain"]`.
- Add `tests/test_scan_pack_b.py`: the same for `fixtures/pack_b` (files: `manuscript.docx`, `si.docx`, `*.cdxml`, `scheme1.cdx`; cache `fixtures/pack_b/build/cdx_cache`). Its key has `expect_class`, `expect_flags`, a kind `u` and expected `items`; `keycheck` checks them all. Read `fixtures/pack_b/spec.yaml` to see what each mutation is. Do not edit `tests/keycheck.py`; if you think it is wrong, say so in the report.
- `fixtures/pack_c/` is the holdout. Do not open it.

## 2. Table cells: when bold counts

Fourteen bold labels in compound columns ended as uncertain because a cell that holds only the label is an "all-bold paragraph". Refine the rule; keep it general:

- The "all-bold paragraph says nothing" rule does not apply to a table cell whose visible text is only the token (optionally in parentheses or with trailing punctuation). For such a cell:
  - if every non-empty cell of its row is entirely bold and the row has at least three cells, bold says nothing: treat the token as not bold;
  - else the token keeps its bold.
- Column header check for a table-cell token (any cell, not only single-token cells), using the existing protective-header list:
  - not bold (or bold that says nothing) and protective header: `protected`, P8 (as now);
  - bold and protective header: `uncertain`, new rule U4, reason names the header ("bold number in a column headed 'yield (%)'"). Never `reference`, never `protected`;
  - otherwise the normal rules R1, R2, U1, U2 apply.
- A header cell itself (row 1) is ordinary text: the normal rules apply to it.

Add unit tests: compound column with bold labels (reference); the same table with one all-bold row (uncertain for the compound cells, protected or uncertain for the others, never reference for entry and yield cells); bold number under a "yield (%)" header (U4); plain number under "entry" (P8).

## 3. Tracked deletions: one item per deletion, quoting it

Pack B produced three `tracked_deletion` items for one deleted sentence, each quoting only the token. Emit one item per paragraph that has deleted text containing a candidate token. `detail` quotes the deleted text (joined across runs, trimmed to 200 characters, ellipsis if cut) and names the tokens found in it: `Deleted text " Compound 9 was observed as a byproduct in 9% yield.7" contains 9.`

## 4. Do not list tokens that are neither bold nor in the label universe

The Pack A scan lists 82 plain tokens whose label is not in the universe (`87` in "87%", `80` in "80 °C"). The brief said not to list them. Compute the universe first, as now, then drop every occurrence whose token is not bold and whose label (any member, for a range) is not in the universe. Bold tokens are always listed. Add to `occurrences.json` a root field `"not_listed": {"plain_numbers_outside_universe": n}` so the count is still on record.

Run the whole test suite afterwards and include the new Pack A and Pack B metrics in your report.
