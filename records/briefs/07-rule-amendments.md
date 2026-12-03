# Brief 07 · Rule amendments after the holdout run

For the builder (Codex). Read `AGENTS.md` first. Do not open, list or read anything under `fixtures/pack_c/`. Do not commit. Python 3.9 compatible code; run with `.venv39\Scripts\python.exe`. Write your report to `records/scratch/07-report.md`.

## Why

The lead ran the scan once on a paper you have not seen. It surfaced five gaps. Each is described below with new example sentences written for this brief. Fix the rule, not the example. Packs A and B must give exactly the results they give now (`tests/keycheck.py`: no hard failure, the same counts in `records/scratch/scan_pack_a_metrics.json` and `scan_pack_b_metrics.json`).

Files you will touch: `renumber-compounds/scripts/rc/labels.py`, `classify.py`, `scan.py`, the two readers if needed, `plan.py` and `preview.py` for rendering, and tests. Keep every public function's signature unless a change is stated here.

## A · A label followed directly by a superscript or subscript

Text: `the known amine ` + bold `4` + superscript `7` + ` in one step`. The paragraph text reads `...amine 47 in...`, the token finder sees `47`, and the reference to compound 4 is lost without any report. This is a silent miss, the worst kind.

Rule: a token never spans a change in vertical alignment. Find tokens within each maximal stretch of text that has one alignment state (baseline, superscript or subscript). The characters on the other side of an alignment boundary do not count as "letter or digit" neighbours for the token's boundaries.

Expected:

| Text (b = bold, sup = superscript, sub = subscript) | Tokens |
|---|---|
| `amine ` b`4` sup`7` | `4` baseline bold, a candidate like any bold `4`; `7` is P1 |
| b`12a` sup`b` ` was` (a table footnote mark) | `12a` candidate; no token for `b` |
| `K` sub`2` `CO` sub`3` | `2` and `3` are P1 as today |
| `10` sup`−3` ` M` | `10` plain; classified as today for a plain number |
| b`7` b`a` (one label in two runs, same alignment) | one token `7a`, as today |

Apply the same to drawing captions if the CDXML reader has the alignment of each style run (CDXML `face` bits 32 subscript, 64 superscript; 96 is "formula" and is not a boundary).

## B · Name locants before a bracket

`4-(Cyclohexylmethyl)morpholine`, `1-[2-(benzyloxy)ethyl]piperidine`, `2,6-di-tert-butylphenol`. In a bold compound heading in the SI these are bold. P4 protects a number followed by a hyphen and a letter. It does not protect a number followed by a hyphen and `(` or `[`, so the `4` and `1` above were classified R1, a compound reference. That would have edited a chemical name.

Rule: P4 also applies when the hyphen is followed by `(` or `[`. Keep the existing exception for an isotope suffix (`10a-d2`).

Expected, all bold, with compounds 1, 2 and 4 drawn: in `4: 4-(Cyclohexylmethyl)morpholine. From 2 and 1.` the first `4`, the `2` and the final `1` are references; the second `4` is P4. In `13: 1-[2-(Benzyloxy)ethyl]piperidine` the `1` and the inner `2` are P4.

## C · Fewer needless questions

All for tokens that are **not bold** only. A bold token keeps its present classification.

| New rule | Protects | Does not protect |
|---|---|---|
| P11 ratio | a number joined to another number by a colon: `9:1 hexanes/EtOAc`, `>99:1 er`, `98:2` | bold `3a`:`3b` |
| P12 atom position | a number after one element symbol and a hyphen: `H-1`, `C-7`, `N-3` | `ent-9`, `(S)-9`, which stay flagged `prefixed` |
| P2 units, added | `mmHg`, `Torr`, `mbar`, `rpm` | |

## D · Comma shorthand for a lettered family

`3a,b` means 3a and 3b; `3a,b,d` means 3a, 3b and 3d. No space after the comma. Today `3a,b` is reported as an unparsed label, but its first part `3a` is still classified as a reference and would be edited alone.

1. Grammar: `SINGLE` with a letter, followed by one or more `,letter`, is one token whose members are the listed labels. `3a, b` (with a space), `3a,3b` and `1,4-dioxane` are not this form. A thousands number (`1,234`) is still a number.
2. Rendering after mapping (`collapse`, `like` is the original text): if every new member has the same prefix and number and a letter, write `Na,b` with the letters in order. Otherwise write the list the way a broken range is written today (`4a and 9b`), and note it in the preview and change list as "shorthand became a list".
3. Safety net for forms that stay unparsed (`3a/b`, `7′`, `4·HCl`, `10a-d2`): the label inside them must never be class `reference`. It is `uncertain` with flag `suffixed` (`3a/b` is not flagged today; add `/letter` and `,letter` to what sets the flag).

Expected: `only 3a,b are useful` with 3a→10a, 3b→10b gives `10a,b`; with 3a→5, 3b→10b gives `5 and 10b`; with no row for 3a or 3b it is unchanged and counted as kept.

## E · A family number

`aldehydes 3` in bold where the drawings hold 3a, 3b, 3c and 3d but no compound 3. Today it is queued (U1, "no drawing match") with no members, so no mapping can move it.

1. A bold number with no letter, which is not itself a drawn label, when the drawings hold lettered labels with that prefix and number: members are all of those labels. Class `reference`, new rule **R3**, reason "family number: 3a, 3b, 3c and 3d are drawn". The protecting rules run first, as for any token. Flags still force `uncertain` (U3).
2. A plain (not bold) family number is not listed, as for any plain number outside the label universe. State this in your report; it is a known limit.
3. Rendering: write the bare new number N′ only when the new members are exactly all the labels that carry N′ after the whole mapping is applied (the label universe with every row applied). Otherwise write the expanded form the way a broken range is written (`3d and 10a–c`), noted as "family number became a list".

Expected, universe 3a–d and 10a–c:

| Mapping | `aldehydes 3` becomes |
|---|---|
| swap 3 and 10 (3a↔10a, 3b↔10b, 3c↔10c, 3d→10d) | `aldehydes 10` |
| 3a→11a, 3b→11b, 3c→11c, 3d→11d | `aldehydes 11` |
| 3a→10d only (10 already has a–c, so 10 would mean more than the old 3) | `aldehydes 3b–d and 10d` |
| 3d→14 | `aldehydes 3a–c and 14` |
| no row touches 3a–d | unchanged |

`map --swap 3 10` must keep working with unequal families: every 3x goes to 10x and every 10x to 3x.

## Tests

Add tests with exact expected values for every table above (hand-built passages and small DOCX packages, as the existing tests do), and one end-to-end test on a small hand-built DOCX plus CDXML that contains all five constructs: scan, `map`, `preview`, `approve`, `apply --no-word`, `verify --no-word`, then read the revised text back.

Run the whole suite:

```
.venv39\Scripts\python.exe -m pytest tests -q -p no:cacheprovider -k "not m1 and not smoke and not check_pack"
```

## Report

In `records/scratch/07-report.md`: files changed; the final pytest output; for each of A–E the rule as implemented and anything you decided that this brief did not state; Pack A and Pack B metrics before and after; anything you could not do.
