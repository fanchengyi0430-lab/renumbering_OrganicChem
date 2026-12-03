# Release record · renumber-compounds, release 1

December 3, 2026

## Status

**Both release checks are passed: the synthetic check, and the real-paper check on the author's proofreading.**

On December 3 the author proofread the two trial revisions of real papers and named no problem. Two limits go with that pass. The numbering tables were trial tables chosen by the lead; the author has not yet renumbered a paper for a real revision. And neither real paper holds a ChemDraw drawing embedded in Word as an editable object, so that route has run on synthetic papers only.

The repository is public since December 3, 2026. It was checked first ([M5](M5.md#check-of-the-repository-before-it-is-made-public)), its packs were rebuilt so that no file names a person or a personal folder, and it was published as a single commit in a new repository ([M5, last part](M5.md#packs-rebuilt-without-a-name-or-a-personal-path--december-3-2026)).

Settled by the author: Pack D is the holdout, Pack C is a regression pack, the license is MIT, and on December 3 the author approved the fresh-agent run themself.

## Milestones

| | Result | Record |
|---|---|---|
| M1 · Native editing | Passed by automation. The author's own double-click check is open (A1). | [M1](M1.md) |
| M2 · Find the references | Passed on Packs A and B | [M2](M2.md) |
| M3 · Preview the mapping | Passed | [M3](M3.md) |
| M4 · Produce and verify a revision | Passed on Pack A; nine seeded blockers stop; Pack B complete | [M4](M4.md) |
| M5 · Package and release check | **Synthetic check passed.** Holdout C failed once and was fixed; holdout D passed and was accepted; C passes as a regression pack; the fresh-agent run ended in a verified revision after the author's own approval. **Real-paper check passed:** two verified trial revisions, proofread by the author on December 3. | [M5](M5.md) |

## What was tested

| Pack | What it is | Result on the final code |
|---|---|---|
| A | A clean miniature paper: manuscript, SI, four drawings | 63 edits for the swap 7 ↔ 12; `verify` complete; independent checker pass. Repeated on the rebuilt pack: 17 of 17 checks. |
| B | The same paper as a messy coauthored draft | 66 edits, 5 places left for the author; `verify` complete. Repeated on the rebuilt pack with the same decisions: the same result. |
| Blockers | Nine variants of Pack A, each with one seeded fault | each stops at the stated command and names its cause |
| C | First holdout, now a regression pack | holdout run on earlier code: 1 missed reference, 8 false references. On the final code and the rebuilt pack, scanned again on December 3: none missed, none false. |
| D | Second holdout, accepted by the author | 259 of 259 references found, none missed, no lookalike edited; 102 edits; `verify` complete; independent checker pass. Run once, on the first build and before the rules added from the real papers; not scanned since. The rebuilt pack has the same answer key and the same text. |
| Real SI | One supporting information file from the group, 78 MB, 283 pictures, no ChemDraw object | 90 references by rule, 46 asked about, none missed, no lookalike edited; trial mapping of 43 edits; `verify` complete; independent comparison finds only the mapped labels changed; proofread by the author. Kept outside the repository. |
| Real manuscript | A manuscript draft in Word and the ChemDraw file with its figures (134 structures) | first scan missed 13 plain labels in the scope figure; fixed. Then 64 references by rule, 3 asked about, no lookalike edited; trial mapping of 43 edits in both files; `verify` complete; independent comparisons find only the mapped labels changed; proofread by the author. Kept outside the repository. |

Counts of edited, protected, missed, agent-resolved and author-resolved occurrences: [M5, Counts](M5.md#counts). Defects: [M4](M4.md#defects-found-by-the-leads-run-and-their-fixes) and [M5](M5.md#defects-found-at-m5).

## Builds

| | |
|---|---|
| Windows | 11 Home, 10.0.26300 |
| Word | 16.0.20625 |
| ChemDraw | 23.1.1.3 |
| Python | 3.12 (lead's runs), 3.9 (builder's tests) |
| Packages | lxml 6.2.1, olefile 0.47, rdkit 2026.9.3, pywin32 312 |
| Tests | 266 passed, 1 skipped, on both Pythons |

## Hashes

The packs in the repository are the builds of December 3 ([why they were rebuilt](M5.md#packs-rebuilt-without-a-name-or-a-personal-path--december-3-2026)).

| | SHA-256 |
|---|---|
| Pack A manifest | `504ca5965fbaf259736c4e786ec6aa8d0b3ec932f645532c535772922ffb046e` |
| Pack B manifest | `c19ecdea6477f24505faececfe96488c80d0723430b84aefccd4c293c1eca1dd` |
| Pack C manifest | `39163ff3012f26efb181e5f740c99c7054f7ca970a9eae1f886859f4e9b3bf4e` |
| Pack D manifest | `ab673bd328401c0ee00d100a8da789ecaf6548615100abcad18e885adc453505` |
| Pack D manifest of the first build, on which the holdout run was made | `1fedc12c56ed84bbdbb121dafd4b8d2c431e7d6df0de34e276dc05b3bc705c9a` |
| Pack A plan of the recorded run, 7 ↔ 12 | `21fa527dfa5619f3b7881febdb5c2f5a1a7ccc6a5ee1d6b38ba77f587da6cc6d` |
| Pack B plan of the recorded run, 7 ↔ 12 | `b7e7fffd2a71f7fc6621e804c96b9934efcbfbde574dc6b158a1c68f23685b8a` |
| Pack D plan of the holdout run, 3 ↔ 6 and 4 ↔ 10 | `4418e960df0b6ef863470c235cbc620d1aafe3f900fc84c99c70b911ec16787e` |
| Each file of the skill folder | [m5/skill_manifest.sha256](m5/skill_manifest.sha256) |

A plan's hash covers the folder it was made in and the time of each decision, so another run of the same pack has another hash.

## The skill folder

`renumber-compounds/`: `SKILL.md`, `LICENSE` (MIT), `requirements.txt`, `scripts/renumber.py` with the package `scripts/rc/`, and `references/` (setup, walkthrough, blockers, Word and ChemDraw notes, third-party credits). It runs from any location and imports nothing from this repository or from the chemdraw-skill toolkit.

## Known limits

Listed in [M5](M5.md#limits-to-state-with-the-release) and [M4](M4.md#limits).
