# Compound renumbering · Engineering outline

**Revision 2 for release 1 · December 2, 2026**  
[Project vision](../README.md) · [Build checklist](todo.md)

## The release test in one sentence

An author should be able to ask their agent to exchange two compound series in a finished paper, approve one preview and open a complete set of editable files in which every intended reference follows the correct structure.

## What changed from the first draft

| Decision | First draft | This revision |
|---|---|---|
| Form | A Windows app with a review screen and a drag-to-reorder table | A skill: instructions plus local scripts run by the author's own agent. Review happens in chat and in one preview file. |
| Test material | 12 complete and 8 blocked packages | Three synthetic packs and a set of seeded blockers. One real paper from our group follows. |
| Release bar | Includes a paired timing study with six chemists | Correctness only: no missed reference, no unintended edit, no lost editable drawing. The timing study moves to a later evaluation. |
| Journal export | `structures.csv` with names and SMILES | Deferred. It needs checked names and adds a second product to verify. |
| Structure matching | Part of verification and export | Verification still compares structures before and after. Matching the same structure across drawings is a suggestion for the author. |

## Release 1 scope

**Edited by the scripts**

- Body text, tables, captions, text boxes, headers, footers, footnotes and endnotes in DOCX.
- Text labels in standalone CDXML schemes.
- Text labels in ChemDraw objects embedded in Word. M1 proved the edit on the tested builds by driving Word and ChemDraw through automation ([M1 record](../records/M1.md)).
- Numbered compounds, lettered series, lists (**7a**, **7b** and **9**) and ranges (**7a–c**, **7–9**). A prefixed series such as **S1–S9** has its own numbering scope.

**Reported with a location and a repair instruction**

- A scheme pasted as a picture, a linked image, or a PDF-only supplement.
- A reference inside a tracked change, a field result or protected text.
- Binary `.cdx` files, unless M1 shows that conversion through ChemDraw loses nothing.
- Labels the first release does not parse, such as *ent*-**7**, **7**·HCl or **7′**.
- A label attached to two different structures, or one structure carrying two labels the author has not confirmed.

**Out of scope**

- Moving experimental sections or spectra into the new numerical order.
- Renaming files, LaTeX sources, macOS, Word for the web.
- Writing the edits as tracked changes. The change list serves that purpose in release 1.

Platform: Windows, desktop Word and ChemDraw. The development machine has Microsoft 365 Word 16.0.20625 and ChemDraw 23.1.1. M1 records these as the first tested builds. Reading and editing DOCX text and standalone CDXML needs neither application. Embedded drawings and the PDF proof need both.

## What the skill contains

```
renumber-compounds/        the installable skill
  SKILL.md                 what the agent reads: the workflow, the rules, how to ask the author
  scripts/renumber.py      one entry point: scan, map, preview, approve, apply, verify
  scripts/…                readers, mapping, writers, verifier
  references/              label grammar, known blockers, tested application builds
fixtures/                  synthetic packs with answer keys
tests/
```

Working files go in a `.renumber/` folder beside the paper. Each revision goes in its own new folder. The originals are opened read-only.

## How an edit travels

| Step | Who acts | What happens | Record it produces |
|---|---|---|---|
| `scan` | Script | Hash the selected files. List every candidate label in Word text and in drawings, with its location and surroundings. Sort candidates into compound reference, protected lookalike, or uncertain, using fixed rules. | Source manifest, occurrence list, drawing thumbnails |
| Link | Agent, then author | The agent reads each uncertain item in context and proposes a decision with a reason. Whatever it cannot settle goes to the author with the sentence or row quoted. | Decisions marked edit, exclude or unresolved, each with a reason and who decided |
| `map` | Agent drafts, script checks | The agent turns the author's instruction into a full old-to-new table. The script expands ranges, rejects two labels landing on one destination and resolves every replacement against the original snapshot, so a swap never double-replaces. | Compound register with stable IDs, versioned mapping table |
| `preview` | Script | Build one self-contained HTML file: every edit with old and new context, every blocked item, counts per compound. | `preview.html`, change list |
| `approve` | Author, through the agent | Record the approval against the source hashes, mapping and decisions. | Approval record |
| `apply` | Script | Refuse if any hash, mapping row or decision differs from the approval. Write revised copies to a staging folder and move them into place only when all are written. | Revised DOCX and CDXML |
| `verify` | Script | Reopen the saved copies with the reader, compare against the approved plan, open in Word, render the proof and compare the drawings. | Verification report, PDF proof, release status |

## Rules that hold throughout

- **The agent proposes and explains. Scripts write.** `SKILL.md` tells the agent never to edit the paper's files directly. A skill cannot physically prevent that, so `verify` checks the output against the source hashes and the approved plan and reports anything it did not expect.
- **An unresolved reference blocks `approve`.** The author either decides it or marks it for manual repair.
- **Only `verify` can call a revision complete.** A clean file comparison does not make up for a drawing that no longer opens in ChemDraw.
- **A refusal states its reason,** so the agent fixes the cause and does not work around the check.
- **The register outlives the revision.** A later renumbering of the same paper starts from the stored IDs and skips most of the linking.

## Test material

All fixtures are synthetic and safe to publish. Each has an answer key written before the code that reads it.

- **Pack A, the miniature paper.** A manuscript, a supplement, three standalone schemes and at least two embedded drawings. Clean formatting. Used from M1 onward.
- **Pack B, the coauthored draft.** The same paper after a coauthor has been through it: labels split across formatting runs, tracked changes, a text box, a footnote, a table, a cross-reference field, a scheme pasted as a picture and a `.cdx` file.
- **Pack C, the holdout.** Written to the fixture specification by a session that has not seen the reader's code. Opened once, at M5.
- **Blockers.** Variants of Pack A, each seeded with one fault: a number inside a flattened picture, a locked file, a source edited after preview, a tracked change over a target, a duplicate label on two structures, an interrupted write.

Across the three packs: at least 100 intended references and 100 protected lookalikes. The lookalikes include citation [7], Figure 7, Table 7, atom C7, 7.00 ppm, 7 mg, 7 h, 7%, 7 equiv and J = 7 Hz.

## Milestones and acceptance tests

Each milestone depends on the previous one. Thresholds are proposed targets. A missing check leaves the milestone open.

### M1 · Prove that the drawings survive a real edit

**Deliverable.** Pack A, built by script so it can be regenerated. A throwaway script that swaps **7a** and **12a** in four places: manuscript text, supplement text, one standalone scheme and one drawing embedded in Word. A written result that names the chosen route for embedded drawings and the application builds.

Two routes for the embedded drawing are tried. One edits the stored drawing inside the document package and regenerates the preview picture, using the toolkit's object replacement. The other drives Word and ChemDraw through their automation interfaces, so ChemDraw itself rewrites the object and its preview. The package route is tried first because the code exists. The one that passes is kept.

Pack A contains embedded drawings made two ways: some pasted by Word and ChemDraw themselves, as an author would, and some written by the toolkit. The trial must pass on the pasted ones. Passing only on objects the toolkit wrote would test the toolkit against itself.

**Pass.** After both applications close and reopen, the text, the picture Word displays, the PDF proof and the underlying drawing all show the swap. Double-clicking the object opens an editable drawing. Every structure is unchanged atom for atom, including charges, isotopes and stereochemical marks. The source hashes match the starting manifest.

**Fail.** A stale preview, an object converted to a picture, a lost stereochemical mark, a repair prompt or a double replacement. If neither route passes, embedded drawings become reported items in release 1 and the scope decision returns to the author before M2 starts.

### M2 · Find the references in an ordinary coauthored draft

**Deliverable.** `scan`, producing the occurrence list for Packs A and B, and the first draft of `SKILL.md` covering how the agent handles uncertain items.

**Pass.** Against the answer keys, every intended reference is either classified correctly by the rules or queued as uncertain with its location. None is missing. In “compound 7 gave 7% yield,” only the compound reference is eligible. Every protected lookalike stays protected. Pasted pictures, linked images, tracked changes, fields and unrecognized objects appear in the list as possible blockers. The duplicate label on two drawings is queued.

**Fail.** A missed reference, an unlisted object, a measurement marked for editing, or an ambiguous match accepted silently.

**Measured, not gating.** The share of intended references classified correctly before any agent or author review. Target 90%.

### M3 · Preview the entire mapping

**Deliverable.** `map`, `preview` and `approve`.

**Pass.** A two-way swap, a three-way cycle and a full lettered series agree with expected tables. A range is expanded before mapping. If **7a–c** becomes **4a**, **4c** and **9b**, the preview shows that explicit list. If it becomes **4a**, **4b** and **4c**, it shows **4a–c**. Two labels landing on one destination within a scope is rejected. A new decision rebuilds the preview and voids an earlier approval.

**Fail.** A range gains or loses a compound, a destination collides, or an unresolved reference reaches an approved plan.

### M4 · Produce and verify an editable revision

**Deliverable.** `apply` and `verify`. A revision folder containing the revised DOCX and CDXML files, a PDF proof, the mapping, the change list and the verification report.

**Pass.** A second read of the saved files matches the approved plan: every approved occurrence carries its new label, and every other occurrence, protected lookalike, field code and unaffected object is unchanged. Structures match the originals. Word opens each document without a repair prompt. The picture Word shows for each edited drawing matches the drawing stored behind it. A longer label that is clipped or overlaps a structure is reported. Running `apply` twice yields one complete revision.

**Fail.** A source that changed after preview is written anyway, an output file is missing, a label is clipped unreported or a structure changes. Each seeded blocker must stop completion, name its cause and leave the originals intact.

### M5 · Package the skill and run the release check

**Deliverable.** The installable skill folder, a short walk-through on Pack A, and a test record listing application builds, source hashes, expected edits, blocked cases and defects.

**Pass, synthetic.**

- A fresh agent session given only the installed skill and Pack A completes a series swap from a one-line request, asks the author only about the seeded uncertain cases and ends with a verified revision.
- Packs A, B and C each reopen with every expected edit, no unintended edit and no lost editable drawing. Every blocker variant names its seeded cause and produces no completed revision.
- The test record counts edited, protected, missed, agent-resolved and author-resolved occurrences separately.

**Pass, real paper.** One manuscript and supplement from our own group, renumbered and proofread by its author. Every miss or false edit becomes a fixture. The README states which of the two checks has passed.

**Fail.** Any missed target, unrelated edit, false completion or damaged file holds the release. Failing cases are kept as regression tests.

**Later evaluation.** Paired timing with several chemists, manual against assisted, once the skill is stable.

## Engineering starting points

The ChemDraw and Office layer starts from the MIT-licensed [chemdraw-skill](https://github.com/ZiChenWang114514/chemdraw-skill) toolkit, `cdxml_toolkit` 0.7.0a3. It already converts CDX and CDXML through ChemDraw, renders drawings, lists the ChemDraw objects inside a Word package and replaces a selected object together with its preview picture. M1 tests those functions on our fixtures before we rely on them. Whether release 1 depends on the toolkit or carries a small attributed copy of the parts it uses is decided at M5.

The Integrated Notebook's dry run and stale-save check are the model for preview and approval. The BrennanGroup example shows stable IDs driving labels from one table for ChemDraw and LaTeX. It asks authors to tag drawings from the start. We need to recover the links from an untagged draft. The first technical risk is that Word keeps each embedded drawing twice, as ChemDraw data and as the picture it displays, and both must change together. [Notebook workflow](https://github.com/fanchengyi0430-lab/IntegratedELN_OrganicChem#work-with-an-ai-agent) · [Compound relabeling example](https://github.com/BrennanGroup/compound-relabelling) · [Word text locations](https://learn.microsoft.com/en-us/office/vba/api/word.storyranges) · [Word embedded objects](https://learn.microsoft.com/en-us/office/vba/api/word.oleformat)
