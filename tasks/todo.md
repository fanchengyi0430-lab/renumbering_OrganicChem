# Compound renumbering · Build checklist

[Milestones and pass/fail conditions](plan.md) · [Project vision](../README.md)

Ordered work items. Each names a code area and the check that closes it. The next milestone opens when the preceding test record passes. S means roughly one or two files and M means three to five. Every box starts open.

## How the work is run

- **Lead (Claude).** Writes the brief for each item, the fixture specifications and the answer keys. Reviews each result against the plan and writes the milestone record.
- **Builder (Codex).** Implements each item from its brief (`records/briefs/`). Its sandbox can run the Python 3.9 environment `.venv39` and so tests its own pure-Python code. It cannot start Word or ChemDraw. The lead writes the two modules that drive them (`rc/chemdraw_bridge.py`, `rc/word_bridge.py`) and runs everything that needs the applications.
- **Holdout author.** A separate session that has not seen the reader's code writes the Pack C specification.
- **Author (Chengyi).** Approves at each milestone gate and decides anything the plan marks as returning to the author.

Answer keys are written before the code they test. The lead runs the checks. A builder's report that a check passed is not the record.

### M0 · Setup

- [x] **S · repository** — Initialize git, add the folder layout from the plan and a Python 3.12 environment with pinned dependencies, including `cdxml_toolkit`. Confirm Python can start Word and ChemDraw and close them again (`tests/smoke_com.py`, passed 2026-12-02). A license file is still to add.

### M1 · Native editing

- [x] **S · fixture spec** — Write the Pack A specification and answer key: every compound, every reference, every protected lookalike (`fixtures/pack_a/spec.yaml`).
- [x] **M · Pack A builder** — Generate the manuscript, supplement, four drawings and five embedded drawings by script (`fixtures/pack_a/build.py`). Compared against the answer key by `tests/check_pack_a.py`: pass, 2026-12-02.
- [x] **M · round-trip trial** — Swap **7a** with **12a** and **4** with **6** by each embedded-drawing route (`tests/m1_trial.py`, brief 02). Close both applications, reopen, export the proof, activate each object. The lead checks each route's output with `tests/check_pack_a.py --swap`.
- [x] **S · M1 record** — `records/M1.md`: the automation route passed, the package route failed. Technical notes in `renumber-compounds/references/word-chemdraw-notes.md`.
- [ ] **S · author's check** — The author double-clicks a scheme in `records/m1/automation/manuscript.docx` and confirms it opens in ChemDraw with the new labels. Then the M1 gate.

### M2 · Inventory

- [x] **M · Word reader** — Find labels across formatting runs and every text location. Report fields, tracked changes and protected text (`rc/docx_reader.py`, brief 03).
- [x] **M · drawing reader** — List labels in standalone and embedded drawings, with the nearest structure. Report pictures and linked objects (`rc/cdxml_reader.py`, `rc/chemdraw_bridge.py`). Thumbnails were dropped: the preview draws each structure from its SMILES instead.
- [x] **S · classifier rules** — Sort candidates into reference, lookalike or uncertain (`rc/classify.py`). Pack A: 131 of 131 found, 0 of 152 lookalikes marked, 98.5% classified before review (`tests/keycheck.py`).
- [x] **M · Pack B** — Specify and build the coauthored draft and its key (`fixtures/pack_b/`, brief 05). `scan` matches its key.
- [x] **S · SKILL.md, first draft** — The linking workflow: what the agent decides, what it asks, how it records a reason (`renumber-compounds/SKILL.md`). Record: `records/M2.md`.

### M3 · Mapping

- [x] **S · mapping** — Test simultaneous swaps, cycles, scopes, series, collisions and range expansion against exact expected tables (`rc/mapping.py`, `rc/labels.py`, brief 04).
- [x] **M · preview and approval** — Build the HTML preview and change list. Resolve an uncertain item and confirm the earlier approval is void. Record: `records/M3.md`.

### M4 · Revision

- [x] **M · writers** — Apply the approved plan to staged copies (`rc/apply.py`, `rc/docx_writer.py`, `rc/cdxml_writer.py`, `rc/word_bridge.py`; briefs 06a, 06). A lock, an interruption and a changed source each stop `apply`; the originals are intact and a retry yields one revision.
- [x] **M · verifier** — Reopen, compare and render (`rc/verify*.py`, checks V1–V11). A stale preview, a clipped label and a damaged field code each block completion.
- [x] **S · blocker variants** — Nine seeded variants of Pack A (`fixtures/blockers/spec.yaml`, `tests/test_blockers.py`, `tests/m4_native.py`). Record: `records/M4.md`. Lead's run with Word and ChemDraw: 17 of 17 checks, 2026-12-02.

### M5 · Release

- [x] **S · packaging** — Skill folder with `requirements.txt`, `queue`, the references and the walkthrough (`renumber-compounds/references/walkthrough.md`). Installed as a standalone folder for the fresh-agent run.
- [x] **S · fresh-agent run** — From a one-line request on Pack A to a verified revision. The agent stopped at the approval; the author entered it on December 3. Independent checker: pass. Record: `records/m5/fresh_agent_result.md`.
- [x] **M · holdout** — Pack C, run once: failed (1 missed reference, 8 false references). Rules amended (brief 07). Pack D, a second holdout, run once: none missed, none wrongly edited, verified revision. The author accepted D and made C a regression pack; C now passes. Record: `records/M5.md`.
- [x] **S · license and team** — MIT (`LICENSE`), team as in the Agentic DFT repository.
- [x] **S · release record** — `records/RELEASE.md` and `records/M5.md` hold the counts, defects, builds and M1–M5 results. The synthetic check is passed.
- [x] **S · real paper** — Two real papers scanned, findings fixed and turned into tests (`tests/test_real_paper_patterns.py`), two trial revisions verified and checked independently. The author proofread both on December 3 and named no problem. The mappings were the lead's trials; a ChemDraw drawing embedded in Word has not been met in a real paper.
- [x] **S · check before going public** — History and tracked files searched for the real papers, personal data and secrets; a clean copy passes the tests. Record: `records/M5.md`, last part. The packs were rebuilt without a name or a personal path, and the author made the repository public on December 3 from a single commit.
