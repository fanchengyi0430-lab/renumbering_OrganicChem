# Brief 06 · `apply` and `verify` (M4, second half)

Builds on briefs 03 and 04. Read `tasks/plan.md` ("How an edit travels", "Rules that hold throughout", "M4") again. Same environment and rules of engagement: `.venv39\Scripts\python.exe`, runs on 3.9 and 3.12, standard library + lxml + olefile + rdkit at run time, no commits, lead's files untouched.

You cannot start Word or ChemDraw. The lead wrote and tested the two modules that do:

- `rc/chemdraw_bridge.py`: `ole_streams`, `ole_cdx`, `emf_text`, `drawn_key`, `cdx_to_cdxml(blobs, cache_dirs, write_cache)`, `render_text(blobs)`, `BridgeUnavailable`.
- `rc/word_bridge.py`: `edit_embedded(source, target, objects) -> report`, `proof(docx, pdf=None, read_objects=()) -> report`, `WordUnavailable`, `EmbeddedEditError`. Read their docstrings; call them exactly as documented; do not edit them. In your tests replace them with fakes (monkeypatch). The lead runs the real ones.

## Small additions to `scan` needed first

1. Each `drawings[]` entry gains `"text_objects": [{"text_id": "...", "text": "...", "bold_runs": [[start, end], ...]}]`: every non-atom-label text object in document order.
2. Embedded `where` gains `"inline_ordinal"`: the 1-based position of the object among the `w:object` elements of `word/document.xml` that are inline and not inside `w:txbxContent`, in document order; `null` for any other object (floating, in a text box, in a header, footer or note). Occurrences in an object whose `inline_ordinal` is null get the flag `not_editable_object` and follow the flag rule (never `edit`; `exclude` or `manual` only). Add the flag to the list `decide` refuses to `edit`.

## `apply`

```
renumber.py apply [--workspace DIR] [--no-word]
```

1. `approval.check(workspace)`; on failure refuse with the reasons (exit 2). Hash every source again; refuse if one differs from the manifest or cannot be read (name the file and the OS error: a locked file must be named, not skipped).
2. Revision folder: `<root>/renumbered-<first 8 of plan_sha256>/`. If it already exists and holds a `record/revision.json` with the same `plan_sha256`: print "already applied" and exit 0 without writing. If it exists otherwise: refuse.
3. Work in `<workspace>/staging/<first 8>/`. Delete any staging folder left by an earlier, interrupted run first. Write every file there. Only when everything is written, rename the staging folder to the revision folder (one `os.replace`; same volume). An interruption at any point therefore leaves either no revision folder or a complete one, and never touches a source.
4. For each file in the manifest:
   - no edits: copy the bytes;
   - CDXML with edits: `cdxml_writer`;
   - DOCX with text edits only: `docx_writer`;
   - DOCX with edits in embedded drawings: `docx_writer` first to a temporary file inside staging (or a plain copy if there are no text edits), then `word_bridge.edit_embedded(temp, final, objects)`, then delete the temporary file. `objects` is keyed by `inline_ordinal`; `captions` comes from the drawing's `text_objects`; each edit carries the full caption text, the span and the new text (join `new_parts`).
   - With `--no-word`, or on `WordUnavailable`: if the plan has any edit in an embedded drawing, refuse before writing anything: say how many edits need Word and ChemDraw and that the alternative is to decide those occurrences `manual`. An `EmbeddedEditError` aborts the whole apply (staging is removed, reason reported).
5. `record/` inside the revision: `revision.json` (`plan_sha256`, per file: source and revised SHA-256, number of edits, how it was written: `copied` / `text` / `text+embedded` / `embedded` / `cdxml`; tool and Word versions; reports returned by `edit_embedded`; `status: "applied, not verified"`), and copies of `plan.json`, `mapping.json`, `decisions.json`, `changes.csv`, `changes.md`, `preview.html`, `approval.json`.
6. Print where the revision is and that `verify` must be run.

### The writers

`rc/docx_writer.py` (`write_docx(source, edits, target)`) and `rc/cdxml_writer.py` (`write_cdxml(source, edits, target)`) were built under brief 06a (`records/briefs/06a-writers.md`, report in `records/scratch/06a-report.md`). Read both, use the modules as they are, and fix them only where `apply` or `verify` shows a defect; say what you changed.

## `verify`

```
renumber.py verify [--workspace DIR] [--no-word] [--accept-layout "REASON"]
```

Finds the revision of the current approved plan. Runs every check below, never stops at the first failure, writes `record/verification.json` and `record/verification.md` in the revision, prints a summary. Exit 0 only when the status is `complete`.

Status: `complete` when every check passed (accepted layout findings count as passed and are listed with the reason); otherwise `not complete` with each failed or skipped check and its details. A skipped check (no Word, no ChemDraw) makes the revision `not complete`: say which checks could not run.

| id | check |
|---|---|
| V1 sources | every source file still has the SHA-256 in the manifest |
| V2 set | the revision holds every manifest file and `record/revision.json` with the approved `plan_sha256`; no file is missing or extra (apart from `record/` and `proof/`) |
| V3 text | for every DOCX: read source and revised with `docx_reader`. Expected passages = source passages with the plan's edits applied. Compare, story by story (body with tables in order; footnotes; endnotes; headers; footers; text boxes; comments), the full list of visible passage texts. Any difference fails and is shown as passage, expected, found. Compare by story, not by part name or paragraph index: Word may renumber parts when it re-saves. |
| V4 format | at every edit, in the revised passage: label parts are bold exactly when the old token was; separator parts are not bold; superscript/subscript/italic of label parts unchanged |
| V5 fields and changes | per DOCX: the list of field instructions, the tracked-deleted text, the numbers of tracked insertions and deletions, and the visible text of every field result are unchanged |
| V6 objects | per DOCX: the same number of OLE objects and pictures in the same order; every embedded drawing without edits has the same CDX SHA-256 as in the source; every picture not belonging to an edited object has the same bytes |
| V7 drawings | for every drawing with edits (standalone CDXML, and embedded: CDX from the revised package through `cdx_to_cdxml`): text objects = source text objects with edits applied (texts, and the bold spans shifted accordingly); the multiset of canonical SMILES of all structures is unchanged; the multiset of bond `Display` and atom `Charge`/`Isotope` attribute values is unchanged; the label linked to each structure is the mapped label of the one it had. For standalone CDXML also: every byte outside the edited runs is identical |
| V8 pictures | for every edited embedded object: `drawn_key(emf_text(preview part))` equals `drawn_key(render_text([cdx])[0])`, and the same for the `\x03EPRINT` stream when the object has one. Needs ChemDraw: skipped under `--no-word` or `BridgeUnavailable` |
| V9 opens | `word_bridge.proof(revised, pdf=proof/<name>.pdf, read_objects=<ordinals of edited objects>)` for every DOCX: opened, no dialogs, PDF written, and the captions read back from each activated object equal the expected text objects. Needs Word: skipped under `--no-word` |
| V10 layout | for every edited caption in a drawing: its bounding box must not intersect a structure's bounding box or another text object's (shrink boxes by 1 point), and must lie inside the drawing's page. For embedded drawings use the revised CDXML (ChemDraw has recomputed the boxes). For standalone CDXML the stored box is stale: estimate the new width as old width × new length / old length, growing in the direction the caption's justification implies. A finding fails the check unless `--accept-layout` is given; then it passes and the finding and reason are recorded |
| V11 leftovers | no report from `edit_embedded` or `proof` lists a leftover ChemDraw process or a dialog |

After a `complete` verification write `record/register.json`: the register with `label` = the new labels, ids unchanged, and `previous_label`. `scan` on a folder that contains `record/register.json` (a later renumbering of the revision) starts its register from it, keeping ids for labels it recognises.

## Tests

In-process, with fakes for the two bridges where the brief says they need Word or ChemDraw.

- End to end on Pack A without embedded edits: decide the embedded occurrences `manual`, `map --swap 7 12`, preview, approve, apply `--no-word`, verify `--no-word` → status `not complete` only because V8/V9 were skipped; V1–V7, V10 pass; the revised DOCX text read back equals the answer key with the swap applied (compare with the expected texts you derive from `answer_key.json`, not from your own plan).
- End to end with a fake `edit_embedded` that copies the file: verify must fail V7 (drawings unchanged) and say so. This is the "stale drawing" case.
- A range that becomes a list in body text: runs produced, bold on labels only, text exact.
- A token split across three runs; a token in a text box with a twin (hand-made DOCX); a token in a footnote.
- Changed source after approval → apply refuses, names the file, writes nothing.
- Interruption: make the writer raise on the second file → no revision folder, sources intact; run apply again → one complete revision; a third run says "already applied".
- A locked source (open it with an exclusive handle via `msvcrt`/`os.open` flags or simulate `PermissionError` by monkeypatch) → refusal naming the file.
- Damage a field instruction in the revised DOCX by hand → V5 fails. Change one bond's `Display` in a revised CDXML → V7 fails. Lengthen a caption so that it runs into the next structure → V10 fails, and passes with `--accept-layout`.
- Byte checks: unedited zip parts identical; CDXML bytes outside edited runs identical.

Report as in brief 03.

## Changes to `preview` asked by the lead after reading a real one

1. **One block per passage.** The Edits section repeats the same sentence once per token (seven blocks for one paragraph). Show each passage once, with all of its edits marked in place (old struck through, new beside it). Trim only stretches of more than about 160 characters that hold no edit, replacing the middle with an ellipsis. Keep `changes.csv` and `changes.md` at one row per edit.
2. **Unresolved: neutral commands.** The block now suggests `decide … --as edit --reason 'I confirmed this is a compound reference.' --by author`. That puts words in the author's mouth. Show both commands, with the reason and the decider left open:
   `decide o0128 --as edit --reason "…" --by agent|author` and `decide o0128 --as exclude --reason "…" --by agent|author`, and for flagged occurrences only `exclude` and `manual`.
3. In the Edits section mark a new label bold when the token is bold, as the brief asked.

## Blocker variants (`tests/test_blockers.py`)

`fixtures/blockers/spec.yaml` is the lead's specification of the seeded-fault variants and what each must produce. Implement one test per variant that does not need Word or ChemDraw: `flattened_picture`, `tracked_change_over_target`, `duplicate_label`, `stale_source`, `locked_file`, `interrupted_write`, `damaged_field`, `clipped_label`. Leave `stale_preview` to the lead (mark it `skip` with that reason).

- Build each variant in a temp folder from a copy of `fixtures/pack_a/build`. For the three seeds that reuse a Pack B mutation, import the Pack B builder (`fixtures/pack_b/build.py`) and call its function for that single mutation on the copy; if its functions cannot be called on a single mutation, say so and add the smallest wrapper needed in the test file (do not edit the builder).
- Drive the pipeline through the command line entry point exactly as the spec's header describes, apply the `baseline_decisions`, and assert the four pass conditions stated there: it stops at the named command, the output names the seeded cause (every string in `names`), no completed revision exists, every source is byte-identical.
- Variants that need embedded edits to run without Word: decide the embedded occurrences `manual` first (as in the end-to-end test), and say so in the test's docstring.
