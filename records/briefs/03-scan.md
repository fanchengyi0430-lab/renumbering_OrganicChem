# Brief 03 · `scan`: readers, label grammar, classifier (M2)

Read `AGENTS.md`, `tasks/plan.md` (sections "How an edit travels", "Rules", "M2") and `renumber-compounds/references/word-chemdraw-notes.md` first.

## What changed since your last turn

- You can now run Python: `.venv39\Scripts\python.exe` (3.9.10, with lxml, PyYAML, rdkit, olefile, python-docx, pytest). Use it to test everything you write in this brief. The release runs on Python 3.12, so the code must run on both: start each module with `from __future__ import annotations`, no `match`, no `X | Y` at runtime, no 3.10+ stdlib.
- You can read `fixtures/pack_a/build/` (built Pack A and `answer_key.json`).
- You still cannot start Word or ChemDraw. Nothing in this brief needs them. Do not try.
- The lead wrote `renumber-compounds/scripts/rc/chemdraw_bridge.py`. It is the only module that talks to ChemDraw. Use it, do not edit it. `cdx_to_cdxml(blobs, cache_dirs, write_cache)` returns CDXML text and reads from a cache keyed by SHA-256 of the CDX bytes. `fixtures/pack_a/build/cdx_cache/` already holds the CDXML for all five embedded drawings of Pack A, so your tests never need ChemDraw.

## Deliverable

The first command of the skill, `scan`, plus its tests.

```
renumber-compounds/scripts/
  renumber.py            command line entry point (argparse). This brief: `scan` and `status`.
  rc/__init__.py         exists
  rc/chemdraw_bridge.py  exists, the lead's
  rc/labels.py           label grammar: tokens, ranges, natural sort
  rc/docx_reader.py      DOCX package -> passages with per-character run map
  rc/cdxml_reader.py     CDXML text -> text objects, structures, nearest structure
  rc/classify.py         fixed rules: reference / protected / uncertain
  rc/scan.py             orchestration, embedded drawings, blockers, duplicate labels
  rc/store.py            the .renumber workspace: paths, JSON read/write, hashing
tests/
  test_labels.py  test_docx_reader.py  test_cdxml_reader.py  test_classify.py
  test_scan_pack_a.py    acceptance test against the answer key (below)
```

Dependencies allowed at run time: standard library, lxml, olefile, rdkit. Not python-docx, not `cdxml_toolkit`, not PyYAML (tests may use PyYAML). Keep modules small and plain; later briefs add `map`, `preview`, `approve`, `apply`, `verify` on top of the same data model, and writers will reuse the readers' character map to edit text. Design the readers so a writer can find the exact XML nodes again.

### Command

```
python renumber.py scan PATH [PATH ...] [--workspace DIR] [--cdx-cache DIR] [--no-chemdraw]
python renumber.py status [--workspace DIR]
```

- PATH is a file or a folder (not recursive beyond one level is fine; skip `~$*`, the workspace and any folder named `renumbered*`). Accepted: `.docx`, `.cdxml`. A `.cdx`, `.doc`, `.pdf`, `.pptx` in a scanned folder is not read; it becomes an item (see Items).
- Workspace default: `.renumber/` inside the common parent folder of the inputs.
- Sources are opened read-only. Nothing is ever written next to them except the workspace.
- Output: `manifest.json` and `occurrences.json` in the workspace, and a short plain summary on stdout (counts per file and class, number of items, the path of the outputs). Exit code 0 when the scan completed, 2 on a refusal (unreadable file, not a DOCX, and so on) with the reason on stderr.
- `--cdx-cache DIR` adds a read-only cache folder for the bridge (also env `RENUMBER_CDX_CACHE`). The workspace's own `cache/cdx/` is the write cache.
- `--no-chemdraw`, or a `BridgeUnavailable`: embedded drawings that are not in a cache are not read; each becomes an item of kind `embedded_unreadable`.

### manifest.json

```json
{"schema": 1, "created": "2026-12-02T20:15:00", "tool": {"name": "renumber-compounds", "version": "0.1.0"},
 "root": "C:/abs/common/parent",
 "files": [{"file": "manuscript.docx", "kind": "docx", "sha256": "...", "size": 123456}]}
```
`file` is the path relative to `root`, forward slashes.

### occurrences.json

```json
{"schema": 1,
 "manifest_sha256": "sha256 of manifest.json bytes",
 "labels": {"from_drawings": ["1","2","3","4"], "from_text": ["9"], "universe": ["1","2","3","4","9"]},
 "occurrences": [ ... ],
 "drawings": [ ... ],
 "items": [ ... ]}
```

An occurrence is one candidate token:

```json
{"id": "o0001",
 "file": "manuscript.docx",
 "where": {"kind": "docx", "part": "word/document.xml", "story": "body", "para": 17,
           "table": 1, "row": 2, "col": 3, "note": "1"},
 "context": "full visible text of the paragraph or drawing text object",
 "start": 113, "end": 117, "text": "7a–c",
 "members": ["7a", "7b", "7c"],
 "format": {"bold": true, "italic": false, "superscript": false, "subscript": false, "mixed": false},
 "flags": [],
 "class": "reference", "rule": "R1", "reason": "bold, and a drawn structure carries each label",
 "structure": null}
```

- `where.kind` is `docx`, `cdxml` or `embedded`.
  - `docx`: `story` is one of `body`, `table`, `footnote`, `endnote`, `header`, `footer`, `textbox`, `comment`. `para` is the 0-based index of the `w:p` among all `w:p` descendants of that part in document order (this is the address a writer will use; text-box paragraphs count too). For `table`: 1-based `table` (top-level tables of that part in order), `row`, `col` (grid position; nested tables may report the outer cell). For notes: `note` is the note id as a string.
  - `cdxml`: `{"kind": "cdxml", "text_id": "id attribute of the <t>", "role": "caption" | "text"}`.
  - `embedded`: `{"kind": "embedded", "host_part": "word/document.xml", "object": 2, "ole_part": "word/embeddings/oleObject2.bin", "cdx_sha256": "...", "text_id": "...", "role": ...}`; `file` is the DOCX. `object` is the 1-based position of that OLE object among all `w:object` elements of the host part in document order.
- `members` is empty for a single label, and the expanded list for a range.
- `format.mixed` is true when the token's characters do not share one bold value; then `bold` is false.
- `flags` (docx): `tracked_insert`, `field_result`, `hidden`, `comment`, `locked` (content control with a lock), `prefixed` (stereo or other prefix glued on with a hyphen, see rules), `suffixed`.
- `structure` (drawings only): `{"fragment_id": "12", "smiles": "canonical SMILES", "distance": 6.2}` for the nearest structure of a caption, else null.

`drawings`: one entry per drawing read (standalone file or embedded object): `{"file", "where" (without text_id), "structures": [{"fragment_id", "smiles", "label": "7a" or null, "caption": "7a, 91%" or null}], "texts": n}`.

`items` are things the author must know about that are not label tokens. Each: `{"id": "i001", "kind", "file", "where" (as far as known), "detail": "one sentence saying what was found", "repair": "one sentence saying what the author can do"}`. Kinds:

| kind | when |
|---|---|
| `picture` | an inline or floating picture in a DOCX that is not the preview of an OLE object. Any compound numbers inside it cannot be read or changed. |
| `linked_object` | an OLE object with `Type="Link"`, or a linked image (`r:link`). |
| `unknown_object` | an embedded OLE object whose ProgID does not start with `ChemDraw`, or whose data has no CDX. Equation objects (`Equation.*`) are ignored, not reported. |
| `floating_object` | a ChemDraw OLE object that is not inline (inside `w:drawing/wp:anchor` or a VML shape with `position:absolute`). Listed and read if possible, but release 1 edits inline objects only. |
| `embedded_unreadable` | see `--no-chemdraw`. |
| `unsupported_file` | `.cdx`, `.doc`, `.pdf`, `.pptx` and similar found in a scanned folder. For `.cdx` the repair is "open in ChemDraw, save as CDXML, scan again". |
| `tracked_deletion` | deleted (tracked) text that contains a token which would be a candidate. Quote it. |
| `tracked_changes` | one per DOCX that has any tracked insertion or deletion at all, with counts. |
| `protected_document` | `word/settings.xml` has an enforced `w:documentProtection`. |
| `duplicate_label` | the same label is attached to two different structures (different canonical SMILES) anywhere in the scanned drawings. |
| `two_labels_one_structure` | the same canonical SMILES carries two different labels. |
| `unparsed_label` | bold text that looks like a label with something the grammar does not cover: `7′`, `7·HCl`, `7a,b`, `7a/b`, `7-d3`. Quote it with its paragraph. |
| `open_in_word` | a `~$name.docx` owner file sits beside a scanned DOCX: it is probably open in Word and may have unsaved changes. |

## Readers

### DOCX (`docx_reader.py`), zipfile + lxml only

- Parts read: `word/document.xml`, `footnotes.xml`, `endnotes.xml`, every header and footer part referenced from the document relationships, `comments.xml`. Find them through `[Content_Types].xml` / relationships, not by guessing names.
- A passage is one `w:p`. Its visible text is built from, in order: `w:t` text; `w:tab` -> `\t`; `w:br`, `w:cr` -> `\n`; `w:noBreakHyphen` -> U+2011; `w:softHyphen` -> nothing. Not part of the text: `w:delText`, `w:instrText`, note reference marks, the content of any text box anchored in the paragraph (those paragraphs are their own passages, story `textbox`), drawings and objects.
- Text boxes: Word stores them twice, in `mc:AlternateContent/mc:Choice` (`wps:txbx/w:txbxContent`) and in `mc:Fallback` (`v:textbox/w:txbxContent`). Read the Choice copy as passages. Still count the Fallback paragraphs in `para` numbering (document order of all `w:p`), and record on each Choice passage the `para` index of its Fallback twin (`"twin_para": n`, in `where`) when there is one, so the writer can change both.
- Every character of a passage maps back to its XML: keep, per passage, a list of segments `(start, end, run element, text node element, offset in that node)` plus the resolved formatting and flags of that run. Tokens that span runs (a coauthor's edit splits "12a" into "12" + "a") must be found; tokenise the passage text, not the runs.
- Formatting per run: bold, italic, superscript/subscript (`w:vertAlign`), hidden (`w:vanish`). Resolve bold and italic through direct run properties, then the run's character style chain, then the paragraph style chain, then document defaults; the nearest explicit setting wins; `w:b w:val="0"`/`false` means off. Ignore `w:bCs`.
- Tracked changes: runs inside `w:ins` or `w:moveTo` carry flag `tracked_insert`. Text inside `w:del`/`w:moveFrom` is not visible text; collect it per paragraph for the `tracked_deletion` item.
- Fields: handle `w:fldSimple` and complex fields (`w:fldChar` begin/separate/end, which may span runs and paragraphs and nest). Text between `separate` and `end` is a field result: visible text, flag `field_result`, and record the field instruction (first word, e.g. `PAGE`, `REF`, `SEQ`) in the run info. Field instructions are never text.
- Tables: for the classifier, expose for each cell passage the text of the header cell of its column (row 1 of that table).
- Also expose, per paragraph: style id and style name, whether it is a heading (style name starts with "heading" or "Title", case-insensitive), and whether every non-space visible character is bold.
- Objects: list every `w:object` (ProgID, `Type`, relationship target, inline or not, the picture part used as its preview) and every picture (`w:drawing` with `pic:pic`, or `w:pict` with `v:imagedata` that is not inside a `w:object`), with the paragraph index.

### CDXML (`cdxml_reader.py`), lxml (+ rdkit for SMILES)

- Input is CDXML text (standalone file content or what the bridge returns). Parse with `resolve_entities=False, load_dtd=False, no_network=True`.
- Text objects: every `<t>` that is not an atom label (not a descendant of `<n>`). Text is the concatenation of its `<s>` runs; per run `face` (bit 1 = bold, bit 2 = italic; superscript bit 32, subscript bit 16; `face="96"` is ChemDraw's "formula" style and is not bold). Keep run boundaries and the `<s>` elements so a writer can edit them. Keep the `<t>` `id`, position `p` and `BoundingBox`.
- Structures: every top-level `<fragment>` (not nested inside a `<n>`), with its `id`, `BoundingBox` and canonical SMILES. Get SMILES with RDKit (`Chem.MolsFromCDXML`); look at how RDKit reports fragments and find a reliable way to tie each molecule to its fragment id (for example by converting one fragment at a time in a minimal CDXML wrapper built from the original header). If RDKit cannot read a fragment, record `smiles: null` and say so in the drawing entry; do not crash.
- Nearest structure for a text object: prefer the fragment directly above it (horizontal overlap with the text's centre, text top at or below fragment bottom, smallest gap); otherwise the nearest by bounding-box distance. `role` is `caption` when a structure is within 30 points, else `text`. Record the distance.
- Open `fixtures/pack_a/build/*.cdxml` and the cached embedded ones to see real ChemDraw 23 output. Do not assume attributes that are not there.

## Label grammar (`labels.py`)

- single label: optional prefix of 1 to 3 uppercase letters, then a number 1 to 999 with no leading zero, then at most one lowercase letter: `7`, `12a`, `S3`, `L1`, `TS2`.
- range: `7a–c`, `7–9`, `12a–12c`, `S1–S9`, `S1–9`. Dash is en dash U+2013, hyphen-minus, U+2011 or U+2012, with no spaces. Expansion: `7a–c` -> 7a, 7b, 7c; `7–9` -> 7, 8, 9; `12a–12c` -> 12a, 12b, 12c. A range that cannot be expanded cleanly (`7a–9c`, descending, different prefixes) is still a candidate with `members: []` and flag `unparsed_range`, class `uncertain`.
- A token is whole: the characters directly before and after it are not letters or digits. Also not a token: a number that is part of a decimal (`7.26`, `1.0`) or of a thousands group.
- Provide `natural_key(label)` for sorting (prefix, number, letter) and `expand(token)`; `collapse(labels)` comes in a later brief.
- A lowercase letter directly after the number followed by more letters is not a label (`2H`, `3rd`), which the whole-token rule already gives.

## Classifier (`classify.py`)

Order of work in `scan.py`: read every drawing first and classify drawing tokens; build the label set; then classify text tokens.

**Protecting rules.** They apply to drawing text and document text alike, bold or not, first match wins, and a protected token never enters the label set. Give each a short id and a reason sentence.

- P1 superscript or subscript formatting (citation, formula index).
- P2 followed by a unit or counting word, with or without a space or no-break space: `%`, `‰`, `h`, `min`, `s`, `d`, `°C`, `K`, `mg`, `g`, `kg`, `μg`, `mL`, `μL`, `L`, `mmol`, `μmol`, `mol`, `mol %`, `mol%`, `wt %`, `equiv`, `eq`, `equiv.`, `ppm`, `Hz`, `MHz`, `nm`, `μm`, `mm`, `cm`, `Å`, `M`, `mM`, `μM`, `N`, `atm`, `bar`, `psi`, `W`, `V`, `kcal`, `kJ`, `×`, `x` (as in `3 x 10 mL`), `step(s)`, `times`, `fold`, `-fold`, `-membered`, `cycles`, `runs`, `examples`, `days`, `hours`, `minutes`, `weeks`. The unit must end at a non-letter. Single-letter units (`h`, `s`, `d`, `g`, `L`, `M`, `N`, `K`, `W`, `V`, `x`) only count when a space or no-break space separates them from the number and the token is not bold.
- P3 preceded by a locator word: Scheme(s), Table(s), Figure(s), Fig., Figs., Chart(s), Equation(s), eq, eqs, entry, entries, ref, refs, reference(s), Section(s), page(s), p., pp., step(s), Method, Procedure, Part, Chapter, run(s), cycle, lane, peak, position, Note(s), and continuation inside such a list (`Tables 1 and 2`, `entries 1–3`, `Schemes 1, 2 and 4`). The locator also protects a prefixed number (`Scheme S1`, `Figure S12`, `Table S3`).
- P4 chemical-name locant: followed by a hyphen and a letter (`2-propanol`, `4-Methoxybiphenyl`), or part of a comma-separated locant group that ends in hyphen plus letter (`1,4-dioxane`, `2,4,6-trimethyl`), or sits between hyphens inside a name (`hex-2-ene`).
- P5 formula index: directly preceded by `)` or `]` with no space (`Pd(PPh3)4`, `(OAc)2`).
- P6 reference list: the paragraph lies under a heading named References, Notes, References and Notes, Bibliography, Literature (until the next heading), or the paragraph itself looks like a citation entry (starts with `(n)`, `[n]` or `n.` and contains a year 19xx/20xx). Everything in it is protected.
- P7 preceded by a quantity sign or symbol: `=`, `<`, `>`, `≤`, `≥`, `~`, `≈`, `±`, `δ`, `pH`, `m/z`, `ca.`, `J`, `×`.
- P8 table column: the token is not bold and the header cell of its column matches entry, no., #, yield, time, temp, T, mass, amount, equiv, loading, conv., ee, er, dr, ratio, or contains `(%)`, `(h)`, `(mg)`, `(°C)`, `(mol %)` and similar bracketed units.
- P9 list number at the start of a paragraph: `1.`, `(1)`, `1)` followed by a space, not bold.
- P10 field result of a `PAGE`, `NUMPAGES`, `SEQ`, `TOC`, `PAGEREF` or `DATE` field.

**Drawings.** After the protecting rules, a token in a drawing text object is a `reference` (rule D1) when it is bold and the text object is a caption (a structure is near), or (D2) when the text object, after removing an optional stereo prefix such as `(S)-`, `(R)-`, `(±)-`, `(+)-`, `(−)-`, `rac-`, `ent-`, consists of the token alone or the token followed by `,` or `(`. Then the label, or each member of a range, joins `labels.from_drawings` and the caption's structure is linked to it. Any other surviving token in a drawing is `uncertain` (D3).

**Text.** After the protecting rules:

- "Bold" means the token is bold and its paragraph is not entirely bold (in an all-bold paragraph or heading, bold says nothing). 
- `labels.from_text` = single labels and range members of bold surviving tokens in document text.
- R1 `reference`: bold, and the label (every member, for a range) is in `from_drawings`.
- R2 `reference`: bold, and no drawing at all was read in this scan (nothing to check against).
- U1 `uncertain`: bold, but at least one drawing was read and the label (or a member) has no structure. Say which member.
- U2 `uncertain`: not bold, the label (every member) is in the universe (`from_drawings` ∪ `from_text`). The reason must say what was seen, and note a cue when there is one: preceded by compound(s), product(s), intermediate(s), substrate(s), ligand, catalyst, complex, or inside parentheses right after a word (`Biphenyl (9)`).
- Not bold and not in the universe: not a candidate. Do not list it.
- Flags override R1/R2: a token with `tracked_insert`, `field_result` (other than P10), `hidden`, `comment`, `locked`, `prefixed` or `suffixed` that would be a reference becomes `uncertain` (U3) and the reason names the flag. `prefixed`: glued to a stereo or name prefix by a hyphen (`(S)-4`, `ent-7`, `rac-3`); in document text this is U3, in a drawing caption D2 applies. `suffixed`: directly followed by `′`, `'`, `·`, `•`, `*`, `+` or `-d` + digit.
- A token never becomes `reference` by any rule not listed here. When in doubt it is `uncertain`. Protected is only for the listed rules.

The rules must be general. Do not key anything to Pack A's sentences, compound numbers or file names. Pack B and a holdout pack written by someone else will be scanned with the same code.

## Acceptance test (`tests/test_scan_pack_a.py`)

Run `scan` on a temporary copy of `fixtures/pack_a/build/{manuscript.docx, si.docx, *.cdxml}` with the fixture's `cdx_cache`, then compare with `fixtures/pack_a/build/answer_key.json`. Key entries have `kind` `c` or `cp` (intended references) or `p`, `pb`, `ps` (protected lookalikes); see `fixtures/pack_a/spec.yaml` for what each means. The spec and key are the lead's: do not edit them. If you think the key is wrong, say so in your report and leave the test failing.

Matching: key entry and occurrence refer to the same token when the file matches, the passage text equals `context`, `start`/`end` are equal, and, for table cells, table/row/column agree; where the same context occurs several times outside tables, compare counts. For drawings, the key lists each standalone drawing once; `embedded_copies` says which embedded objects are copies of it (document order: manuscript M-E1, M-E2, M-E3; si S-E1, S-E2). The same entries must be found in the standalone file and in each embedded copy.

Hard assertions:
1. Every `c` and `cp` entry has exactly one matching occurrence, with class `reference` or `uncertain`, and the right `members` for ranges.
2. No occurrence whose span overlaps a `p`, `pb` or `ps` entry's span is `reference`.
3. No occurrence is `reference` unless it matches a `c` or `cp` entry.
4. Every drawing structure carries the label the spec gives (compare canonical SMILES of the linked fragment with a component of the compound's SMILES), and there is no `duplicate_label` or `two_labels_one_structure` item.
5. The source files are byte-identical after the scan (hash before and after), and all five embedded drawings were read.
6. Scanning twice gives identical `occurrences.json`.

Reported by the test (print, and write `records/scratch/scan_pack_a_metrics.json`), not asserted: share of `c`/`cp` entries classed `reference`; share of `p`/`pb`/`ps` entries with no overlapping occurrence or only `protected` ones; the list of every entry that ended as `uncertain`, with its rule.

Also write small unit tests with hand-made inputs (build tiny DOCX packages in the test with zipfile; python-docx is allowed in tests only): a label split across three runs; a tracked insertion and a tracked deletion; a complex field with a result; a text box with Choice and Fallback copies; bold through a character style and through a paragraph style; an all-bold heading; a footnote; a nested table; each protecting rule with one positive and one near-miss; range expansion; a duplicate label across two CDXML drawings.

## Rules of engagement

- Do not edit: `fixtures/**/spec.yaml`, `fixtures/pack_a/build/**`, `chemdraw-skill-main/**`, `rc/chemdraw_bridge.py`, `tests/check_pack_a.py`, `tests/m1_trial.py`, anything in `tasks/` or `records/` except `records/scratch/`.
- Do not commit. Do not change git configuration. Do not install packages.
- Run `.venv39\Scripts\python.exe -m pytest tests -q -k "not m1 and not smoke and not check_pack"` (or name your test files) before you finish and paste the last lines of its output in your report.
- Report: files written, test output, the metrics, every place the key and your scan disagree and why, every rule you added or changed relative to this brief and why, and anything you could not do. A failing test with a stated reason is a useful result; loosening an assertion to get a pass is not.
