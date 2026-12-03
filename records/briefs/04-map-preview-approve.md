# Brief 04 · `decide`, `map`, `preview`, `approve` (M3)

Builds on brief 03. Read `tasks/plan.md` ("How an edit travels", "Rules that hold throughout", "M3") again first. Same environment and rules of engagement as brief 03: `.venv39\Scripts\python.exe`, code runs on 3.9 and 3.12, standard library + lxml + rdkit only at run time, no Word, no ChemDraw, no commits, lead's files untouched.

## Deliverable

```
renumber-compounds/scripts/
  renumber.py          add: decide, map, preview, approve; extend status
  rc/labels.py         add collapse()
  rc/decisions.py      decisions and effective status
  rc/mapping.py        mapping table, validation, register
  rc/plan.py           the edit plan (what apply will do) and its hash
  rc/preview.py        preview.html, changes.csv, changes.md
  rc/approval.py       approval record, staleness
tests/
  test_mapping.py  test_collapse.py  test_decisions.py  test_plan.py  test_preview_approve.py
```

All state lives in the workspace as JSON written by `rc/store.py` (sorted keys, UTF-8, `\n` line ends, trailing newline), so a hash of the file bytes is stable.

## Decisions (`decide`)

Every occurrence has an **effective status**:

| class from scan | no decision | decision |
|---|---|---|
| `reference` | `edit` (by rule) | may be overridden to `exclude` or `manual` |
| `protected` | `exclude` (by rule) | may be overridden to `edit` |
| `uncertain` | `unresolved` | `edit`, `exclude` or `manual` |

`manual` means: the scripts will not touch it, the author repairs it by hand afterwards, and the verification report lists it. Every item (scan `items`) is `open` until decided `manual` or `not-relevant`.

```
renumber.py decide ID [ID ...] --as edit|exclude|manual|not-relevant --reason TEXT --by agent|author
renumber.py decide --where KEY=VALUE[,KEY=VALUE...] --as ... --reason ... --by ...
renumber.py decide ID --clear
```

- `--where` keys: `class`, `rule`, `label` (matches `text` or any member), `file`, `story`, `flag`, `kind` (items). It selects occurrences (or items when `kind` is given) and prints what it selected. A selection of more than 25 needs `--yes`.
- `--reason` and `--by` are required. `not-relevant` is only for items; `edit`/`exclude` only for occurrences.
- An `edit` decision on an occurrence with flag `tracked_insert`, `field_result`, `comment`, `hidden` or `locked` is refused: those can only be `exclude` or `manual` in release 1. Say so in the refusal.
- `decisions.json`: `{"schema": 1, "occurrences": {"o0007": {"decision", "reason", "by", "at"}}, "items": {"i002": {...}}}`.
- Any change to decisions voids an existing approval (see Approval).
- Decisions refer to ids of the current `occurrences.json`. If `scan` is run again, decisions whose occurrence no longer matches (same file, where, start, end, text) are dropped and reported; matching ones are kept by re-keying. Put this in `rc/decisions.py` and call it from `scan`.

## Mapping (`map`)

```
renumber.py map --set OLD=NEW [OLD=NEW ...]      add or replace rows
renumber.py map --swap A B                        swap two numbers with all their letters: 7 <-> 12 gives 7a->12a, 7b->12b, 12a->7a ...
renumber.py map --from FILE                       CSV (old,new) or JSON {"old": "new"}
renumber.py map --propose appearance [--file F]   draft: number compounds in order of first appearance (see below)
renumber.py map --remove OLD [OLD ...]  |  --clear  |  --show
```

- `mapping.json`: `{"schema": 1, "version": n, "rows": [{"old": "7a", "new": "12a"}], "note": ""}`; version increases on every change. Rows with old == new are dropped.
- The mapping is a relabelling of the whole label universe: labels without a row keep their label. Validation, each failure a refusal that names the labels involved (exit 2, nothing written):
  - every `old` is in `labels.universe`;
  - every `new` is a single label by the grammar;
  - no two different labels end on the same label: two rows with the same `new`, or a `new` equal to an existing label that is not itself remapped. ("7a -> 12a collides with 12a, which keeps its label. Add a row for 12a.")
- All replacements are computed against the original labels in one step. A swap never passes through a temporary label and is never applied twice.
- `--swap A B`: A and B are numbers with optional prefix (`7`, `12`, `S3`). Every universe label with number A gets number B with the same letter, and the reverse.
- `--propose appearance`: walk the occurrences with effective status `edit` of one DOCX (`--file`, default: the first DOCX in the manifest) in document order (body order; tables and notes where they are anchored if you can, else after the body). The first new number goes to the first compound number met, and so on; all letters of a number move together and keep their letters; prefixed series (S1…) are numbered separately within their prefix. Labels never met in that file keep their relative order after the ones met. Print the proposed table and write it only with `--write`.
- **Register** (`register.json`): one row per label in the universe, `{"id": "K001", "label": "7a", "new_label": "12a" or null, "smiles": "..." or null, "occurrences": n}`. Ids are assigned once, in natural label order, and never change afterwards for that workspace; `scan` keeps the ids of labels it has seen before. `smiles` comes from the drawing structure linked to the label.

## `collapse()` and how a range is rewritten

For a range occurrence: expand to members, map each member, then render with `collapse(new_members, like=original_token)`:

1. Sort by `natural_key`.
2. If all members form one consecutive run (same prefix and number with consecutive letters, or same prefix, no letters, consecutive numbers) and there are at least two: write a range in the style of the original token: `7a–c` -> `4a–c`; `12a–12c` -> `4a–4c`; `7–9` -> `4–6`; `S1–S9` -> `S4–S12`; `S1–9` -> `S4–12`. Same dash character as the original.
3. Otherwise write a list: runs of three or more consecutive members collapse as in 2, the rest are single; join with `, ` and a final ` and ` (no serial comma): `4a, 4c and 9b`; `4a–c and 9`.

The result is a list of parts `{"text": ..., "label": true|false}` (`label` false for `, ` and ` and `; the dash inside a range is part of the label text). Writers will keep the token's own formatting on label parts and remove bold on the others.

Unit-test with exact expected strings, including: two-way swap; three-way cycle; full lettered series swap; `7a–c` -> `4a, 4c and 9b`; `7a–c` -> `4a–c`; `7–9` with one unmapped member; a range whose members become unsorted; `12a–12c` style kept; hyphen-minus kept.

## Plan (`rc/plan.py`)

`build_plan(workspace)` computes, from `manifest.json`, `occurrences.json`, `decisions.json` and `mapping.json`:

```json
{"schema": 1,
 "inputs": {"manifest_sha256": "...", "occurrences_sha256": "...", "decisions_sha256": "...", "mapping_sha256": "..."},
 "sources": [{"file", "sha256"}],
 "edits": [{"occurrence": "o0012", "file", "where", "context", "start", "end",
            "old": "7a–c", "new": "12a–c", "new_parts": [{"text": "12a–c", "label": true}],
            "members_old": ["7a","7b","7c"], "members_new": ["12a","12b","12c"], "note": ""}],
 "kept": 123,
 "manual": [{"id", "what": "occurrence"|"item", "file", "where", "detail", "reason"}],
 "unresolved": [{"id", "what", "file", "where", "detail"}],
 "per_label": [{"id": "K007", "old": "7a", "new": "12a", "edits": {"manuscript.docx": 9, "si.docx": 4}}],
 "plan_sha256": "sha256 over the canonical JSON of everything above"}
```

- An edit exists for every occurrence with effective status `edit` whose rendered new text differs from the old text. `note` says `range became a list` when that happens.
- Edits within one passage are listed in order; they never overlap. If two occurrences overlap (should not happen), refuse.
- `unresolved` = occurrences with status `unresolved` and items still `open`.
- The plan is a pure function of its inputs: same inputs, same bytes.

## `preview`

Writes `plan.json`, `preview.html`, `changes.csv`, `changes.md` into the workspace. Refuses when there is no mapping. It does not refuse when things are unresolved; it shows them at the top.

`preview.html` is one self-contained file (inline CSS, no script needed, no external resource), readable when printed. Plain, sober layout. In this order:

1. Title, date, the workspace path, and a status line: "Ready to approve" or "Not ready: N unresolved references, M open items".
2. **Unresolved** (if any): each with file, location in words ("manuscript.docx, body, paragraph 18" / "Table 2, row 3, column 2" / "footnote 1" / "Scheme in si.docx, object 2"), the sentence with the token highlighted, why the rules could not decide, and the exact command to decide it.
3. **Mapping**: a table old label -> new label for every changed label, with the structure drawn (RDKit `rdMolDraw2D.MolDraw2DSVG`, small, inline SVG) when a SMILES is known, and the number of edits per file. Unchanged labels listed in one line below.
4. **Edits**, grouped by file in document order: location in words, then the context with the old token struck through and the new one beside it, bold where the label is bold. Long contexts are trimmed to about 80 characters either side of the token. Ranges that became lists carry their note.
5. **Left for the author** (`manual` occurrences and items) with their repair sentences.
6. **Not changed on purpose**: a count per rule of protected tokens, and a collapsed list (`<details>`) of every `exclude` decided by the agent or author with its reason.
7. Source files with size and the first 12 characters of their SHA-256, and the plan hash.

Escape all text taken from documents. `changes.csv`: `file,location,old,new,context` (UTF-8 with BOM so Excel opens it). `changes.md`: the same as a table.

## `approve`

```
renumber.py approve --by "NAME" --statement "the author's own words"
```

Refuses (exit 2, reasons listed, nothing written) when: there is no `plan.json`; the plan rebuilt from the current files differs from `plan.json` (preview is stale: run `preview` again); anything is unresolved; any source file's SHA-256 differs from the manifest (the paper changed after the scan: scan again); the plan has zero edits.

Writes `approval.json`: `{"schema": 1, "plan_sha256", "inputs", "sources", "approved_by", "statement", "at"}`.

**Staleness.** `decide`, `map` and `scan` each move an existing `approval.json` to `approval.void.json` (adding `"voided_by": "decide"` and the time) and say so on stdout. `rc/approval.py` exposes `check(workspace) -> (ok, reasons)` which `apply` (next brief) will call: approval present, its `plan_sha256` equals the plan rebuilt now, sources unchanged.

## `status`

One screen: files and whether their hashes still match; counts by class and effective status; open items; mapping version and number of rows; whether a preview exists and is current; whether an approval exists and is valid; what the next step is.

## Tests

Use Pack A through `scan` (copy the build to a temp folder; the fixture's `cdx_cache`) and small synthetic workspaces. Required cases, each asserting exact output:

- the M3 pass conditions in `tasks/plan.md`, one test each;
- `map --swap 7 12` on Pack A: all of 7a–c and 12a–c exchange; the plan's edits for range tokens read `12a–c` and `7a–c`; counts per label equal the number of `c`/`cp` answer-key entries for that label (ranges counted per member);
- `map --set 7a=4a 7b=4c 7c=9b ...` (with the rows needed to avoid collisions) turns `7a–c` into the three-part list;
- collision refused, with both labels named;
- an occurrence left `unresolved` blocks `approve` and is named; deciding it makes `approve` pass after a new `preview`;
- after approval, a new `decide` voids it; `approval.check` then fails with a reason;
- touching a source file (append a byte to a copy) makes `approve` and `approval.check` refuse;
- `preview.html` contains no `http://`/`https://` reference other than inside quoted document text, and parses as HTML/XML-ish with lxml.html without errors that lose content;
- determinism: two `preview` runs give the same `plan.json` bytes.

Report as in brief 03.
