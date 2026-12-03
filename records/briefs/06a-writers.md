# Brief 06a · The two file writers (first half of M4)

Read `AGENTS.md`. Environment as before: `.venv39\Scripts\python.exe`, code runs on 3.9 and 3.12, standard library + lxml only for these two modules, no Word, no ChemDraw, no commits. `fixtures/pack_c/` is the holdout: do not open it.

**Another Codex job is working in this repository right now** on `rc/scan.py`, `rc/classify.py`, `rc/labels.py`, `rc/store.py`, `renumber.py`, and new modules `rc/decisions.py`, `rc/mapping.py`, `rc/plan.py`, `rc/preview.py`, `rc/approval.py`, plus tests for those. Do not edit any of those files, and do not edit `rc/docx_reader.py` or `rc/cdxml_reader.py` either (you may import and call them; they may gain small changes while you work). If a reader lacks something you need, put a helper in your own module and say so in the report.

## Your files

```
renumber-compounds/scripts/rc/docx_writer.py
renumber-compounds/scripts/rc/cdxml_writer.py
tests/test_docx_writer.py
tests/test_cdxml_writer.py
```

Use a pytest temp root under `records/scratch/` as the earlier job did (`PYTEST_DEBUG_TEMPROOT`), and run only your own two test files.

## Input: edits

Both writers take a list of edits for one file. An edit is a dict as the plan (next brief) will produce it:

```json
{"occurrence": "o0012",
 "file": "manuscript.docx",
 "where": {"kind": "docx", "part": "word/document.xml", "story": "body", "para": 17, "twin_para": null},
 "context": "full visible text of the passage as scanned",
 "start": 113, "end": 117,
 "old": "7a–c",
 "new": "4a, 4c and 9b",
 "new_parts": [{"text": "4a", "label": true}, {"text": ", ", "label": false}, {"text": "4c", "label": true},
               {"text": " and ", "label": false}, {"text": "9b", "label": true}]}
```

`where` is exactly what `scan` writes for an occurrence (see `records/scratch/scanA/.renumber/occurrences.json` for real examples of `docx` and `cdxml` occurrences; run `renumber.py scan` on a copy of `fixtures/pack_a/build` with `--cdx-cache fixtures/pack_a/build/cdx_cache --no-chemdraw` to make a fresh one). For CDXML: `{"kind": "cdxml", "text_id": "1043", "role": "caption"}`. Edits with `where.kind == "embedded"` are not yours: refuse them with a clear error.

## `rc/docx_writer.py`

`write_docx(source: Path, edits: list, target: Path) -> dict`

- Never writes `source`. Refuses if `target` exists or equals `source`.
- Reads the source with `docx_reader`. For every edit: the passage text must equal `context` and `context[start:end] == old`; otherwise raise `WriteRefused` naming the file, the passage and what differs (the file is not what was scanned). Check all edits before changing anything.
- Edits in one passage are applied from right to left, using the reader's map from characters to text nodes. They must not overlap (refuse if they do).
- A token may span several text nodes and several runs (a coauthor's edit splits "12a" into "12" + "a"):
  - **one part**: the new text replaces the token's share of the first text node; the token's characters are removed from the other nodes. The first run's formatting applies.
  - **several parts** (a range that became a list): split runs so the token stands alone in its own run(s), then replace them by one run per part. A label part is a clone of the token's first run (same `w:rPr`). A separator part is a clone with bold switched off: remove `w:b` and `w:bCs` from its `w:rPr`, and, when the token's bold came from a style rather than from direct formatting, add `<w:b w:val="0"/><w:bCs w:val="0"/>`.
- A run left with no text and no other content is removed. Everything else between runs stays where it is: bookmarks (Pack A wraps every tagged span in `SpanNNNN` bookmarks), `w:proofErr`, comment ranges, field characters.
- `xml:space="preserve"` on any `w:t` whose text starts or ends with a space.
- Text box twins: when `where.twin_para` is a number, apply the same edit to that paragraph too; refuse if its visible text differs from the passage's.
- Never touched: `w:instrText`, `w:delText`, anything inside `w:del`, any part without an edit.
- Refuse an edit whose occurrence sits inside a tracked insertion or a field result (the plan should never contain one; this is the last guard). The reader's flags tell you.
- The output zip: same entry order as the source; parts without edits are copied as the same bytes with the same compression method; edited parts are serialised with the declaration `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>` and no pretty-printing. Namespace prefixes and `mc:Ignorable` on the root must survive (lxml keeps them if you parse and serialise the whole part; check it in a test).
- Returns `{"file": name, "edits": n, "parts_changed": [...], "sha256": of the target}`.

## `rc/cdxml_writer.py`

`write_cdxml(source: Path, edits: list, target: Path) -> dict`

- Edits the file as bytes/text, not by parsing and re-serialising: every byte outside the edited `<s …>…</s>` contents must be identical to the source (ChemDraw writes one attribute per line and a DOCTYPE; a re-serialised file would differ everywhere). Keep the file's encoding and line endings.
- Locate the `<t …>` element whose `id` attribute equals `where.text_id` and that is not an atom label (not inside an `<n>`). Its text is the concatenation of its `<s>` runs after XML unescaping; it must equal `context`, else `WriteRefused`.
- Map each edit's span onto the `<s>` runs. The new text (all parts joined; drawings keep one style for a rewritten range) replaces the token's share of the first run it touches; the token's characters are removed from later runs. An `<s>` run left empty stays as an empty element (do not delete elements).
- Escape as ChemDraw does: `&amp;`, `&lt;`, `&gt;`, `&quot;` and `&apos;` in text; leave non-ASCII characters as they are in the file's encoding.
- Edits in one text object are applied right to left; overlapping edits are refused.
- Returns `{"file": name, "edits": n, "sha256": of the target}`.

## Tests

`test_docx_writer.py` (build small DOCX packages by hand with zipfile, and also use copies of `fixtures/pack_a/build/manuscript.docx` and `fixtures/pack_b/build/manuscript.docx`, `si.docx`):

- a one-run token; a token split over two and over three runs (Pack B: `12a` → `12`+`a`, `7a–c` → `7a`+`–`+`c`, `7b` with a `proofErr` between); after writing, re-read with `docx_reader`: passage text is exactly the expected string, the new token is bold, neighbours unchanged;
- shorter and longer replacements; two edits in one paragraph; a swap in one paragraph (`7a`→`12a` and `12a`→`7a`) gives the swapped sentence, not a double replacement;
- several parts: `7a–c` → `4a, 4c and 9b`: five runs, bold exactly on the three labels, also when the bold came from a character style (`Strong`);
- footnote, endnote, table cell, text box with twin (Pack B has all of these: B07 text box, B11 endnote);
- refusals: changed context; overlapping edits; edit inside a tracked insertion (Pack B B05) and inside a field result (B09); target exists;
- byte checks: every zip entry without an edit has identical bytes and compression method; entry order unchanged; `source` hash unchanged;
- bookmarks around an edited span survive (count `w:bookmarkStart`/`End` before and after);
- the edited part still declares every namespace prefix it uses and the output re-opens with zipfile and lxml without error.

`test_cdxml_writer.py` (copies of `fixtures/pack_a/build/scheme2.cdxml`, `scheme3.cdxml`, `scheme1.cdxml`):

- `7a` → `12a` and `12a` → `7a` in scheme2 (caption `12a, 91%` has two style runs: only the label changes); `4` → `6` in `(S)-4`;
- a longer replacement with an en dash and one with `&` in it;
- every byte outside the edited run contents identical (compare by splitting both files at the edited spans);
- re-read with `cdxml_reader`: text objects are the expected ones, structures (SMILES) unchanged;
- refusals: wrong context, unknown `text_id`, embedded edit.

## Report

Write `records/scratch/06a-report.md`: files written, final pytest output for your two test files, anything in this brief you could not do or chose to do differently and why, and anything you needed from the readers that was missing.
