# Brief 05 · Pack B builder

Read `AGENTS.md`, then `fixtures/pack_b/spec.yaml` (the specification and answer key; the lead's, do not edit), `fixtures/pack_a/spec.yaml` (tag meanings) and look at `fixtures/pack_a/build/` (the base files and `answer_key.json`).

Another Codex job is writing `renumber-compounds/scripts/` and `tests/test_*.py` at the same time. Do not read from, write to or depend on those folders. Your files are `fixtures/pack_b/build.py`, `fixtures/pack_b/README.md` and everything under `fixtures/pack_b/build/`.

## Environment

- Run Python with `.venv39\Scripts\python.exe` (3.9; lxml, PyYAML, olefile, python-docx, rdkit, pytest are installed). Code must also run on 3.12.
- You cannot start Word or ChemDraw. This builder needs neither: it edits copies of the built Pack A packages with zipfile and lxml. Do not use python-docx to write the packages; it would rewrite parts you are not asked to touch.

## Deliverable

`fixtures/pack_b/build.py`. Running `.venv39\Scripts\python.exe fixtures\pack_b\build.py` must:

1. Refuse, with a clear message, if `fixtures/pack_a/build/` is missing a file it needs.
2. Recreate `fixtures/pack_b/build/` from scratch: `manuscript.docx`, `si.docx`, `scheme2.cdxml`, `scheme3.cdxml`, `figure1.cdxml`, `scheme1.cdx` (copied from `fixtures/pack_b/assets/scheme1.cdx`), `cdx_cache/` (copied from Pack A's), `answer_key.json`, `manifest.json` (file name, size, SHA-256).
3. Apply every mutation in `spec.yaml` (B01 to B20) to the copies. Never write into `fixtures/pack_a/`.
4. Write `answer_key.json` (format below) and run its own checks (below). Exit 0 only if all checks pass; otherwise print each failed check and exit 1.

The mutations are data in the spec; read them from the spec rather than hard-coding their targets. It is fine for each `what:` kind to have its own function.

### What real Word XML looks like

Make each construct the way Word writes it, so that Word opens the files without a repair prompt. In particular:

- **Split runs**: clone the run (`w:rPr` included) and divide the text. Keep `xml:space="preserve"` where text starts or ends with a space. Pack A wraps tagged spans in bookmarks named `SpanNNNN`; leave the bookmarks where they are.
- **Tracked insertion** (B05): `<w:ins w:id w:author w:date>` around each run; the paragraph mark is marked with `<w:rPr><w:ins .../></w:rPr>` inside `w:pPr`. Ids of tracked changes must be unique in the document.
- **Tracked deletion** (B06): `<w:del w:id w:author w:date>` around the runs, with `w:t` renamed to `w:delText`. If the deletion starts inside a run, split the run first. The citation mark at the end of the sentence is deleted too.
- **Text box** (B07): a paragraph holding a run with `mc:AlternateContent`; `mc:Choice Requires="wps"` has `w:drawing/wp:anchor/…/wps:wsp/wps:txbx/w:txbxContent`, `mc:Fallback` has `w:pict/v:shape/v:textbox/w:txbxContent`. Both copies hold the same paragraph with the same runs. Declare every namespace prefix you use on the root element and keep `mc:Ignorable` consistent. Give `wp:docPr` an id that is unique in the document.
- **Fields** (B08, B09): five runs: `fldChar begin`, `instrText` (with `xml:space="preserve"`), `fldChar separate`, the result run with the original run properties, `fldChar end`. Bookmarks need unique ids; names as given in the spec.
- **Picture** (B10): `w:drawing/wp:inline` with `pic:pic`, the PNG added under `word/media/`, a relationship, and a `png` Default in `[Content_Types].xml` if it is missing. Remove the replaced object's `.bin` and preview parts and their relationships if nothing else uses them.
- **Endnote** (B11): add the endnote to the existing `word/endnotes.xml` (it has the separator entries already) with the next free id; `w:endnoteReference` in a run with the `EndnoteReference` style in the body (add the styles `EndnoteReference` and `EndnoteText` if missing). The endnote's first run is `w:endnoteRef`.
- **Comment** (B12): create `word/comments.xml`, its relationship and content type override; `w:commentRangeStart`/`End` around the anchor word (split the run), and a run with `w:commentReference`.
- **Linked picture** (B17): the relationship has `TargetMode="External"` and the blip uses `r:link`, no `r:embed`.
- **Foreign object** (B18): copy the `w:object` markup of S-E2 with new shape ids, new relationship ids, a new `.bin` part and a new preview part. Patch the `.bin` in place: find the CONTENTS stream's first bytes `VjCD0100` in the compound file and overwrite `VjCD` with `XXXX` (same length; check with olefile afterwards that the file still opens and that CONTENTS no longer starts with `VjCD`).
- **Recaption** (B20): change the text of the caption's `<s>` in the CDXML; leave everything else byte-identical if you can (edit the text, do not re-serialise the whole file if that changes other bytes).

Parts you do not change must stay byte-identical inside the zip (compare CRC or bytes in your checks). Write the zip with `[Content_Types].xml` first, as Word does.

### answer_key.json

Same shape as Pack A's (`entries`, `totals`), plus `items` and `drawings`:

```json
{"pack": "B",
 "entries": [ {"id", "container", "passage", "location", "kind", "text", "members", "start", "end", "context",
               "expect_class": "...", "expect_flags": [...], "mutation": "B04"} ],
 "items": [ {"kind": "picture", "file": "manuscript.docx", "detail_contains": null, "mutation": "B10"} ],
 "drawings": [ {"name": "scheme2", "container": "scheme2.cdxml", "standalone": "scheme2.cdxml",
                "embedded": [{"file": "manuscript.docx", "object": 2}, {"file": "si.docx", "object": 1}]} ],
 "totals": {...}}
```

- Start from Pack A's entries. Entries no mutation touches are copied unchanged (keep their ids).
- `removes:` deletes entries. A mutation that changes a paragraph's visible text (B06, B14) updates `context`, `text`, `start`, `end` of every entry in that paragraph, computed from the built file, not typed by hand.
- New text (B05, B07, B11, B12, B16, B17, B18) adds entries, ids `B05.1`, `B05.2`, …, with `location.story` as the spec says (`body`, `textbox`, `endnote`, `comment`) and `context` = the visible text of that paragraph. New kind `u` is allowed.
- `expect:` in the spec becomes `expect_class` / `expect_flags` on the affected entries; `expect: unchanged` adds nothing. `expect: {story: ...}` only sets the location story.
- `location` for new body paragraphs: `{"story": "body"}` is enough; do not renumber the Pack A locations (block and paragraph numbers of Pack A entries become stale after insertions; add `"stale_location": true` to the key root so a comparator knows to match body text by context).
- Drawing entries: use `container` = the standalone file name when the drawing has one, else `embedded:<name>` (for example `embedded:scheme1`, `embedded:scheme3`). `scheme3.cdxml` gets the B20 entry set; `embedded:scheme3` keeps Pack A's.
- `items`: every `expect_items` entry of the spec, mutation id attached.

### Checks the builder runs on its own output

Independent of the reader being written by the other job: write a small, plain text extractor inside `build.py` (or a helper module next to it) for these checks.

1. Every DOCX is a valid zip; every relationship target that is internal exists; every part has a content type (Default or Override); every XML part parses.
2. For every answer-key entry in a DOCX: the visible text of some paragraph in the stated story equals `context`, and `context[start:end] == text`. Visible text excludes `w:delText` and field instructions, includes field results and tracked insertions.
3. For every answer-key entry in a CDXML file (standalone only): a text object has that text at that span.
4. Completeness rule of Pack A on every new or changed paragraph: no untagged whole token matching a label in use.
5. Parts not named by a mutation are byte-identical to Pack A's.
6. The tracked deletion's text is absent from the paragraph's visible text and present in `w:delText`.
7. Unique ids: `w:id` of bookmarks; of tracked changes; of comments; `wp:docPr/@id`; shape ids in VML.

## Report

Files written; the console output of a full run; the totals (entries per kind, per container); anything in the spec that is ambiguous or that you believe Word will not accept, with your reason; anything you could not do. Do not commit. Do not edit the spec: if it is wrong, stop and say so.
