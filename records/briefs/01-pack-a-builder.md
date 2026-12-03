# Brief 01 · Pack A builder (M1)

Repository root: the folder that holds `AGENTS.md`. Read `AGENTS.md` first and follow it. Background is in `README.md` and `tasks/plan.md` (section M1 and "Test material").

## Goal

Write a script that builds Pack A, a small synthetic paper, from its specification. Pack A is the fixture every later milestone tests against, so it must be regenerable and must match the specification exactly.

The specification and answer key is `fixtures/pack_a/spec.yaml`. Its header comment defines the inline tags. You may not edit it.

## What to produce

1. `fixtures/pack_a/build.py`, run as `.venv\Scripts\python.exe fixtures\pack_a\build.py`. It deletes and recreates `fixtures/pack_a/build/` and writes:
   - `scheme1.cdxml`, `scheme2.cdxml`, `scheme3.cdxml`, `figure1.cdxml`
   - `manuscript.docx`, `si.docx`
   - `answer_key.json`
   - `manifest.json`
   - `proof/manuscript.pdf`, `proof/si.pdf` exported by Word, and `proof/<drawing>.png` for each CDXML, rendered by ChemDraw
2. A short `fixtures/pack_a/README.md`: how to rebuild, what each output is, anything a later reader of these files must know.

Do not start the M1 swap trial. That is the next brief.

## Requirements

**Specification lint.** Before building, enforce the completeness rule in the spec header: with tags removed, no whole token matching a label in use may remain. If any does, print each one with its location and exit non-zero. Do not fix the spec. Report the list.

**Drawings.**
- Draw each structure from its SMILES. Stereo wedges, both ions of the salt and the deuterium label must be real chemistry in the file, not decoration. After writing each CDXML, read it back and confirm that the set of structures matches the spec by canonical isomeric SMILES. Fail the build on a mismatch.
- Each structure has one caption beneath it as its own text object, separate from the structure. Tagged parts follow the tag's formatting (the `{c:...}` part bold, the rest plain). Free `text` entries sit over the reaction arrow.
- Use a normal publication style (ACS Document 1996 if the toolkit offers it). Nothing may overlap.
- ChemDraw itself must be able to open and re-save every CDXML without a warning.

**Word documents.**
- Follow the body order in the spec: paragraphs with the named style, tables, embedded drawings, captions. Header, footer with a real PAGE field, and a real Word footnote where `{fn:N}` appears.
- Formatting: `c` and `pb` bold, `ps` superscript, `cp` and `p` plain. In Pack A each tag is a single formatting run. Do not split a tag across runs.
- The last program to save each DOCX must be Word, and Word must open the final file without a repair prompt.

**Embedded drawings.** Follow the `embedded` table.
- `made_by: applications`: the object must be produced by Word and ChemDraw themselves, as when an author copies a drawing in ChemDraw and pastes it into Word. Clipboard copy and paste under automation is preferred. Word inserting the file as a ChemDraw OLE object is acceptable if paste cannot be automated. Building the object's bytes in Python is not acceptable for these.
- `made_by: toolkit`: use `cdxml_toolkit`'s embedder.
- Every embedded drawing must be an editable ChemDraw OLE object with a preview picture, placed inline at the position the spec gives. After the final save, confirm through Word that each one is an embedded OLE object whose program ID is ChemDraw's, and confirm through the toolkit's inspection that its stored drawing contains the expected structures.

**answer_key.json.** One entry per tag, in document order, for the two documents and the four drawings (the embedded copies share their drawing's entries; say which embedded objects carry them). Each entry: a stable id, container (file or embedded id), where it is (body paragraph index, table row and column, footnote, header or footer, or drawing caption with the compound id), kind (`c`, `cp`, `p`, `pb`, `ps`), the rendered text, the members for a range, and the full rendered text of its paragraph, cell or caption. Include totals per kind and container.

**manifest.json.** SHA-256 of every output file, Word and ChemDraw versions as the applications report them, and for each embedded object the method actually used to create it and the checks it passed.

## Self-check before you report

Run the build twice from scratch. Then confirm, and print the evidence for each:

1. The count of tags in the spec equals the count of entries in `answer_key.json`, per kind.
2. For each DOCX, the text read back from the saved file (body, tables, footnotes, header, footer) contains every answer-key entry's rendered text in order, with the stated formatting.
3. Each DOCX holds exactly the embedded objects the spec lists, in order, with the expected creation method.
4. No Word process is left running, and the only ChemDraw processes are ones that were running before you started.

## Report

What you built, the exact commands you ran and their output for the self-check, the method that worked for the `applications` objects and any that did not, anything in the spec you could not satisfy, and anything surprising about how Word stores the pasted objects compared with the toolkit-built ones (part names, preview format, program ID, sizes). That last comparison matters for the next brief.
