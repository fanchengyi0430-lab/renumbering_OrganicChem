# Brief 02 · M1 round-trip trial

Repository root: the folder that holds `AGENTS.md`. Follow `AGENTS.md`. The pass and fail conditions are in `tasks/plan.md`, section M1.

## Where things stand

- Your Pack A builder runs. The lead fixed four defects found on first execution; read the comments at those places in `fixtures/pack_a/build.py` (dialog class `NUIDialog`, program ID `ChemDraw_x64.Document.6.0`, `ClassType` on `AddOLEObject`, and calling `AddOLEObject` on the range's own `InlineShapes`). `fixtures/pack_a/build/` now holds the built pack with `answer_key.json` and `manifest.json`, and it passes the lead's independent check `tests/check_pack_a.py`.
- Your sandbox cannot start Python, Word or ChemDraw. Write the script without running it, check it statically, and the lead will run it. Because you cannot observe anything, every fact you need about this machine is listed below. Do not guess beyond them; where something is unknown, make the script find out and print it.

## Goal

A script `tests/m1_trial.py` that performs the swap in `m1_trial` of `fixtures/pack_a/spec.yaml` on a copy of the built pack, by two different routes for the embedded drawings, and reports for each route whether it meets M1's pass conditions.

This is a throwaway proof, not the product. It may use the answer key to locate what to edit. Finding references is M2.

## What the script does

Run as `.venv\Scripts\python.exe tests\m1_trial.py`. It never writes into `fixtures/pack_a/build/`. For each route it creates `records/m1/<route>/` from scratch, containing the complete revised set (all six files, the untouched ones copied), `proof/manuscript.pdf`, `proof/si.pdf`, and `result.json`.

Steps common to both routes:

1. Confirm the SHA-256 of every file in `fixtures/pack_a/build/` against its `manifest.json`. Confirm again at the end.
2. Word text. Edit the two DOCX packages directly as XML. Change exactly the runs that the answer key identifies as in-scope tags. Resolve every replacement against the original, so `7a` → `12a` → `7a` cannot happen. Keep the run's formatting. Touch no other part of the package.
3. Standalone `scheme2.cdxml` and `scheme3.cdxml`. Change the label part of the in-scope captions as XML text. Keep each style run's formatting: in `12a, 91%` only `12a` is bold, and after the swap only `7a` is.

Then the embedded drawings in scope (M-E2, S-E1, S-E2), by each route:

- **Route `package`.** Use the toolkit: `inspect_chemdraw_objects_in_office` to list and extract the objects, edit the extracted CDXML as in step 3, then `replace_chemdraw_objects_in_office` to write the new object and preview into the package. Read the toolkit source for the manifest format. Word does not save the document in this route; Word only opens it afterwards for the checks and the proof.
- **Route `automation`.** Open the text-edited DOCX in your own invisible Word instance. For each object in scope: activate it, change the captions through the live ChemDraw document, then let Word save the document. See the facts below.

## Facts observed on this machine (2026-12-02, Word 16.0.20625 x64, ChemDraw 23.1.1.3 x64)

1. Every embedded drawing reports program ID `ChemDraw_x64.Document.6.0` and `InlineShape.Type == 1`.
2. OLE storage streams. Objects Word inserted: `\x01CompObj`, `\x01Ole`, `\x03EPRINT`, `\x03ObjInfo`, `CONTENTS`. `CONTENTS` is the CDX. `\x03EPRINT` is a second copy of the preview and has exactly the byte length of the object's `word/media/imageN.emf`. Objects the toolkit wrote: `\x01CompObj`, `\x01Ole`, `\x02OlePres000` (48 bytes), `CONTENTS`. So a drawing's appearance can be stored in up to three places: `CONTENTS`, the EMF part, and `EPRINT`. A stale copy in any of them is an M1 failure.
3. The live route works: `ole = doc.InlineShapes.Item(i).OLEFormat; ole.Activate(); live = ole.Object`. `live.Captions` is a 1-based collection; `Item(k).Text` can be read and set. Word starts its own ChemDraw server process on `Activate()` (about 3 s the first time), and that process exits when Word quits. After `doc.SaveAs2(...)` the stored CDX contains the new text, `EPRINT` is rewritten, and a toolkit-written object gains `OlePres000` (large), `EPRINT` and `ObjInfo`.
4. Caption styles: `caption.Styles` is a 1-based collection whose items have `StartChar` (zero-based offset) and `Face` (1 = bold). Setting `Text` leaves every `StartChar` where it was. `12a, 91%` has styles `[(0, 1), (3, 0)]`; after `Text = "7a, 91%"` they are still `[(0, 1), (3, 0)]`, which makes the comma bold. Setting `Styles.Item(2).StartChar = 2` fixes it and the fix is stored. Shift every later run by the change in label length.
5. During activation `live.Application.Visible` is `True`, so a ChemDraw window may appear on the author's screen. Try setting it to `False` right after activation, and report whether that works and whether the edit still saves.
6. Word's message boxes have window class `NUIDialog`. Reuse the dialog watcher from the builder; any dialog during open is a failure for that route.
7. Not yet known, so the script must check and print: whether the live route also rewrites `word/media/imageN.emf`; whether the untouched objects' `CONTENTS` stay byte-identical after Word saves; whether the toolkit's replacement keeps or drops `EPRINT` on objects Word inserted.

## Checks, per route

Run every check even after one fails. Print one line per check with the evidence, and store them in `result.json`. A route passes only if all pass.

1. **Text.** Read the revised DOCX back. Every in-scope entry shows its new label with its original formatting; every other answer-key entry, in order, is unchanged; counts of each label before and after are consistent with a simultaneous swap.
2. **Standalone drawings.** Captions as expected with correct bold runs; the structures in each file are the same as before, compared as canonical isomeric SMILES and by atom and bond counts; `scheme1.cdxml` and `figure1.cdxml` are byte-identical to the originals.
3. **Stored drawing.** For each embedded object, convert `CONTENTS` to CDXML and check captions and structures as in check 2. In-scope objects show the swap. Out-of-scope objects are unchanged; say whether byte-identical.
4. **Stereo, charge, isotope.** For scheme3 standalone and S-E2: the wedge bond, both ions of the salt and the deuterium are still present, checked from the file itself and not only through the SMILES.
5. **Still an editable object.** In a fresh Word instance, after every earlier Word and ChemDraw server process has exited: each of the five objects is `Type == 1` with a ChemDraw program ID, activates without a dialog, and its live captions equal the expected captions. Do this on a scratch copy and do not save.
6. **No repair prompt.** Word opens each revised DOCX with `OpenAndRepair=False` and no dialog.
7. **What Word displays.** Export each revised DOCX to PDF and extract its text. The drawings' captions are unique strings: after the swap the PDF must contain `7a, 91%` and `(S)-6` and must not contain `12a, 91%` or `(S)-4`. Also record the stream list and sizes of every OLE storage and the size and SHA-256 of every `word/media/*.emf`, before and after.
8. **Originals intact** (step 1) and **processes**: no Word left running, and no ChemDraw process that was not running before.

End with a table of routes against checks and one line per route: PASS or FAIL with the failing checks.

## Report

The files you wrote, what you could and could not check without running, and any place where the script depends on a guess. Keep the script under about 600 lines; reuse functions from `fixtures/pack_a/build.py` by importing them where that is simpler than rewriting.
