# Word and ChemDraw: observed behaviour

Observed on Word 16.0.20625 (64-bit) with ChemDraw 23.1.1.3 (64-bit), December 2, 2026. Each item was seen in a run, not taken from documentation. Re-check on any other build.

## Identifying an embedded drawing

- `InlineShape.Type == 1` and `OLEFormat.ProgID == "ChemDraw_x64.Document.6.0"`. A 32-bit installation registers `ChemDraw.Document.6.0`. Accept both.
- Both 32-bit and 64-bit ChemDraw can be installed side by side under the same class ID. 64-bit Word starts the 64-bit one.
- In the package: `word/embeddings/oleObjectN.bin` is an OLE compound file whose `CONTENTS` stream is the CDX. The preview Word displays is `word/media/imageN.emf`.

## Where a drawing's appearance is stored

| Made by | Streams in the OLE storage |
|---|---|
| Word, inserted from a file | `\x01CompObj`, `\x01Ole`, `\x03EPRINT`, `\x03ObjInfo`, `CONTENTS` |
| `cdxml_toolkit` embedder | `\x01CompObj`, `\x01Ole`, `\x02OlePres000` (48 bytes), `CONTENTS` |
| Either, after Word activates and saves it | `\x01CompObj`, `\x01Ole`, `\x03EPRINT`, `\x03ObjInfo`, `CONTENTS`, and sometimes a large `\x02OlePres000` |

`\x03EPRINT` is an EMF with the same content as the preview part. So the appearance can live in three places: `CONTENTS`, the EMF part and `EPRINT`. All three must agree after an edit.

The text an EMF draws can be read from its `EMR_EXTTEXTOUTW` records, in drawing order. Each style run of a caption is its own record: `12a`, then `, `, then `91%`. Word's PDF export does not carry this text, so a PDF text search cannot see captions.

## Editing through the live object

```
ole = doc.InlineShapes.Item(i).OLEFormat
ole.Activate()
live = ole.Object            # the ChemDraw document
cap = live.Captions.Item(k)  # 1-based
```

- `cap.Text` read: UTF-8 bytes shown as cp1252. `80 °C` arrives as `80 Â°C`. Decode with `.encode("cp1252").decode("utf-8")`.
- `cap.Text` write: a normal Unicode string is stored correctly.
- `cap.Styles.Item(j)` has `StartChar` (zero-based) and `Face` (1 is bold). Writing `Text` leaves every `StartChar` unchanged. After a label changes length, shift each later run's `StartChar` by the difference.
- After `doc.SaveAs2`, `CONTENTS`, the EMF part and `EPRINT` are all rewritten for the objects that were activated. Objects that were not activated stay byte-identical.
- `Activate()` starts a ChemDraw server process and shows its window. `live.Application.Visible = False` hides it and the edit still saves. A hidden server does not exit when Word quits: call `Application.Quit()` on it after Word has quit. A server that was never hidden exits on its own.

## What the two applications write about the author

- When Word hosts a ChemDraw drawing (inserting it, or activating it for an edit), ChemDraw stores the host's name in the drawing as `Microsoft Word - <full path of the document>`. It is in the `CONTENTS` stream and in the preview EMF. After `apply`, an edited drawing holds the path of the working copy under `.renumber\staging\`, which includes the paper folder's path.
- Word writes the name of its user as *last modified by* in `docProps/core.xml` of every document it saves.
- Both are how the applications behave for any paper edited by hand. The scripts do not remove them. An author who must not disclose a folder or user name should check the revision before sharing it.

## Inserting a drawing with Word

- `doc.Range(a, a).InlineShapes.AddOLEObject(ClassType="ChemDraw.Document.6.0", FileName=cdx_path, LinkToFile=False, DisplayAsIcon=False)` works.
- Without `ClassType`, Word fails with "The server application, source file, or item cannot be found."
- `doc.InlineShapes.AddOLEObject(..., Range=r)` ignores `Range` and inserts at the start of the document.

## Dialogs

Word's own message boxes have window class `NUIDialog`. Setting `DisplayAlerts = 0` does not suppress all of them. A watcher that only looks for `#32770` will hang.

## The toolkit's object replacement

`replace_chemdraw_objects_in_office` validates every embedded drawing and requires an `\x02OlePres000` stream. Drawings Word inserted from a file have none, so the function refuses packages that contain them.
