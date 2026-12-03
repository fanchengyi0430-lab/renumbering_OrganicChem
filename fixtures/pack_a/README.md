# Pack A

From the repository root, run the following in a Windows desktop session with the project environment, Word and ChemDraw available. Each invocation builds the fixture from scratch, starting from [spec.yaml](spec.yaml). The two runs exercise regeneration. The final command is the lead's independent package check.

```powershell
.venv\Scripts\python.exe fixtures\pack_a\build.py
.venv\Scripts\python.exe fixtures\pack_a\build.py
.venv\Scripts\python.exe tests\check_pack_a.py
```

The builder lints the spec first. It stages under `records/scratch/` and replaces `fixtures/pack_a/build/` after the saved-file and process checks pass. A failed run prints the exception and leaves any prior published build in place. Native saves can produce different file hashes on successive runs.

| Output in `build/` | Contents |
| --- | --- |
| `scheme1.cdxml`, `scheme2.cdxml`, `scheme3.cdxml`, `figure1.cdxml` | Editable ACS-style drawings, re-saved by ChemDraw. Scheme 3 exercises stereochemistry, a two-ion salt and deuterium. |
| `manuscript.docx`, `si.docx` | The Word-saved manuscript and supplement, with three and two inline ChemDraw objects respectively. |
| `proof/` | A Word PDF of each reopened document and a native ChemDraw PNG of each standalone drawing. |
| `answer_key.json` | One entry per tag. Each drawing is counted once. `embedded_copies` names every inline copy carrying its entries. |
| `manifest.json` | SHA-256 for each of the 13 payload files, the spec hash, application versions, process snapshots and each object's creation history, saved parts, dimensions and readback checks. The build prints the SHA-256 of the final manifest itself. |

Answer-key locations use one-based indices. A body block includes tables, while a body paragraph index includes inline drawing paragraphs and skips tables. Entries follow reading order, with the footnote at its callout. Character offsets use a zero-based, end-exclusive span within `context`. The callout contributes its displayed number. Range members follow the order in the spec. Neutral Word bookmarks preserve run boundaries through Word's final save.

M-E1 and S-E1 use the toolkit embedder. M-E2, M-E3 and S-E2 request ChemDraw copy and Word paste as an inline OLE object. If the clipboard cannot be saved and restored losslessly, or the applications decline the OLE paste, Word inserts the native CDX as an embedded object. The manifest records the actual route and any unsuccessful paste attempt. The console prints the final ProgID, OLE and preview part names, byte sizes and displayed dimensions for comparison.
