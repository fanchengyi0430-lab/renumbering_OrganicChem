# Pack B · The coauthored draft

Pack B applies B01–B20 to the saved Pack A manuscript, supporting information and drawings. From the repository root, run the builder with the project’s Python 3.9 environment. It uses `zipfile`, `lxml`, `PyYAML` and `olefile`. [Fixture specification](spec.yaml)

```powershell
.venv39\Scripts\python.exe fixtures\pack_b\build.py
```

The builder checks its source files before clearing `build/`. It reopens the generated packages, checks the answer-key spans against the saved XML, and writes the key after those checks pass. The manifest records the name, byte size and SHA-256 of each payload. Its own SHA-256 is `c19ecdea6477f24505faececfe96488c80d0723430b84aefccd4c293c1eca1dd` for the build of December 3, 2026, made from the rebuilt Pack A. The run shown below is the first build, of December 2; the December 3 build printed the same lines.

## Files written

Paths are relative to `fixtures/pack_b/`. The build produced 13 files in addition to the builder and this report.

| Files | Contents |
|---|---|
| `build.py`, `README.md` | Builder and build report |
| `build/manuscript.docx`, `build/si.docx` | Coauthored Word packages |
| `build/scheme1.cdx` | Native binary asset supplied by the lead |
| `build/scheme2.cdxml`, `build/figure1.cdxml` | Standalone drawings copied from Pack A |
| `build/scheme3.cdxml` | Standalone drawing with the relabelled ammonium salt |
| `build/cdx_cache/*.cdxml` | All five Pack A cache files, named by the SHA-256 of the native CDX stream |
| `build/answer_key.json`, `build/manifest.json` | Entry spans, expected items, drawing locations and totals in the key. Full payload inventory and hashes in the manifest |

The manifest lists each cache filename in full. [Manifest](build/manifest.json) · [Answer key](build/answer_key.json)

## Full clean run

Python 3.9.10 returned exit code `0`. The following is the complete console output.

```text
Clean build: fixtures/pack_b/build/ is empty.
Applying 20 mutations from Pack B to Pack A.
manuscript.docx: B01 B02 B03 B04 B05 B06 B07 B08 B09 B10 B11 B12
si.docx: B13 B14 B15 B16 B17 B18
scheme1.cdx: B19
scheme3.cdxml: B20
Checks passed: 2 DOCX packages, 3 standalone CDXML files, 4 embedded drawings.
Answer key: 258 entries, 8 items, 5 drawings.
Per kind: c=115, cp=1, p=114, pb=22, ps=5, u=1
  manuscript.docx: 129
  si.docx: 101
  embedded:scheme1: 8
  scheme2.cdxml: 10
  figure1.cdxml: 4
  embedded:scheme3: 3
  scheme3.cdxml: 3
Manifest verified: 12 payload files (name, bytes, SHA-256).
```

## Entry totals

| Container | c | cp | p | pb | ps | u | Total |
|---|---:|---:|---:|---:|---:|---:|---:|
| `manuscript.docx` | 58 | 0 | 62 | 5 | 3 | 1 | 129 |
| `si.docx` | 37 | 1 | 44 | 17 | 2 | 0 | 101 |
| `embedded:scheme1` | 3 | 0 | 5 | 0 | 0 | 0 | 8 |
| `scheme2.cdxml` | 7 | 0 | 3 | 0 | 0 | 0 | 10 |
| `figure1.cdxml` | 4 | 0 | 0 | 0 | 0 | 0 | 4 |
| `embedded:scheme3` | 3 | 0 | 0 | 0 | 0 | 0 | 3 |
| `scheme3.cdxml` | 3 | 0 | 0 | 0 | 0 | 0 | 3 |
| **Total** | **115** | **1** | **114** | **22** | **5** | **1** | **258** |

## How to interpret the key

- Offsets are zero-based and end-exclusive. The existing footnote callout contributes its displayed digit, following Pack A. B11’s endnote callout contributes zero characters, as its specification preserves the body context. B06 and B14 take the context and span of every surviving entry in their paragraphs from bookmarks in the saved DOCX. `stale_location` tells comparators to use story and context for inherited body locations.
- B07 has one logical text box. The DrawingML choice and VML fallback contain identical formatted paragraphs. The key counts those labels once in the `textbox` story. The anchor belongs to that text box.
- B08 includes the specified `\h` hyperlink switch. B09 specifies only a bookmark destination, so its field instruction is ` REF _Ref900000002 `.
- Both tracked mutations contribute to one document-wide `tracked_changes` item. Its `mutation` is `B05`, the first contributor, and `mutations` lists `B05` and `B06`. The two B20 items have pack-wide scope and a null `file`.
- The original `scheme3.*` entry IDs identify the embedded drawing with salt label `5`. The standalone drawing takes the spec’s variant name `scheme3_dup.*` and carries salt label `4`. The two sets have unique IDs and can be compared separately.

## Verification and remaining work

- Two clean builds produced identical SHA-256 values for all 13 generated files. All 22 fixture input hashes recorded across the final rebuild matched. An independent read also matched all 13 payloads in Pack A’s manifest and all 12 sizes and hashes in Pack B’s manifest.
- An independent Python 3.9 readback checked B01 through B20 individually and printed `All 20 mutation checks passed on the saved files.` The standalone Scheme 3 differs from its source by one byte. In the foreign OLE part, four bytes changed in the named `CONTENTS` stream and its copied preview matched S-E2 byte for byte. The source binary contains two `VjCD0100` signatures.
- Byte comparison inside the manuscript found 22 identical parts, five changed, two added and two removed. In the SI, 25 parts were identical, two changed and two were added. `python-docx` read 32 manuscript body paragraphs and 29 SI body paragraphs.
- Three simulated missing inputs each returned exit `1` and named the missing manuscript, proof PNG or cache file. The prior manifest survived all three refusals. A damaged in-memory DOCX produced three diagnostics in one check for a changed header, a dangling image relationship and a duplicate drawing ID. The missing-style test successfully synthesized Strong and a bold heading on an in-memory SI copy.
- The first development run counted separator declarations in `settings.xml` as ordinary notes and failed its note-ID checks. The corrected check compares note definitions in the notes parts with the references in the document. The sandbox also blocked a separate recursive PowerShell cleanup before execution. The final run used the builder’s own path-checked reset and verified an empty output directory.
- Microsoft’s installed Open XML SDK reported the same Office 2013 schema diagnostic in each original and generated DOCX for `useWord2013TrackBottomHyphenation` in `word/settings.xml`. Validation with markup-compatibility processing also matched Pack A exactly for Office 2007 and Office 2013. Both packages retained the original settings bytes.
- Desktop Word’s repair-prompt check remains with the lead. B17 deliberately points to a missing spectrum and B18 declares `Unknown.Drawing.1`. Word may be unable to display the linked image or activate the foreign object. The initial and final process snapshots both showed only ChemDraw PID `30172` among Word and ChemDraw processes.
- Python 3.9.10 ran the builder and checks. The project’s Python 3.12 launcher reported `Unable to create process` for its configured interpreter, so execution on 3.12 remains unverified.
