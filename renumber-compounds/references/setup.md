# Setup and tested versions

## Requirements

- Windows 10 or 11.
- Python 3.10 or newer (developed on 3.12; the pure-Python parts are also tested on 3.9).
- Python packages: `lxml`, `olefile`, `rdkit`, and `pywin32` (for Word and ChemDraw). Nothing else: the skill folder is self-contained.
- Desktop Microsoft Word and ChemDraw, both installed for the same user, for drawings embedded in Word and for the PDF proof.

```powershell
python -m venv .venv
.venv\Scripts\python.exe -m pip install -r renumber-compounds\requirements.txt
.venv\Scripts\python.exe renumber-compounds\scripts\renumber.py --help
```

## What works without Word and ChemDraw

| Step | Without the applications |
|---|---|
| `scan` | Word text and standalone CDXML: yes. Embedded drawings: listed as unreadable (`scan --no-chemdraw` skips ChemDraw on purpose). |
| `map`, `preview`, `approve` | yes |
| `apply` | text and standalone CDXML: yes. Refuses if the plan has edits inside embedded drawings. |
| `verify` | the file checks run; the picture, open-in-Word and proof checks are skipped, and the revision is reported as not complete. |

## Tested builds

| Component | Build |
|---|---|
| Windows | 11 Home 10.0.26300 |
| Word | Microsoft 365, 16.0.20625, 64-bit |
| ChemDraw | 23.1.1.3, 64-bit server used by Word (`ChemDraw_x64.Document.6.0`) |
| Python | 3.12.16 (release), 3.9.10 (pure-Python tests) |

Other builds are untested. The first run on a new build should be on a copy of a paper, and the PDF proof should be read.

## What the scripts do to running applications

- Word: always a new, hidden instance that is closed again. A Word window the author has open is not touched. A document that is open in Word is still read from disk, so unsaved changes are not seen; `scan` reports this.
- ChemDraw: reading and checking drawings opens temporary files in ChemDraw and closes them. If ChemDraw was already running, it is left running and visible as it was. Editing an embedded drawing makes Word start a ChemDraw server; it is hidden and closed when the edit is saved.
- The clipboard is not used.

Ask the author not to work in Word or ChemDraw while `apply` and `verify` run (a few minutes).
