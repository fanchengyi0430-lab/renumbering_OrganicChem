# Rules for agents working in this repository

This repository builds a skill that renumbers compounds across Word and ChemDraw files. Read `README.md` and `tasks/plan.md` first. `tasks/todo.md` lists the work items and who does what.

## Environment

- Windows. Use the project interpreter: `.venv\Scripts\python.exe` (Python 3.12). Do not install packages elsewhere.
- `cdxml_toolkit` 0.7.0a3 is installed in that environment. Its source and documentation are in `chemdraw-skill-main/` (third party, MIT). Read it freely. Never edit it, and never copy its files into this repository without recording the file and license in `renumber-compounds/references/THIRD_PARTY.md`.
- Start with `chemdraw-skill-main/skill/chemdraw/references/toolkit-office-chemdraw-interfaces.md`. Prefer the toolkit's own entry points for ChemDraw, CDX/CDXML conversion, rendering and Office packages over new COM code.

## Word and ChemDraw are the author's applications

- The author may have Word or ChemDraw open with unsaved work. Never attach to a Word instance you did not start. Create your own with `DispatchEx`, keep it invisible, close only documents you opened, and quit only your own instance.
- A hidden ChemDraw process is usually already running on this machine. Never quit or kill a ChemDraw process you did not start, and never close a ChemDraw document you did not open. The toolkit's helpers manage a private instance; use them.
- If you use the clipboard, save and restore what was on it.
- Leave no Word or ChemDraw process behind that was not there when you started. Check before you finish.

## Files

- Fixture specifications and answer keys (`fixtures/*/spec.yaml`) belong to the lead. Do not edit them. If a specification is wrong or impossible, stop and report it.
- `fixtures/pack_c/` was the first holdout pack. Its one holdout run was made on December 2, 2026 and failed (`records/M5.md`). On December 2, 2026 the author made it an ordinary regression pack: anyone may read and run it, like Packs A and B.
- `fixtures/pack_d/` was the second holdout pack. The lead ran it once, on December 2, 2026, and the author accepted it as the holdout. Builders still do not open it; it is kept unseen for later rule changes.
- `tests/from group/` holds real papers from the author's group. They are test input only. Never commit them, never copy their text into a tracked file, and never send them to an outside service. Work on copies under `records/scratch/`.
- Generated files go under `fixtures/<pack>/build/` or `records/scratch/`. Never write into a source or input file. Work on copies.
- Do not commit, and do not change git configuration.

## Reporting

- Report what you ran and what it printed. If a check failed or was skipped, say so. A refusal or failure with its reason is a useful result; a workaround that hides it is not.
- If the sandbox stops you from starting Word or ChemDraw, stop and say so. Write the script so the lead can run it.
