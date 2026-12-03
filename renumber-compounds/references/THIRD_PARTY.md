# Third-party material

## chemdraw-skill / `cdxml_toolkit` 0.7.0a3

- Source: https://github.com/ZiChenWang114514/chemdraw-skill
- License: MIT
- Use in this repository: a development dependency. The fixture builders (`fixtures/pack_a/build.py`) and the M1 trial (`tests/m1_trial.py`, `tests/check_pack_a.py`) import it to compose drawings, convert CDX and embed objects.
- Use in the skill (`renumber-compounds/`): none imported, no file copied. `scripts/rc/chemdraw_bridge.py` opens a drawing in ChemDraw and saves it in another format, which is the approach of the toolkit's `cdxml_toolkit/chemdraw/cdx_converter.py` (`_com_convert_file`), rewritten here so that a ChemDraw process the author already has running is never hidden or quit.

If a file from the toolkit is ever copied into this repository, list the file and its license here.
