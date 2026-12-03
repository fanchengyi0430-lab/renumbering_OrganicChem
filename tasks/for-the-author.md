# For the author

Everything that waits on Chengyi's decision or action. Nothing else is open.

Last updated December 3, 2026. Records: [release record](../records/RELEASE.md), [M5](../records/M5.md).

## Settled

- **Both release checks are passed.** The synthetic check: you approved the fresh-agent run yourself on December 3. The real-paper check: you proofread the two trial revisions on December 3 and named no problem. If you did find something, say so; I recorded "no problem named", and that would be wrong.
- Pack D is the holdout. Pack C is an ordinary regression pack, and it passes on the code to be published.
- License: MIT. Team: as in the Agentic DFT repository.
- The skill does not depend on the chemdraw-skill toolkit.
- The public files name no person and no personal folder. On December 3 the packs were rebuilt for that, the recorded runs were repeated on them with the same results, and the files were committed as one commit with no earlier history.
- The real papers stay out of the repository. `tests/from group/` is ignored by git, nothing from it is in any commit, and nothing from it went to Codex or any other service.

## Going public

The repository is ready, and it now holds neither your name in a file's properties nor a path on your computer. The checks are in [M5, last two parts](../records/M5.md#packs-rebuilt-without-a-name-or-a-personal-path--december-3-2026). The steps are yours.

| # | What to do | Notes |
|---|---|---|
| D11a | Give that one commit a repository with no earlier history. On GitHub, rename the present private repository (its **Settings**, **General**, **Repository name**), for example to `renumbering_OrganicChem_dev`, and leave it private. Then create a new, empty, private repository named `renumbering_OrganicChem`: no README, no license, no .gitignore. | The nine earlier commits hold the old fixture files with your name and folder path. Overwriting the branch in the present repository would not remove them: GitHub keeps overwritten commits reachable, and a public repository's activity page shows them. My attempt to overwrite the branch was also refused by this session's permission system, and I did not work around it. Nothing on GitHub has changed yet. |
| D11b | Push the one commit to the new, empty repository. Tell me it exists and I will push, or run this in the project folder: `git push origin main` | It is an ordinary push; nothing is overwritten. Locally, `main` is the one commit and `history-before-public` is the earlier history. Do not push that second branch. |
| D11 | Make the new repository public: its **Settings**, **General**, **Danger Zone**, **Change visibility**. | It holds the code, the four synthetic packs with their answer keys, the records, and this file. A public Pack D can still serve as a pack that builders do not open, but anyone can read its key. Your name stays where you put it: the README's team line, the commit's author, and the record of your own approval. |
| D13 | Add the project to your GitHub page beside the others. Give the repository a description and topics. | Suggested description: "An agent skill that renumbers compounds across Word and ChemDraw files." |
| D14 | Delete the folder `C:\renumbering` when you no longer want it. | I made it on December 3 to rebuild the packs under a neutral path. It holds a copy of the repository and the scratch files of the builds. Nothing depends on it. |
| D15 | Keep or delete the file with the earlier history, `records/scratch/history-before-public.bundle`. | It is a second copy of the nine earlier commits, kept on this computer only and ignored by git. They hold the old fixture files with your name and folder path. Restore with `git clone` from the bundle if ever needed. |

## Two things the trials showed about your papers

- **Figures in the manuscript are pictures.** The scripts change the ChemDraw file and the text. The pictures in the Word file show the old numbers until you paste the figures again from the revised ChemDraw file.
- **In the scope figure, thirteen labels are not bold.** The scripts now read a label followed by a yield as a label, bold or not. You may still want to make them bold in the paper.

## Other actions, none of which holds the release

| # | What to do | Why | Meanwhile |
|---|---|---|---|
| A2 | In ChemDraw, copy any scheme, paste it into a new Word document with Ctrl+V, and save it as `fixtures/manual/pasted.docx`. | Neither real paper holds a ChemDraw drawing embedded in Word as an editable object; both hold pictures. That route has run only on synthetic papers, and only on objects inserted from a file. A hand-pasted object may be stored differently. | The README and the release record say so. |
| A1 | Open `records/m1/automation/manuscript.docx`, double-click Scheme 2, and confirm ChemDraw opens it showing **12a** under the tolyl bromide and **7a, 91%** under the methylbiphenyl. | M1 says a double-click must open an editable drawing. The scripts do the same action through automation, but no person has done it. | M1 is treated as passed. |
| A4 | Close the hidden ChemDraw process that has been running since November 30 (Task Manager, `ChemDraw.exe`, PID 30172), if it is not yours. | It was there before this project started. The lead does not touch processes it did not start. | Left alone. It has not interfered. |

## Other decisions, none of which holds the release

| # | Decision | Lead's recommendation | Meanwhile |
|---|---|---|---|
| D10 | Scan Pack D again as a regression check? | Yes. Its one holdout run is done and accepted. The rules added from the real papers came after it, so the published code has not been run on it. Packs A, B and C pass on that code. A second scan would no longer be an unseen test. | Not run again. |
| D1 | Approve the gates M1 to M5. | Approve. Records are in `records/`. | The lead went on past each gate, as instructed on December 2. |
| D9 | Should the label that closes a compound heading, "name (**8**)" in a heading that is bold throughout, be read as a reference by rule? | Not in release 1. In the real SI these were 45 of the 46 questions. But where a whole paragraph is bold, bold tells the scripts nothing, and a wrong guess is an unintended edit. They have their own rule (U5), so an agent reads them and settles them with one command. | Asked about, never edited silently. |
| D8 | Should labels with a stereo prefix, such as (*S*)-**10** or *rac*-**11**, be read by rule? | Not in release 1. On Pack D they were 19 of the 30 questions. Decide with D9. | Asked about. |
| D2 | Loosen Codex's sandbox so it can run Python in this folder. | Your call; it is a security setting. Only matters if more building is delegated. | The fixes from the real papers were made by the lead, so that their text went to no outside service. |
| D3 | Git identity for commits. | Commits use the name "Chengyi Fan" and the GitHub no-reply address for `fanchengyi0430-lab`. Say if you prefer another address. | No-reply address in use. |
| D4 | Add a `safe.directory` entry for this folder to your global git config. | Add it. The folder is owned by the Codex sandbox account, so git refuses it for your account otherwise. | The lead passes the setting on each git command. |
