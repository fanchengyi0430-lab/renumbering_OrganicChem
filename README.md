![One renumbering, 12a–f to 7a–f, carried through a Word manuscript, a ChemDraw scheme and the supporting information. Old labels are struck through beside the new ones; a 7% yield and the locants in a compound name are left alone.](docs/preview.png)

# Renumber compounds across Word, ChemDraw, and the supporting information

A supplementary project of **Agentic Research** · Release 1 · December 3, 2026

## Vision

A coauthor asks you to bring one example to the front of a paper. You agree. Now the series numbered **12a–f** should become **7a–f**, and the old **7a–f** needs a new home. The decision took a minute. The work that follows runs through the manuscript, the schemes, the experimental procedures and the captions above the spectra.

With this skill the author makes that decision once. Give an agent the paper, the supporting information and the editable drawings. Tell it the new order. It finds every place that refers to each compound, brings back the few references that need your judgment and delivers a complete, editable revision.

The [Integrated Notebook for Organic Chemistry](https://github.com/fanchengyi0430-lab/IntegratedELN_OrganicChem) lets a chemist enter a fact once and reuse it throughout an experiment record. This project carries that idea through publication. A compound keeps its identity as its label changes. An author can pick up an existing coauthored draft and add those connections as part of the first revision.

## What it is

A skill: a folder of instructions and local scripts that the author's own agent loads. We use Claude Code and Codex. Any agent that can run commands in the paper's folder should work. The project includes no AI model and no app window. The author talks to the agent, reads one preview file, and opens the revised documents in Word and ChemDraw.

## One revision from the author's point of view

1. **Point the agent at the paper.** Put the manuscript, the supporting Word document and the ChemDraw files in one folder and ask the agent to renumber. It reads the files and reports each compound label it found, the drawing the label belongs to and the number of places that refer to it.
2. **Say the new order.** “Move 12a–f to 7 and shift the rest down,” or hand over your numbering table. The agent writes out the full old-to-new table and shows it to you. Two series can exchange numbers in a single step.
3. **Settle the few uncertain cases.** In “compound 7 gave 7% yield,” the first 7 refers to a compound and the second records a measurement. A bare 7 in an unfamiliar table may need the author's eye. The agent quotes the whole row, names the relevant drawing and asks.
4. **Read the preview, then approve.** One preview file lists every place that will change, with the old label beside the new one and the surrounding text or drawing. It also lists everything the scripts cannot safely edit. You approve once.
5. **Open the revision.** The revised files arrive in a new folder. The originals are untouched. Double-click a scheme in Word and continue editing it in ChemDraw. A change list leads back to each original occurrence, and a verification report says whether the set is complete.

## What earns the author's trust

The agent can propose a match. The author controls the numbering table. Scripts make the edits, and the agent never types into the paper itself. The scripts apply the approved table to copies. A separate check then reopens the copies and compares the text, the molecular structures and the drawings displayed in Word.

Approval covers exact files and an exact table. If either changes afterward, the approval lapses and the scripts refuse to write. This is the Notebook's stale-save rule applied to a paper.

A number buried in a pasted picture becomes a visible item for repair. The author can see exactly what is holding up the paper.

## Status and limits

**December 3, 2026: both release checks are passed.** The skill is in [`renumber-compounds/`](renumber-compounds/SKILL.md), with a [walkthrough](renumber-compounds/references/walkthrough.md).

| Check | State |
|---|---|
| Synthetic papers | Two packs and nine seeded faults pass from scan to verified revision. The first holdout pack failed once (one missed reference, eight name locants taken for labels); the rules were corrected and a second holdout passed with none missed and none wrongly edited. A fresh agent, given only the skill and a one-line request, reached a verified revision after the author's own approval. **Passed.** |
| A real paper from our group | Two real papers went from scan to verified trial revisions: a supporting information file, and a manuscript with the ChemDraw file of its figures. The first scan of the figures missed thirteen labels the author had not made bold; that and the other findings are fixed and tested. In both trials only the mapped labels changed, and the author proofread both revisions. **Passed**, with two limits: the numbering tables were trial tables that we chose to exercise the scripts, and neither paper holds a ChemDraw drawing embedded in Word, so that route has run on synthetic papers only. The papers themselves are not in this repository. |

Details: [release record](records/RELEASE.md) · [what waits for the author](tasks/for-the-author.md).

- The first release runs on Windows with desktop Word and ChemDraw installed. It reads DOCX manuscripts and supplements, standalone CDXML schemes and ChemDraw objects embedded in Word.
- It changes labels. It does not move experimental sections or spectra into the new numerical order, and it does not rename files.
- A scheme pasted as a picture, or a supplement that exists only as a PDF, is reported with its location. The author repairs it. In the real SI we tried, every structure was a picture: the text was renumbered and 283 pictures were listed for the author.
- Labels with a stereo prefix, a prime, a salt or an isotope suffix, such as (*S*)-**10**, **7′** or **4**·HCl, are shown to the author for a decision and are not read by rule. So is a label inside text that is bold throughout.
- Word and ChemDraw write the name of the Word user and the folder path of the document into files they save, as they do for any paper edited by hand. The scripts do not remove them. Check the revision before sharing it if that matters to you.
- We tested first on synthetic papers built for the purpose, then on real papers from our own group. Treat the first revision of your own paper as a test too: read the change list and the proof before you send anything on.

## Try it

You need Windows, desktop Word and ChemDraw, and Python 3.10 or newer.

1. Copy the folder [`renumber-compounds/`](renumber-compounds/) to where your agent loads skills. For Claude Code that is `.claude\skills\` in your project or in your user folder.
2. Install the four packages it needs:

   ```powershell
   python -m pip install -r renumber-compounds\requirements.txt
   ```

3. Put a **copy** of the manuscript, the supporting information and the ChemDraw files in one folder, open your agent there and ask: “Renumber the compounds in this paper: swap series 7 and 12.”

The agent follows [`SKILL.md`](renumber-compounds/SKILL.md). [Setup](renumber-compounds/references/setup.md) lists the tested builds and what works without Word and ChemDraw. The [walkthrough](renumber-compounds/references/walkthrough.md) shows one whole revision with the output of each command, and [when it stops](renumber-compounds/references/blockers.md) explains each refusal. The originals are never written to; the revision arrives in a new folder beside them.

The same problem arises in a materials paper that labels a family of polymers or a chemical biology paper that tracks a series of probes. In each case, the people revising the science should be able to change the order of the story without spending the afternoon chasing labels.

[Engineering outline and release tests](tasks/plan.md) · [Build checklist](tasks/todo.md) · [Release record](records/RELEASE.md)

## How it was built

We built this project with AI coding agents, Claude Code and Codex, in the way the vision describes: we set the goals and reviewed the work.

## Team

Chengyi Fan (Lambert Group)

For questions and problems, open an issue on the project's GitHub page.

## License

The project is released under the [MIT License](LICENSE). The fixtures and tests use the MIT-licensed [chemdraw-skill](https://github.com/ZiChenWang114514/chemdraw-skill) toolkit as a development dependency; the skill itself contains none of its code ([third-party notes](renumber-compounds/references/THIRD_PARTY.md)).

