# Walkthrough: swapping two series

A miniature paper: `manuscript.docx`, `si.docx` and four ChemDraw files in `C:\papers\coupling`. The author asks: "Swap the numbering of series 7 and series 12." The output below is from a real run (Word 16.0.20625, ChemDraw 23.1.1.3). `renumber.py` stands for `python <skill>\scripts\renumber.py`, and every command after `scan` was run from the paper folder.

## 1. Scan

```
> renumber.py scan C:\papers\coupling
figure1.cdxml: 4 reference, 0 protected, 0 uncertain
manuscript.docx: 68 reference, 62 protected, 1 uncertain
scheme1.cdxml: 3 reference, 5 protected, 0 uncertain
scheme2.cdxml: 7 reference, 1 protected, 0 uncertain
scheme3.cdxml: 3 reference, 0 protected, 0 uncertain
si.docx: 44 reference, 28 protected, 1 uncertain
0 items; C:\papers\coupling\.renumber\manifest.json; C:\papers\coupling\.renumber\occurrences.json
```

129 references were recognised by rule. 96 lookalikes (91%, 12 h, Table 2, 1,4-dioxane) are protected. Two tokens are uncertain.

## 2. What needs a decision

```
> renumber.py queue
References that need a decision (2). Choices: edit, exclude, manual.

o0128  manuscript.docx, paragraph 51  [unresolved]
  … heteroaryl products 10 and 11 were also accessible (Figure 1). Compound «9» was observed as a byproduct in 9% yield.7
  rule U2: Known label without distinguishing bold formatting. It follows 'Compound'.

o0202  si.docx, paragraph 15  [unresolved]
  … by General Procedure A. Biphenyl («9») was isolated as a byproduct (14 mg, 9%).
  rule U2: Known label without distinguishing bold formatting. It is parenthesized after 'Biphenyl'.
```

Both are a 9 that the author did not make bold. The agent tells the author what it found and asks:

> Two plain-text 9s look like compound 9 but are not bold: "Compound 9 was observed as a byproduct in 9% yield" (manuscript) and "Biphenyl (9) was isolated as a byproduct" (SI). Are both compound 9?

The author: "Yes, both."

```
> renumber.py decide o0128 o0202 --as edit --reason "author: both are compound 9" --by author
Selected 2: o0128, o0202
Decisions changed: 2
```

Compound 9 is not being renumbered here, so these two will not change. They still had to be settled: an unresolved reference blocks approval, whatever the mapping.

## 3. Mapping

The agent says back what it understood ("7a, 7b, 7c become 12a, 12b, 12c, and the reverse") and writes it:

```
> renumber.py map --swap 7 12
old -> new
7a -> 12a
7b -> 12b
7c -> 12c
12a -> 7a
12b -> 7b
12c -> 7c
```

## 4. Preview

```
> renumber.py preview
Preview: 63 edits, 0 unresolved, 0 manual.
C:\papers\coupling\.renumber\preview.html
```

The agent gives the author the path and a summary: 34 edits in the manuscript (28 in the text, 6 in the embedded Scheme 2), 23 in the SI (17 and 6), 6 in `scheme2.cdxml`; the ranges 7a–c and 12a–c stay ranges. The author opens `preview.html`, reads it and replies: "I've read the preview. Every change is right. Go ahead."

## 5. Approve

```
> renumber.py approve --by "A. Author" --statement "I've read the preview. Every change is right. Go ahead."
Approved plan 3fc77f68337df0f0fc6f4f582d0f7d71cd8662f1d8183da1a51855baab66ceb0 by A. Author.
```

## 6. Apply and verify

```
> renumber.py apply
Applied to C:\papers\coupling\renumbered-3fc77f68. Run verify to check this revision.

> renumber.py verify
C:\papers\coupling\renumbered-3fc77f68: complete
V1 sources: passed
V2 set: passed
V3 text: passed
V4 format: passed
V5 fields and changes: passed
V6 objects: passed
V7 drawings: passed
V8 pictures: passed
V9 opens: passed
V10 layout: passed
V11 leftovers: passed
```

About half a minute each. The agent reports:

> The revision is complete and verified. Revised files: `C:\papers\coupling\renumbered-3fc77f68\`. PDF proofs to read: `proof\manuscript.pdf` and `proof\si.pdf`. Every change with its location: `record\changes.md`. Your original files were not changed. Nothing is left to do by hand.

## What the revision folder holds

```
renumbered-3fc77f68\
  manuscript.docx  si.docx  scheme1.cdxml  scheme2.cdxml  scheme3.cdxml  figure1.cdxml
  proof\   manuscript.pdf  si.pdf
  record\  changes.md  changes.csv  preview.html  plan.json  mapping.json  decisions.json
           approval.json  revision.json  verification.md  verification.json  register.json
```

`register.json` keeps one stable identity for each compound with its old and new label. A later scan of the revision folder picks it up, so a second renumbering knows that the new **7a** is the compound that used to be **12a**.

## If something had been in the way

- A scheme pasted as a picture, a `.cdx` file or tracked changes appear under "Items that need a decision" in `queue`. Nothing can be approved until each is decided.
- If the author edits the manuscript after approving, `apply` refuses and names the file. Scan again; decisions that still match are kept.
- If `verify` says `not complete`, the reasons are listed under the failed check. The folder is kept, but it is not a finished revision.

See `blockers.md` for each case.
