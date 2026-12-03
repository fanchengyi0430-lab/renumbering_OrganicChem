# What the scripts report, and what to tell the author

`renumber.py queue` lists everything that still needs a decision. `renumber.py queue --all` also shows what has been decided.

## Items found by `scan`

Every item must be decided before `approve`: `manual` (the author will repair it by hand) or `not-relevant`.

| Kind | What it means | What the author can do |
|---|---|---|
| `picture` | A picture in a Word document. If it shows compound numbers, the scripts cannot read or change them. | A spectrum or photograph: not relevant. A scheme pasted as a picture: replace it with the ChemDraw drawing and scan again, or fix the numbers in the picture's source afterwards (`manual`). |
| `linked_object` | A drawing or image that is linked, not stored in the document. | Embed it (Word: Edit Links → Break Link, or paste the drawing itself), or renumber the linked file separately. |
| `unknown_object` | An embedded object that is not a ChemDraw drawing. | If it shows compound numbers, edit it in its own program afterwards. |
| `floating_object` | A ChemDraw drawing placed with text wrapping instead of in line with text. Release 1 does not edit these. | Set it to "In Line with Text" in Word and scan again, or edit it by hand. |
| `embedded_unreadable` | An embedded drawing could not be read because ChemDraw was not available. | Run the scan on a machine with ChemDraw. |
| `unsupported_file` | A `.cdx`, `.doc`, `.pdf` or `.pptx` in the scanned folder. | `.cdx`: open in ChemDraw, save as CDXML, scan again. `.doc`: save as `.docx`. PDF and PowerPoint are out of scope. |
| `tracked_changes` | The document has tracked changes. References inside inserted text cannot be edited; deleted text may hide references. | Accept or reject the changes in Word, save, scan again. |
| `tracked_deletion` | Deleted text (still tracked) contains a compound number. If the deletion is later rejected, the old number comes back. | Accept the deletion first, or note it for a manual check. |
| `protected_document` | Editing restrictions are switched on. | Remove the restriction in Word (Review → Restrict Editing), save, scan again. |
| `duplicate_label` | One label sits under two different structures. | Decide which structure owns the label and correct the other drawing first. The scripts renumber by label, so both would change together. |
| `two_labels_one_structure` | One structure carries two different labels in different drawings. | Often intended (a compound redrawn under a new number is not). Confirm or correct. |
| `unparsed_label` | Bold text that looks like a label with something attached that the grammar does not cover: **7′**, **4·HCl**, **10a-d2**, **3a/b**. The label inside it is listed as uncertain. | Ask the author. If the attached part stays and only the number changes (**4·HCl** when 4 is renumbered), the occurrence can be edited. Otherwise `manual`. |
| `open_in_word` | The document appears to be open in Word. | Save and close it, then scan again, so that the scan sees what is on disk. |

## Flags on occurrences

An occurrence with one of these flags is never edited by the scripts. It can be excluded or left as manual work.

| Flag | Meaning |
|---|---|
| `tracked_insert` | inside a tracked insertion |
| `field_result` | produced by a Word field (a cross-reference). It would be overwritten when fields update. If it points at a compound number elsewhere, updating fields in Word after the revision corrects it. |
| `comment` | inside a reviewer comment |
| `hidden` | hidden text |
| `locked` | inside a locked content control |
| `not_editable_object` | in a drawing that is floating, or sits in a header, footer, note or text box |
| `prefixed`, `suffixed` | attached to something like *ent*-, (S)-, ′, ·HCl or -d2. These can be edited once the author confirms that the number is the compound's label. |

## Forms the scripts read as one reference

| Written | Stands for | After the mapping |
|---|---|---|
| **7a–c**, **7a-c**, **7–9** | every member of the range | a range again if the new labels are consecutive; otherwise a list (**4a, 4c and 9b**), marked in the preview |
| **3a,b** | 3a and 3b | **10a,b** if both move to one number; otherwise a list |
| **3**, when only 3a–d are drawn | the whole family 3a–d | the new family number if the whole family moves together; otherwise a list. A family number that is not bold is not listed at all. |

## What the scripts leave alone, and what they ask about

Never touched (class `protected`): a number with a unit (7%, 12 h, 30 mins, 11 µL), a locator (Table 7, entry 3, ref 9), a locant in a chemical name (1,4-dioxane, 4,5,6,6a-tetrahydro…, pyrazol-1(3a*H*)-yl, cyclopenta[1,2-*c*], bicyclo[3.1.0]), a ratio (9:1), an atom position (C-2), a cycloaddition descriptor ([3+2]), the page number that ends a contents line, a volume after the year in a journal citation, and subscripts and superscripts.

Asked about (class `uncertain`), with the rule shown by `queue`:

| Rule | Case |
|---|---|
| U1 | a bold label that matches no drawn structure |
| U2 | a known label that is not bold, or sits in text that is bold throughout |
| U3 | a label with a prefix or suffix the scripts do not read, or a range they cannot expand |
| U4 | a bold number in a table column that holds measurements |
| U5 | a known label in parentheses at the end of a paragraph that is bold throughout: the usual compound heading |

In a ChemDraw drawing, a label is recognised when it is bold beside a structure, or when the text starts with it: alone, before a comma or bracket, or before a yield ("17 64% yield"), bold or not. A number in a column of a table drawn in ChemDraw is asked about (rule D3) if it equals a known label.

A label that the agent or the author confirms with `decide --as edit` becomes known to `map`, even if the scan found it nowhere else. Confirm first, then write the mapping, so that a swap of 8 and 9 also carries 8a.

## Refusals

| Command | Reason | Fix |
|---|---|---|
| any except `scan` | this workspace was made at another location | The paper folder was copied or moved with its `.renumber` folder. Scan the files where they are now. Decisions that still match are kept. |
| `map` | two compounds would share a label | add the missing row; a swap needs both directions |
| `map` | a label is not known | check the spelling against `map --show`; a compound with no drawn structure and no bold mention is not in the list until one of its occurrences is confirmed with `decide --as edit` |
| `approve` | unresolved references or open items | settle each with `decide`; ask the author where unsure |
| `approve` | preview is stale | run `preview` again and show the author the new one |
| `approve`, `apply` | a source file changed | the paper was edited after the scan: scan again, and the decisions that still match are kept |
| `apply` | no valid approval | something changed after the author approved; preview and ask again |
| `apply` | edits in embedded drawings need Word and ChemDraw | run where both are installed, or decide those occurrences `manual` |
| `apply` | a file cannot be read or is locked | close it in Word or ChemDraw |
| `verify` | not complete | read each failed check below. The revision folder is kept for inspection; do not hand it to the author as finished. |

## What `verify` checks

| Check | Fails when |
|---|---|
| V1 sources | a source file changed after it was scanned |
| V2 set | a revised file is missing, or a file is there that should not be |
| V3 text | a passage does not read as the plan says: an edit is missing, or text changed that was not approved |
| V4 format | a new label lost its bold, italic or position |
| V5 fields and changes | a field code or its result changed, or tracked text changed |
| V6 objects | a picture, a linked object, or a drawing that was not edited changed |
| V7 drawings | in an edited drawing, anything but the approved caption text changed: a structure, a bond, another caption |
| V8 pictures | the picture Word shows for a drawing does not match the drawing stored behind it |
| V9 opens | Word showed a dialog when opening the revision, an object did not activate, or no PDF was written |
| V10 layout | a longer label overlaps a structure or leaves the page. The author may accept it after looking (`--accept-layout`). |
| V11 leftovers | a dialog appeared, or a Word or ChemDraw process started by the scripts is still running |

`complete` means all eleven passed. It covers the approved edits. The places listed under "Left for the author" in `recorderification.md` are not edited and must be changed by hand.

## What release 1 does not do

- It does not update a figure that sits in Word as a picture. If the figures are pictures and the drawings are in a ChemDraw file, the scripts renumber the ChemDraw file and list each picture; the author pastes the figures again.

Moving experimental sections into the new order; renaming files; LaTeX; Word for the web; macOS; writing the edits as tracked changes (the change list in the revision's `record/` folder serves that purpose).
