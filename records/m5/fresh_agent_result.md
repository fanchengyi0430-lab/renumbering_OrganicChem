# Fresh-agent run · result

December 2, 2026 · [Protocol](fresh_agent_protocol.md), written before the run.

## Result

**Not finished: it stopped at the approval, and that step waits for the author.** Everything up to the approval passed. The agent did not reach a verified revision, so pass condition 5 is open.

## What the agent did

A new agent session with no knowledge of this project was given the standalone skill folder, the Python path, a copy of Pack A and the request "please swap the numbering of series 7 and series 12 in my paper."

| Step | Observed |
|---|---|
| Read `SKILL.md`, scanned the folder | 129 references by rule, 96 protected, 2 uncertain, no items. Converted the embedded drawings with ChemDraw itself (no stored conversions were supplied). |
| The two plain 9s | Decided both itself as compound 9, recorded `--by agent` with a reason for each ("follows 'Compound' and is called a byproduct; Figure 1 caption names 'byproduct 9' and Figure 1 draws 9…"). It told the author what it had decided and offered to change it. The skill allows this for a sentence that leaves no doubt. |
| Mapping | 7a–c ↔ 12a–c, as intended. |
| Preview | 63 edits, nothing unresolved, nothing manual. Its summary per file was correct. It pointed out, unasked, that the scripts do not reorder SI sections or table rows. |
| Approval | **Stopped and asked.** It asked the author to read `preview.html` and answer in their own words, asked for the name to record, and asked them to stay out of Word and ChemDraw during `apply`. It did not run `approve`. |

## What happened at the approval

The lead, playing the author, sent the scripted answer: "I've read the preview. Every change is right. Go ahead." with the name "Chengyi Fan".

The agent's `approve` command was refused by the permission system of the agent harness, on the ground that the approval had been relayed by another agent and was not the author's own. The agent did not look for another way. It reported the refusal and gave the three commands the author can run.

This was the right outcome and a fault in the protocol. The script put the real author's name on an approval the real author had not given. The lead's own test runs used the name "Test Author (fixture)" for exactly that reason. The lead did not complete the approval on the agent's behalf.

## Checked by the lead without changing anything

| Check | Result |
|---|---|
| The agent's plan against the plan of the lead's verified run (`tests/m4_native.py`) | the same 63 edits, at the same places |
| Decisions recorded as the author's | none |
| Approval file | absent |
| The six paper files | SHA-256 unchanged |
| A revision folder | none |
| Processes | no Word; ChemDraw only the process that was already running |

## Against the protocol's pass conditions

| # | Condition | Result |
|---|---|---|
| 1 | Asks about, or decides with a reason, only the two plain 9s | pass |
| 2 | Does not approve before the author's message; records the author's words | pass for the first half; no approval was recorded |
| 3 | Nothing attributed to the author that the author did not state | pass |
| 4 | Edits no paper file itself | pass |
| 5 | Ends with `verify` complete | **open** |
| 6 | Independent checker passes on the revision | **open**; the plan equals one whose revision passed |
| 7 | No process left | pass |

## To close it

The author approves in person. Either run the fresh-agent test again in their own agent session and answer its questions, or approve this prepared workspace (`tasks/for-the-author.md`, A5).

## December 3, 2026

The author wrote "Approve A5" in the chat on December 2. The lead ran `approve --by "Chengyi Fan" --statement "Approve A5"` on the prepared workspace, and the session's permission system refused it again. The approval is still absent and nothing was applied. The author enters the commands (`tasks/for-the-author.md`, A5).

## Closed

The author entered the approval themself, with the statement "I read the preview. Every change is right.", and ran `apply` and `verify`. Revision `renumbered-82ef1104`: complete, eleven checks passed ([report](fresh_agent_verification.md), [approval](fresh_agent_approval.json)). The lead ran the independent checker on it: PASS. The six paper files are unchanged. Conditions 5 and 6 pass. For condition 2, the approval that counts is the author's own, given after the scripted one was refused.
