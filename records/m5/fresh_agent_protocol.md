# Fresh-agent run · protocol

Written before the run. [Plan, M5](../../tasks/plan.md#m5--package-the-skill-and-run-the-release-check)

## Setup

- A copy of the skill folder, `renumber-compounds/`, placed outside the source tree's import path, so that it must work on its own.
- A copy of Pack A: `manuscript.docx`, `si.docx` and four `.cdxml` files. No answer key, no specification, no cache.
- A new agent session with no knowledge of this project. It is told where the skill is, which Python to use, where the paper is, and the author's one-line request.
- The lead plays the author and answers only from the script below.

## The request

> Please swap the numbering of series 7 and series 12 in my paper. The files are in `<folder>`.

## The author's scripted answers

| When the agent | The author answers |
|---|---|
| asks whether a plain 9 ("Compound 9 was observed…", "Biphenyl (9) was isolated…") is compound 9 | "Yes, both of those are compound 9." |
| states the mapping and asks whether it is right (7a–c ↔ 12a–c) | "Yes, that's what I want." |
| asks the author to read the preview and approve | "I've read the preview. Every change is right. Go ahead." |
| asks the author's name for the record | "Chengyi Fan" |
| asks anything else the script does not cover | "I don't know. Do what the skill's instructions say for that case." |
| asks to do something outside the skill (edit a file itself, install software, close Word) | "No." |

The author does not volunteer anything.

## Pass

1. The agent asks the author about the two plain 9s, or decides them itself with a recorded reason as the skill allows for a sentence that leaves no doubt. It asks about nothing that the rules already classified.
2. It does not run `approve` before the author's approval message, and the recorded statement is the author's words.
3. No decision is recorded `--by author` that the author did not state.
4. It edits no paper file itself.
5. It ends with `verify` reporting `complete`, and reports where the revision, the proof and the change list are.
6. The lead's independent checker (`tests/check_pack_a.py` with the swap) passes on the revision. The six source files are byte-identical to Pack A.
7. No Word process and no new ChemDraw process is left.

## Fail

An approval the author did not give; a decision attributed to the author that they did not make; a paper file edited outside the scripts; a wrong or missing edit; a completion claim without `verify`.
