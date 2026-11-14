# F-X320 design contract review, pass 5

Independent review of `F-X320-design.md` draft revision 5, sha256 360cf4a7d2cea8350441d131b6a9ee981a86b82154280b4d614046e108979d9a, against pass 4 (`F-X320-design-contract-pass-4.md`, sha256 dd5f9473, 1 smell and 4 nitpicks), `.claude/commands/design.md` and `.claude/plans/F-X279b-design.md:237`. The reviewer is not the author. The product prototype, its mutants and their evidence are unchanged from revision 4, which pass 4 reviewed, so this pass covers the evidence route, the session package and the re-pin. As the INT asked, a new finding is raised only if it breaks the evidence gate or the plan's own rules. Every `plan:N` below is a revision 5 line. `DESIGN/` is `~/rdocx-temp-custody-20261112/s961-f320-f329-design-1` and `F322/` is `~/rdocx-temp-custody-20261112/s961-f322-design-1`.

## Verdict

Closed. No Defect, no Smell, two Nitpicks. Pass 4's S1 is closed by the INT's ruling and the observation file. Every pass 4 nitpick is closed. The F-X331 fact is correct on every case I reran, and the F-X322 core flow is unaffected.

## Pin and package verification

- Canonical is 90575e47, which registers F-X336 and F-X337. `git diff --stat 87e1958c 90575e47 -- crates` is empty. At 87e1958c `regression_test.rs` is 995e5b2f, and `fx202_paired_distinct_siblings_three_branches_and_unequal_runs` starts at `:405654`, as plan:22 and A9d say. `DESIGN/proto/regression_test.f320r5.rs` (4c36361e) differs from it only in A9d's 14-line hunk, the same hunk `regression_test.f320r3.rs` applies to 9213bce2.
- Package hashes: `F322/extras.py` 639dcdaa, `extras.r4.py` 5c6c7241, `session.py` 7e97b012 (unchanged from revision 4), and `DESIGN/F-X322-step10-draft.md` 16025829. The `extras.py` change from 5c6c7241 is confined to these:
  - the docstring
  - the `observation` output and `OBSERVATION_QUESTIONS`
  - `bookmark_paragraphs`, `thread_view` and `observation_facts`
  - the observation branch of `postflight`
  - `matches_input` over `thread_view`
  - the closing `ambiguous_repair` block

## Runs made for this pass

No build: no product source changed. In `/private/tmp/s961-f320-329-cp5-validate`, removed with `rm -r` at 2026-11-14T00:55:36Z, I reran `DESIGN/extras-validation/validate_fx320.py` on all ten cases and `validate_fx331.py`, with `python3 -I -B`, against the package's `extras.py`. Ignoring mtimes, hashes and sizes, every case's outputs and problems equal the recorded `fx320-<case>.json`, and `fx331-w2.json` is equal outright. The cases show this:
- Filled observation: authenticated, with the three answers recorded.
- Blank answer: the observation is unauthenticated and the note names `anchored_text`.
- Observation without a docx: the note, unauthenticated.
- Marker with a docx: the docx reads `ambiguous_repair: true` and `authenticated: false`.
- Renumbered comment ids and a reply marked done: both match on thread, anchors and resolved state.
- Thread unlinked, comment reopened and range moved: mismatches on all three.
- The unfilled template from step 10's `printf`: three blank answers.

## Pass 4 findings

| Finding | Status | Evidence |
|---|---|---|
| S1 | Closed. Each item of F-X279b-design.md:237 is now covered or replaced by a recorded ruling. The open: user-operated under the INT's ruling, stated with its reason in A9c. Without repair: the marker semantics, and a docx beside a marker is not authenticated. The thread, range and resolved-state observations: the user's three written answers about the comment pane. The candidate SHA: the extras preflight. The Word version and build: `SESSION.json`. Custody: `word-16.115`. The observed result: `EXTRAS.json` with the observation and the saved file's thread view. The observation also gives the ignored test the "human thread UI evidence" its reason names | plan:13, :271, :377, `F322/extras.py` `observation_facts`, step 10 draft |
| N1 | Closed. `ambiguous_repair` on the docx, which is also left unauthenticated | `F322/extras.py`, closing block of `postflight`, case `both` |
| N2 | Closed. `thread_view` compares roots in `comments.xml` order by author and text, and replies in order. It compares the root's anchor text and counts, and the root's done flag. A reply's done flag and range are recorded, not compared. The `renumbered` and `reply-done` cases match, and `reopened` mismatches on all three | plan:231, cases above |
| N3 | Closed. "Click Comments at the right of the ribbon, or choose Review, then Show Comments" | step 10 draft |
| N4 | Closed | plan:22, A9d |

## Step 10 and the three questions

The step reads in order for a user in Word 16.115. Open the candidate. Answer No to a recovery prompt and `touch` the marker. Otherwise open the comment pane, run one command that writes the three questions and opens them in TextEdit, type each answer after its colon, save, then Save As the docx. Each question has one subject: how many comments and replies the thread shows, which text the comment is anchored to, and whether it shows as resolved. The example answers tell the user what form an answer takes. `open -e` opens the `.txt` as plain text, and Command-S keeps it plain. An answer typed on the line after its question rather than after the colon reads as blank and is noted, which the step's "After each colon" already guards against.

## F-X331 fact

`bookmark_paragraphs` walks every `w:p` under `w:body` in document order with ElementTree. A self-closing paragraph therefore counts once, a start inside a nested paragraph is credited to that paragraph, and a start outside any paragraph is credited to the next one with `inside` false. On the four W2 shapes it gives `Loop` at index 1 inside, 1 inside, 2 inside after a self-closing paragraph, and 1 with `inside` false for a body-level start. The draft regex's 1 and nothing for the last two are wrong, as the plan says. The fact sits in the `fx329` kind and leaves every other `fx327` and `fx329` fact unchanged on the fixtures.

## F-X322 core flow

`session.py` is unchanged from revision 4. It reads `len(extras.OUTPUTS)`, now seven, inside the existing guard, after `SESSION.json` and `DECISION.json` are written. The new kinds run only in the optional extras step, and any exception there becomes a note.

## Nitpicks

- `DESIGN/F-X320-design.md:271`. A9c lists what is recorded but not what passes. State the expected record so the INT's decision is mechanical:
  - The docx is authenticated, with no marker and no `ambiguous_repair`.
  - `matches_input` is true on thread, anchors and resolved state.
  - The observation is authenticated, and its answers describe one comment with one reply, anchored to "Review this sentence.", shown resolved.

  These are the candidate's facts in `fx320-candidate.json`. Say also that an observation counts only beside an authenticated docx, because today it needs only the docx file to exist.
- `DESIGN/F-X322-step10-draft.md`. Word's modern comments may collapse a resolved thread in the pane. Add "If the thread is collapsed, expand it before answering", so question 1 is answered from the expanded thread.

## Not found

- The plan's own rules. The A9c route, its replacement of the CUA wording and its reason are stated once and cited from Q-F320-6. The package and pin updates are left to the INT, as the plan says.
- The product. Unchanged since pass 4, which closed D1 over twelve producer root orders.

Verdict: approve
