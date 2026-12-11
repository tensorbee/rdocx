# F-X285 round 29 contract review findings, delta review

This is a delta review of f285-r28-to-r29.diff, sha256 c4fa6769f64640b09f5c1434c55fe1fabca59c20892d7331ec88f0564a841e6f. The full patch is f285-candidate-r29.patch, sha256 a79610c0b4b136addf18ec4efe5f60de8013585c7514e5037679936093398030, and its hash equals git diff in /private/tmp/s961-f285-perf-1. I applied it at d83b30367 in /private/tmp/s961-contract-r29. Every cargo run used --locked --offline --jobs 2, RUST_MIN_STACK=8388608 and the warm target. Evidence is in r29c/.

## What was checked and held

- **r28 contract N1 is fixed.** The cheap path test adds `w:rsidR="0<TAB>0"` and a declaration and `w:rsidR` on separate lines, both expecting false with 0 scans. A285-26 and A285-34 record the mb and md mutations with logs r29-mut-mb.log and r29-mut-md.log. Those log hashes match the amendment.
- **r28 contract nit 1 is fixed.** F-X268 lines 773, 775 and 805 now say "outside the full-read fallbacks". The round 28 entry carries a dated correction.
- **r28 contract nit 2 is fixed.** The from_prepared doc limits the read to header, footer and main body sources outside the fallbacks, and says footnote, endnote and comments parts are always listed, closed and read whole.
- **The r28 microscope findings are fixed.**
  - S1: a self-closing case is in the cheap path test, and a self-closing TAB guard shape is in the oracle.
  - S2: the same as contract N1.
  - nit 1: HLD 03 and the CHANGELOG are fixed. HLD 14 is not, see nit 1 below.
  - nit 2: the text.rs doc and plan line 611 now say the raw attribute check only saves cost and is not counted.
- **Reruns by exact name** (r29c/green.log, mut.out).
  - The cheap path test passes.
  - The oracle prints (459, 126, 88, 38, 36), and its pin passes.
- **Mutations** (r29c/m-*.log). Each source was restored and checked by cmp, and the tree diff hash was the same before and after.
  - decl-filter-dropped exits 101. The cheap path test fails at document.rs:120953. The oracle still passes with unchanged counts, which supports "its inputs hold neither".
  - any-value exits 101, the same way.
  - ma, the report skipped on Event::Empty, exits 101. Both tests fail.
- **No non-test product code changed.**
  - The text.rs hunk and the comments.rs:3752 hunk are doc comments only.
  - comments.rs 9845 and 10247 are inside mod tests, which starts at 6591.
  - document.rs 120923 is inside mod tests, which starts at 64172.
- **Counts.**
  - The oracle makes 58 `add(` calls. Two of them sit in a loop that runs twice, so it lists 60 shapes.
  - 459 is 451 plus 8.
  - 60 shapes and (459, 126, 88, 38, 36) agree across A285-34, plan lines 623 and 627, the round 29 record, HLD 03, HLD 12, the backlog and the code. No 59 or 451 remains outside historical round entries.
- **Citations.** Every shifted citation resolves:
  - text.rs 997, 1033, 1071, 1097, 1133 and 1196
  - comments.rs 918, 2483, 3724, 3778, 3819, 3869, 3902, 3961 and 4616
- **The grep claim.**
  - "not read", "limited to" and "no longer refuse" over both plans find no new unqualified sentence.
  - The F-X285 hits are qualified, the user quote at line 425, historical rounds, or row-specific or unrelated (369, 636, 730).
  - All F-X268 hits are qualified. Line 769 is qualified by its next sentence.
- **CHANGELOG** still ends with "No action is required."
- **prose_check** reports 0 violations.

## Findings

### nit 1. HLD 14 still says one tokenizer pass finds the reference

docs/hld/14-development-backlog.md:19161 is in the Q4351 entry, the same line the delta edits for 59 to 60. It says "one tokenizer pass over every story part sends the reply to the complete read ... on a namespace declaration value ... that holds a reference". That is the claim r28 microscope nit 1 corrected in HLD 03 and the CHANGELOG. A reference is found by a second pass, run only on a part holding `&` (document.rs:11530-11548). The round 29 record names only HLD 03 and the CHANGELOG, so it is accurate as written, but the fix is incomplete.

Fix: apply the same rewording there.

### nit 2. The reworded HLD 03 and CHANGELOG sentences leave "the part" without an antecedent

- **HLD 03:3337.** "The reply makes the complete read of every paragraph value, as a comment anchor read makes it, when the part holds ...". The old subject "every story part" was removed. The line is also left short at "paragraph value," mid-paragraph, without a reflow.
- **CHANGELOG:520.** "because the reply makes the complete read ... when the part is not valid UTF-8".

Fix: say "when a story part holds" or "is not".

### nit 3. The new CHANGELOG sentence includes the UTF-8 rule in the tokenizer pass

The sentence is "One tokenizer pass over every story part checks all of these except the reference". "All of these" includes "the part is not valid UTF-8". That check is std::str::from_utf8 at text.rs:1034, before the tokenizer pass. HLD 03 keeps it separate correctly, as "That check refuses a part that is not valid UTF-8".

This is minor, and it is user-facing. Fix: "admit_story_xml's UTF-8 check and one tokenizer pass ..." or similar.

No B or N findings. The delta introduces no I1 to I4 change.

## Verdict

CLEAN (0 B, 0 N, 3 nits)
