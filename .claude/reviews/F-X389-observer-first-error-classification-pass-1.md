# F-X389 observer first-error classification, pass 1

## Scope and authentication

Independent affected classification of the actual run10 observer failure. This reviewer authored neither the observer test nor the relevant production guard. Read the sole F389 contract, actual observer body, applicable revision guard sequence and worker progress. No source, expectation or contract is changed by this report.

Actual evidence directory is `../rdocx-s961-f-x389-codex/.claude/scratch/F-X389-remaining-three-body-run10-20261127/`. It has direct raw receipts rather than a sealed HANDOVER/manifest. Independently verified all four started/waited receipts and every recorded stdout/stderr byte count/hash. Independently checked all35 source/config entries against the actual worker files, exact global PRE/POST and each command's PRE/POST records. comparison.rs is72838896aaceea3ba2e5d1b56171a78dd480aaaefd19118121c6119b51c066c4 and revision.rs is57bb9faaba800f79ce4d95b142545b693caac15b447c949747cd5beb2fee4bf2. Artifact PRE/POST metadata is identical. The executable itself was not inspected or executed by this reviewer.

The actual six-command request stopped after four commands: three catalogues returned0, then observer BODY1 returned101. BODY2 alias/properties and BODY3 complete-field carrier were never launched. Actual evidence: `RESULTS.json:3`, `RESULTS.json:5` and `BODY1.RECEIPT.json:13` in that directory. Full BODY1 stdout reports one failed test and zero passing tests. No aggregate observer pass or alias/carrier runtime coverage follows its catalogue entries.

## Defect

### D1, Q-S961-INT-1127 proposed, nontext negative expects a later error than its input can reach

Citation: `../rdocx-s961-f-x389-codex/crates/rdocx/src/comparison.rs:46624`.

The negative intentionally selects the entire qualified preceding run, not its text leaf. It calls `resolve_story_xml_with_leaf_ranges` on that full run at46618-46622, obtains an actual error, then wrongly requires the later paragraph-merging refusal. Actual stderr ends with the assertion's left value `comparison range has no qualified text-leaf owner` and right value `comparison leaf transport does not admit paragraph merging`. Citation: the evidence directory's `BODY1.stderr:814` through817.

The test correctly identifies a nontext input. The existing API first parses the tree and validates every observation range as an exact whole element. It then requires qualified t/delText with no element children under a qualified run. A whole r fails that admission check at `../rdocx-s961-f-x389-codex/crates/rdocx/src/revision.rs:841`, returning the observed qualified-text-leaf error at851. Only successfully qualified leaf indices reach rendering at858. The paragraph-merging refusal belongs to the later renderer at3360. There is no supported reason to bypass the early qualification guard for this input.

The approved observer exception requires actual whole qualified t/delText observations under qualified runs, Accept/Ids, and no observation intersecting the selected terminal pair at `.claude/plans/F-X389-design.md:121`. Its nontext refusal language at123 does not authorize a whole run as a valid leaf or reverse the existing guard order. This is a negative-test first-error expectation defect. It is not a demonstrated product defect, an admitted nontext observer, or a semantic failure of the bounded merge exception. The full-run fixture is valid as a negative leaf-admission control, but unqualified as a deciding test of the later merge guard.

## Actual reached and unvisited coverage

Read the entire observer body at `../rdocx-s961-f-x389-codex/crates/rdocx/src/comparison.rs:46455`. Before the failed assertion, execution necessarily completed its real compare/save/reopen, selected one actual preceding inserted text leaf, obtained the public revision IDs and passed the Accept/Ids retained-range/content mapping assertions. The Reject and All tests passed their exact merge refusals, as did the actual in-chain delText refusal. The ordinary no-observer/no-change control passed. The missing-partner, trailing-table and interposed-table negatives each retained the real preceding leaf and passed their expected merge refusal. These are reached assertions within a failed test body, not separately passed test bodies or full feature acceptance.

The full preceding-run call actually refused, then its wrong expected error aborted the test at46624. The subsequent matching-author scope refusal at46625-46631 remains unvisited in this epoch. Both remaining requested test bodies also remain unvisited, as explicitly recorded in run10 `RESULTS.json:5`. Do not infer their results from the earlier successful catalogue lookups or this source inspection.

## Bounded recommendation

INT should register the supported test finding under F389 using provisional Q1127 and disposition the exact test-only first-error correction. Retain the whole-run negative and require the actual existing qualified-text-leaf admission error. Keep the separate qualified-leaf negatives that genuinely reach the merge guard, including the currently unvisited Author control. Do not broaden accepted observations, reorder guards, change product errors or replace the invalid full-run range with a leaf just to reach the originally expected message.

Preserve the original failed run10 raw data and source epoch. Any corrected source requires affected review and a separately authorized actual observer run. Actual observer GREEN and later alias/carrier execution remain pending. No other story contract, Source rule, baseline or final gate is waived.

## Smells

0 smells.

## Nitpicks

0 nitpicks.

## Verdict and end

1 supported test-expectation defect, 0 smells, 0 nitpicks. No supported product fault. Only this assigned report was written and prose-checked. No source/test/plan/status/scratch/Git change, Cargo/native/helper/fixture execution or target/process inspection occurred. END releases the report-only lease and returns disposition to INT.
