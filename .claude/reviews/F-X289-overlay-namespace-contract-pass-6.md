# F-X289, overlay-namespace-contract, pass 6

**Reviewed**: `/private/tmp/s961-f289-overlay-namespace-proposal-1/A17_PLAN_DELTA.patch`, sha256 `cc3fcb95a3a0c1dd3c846668bb5bfacbcba42b050691dc21cb2168d0f3345ebd`, against canonical HEAD a8c85ef8.

The live `git diff .claude/plans/F-X289-design.md` in `/Users/atulsharma/Documents/projects/tensorbee/rdocx` is identical to the patch apart from the index line. `git status --short` shows that plan file as the only modified path.

Also read: the canonical `.claude/reviews/` listing, `.claude/scratch/S96.1-design-inputs/f-x289/` and its `CUSTODY-overlay.sha256`, and the a8c85ef8 adoption paragraph (plan:731-737).

Scope is only the applied A17 correction. Nothing was executed.

**Reviewer**: claude independent contract reviewer subagent
**Verdict**: 0 defects, 0 smells, 2 nitpicks

## Prior finding status

| ID | Status | Evidence in the delta |
|---|---|---|
| S7 | Closed | The S1/N5 disposition paragraph (patched plan:627-636) now groups only the bookmark insertions at 12092 and 12104 as inserted once and retained. It states that the roots inserted at 13085 and 13093 ("whole properties that carry tabs") keep their first-insertion closure, but that on the next rebuild their stops are existing children of a retained tabs root, reach 13116 and are repaired by the scope-aware rule. This matches field.rs:13085, 13090-13094, 13114-13120 and 13219-13237. The D2 topology paragraph is unchanged and still true. |
| N9 | Closed | The A17 rejected-implementation cell now names both "the current redundant closure on a one-entry repeat" and "any repair that reclassifies or rewrites the inserted tabs root on repeat". The row is labelled a defect control, RED before and GREEN after, which agrees with run 005 (1363, 1434, 1434) and throwaway run 001 (1363 three times). |
| N10 | Implementation obligations remain, plus one adoption-time item (N10 below) | The stale `THROWAWAY_PROVENANCE.txt` label and the rerun of final evidence at the committed source stay implementation obligations. The delta does not need to restate them. |

## Confirmation that nothing else changed

The delta has five hunks, all inside the overlay amendment:
1. the disposition paragraph (S7)
2. the A17 row (N9)
3. "A17 and A18 must be GREEN before and after" becomes "A18 must be GREEN before and after" (patched plan:700)
4. the one-entry raw delta sentence (patched plan:713-715), an instance of the existing per-stop 71-byte rule
5. the appended A17 correction provenance paragraph (patched plan:743-752)

The A15, A16 and A18 rows, the mechanism, the D2 exemption decision, the carriers and exact-four references, the hash expectation, HLD placement, riders and the earlier adoption paragraph are byte-unchanged. The added prose has no em-dash, en-dash or semicolon. The correction paragraph's claim, that revision 4 proved only topology stability and that topology stability still holds, matches pass 5.

## Defects

None.

## Smells

None.

## Nitpicks

### N10. At adoption, retain the evidence and reviews the correction paragraph cites, as the revision 4 adoption did

The new correction paragraph cites `/private/tmp/s961-f289-overlay-fix-1/runs/005-prerepair-A15-A18-final` and `../reviews/F-X289-overlay-namespace-contract-pass-5.md` (patched plan:744-751). Canonical `.claude/reviews/` currently holds overlay passes 1 to 4 only, so the pass 5 link does not yet resolve. The revision 4 adoption commit added passes 1 to 4 and retained its packet under `.claude/scratch/S96.1-design-inputs/f-x289` with `CUSTODY-overlay.sha256` (plan:731-737).

The same practice applies to this correction:
- Add pass 5 and this pass 6 to `.claude/reviews/`.
- Retain `A17_CORRECTION.md`, `A17_PLAN_DELTA.patch` and the decisive fix evidence beside the existing packet, with custody lines. The fix evidence is `CONTROLS.json`, `runs/RUNS.json` with run 005, `throwaway-runs/RUNS.json` with run 001, `OVERLAY_BEHAVIOR.patch` and `field.rs.prerepair-with-tests`.
- Point the paragraph at the retained path rather than `/private/tmp` only.

This is the only N10 item due at adoption time.

### N11. The correction does not restate the worker acknowledgment

The revision 4 adoption paragraph requires the running worker to acknowledge "this revision" before any affected source change (plan:735-737). The correction changes A17's expected pre-repair verdict and the RED/GREEN obligations that the worker's tests encode. A short clause in the correction paragraph would bind the acknowledgment to the corrected text and close the `.claude/commands/design.md` closure item 5 trail, for example: "The running worker acknowledges this correction in its progress record before continuing."

## Not found

- No change outside the stated scope.
- No new contradiction with the run evidence reviewed in pass 5.
- No change to the patch rule, helpers, scan exemption or hash expectation.
