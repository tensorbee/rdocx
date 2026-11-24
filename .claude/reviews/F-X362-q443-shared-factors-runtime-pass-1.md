# F362 shared factors focused runtime pass 1

Defects: 0. Smells: 0. Nitpicks: 0.

## Scope and independence

This is an independent assessment of the actual Q505 focused runtime, not confirmation of an earlier source review. Ruby authored the test-only correction and Root executed it. I authored adjacent historical F362 design and Native preparation test material, but neither these shared-factor implementations nor this Q505 correction or execution. Those earlier roles do not independently recertify their own artifacts here.

Authenticated runtime MANIFEST 9c356d25295bc89786ceddf6a463de40686b1a2bd334aa35375de6c55e9f885a and all 44 members, plus the source4 manifest 1c20ce205bfa4d0547c7f18f70c3810c9679c2dae9d387f439fc7327cba5f938 and its members. No rerun, live tree, target or process inspection was performed. The requested report was absent before this pass.

## Actual results

The requested three-crate all-target check, lower all-target strict Clippy and lower LIB compilation each exit 0. The full raw JSON streams contain no compiler-message diagnostics and each ends with build-finished success. Their commands retain locked, offline and jobs 2. Compile output contains the exact saved artifact record for the lower LIB test executable, with debug assertions and overflow checks enabled. Saved103 is 20,903,512 bytes and hashes to 22b88efc0218c7025edc59db88ca8822bf48401cb4974ce03bfbb937acc2a4c4. See .claude/scratch/F-X362-q505-empty-source-test-run-20261121/CHECK-REQUEST.json:2, CLIPPY-ACTUAL.json:2, COMPILE-ACTUAL.json:2 and SAVED-EXECUTABLE.json:43.

The actual catalogue lists all eleven requested selectors exactly once, with 1,372 total tests. Each of the eleven complete stdout/stderr pairs agrees with BODY-ACTUAL: one test passes, zero fail and 1,371 are filtered. The initial catalogue consumer mistake stopped before any body, and the correction used the existing names array without changing source or selectors. It is not a failed test or an additional qualified run. See .claude/scratch/F-X362-q505-empty-source-test-run-20261121/SELECTORS.requested.json:2, BODY-ACTUAL.json:1 and CATALOGUE-SETUP-CORRECTION.md:1.

Bodies 1 through 4 exercise the actual read-output/capture restoration, uninstalled scope, explicit record/plan merge and paragraph start controls. Body 4 now reaches the retained property-bearing paragraph, real full writer comparison, held paragraph and empty Publication checks, then both distinct Source contexts. The unchanged producer selects canonical w plus its local declaration for z-only input, while actual foreign-w plus z-Word selects z without a new declaration. Both preserve the ambient binding snapshot. These are actual passed source4 assertions, not a newly changed production policy. See .claude/scratch/F-X362-q505-empty-source-test-source-revision4-20261121/prepared/crates/rdocx-oxml/src/text.rs:52092 and :52143, and .claude/scratch/F-X362-q505-empty-source-test-run-20261121/body-04.stdout.log:3.

Body 5 records both malformed incomplete inputs as actual mismatched-end-tag Err values and the legacy/joint bad-body cases as UnexpectedElement. Body 6 records first copy Ok(189), then real normalized-result preflight refusal with identical old and new refusal text. Body 7 records successful Source construction at 177 bytes followed by matching old/new UnexpectedElement body errors. These are preserved reached errors, not accepted incomplete input or increased resource allowance. See .claude/scratch/F-X362-q505-empty-source-test-run-20261121/body-05.stderr.log:1, body-06.stderr.log:1 and body-07.stderr.log:1.

Body 9 prints the deliberate panic at text.rs:39412, but its test succeeds and exits 0. The frozen source surrounds that panic with catch_unwind, asserts Err and then asserts the final-validation writer slot restored to None. This is an expected caught unwind, not an uncaught failing body. The remaining old descendant/transport/demand/lock controls also individually pass at this same executable epoch. See .claude/scratch/F-X362-q505-empty-source-test-source-revision4-20261121/prepared/crates/rdocx-oxml/src/text.rs:39407 and .claude/scratch/F-X362-q505-empty-source-test-run-20261121/body-09.stderr.log:2 and body-09.stdout.log:3.

## Source epoch and limits

The before-to-current roster changes only text.rs from 1fd9b54e to e66ad603. All 5,567 paths and modes remain aligned, and all other 5,566 rows remain exact. Current INPUTS5567 and POST5567 rows are equal. The correction is confined to the new test's empty Source leg. The production prefix and other selected bodies remain protected. See .claude/scratch/F-X362-q505-empty-source-test-run-20261121/OVERLAY.json:2 and .claude/scratch/F-X362-q505-empty-source-test-source-revision4-20261121/forward.diff:3.

The earlier saved102 epoch remains failed and immutable: its first three bodies passed, then body 4 failed on actual w:p versus the erroneous z:p expectation, leaving seven bodies unrun there. The eleven later successes belong to the corrected saved103 epoch and do not rewrite that failure. See .claude/scratch/F-X362-q499-q503-strict-run-20261121/HND.md:3 and body-04.stderr.log:2.

This assessment supports only these focused shared-factor and old-control outcomes. It does not establish full feature or namespace/Body integration success, terminal composition, current Native whole-chain success, SourceReady, funding, provider, formal or final sprint qualification. No new findings were identified within this finite runtime scope.
