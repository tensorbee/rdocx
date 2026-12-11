# F-X358 ordinary COW review, pass 2

## Verdict and disposition

0 defects, 0 smells, 0 nitpicks in the bounded Q361 disposal correction. Pass1 D1 is resolved by the inspected source and retained discriminating RED/GREEN evidence. The original nonzero review remains unchanged.

This is an independent successor review by the pass1 reviewer, who authored neither the repair nor its evidence. It does not approve the draft design or whole feature. Full B1-B4, unwired raw replay, complete comparator qualification, Native/default/geometry/lifecycle work, Source resource qualification and final acceptance remain pending. Those acknowledged obligations are not findings in this disposal pass.

## Source assessment

Read q361-disposal/CHECKPOINT.md first, then pass1 and all new final/source-ready diffs, retained predecessor/fixed snapshots and affected disposer/test contexts. Source citations below refer to `.claude/scratch/F-X358-ordinary-prototype-20261120/q361-disposal/after/crates/rdocx-oxml/src/`.

At `text.rs:1865`, legacy paragraph annotations now enter the CheckedDiscard Ruby frontier. Natural RunContent::Ruby enters the same frontier at `text.rs:1880`. Its dispatch at `text.rs:1892` moves returned owned runs onto the existing Run frontier, preserving the existing iterative Field, Drawing, revision and nested-owner teardown.

The private helper at `ruby.rs:425` consumes source_fact with Arc::into_inner and retains a final fact's baseline handle for teardown. It then consumes current and optional baseline state handles with Arc::into_inner. Only an allocation actually returned as uniquely owned supplies child vectors. No clone, Arc::make_mut, detachment, mutable access to a survivor or new physical/source ownership is introduced. RubyState's remaining properties and byte vectors contain no model descendants requiring frontier traversal.

When current and baseline share one state, consuming the first handle leaves the second available to supply that allocation exactly once. Detached current and baseline allocations are each eligible for their own final teardown. If another live owner remains, its children are untouched. Under concurrent checked disposal, every consumed handle uses Arc::into_inner, so the final shared allocation is obtained by one consumer instead of being recursively dropped after competing failed uniqueness checks. The shared source-fact case likewise transfers its baseline handle only to its final consumer. Nested Ruby children return through the same frontier.

The baseline participates here solely because its memory must eventually be released. No WordOwner/resource/input walk was changed to enumerate it. document.rs is unchanged. Public ordinary Drop behavior is outside this private checked-disposal repair and is not claimed as newly qualified.

## Test discrimination

The new counter at `text.rs:1833` observes actual popped Run and Field frames in the disposer loop. It is dormant outside explicitly armed tests. It does not award visits at Ruby/helper entry or substitute expected constants for traversal.

The unique legacy/natural fixture contains four real16-Field chains and expects5 Run frames plus64 Field frames. The corrected predecessor differs only in the original paragraph drop and absent natural-Ruby dispatch. Its Ruby implementation and all new assertions are byte-identical to fixed-v2. It compiles, positively discovers the exact test and fails the reached assertion with actual `(1, 0)` against required `(5, 64)`. This is meaningful behavioral RED without stack exhaustion.

The other new cases check a surviving shared owner followed by final release, distinct current and nested-baseline descendants, and concurrent shared release. They assert actual aggregate visits and weak-reference expiration. The concurrent total `(3, 16)` requires the one child allocation to reach the frontier once across two outer Run owners. The bounded test does not claim exhaustive scheduling coverage. The inspected ownership algorithm supplies the complementary interleaving argument.

The two retained COW tests and two existing deep-owned/concurrent-source disposal controls remain unchanged. Together with the four new bodies, their retained fixed runs each report one passed, zero failed and zero ignored. This is eight selected bodies, not a whole-suite pass or general resource campaign.

## Evidence authentication

Fresh read-only hashing matched all42 original milestone manifest entries and all65 Q361 manifest entries. Each Q361 beforeimage matches the original milestone afterimage. Recomputed complete final diffs match the retained diffs, including the empty document.rs delta. Live private source, fixed-v2 and final afterimages agree on all three hashes:

- ruby.rs: `05052ad695dbef3ce18a422c997169b23f687b32b52c988d9d37d57b93dc1453`.
- text.rs: `98aed65ba524ca93daea9b6b6c7ec09f55ef0db9c63c67b1a70fb7c4f49bce7e`.
- document.rs: `c3e4a811248e4751dda46e4308916ccddc92bbf69c18497dc644f2bf435405c0`.

The initial Cargo stream reports duplicate into_discard_runs definitions and build-finished success=false. It is preserved setup feedback, not semantic RED. Removing that duplicate retains the test fixtures and intended policy.

The corrected predecessor stream ends success=true, with its selected nonfresh Cargo artifact row matching RED2-ARTIFACT.json. Its retained executable hashes to `0eeadccfab3be95cc6b97049a305215e814a8a13418eda7d71859f9b75558bea`. Discovery contains the exact requested case. Raw body output records0passed/1failed/0ignored and the stated frontier mismatch. RESULTS.json records compiler0, discovery0 and body101. The predecessor's unused Ruby-variant warning is visible in the raw JSON diagnostics and does not receive semantic credit.

The fixed stream ends success=true with no compiler-message diagnostics. Its exact fresh artifact row matches FIXED-ARTIFACT.json. The target artifact and retained fixed executable both hash to `22319c4313265d51f1ba0bc4d6a4934d613887886d08dbf6c5dac3daaea7d37b`. Discovery contains1358actual tests and all eight exact selectors. All eight raw body logs report one passing test and have empty stderr. Their recorded exits are0. Source/build/discovery/body identities therefore agree with the bounded checkpoint claims.

## Counts and handback

- Defects: 0.
- Smells: 0.
- Nitpicks: 0.

Only read-only source, log, hash and diff inspection plus this report write occurred. No candidate execution, compiler, tests, old helper execution, process probes, remote calls, Git mutation, source/plan/shared-record edit or held-worktree access occurred. The review ends here without remediation or execution authorization.
