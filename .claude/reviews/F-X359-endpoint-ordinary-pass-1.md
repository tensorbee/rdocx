# F-X359 ordinary shared-endpoint review, pass 1

## Verdict and scope

0 defects, 0 smells, 0 nitpicks in the bounded ordinary shared-endpoint milestone. The changed geometry fold and its caller/index/insertion use preserve the inspected selection and error behavior. Retained evidence supports the stated local RED/GREEN and P9 observations.

This is an independent review by an agent that authored neither the source nor its evidence. It does not approve the draft contract or whole feature. Full B1-B3, complete P1-P10, meaningful mutants, normal-regression controls, scoped verification, formal lifecycle and final gates remain unperformed as recorded. Those acknowledged future obligations are not artificial findings here.

## Source assessment

Read HANDOVER.md first, then the applicable current F359 contract and the complete new source/test delta against Source3 and RED, with retained snapshots and affected caller, factory, selection, bounds and insertion contexts. Source citations below refer to `.claude/scratch/F-X359-ordinary-prototype-20261120/GREEN/crates/rdocx/src/field.rs`, whose bytes match the frozen private source.

The fold at `field.rs:13807` visits each supplied end and begin endpoint once. Per paragraph, it stores the maximum end_run_end as optional start and minimum begin_run_start as optional end. Defaults apply only to absent endpoints in the bounds helper at `field.rs:13830`. No paragraph default seeds an extremum and no clamping changes a present endpoint. The extra control checks encounter-order reversal, values outside fallback bounds, absence and a present zero endpoint.

The index constructs that map once at `field.rs:14308`. Its caller moves the owned map out alongside retained selections at `field.rs:3792` and shares it with boundary classification at `field.rs:3846` and insertion at `field.rs:3913`. Key membership replaces the former begin-or-end predicate. A present optional start replaces the former end-boundary predicate at `field.rs:14510`, including a zero endpoint. These substitutions preserve the prior max/min and boundary rules.

Invalid unrelated intervals still decline index qualification at `field.rs:14372`. Insertion still checks missing paragraph keys before selected bounds at `field.rs:14498`. The lazy-priority test retains both exact refusal assertions. Existing same-operation factory construction and index/fragment/model identity checks remain intact. The endpoint map supplies geometry, not source or model authority. Recursive XML rewrite paths reenter the operation and reconstruct its geometry rather than carrying offsets into rewritten XML.

The map retains at most two paragraph keys per supplied span. Its construction and lookups introduce real hash-table allocation and hashing work. The endpoint counter measures endpoint visits, not those costs, whole-operation complexity, timing, RSS or peak allocator behavior. The handover explicitly retains these limits. No broader performance claim is accepted by this review.

## Retained runtime and custody assessment

Fresh read-only hashing matched every MANIFEST entry and all 5567 frozen source inputs. Full in-memory hunk replay of source3-to-green.patch and red-to-green.patch reproduced the retained GREEN source exactly. The frozen Field hash is `8c06562a4dd9419d99d75957b1e2123c38723c770d56daf7d9eca2ac9d41e346`. The normal regression file remains the recorded Source3 afterimage and Native document.rs remains unchanged.

Actual RED and GREEN Cargo streams both end build-finished success=true, contain zero compiler-message diagnostics and include their recorded nonfresh selected library artifacts. Their retained executable hashes match the artifact records, RED `2118df36d852707108b8246c67039e682d019843e363679969c5506eaed4bff3` and GREEN `3f8728a00aa2fe5ab241085004549d12cb09da4e697ab052d700972e6aefb8ad`. The GREEN target artifact also matches its retained copy.

The common geometry test slice, including its test attribute, is byte-identical between RED and GREEN and reproduces the recorded `af6c3eabed71d612ba029c03ec3a564434c39d340372c3d7e3e4c8d5d2060f31` hash. RED discovery positively lists one test. Its body exits101 only after emitting all 39 work rows and reaching the desired-work assertion. The largest family records1440 visits against required24. All twelve depth/namespace partners precede that failure. GREEN records two endpoint visits per TOC in all27 paragraph/history/TOC rows and zero in the twelve no-span partners.

All seven final exact selectors have positive one-test discovery and body exit0 with one passed, zero failed and zero ignored. These include geometry, lazy priority, target-free/name work, extrema and three P9 public consumers. Target-free still reports one index pair visit, two endpoint visits and zero new ID requests. Its remaining pair work stays pending, not silently fixed.

Decoded the actual P9 saved XML frames and compared them with the previous retained Source3 raw frames. Each first/live/reopened triple is equal, and all prior hashes match: block `2eddcc9a`, positive `2f8548e7`, negative `fff06d10`, using the full digests in RESULTS.json. The original bodies retain public marker, target, page, property-byte and allocation assertions. Positive and block allocation counts remain0/0/0, negative1/0/0. No normal integration-regression binary was rebuilt or rerun in this milestone.

The misplaced-test attempt retains four compiler errors and three warnings. Its numeric terminal exit was not retained, and none is invented here. It is setup feedback, not semantic RED. The incorrect extrema selector really lists zero tests, although the harness itself exits0. The combined discovery command rejects that outcome and the corrected name is positively discovered before execution. No zero-test result receives passing credit.

## Counts and handback

- Defects: 0.
- Smells: 0.
- Nitpicks: 0.

Only read-only source, log, hash and in-memory diff inspection plus this report write occurred. No candidate execution, compiler, tests, OS/process probes, old helper execution, remote call, Git mutation, source/plan edit, held-worktree access or F358 private-source access occurred. The review ends here without remediation or execution authorization.
