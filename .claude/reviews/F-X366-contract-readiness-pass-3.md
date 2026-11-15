# F-X366, contract readiness, pass 3

**Reviewer**: Codex agent contract_360_fresh, independent nonauthor of Root's plan and agent331's candidate. Prior contract passes1 and2 are consumed with their original scope. This is a design-readiness audit, not an implementation microscope.

**Reviewed**: Current canonical draft SHA256 2a5e3063d6847191dacb903d21a0fc5d8d32146de98b3f91cc3ccf7f7d67eaf6, immutable candidate3edc07ff, original oracle6e13fa84, historical Native/diagnostic evidence and combined-public1. Canonical sprint/s96.1 has F366 pending and F367 done. No approval or LOCAL completion is supplied by this report.

**Verdict**: 0 defects, 0 smells, 0 nitpicks.

## Defects

0 defects found.

## Smells

0 smells found.

## Nitpicks

0 nitpicks found. Pass1 N1 remains closed. The dependency header and descriptive reference agree on F367 at `.claude/plans/F-X366-design.md:6` and `:29`.

## Current graph and original comparison

The design premise is supported by the current concrete graph. All combined358 lower inputs match current canonical bytes except revision.rs and document.rs. Canonical revision remains pristine781a40f7. The document151b versus shipping3863 difference inspected through the production predicate consists of cfg(test) observation changes, followed by test changes. It introduces no compared model field, equality implementation or new production owner edge. Actual current `BodyContent` still derives PartialEq at `crates/rdocx-oxml/src/document.rs:10165`. The F367 local checked typed-owner set is a separate predicate at `:10201`, not an equality success rule.

Current `CT_Revision::eq` at `crates/rdocx-oxml/src/revision.rs:373` uses the original inequality operand at `:381`. Candidate `/private/tmp/s961-f366-design-candidate1/revision-candidate-frozen.rs:499` preserves all other ordered expressions, including canonical content and legacy nested revisions, and retains complete sorted prefix values and multiplicity. It changes only the paragraph operand plus scope entry. The miss/fallback at candidate `:413` executes the original Option/Arc inequality and negates its actual result. No general reflexivity, reverse-pair folding or pending success is assumed. Completed false is retained just like true.

Borrowed revision roots own the immutable paragraph allocations throughout production equality. Paragraph descendants are owned values or stored Arcs, not callback-generated temporary keys. Current `CT_P` at `crates/rdocx-oxml/src/text.rs:17301` includes properties, runs, spans, raw children, controls, revisions, equations and Ruby. Stored ordered Field paragraphs at `:2369`, borrowed cached runs at `:7331`, custom Field equality at `:8652` and private bookmark comparisons at `:9613` preserve their existing policy. Retained control originals remain compared owned data at `crates/rdocx-oxml/src/content_control.rs:1305`. Reachable prior property, table/section, drawing/textbox and math owners remain unchanged from the pinned graph audit. No compared interior mutation or user callback was found. The weak registry in revision read_context is excluded by the original expression, rather than silently certified by this optimization.

Stored leaf comparisons remain integer/unit/string/enum data. Drawing/font f64-returning projection helpers are not stored floating leaves reached by this operand. No fictional floating test or new Eq contract is needed. Mutable COW access happens outside the immutable equality root. Future F358 graph/Eq changes require renewed reconciliation, as the draft explicitly requires at `.claude/plans/F-X366-design.md:62`.

## Context lifetime, fallback and ordinary costs

Candidate `:390` checks join depth, metadata borrowing and TLS access. Inactive bypass prevents descendants joining after a failed entry. Candidate `:443` computes the original result without a held map borrow, then attempts checked storage. A failed reserve or post-comparison borrow leaves the completed bool unchanged and may repeat old expensive work. Candidate `:465` clears the final active root on normal return and unwind. Production code does not expose a borrow spanning recursive equality or guard drop. Directional address keys retain no owner allocation or registry.

TLS AccessError fallback is distinct from arbitrary initializer panic. The latter is not caught, exactly as declared at `.claude/plans/F-X366-design.md:52`. The HashMap, successful growth, prefix reference vectors and existing Field display projections are additional ordinary allocation/work. This design does not remove recursive stack use or guarantee a quota, allocation freedom or universal linear time. These limits are explicit, not new defects.

The existing unwind test at candidate `:4135` panics after a completed helper call inside an entered scope. It proves that guard's unwind cleanup, not a panic dynamically produced inside the original recursive comparator. No actual safe callback into that comparator exists in this pinned graph. Do not add a generic callback or fabricated model kind merely to claim such a test. The existing test also covers inactive borrow fallback and separate threads. Actual TLS destruction, synthetic depth overflow and true-result reserve-error execution are not credited.

## Representative proof versus current composition

All six evidence manifests authenticate every listed member: oracle3 25, candidate1 23, Native1 27, diagnostic5 25, diagnostic6 27 and combined-public1 386. Their manifest hashes are preserved in the private seal. Original45 observations match candidate45, with candidate9 actual PASS. The lower1330-byte work fixture and its31 misses/465 hits remain separate from the public1815-byte fixture.

Combined-public1 uses actual non-test candidate code, original unchanged driver body19375f43 and fixturebd589f2d. Its preserved artifact a159ce7e47521f61f6ae1069899e3ea9731364b598a366e2e4f9e5a392e7b419 compiled0 and executed1PASS with waited0. The report returned1 entry/1 bookmark, save returned5879 bytes, and OPC XML assertions reached Nested heading plus tab/page1 and anchor/PAGEREF_Toc1. See `/private/tmp/s961-f366-design-combined-public1/PUBLIC-DRIVER-BODY.txt:12` and `/private/tmp/s961-f366-design-combined-public1/HANDOVER.md:17`. Its package read-back does not call Native Document::from_bytes. No Native reopen or public graph work counters were collected.

There are five current compile-input differences against that union: lower document, lower revision, Native document, Native Field and regression source. Lower graph applicability is described above. Native current production adds the F363 physical displacement at `crates/rdocx/src/document.rs:19321`. The private Fieldd3a contains F359 retained-fragment/bookmark behavior absent from current Fielda90e, including the path corresponding to current allocator selection at `crates/rdocx/src/field.rs:3793`. This is material public-consumer composition, even though it does not change lower equality. Do not port the private Native/Field union or infer current A1 from representative PASS. The draft already retains this exact reconciliation obligation at `.claude/plans/F-X366-design.md:187`. It is known execution debt, not a new finding/story.

Historical Native/diagnostic timeouts retain their original noncompletion attribution. Actual F367 integrated LOCAL e4402085/ad8f1809 now supplies the provider prerequisite. It does not complete F366 or F359.

## Design closure and smallest next phase

No additional design fix or blocking unnamed callable was found. The proposed two private scope methods at `.claude/plans/F-X366-design.md:38` are concrete and match the candidate. Existing callers remain `opened_main_still_serializes` at `crates/rdocx/src/document.rs:28483`, drawing preparation at `:28459`, `Document::rebuild_toc` at `crates/rdocx/src/field.rs:3706`, save at `crates/rdocx/src/document.rs:30987` and reopen via `Document::from_bytes(&[u8]) -> Result<Self>` at `:29911`. Model equality still precedes the mandatory serialized comparison at `:28490`. No Source/writer permission follows equality.

The proposed LOCAL contract at `.claude/plans/F-X366-design.md:136`, read with unreduced A1 through A10 at `:94`, retains actual current public/output qualification, original semantics, work/lifetime/fallback, Source/Field/byte negatives, strict scoped checks, HLD and clean independent implementation review. It does not conflict with retaining final binding/Word/hash/RSS/timing riders. Approval remains Root's decision. These named formal executions do not all need another old-private prototype build before design approval. Representative PASS plus the original/candidate corpus justify choosing the mechanism. They do not satisfy current formal acceptance.

After approval and a normal current-Base claim, the smallest useful batch uses the existing lower revision test module and existing Native regression target. Preserve the five original oracle bodies and execute actual old-source booleans once on the claimed Base, then the same corpus and scope/work controls on the candidate. Extend the actual reserve-error test at candidate `:4181` with independent equal paragraphs: force usizeMAX, assert true/no entry/one reserve failure, then recomputation and a completed hit. This rejects a false-on-reserve-failure implementation. Retain the existing false branch.

For cleanup, add a nested entered-guard unwind with completed true/false entries and assert zero depth/bypass/entries after catch_unwind plus a fresh actual comparison. This exercises the same concrete Drop path without inventing a model callback. If qualifying TLS AccessError dynamically, an existing-module test-local TLS destructor can invoke shallow revision equality on an owned thread after the comparison TLS has been destroyed, returning the actual bool through a channel. Order initialization deliberately and prove the unavailable branch was reached. A private test-only synthetic checked-depth overflow may exercise its existing inactive path. Neither test may claim arbitrary initializer-panic recovery or product depth admission. These are bounded proposals, UNEXECUTED here.

In the same regression artifact, retain the exact1815 driver assertions, then actually call Document::from_bytes on its saved bytes. Inspect the reopened bookmark target text, saved TOC signatures and deterministic target-page layout. Existing working API examples are `crates/rdocx/tests/regression_test.rs:14175` through `:14196`. Run depth30/31/32/33 as separately observed admission/projection cases, with actual typed/raw premises and original expected output/refusal policy. Depth33 is not automatically an accepted visible heading: the existing opaque-boundary control at `:13466` must stay unchanged. Include accepted revision/control selection at `:13388`, accepted wrapper instruction ownership at `:13487`, and deletion/moveTo controls selected from actual parser policy. Do not turn this into F359 repeated-rebuild acceptance or silently require every neighbor to emit the same heading.

Current Source/Field/foreign/byte/atomicity controls, meaningful compiled mutants with exact restoration, strict scoped gates, HLD work and the actual independent implementation microscope remain required before LOCAL. Batch affected cases by existing executable rather than adding a new test binary or rerunning the old private Native union. No missing formal execution is recorded as a shipping defect by this audit.

## Limits and ownership

Correctness, contract, resource/panic boundaries, XML preservation, evidence provenance and structure checks found no new defect, smell or nitpick. Full Native/Python/CLI/Word/schema/Source/hash49/CI/SemVer/F286/RSS/timing/full verification and final review remain due where specified. Baseline49 is unchanged at a15fbb00dd2dc2f2b1574cc208a6b2709a349cd1a31c3985221f816cb2ce47eb.

This pass ran read-only source/hash/diff inspection only. No Cargo, replay, new semantic execution, Source edit, repair, canonical metadata edit or approval occurred. New dynamic proposals are UNEXECUTED. The only writes are this permitted report and its private seal. The review ends here. All ownership is returned to Root.
