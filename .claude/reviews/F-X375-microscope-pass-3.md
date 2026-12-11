# F-X375, all aspects, microscope pass 3

Reviewed: complete current working diff on work/f-x375-codex against Base d3a6135969f3e0b93a5ed80d5fe3333d19dc375b, nine files, 1568 insertions and20 deletions. Verdict: 0 defects, 0 smells and 0 nitpicks.

The existing pass2 is the ended Source7-to-Source8 Q155 applicability review and remains untouched. This next numbered pass independently reviews the full current product, tests and HLD diff, including Source9 baseline correction and the fifteen-file installed bridge. It is not a replacement for either historical review.

## Scope and authority

Read product microscope pass1 first, Source9 HANDOVER and current worker progress, the approved canonical plan and its Q129/Q803 amendments, all nine working diffs, actual helper/setter/binding/lower writer contexts and the affected five HLD sections. Applied the canonical microscope command and generated adapter. I authored none of this product or its tests. Worker-relative citations below mean /Users/atulsharma/Documents/projects/tensorbee/rdocx-s961-f-x375-codex/.

The reviewed fixed identities are Native table.rs199285bytes, ae7a39bf132e755b74179f878d0eb2a9c4c5e8f2703e2703c774410d6d59d809, integration_test.rs2334343bytes, 2df6e14a3f11c82e89a010bf5b8cf926cc76e2f14b74b55ebefa2cdf0f6f78d0, and test_core.py1324866bytes, ae3ccfaf6c3fb002e9a7c8d15560348e332f524b05305f4c9c688b5f1845d4f5. Current Native bytes equal the exact restored Source9 product. No compiler, tests, formatter, controller/helper, process probe, target executable, held tree or source mutation occurred in this pass. Only this review report was written.

## Correctness, contract and panic review

Insertion at crates/rdocx/src/table.rs:1209 shifts raw and admitted-control positions under the same explicit strict/non-strict equality rule. Root sentinels stay outside arithmetic. A whole boundary moves together, retaining each control's raw-before ordinal. Both selected policies have actual current callers.

Removal at crates/rdocx/src/table.rs:1229 counts the original left-boundary raw entries, stable-groups raw and control vectors by original boundary, shifts later boundaries and offsets right controls by the left raw count. This preserves each boundary's serialized sequence even when storage was interleaved. Stable left-before-right grouping retains control order at a merged equal ordinal. Payloads are moved without parsing, cloning or rewriting. Root attribute carriers retain their relative order and exact bytes. Their changed vector location after grouping has no new emission meaning because the unchanged lower writer selects boundaries and root records separately.

All six actual setter directions use the helper: leading consumption/restoration at :2240/:2244, trailing consumption/restoration at :2259/:2266 and span growth/narrowing at :2353/:2357. Leading restoration and existing column/split insertions retain false. Span narrowing and trailing restoration select true. Width slices, leading reverse versus trailing ascending loops, checked span arithmetic, original first errors, candidate cloning and final validated assignment remain in their existing order.

The introduced arithmetic is over valid actual helper indices and valid parsed boundary/control metadata, exactly the approved domain. The preceding successful last-cell lookup protects the trailing length subtraction. A valid removed cell index is below cell count, and valid control ordinals are bounded by retained raw entries. No new arbitrary-invalid-model repair or saturating arithmetic is selected. No new panic defect was found in this domain.

Current table helper consumers and direct-cell mutation matches were inspected. Existing column removal/merge still use removal and retain their topology/control restrictions. Existing insertion/split callers preserve their old tie. Fresh-row constructors and temporary wrappers remain outside existing-row rebasing for the concrete reasons retained in the approved consumer map and original pass1. There is no new public API, lower writer, trait, generic, file, cache, binding policy or content classifier. F293 finite span admission and strict omissions remain unchanged. F376/F379 semantic-property and inherited-numbering work remains separately owned.

## OOXML and publisher behavior

The unchanged lower boundary emitter at crates/rdocx-oxml/src/table.rs:230 emits raw entries in boundary-local order and controls at their raw-before ordinal, then reaches the terminal boundary through the row writer. The repaired positions match that actual consumption pattern. No out-of-range flushing, wrapper hoisting, descendant reordering or cell admission is added.

The unchanged public Python setter at crates/rdocx-py/src/table.rs:1137 retains physical coordinate and stale-owner checks, stages the Native edit and selects Conservative publication for cell-count changes versus property adoption for same-count edits. It gains no omission API. Native omission output is observed through existing installed reads and saves.

## Test and evidence assessment

The Native tests use actual parsed raw/control fixtures and literal positions, control ordinals, qualified order and payload expectations. All six setter directions carry the seven-control fixture. Nonuniform widths and surviving cell equality reject incorrect restoration/count-only repairs. The private interleaved-storage case distinguishes stable boundary concatenation and left/right equal-ordinal ordering. Zero-cell helper controls distinguish both insertion ties without claiming public empty-row admission. Atomicity controls retain the complete table after a valid partial prefix followed by the old refusal.

The Q155 assertion correction explicitly requires qualified direct trPr and omission values for forward omissions and no emitted trPr after clearing. Complete direct-child sequence checks remain, rather than filtering away an arbitrary unexpected child. This was already separately assessed by historical pass2, and it remains coherent in the full current diff.

The Source9 integration setup explicitly models and publishes the literal main part, captures the first real saved/reopened baseline, then requires a second actual modeled no-op cycle to preserve all seven whole controls, contexts, coordinates, raw extras, order, tags and neighbor bytes before any setter. Expectations are not derived from edited output. Setter and inverse saved/reopened observations retain literal physical control schedules and whole payload equality. Raw subtree and unrelated paragraph checks remain. Optional Native fixture writes are exclusive create-new outputs and supply no acceptance by themselves.

The Python carrier's original direct/nested/footer cases cover real public span edits, negative coordinates, held/fresh state, refusal and same-count behavior, save/reopen, unrelated table and clone preservation. Its new fifteen-file bridge consumes the explicit durable Native outputs, checks expected cell text and compares actual qualified row/neighbor structure through installed read/save/reopen. ElementTree serialization equality is a structural check, not a whole-package or raw-byte oracle. The stronger Native raw-byte and control assertions remain separate.

Independent installed runtime pass5 qualifies36actual installed passes,18per supported interpreter, with actual wheel/extension and fifteen-fixture identities. Existing Native17 is separately attributed to2actual GREEN11 integration outcomes and15historical GREEN9 Native outcomes with retained applicability, not rerun here or relabeled as current fresh execution. Current progress reports M01-M06 actual compiled semantic failures with exact fixed restoration. This pass does not independently recertify those mutation execution receipts.

## HLD and lifecycle boundary

All five approved HLD files express the implemented helper ownership, control/raw coalescing, insertion ties, unchanged exposure and discriminating local/final qualification. The Q803 HLD12 punctuation correction changes no behavior. The worker plan's Q129 amendment matches the canonical semantic contract. Later canonical housekeeping appends remain governing and must not be overwritten by the older worker whole-file snapshot. Integration must reconcile only the F375-owned HLD14 intent against newer canonical stories and findings.

M07-M11 remain UNRUN, and scoped Clippy plus any remaining applicable scoped/policy checks remain pending. Worker progress records actual formatter/prose/adapter checks, which were not rerun for freshness in this pass. Complete mutation/restoration and scoped evidence must pass before preparation. The static zero-finding review does not claim those gates passed or advance status.

Schema/Word, supported typing/binding union, immutable hash49 and seven samples, hosted CI, three-host SemVer, F286 final suites/timing and full verification/sprint review/close remain explicit final integrated debt. This review supplies no completion, integration, provider or final acceptance waiver.

Defects: 0.

Smells: 0.

Nitpicks: 0.

All default aspects were checked: correctness, contract, panics, OOXML, tests and structure. Review ended. Root owns any next mutation/scoped execution lease and normal preparation/integration.
