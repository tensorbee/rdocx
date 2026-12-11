# F-X359 ordinary regression variations contract, pass 1

Independent review of field_text_review's 70-line ORDINARY-REGRESSION-VARIATIONS-PROPOSAL.md against the frozen current Field/regression source and the existing mutant-readiness report. Verdict: 0 defects, 0 smells, 0 nitpicks. Ready for bounded test-source preparation and its separate review, not compiler/test authority or established variant kills.

Root supplied fresh report preflight1f7bf6. I did not author the reviewed proposal or F359 source. All variations and four proposed bodies remain uncompiled/unexecuted. This review performs no compiler, test, candidate, old helper/controller, process probe, Git or remote operation. Only this designated report is written.

## Defects

0 defects.

## Smells

0 smells.

## Nitpicks

0 nitpicks.

## Frozen source and scope

Direct hashing verifies current `/private/tmp/s961-f359-ordinary-source1/crates/rdocx/src/field.rs` is `09c4076f1f6b77cc0143c05e3b41a6443609bc88e4b9edbeacfd48496891729f`, and current `crates/rdocx/tests/regression_test.rs` is `6bccb618fb624f45bc58605244238744e82e30c77df4110bf25298fe0bd6319c`. The proposal correctly pins the latest regression beforeimage instead of restoring an older functional full file, at proposal `:7`. Current source citations below refer to that private root. Production operations are inspected for applicability only, not executed or independently approved in this report.

The three proposed LIB selectors and one ordinary regression selector use existing entrypoints/helpers and require their own actual source preparation. The prior readiness report's M3/M6/M9 limitations are acknowledged rather than relabeled kills. See `.claude/reviews/F-X359-mutant-readiness-ordinary-pass-1.md:23`, `:39` and `:53`, and proposal `:9`.

## M3, physical ordering versus a real current link

The source selector visits retained state.ranges in physical order and selects the first eligible candidate, while preserving captured/current geometry and marker checks. See current `crates/rdocx/src/field.rs:14417` and `:14444`. The proposal's ID91 FirstPhysical versus ID7 CurrentChoice nested pairs provide different numeric order and different physical marker extents while retaining the same accepted heading boundary. That makes the numeric and optional shortest-range alternatives distinguishable without changing eligibility. The actual field-end run remains outside the surviving heading fragment and prevents conflating this test with whole-paragraph reuse. Existing public history construction at `regression_test.rs:425265` supplies the relevant real boundary/reference shape.

The new current-link premise is substantive: an actual hyperlink to CurrentChoice resides in the old TOC cache, not only an arbitrary matching name or external reference. Proposal `:17` requires real captured bytes, current model/owner and qualified bookmark/span premises before selection. It explicitly handles a Field-owned typed cache representation rather than assuming direct paragraph.hyperlinks. The variant derives its name from actual namespace-qualified events inside supplied captured result spans, using real displacement, at proposal `:24`. It does not hard-code the preferred target, change source/model agreement or select an outside reference.

The expected Some91 selector and generated FirstPhysical hyperlink/PAGEREF signature discriminate an incorrect actual ID7 result. A missing cache link, wrong typed owner, or earlier setup refusal remains feedback under proposal `:26`, not an intended kill. The unchanged desired body must pass first. This is adequate preparation direction, not proof that the proposed fixture already imports or that the variant reaches its final assertion.

## M6, foreign empty envelope and property namespace edge

The current physical scanner's envelope test requires accepted inline ownership as well as the listed local name, at `field.rs:14124`. Removing only that requirement is a concrete deliberately wrong qualification change. An empty foreign hyperlink before/after the actual Word pair contributes no accepted child run or marker, so the proposed test can independently preserve owner/path/run-count premises while challenging a real outside-pair raw payload atom. See proposal `:30-40` and existing captured-owner fixture at `field.rs:30338`. The no-extra positive and both outside positions are meaningful controls. Any actual model disagreement/import refusal must remain an unqualified reached-stage result, as the proposal explicitly requires.

The property variant is separate. toc_property_child_state qualifies Word alias through namespace as well as parent/local state, at `field.rs:13539`. Adding only `(Root, TocPropertyNamespace::Unknown, alias) -> Leaf` can incorrectly make an empty foreign alias pure metadata. The existing property-pop rule then removes only a proved-pure property atom at `field.rs:14230`. The proposal keeps that substantive-event rule intact and supplies a real typed SDT with the same actual heading/markers while varying Word, foreign and locally rebound alias properties. Its exact captured QName/parent/current-content/named-range premises use the existing expanded-property observer at `field.rs:27136`. See proposal `:44-50`.

Those inputs directly challenge Unknown/alias. Foreign fill/checkbox coverage is not falsely counted as proof of this exact edge. Both M6 bodies are designed to fail None-versus-Some7 only after the independent actual-owner premises pass. The proposal does not remove a second owner check merely to force a kill or change parser admission.

## M9, resolvable placeholder and final target-signature failure

The actual generated writer emits its PAGEREF operand and separately records the original bookmark in TocPagePlaceholder, at `field.rs:14812` and `:14819`. Rebuild later requests page_values by that original name at `field.rs:4049`. deterministic_toc_page_values at `field.rs:15906` obtains values from actual positioned TargetPage runs and their source instructions, validating their bookmark/section/page formatting. The existence of two bookmark names alone therefore does not guarantee the original placeholder name remains in that map after the emitted operand changes.

The proposed standalone PAGEREF fields for BOTH FirstPhysical and CurrentChoice outside the TOC address that precise producer dependency. The real independent FirstPhysical reference can keep the unmodified placeholder resolvable while the mutated generated operand targets CurrentChoice. Both names enclose the same destination, so equal page numbers are intentional and the generated hyperlink/PAGEREF signature is the discriminating assertion. See proposal `:56-64`.

The minimal mutation changes only the real emitted operand, preserving placeholder.bookmark, generated hyperlink, selection/allocation and external fields. It is an ordinary deliberate production variation, not a test-only switch or supplied synthetic page map. The fixture must first demonstrate successful unmodified public rebuild, real standalone field ownership/resolution and exact baseline target signatures. The proposal correctly says an unresolved target/placeholder, absent standalone field or stale-cache refusal is not the intended completed-output kill. Actual qualification remains future work.

## Selection readiness and evidence limits

Ready for bounded preparation of the three LIB fixtures and one existing ordinary regression fixture, with exact frozen source inputs, preserved original assertions and independent changed-test review. Proposal `:68-70` requires actual unchanged-source passes before each separately selected variant, minimal production hunk/inverse, positive exact discovery, recorded reached stage and exact source/artifact/body restoration. No passing source-readiness statement substitutes for those future executions.

No M3/M6/M9 kill, compiled variation, restored GREEN, source-role/copy budget, performance gate, new allowance/public API or full feature acceptance is established here. The planned source-order/namespace/operand variations are finite and meaningful, while the rest of the M1-M11 and F359 gates retain their separate obligations. No source, proposal, plan, shared record or evidence packet changed in this review. Review ends with this report.

Reviewed proposal SHA-256: `7bfca63ef869bc75680e389a0fc6bd2925dc0dae169240f3c7f934873c99dc24`.
