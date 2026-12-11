# F-X386, design contract, pass 1

**Reviewed**: The complete sole draft plan, 47459 bytes, SHA256 `e2a5f519830ff4aa77b6c3f354e6e77debbd45ddd1ee9c80ff6b60de45e14acc`, its latest progress, HLD F386 registration and approved F291 contract. Read the actual comparison publishers/callers and revision selected rendering paths, both RenderState constructors, lower revision source retention, Native/Python/CLI consumers and cited architecture/preservation/testing rules. This is a pending-story contract review, not an implementation microscope or feature approval.

**Verdict**: 2 defects, 0 smells, 0 nitpicks.

## Defects

### D1, Edited whole-property source conflicts with original opaque-property policy

`.claude/plans/F-X386-design.md:106`, `.claude/plans/F-X386-design.md:116`, `.claude/plans/F-X386-design.md:131`

The equal-content property-change path must use the edited physical property_source for current property extraction and root restoration, while the same contract retains the existing original unsupported/opaque-property policy. Those rules need an explicit authority split when both raw rPr owners exist and a supported modeled formatting delta accompanies differing opaque current-property root attributes or children. Neither side is absent, so the new absence-conflict refusal policy does not resolve this case.

The existing source publisher takes the complete raw property shell at `crates/rdocx/src/comparison.rs:14150` and restores its extracted root at `crates/rdocx/src/comparison.rs:14177`. Its patcher starts with the complete selected source, retains its opaque children and skips replacing them at `crates/rdocx/src/comparison.rs:13235` and `crates/rdocx/src/comparison.rs:13243`. By contrast, the typed property-change producer explicitly copies original unmodeled payload at `crates/rdocx/src/comparison.rs:20663` and `crates/rdocx/src/comparison.rs:22200`. Changing the whole raw property authority to edited therefore does not by itself preserve that original policy. The patcher does not reconcile the conflicting root/opaque authorities merely because its typed generated string retained original payload.

A discriminator is equal text with original bold plus an opaque rPr root attribute/child, edited italic plus a different opaque attribute/child, with both actual raw rPr owners present. The contract must say precisely which source supplies the supported current property slots, original unsupported bytes and their namespace dependencies. Otherwise an implementation can adopt edited unsupported bytes or introduce an unplanned postcondition refusal while following the new source argument table. Define the bounded composition in the existing publisher, retain original unsupported behavior and compatible positives, and map that concrete mixed-source case to A4/A11 with raw redline, diagnostics, both resolved destinations and save/reopen assertions. This is a source-supported contract gap, not an executed claim about an unimplemented repair.

### D2, Directly consumed numbering markers lack a concrete selected validation path

`.claude/plans/F-X386-design.md:151`, `crates/rdocx/src/revision.rs:2963`

The plan requires an owned v1 absence attribute on a selected non-property revision to refuse after its existing checks. Its concrete selected helper placement covers the ordinary selected-revision renderer and rejected property owners, but it does not give a callable disposition for the numbering-owner branch that consumes selected revisions directly.

`render_rejected_numbering_owner` inserts each selected marker into resolved and calls only validate_selected_descendants on that marker at `crates/rdocx/src/revision.rs:2971`. That validator renders children, not the marker itself, at `crates/rdocx/src/revision.rs:3278`. The numbering path can then return empty at `crates/rdocx/src/revision.rs:2983` or return retained output without passing the selected marker through render_selected_revision. A helper added only to the ordinary selected-revision branch would therefore miss the marker's own owned attribute. The broad instruction about selected non-property branches is not a complete concrete enforcement map for this separate successful path.

Explicitly route each selected numbering marker through selected_run_property_absence with None after the existing descendant and retained-child error work, before either successful numbering-owner return. Preserve legacy, foreign-marker and unselected behavior. Add an actual selected malformed-owned numbering-marker case beside unselected and unmarked compatible controls, including a preexisting retained-child failure to prove the old first error still wins. Map it to A9/A10. No current execution or repaired outcome is inferred here.

## Smells

0 smells.

## Nitpicks

0 nitpicks.

## Not found

- The A1 to A12 matrix retains the original C17/B15 lifecycle, actual revision membership distinct from diagnostics, both destinations, pending and resolved save/reopen, imported self-closing/paired/whitespace-empty states and explicit fixed-source evidence. These are requirements, not recorded passes.
- The proposed private signatures preserve destination/selection arguments. Both inserted publications and granular physical left/right sources are named. The two current RenderState constructors at revision.rs:608 and :1076 are identified. No new public model field, API, module, trait or generic is proposed.
- The exact v1 namespace/value grammar distinguishes legacy, foreign and unknown-version source from selected owned declarations. No authenticity claim or blanket None/empty equivalence is made. Conflict refusal, qualified physical ownership, opaque namespace obligations and staged atomicity are explicit, subject to D1 and D2 above.
- Native all/author/date/id resolution, Python counted mutation and all-story snapshots, CLI selectors and saved package consumers are mapped. F291 internal Option-sensitive equality remains protected. Checked reads, Field effects, first errors and resource obligations are retained.
- Serialized namespace output compatibility is explicitly adopted as a behavior change with SemVer/F321 review due. The retained official Part3 text permits local MC declarations and supplies no Word retention guarantee. Actual Word16.115 pending-redline save and subsequent resolution are mandatory unobserved final evidence. Marker loss is not an accepted fallback.
- F386 remains draft, pending and unclaimed. F387's genuine LOCAL provider checkpoint is proposed only and does not supply actual completion or permission to start a consumer. Installed, schema, Word, resource, hash49, seven-sample, SemVer and full sprint gates remain due.

## Evidence and review limits

The reviewed current comparison.rs hash is `23533230d8bacd4a03cc52dde9ab26fb586d52d0f76c31649a09c09b428b8aa3`, revision.rs is `7e1d4c0f86426f0f354bdbaf3664fa16905c4153d33a0f6d46d517208b9e731b`, and approved F291 plan is `f1c1d146d9dbdf36c53d0a89acee44676edbfcb8fb30107db52f35213754e0c4`. The reviewer independently rehashed all358current compiler-input rows of F386-SOURCE2-CANONICAL-PRODUCT-APPLICABILITY1.json with zero differences. That checks current documentary applicability inputs. Root's retained full historical inverse proof supplies the separate 357 exact other inputs and 279-line diagnostic-only Native insertion disposition.

Historical Source2 actual211rows, six comparison routes and twelve resolution branches retain their clean runtime review attribution. They are neither a newly executed current RED nor a repaired-source result. The retired target is not live executable authority. No candidate, helper or project function, Cargo, compiler, control, process probe, policy suite or native Word operation was executed in this review. No source, plan, status, Git, HOME, target or cleanup mutation occurred. The only review write is this file under the exclusive canonical report lease. The authored F375 Source3/full70 packet remained frozen and untouched.
