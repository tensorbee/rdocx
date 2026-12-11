# F-X358, required-target contract, pass 1

**Reviewed**: The bounded Q1997 amendment at `.claude/plans/F-X358-design.md:8808`, 15 added lines in one canonical plan, together with its operative existing Native completion and selector contracts. Canonical input is 1556027 bytes, SHA-256 bd90382d5b7d8de16f05eda6eccc8faf5299028511d2f7f50835bb1d6031a919. Its complete 1551386-byte predecessor has SHA-256 17cc8885b4dd7c2dd182ccc20495006d73cde3eb7c0cb32f2143d86d84772c05. Reviewer is the independent agent `/root/f358_required_targets_contract`, distinct from Root's amendment author and the proposed implementing agent.

**Verdict**: 0 defects, 0 smells, 0 nitpicks in this bounded contract. No implementation or runtime qualification is supplied.

## Scope and source

Confirmed canonical branch sprint/s96.1 and worker work/f-x358-codex. F-X358 is in-progress in both sprint records. Read the existing worker progress and latest affected implementation review. Current code references below are in the F-X358 worker, with the existing source12 state and no reviewer writes to it.

The actual source confirms the factual gap. `crates/rdocx-oxml/src/text.rs:3383` exports all private targets. The complete-only fixture at `crates/rdocx-oxml/src/text.rs:72497` supplies complete properties, its readiness assertion at line72525 is false, and its batch assertion at line72542 still expects both coordinates. The known-target borrow at `crates/rdocx-oxml/src/text.rs:3417` refuses a locked target before returning the Ruby. The aggregate state method at `crates/rdocx-oxml/src/text.rs:3324` returns readiness and Field rows, without a per-Ruby work decision. Therefore these unchanged outputs cannot safely implement the selected mixed fresh and locked no-op case by borrowing every exported target.

## Contract assessment

The amendment narrows only the first work vector of the existing eighth callable. It preserves its signature and complete Field/context rows. Keeping every actual Ruby counter increment at `crates/rdocx-oxml/src/text.rs:2931`, every Field occurrence and the existing Finish task order at line2949 preserves real gaps and postorder. Filtering only at export prevents a Native counter or a second owner-selection policy. Shared Field aliases, zero-Ruby rows and actual instruction/cache ownership remain properties of the existing inventory, rather than of the filtered vector.

Retaining one private per-occurrence boolean is coherent with `crates/rdocx-oxml/src/ruby.rs:741`. That predicate already distinguishes unchanged imported candidates and complete properties from missing required properties. The same inventory currently calls it at `crates/rdocx-oxml/src/text.rs:2940`. Capturing that result once leaves its decision in the same immutable inventory phase. The private target and task records use the existing generic checked growth at `crates/rdocx-oxml/src/text.rs:2684`, which checks actual size_of storage before reservation. The amendment explicitly retains that accounting and does not treat the boolean as validation or Source authority.

Omitting a no-op target is compatible with the Native no-font branch at `.claude/plans/F-X358-design.md:8037`. A required locked target remains in the work vector and must reach the unchanged known-target refusal before fonts. The installer at `crates/rdocx-oxml/src/text.rs:3441` also retains its lock refusal before validation and equality. Explicit None reset and selected property assignment keep their separate known-coordinate and lock paths, so automatic omission cannot authorize an edit or silently satisfy a reset. The design explicitly preserves normalization as a distinct actual mutation even when the filtered work vector is empty.

The amendment does not add a callable or public type. Its intentional return-semantics change is disclosed and supersedes the earlier all-coordinate interpretation. All eleven coordination callables and the existing HLD, clients, SemVer, lifecycle, publication and final qualification obligations remain. No external source, schema rule, default, numeric bound or binding surface changes in this correction.

## Test obligations checked

The named complete-only test must change its first-vector expectation to empty while retaining its Field/context and shared-owner assertions. The existing postorder test at `crates/rdocx-oxml/src/text.rs:72561` currently creates complete fixtures, so its explicitly disclosed transition to fresh incomplete parent and child is necessary to remain a work-order discriminator. The amendment preserves beforeimages and actual install, index and lock checks.

The added direct and Field mixed controls must reject coordinate rebasing, loss of zero-Ruby context rows, entering a complete or source-equivalent locked no-op, and dropping a required locked target. Existing explicit assignment, installer refusal, invalid-property, atomicity and source-custody tests remain mandatory. A focused affected lower run and later Native before-font and mutation observations are still due. The design does not claim old whole-body outcomes were produced on the future changed source.

## Defects

0 defects.

## Smells

0 smells.

## Nitpicks

0 nitpicks.

## Not found and limits

No contradiction found in required-target selection, original coordinates, postorder, complete Field rows, imported no-op treatment, explicit reset, locks, checked metadata storage, source boundaries, public surface or affected test obligations. No product source, progress, plan, status or other file was changed by this review. No Cargo, formatter, test body, process probe, held worktree or external oracle was run or accessed. Only this review record was written. Review END.
