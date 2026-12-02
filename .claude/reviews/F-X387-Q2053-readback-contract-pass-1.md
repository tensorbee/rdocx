# F387 Q2053 borrowed acceptance readback contract, pass 1

**Reviewed**: The exact proposed test-only acceptance-branch block, its borrowed member/Debug closure and single-body qualification boundary. Independent reviewer differs from Retire proposal author and Root amendment author.

**Verdict**: 0 defects,0 smells,0 nitpicks.

## Scope and pins

Read the full proposal in its HANDOVER.md,8648 bytes,742571ba2826b0a55dc4e8b03f56b6bb8c105c6263afc64e400fdd9743d0e7cc. The proposal is contained in that handover, without a separate PROPOSAL.md. Current sole F387 plan1142544 bytes is927c16add2ce116ef3de059512ba6a3b09a9f71d11e6758e36b3f414f43d0b02. Its explicit epoch boundary is `.claude/plans/F-X387-design.md:10225`. Current comparison4129365 bytes remains8024d2a9bf17d7208cc547b696316bcaa27c810d5f79b2207c2b2f283d153a77. No code implementing the proposal was reviewed as already present or compiled.

## Actual borrowed comparison boundary

`crates/rdocx/src/comparison.rs:3317` is the existing acceptance failure after expected Field-policy reconciliation. The tuple package at11467 holds real GuardItems, and `.0.first()` borrows an Option of the actual first item without indexing or manufacturing an absent item. The observed existing error names body item0. This does not establish a general mismatch locator for a different index or related story, and the proposal expressly makes no such claim.

GuardItem's existing PartialEq at21065 compares exactly content, property_markers, hosts, fields and content_metadata. The proposed two tuples borrow those same five stored members. They omit field_observations, which is not an independent GuardItem equality operand. All borrowed references remain inside the immediate cfg(test) scope and end before the unchanged return. No borrowed source escapes or owned candidate changes. The existing condition, error arguments and comparison_postcondition_error remain unchanged.

No new Eq or PartialEq call is introduced. In particular this avoids repeating the instrumented readonly comparisons at13508 and15718. Existing first_normalized_mismatch may perform its old comparison again at11496, but that is the original error path and is neither removed nor duplicated by the proposal.

## Formatting closure and actual cost

GuardItem, GuardHost and GuardField use existing derived Debug at21055,21075 and18616. Their selected data, readonly model/source and display structures support borrowed Debug. The actual custom formatters inspected at13096,13953,13962 and16551 format stored lengths, records, domains, cursor/cell values or legacy facts. Lower Field and OrderedFieldResult format stored members at text.rs5639 and6317. Lower CT_Revision and RevisionReadContext format stored fields/length at revision.rs357 and407. None of these formatter bodies calls a parser, writer, source getter, current-model preparation, observation macro, equality, clone or mutation. No new Debug implementation is needed.

Formatting and stderr output have real diagnostic traversal/output cost. They are not free and do not constitute a resource measurement. GuardField Debug includes some observational members beyond its equality operands. Such differences alone cannot identify the acceptance defect, and omitted non-exhaustive metadata bodies or pointer-valued owner observations cannot serve as source identity. The proposal preserves these limits rather than interpreting all printed data as compared state.

The selected original body at comparison.rs51734 constructs its documents exclusively from fixed synthetic XML, hardcoded tags, text, namespaced opaque attributes and test author/time values. The bounded readback does not read external documents, credentials, paths or user data. Derived Debug may disclose the synthetic stored payload and opaque facts, which is the requested evidence. This qualification is limited to the actual selected synthetic test and does not authorize general document logging.

## Execution and product separation

The exact insertion is cfg(test) only, with no new environment gate. It does not enable the existing RDOCX_POLICY_DIAGNOSTICS path at11479. The original acceptance failure causes the print, without forced failure or an altered acceptance/rejection predicate. If the original body instead succeeds or fails earlier, the actual outcome is retained without tuning or an automatic replay.

The contract selects exactly one fresh Native library build, one sole positive catalogue and the entire unchanged `comparison::tests::f387_nested_field_diagnostics_keep_actual_run_and_child_control_order` body, maximum3 children. It preserves the actual artifact, source/configuration and owned-wait requirements. The test's complete fixtures, preconditions, later diagnostics and work assertions remain intact. No Q2052 implementation is mixed into this epoch. Its separate approved repair and later actual qualification remain pending.

A real captured compared-value mismatch must precede a Q2053 shipping repair. The diagnostic does not itself repair or explain that mismatch, and its later removal requires a separate source phase with evidence retained. No new API, helper, module, flag, input allowance or account is selected.

## Defects

0 defects.

## Smells

0 smells.

## Nitpicks

0 nitpicks.

## Return

Only this review file was written. No source, progress, plan, formatter, compiler, runtime, target, counter/reset, mutation, additional sensitivity or stopped F405 work was touched. Independent contract review END.
