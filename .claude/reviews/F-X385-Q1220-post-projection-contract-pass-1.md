# F-X385 Q1220 post-projection contract pass 1

## Verdict and scope

Defects: 1. Smells: 0. Nitpicks: 0. Contract closure is blocked by the actual caller ownership mismatch below. No source grant or new finding ID is inferred.

Independent review of worker385 sole plan section at line445, full SHA `2bcbc120308ad84cbb3fed1519e7a5c924527c5de47a828b0aacdd72d9d529cd`. Production remains source9 comparison19974468. The authored proposal is assessed against immutable source9 and the already authenticated diagnostic25. No product, test or plan change is reviewed as implemented.

## D1. Requiring passed CT_R addresses to equal rooted input addresses excludes the deciding granular caller

Plan `.claude/plans/F-X385-design.md:461` requires both passed run pointers to equal the actual by-side root-run rows and says copied/merged granular runs decline. This would reject the actual formatting-ignored path before its genuine projection, rather than close Q1220.

In source9 `crates/rdocx/src/comparison.rs:17494`, AttributedRunUnit owns its own CT_R plus a separate original owner index and typed/raw selection metadata. attributed_run_units at `comparison.rs:19751` clones the content/properties into those owned values. The grouped caller builds local left and right runs through merge_unit_runs at `comparison.rs:17941` and `comparison.rs:17949`. It obtains the real original sources separately from original.runs and edited.runs at `comparison.rs:17957`. The actual Replace branch at `comparison.rs:18079` passes left.as_ref/right.as_ref plus those source clones and assembled selections into paired_run_replacement. The passed model addresses are therefore not paragraph.runs[0], even for the single complete unchanged-origin Drawing atom.

The actual original ownership information is available at this caller. `comparison.rs:17633` captures per-original-run source rows, unit owner indices retain the original run identity, and selections carry typed ordinals/raw boundaries. This is a concrete transport seam, not permission to guess provenance from equal content or choose the first source in an arbitrary merged group.

Revise the contract to pass an explicit optional current-source origin operand from this real caller only when every participating unit on each side belongs to exactly one actual current rooted run and the complete selections cover that run exactly, with no scalar subrange, generated selection, duplicate, dropped or foreign-origin atom. Bind the actual original paragraph/run references or keys to the current-frame side/body/root/source mapping. Verify the synthesized passed models through the closed actual whole-unit reconstruction and full deciding model/selection correspondence, rather than equating their pointers with the original models. All other callers must have an explicit qualified transport or None. An arbitrary copied/merged run remains ineligible. The exact private parameter/result shape and caller proof need independent closure in the successor amendment.

Retain distinct PRE source and actual frame facts before the existing projector mutates the cloned right source. Then validate the actual same current origin after successful projection and publication. The new operand is optional provenance within this call, not a Source receipt, ownership certificate inferred from equality or generic clone permission.

## Other assessed boundaries

The actual post-projection seam exists at `comparison.rs:29278` through `comparison.rs:29321`. Both required publications occur before the new check, and the existing exact-byte and single-direct checks can keep their order. Diagnostic paired_publications14613 confirms original_xml equals actual left_source.raw, inserted_xml equals actual updated right_source.raw, and only the outer identity differs. Neither earlier mixed seven/six input nor general resplitting is declared equivalent by that fact.

The proposed explicit output grammar, unchanged nested ID, exact one outer attribute-value hole, full residual/namespace comparison and outer-only temporary model adjustment preserve the necessary finite domain. The current original/inserted models, actual produced publications and destination context are available there. PRE right source must not be reconstructed after mutation, and actual projector success must not be inferred from a flag supplied by a test. The current single-direct helper and earlier six-run helper remain unchanged.

No additional independent contradiction was established in the proposed graph, source-role, held/Field, namespace, error-order or work clauses. This does not approve them independently of D1. The proposed proof needs all of these operands tied to the real caller before implementation. Actual full CT_R equality, current positive media facts, source-range mapping, namespace/carrier validation, fallback/error preservation and real clone/scan costs remain mandatory. A later failed typed equality cannot be silently pruned.

The test plan must include the actual public R3 mixed-input path through its attributed caller, not only a private test passing original borrowed runs directly. Retain whole single-origin positive and partial/multiorigin/generated/copied-without-origin negatives, plus actual changed-data and both-format public repeat checks. Native9 successes retain their exact scope. No new mechanism or actual repaired result is supplied here. Implementation microscope, actual affected GREEN, sensitivity, scoped/strict and final riders remain pending. Only this report was written, with no source, plan, tracker, compiler, target or runtime operation.
