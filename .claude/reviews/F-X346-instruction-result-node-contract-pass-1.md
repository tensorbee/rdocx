# F346 instruction-owned result-descendant contract, pass1

Defects: 0. Smells: 0. Nitpicks: 0.

## Scope and independence

Reviewed only the new proposal at .claude/plans/F-X346-design.md:552 and its current progress source trace. Read the retained non-transfer source HND and nontransfer-run1/HND. Ordinary Rust inspection used .claude/scratch/F-X346-parser-positions-feasibility-20261122/lower-observer-nontransfer-source/text.fixed.rs, retained e0445e50. Source references below use that exact physical image.

I authored the adjacent earlier arena/non-transfer source, but did not author this new Ruby/Root proposal. This is a finite assessment of the proposed additional instruction transport, not independent recertification of my earlier source or its runtime. Root's adopted14-observer/23-body result remains predecessor context only. No source mutation, Cargo, target access or runtime occurred during this review. Only this report was written.

## Assessment

The proposal names the actual missing seam. The retained source selects real canonical caches at text.fixed.rs:16395, then marks instruction-owned result handles unavailable at :16471 and moves only local rows into NestedObserved at :16481. Moving a node handle instead of flattening those descendants addresses that concrete loss without changing Field ownership or introducing source authority. The proposed separate local batch and accepted handles are consistent with the current accepted-row extraction at :16289 and valid-close observation at :16434. See .claude/plans/F-X346-design.md:554 and :558.

The handle's placement is compatible with the actual syntax owners. InstructionPart derives Debug at text.fixed.rs:32381, while InstructionOperand and InstructionSyntax are cloneable at :32390 and :32430. Keeping the nonclone handle solely in NestedObserved avoids duplicating it through cloned occurrence indexes. Actual fields.push occurs at :32555, actual Field consumption precedes observation consumption at :32414, and the first name token is omitted from operands at :32575. The proposed outer occurrence Option therefore distinguishes an unconsumed slot, consumed slot and ready unobserved child without mistaking Some(None) for reuse. Debug on the scalar handle adds no ownership operation. See .claude/plans/F-X346-design.md:556.

The explicit result_slots prefix resolves the important cache-index distinction. The existing node stores only result children at text.fixed.rs:15361. Actual complete-result consumers call take_result_child at :14479 and reattach_result_child at :14613. Requiring both helpers to check slot < result_slots preserves those canonical indexes after accepted instruction handles are appended. Checked suffix count, width and reserve before parent-link/node commit, plus the retained child-before-parent/unattached checks at :15370, provide a coherent construction order. No new public API, recursive owned observation tree or cloned descendant rows are needed. See .claude/plans/F-X346-design.md:558.

The selected publication and failure frontiers remain coherent. Old admission and construction work precede valid-close handoff at text.fixed.rs:16231 and :16290. Later transfer, splitter and registry Results remain before the actual final runs.splice at :16890, and node publication follows that splice at :16895. The coordinator returns reached old parser errors before testing global Pending at :22224. The proposal neither clears Pending when dropping positives nor turns a declined/unconsumed child into a published occurrence. Existing bounded iterative traversal at :15469 can traverse the combined child list, while flat nodes retain unreachable storage until observer teardown. See .claude/plans/F-X346-design.md:560.

The proposed controls require actual final AST ownership and legacy validity before geometry claims. Existing tests at text.fixed.rs:33232 and :33313 show genuine consumed instruction operands, equal-name physical distinction, omitted first-name and enclosing-decline routes, but do not prove the new IF/Nested PAGE/result-grandchild composition. The proposal correctly leaves that premise unexecuted and requires a real failure to stop at its actual stage. It separately retains complete-result-in-instruction and non-Run gaps. See .claude/plans/F-X346-design.md:562 and :564.

The cost account includes changed slot widths, accepted/suffix reserves, parent checks, the extra prefix scalar, newly reachable traversal, delayed Strings/capacities and existing widened infallible semantic carriers. This is adequate for the bounded design assessment without claiming measured peak, allocator behavior, total linear work or funding. Exact source, borrow/strict qualification and genuine diagnostic/fixed bodies remain later work. No implementation readiness, full B2/provider/formal or final acceptance is approved.

## Findings

- Defects: 0.
- Smells: 0.
- Nitpicks: 0.

The finite review pass ends with this report.
