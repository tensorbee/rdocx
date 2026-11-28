# F-X357 failed-capture repair, pass 1

**Reviewed:** Immutable worker357 `.claude/scratch/F-X357-Q1270-failed-capture-source1-20261128`, manifest `67069b73830a406c205038e1db65bf02539029dae6b6deb7b635ef758b88c6a1`, all ten members authenticated. Frozen styles after-image `0f10f3b7fec29235756ac7a0c1939ab17504873107d29ba851e0e57ba4a91e35`. Source citations below refer to that packet's `styles.rs.after`.

**Verdict:** 0 defects, 0 smells, 0 nitpicks in the affected source. Q1270 source correction is supported. Actual fixed qualification is pending.

## Failed subtree and restoration

`finish_captured_property` now branches on unsuccessful semantic parse before any captured-range transport (`styles.rs.after:2290`). It identifies the actual frame index and its current generation, then clears selection, incomplete source, emitted, copied and published facts only for rows belonging to that owner subtree at line 2294. The existing `belongs_to` includes the owner itself and follows generation-qualified ancestry with a bounded traversal (`styles.rs.after:1808`). Quarantine leaves row identities, parent links and generations intact, so clearing one row cannot change membership tests for later rows.

The branch restores the real previous parent and displacement at lines 2306 and 2307, invokes the existing decline behavior, then returns. It does not attempt to translate the incomplete Run-root range that caused Native30's coordinate error. An absent frame index still follows restoration and decline. Existing decline semantics remain intact, including operation-layer veto and reader-geometry descendant retirement. No new authority is created outside the failed subtree.

There is no pending assignment or clear in this branch. Existing real metadata failures stay sticky, and the old semantic parser Result remains returned by its existing caller. Mandatory-reader IO and unit-wrapper pending-error priority are unchanged. Successful capture transport was independently compared byte-for-byte to the before-image after removing only the new early failure guard and obsolete late failure epilogue. The exact suffix proof, current ancestry and physical coordinate checks are retained for successful captures.

The failure cleanup reuses the existing row vector and ancestry helper. It adds no parser, allocation, model copy, cache, role, Source credit or error conversion. Its finite row-by-ancestry traversal is real metadata work, not a claim of zero work or a new budget allowance.

## Controls and applicability

The four existing direct Style/default first-or-late schedules retain independent ordinary and observed typed-error premises and pending-none expectations. New assertions require actual restoration to the Defaults wrapper parent when applicable, restored displacement, declined state and no selected/emitted/copied/published authority. The failed Run and StyleProperty subtree ranges must be empty (`styles.rs.after:16009`). Existing actual read-count and genuine fresh-sibling recovery assertions remain after these premises. The three emitted priority-refusal schedules and retry/no-resurrection assertions remain unchanged.

The additional control creates a real captured frame, then exercises the existing checked-add guard with `usize::MAX` displacement and span `1..2` (`styles.rs.after:16117`, `styles.rs.after:16128`). It asserts Coordinates before invoking the real failing size decoder. Failed-capture cleanup must preserve that first failure, restore parent/displacement and retire authority. The later allocation-channel notification cannot replace Coordinates, and the actual ownership consumer must still return the coordinate error (`styles.rs.after:16146`, `styles.rs.after:16164`). This is a checked-coordinate overflow control, not an actual allocator refusal or input IO observation.

The ended Native30 diagnostic and earlier fixture/source assessments remain immutable. This source assessment covers the new failure branch and strengthened controls, carrying the separately reviewed unchanged API classifier and successful qualification machinery forward. Public56 and old-writer IO8 bodies are unchanged. The authored unit completion count is now eight, comprising three owner schedules, four direct schedules and the metadata-priority case. No execution count is inferred from that authored record.

The source packet is uncompiled. No actual fixed unit, public or IO result is claimed here. B1 omission, full feature microscope, meaningful sensitivity, scoped and final gates remain pending. Only this report was written. No source, plan, scratch, compiler, product, target or executable operation occurred.

END. Review-only lease released.
