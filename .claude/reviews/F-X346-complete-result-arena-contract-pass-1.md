# F-X346 complete-result arena contract, pass 1

Review mode. Defects: 0. Smells: 0. Nitpicks: 0.

## Scope and independence

Reviewed the sole plan's proposed complete-result observation arena at `.claude/plans/F-X346-design.md:480`, the applicable instruction-source handover and current F-X346 progress, and the relevant ordinary lower ownership and publication bodies. Ruby and INT authored this proposal. This reviewer previously performed adjacent F-X346 runtime and source assessments, but did not author this arena proposal. Those earlier artifacts are not independently recertified here.

This is a finite design assessment, with no source preparation, compilation, execution or broader B2 acceptance.

## Ownership and acceptance

The proposed Field-only sidecar slots follow the actual result-child insertion rather than a decoded name or model comparison. The existing parent records its Field-child slot and moves the child into cached runs at `crates/rdocx-oxml/src/text.rs:15710`. The transfer constructor selects `parsed_cached_runs` first, otherwise `cached_fields`, at `crates/rdocx-oxml/src/text.rs:14349`. Thus the requirement to choose one canonical representation, including annotation's dual-cache case, is substantive. A nonclone handle must not be copied with the annotation model clone. The plan expressly leaves a missing concrete handoff or changed slot shape as a source blocker at `.claude/plans/F-X346-design.md:503`.

Actual transfer takes a cached child once through its recorded slot at `crates/rdocx-oxml/src/text.rs:14400`. A completed child passes the old fallible publication before entering the parent's atomic children at `crates/rdocx-oxml/src/text.rs:14421`. The publisher then moves children into the ordered paragraph at `crates/rdocx-oxml/src/text.rs:14522`. The proposed take, reattach or merge must follow these actual ownership moves. It does not authorize parallel enumeration of both caches.

Waiting for the complete old publication Result is necessary. Model publication is followed by fallible origin registration at `crates/rdocx-oxml/src/text.rs:14715`, so merely reaching the ordered-result assignment at `crates/rdocx-oxml/src/text.rs:14706` is insufficient. The additional enclosing-group frontier remains the actual splice at `crates/rdocx-oxml/src/text.rs:16032`, as required by `.claude/plans/F-X346-design.md:505`. Intermediate child success cannot independently publish final paragraph positives.

## Storage, failure and teardown

The flat node vector owns local batches and vectors of scalar handles, not recursively owned child nodes. Delayed retention of unreachable declined subtrees is explicitly charged at `.claude/plans/F-X346-design.md:507`. This avoids a newly recursive ownership destructor without claiming reduced peak storage. Checked fallible node, slot and row growth and first global Pending are required at `.claude/plans/F-X346-design.md:501`. Dropping positive handles must neither clear that Pending nor bypass old transfer errors or geometry refusal.

The proposed iterative walk is coherent subject to its stated source obligations: unique attachment, child-before-parent acyclic indices, a passed-root boundary, traversal progress and one-time batch extraction. These are explicit requirements at `.claude/plans/F-X346-design.md:509`, not evidence of an implemented walk. No Drop allocation, recursive cleanup or new traversal work list is selected.

## Remaining boundary

The three proposed discriminating controls require genuine retained ordered children, one observation from annotation dual storage, and no positives from an enclosing decline. Their construction and execution remain unproved. Non-transfer caches, non-Run transport, the full nested inventory, failure production and funding remain open at `.claude/plans/F-X346-design.md:511`. This assessment grants no source, provider, full B2 or final qualification.
