# F346 retained revision birth source, pass2

Defects: 0. Smells: 0. Nitpicks: 0.

## Scope and independence

Reviewed only the Q589/Q590 successor in revision-lint-source, after the different authors ended. I assessed the preceding source but authored neither these corrections nor the retained revision implementation. Earlier adjacent contract support is not independently recertified here. This pass does not repeat the broader source review or assess a fixed runtime.

Authenticated the exact21 permitted manifest members against c016daa51ff5c882177aba614221c6584866ef7ec8567e394f8d3f934176c303 and all four directly named PINS records without predecessor recursion. Before text3d01b16c526ae7742e90771d2b38ad964746f54e79441f7c2b90a08d8d76d231 transforms exactly to fixed b03ced45c2f014615b81b58f85047aa47793d399411f84771cd744628aaa452d using the two EDITS literals, and the reverse edits recover the complete before image.

## Q589 actual slot counter

The correction at .claude/scratch/F-X346-parser-positions-feasibility-20261122/revision-lint-source/text.fixed.rs:23235 initializes a cfgtest-only Option counter from actual revisions.len before extension. The normal semantic iterator is again the unenumerated into_iter/map. Each observed consumed revision stages its actual next slot and advances with checked_add. No identity comes from the observer Vec length. Tuple creation, source iteration and semantic insertion retain their order, without an additional allocation or scan.

If a following slot cannot be represented, invalid_arena records only the first Pending. A final checked increment yielding None does not invent a failure when there is no subsequent element. revision_slot at text.fixed.rs:15573 still checks actual slot alignment and performs its existing fallible growth, and invalid_arena at15614 preserves an earlier failure. Once Pending exists, semantic iteration continues while metadata growth is declined. The existing counter/resource and unsupported-domain limitations remain unchanged. The small checked scalar overhead is disclosed in COST-AND-ORDER.md:3, with no measurement or funding claim.

## Q590 first Pending and old Result

At text.fixed.rs:23441, both Option operands are evaluated before the same parent.pending.is_none predicate. The combined let chain takes local.pending only when the parent has no failure. The preceding constructor Result is still retained, followed by the unchanged old_revision? selection. There is no new earlier error return, admission, allocation, cause replacement or Some/None behavior. This implements only the finite selection at .claude/plans/F-X346-design.md:688.

## Preservation and evidence boundary

The complete test module is byte identical, including all five new controls and21 prior observer controls. Complete revision and content_control before/fixed images are equal. Both whole-source literal inverses hold. The5567-member rosters have identical membership and modes and exactly one changed identity, text.rs. The220 declared fresh Rust/Cargo records agree with the fixed roster. Other asset content remains explicitly inherited, not freshly authenticated by this review.

The retained formatter stdout has exactly the asserted filename envelope. Removing that envelope gives the same product prefix as the literal fixed image. Original test-module bytes remain untouched. The preserved formatter comparison guard is metadata feedback, not compiler or semantic RED.

These fixed-only edits neither alter the original diagnostic source nor its controls. The existing saved156 diagnostic outcomes remain applicable historical evidence without a rerun. This pass does not newly authenticate its runtime streams or turn those diagnostic results into fixed success. The earlier check0/strict101 remains UNPASSED, and corrected check/strict/LIB and bodies are future gates, as revision-lint-source/HND.md:9 requires. No Source/provider/funding/full-domain/formal approval follows.

No source/shared edits, Cargo, targets, helpers/controllers/process inspection, held-tree or remote work occurred. Only this report was written. The review pass ends here.
