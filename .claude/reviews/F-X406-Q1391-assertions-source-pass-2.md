# F-X406, OLD44 assertion candidate, source pass 2

**Reviewed**: Frozen assertion-only candidate `.claude/scratch/F-X406-Q1391-assertions1-20261129`, complete source/diff/inverse, embedded44-row table, adopted data, callers and protocol.

**Verdict**: 1 defect, 0 smells, 0 nitpicks.

## Identity and independence

All23 payloads authenticate against manifest `a177d140c54af4267faae915d7e54f23de4b04e9e7ffafba892bac316cdf6296`. HANDOVER SHA-256 is `f7085418a6a186305b4ced3d061461c2a749a23081c59cb6b6e9b508f417cf98`. Candidate comparison is `3589e66004d58cc6478fd7c6233f0e88e410761832eb558d8e833b993549537f`, revision remains exact `0738074a`. All source pins authenticate, allowing later canonical-plan appends. Forward and inverse reconstruct exactly against actual applied OLD source.

A different agent authored these assertion changes. I authored older original tests and independently assessed the actual44 observations. This review assesses the new assertion translation and source boundaries, not untouched legacy test design or a full working microscope. No live worker, private donor, product runtime or target was inspected.

## Defects

### D1, two unrelated heading-boundary test edits escaped the assertion scope

`.claude/scratch/F-X406-Q1391-assertions1-20261129/comparison.rs.candidate:59769` renames an existing heading-boundary test's serialized payload variable from baseline_pending to compatibility_failures, and `:59777` changes its Document::from_bytes use. The corresponding first two hunks in comparison.diff precede the F406 helper and work carrier.

These edits are unrelated to the adopted OLD44 conversion and do not implement a compatibility assertion. They also give an unrelated byte payload a failures-list name. The required assertion-only changes need neither rename. Restore those two sites exactly to the actual OLD beforeimage, retaining the intended F406 compatibility_failures list inside its own work body. This is a bounded source-scope/preservation defect, not evidence of changed release behavior or an observed test failure.

## Smells

None found.

## Nitpicks

None found.

## Complete literal and assertion assessment

The in-source JSON at comparison.rs.candidate:64797 parses once in the existing work test. Its44 rows exactly equal EXPECTED-44.json. Every Root-adopted field matches the authenticated adoption table `c54048fa`, and all nine captured fields per row match actual BASELINE-44.json `6e301873`: exact Result, action, selected IDs/null, full input/residual graphs, ordered input/remaining IDs/kinds/story/owner and main/note hashes. The candidate does not include or load the ignored review aid at runtime. Cardinality44 is asserted at `:64844`.

The helper at `:64282` requires an actual expected-row object, exact action/sorted selection, full input graph and ordered input membership before discovery. It asserts exact Ok count or exact Error::Other class/string, full residual graph, ordered remaining membership and exact current main/note XML hashes. Content-only rows preserve their Ok7/unselected marks30 or40. Direction-mismatch rows preserve both complete definitions. No distribution-only or arbitrary-Err predicate replaces an individual row.

The original held input and immediate Err receiver checks remain at `:64416`. Current receiver and a fresh current held clone are additionally snapshotted before actual save/reopen, then checked unchanged. Reopened full graph and ordered membership must equal the same fixed residual data at `:64479`. A compatibility PASS is emitted and Ok returned only after those checks. This removes the deliberate pending marker without turning the12 future-positive old failures into acceptable errors. Actual save/backing stability of these newly strengthened assertions remains to be qualified, not inferred from source.

Work assertions correctly distinguish the routes. Plain ordinary/zero-reference/no-note discovery has no new inventory, pair search, true entry or candidate peak, while old renderer qualification is permitted. Direct-move attempts are bounded by actual input parts/pair starts/reference count and may incur the adopted new work before declining. They do not inherit an unconditional old-zero requirement. Actual true entry requires nonzero observed pair/copy storage. See `:64342` to `:64413`. No new quota, parser or Source authority is introduced.

The complete revision file is byte-exact OLD0738. The release comparison prefix, grammar signature/body and production control flow remain unchanged. Other F406 test bodies and the12 future-positive blocks are preserved, including private Native2/1 count8 and the publication count9/five-root/later-error assertions. The two unrelated renames are the sole pre-helper difference. Six selectors, actual module placement and44 caller labels/scopes remain. No product type, API, file or external fixture dependency is added. Candidate7196/355/24/30 maps remain overlays, not proof of actual application.

## Disposition and limits

Remove the two unrelated edits before Root applies this candidate. Apart from D1, the44-row assertion translation conforms to the adopted actual data and required compatibility contract.

A fresh identified OLD build, positive exact catalogue and body must still actually qualify all44 assertions on unchanged production. The aggregate may remain101 because the separate12 required positives still reproduce Q1391. A complete compatibility PASS ledger is distinct from those expected new-domain RED frontiers and from future FIXED GREEN. No new bool, true parser mode or shared production helper is authorized by this source review.

Production repair, work observations on that repair, authentic donor success, sensitivities/restoration, scoped/HLD/full working microscope, integration, genuine LOCAL and installed/final riders remain pending. Only this review file is written. Review ends here.
