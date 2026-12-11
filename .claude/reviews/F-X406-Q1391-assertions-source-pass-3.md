# F-X406, OLD44 assertion preservation, source pass 3

**Reviewed**: Only Q1402's two-site restoration in frozen assertions2, carrying the unaffected pass2 assessment forward.

**Verdict**: 0 defects, 0 smells, 0 nitpicks.

## Authentication

All24 payloads authenticate against `.claude/scratch/F-X406-Q1391-assertions2-20261129/MANIFEST.json`, SHA-256 `179c4bd1c34d18a0c47069b7834f24c82d64d691cac7a34718970dff5deb72eb`. HANDOVER hash is `02b2849df96e2b623f4741cab5a2ad1b40974407bc218f64a0241ba06b458c6a`. Comparison candidate is `8916dd340fc5e9226003b078c41aaeb5a3cfc4d0c6f9124cb05f342c97a5b9c4`, revision remains exact `0738074a`.

A different agent authored the remediation. I authored older original tests, not this successor. This is affected preservation review, not a repeated full test-design review or runtime qualification.

## Defects

None found. Prior pass2 D1, Q1402, is closed in source.

## Smells

None found.

## Nitpicks

None found.

## Exact correction and applicability

`comparison.assertions1.diff:3` restores baseline_pending at the unrelated heading-boundary declaration and its Document::from_bytes use. These are `.claude/scratch/F-X406-Q1391-assertions2-20261129/comparison.rs.candidate:59769` and `:59777`. There are no other source differences from assertions1. Reconstructing the forward and inverse diffs reproduces both files exactly, and the inverse recovers the complete assertions1 image.

The complete prefix before the F406 metadata helper and the complete tail from the existing root issue434 function now equal actual OLD source byte for byte. The intended F406 compatibility_failures list remains in its own work carrier. Every F406 assertion,44 embedded rows, phase-aware work condition,12 future-positive block and other carrier byte is unchanged from pass2. EXPECTED-44, ASSERTION-ROSTER, CASE-ROSTER, selectors and protocol are also byte-identical. Revision is exact OLD0738, with no new production mode, helper, grammar, API or observer change.

Pass2's full44 literal/Result/graph/membership/hash/held/error/save-reopen assessment therefore remains applicable. This successor removes its sole scope defect without weakening the compatibility assertions or rerouting any test.

## Readiness and limits

The candidate is source-ready for Root's separate APPLY and fresh identified OLD build/catalogue/body decision. Actual44 compatibility PASS remains pending and is required before new paired-metadata production. Candidate maps remain overlays, not live-source proof. The12 separate required new-domain positives, authentic donor, FIXED work/graphs, sensitivities/restoration, scoped/HLD/full microscope, integration, LOCAL and final riders retain their existing debt.

No source, scratch, runtime or target action occurred. Only this review is written. Review ends here.
