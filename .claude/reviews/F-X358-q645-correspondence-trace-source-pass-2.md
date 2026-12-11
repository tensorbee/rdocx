# F-X358 Q645 correspondence trace source pass 2

Independent affected source assessment of the Q646 metadata-only amendment. Review END.

Defects: 0. Smells: 0. Nitpicks: 0.

Pass1 N1 is resolved. The reviewer authored neither the trace source nor this amendment. Earlier adjacent source/runtime assessments and the unchanged pass1 Rust assessment remain bounded to their recorded scope. This pass checks the units correction and preservation, without repeating unaffected Rust behavior assessment or claiming execution.

## Corrected coordinate contract

`.claude/scratch/F-X358-b3-lower-q645-trace-source-units-20261123/SOURCE-PROOF.md:13` now expressly defines zero-based decoded Python Unicode str offsets, descending forward insertion, ascending original-position removal and removal length len(inserted_text). UTF-8 encoded lengths and SHA-256 are separately identified and cannot be used as text-slice lengths. The machine-readable application and coordinate fields at `INSERTION-LEDGER.json:10` through `INSERTION-LEDGER.json:16` state the same rule. This closes the exact ambiguity reported in pass1.

The authority note at `SOURCE-PROOF.md:3` resolves inherited Rust images, maps, protection receipts and review references to the immutable base packet, while resolving the corrected ledger to the amendment. There is no implied new source set or missing local Rust copy. The numerical example is accurate: original text offset 140287 has a 140289-byte UTF-8 prefix in the frozen text source. No source payload is needed to express that unit distinction.

## Actual preservation checks

Authenticated all 12 direct amendment members. The amendment manifest SHA-256 is `5e92c2b903c4091e2215a84fcd7786d97e9c02a2d3c5ec79f6deaa2a157c8dd8`, HND is `7cf71c2de085099c24ea86224880f465a9495b37545124879efb549d3f4a9c81`, corrected proof is `f9381272fca7a8ba4b31a87ca72b3391cab652cd45405c1c4fc08bfaf614475e` and corrected ledger is `5e9f1034c19c063b43c04f9bd06a0fe64e5f64b0e013d14672a1390c5a148b64`.

The literal metadata edits reconstruct the complete corrected proof and ledger, and their inverses recover the exact retained originals. The preserved before copies equal the sealed base metadata. All 65 entry objects, including numeric offsets, strings, encoded lengths, hashes, IDs and kinds, remain equal. Only application/coordinate metadata changes in the ledger. Only the units paragraph and explicit base-resolution preface change in the proof.

Authenticated the unchanged base50 manifest members and the direct image/authority pins named by the amendment. This includes all 24 before/current Rust images and original maps/protection receipts. No predecessor recursion or source reinspection campaign was performed. Independently applying the corrected text-coordinate algorithm reconstructs all twelve fixed source files, and ascending removals recover all twelve originals. The first-offset encoded-prefix example also verifies directly. These checks corroborate the finite receipts in `FORWARD-REMOVAL-VERIFICATION.json:1` rather than relying only on asserted booleans.

## Applicability and remaining gates

The unchanged pass1 assessment of all 65 actual source blocks, their primitive reads, existing guards/stores, completed-stage positions, source equivalence, full modules and 28 control protections remains applicable. The immutable base authority and source identity are explicitly retained at `HND.md:5`. No source modification, product repair, new cause observation or runtime outcome follows from this metadata amendment.

Fresh affected check, strict Clippy, LIB, own catalogue and only unchanged case2 remain required after Root consumption. The expected frontier remains the same original operation failure with genuine trace evidence. Changed premise/error, missing transition or new panic requires STOP, and ambiguous propagation returns to design. Permanent repair must remove every trace through the exact inverse. No binary, actual tree, target, Cargo, Native source, controller/process record, remote or shared status was accessed or changed. Full B3, funding/provider and formal/final acceptance remain outside this review.
