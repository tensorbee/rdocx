# F-X387 Q1696 mechanism contract, pass 1

Independent reviewer: Root. Proposal author: f407_changed_contract3. Review only, no source, plan or scratch edits and no runtime. Assessed complete proposal61b9776e4138736519e7f6aa40bd4f93bfe8d228dcfc856398602f165463366e in `.claude/scratch/F-X387-Q1696-nested-metadata-causal1-20261130/MECHANISM-PROPOSAL.md` against frozen Source28, the sole6d0 contract and independent causal report. Verdict: 2 defects, 0 smells, 0 nitpicks.

## Defects

### D1, the inspection-to-publication role adapter is not specified

`MECHANISM-PROPOSAL.md:74` in the packet above says not to compare inspection role0 blindly with publisher role1, but gives no exact permitted mapping or complete endpoint checks. Current comparison.rs:16499 creates default-role0 inspection snapshots. The actual edited package is built at :1876 and supplied to the sole reconciler at :1946. Publication checks at :34675 separately require original0 and edited1. An implementation cannot safely choose between rejecting the valid inspected edited package and permitting an arbitrary role substitution from the current prose.

Specify that sole fixed edited-publication1 to edited-package-inspection0 adapter. Require exact inspection role/occurrence/association/snapshot0 and exact original publisher input/association0 plus edited publisher input/association1 before any nonrole identity match. Retain actual edited package story/physical identity, every other owner descriptor and the original pairing. Add independent wrong-inspector, wrong-original, wrong-edited and association/input disagreement controls. No retained role may be rewritten. The author's normal clarification confirms this normative supplement is still needed.

### D2, whole per-Field projection equality would exclude valid nested views

`MECHANISM-PROPOSAL.md:46` requires the same retained physical part projection for root and nested origins without distinguishing shared physical input from their distinct executing views. The actual FieldPartProjection at worker comparison.rs:11116 includes view_len, physical_owner, coordinates and view_hash. Capture at :18649 builds these for the individual Field bounds, and cached descendant capture at :19262 carries the physical part into its differently based view. These complete projections need not be equal for a genuine nested owner. The author confirms whole projection equality is invalid.

Require the same actual retained physical part and independently validate each owner projection against its own occurrence, origin, bounds and executing-view association. Map the authenticated control and opening-source intervals through each retained transform and require the resulting physical intervals to agree. Do not compare differing view sizes, coordinate vectors, physical-owner spans or view hashes for equality. Preserve actual parser arena, story and physical part length/hash, with missing or unmappable proof refusing. No new input scan, capture, view normalization or byte-equality permission may repair this distinction. Add real different-view success and foreign or unmappable-view refusal controls.

## Smells

None found.

## Nitpicks

None found.

## Scope and readiness

The proposal correctly retains one real aggregate metadata cell and its domain, every cached display representation, distinct local domains, actual constructor and ownership checks, independent run/core metadata, staged conflicts, actual storage/work and failure-prefix accounting. No further defect was established in those bounded clauses. The earliest cached qualification gate remains unknown, and no current functional repair is claimed.

The two defects are contract precision gaps before implementation. Normal revision must preserve the sealed original, close both exact rules in a successor and obtain a different author assessment before canonical adoption or product code. Native all10 applicable functional passes remain historical, with current Mixed failing. Full LOCAL and final riders remain pending. End review without fixes.
