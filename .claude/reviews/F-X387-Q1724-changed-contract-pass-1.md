# F-X387 Q1724 changed contract pass1

Reviewed the complete composed prospective contract: UNIFIED, PUBLISHER,
COMPATIBILITY-CALLER-SUMMARY and final PUBLIC-SIDECAR-WORK-CLOSURE. Verdict:
1 defect, 0 smells, 0 nitpicks. This is a changed-contract assessment, not
implementation approval or runtime qualification. Only this report was written.

The reviewer authored earlier F387 work, but authored none of Q1724's proposed
mechanism, appendices or public/work representation. F405 source remained frozen
throughout this separate review pass.

## Identity and precedence

The canonical plan is702708 bytes, SHA256
0da0245e0b1819d3ba9e906d9cfe78bccd3b662227a4800bf704681af0ae33c7.
All members of the four supplied manifests authenticate:

- UNIFIED13a1ec26a01702151b90cbbe7364bab8e0089390f056bf644b92812ba8808630.
- PUBLISHER6dd161027e3fc89eba2165a555c221600146da8a3df9182652637a2403574696.
- SUMMARYe400bd4836408be5e6fcc540812cce6b655e4d3e08326f0eed6b5943a6162691.
- PUBLICd159ab0e8c4454ee072362c2d702761e8445db4ad033466dda5143bc136f7466.

The final public/work appendix supersedes the earlier proposed Piece and
ModeledValue placement. The publisher appendix closes UNIFIED's explicitly open
both-origin-absent policy direction prospectively. Their historical statements
are not counted as contradictory current requirements. Q1740's clarification at
docs/sprints/CURRENT_SPRINT.md:10338 controls size-derived measurements: preserve
old units and equations, not historical scalar totals after declared layout growth.

Source inspection uses immutable Source41 AFTER-comparison.rs, SHA256
43d8dc8d0d2c4b30e33f8f8a42f30511a22b5b6c80cad47c3be9e31ac70e0ef3,
and the matching lower properties.rs, SHA256
f9d9e1d356a45f24a37b3dfe7c54c5c85896c981fd18563e635ded0eb8cf73c3.
Upper path citations below refer to that frozen comparison image in
.claude/scratch/F-X387-Q1730-source41-oracles-20261201/AFTER-comparison.rs.
Lower path citations refer to the authenticated F387 worker image.

## Defects

### D1. The normalized source-container route has no closed producer handback

.claude/scratch/F-X387-Q1724-metadata-direction1-20261201/UNIFIED-PROSPECTIVE-APPENDIX.md:21
promises source boundary records whose normalized route ignores ordinary Run
fragment ordinals but retains actual control and container ancestry/order.
The publisher then requires that independent normalized position and actual
captured source-node identity, including without physical policy permission
(.claude/scratch/F-X387-Q1724-metadata-direction1-20261201/PUBLISHER-COMPATIBILITY-PROSPECTIVE-APPENDIX.md:15).

The final exact public handback does not carry that source structure.
FieldControlMetadataPiece contains only control ordinal, selected piece ordinal,
metadata-root-relative nodes and modeled-node associations
(.claude/scratch/F-X387-Q1724-metadata-direction1-20261201/PUBLIC-SIDECAR-WORK-CLOSURE.md:21).
Its only pieces are sdtPr and sdtEndPr, and node parent/ordinal start again at
those metadata roots. Ancestors between the Field result and the control are
outside that stream. The old residual structures must retain their shapes
(PUBLIC-SIDECAR-WORK-CLOSURE.md:30), and their source/token paths explicitly are
not normalized comparison domains (PUBLIC-SIDECAR-WORK-CLOSURE.md:54).

Actual lower properties.rs:992 builds FieldControlResidual.path by appending
numeric element-child ordinals. It does not retain the ancestor element kinds
needed to decide which path components are transparent Run fragments and which
are semantic containers. The new metadata node names cannot recover those
outside-piece ancestors. Native's existing FieldMetadataToken likewise has a
numeric source path and ranges, not that missing structural classification
(AFTER-comparison.rs:11266). Existing physical control recovery requires parser
arena/producer correspondence at AFTER-comparison.rs:12246, so it cannot silently
become the mandatory authority for the independently available no-permission
metadata channel.

Consequently the contract names a canonicalization result without specifying a
callable producer-to-consumer operand that supplies it. Implementation would have
to add an unselected source handback, guess the normalization from numeric paths,
borrow typed/physical correspondence to manufacture the source route, or re-read
XML. The latter alternatives violate the proposal's independent-channel and
no-new-read constraints. A current typed route alone also cannot prove the
independent original source position when typed and retained-source structures
contradict.

Close this at the same existing lower node walk/emitter while the actual ancestor
kinds and ordinals are available. Pin the concrete retained route or equivalent
sufficient source witness, its exact public handback and Native canonicalization,
with its real storage/path/copy costs. Alternatively identify an already returned,
independent operand and give the exact derivation that works without physical
qualification. Retain the existing ordinal/path facts as selection evidence.
Add the directed transparent-Run versus real-container ancestry controls and a
complete-source/unavailable-typed partner, alongside the existing both-None
publisher and atomic contradictory-target tests. No new Source permission,
parser, checked getter or quota is needed or authorized by this finding.

## Smells

0.

## Nitpicks

0.

## Other composed requirements assessed

No additional finding in the following areas:

- The direct c0/c1 metadata negative and independent original-biased public
  retention duty remain explicit at canonical plan:740 and :742. Availability
  is independently per source/typed channel. Missing physical proof does not
  waive a complete known mismatch or create automatic Some/None inequality.
- The final public types and all exposed members are named and cross-crate usable.
  The observation struct-literal/destructuring break is disclosed despite
  doc(hidden). Piece, ModeledValue, physical coverage and old work field shapes
  remain unchanged. This does not erase the D1 missing source operand.
- MetadataOnly graph descent is finite and separated from ExistingGraph. The
  actual graph_control_links block omissions at AFTER-comparison.rs:19114 are
  addressed without new checked Field getters, relationship reads, a second
  graph walk or expansion of permission-bearing controls/runs/run_paths.
- The source-taking publisher census covers eight compare_control_from_xml
  callers and three compare_control callers. Five restore_owner_root callers,
  the fourteen policy marks, sixteen rollback calls and31 Metadata literals
  are source-bound. Successful metadata selection precedes permission-only
  both-None/equal-piece returns, while all old output/root/leaf Results remain
  earlier. Root versus retained-properties selections stay separate.
- Expected reconciliation requires both families empty before its early return,
  stages both families before installing either, retains independent pre-policy
  checks, and keeps duplicate/conflicting/missing admitted targets atomic.
  Direct/rejection guards receive no publication rewrite. Source/model aliases
  and source-taking operands cannot be recovered by equal text or a neighbor.
- Six public lower work units and invalid, plus nine separate Native counters,
  have specified meanings and actual-prefix sites. New lower work is accounted
  after each successful observation before a later old shell read can fail.
  Q1740 preserves old94 meanings/G+P equations, truthfully observes containing
  type growth, and forbids double-counted headers or invented allocator totals.
- Mandatory tests retain the metadata family, absent/empty and known-empty forms,
  aliases/opaque QName cases, current/source contradiction, missing graph edges,
  unchanged physical lists/getter counts, both-None/equal-piece/nested publishers,
  rollback/atomicity, both destinations, save/reopen and independent Q195.

Those last tests and all implementation/counter/source-restoration evidence remain
unperformed obligations. Their explicit pending state is not a defect or a false
current claim. Full original G/P, scalar coverage, Source/lifetime/work budgets,
LOCAL, HLD, independent working/scoped and final riders are retained. No Cargo,
helper, product, source, progress, HLD or plan write occurred in this review.
