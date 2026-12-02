# F-X358 Source24 crop contract, pass 11

**Reviewed**: Bounded Q2132 revision 2, replacing the deferred final Field envelope
and property-selection clauses of revision4.7. This is independent contract
review, not implementation approval or a blanket Source24 assessment.

**Verdict**: 0 defects, 0 smells, 0 nitpicks.

## Authentication and scope

The revision2 HANDOVER is21958B,
1d1a3609008878cae852ece82af61274fc75c1262194ebeff297173d855fe845.
The sole canonical F358 plan is1809989B,
d57ec307da308262194ed636bc39bd9ab8f6725ba571a483b43726df0bdfd464.
Prior readiness HANDOVER15244Bfd379e550cb8b3153c60ab3a3fd205ab56b4ebfe8aa89749a2f6752b1b22ea09
and its one-member array manifest7d8c2066 authenticate. All22 members of
AUTHORING-SNAPSHOT2 array manifest02ac6d3c authenticate. All25 members of
INTERFACE-CHECKPOINT5 array manifestf63c4f76 authenticate. These are frozen source
artifacts, not evidence of a current successful compiler or runtime result.

Read the preceding pass10, canonical microscope adapter and command, repository
process and the bounded proposed amendment. CURRENT_SPRINT records F358
in-progress. Rust citations below are under
.claude/scratch/F-X358-implementation-source24-20261202/AUTHORING-SNAPSHOT2/SOURCE/.
The live author tree, compiler outputs, targets and executables were not read.
No held or stopped material was inspected. The revision2 proposal was authored
by another agent. This reviewer authored the earlier pass10 audit, not this
remediation proposal.

## Defects

0 defects.

## Smells

0 smells.

## Nitpicks

0 nitpicks.

## Checks with no findings

### Full physical envelope and shared-run identity

The revision2 HANDOVER lines11-28 explicitly selects root-buffer physical
coordinates. A Complex full range spans the first actual run opening through the
last actual run closing, while own opening/separate/closing denote exact fldChar
elements. Its result cut is separate.end..closing.start, with None distinct from
a genuine empty interval. This closes pass10's marker-only versus full-run
ambiguity. Simple generated paired records have their separately stated element
convention and acquire no unsupported Empty-Simple positive.

The shared physical occurrence is not identified by equal full ranges. The
existing container path and physical run ordinal, actual marker raw slots,
successful constructor and final logical placement distinguish two Fields
sharing that envelope. The amendment preserves outside PRE/POST physical tokens
without assigning them to the Field's own result-token subset. Source-local
field_span_parts ranges at text.rs:24365 remain distinct from root-buffer
physical ranges. A broad full envelope is therefore not used to claim every
byte as that Field's source ownership or to permit bounding-range relocation.

### Reader construction, projection and final row completion

The amendment uses actual existing CT_R construction, not a new XML pass.
The old reader's successful row frontier is text.rs:17399-17422 and its reached
work merges outside the Result closure at :17429-17432. Parent transport at
:29943-29962 rebases the captured child and adds its actual ParagraphRun slot.
Ruby physical projection already checks immediate physical rows before changing
logical runs at :22614-22635. These are substantive source-supported seats for
the proposed physical row and token/content-index additions.

The new optional factual bag remains independent of source_maps. Its concrete
ComplexFieldProjection constructor/destructure list at HANDOVER:47 includes
both CT_P and Ruby projection, as well as internal and no-bag callers. None does
not mean that a source map supplies substitute facts. Actual complex projection
at text.rs:22848 consumes Begin/Separate/End and Result events. Extending Separate
with its already available raw slot supplies the missing own-marker operand
without changing the event grammar or selected order. Same-read raw-slot ranges
from CT_R avoid relying on the optional legacy ComplexRunSources transcript.

This distinction is necessary and correctly explicit: complex_field_events
at text.rs:20987-21012 can decline its publication transcript while retaining
actual semantic events. The proposed raw-slot bag preserves the real first-read
association in that case rather than reparsing or changing the old None outcome.
Actual Result(content_index) at :22916 selects the current stack owner for own
tokens, while the existing cached display may legitimately accumulate through
multiple ancestors. Those are different facts and the amendment keeps them so.

The pending row follows actual parsed Field construction and materialization,
then final successful replacement at text.rs:23763-23794. Declined or discarded
groups are not completed merely because a balanced event stream existed. Numeric
references to canonical physical rows avoid cloning one CT_RPr snapshot into
every overlapping Field. Paths come from actual successful constructor slots,
not equal source, equal value or a later search. Existing deferred replacement
rules remain an explicit prerequisite, not newly claimed proof here.

### Encountered versus selected properties

HANDOVER:55-61 resolves pass10's concrete Start/Empty distinction. A successful
paired rPr assignment appends an encountered extent and updates selected-source
index. An Empty rPr appends its extent but leaves that index and typed properties
unchanged. This matches actual typed assignment at text.rs:16783, factual range
update at :16791, ignored Empty range update at :17142, and final successful typed
snapshot at :17404-17407. Some(empty paired CT_RPr) stays distinct from None.

The producer carries ordered facts from its actual scans, writes and covered
copies. The expected selected-source extent is derived from actual emitted order,
while the actual typed value is independently compared through the already
adopted logical comparison. A later Empty cannot masquerade as the source of a
retained bold value. Neither duplicate removal nor a new schema rejection is
introduced. Malformed later input retains the old error and cannot earn a
successful final snapshot.

### Crop assembly and dedicated cache

The earlier accepted complete-row versus incomplete-edge distinction remains.
Prefix/replacement/suffix assembly must join the actual missing shells and their
ordered property occurrences before strict relocation. It cannot clip tokens,
use an arbitrary bounding interval or substitute the outer parent's identity
for a nested occurrence. A same-run crop closes both edges onto one physical
owner. The independent frame/output scalar sidecars remain separate from the
old DirectRubyOutputBatch and source authority.

The genuine DedicatedBeforeEnd control is correctly separated from the ordinary
same-run nested carrier. The actual keep_end_run_pure predicate at
text.rs:39337 requires cached change and an actual own bookmark. The existing
native_legacy_empty_cache_keeps_end_marker_run_pure at :61314 supplies that
positive, including its real Legacy field, bookmark and separate end run.
HANDOVER:76 explicitly avoids claiming an unestablished one-run own-bookmark
positive. This preserves the two supported construction paths without inventing
a combined successful premise.

### Finite controls, work and old Results

The proposed controls at HANDOVER:67-76 have independently authored expected
ranges and selected properties for paired/Empty order contrasts, paired-empty
versus Empty-only, later malformed text, same-run nested siblings, outside
PRE/POST and the actual legacy dedicated insertion. Existing opaque sibling,
bookmark, rsidRPr, reopen and end-run-purity assertions remain. Complete and
partial interval cases challenge strict transport rather than changing the old
byte producer to satisfy metadata.

Actual snapshot2 same_run_nested_siblings_have_distinct_update_spans at
text.rs:59339 provides the two genuine distinct nested edits with opaque before/
after content. The dedicated legacy control at :61314 supplies the separate
positive. These are source-supported prospective extensions. No test execution,
positive outcome or native parity follows from this contract review.

New occurrence/raw-slot/content-index/pending-row/path work and capacities must
remain operation-local and measured, including old-error prefixes and declined
projection. The old reader/writer Results and XML reservation frontier stay
first. None performs no new collection. Moved snapshots are not counted as new
per-Field payload clones. No Source, original membership, allowance, public API,
module, parser or second writer is granted by these facts.

Only this review file was written. No implementation or incidental correction
was made. INT must separately adopt this contract before crop source work.
Applied review, meaningful execution, broader Source24 conformance, HLD and all
final gates remain pending. END.
