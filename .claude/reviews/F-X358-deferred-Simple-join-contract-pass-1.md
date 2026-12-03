# F-X358 deferred Simple join contract pass 1

Independent changed-contract audit. Defects: 0. Smells: 0. Nitpicks: 0.
I did not author the deferred join proposal or F358 product source. This pass
assesses the proposed constructor transport, not an applied implementation,
source grant or executed result.

## Basis

Read the sole canonical tail at1866335 bytes,
65c1b83c0f7515264f623ecea32a5041676b7ac3a6257dba49221cb6e33a9644.
The proposed section starts at .claude/plans/F-X358-design.md:10420 and remains
explicitly unadopted. Source references below use only immutable checkpoint9
SOURCE/crates/rdocx-oxml/src/text.rs under
.claude/scratch/F-X358-implementation-source24-20261202/INTERFACE-CHECKPOINT9/.
Authenticated all44 members of its actual top-level array manifest,
77603221c25cc0f1273de07958b96524a72199906f059ea7d89960b61d283e3f.
The exact text image is3239515 bytes,
321cc3ec49a32ba70d5fe0cfd5571d103f6edc10e39e7726cde93a8f05d42b57.
No live F358 author source, target or runtime was read.

## Actual constructor and delayed consumption

The old prebuilt branch at text.rs:23528 selects the actual first Field content
of the current original run. At23568 it appends a new field_run containing that
actual child clone to the innermost separated parent's cache. That new run has
its own FieldContent0, distinct from the selected original content ordinal.
The proposal at design.md:10443 preserves that distinction: immutable original
run/content keys select the retained original bundle, while child(CacheRun)
builds the target from the actual new cached_runs.len before push. It does not
look up a source owner by matching modeled values or serialized bytes.

The separate completed-child route at text.rs:24213 already moves its factual
stream through the same builder cache list. Instruction operands at45598 and
45643 independently attach child streams at actual Argument/Switch ordinals.
Extending one ordered pending Vec to carry Observed and Deferred entries lets
both existing routes retain their append order. A second unordered side list
would lose that position. A Deferred entry is explicitly an unresolved numeric
join, with no physical ranges, tokens, property snapshot or Source authority.

Early consumption would be unsound. The group loop at text.rs:24280 still has
old continues at24365 and24436 through24455. Before the latter gate,
CompleteResultTransferFrame::new at21918 partitions cache reads, and
publish_complete_complex_result at22124 and22145 can publish those children into
an ordered paragraph. The proposal correctly carries the placeholder through
that real conversion rather than remembering only its early Cache/Run index.

At design.md:10477 the original bundle remains retained until the actual group
has passed its old gates, splitter, source registration, splice and remap. Late
in-place expansion before the committed enqueue at text.rs:24721 takes that
exact original slot once, verifies its original root prefix, strips only that
prefix and prepends the fully transported target path. A skipped candidate
therefore cannot steal a surviving Simple root. Missing, duplicate, inconsistent
or unclaimed removed entries remain metadata failure, not fabricated absence.

## Complete pending consumer transport

The proposal at design.md:10451 includes both variants in child and
take_cache_reads. The latter's real position list comes from the actual
parsed_cached_runs enumeration at text.rs:21924 and21925. Cache/Run/FieldContent
keys and the three stripped target steps therefore stay tied to the actual
child constructor. Non-cache instruction paths are retained. The postorder
frame and atomic child handoffs at21968 through22030 move the same pending
stream, and the real ordered pushes restore it through OrderedRun(logical).

The proposal's census includes pending initialization and reserve widths,
builder cache lists, instruction storage/materialization, transfer frames,
grouped field lists, RubyFieldSpanRead and final committed-row traversal.
The actual private type has no additional consumer outside this census in the
immutable text image. The final published Vec still accepts genuine real rows,
so an unresolved Deferred cannot silently escape through fields.append at24756.

The later Simple prefix binder is absent from checkpoint9. The contract at
design.md:10463 requires it to transform both target-path variants with its
actual constructor mapping. This is a required semantic rule for the changed
implementation, not a claim that a nonexistent checkpoint9 helper was audited.
Its applied changes still need separate review.

## Physical authority and the scheduling exception

RubyPendingFieldRead::root at text.rs:6382 derives the existing owner-kind
prefix from an actual physical run reference. publish_ruby_field_read at25825
calls it at the real splitter position. The proposal at design.md:10466 permits
only the genuine pending owner's Observed row to supply that physical premise.
A placeholder cannot stand in for a marker, root row or source snapshot.
Already-bound surviving Simple bundles are not rooted a second time.

The remaining-child cursor at text.rs:22140 needs an original run coordinate,
which is a different requirement. The explicit join-only exception requires one
unambiguous empty-relative-path Deferred and uses its immutable original_run
only for scheduling. Once it is attached through OrderedRun, its target path
changes and its source key does not. This does not grant physical authority or
permit ambiguous roots. Ordinary Observed scheduling remains unchanged.

## Survivor splice epochs

The descending original-slot cursor at design.md:10490 matches the existing
right-to-left group loop. A surviving slot greater than the next group's end
must be enqueued before that group's splice, with the current totals. Those
totals then exclude earlier right-hand edits that do not shift this original
slot. Slots inside a skipped group remain available, and a successful removed
interval must consume exactly its actual joined slots.

The final rebase at text.rs:24735 uses only the subsequent removed/inserted
deltas. The proposal retains that law for survivors instead of applying all
global totals to them. Its slot5 example independently gives
5 - (6 - 3) + (2 - 1) = 3. Subtracting global6 and adding global2 would give1.
Survivors on both sides and between two committed splices, plus a skipped group,
are appropriate finite discriminators of this distinction.

## Work, None, errors and limits

The proposal at design.md:10512 keeps the original-slot table and deferred
collection under the independently selected Some lane. Ordinary None gains
neither storage nor routing work. Pending capacity uses the actual new enum
entry width, while the final publication capacity uses real-row width.
Initialized table slots, discriminants, key/path visits, checked arithmetic,
prefix shifts, joins, late expansion and actual growth are all explicit work.
Moving a real bundle neither copies its XML/property/token backing nor funds it
again. Reached failure work and sticky invalidity remain required.

Late metadata failure cannot replace an earlier old parser, registration or
constructor Result. Neither a deferred join nor a successful semantic splice
alone qualifies the complete physical/source/current predicate. The finite
nested, ordered-cache, split-position, sequence-order, survivor and failed-join
controls remain prospective, together with all previous geometry, Empty,
None/error and work controls.

## Defects

0.

## Smells

0.

## Nitpicks

0.

## Limits of this pass

Only this review file was written. No source, canonical plan, progress, scratch
packet, compiler, runtime, target, artifact, held tree or stopped task was
changed or executed. Root must explicitly adopt the proposal before affected
implementation. Applied review, actual focused bodies, the wider Source24 graph,
LOCAL/provider and final sprint acceptance remain pending. END.
