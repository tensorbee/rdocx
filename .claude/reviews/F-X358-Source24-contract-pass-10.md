# F-X358 Source24 crop contract, pass 10

**Reviewed**: Bounded revision4.7, canonical lines9787-9850 and its60-line frozen
crop/parent-fragment proposal. One existing text.rs source image and relevant
actual caller/reader seams were inspected. No blanket Source24 implementation
or earlier contract approval is claimed.

**Verdict**: 1 defect, 0 smells, 0 nitpicks. The proposed crop-edge transport is
source-supported, but final producer/read-row closure remains explicitly deferred.

## Authentication and scope

Read AGENTS, CLAUDE, WORKFLOW, generated microscope adapter and complete canonical
microscope command. CURRENT_SPRINT/BACKLOG both record F358 in-progress. The sole
plan is1787642Bdeba8f4fd2bc06409f8b2eb388f98b71434dadd47466c808bb7962063c32cb44.
Frozen proposal HANDOVER15244Bfd379e550cb8b3153c60ab3a3fd205ab56b4ebfe8aa89749a2f6752b1b22ea09
and its one-member array manifest authenticate. AUTHORING-SNAPSHOT2 HANDOVER is
2269B63ffe0bfb6716952ee55eee8a119542ad666ecfcad99aa9bbd2dc88c900a1f83.
All22 members of array manifest02ac6d3c5fb6fd371577fc8ffc1f8fe4298e3b3982f6776dead76109e20a9ec3
authenticate, including frozen text3138454B3c5831dd612566c5761936dc675e0bdacc11adf9806df594467693061c33237b.

Rust citations below are under
.claude/scratch/F-X358-implementation-source24-20261202/AUTHORING-SNAPSHOT2/SOURCE/.
The live author source, in-flight compiler outputs and targets were not inspected.
This assessment did not author the4.7 proposal and does not reapprove earlier
separately adopted Source24 mechanisms.

## Defects

### D1, the final row relation still lacks its selected envelope and property rules

`.claude/plans/F-X358-design.md:9850`
`.claude/plans/F-X358-design.md:9816`
`.claude/plans/F-X358-design.md:9820`

The new crop contract explicitly leaves the final read-field envelope convention
and duplicate-property selection to be aligned before a matching assertion is
written. Those are required producer/consumer semantics for this amendment, not
merely an unperformed test result. The producer side now requires a complete Field
envelope derived from first/last physical run owners and closes cropped edges
with actual parent shells. It does not yet state the exact corresponding
same-read Field row and range convention, including a nested Field sharing the
parent run with outside prefix/suffix content. Strict relocation can then reject a
valid row or a later matcher can accidentally select a marker-only envelope, which
the new producer clause expressly forbids.

The frozen concrete RubyPublicationReadField at
`crates/rdocx-oxml/src/text.rs:6282` declares full/opening/separate/closing/result,
but that declaration alone does not close which actual old reader state supplies
these fields after crop-edge assembly. The earlier generic complete physical
coverage requirement does not choose that convention. The4.7 handover itself
acknowledges this unresolved final pairing at its line60.

The property choice has a concrete event distinction which the proposed
conditional last-property wording does not resolve. In the actual CT_R reader,
a successful Start rPr assigns typed properties and its physical property range at
`crates/rdocx-oxml/src/text.rs:16783` and :16791. A later Empty rPr takes
IgnoreEmptyProperties and overwrites the factual physical range at :17142 without
replacing the typed properties. Final readback clones the retained typed value at
:17404-17407. Thus paired bold followed by self-closing rPr can retain typed bold
while the latest encountered physical property extent denotes the ignored Empty
element. This is not a generic last-rPr-wins rule. Crop assembly can expose parent
prefix properties alongside properties retained/generated inside the replacement,
so their order and selected-versus-encountered meaning are directly relevant.

Recommendation: close a finite final producer/read-row relation before approving
this amendment. Specify the actual existing reader seats and coordinate/frame
conversion for the full Field envelope and shared physical run, plus separate
physical occurrence/order and actual typed-selection behavior for Start/Empty
properties. Preserve any already admitted duplicate-property shape and its old
Result. Do not solve the distinction by declaring schema rejection, forcing a
last-Empty typed selection, manufacturing a property snapshot or accepting a
bounding interval. Required positive and old-error counterparts must name the
actual selected fragments and final reader values. This needs a bounded contract
addition, not an unrelated full Source24 redesign or another XML reader.

## Smells

0 smells.

## Nitpicks

0 nitpicks.

## Checks with no additional findings

The actual crop is first_run.content_start..last_run.content_end at frozen
text.rs37321. content_start is after the opening, before properties, and the
scanner excludes rPr from field_content at36972/37001. The isolated constructor
copies outer run opening, selected nested body and closing at35891-36027, omitting
an earlier parent property prefix. Actual parent edit replacement spans36219-36252
and36328-36355 retain that prefix and the outer parent shell. Proposal9814-9820
correctly separates incomplete edge obligations from complete interior rows and
forbids arbitrary clipping in RubyFieldPublication::relocate6522 or synchronous
copy transport6750. One owner with two edges for a shared run avoids inventing two
physical owners.

The proposed parent-shell facts come from the existing scan's actual Start/Empty
handling and actual read_to_end range. Binding them to exact same-invocation
parent/edit/replacement identity and the real prefix/replacement/suffix pieces
36680-36760 is a substantive producer relationship, rather than byte equality or
an outer-parent partition substituted for a nested child. XML reservation36703
remains before new metadata handling, with no extra reader/writer/Source.

Dedicated cache insertion39088-39217 is correctly included at its real writer and
splice. Its live content_start slice, actual generated opening/properties/tokens
and successful inserted length must participate. DedicatedBeforeEnd is not
RetainedRun, and the final updated scan must determine the actual first/last edge
after insertion. The proposal does not falsely guarantee semantic admission for
every historical shared-marker wire or change the old byte/error producer.

Separate scalar sidecars on CachedSourceFrame/edit and FieldOutputMapping avoid
conflating the old DirectRubyOutputBatch with new scalar rows. The cited
into_word_mapped_parts9079, frame conversion39316, raw transport32180 and lock
frame41237 onward are genuine continuation seats. Whole completed-row relocation
and namespace/publication recipes remain strict. Missing/unjoinable metadata is
sticky failure after old Results, with old None/keep_correspondence=false behavior
and no extra property allocation when disabled.

Existing receiver/path ownership and independent source/current-state semantics
remain selected. The new metadata grants no source role, original membership,
allowance or alias by equality. Reached fragment/shell/range/path work, exposed
capacities, moves and failed prefixes are required without counting a moved
capacity twice. No new product file/module/public API or speculative framework is
needed by this scoped recommendation.

The proposed existing-module controls cover retained parent properties, multi-run
interiors, dedicated-before-end and a genuine old shared-marker producer, exact
bounds, same physical owner, old bytes/errors and unjoinable partial-token/shell
refusal. They are prospective controls, not outcomes. D1 is what remains to make
their final pairing assertions concrete. All broader Source24 source, type,
runtime, work, alias, HLD and final duties remain with the orchestrator.

Only this review file was written. No source, plan, scratch, progress, formatter,
compiler/runtime/target operation or remediation occurred. END.
