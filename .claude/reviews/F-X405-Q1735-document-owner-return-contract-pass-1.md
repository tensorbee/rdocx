# F-X405 Q1735 document owner return contract pass 1

Independent changed-contract review. Defects0, smells0, nitpicks0.
Only this review report was written. No source, scratch candidate, progress,
plan, HLD, Cargo or runtime change was made. The reviewer did not author F405.

## Identity and scope

The sole plan is579759 bytes, SHA256
64b0044a2cc5f47041fd57e3e154fff529b5f27ebf6bbc87e160b57b90e43fe3.
Its complete576656-byte prefix hashes to approved
e02b77a385aa5691e951e525478519d0915099dc4f651379d00189634a516d0b.
Only Q1735 at .claude/plans/F-X405-design.md:8403 is assessed here.
The read-only current worker document.rs observed during this review is
1602671 bytes, SHA25621a7af9485828eeb9bacf634636ab3e3c4c1636053a14469528ef8b9f38d383e.
Worker citations below use crates/rdocx-oxml/src/document.rs in the F405 worker.
Other approved implementation may move independently. This report approves
neither an uninspected applied implementation nor runtime results.

## Prefix, lifetime and error order

The actual write_part_contents core at document.rs:16415 owns the old
validate_resource_limits and root_binding_scope prefix at document.rs:16430.
Its ordinary write_part caller at document.rs:16370 handles marks, the frame
boundary, output extraction and the later fallible w14 declaration. Thus the
identified lifetime seam is real. The Q1735 choice keeps independent acquisition
after those original checks inside the substantive core, and returns the same
owned account for the caller's remaining old output stages
(.claude/plans/F-X405-design.md:8407 and .claude/plans/F-X405-design.md:8409).
It does not move acquisition ahead of a preexisting error or add another
validation traversal merely to make early acquisition possible.

The concrete existing factory at document.rs:6371 returns
ParseCaptureWork<'static>. Its acquisition frontier and borrowed model nodes
are inside the temporary bytes block, ending before the numeric limit and
Owned Mutex construction at document.rs:6432. ParseCaptureOwner at
document.rs:6443 explicitly distinguishes Owned numeric Mutex state, Borrowed
state and Scoped identity. The private optional return is therefore expressible
without retaining model/input borrows, unsafe lifetime conversion, an extra
wrapper, cloned accounting state or a borrowed parent disguised as static.
The actual document factory also drops its temporary input vector before
return at document.rs:6511.

The outer lifetime includes both the frame early-return branch and the ordinary
w14 branch in write_part. Q1735 explicitly requires retaining the returned owner
through those branches and finishing only after the old output Result is Ok
(.claude/plans/F-X405-design.md:8411). The actual finish method checks the same
Mutex's poison/refusal without resetting spent state at document.rs:6591.
An old error must escape before an otherwise-successful finalizer can replace
it. A dropped independent owner on an escaping old error is not evidence that a
finalizer ran. No unvisited output tail or sticky refusal is thereby qualified.

## Actual callers and inherited-parent separation

The current ordinary caller is document.rs:16383. The other two calls are
source_model_document at document.rs:7766 and
source_model_document_from_read at document.rs:7832. These latter paths already
use their actual scoped operation and output lease. Q1735 keeps their genuine
Some parent and returns no newly owned document account, with no local parent
finalization (.claude/plans/F-X405-design.md:8413). The contextual public
CT_Document::to_xml_with_body_work remains the previously selected interface
(.claude/plans/F-X405-design.md:1611), sharing this core and preserving its
outer account owner. None return does not erase its supplied parent.

Ordinary to_xml, to_xml_with_body_spans and body_frame_xml share the substantive
write_part route at document.rs:16343, document.rs:16351 and document.rs:16459.
The refinement preserves that route and Q1733's separate input account rather
than adding another serializer, public signature, acquisition or validation
pass (.claude/plans/F-X405-design.md:8415). Existing WordOperationWork, grouped
BodyPublicationContext and Source/map authority remain distinct.

## Pending qualification

The current inspected private return is still Result<()> at document.rs:16422.
That is consistent with this prospective refinement being unimplemented.
Actual caller consumption, borrow checking, all frame/mark and ordinary output
branches, old-error priority, sticky/spent/finalizer controls, full lower/upper
typechecks and original LOCAL remain required
(.claude/plans/F-X405-design.md:8415). The full prior contract and five-file HLD
impact remain unchanged. No semantic, provider, source-authority or completion
credit is awarded by this review.
