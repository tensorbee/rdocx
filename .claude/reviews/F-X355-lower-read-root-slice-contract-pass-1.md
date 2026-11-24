# F355 lower read-root slice contract pass 1

Defects: 0. Smells: 0. Nitpicks: 0.

## Scope and disclosure

Review only Root's proposed private lower read-root feasibility slice in the final section of .claude/plans/F-X355-design.md, beginning at :886. Read its selected representation/signatures and ordinary canonical reader/producer source. Earlier core/F346 source authorship and prior F355 assessments are context, not recertified. No private tree, target or runtime evidence was inspected. This is finite contract assessment, not source preparation or complete provider review.

## Actual reader and producer seams

Ordinary CT_Document::from_xml performs admission and enters its substantive admitted reader at crates/rdocx-oxml/src/document.rs:14271. The existing private from_xml_admitted_with_properties establishes one Reader over the caller slice, trim(false), controls and optional Field registry at :14294. An optional independent birth observer can share that actual core without a second parse or changing the legacy absent-observer route. The observer must not depend on origins being Some: ordinary fieldless documents currently do not install that registry.

Direct body paragraph construction is in the actual qualified body reader at crates/rdocx-oxml/src/document.rs:13840, with a separate successful Empty paragraph path at :14011. The body retains its actual child values and builds their enclosing BodyContent Arcs at :14075. Staging rows with each completed child until that construction is a real producer seam for its Weak. A later traversal or equal model lookup is unnecessary and would not supply the same authority.

Direct table-cell paragraphs also have actual successful insertion paths. The cell reader appends paragraph observations with CellContent(content.len()) before pushing the actual paragraph at crates/rdocx-oxml/src/table.rs:2598 and :2602, and its Empty counterpart at :2703. The row reader carries RowCell(cells.len()) after successful cell parsing/root retention at :3047. The table reader carries TableRow(rows.len()) before the successful row push at :3595. These existing paths supply navigation slots, not original input geometry. The proposed source work still must capture exact paragraph envelopes from that same original Reader and carry both facts together through those successful pushes.

Started direct tables/rows/cells already pass that Reader through their substantive constructors. This makes a same-slice/BOM proof a coherent bounded implementation direction. It does not prove the new observer exists. Synthetic/default cell paragraphs, failed construction and None/RawXml fallbacks have no actual qualified paragraph event from which this slice could fabricate a birth row. Unsupported capture or namespace-completion domains remain excluded and must not be mislabeled as proved direct/table positives.

## Scoped old outcome and Pending

ScopedWordOperation::source_document first checks operation membership and refusal, builds the actual combined source/Word/publication map, obtains admitted input and invokes the same lower reader at crates/rdocx-oxml/src/document.rs:7641. It then commits publication ownership, publishes ordinary property facts and installs read_facts before returning at :7667 through :7679. The observed variant must complete that same reached work before returning its new inner metadata outcome. Returning inner Pending immediately after CT_Document parsing would skip existing scoped effects and violate the selected slice.

The selected nested Result signatures at .claude/plans/F-X355-design.md:597 and :603 express this separation: old parser/membership/map/admission/bookkeeping outcomes remain outer, while new row Allocation/Size remains inner after complete old lower success. The final slice explicitly requires preserving that order. Metadata failure can stop only disposable observation allocation. It cannot skip old parsing, silently discard a required positive, clear another Pending or manufacture a span. Existing semantic and Arc allocation behavior remains its actual old behavior, without a universal fallible-allocation claim.

The ordinary/scoped observed readers have concrete callers in their existing factory and operation paths. No new callback, Source factory, receipt, work allowance or role conversion is needed merely to return the observations. Exact private parameters, first-failure storage, fallible row/path growth and output staging remain author work and must receive separate source assessment.

## Representation and finite inventory

Opaque ParagraphSourceRoot can own the original Weak, input range and private producer route described at .claude/plans/F-X355-design.md:566. Its locate lifetimes at :586 allow the Weak/range borrows to remain tied to the row while the target borrow is tied independently to supplied current BodyContent. A substantive lookup can follow the private route and validate current structural kinds without allocating a public path or cloning the model. A missing route returns None. Successful structural lookup does not certify current as an authenticated COW successor, exactly as required at :614.

Direct and TableCell are real supported target forms for this first slice. The selected ControlParagraph variant can remain part of the target type without claiming construction or lookup qualification for body controls in this experiment. Likewise omitting ParagraphRootPublication and its five unimplemented publication methods from this preparation is honest subset scope. The complete final inventory remains three types/eight lower methods plus the core function, as recorded at .claude/plans/F-X355-design.md:610 and in the final slice. A partial reader experiment does not satisfy that full provider inventory.

Separate fresh source/target custody avoids silently mixing this subset into F346's observed paragraph tree. The proposed unchanged core overlay is a prerequisite identity, not new qualification established here. Native ordinary OPC input joins, scoped matched archives, old frozen Original association, COW succession, publication methods, emission, storage/funding and full A5/A6/B1/B2 remain explicitly unimplemented by the slice.

## Disposition and activity

Zero defects, zero smells and zero nitpicks in the bounded source-feasibility contract. Genuine direct/table, ordinary/scoped, BOM and error controls must exercise actual producers. If their needed geometry cannot be carried, the author must stop at the exact seam rather than blanket-mark the required positives Unknown. All old assertions and semantic policies remain protected. No source lease, compiler result, full reader coverage, SourceReady, provider or formal advancement follows from this review.

Read ordinary canonical Rust and current plan/progress context. No source or shared record changed. Only this report was written. No Cargo, runtime, saved helper/controller/script, process record, private live tree, target, held tree or stopped alias task was accessed. End review pass.
