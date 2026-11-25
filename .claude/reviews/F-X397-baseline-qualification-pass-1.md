# F-X397, baseline qualification, pass 1

**Reviewed**: The immutable tests-only Native source and ended first baseline, actual public physical-owner traversal and retained artifact claims. No product repair or full implementation review.

**Verdict**: 2 defects, 0 smells, 0 nitpicks. Two BODY save refusals qualify. CELL saves are unqualified and CONTROL cases unvisited.

## D1, document paragraph lookup does not select the top-level table cell

`crates/rdocx/src/document.rs:115075`, `:115103`, `:115183` and `:115188`, in frozen tests-only source0334ec81. The sole plan's corresponding assertion at `.claude/plans/F-X397-design.md:135` is also incorrect.

The tests use Document paragraph1 for both the top-level table-cell and block-control placements. Native `nth_paragraph_in_body` at canonical document.rs:24279 explicitly skips BodyContent::Table. For the table fixture, paragraph0 is Lead and paragraph1 is Tail. Actual CELL therefore has empty hyperlink_spans and stops before its save or edit. This is a test and design-callable selection defect, not a Native failure to expose a cell hyperlink. Changing only the paragraph ordinal cannot select that cell.

Use the actual public physical table/cell route. Immutable reads are `Document::table(0)` at document.rs:42904, `TableRef::cell(0, 0)` at table.rs:3552 and `CellRef::paragraph(0)` at table.rs:4018. Mutable edits are `Document::table_mut(0)` at document.rs:42913, `Table::cell(0, 0)` at table.rs:2912 and `Cell::paragraph_mut(0)` at table.rs:3208. These select the same actual stored table row/cell and, for the fixture's sole cell paragraph, the same physical paragraph. The direct row/cell accessors use the actual rows/cells, not a text match or flattened document paragraph ordinal.

Bind TableRef, CellRef and ParagraphRef as named values in a lexical inspection scope. Do not return a paragraph loan from chained temporary table/cell wrappers. For mutation, similarly bind the mutable table, cell, paragraph and run until the scoped edit ends. Extract owned observations or complete assertions before calling save. This preserves Rust borrow validity without a new helper API or model assignment.

Require actual one-table/one-row/two-cell geometry, the sole first-cell paragraph, the second-cell literal x and unchanged Lead/Tail. Before the run edit prove that actual selected paragraph's hyperlink is1..2 with rIdLink and the admitted direct accepted run1. Then use the existing run_mut1/set_text/set_bold on that paragraph, ending the borrow before publication. Apply this same physical route at initial immutable premises, fresh post-edit checks, saved/reopened reads and repeat reads, rather than correcting only the first lookup.

Keep the body and control selection paths separately source-qualified. The actual document traversal does enter block-control content. That does not imply it enters a top-level table, and the corrected sole plan must distinguish those cases. Original XML, wrappers, aliases, relationship target, direct run text/bold operation and all expected shell/current-child/neighbor assertions remain unchanged. The original F38918 corpus is not replaced or relocated.

## D2, sealed handover overstates retained input ZIP evidence

`F-X397-baseline-runtime1-20261125/HANDOVER.md:7` claims retained input ZIPs. The associated FIXTURES.json is the empty object and the actual fixtures directory has zero entries. None of the18 declared runtime members is an exported ZIP. A launch environment variable in REQUEST.json is not evidence that a file was produced or retained.

Preserve the original packet and manifest. The worker's forward correction, `.claude/scratch/F-X397-baseline1-ERRATA-20261125.json`, now explicitly records that exact input archive bytes were not retained/authenticated and the missing-export cause is unknown. The matching progress correction preserves the source and execution observations without retroactive artifact credit. This is the correct direction. Carry that limitation into downstream handoffs and do not recreate archives later and label them as this run's outputs.

The exact constructed input remains source evidence. Its four-entry ZIP constructor, actual Document::from_bytes success and actual main-part equality assertion precede the BODY save. The frozen original Q925 main XML has SHA256 `b4d7500d43f6ad98602571fdc9fc24b817ae5a4a20f6fc8993ff0e5bee5c3af1`. Those facts and raw body results qualify the reached functional refusal. They do not supply a missing ZIP hash, retained archive or independently inspected runtime package. A future actual export is a new identified epoch, not a repair of this seal.

## Actual qualification and identity

Read HANDOVER first and authenticated all eight ordinary source members, manifest `1c543eb9bd811ccc053c71e5a94be5fb70d94251d0e814bff4c6dbca162c6569`, and all18 ordinary runtime members, manifest `2c9425777be4c5d9fa4fe9622098ce9deeb98bbc7521387d8db1bd1cc956cac5`. Both packets are under active F397 `.claude/scratch/`, baseline-source1 and baseline-runtime1 dated20261125. The fixed source SHA256 is `0334ec81d67d4ebdac16f5653df6871d4870c65a08e38b7cdbd20b5f2ed96eb3`. Its complete Base document source is an unchanged prefix, with tests appended. Current comparison66fb and lowerfcaf remain the baseline's other source guards.

CHECK, fresh LIB and the two exact catalogue selections succeed. NOOP.stdout records actual BODY Err `cannot identify retained p nested namespace owner after mutation`, following actual parsed hyperlink1..2/direct run1 premises. EDIT.stdout records the same BODY refusal after the actual public text/bold mutation and fresh value checks. The test then performs immediate package/main and complete current-model atomicity assertions before proceeding. Its subsequent CELL assertion panic establishes those BODY atomicity checks completed.

Each body next fails a CELL lookup premise, at actual fixed lines115077 and115184 respectively. No CELL save/refusal, cell edit or CONTROL result is credited. Of six planned placement/mode save frontiers, exactly two BODY save refusals have genuine predecessor evidence. No successful save, repeat/reopen or exact-shell GREEN is observed. Source/config/first-error records and inert fresh-artifact descriptor remain valid separately from missing ZIP exports.

## Remaining boundaries

Correct only the affected fixture traversal and sole-plan callable statement in a normal phase, then independently review those actual changes before targeted qualification. Keep a forward evidence erratum and actual source-only/body limits. No baseline rerun is needed merely to classify these two findings. Product implementation, original18, source/candidate ambiguity/shadows, atomic refusals, scoped verification, implementation microscope and final gates remain pending.

No compiler, runtime, helper, controller, target, executable or retired/held tree was accessed by this reviewer. Only this canonical review file was written. Return to INT. This review is ended.

## Smells

None found.

## Nitpicks

None found.
