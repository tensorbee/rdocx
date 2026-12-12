# F-X384 corrective microscope, all aspects, pass 3

Reviewed the canonical working comparison correction against the approved F-X384 plan. The five files cover 284 additions and 217 deletions in comparison.rs and the F-X384 paragraphs in HLD03, HLD04, HLD10 and HLD12. Other stories' hunks in those documents are outside this review.

**Verdict** 1 defect, 2 smells, 0 nitpicks.

## Correctness, contract and OOXML

D1. Whitespace filtering in the shared source-value producer drops the entire format and source key for a nonempty, whitespace-only text element. At `crates/rdocx/src/comparison.rs:22133`, the early continuation can erase a difference between a bold and an italic whitespace run, or between equal whitespace runs with different opaque root attributes. This reaches publication. The direct inline-control comparator at `crates/rdocx/src/comparison.rs:31136` can return original XML early at line 31143. The actual Field-result publisher can make the same decision at `crates/rdocx/src/comparison.rs:33901`. Filtering characters should not silently discard the owning key. The plan requires whitespace to carry formatting at `.claude/plans/F-X384-design.md:41`. Keep the accepted destination case with embedded whitespace versus a separate plain whitespace run and add a negative using different formatting or source facts on that run. The HLD's new promise at `docs/hld/10-bindings-spec.md:3649` concerns the destination check.

## Structure and resource work

S1. For a changed paragraph deep inside nested tables, projection first constructs the changed child, then deep-clones its original parent and overwrites the copied child at each level. Follow the recursive call at `crates/rdocx/src/comparison.rs:14846` and replacement at `crates/rdocx/src/comparison.rs:14854`. CellContent owns its nested table by value at `crates/rdocx-oxml/src/table.rs:3657`. Nested content controls take the same path at `crates/rdocx/src/comparison.rs:14759` and `crates/rdocx/src/comparison.rs:14766`. For a chain of depth d with a single changed leaf this copies the nested chain repeatedly. Preserve the no-write sharing control while cloning a changed top-level analysis slot at most once and editing the owned descendants in place.

S2. The span loop at `crates/rdocx/src/comparison.rs:13316` can compare a single run key against many right-hand splits. When physical properties differ, `crates/rdocx/src/comparison.rs:21739` and line 21741 repeatedly clone complete direct and effective property records merely to discard the ignored fields at `crates/rdocx/src/comparison.rs:34227`. The discarded revision payload owns raw byte vectors at `crates/rdocx-oxml/src/run_properties.rs:814`. A long source run with a large retained property shell pays for its full clone once per matching displayed span. Compare the modeled portion by reference or bound its normalization to once per actual input key.

## Tests, panics and hygiene

The five affected comparison unit cases passed in reconcile-expanded.log, including the unchanged-slot identity check at `crates/rdocx/src/comparison.rs:58752`. The sixth listed Native case concerns the separately corrected template fixture. Both F384 public controls and the four F387 controls passed in toc-comparison-public-qualification.log. The five-owner and edited-source assertions are at `crates/rdocx/tests/regression_test.rs:428911` and `crates/rdocx/tests/regression_test.rs:428966`. These outcomes cover the reported regressions. They do not distinguish D1. The direct and effective format checks, exact barriers, explicit empty text, tab and break forms still have separate branches at `crates/rdocx/src/comparison.rs:13334`. Byte comparisons on bounded spans do not slice a UTF-8 string at an arbitrary character offset. No additional panic or OOXML finding.

The scoped changes introduce no filesystem writer, fixture, test binary or temporary checkout. The canonical qualification logs and diagnostic binary are active sprint evidence. No hygiene findings or nitpicks.
