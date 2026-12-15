# F-X338, all, pass 1

**Reviewed**: working tree diff against `a360bfd91a0624bf4c78f29fbb054e543f05a64c`, 6 files changed, 1224 insertions(+), 48 deletions(-)
**Verdict**: 0 defects, 2 smells, 0 nitpicks

## Defects

None.

## Smells

### S1, Formatter custom run-property publication is not asserted on rendered text boxes or paired copies
`crates/rdocx/tests/regression_test.rs:428325-428382`

In `fx338_a1_a2_checked_vml_drawing_and_alternate_content_expand_across_routes_and_counts`, the formatter callback sets `formatted.run_properties = Some(CT_RPr { bold: Some(true), ..Default::default() })` for every rendered scalar, but the assertions at lines 428369-428381 only check callback count, original locations, path, occurrence index, and text. They never verify that bold run formatting actually appears inside every rendered `<w:txbxContent>` (and in both `mc:Choice` and `mc:Fallback` branches of `mc:AlternateContent`). A regression that dropped formatter run properties on checked text boxes or failed to publish them to the paired fallback copy would pass this test.

### S2, Repeated-visit header test inserts `w:headerReference` out of schema order and omits the duplicate-visit premise check
`crates/rdocx/src/template.rs:10778-10806`

In `fx338_repeated_visit_same_header_part_recomputes_per_visit`, `<w:headerReference w:type="first" r:id="{second_rid}"/>` is inserted right before `</w:sectPr>`, which places it after `w:pgSz` and `w:pgMar` instead of at the start of `w:sectPr` as required by OOXML `CT_SectPr` `xsd:sequence` child order. The test also does not assert before rendering that `raw_text_bearing_part_names()` actually yields `header_part` twice, so a silent premise regression could pass without exercising repeated per-visit recomputation.

## Nitpicks

None.

## Not found

- `correctness`: checked `template_text_box_ranges` in `crates/rdocx/src/document.rs:22886-22962` and `collect_checked_text_boxes` plus `prepare_unowned_textbox_edits` in `crates/rdocx/src/template.rs:2833-2975`. Empty index sets short-circuit, non-root or absent or multiple root owners refuse with named template errors, missing or duplicate requested `TextBox` indices refuse, paired `mc:AlternateContent` ranges are included, strict overlaps are merged while touching intervals remain separate, per-visit lookups use `checked.get(&part)`, and both `replace_original_template_literals` calls receive the exact exclusion slice.
- `contract`: matches `.claude/plans/F-X338-design.md` A1-A8, exact `pub(crate) fn template_text_box_ranges` signature, authorized two-row E9/E9b reconciliation in `crates/rdocx/tests/integration_test.rs:36686-36687`, and bounded `docs/hld/10-bindings-spec.md` update. No new public API, binding, trait, generic, module, crate, dependency, or feature flag.
- `panics`: no `unwrap`, `expect`, unchecked indexing, slicing, or integer overflow in shipping changes (`crates/rdocx/src/document.rs:22886-22962`, `crates/rdocx/src/template.rs:2833-2975`).
- `ooxml`: shipping code uses namespace-aware `scan_story_owners` and `paired_scoped_ranges`, preserves UTF-8 BOM and multibyte offsets, keeps unmodelled XML verbatim, and does not alter schema order in production serialization (test fixture schema-order issue recorded as S2).
- `structure`: adheres to `AGENTS.md` structural rules, smallest diff in existing files only, no speculative abstractions or forwarding wrappers.
- `hygiene`: zero untracked files in worktree, no `.claude/scratch/` files, no ad hoc or temporary files in `/tmp`, and all new tests operate strictly in memory without writing to disk.
