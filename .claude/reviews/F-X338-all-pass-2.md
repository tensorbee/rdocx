# F-X338, all, pass 2

**Reviewed**: working tree diff against `a360bfd91a0624bf4c78f29fbb054e543f05a64c`, 6 tracked files changed (1295 insertions(+), 48 deletions(-)) plus `.claude/reviews/F-X338-all-pass-1.md`
**Verdict**: 0 defects, 0 smells, 0 nitpicks

## Defects

None.

## Smells

None.

## Nitpicks

None.

## Not found

- `correctness`: `template_text_box_ranges` (`crates/rdocx/src/document.rs:22886-22962`) and `collect_checked_text_boxes` / `prepare_unowned_textbox_edits` (`crates/rdocx/src/template.rs:2833-2975`) resolve checked physical `TextBox` indices on each visit's exact raw buffer, enforce exact root existence and uniqueness, enforce complete index correspondence without partial fallback, retain `paired_scoped_ranges` for `mc:AlternateContent`, merge strict overlaps while preserving touching intervals separately, and pass identical exclusion slices to both `replace_original_template_literals` calls.
- `contract`: conforms to `.claude/plans/F-X338-design.md` A1-A8, exact `pub(crate) fn template_text_box_ranges` signature, authorized two-row E9/E9b reconciliation in `crates/rdocx/tests/integration_test.rs:36686-36687`, and bounded `docs/hld/10-bindings-spec.md` updates. No new public API, binding, trait, generic, module, crate, dependency, or feature flag.
- `panics`: no `unwrap`, `expect`, unchecked indexing, slicing, or integer overflow in shipping code.
- `ooxml`: namespace-aware discovery and pairing preserve UTF-8 BOM and multibyte offsets, preserve unmodelled XML verbatim, and S2 is resolved (`crates/rdocx/src/template.rs:10778-10785` inserts `w:headerReference` at the start of `w:sectPr` in schema child order).
- `tests`: S1 and S2 from pass 1 are resolved. `fx338_extract_box_bold_counts` (`crates/rdocx/tests/regression_test.rs:428229-428264`) and lines `428416-428430` verify formatter run-property publication on every rendered text-box copy (including both Choice and Fallback of `mc:AlternateContent`) and verify non-formatter routes emit zero bold runs. `fx338_repeated_visit_same_header_part_recomputes_per_visit` (`crates/rdocx/src/template.rs:10802-10822`) proves the two-relID same-part visit premise before rendering. All scoped tests pass (51 `template::` lib tests, 4 `fx338_` regression tests, 9 `template_` integration tests including full 126-row and 70-row suites) and `hash_harness.py --check` reports 49 entries match.
- `structure`: adheres to `AGENTS.md` structural rules, smallest diff in existing files only, zero speculative abstractions.
- `hygiene`: zero stray or ad hoc untracked files in the worktree (only `.claude/reviews/F-X338-all-pass-1.md` and this pass-2 review), no `.claude/scratch/` directory, no `/tmp` feature artifacts, and all new tests run strictly in memory with no disk writes.
