# F-X338 ready for integration

**F-ID**: F-X338
**Owner**: gemini
**Branch**: work/f-x338-gemini
**Worktree**: /Users/atulsharma/Documents/projects/tensorbee/rdocx-s962-f-x338-gemini
**Base**: a360bfd91a0624bf4c78f29fbb054e543f05a64c
**Head**: 1f2f534b4123efece5e809efc75165b6e3118d5d
**Design plan**: .claude/plans/F-X338-design.md
**Microscope**: .claude/reviews/F-X338-all-pass-2.md, 0 defects, 0 smells
**Verify**: /verify --scoped F-X338, pass
**Hash harness**: unchanged, 49/49 hash entries match
**Test gate**: regression (51 template:: lib tests, 4 fx338_* regression_test suites covering A1..A8, and 9 template_ integration_test suites including 126-row E9/E9b and 70-row contracts), pass

## Summary

Added crate-private `template_text_box_ranges` in `crates/rdocx/src/document.rs` to map checked physical `TextBox` owner indices onto each visited raw source buffer through namespace-aware `scan_story_owners` and `paired_scoped_ranges`, enforcing exact root and owner correspondence, sorting nonempty spans, and unioning strict overlaps while keeping touching intervals separate. Updated `prepare_unowned_textbox_edits` in `crates/rdocx/src/template.rs` to collect checked physical `TextBox` keys and sticky part root kinds recursively and pass resolved per-visit exclusions to both `replace_original_template_literals` calls. Added A1-A8 unit and regression tests, reconciled only the two authorized E9/E9b assertions in `crates/rdocx/tests/integration_test.rs`, updated `docs/hld/10-bindings-spec.md`, and remediated pass-1 microscope smells S1 and S2 to `0 defects, 0 smells, 0 nitpicks` in pass 2.
