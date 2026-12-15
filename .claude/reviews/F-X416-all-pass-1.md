# Microscope Review: F-X416 (Pass 1)

**Feature**: `F-X416`, Expose rich headers and footers, paragraph bookmarks, field-char runs and left borders on the Word facade
**Scope**: working tree on `work/f-x416-gemini`
**Lenses**: correctness, spec, schema, security, bindings, hygiene
**Findings**: 0 critical, 0 major, 0 minor

## Summary

Reviewed `crates/rdocx/src/document.rs`, `crates/rdocx/src/paragraph.rs`, `crates/rdocx/src/lib.rs`, tests and HLD updates against `.claude/plans/F-X416-design.md` (A1 to A4, C1 to C3, Q-S962-07).

## Lens results

- **Correctness**: 0 findings. `HeaderFooterBuilder` and `set_*_header_paragraphs`/`set_*_footer_paragraphs` reuse the atomic staged publication pipeline and enable `w:titlePg` on first-page variants while leaving plain `set_header`/`set_footer` untouched. `Paragraph::border_left*` mutates only `CT_PBdr.left`, preserving sibling edges. `section_landscape_with_size` leaves US Letter `section_landscape()` unchanged. `ensure_hyperlink_style` checks for `DefaultParagraphFont` before linking `based_on`.
- **Spec & schema**: 0 findings. `add_bookmark_start`/`add_bookmark_end` delegate to `CT_P::insert_bookmark_start`/`end`, `add_field_char_*` and `add_field_instr` preserve exact run insertion order with `xml:space="preserve"`, and `set_doc_defaults_*` writes `w:rPrDefault`/`w:pPrDefault` through staged style mutation. HLD `04` and `10` are updated.
- **Security**: 0 findings. Bookmark names, field instructions, font names and hyperlink colors are validated with `reject_non_xml_characters` and XML-escaped, and empty bookmark/font names or non-positive half-point sizes are rejected cleanly.
- **Bindings**: 0 findings. Strictly additive Rust facade surface (`HeaderFooterBuilder` exported from `rdocx`).
- **Hygiene**: 0 findings. `git status` shows only the 8 planned source/test/plan/HLD files plus this review file. Zero stray, untracked, PDF, PNG or temporary files exist in the worktree. Shared `CARGO_TARGET_DIR` was used with zero duplicate target directories created.

## Verification record

- `cargo test -p rdocx --test integration_test` (all 4 new `F-X416` tests): 4 passed, 0 failed.
- `cargo test -p rdocx --test regression_test -- style_mutations_reject_a_defect_they_introduce_behind_repeated_style_ids`: 1 passed, 0 failed.
- `cargo clippy -p rdocx --all-targets --all-features -- -D warnings`: pass.
- `cargo fmt --all --check`: pass.
- `python3 scripts/prose_check.py`: 0 violations.
