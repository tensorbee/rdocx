# F-X345 ready for integration

**F-ID**: F-X345
**Owner**: gemini
**Branch**: work/f-x345-gemini
**Worktree**: /Users/atulsharma/Documents/projects/tensorbee/rdocx-s962-f-x345-gemini
**Base**: 4d918ea9937b75135fa8c8131f426bfe1567ba77
**Head**: 490dc7268e635e672ecac079fbfa5c263967e857
**Design plan**: .claude/plans/F-X345-design.md
**Microscope**: .claude/reviews/F-X345-all-pass-1.md, 0 defects, 0 smells, 0 nitpicks
**Verify**: /verify --scoped F-X345, pass
**Hash harness**: unchanged, 49 entries match, 0 deltas
**Test gate**: ruby_markdown_keeps_owned_reading_pieces, ruby_markdown_field_preparation_preserves_current_ruby_and_fallbacks, ruby_markdown_follows_current_edits_and_reopen, ruby_markdown_exports_current_field_owners (with 981 pulldown-cmark neighbor and literal cases), rdocx-html 31 unit + 9 injection + 1 doctest, rdocx ruby 8/8 regression + 7/7 integration, rdocx markdown 12/12 regression, rdocx-cli markdown 4/4 + convert 3/3, 12/12 mutants killed, clippy -D warnings, cargo fmt --check, wasm32 check, prose_check 0 violations, sync_agent_skills 26 in sync, hash_harness 49/49, pass

## Summary

- Implemented literal `BASE (READING)` ruby reading notation in `crates/rdocx-html/src/markdown.rs` across ordinary formatted pieces, outer and inner code runs, entity reference lookahead (`reference_text`, `reference_ahead`, `run_has_ampersand`), admitted F-X349 `prepare_field_display` ordered and nonordered field results, and fenced `HTMLPreformatted` and `HTMLQuotedPreformatted` paragraphs.
- Preserved empty-side delimiter rules (no delimiters for empty emitted annotation, no leading space for empty base with nonempty annotation, nothing when both empty, un-trimmed annotation whitespace), inherited outer marks with explicit child false overrides (including Q-S961-INT-2316 four-piece gap/flank outputs), F-X337 physical code-run boundaries, Q-S961-INT-2310 unrelated no-ruby Simple field visibility in fenced blocks, and exhaustive `RunContent` matching without code-branch wildcards.
- Added comprehensive unit and Native regression coverage in `crates/rdocx-html/src/markdown.rs` and `crates/rdocx/tests/regression_test.rs` (including provider-Base RED verification, 12/12 mutant kills with exact source restoration, live `ruby_mut` edits, `split_ruby_base_run`, held clone isolation, refused edit preservation, save/reopen and 981 `pulldown-cmark` neighbor/literal cases) and reconciled the single pre-F-X345 base-only Markdown expectation in `fx358_ruby_publication_completes_required_current_properties`.
- Updated `docs/hld/10-bindings-spec.md` and `docs/hld/14-development-backlog.md` per the design plan `## HLD impact` and recorded clean pass-1 microscope review in `.claude/reviews/F-X345-all-pass-1.md`.
