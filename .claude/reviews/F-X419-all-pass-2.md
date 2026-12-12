# F-X419, all, pass 2

**Reviewed**: working tree diff against `d0bf6e3e88d86f17f4860de017254cae60a063fd` (`18 files changed, 2721 insertions(+), 307 deletions(-)`) across all seven lenses (`correctness`, `contract`, `panics`, `ooxml`, `tests`, `structure`, `hygiene`)
**Verdict**: 0 defects, 0 smells, 0 nitpicks

## Pass 1 disposition

- **D1** (`crates/rdocx/src/revision.rs:2792`): fixed. `staged.to_xml()?;` is restored before reopening, and `docs/hld/03-architecture.md` reflects that the serializability guard remains intact.
- **D2** (`crates/rdocx/src/document.rs:11174`, `crates/rdocx/src/document.rs:11228`, `crates/rdocx/src/comments.rs:2207`): fixed. `paragraph_is_clean_for_open_validation` and `anchor_comment_in_body` now reject paragraphs whose `CT_PPr` or `CT_RPr` carries extra attributes, extra XML, revision markers, change records or revision XML, and `paragraph_may_contain_textbox` treats `paragraph.equations` as requiring the raw XML pass.
- **D3** (`crates/rdocx-py/src/document.rs:13205`): fixed. `refresh_plain_cell_fingerprint` now verifies `self.owners[table_index].body_slot == Some(body_slot)` before updating cell owners and piece metadata.
- **S1** (`crates/rdocx/src/document.rs:45957`): fixed. Unused `Document::has_defined_table_style` was removed.
- **S2** (`crates/rdocx/src/document.rs:49897`): fixed. `commit_direct_body_table_cell` now uses bounds-checked `get_mut` and `if let` with `debug_assert!` instead of an unconditional production `panic!`.

## Defects

None.

## Smells

None.

## Nitpicks

None.

## Not found

- `correctness`: all five pass 1 findings are verified closed. Single-cell plain mutations (`try_local_plain_cell_edit`), plain run appends (`try_local_plain_paragraph_add_run`), aligned property edits (`edit_paragraph_properties_aligned`), clean-root open validation (`validate_open_document_stories`), textbox-gated replacement and story reads (`replace_batch`, `other_story_texts`), single-paragraph comment literal guard (`anchor_comment_in_body`), revision inactive-subtree copy (`compute_subtree_activity`), and PowerPoint replacement validation plus notes comparison (`validate_replacement_candidate`, `slide_notes_equal_xml`) all preserve fallback paths, error ordering and handle staleness. Debug-mode `assert_word_inventory_rebuilds()` passes across all 49 `rdocx-py` library tests.
- `contract`: XML control-character refusals, missing external hyperlink refusals, typed-malformed related header refusals, expected-count mismatch refusals, `staged.to_xml()?` serializability refusals, and PowerPoint `Parsed` delta-commit invariants (`ppt_delta_commit_matches_checked_whole_path`, `commit_counters_follow_real_work`, `ppt_changed_records_keep_replace_contract`) remain intact.
- `panics`: zero production `panic!` sites remain in the diff. All `.expect(...)` calls in `crates/rdocx-py/src/document.rs` guard invariants already checked by `is_some()` or exact pre-counted `RevisionPreparation` birth iterators in the same function.
- `ooxml`: `<w:tc>` fingerprinting (`plain_cell_fingerprint`), `<w:tcPr>` presence offset, namespace cleanliness (`has_clean_main_namespaces`) and verbatim preservation of unmodeled XML and schema child order are verified intact, with `49/49` hash harness entries matching.
- `tests`: all new regression and scaling tests (`fx419_*`) live inside `crates/rdocx/tests/regression_test.rs` and `crates/rpptx/tests/integration.rs`, with no new files created under `tests/`.
- `structure`: no new traits, generic parameters, feature flags, crates or modules were introduced. Every added helper has at least one real caller.
- `hygiene`: `git status --short` contains only the expected modified tracked files and pass 1/2 review records. `.claude/scratch/`, the scratch directory and `/tmp/fx419*` are clean.
