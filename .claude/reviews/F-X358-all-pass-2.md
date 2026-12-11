# Microscope Review, F-X358, All Aspects, Pass 2

**Scope**: Working tree diff on `work/f-x358-gemini` against base `bcf558cdd` (28 files changed, 5869 insertions, 1121 deletions).
**Contract**: `.claude/plans/F-X358-design.md`, `docs/hld/03-architecture.md`, `docs/hld/04-opc-and-packaging.md`, `docs/hld/08-rendering-spec.md`, `docs/hld/10-bindings-spec.md`, `docs/hld/14-development-backlog.md`.
**Summary**: 0 defects, 0 smells, 0 nitpicks.

## Pass 1 Disposition

- **D1 (`crates/rdocx/src/document.rs:11652-11662`, `crates/rdocx-oxml/src/text.rs:21480-21506`)**: Resolved. `CT_P::current_field_with_outer_chain` returns `(field, outer_chain, enclosing_locked)` propagating ancestor lock state across recursive fields. `compute_ruby_property_update` rejects both direct and enclosing locked fields before the equal-value no-op shortcut and before creating `FontManager`.
- **D2 (`crates/rdocx-html/src/emitter.rs:410-444`)**: Resolved. `emit_run` dispatches `RunContent::Ruby` before `emit_run_start`, closing any open `wrappers` first, and passes merged effective outer properties via `child_context` so base and annotation runs emit one merged formatting layer and honor inner overrides such as `bold: Some(false)`.
- **D3 (`crates/rdocx/src/document.rs:11131-11152`)**: Resolved. `run_needs_ruby_completion` inspects `RunContent::Field` through `field.cached_ruby_with_outer_chain(idx)`, matching `complete_runs_rubies_in` across contiguous and noncontiguous ordered results.
- **S1 (`crates/rdocx/tests/regression_test.rs:45276-45279`)**: Resolved. Removed the unused `ContentLocation` binding.
- **S2 (`crates/rdocx/tests/regression_test.rs:45550-45770`, `crates/rdocx-oxml/src/ruby.rs:1460-1565`)**: Resolved. Added tests covering HTML outer-bold with inner unbolded ruby base, legacy `hpsRaise > 32767` equal-value no-op versus material-edit refusal, direct and enclosing locked-field refusal, end-to-end `REF \f` bookmark copy of an unsaved freshly authored ruby into a `Heading1` destination paragraph (verifying destination-style `hpsBaseText`), and `replace_ordered_result_text` whole-ruby retirement plus locked-descendant refusal.

## Additional Verification Fixes Audited

- **Simple and complex field ruby results (`crates/rdocx-oxml/src/text.rs:13499`, `17483`, `17661`, `28253`)**: Verified `simple_result_run_display` delegates through `cached_run_display`, `update_simple_field_source` retires whole `w:ruby` elements after checking `ruby_contains_locked_descendant_field`, `project_ruby_complex_fields` passes `run_coverage: None` to avoid out-of-bounds indexing, and `needs_current_owner` includes `RunContent::Ruby` so complex field scalar overrides retire the whole ruby cleanly.
- **Unsaved ruby staging during `REF \f` update (`crates/rdocx/src/document.rs:36824-36835`, `crates/rdocx/src/field.rs:4555`)**: Verified `serialized_main_part_with_order` completes incomplete body rubies on a private staged clone only when `body_content_needs_ruby_completion` is true, leaving `&self` untouched so `ref_bookmark_runs` still copies the uncompleted fresh ruby for destination-context completion, and `apply_cached_field_updates` completes the candidate document rubies before serializing updated main field source.

## Aspect Findings

- **Correctness**: Zero findings.
- **Contract**: Zero findings. All five listed HLD files reflect the shipped model, and all required public and hidden APIs match `.claude/plans/F-X358-design.md`.
- **Panics**: Zero findings. No unchecked unwrap or indexing on untrusted XML input exists in production code.
- **OOXML**: Zero findings. `w:ruby` serializes under its owning `w:r`, preserves unmodelled XML verbatim, enforces required 5-child `w:rubyPr` `xsd:sequence` order, and separates legacy read-only `hpsRaise > 32767` retention from signed `-32768..=32767` publication validation.
- **Tests**: Zero findings. All new tests reside in existing test entrypoints with no new `tests/` binaries.
- **Structure**: Zero findings. No new trait, generic parameter, dynamic dispatch, crate, or module was introduced.
- **Hygiene**: Zero findings. Zero debug macros, placeholders, or stray files exist, `cargo fmt --all --check` passes, `prose_check.py` reports 0 violations, `sync_agent_skills.py --check` reports 26 skills in sync, and `hash_harness.py --check` reports 49 entries match.
