# F-X301, composition, pass 1

**Reviewed**: merge commit bd166993 (parents 320ab6e8 and 6283bf73) and handoff commit bff8a037 on `work/f-x301-claude`, and the merge-tree of current canonical `sprint/s96.1` f32b593f with `work/f-x301-claude`, tree 84400fa9 (`git merge-tree --write-tree` exit 0, merge base 6283bf73). F-X301's delta on the composed tree is 38 files, 3857 insertions and 396 deletions. Apart from hunk offsets it is identical to custody `COMPOSITION-vs-6283bf73.diff`, whose sha256 cf8a5bf9 I reproduced as `git diff 6283bf73 bff8a037`.
**Verdict**: 0 defects, 1 smell, 3 nitpicks

Line numbers are in tree 84400fa9. `crates/oxml-layout/src/font.rs` and `bundled_fonts.rs` are byte-equal there and at bd166993, because no commit after 6283bf73 touches them.

## Defects

None.

## Smells

### S1, F-X301's caller seeding makes F-X308's caller-only cold leg vacuous, and mutant M05 now survives
`crates/oxml-layout/src/font.rs:5102-5116`, `crates/oxml-layout/src/font.rs:1906-1910`, `crates/oxml-layout/src/font.rs:4541`, `crates/oxml-layout/src/bundled_fonts.rs:569-575`

F-X308's plan (`F-X308-design.md:173` and `:375`) requires `registered_bundled_ordinal` to use `REGISTRY.get()`, never `get_or_init`, so that a caller-only manager leaves the built-in roots cold. `fx308_builtins_are_exact_and_lazily_owned` checks this clause in one leg. It builds `FontManager::new_with_fonts` with one caller face, calls `font_data_for_face` on that face, then asserts `!fx308_registry_initialized()`. With F-X308 alone that lookup misses `memory_face_data`, so it reaches the `bundled` closure and `registered_bundled_ordinal`. F-X308's custody log `s961-f308-impl-1/logs/M05-registry-get-or-init.log` shows mutant M05 (`REGISTRY.get()?` replaced by `registry()`) RED at exactly that assertion.

F-X301's `load_caller_font` seeds every registered caller face's owner into `memory_face_data` at construction (`font.rs:1906-1910`). The same leg now returns at the ID-hit arm (`font.rs:4541`) and never calls `registered_bundled_ordinal`. The assertion still passes, but it no longer tests anything. I applied M05 to an export of tree 84400fa9 with its own target. `fx308_builtins_are_exact_and_lazily_owned` passed, and so did the whole `oxml-layout --lib` suite: 167 passed, 0 failed, 1 ignored. I then restored the file and confirmed it byte-equal to the tree blob with `cmp`. Production behaviour is unchanged, and unseeded Binary sources such as document-embedded fonts (`font.rs:1740`) still reach the closure. But after this composition, no composed test fails if the caller-only noninitialization rule regresses. Neither COMPOSITION.md nor the handoff mentions it. COMPOSITION.md says the F-X308 test assertions "keep their meaning", and for this leg that is not true.

The fix is test-only and can go in the composition. Make the caller-only leg route an unseeded caller Binary source through `font_data_for_face`, for example by removing the seeded entry from `caller.memory_face_data` before the lookup. Then record M05 RED on the composed tree.

## Nitpicks

- `crates/oxml-layout/src/font.rs:5240-5252`, COMPOSITION.md says the F-X308 overlay's owner "is the caller's own slice" under F-X301, but the leg asserts only that the owner is not the bundled process owner. `Arc::ptr_eq(&overlay_data.data, &overlay.data)` would pin that claim. It would also be the only control of caller-owner sharing on a bundled-base manager, because `fx301_caller_font_registration_seeds_selected_face_owner` (`font.rs:4694`) uses caller-only managers.
- Merge commit bd166993 message line 3 and custody `COMPOSITION.md:5-6` say canonical brings F-X300 ec008c7b after the claim Base. `git merge-base --is-ancestor ec008c7b 983d8b4e` succeeds, and no F-X300 commit lies in `983d8b4e..6283bf73`. Only F-X316 2b1283d0, F-X304 57b0f885 and F-X308 e7cc614b arrive with the merge. The F-X300 code that conflicted, the lazy selected copy, was already in Base.
- `crates/oxml-layout/src/font.rs:4681`, the doc comment still calls `FX301_SELECTED_COPY_BYTES` "the F-X300 selected-copy bytes". After the composition it counts only the unseeded fallback copy at `font.rs:4558-4563`.

## Resolution checks

1. **`crates/rpptx/src/html.rs:3-5`.** `Cow` is ungated and is used only by the always-compiled `SemanticExporter::picture_derived_text` (`html.rs:653-697`). `Ordering` is gated on `html-import` and used only by `compare_specificity` (`html.rs:3136`), which sits in the gated importer. The F-X301 delta adds no `feature =` gate except one `cfg!(feature = "system-fonts")`, so no F-X301 code stays on the retired `default-template` name. `rpptx` checks cleanly in a bare build and with `html-import` only. The bare build shows only the two known dead-code warnings from e1118639.
2. **`font.rs` `font_data_for_face`, the bundled branch (`font.rs:4532-4573`).** The bundled branch is byte-equal to canonical 6283bf73 apart from the F-X301 counter on the fallback. F-X300's plan anticipates the removal of the lazy copy: "With F308 actually integrated ... Remove the duplicate raw selected-owner table in the composed build" (`F-X300-design.md`, Selected F308 composition). Canonical already did this at e7cc614b and changed `fx300_bundled_base_and_selected_owners_preserve_isolated_sources` to `selected == 0`. That test passes on the composed tree. No other F-X300 test or plan clause refers to the selected copy. F-X301's plan says only that the `font_data_for_face` materialization copy "remains visible" and that the function "keeps its selected face/index and old unseeded fallbacks" (`F-X301-design.md:176` and `:302`), and the composition keeps both. The only reader of `FX301_SELECTED_COPY_BYTES` is `fx301_caller_font_registration_seeds_selected_face_owner`, and it never routes a bundled face. Its five `== 0` assertions are still live. Without seeding, a caller lookup misses the ID arm, `registered_bundled_ordinal` returns `None` for a caller source, and the fallback adds the payload length. None of the F-X301 assertions became vacuous. The vacuity is in F-X308's control, see S1.
3. **`crates/rdocx/tests/integration_test.rs`.** Both tests are kept intact. `fx308_feature_consumers_have_exact_surface` keeps its `cfg(all(feature = "html-import", feature = "render"))`, and the F-X301 test stays ungated with ungated helpers.
4. **The `.into()` fix (`font.rs:5241-5244`).** This is the migration F-X301's plan requires of every construction site. It is the only one the textual merge left, as the workspace all-targets all-features check confirms.

## Other semantic interactions

- **Constructions.** I grepped every `FontFile {`, `ImageData {` and `PositionedElement::Image {` across all crates in tree 84400fa9, the Python bindings, `rpptx` `pdf.rs` and the F-X308 test in `bundled_fonts.rs:859` included. Every construction compiles against `Arc<[u8]>` in the all-targets all-features check.
- **F-X308 lazy sources and F-X301's identity check.** `binary_source_owns_bytes` (`font.rs:4515`) calls `AsRef` on the face source, which for a `LazyBuiltinSource` would request and decode built-in bytes. Every caller guards it with caller-face identity. The guards are `load_caller_font`'s fresh caller IDs (`font.rs:1908`), `base_caller_ids` in the rebuild (`font.rs:1770-1786`), and `caller_ids.contains` short-circuiting in `retain_current_fonts` (`font.rs:2422-2423`). So no built-in face is decoded by this check, which is consistent with the passing `FX308_DECODES` assertions.
- **F-X304 57b0f885.** The binding changes are mechanical (`as_slice()` to `&*`, `to_vec()` to `Arc::from`) inside the existing `py.detach` closures, and both binding crates pass strict clippy. I did not rerun the installed Python carriers on the composed tree, and the handoff does not claim it did.
- **F-X316 2b1283d0, F-X319 07975428 and f32b593f, F-X307 82d55a77.** None touches `FontFile`, `ImageData`, `PositionedElement::Image` or the caller-font APIs. The F-X319 plan never mentions them. The F-X316 plan names `Arc<Vec<u8>>` package parts only. F-X301 is output-neutral, so the F-X307 container digest pin holds on the composed tree.
- **F-X306 pins.** In tree 84400fa9, `writer.rs` hashes to 5d81304b and `image.rs` to 5806d628, which match the 695c76c1 note.

## Composed runs, tree 84400fa9

These ran on a `git archive` export at `/private/tmp/s961-f301-comp-export` with its own target at `/private/tmp/s961-f301-comp-target`. The toolchain was 1.97.1 with `--locked --offline --jobs 2`, `RUST_MIN_STACK=8388608` and the oracle bin first on PATH. All exit 0.

- `cargo check --workspace --all-targets --all-features`, `cargo fmt --all --check`.
- Strict clippy with all targets and all features, `-D warnings`, on oxml-layout, oxml-pdf, rdocx-layout, rdocx-html, rdocx, rdocx-cli, rpptx, rpptx-cli, rpptx-render, rdocx-py and rpptx-py.
- `oxml-layout` lib with filters fx301, fx300, fx308 and issue290: 13 passed. These include `fx301_caller_font_registration_seeds_selected_face_owner`, `fx308_builtins_are_exact_and_lazily_owned`, `fx308_fixed_decoder_admits_exact_assets_only`, `fx308_artifact_size_inventory`, `fx308_segmenter_boundary_equivalence`, `fx300_bundled_base_and_selected_owners_preserve_isolated_sources` and `fx300_shaping_index_preserves_candidate_order_and_payload_bounds`.
- `oxml-layout --no-default-features` lib with fx301 and fx308: 5 passed.
- `rdocx-layout` lib with fx301 and fx300: 11 passed, the eight fx301 controls and F-X300 L5 to L7.
- `oxml-pdf` lib with fx301 and fx305, with the window off and with `parallel`: 13 passed each.
- `rpptx-render` fx301: 3 passed. `rdocx-html` fx301: 1 passed. `rpptx` lib fx301: 2 passed. `rdocx` lib fx301 and fx300: 3 passed.
- `rdocx` integration: `fx301_public_byte_fields_are_shared_slices_and_held_results_keep_bytes`, `fx308_feature_consumers_have_exact_surface`, `rich_section_merge_keeps_each_record_part_and_identity` and `rich_region_row_companions_follow_renamed_bookmarks` all pass.
- `rpptx` integration with fx301, fx218 and `ten_slide_write_api_deck_validates_and_reopens`: 22 passed. `rdocx-cli` `fx308_profiles_do_not_cross_ffi`: passed.
- Doctests for oxml-layout and rdocx-layout.
- `rdocx --no-default-features` check with no warnings. `rpptx` bare check and `html-import`-only check. WASM check of rdocx-wasm and rpptx-wasm.
- `python3 scripts/hash_harness.py --check`: 49 entries match.
- The M05 probe in S1, run against the fx308, fx301 and fx300_bundled filters and then against the full `oxml-layout --lib` suite. Both passed with the mutant in place.

Both paths were removed with `rm -r` afterwards, and `ls` confirms that both are gone. The writer's target was not used.

## Handoff

`.claude/handoffs/F-X301-ready.md` at bff8a037 passes `scripts/sprint_workflow.py validate-handoff` (ok, 983d8b4ed5be..bd16699365e6). Its Head bd166993 is an ancestor of the branch tip, and `git diff bd166993 bff8a037` changes only the handoff, with no `crates/` change after Head. Its Base, Microscope, composition paragraph and F-X306 pin statement agree with the merge. It describes the composition at 6283bf73 and makes no claim about f32b593f, so the run above is the evidence for the current tip. Its statement that no design decision outside both plans was needed stands. It does not record S1.

## Not found

- correctness: no wrong merge resolution, and no decode or copy introduced on the bundled path.
- contract: both F-X301 and F-X308 plans hold for resolutions 1 to 4. F-X300's plan anticipates the removal of the selected copy.
- panics: no new `unwrap` or indexing in the resolution hunks outside tests.
- structure: no new trait, generic, wrapper, feature or file from the merge.
- tests: only S1 and the first nitpick.
