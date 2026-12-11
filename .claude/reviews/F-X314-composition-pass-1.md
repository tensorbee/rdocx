# F-X314, composition, pass 1

**Reviewed**: the no-ff merge bc6babe5 of canonical 0487c379 into worker `work/f-x314-claude`, on top of behaviour commit c3dd5e7c. Evidence hashes:
- `COMPOSITION.diff` (`git show --cc bc6babe5`) has sha256 a4d42186, recomputed equal.
- The composed `F-X314.patch` (`git diff 0487c379 bc6babe5`) has sha256 5648b92c, recomputed equal. It spans 39 files, with 5074 lines added and 262 removed.
- `RUNS.json` has sha256 c1f14384.

This review covers the merge only. The behaviour diff was reviewed in microscope passes 1 to 5.

**Reviewer**: independent, did not write the code or the merge. No code or tracked file was changed. No cargo build or test was run. Recorded runs were read for their inputs, assertions and source identity.

**Verdict**: 0 defects, 0 smells, 0 nitpicks

## Writer claims, verified

- **Behaviour commit equals pass 5 plus the reviews.** `git diff 7f5f04e0 c3dd5e7c -- . ':!.claude'` has sha256 4d3fff77, equal to the pass 5 reviewed diff. The only `.claude` paths it adds are the five `F-X314-microscope-pass-{1..5}.md` files, and each equals the custody copy byte for byte (`cmp`). The commit message carries the `Tests,` and `Harness,` trailers and has no `Co-Authored-By`.
- **Only one conflict, both blocks kept.** `git show --cc` lists two files. The first is `crates/rdocx/src/field.rs`, with one hunk at the head of `mod tests` (`@@@ -23776,62 -24106,400 +24120,456 @@@`). The second is `integration_test.rs`, which `--cc` shows only because canonical edited lines near the F-X314 block.
  - I compared the sorted added and removed lines of every F-X314 file for the behaviour diff against Base and for the composed diff against canonical. All 34 behaviour files are identical except `integration_test.rs`, and that includes `field.rs`. So no F-X314 line was lost or altered in the merge. No canonical line leaks into the composed diff for those files.
- **One compile adaptation.** `git diff c3dd5e7c bc6babe5 -- crates/rdocx/tests/integration_test.rs` has three hunks. Two are canonical's own edits, at `:21458` and `:27454`. The third is the F-X314 building block helper at `:37991-37996`, which wraps `BodyContent::Paragraph(Box::default())` in `std::sync::Arc::new(..)` for `CT_Body::content: Vec<Arc<BodyContent>>`. No assertion changed.
- **Plan file equals canonical.** `git diff 0487c379 bc6babe5 -- .claude/plans` is empty.
- **Composed tree identity.** All 325 tracked files under `crates/`, plus `Cargo.lock` and `Cargo.toml`, in `trees/composed` equal `git show bc6babe5:<path>`. `scripts/treehash.py` on `trees/composed` gives 117c6b0b. That equals the source record of `composed-rdocx-lib` and of the composed wheel build.
- **Reruns on the composed tree.**
  - `native-composed-integration.log`: 75 GREEN and 0 RED.
  - `native-composed-oxml.log`: 1319 passed.
  - `native-composed-core.log` and `native-composed-rpptx.log` (A12): pass.
  - `composed-fmt.log` and `composed-clippy.log`: present.
- **rdocx lib.** `native-composed-rdocx-lib.log` has 1204 passed and 5 failed. `field::tests::style_closure_reads_word_values_like_the_model` passes (`:937`).
- **The five failures.** `scripts/native_oracle.sh:7` prepends `~/.local/share/rdocx-oracles/bin` and `/opt/homebrew/bin`, and `scripts/chain_lib_compare.sh` reruns the five tests with it, on composed and on `trees/canonical-harness`. `canonical-harness` has 0487c379 content: `document.rs`, `text.rs`, `field.rs` and `Cargo.lock` equal `git show 0487c379:`, and its `lib.rs` has no `escape_word_attribute`. On both trees:
  - `large_word_and_presentation_pdfs_preserve_logical_reading_order`, `word_and_powerpoint_chart_pixels_are_identical` and `fx195_variable_svg_paint_matches_independent_static_instances` pass.
  - `issue430_body_reference_split_keeps_unique_ids_and_exact_surrounding_payload` fails. It is pre-existing, as passes 1 to 5 recorded.
  - `watermark_renders_behind_body_text_on_every_page` fails.
- **The watermark claim is substantiated.** The assertion vectors are identical on both trees:
  - left `[10462573509370717484 ×5, 11920620603296833402]`
  - right `[8654160490163008642 ×5, 9924658905511625255]`

  The panic is at `document.rs:99815` on canonical and `:99818` on composed. The 3-line shift matches F-X314's `rdocx` `document.rs` hunks above that line. So the failure is canonical's own on this host and is not caused by F-X314. The INT should route it separately.
- **Python.**
  - `a13-composed.log`: 20 passed.
  - `controls-composed.log`: 8 passed.
  - The composed wheel bf202232 was built from `trees/composed` (tree 117c6b0b), and its record has `installed_equals_member` set to true.
- **Harness.** `harness-composed-manifest.json` is byte-identical to `harness-canonical-manifest.json` and to `harness-base-manifest.json` (`cmp`). The composed all-parts scan reports 94 parts, 6621 attributes and 0 hits.

## Focus questions

- **F-X298 copy-on-write `Arc` and the F-X314 escape and decode.** The `Arc` change wraps model ownership: `Vec<Arc<BodyContent>>`, an `Arc` glossary and `Arc` identifiers, with `Arc::make_mut` before mutation. No serializer or reader that F-X314 edits is wrapped, duplicated or bypassed.
  - The building block writers `building_block.rs` `word_value` and `updated_word_value` work on bytes and are untouched by F-X298, apart from `as_deref` and `Arc::make_mut` on the glossary handle.
  - Escapes are applied once at the writer, and decoding happens once at parse. Neither depends on whether a node is shared, so nothing can apply twice.
  - The composed A6 building block legs are all GREEN: name, category and description, each fresh and updated, plus the gallery control. So are A11 (b) to (f), A16 (b) on a regenerated run font, and A9 hyperlink unwrap and rename, which exercise regeneration under the shared model.
- **F-X298 call paths that read or write Word attribute values.** I scanned the canonical product delta (`git diff 7f5f04e0 0487c379 -- crates`, excluding the test files) for added XML attribute I/O. The patterns were `attributes()`, any `escape`, `from_utf8`, `BytesStart`, `push_attribute`, `write_event`, `decoded` and lexical `="` splices. Outside `mod tests` the only hit is the refactor of `remap_authored_bookmark_marker` into `remapped_bookmark_marker` and `bookmark_marker_remap_changes` (`rdocx-oxml` `text.rs`, hunk `-28611`). It rewrites an integer `w:id` in raw marker bytes, which no F-X314 rule covers.
  - The style and font consumers F-X298 touches are signature changes only, such as `body_references_style(content: &[Arc<BodyContent>], ..)`.
  - The new "would change" predicates (`authored_bookmark_remap_changes`, `visit_authored_drawings_changing`) gate integer bookmark ids and drawing relationship ids, not attribute text.
  - F-X298 adds no new attribute writer and no new raw reader of a value that F-X314 decodes.
- **Coverage of the pass 1 interaction sites.** Both are covered. The six A6 building block legs plus the gallery control are GREEN in `native-composed-integration.log`, and the `field.rs` closure leg passes in `native-composed-rdocx-lib.log:937`.

## Defects

None.

## Smells

None.

## Nitpicks

None for the merge. The pass 5 nitpicks (N1, N2, N5, N6, N7) concern the behaviour diff. The merge does not touch them.

## Not found

- **Merge correctness.** No lost, duplicated or altered F-X314 hunk.
- **Contract.** The plan equals canonical, and clarifications 1 to 4 are present.
- **ooxml and structure.** The merge adds no new type, file or helper. The only adaptation is in test code.
- **Panics.** The adaptation uses no unwrap or indexing.
