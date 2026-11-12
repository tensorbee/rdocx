# F-X298, stage2b-snapshot, pass 2

**Reviewed**: frozen snapshot `/private/tmp/s961-f298-stage2b-snapshot-1`. WORKTREE_AT_SNAPSHOT.patch and STAGE2B_WORKTREE.patch are both sha256 0275475165cea1653f8ff8c5f803aa08c31807cdc20571b44a2836ae0cade7df against Base d6219d76 (34 files, 9019 insertions, 5060 deletions). STAGE2_WORKTREE.patch is 2339f380. Other snapshot files: F-X298-design.md 8324f137, F-X298-progress.md 53332a1e, PUBLIC_MIGRATION.md a57679d7, RUNS.json cb1f3154. Trees were rebuilt from Base plus each patch for reading only. The stage 2b tree hashes match STAGE2B_FINAL_SHA256. The stage 1b to stage 2b delta is 3219 diff lines across content_control.rs, document.rs, field.rs and template.rs in rdocx, document.rs in rdocx-oxml, document.rs in rdocx-py, HLD 03, 10 and 12, and the plan. Line numbers below are stage 2b tree lines unless marked Base.
**Reviewer**: claude independent microscope subagent
**Verdict**: 2 defects, 2 smells, 2 nitpicks

## Defects

### D1, closed

All selected routes now locate on borrowed slots and detach only the target.
- `nth_paragraph_in_body` uses new borrowed mirrors (`crates/rdocx/src/document.rs:23116` onward) that match `nth_paragraph_in_control`, `_in_table`, `_in_row` and `_in_cell` branch for branch, including the boundary walk that skips controls past `rows.len()`.
- `nth_table_in_body` reuses `nth_table_in_body_ref` per slot. It matches the mutable Table, Cell and ContentControl schedule.
- `section_mut` (47781) and `last_paragraph_mut` (43521) detach only the selected slot.
- The legacy form and text-box mirrors in `crates/rdocx/src/field.rs:2376` to `2667` match their setters.
  - Each returns None wherever the setter can fail (`validate_legacy_form_owner`, `inline_legacy_form_fields_with_content_indices`, the inline boundary check). An unsafe or erroring slot therefore still runs the real walk, so the first error is unchanged.
  - The skip rule `remaining >= count` keeps the shared counter exact across the two back-to-back walks.
  - `legacy_textbox_count_in_drawing` (2558) follows `mutate_drawing_textbox`: anchor shapes only, text_body before shape.text, form then text box per nested paragraph.
  - The Row and Cell wrapping in `set_nth_legacy_form_in_control` and `set_nth_legacy_form_in_shape_control` is mirrored by the row and cell counts.
- `count_slot_controls` (`crates/rdocx/src/content_control.rs:344`) mirrors the replacement walk order, and the end-of-walk total check is unchanged.
- Controls: RED in runs 119, 127, 128, 140 and GREEN in run 147, all on swapped worker builds. No control exercises an error-ordering case. The error path is verified by inspection only.

### D2, closed

`commit_direct_body_table` (42054) and the element XML paragraph replacement install a new Arc after a borrowed kind check. `fx298_whole_slot_replacement_installs_a_new_handle` pins zero copies. RED in run 098, GREEN in runs 097 and 147.

### D3, closed

PUBLIC_MIGRATION.md lines 18 to 42 now cover:
- every public type that embeds `CT_Body`
- the new Clone meaning
- nested text-box and building-block sharing
- the doc-hidden additive `paragraph_slots` and `table_slots`

HLD 10 lines 4691 to 4700 carry the same. The copy example at line 81 is corrected.

### D4, HLD 03 records closed work as open, and HLD 12 omits the stage 2b controls
`docs/hld/03-architecture.md:86`
`docs/hld/12-testing-strategy.md:120`

HLD 03 lines 86 to 89 state: "Some whole-model visitors, such as Field normalization, still detach every slot they walk even when nothing changes, and the legacy text-box form listing still deduplicates nested paragraphs by address. Both are open." Stage 2b changed both:
- Field normalization now runs through `visit_body_paragraphs_lazy` in `prepare_current_field_models` (`crates/rdocx/src/document.rs:29695`).
- `append_legacy_textbox_fields` no longer keeps an address set (`crates/rdocx/src/field.rs:1385`).

The spec therefore contradicts the source it describes. It is also silent on the bookmark and text-replacement visitors that really are still eager (S1).

HLD 12 lines 120 to 130 describe the stage 2 occurrence and selected-route controls. They do not describe the stage 2b controls:
- the legacy form, text-box and content-control route legs
- `fx298_noop_field_preparation_keeps_slots_and_owners_shared`
- `fx298_noop_save_keeps_body_slots_shared`
- both text-box listing controls
- `fx298_every_related_owner_detaches_alone` with its pinned exceptions

The HLD impact list is a completion contract, so this must be corrected before verification.

### D5, the "fails identically at Base" evidence reran the worker test binaries, not Base
`/private/tmp/s961-f298-impl-1/167-base-oracle-lib-failures/stderr:1`
`/private/tmp/s961-f298-impl-1/168-base-oracle-regression-failures/stderr:1`
`/private/tmp/s961-f298-impl-1/169-base-oracle-integration-failures/stderr:1`

Every Base comparison run did no compiling at all. Runs 167, 168 and 169, and also 009, 074, 076, 114 and 115, contain no `Compiling` line and report `Finished` in 0.05s to 0.09s.

They ran the exact artifacts of the worker runs, all in the shared target dir `/private/tmp/rdocx-s961-f298-claude-target-1`:
- `rdocx-7672d1452ef7f379`
- `regression_test-d572834496c181c8`
- `integration_test-5ab79cc47d0e5381`

Run 166 compiled `rdocx` from the worker path one minute before runs 167 to 169. The only runs that really compiled the Base tree are 016 and 017 (`Compiling rdocx v0.17.0 (/private/tmp/s961-f298-base-src/crates/rdocx)`), and they write that same `rdocx-7672d1452ef7f379` path.

The Base sources at `/private/tmp/s961-f298-base-src` carry an mtime of 03:44, older than the worker build. Cargo's fingerprint therefore treated the worker artifact as fresh.

The `head`, `sha256_before` and `sha256_after` files of runs 167 to 169 are empty, so they have no provenance either.

Consequence: the 17 suite failures in runs 164 to 166 (and the earlier issue430, issue424 and fx287 claims) were compared against themselves. The failure sets match by construction, so this proves nothing about Base. The worker runs are valid: their sha256_after equals STAGE2B_FINAL_SHA256. Only the Base attribution is unproven. Rerun with a separate `CARGO_TARGET_DIR`, or touch the Base tree, and require a `Compiling ... s961-f298-base-src` line plus recorded hashes.

## Smells

### S1, partly closed, no-op detaches remain on canonicalization and text replacement
`crates/rdocx/src/document.rs:26897`
`crates/rdocx/src/document.rs:52816`

**Closed:**
- `visit_body_paragraphs_lazy` (25374) reaches the same paragraphs in the same order as `visit_body_paragraphs_mut`. It reads the controls count after the visitor, and detaches a slot, or the footnotes, comments or glossary owner, only on `get_mut`.
- Field normalization, numbering canonicalization, live numbering restore, emission restore, relationship remap and append numbering remap now write only values that differ.
- `visit_authored_drawings_changing` (26271) uses the exact `remap_relationship` predicate (`embed_id` and `chart_rel_id`, inline before anchor).
- The no-op installer test no longer pre-detaches and asserts the slot stays shared. RED in run 143, GREEN in run 150.
- The pinned "comments detached after footnotes" exception is correctly attributed. `refresh_related_story_caches` rereads the comments part, and run 123 shows the exception is still present after the Field fix.

**Still open:**
- `canonicalize_bookmark_ids` falls back to `visit_body_paragraphs_mut` at line 26897 whenever `remap` is non-empty.
  - `remap` is non-empty whenever any authored bookmark exists, including an identity remap such as an authored TOC bookmark that already holds its lowest id.
  - Every staged save of such a document therefore detaches every body slot.
  - The progress note justifies the text and anchor visitors as explicit user edits, but this is save-time canonicalization, not a user edit.
  - `fx298_noop_save_keeps_body_slots_shared` uses a fixture with no authored bookmark, so it cannot see this.
- `replace_in_body` (52816) and the two regex replacers (52998, 53063) detach every slot even when they find no match.

The approved contract says other slot payloads stay shared, and HLD 03 lines 66 to 67 still say each mutable body route detaches only the slot it changes.

### S2, closed

`fx298_every_related_owner_detaches_alone` covers all eleven owners with pinned, attributed exceptions. `fx298_selected_mutable_routes_detach_only_their_slot` selects interior, controlled, out-of-range and non-paragraph-last slots.

### S3, closed

The listing now walks every occurrence. Without an address set its order equals the setter's interleaved form-then-text-box order. On an unaliased tree it is the same as before, because the old set never matched there.
- RED in runs 141 and 142, GREEN in runs 148 and 149.
- On the public setter: the test only shows that the aliased and independent documents give the same error for ordinal 3 (`assert_eq!(refused(&mut aliased), refused(&mut reference))`), not why. The cloned-paragraph control does reach the public setter through a nested shared text-box slot with a fresh drawing id.
- PUBLIC_MIGRATION.md lines 38 to 42 document the nested sharing.

### S4, closed for execution

Both integration binaries now run: runs 110, 111, 165 and 166. Their Base attribution is D5.

### S5, borrowed mirrors and the lazy walk must track their mutable twins by hand
`crates/rdocx/src/field.rs:2376`
`crates/rdocx/src/document.rs:25374`

Stage 2b adds about 300 lines of legacy count mirrors, the control count mirror, the nth paragraph mirrors and a second paragraph walk (`ParagraphStep`, `BodyNode`, `body_paragraph_mut`). Each must stay in step with a mutable walk in another function.

The failure mode is silent. If a future setter change makes a mirror undercount, `remaining >= count` skips the slot that holds the target, and the setter edits a later form or returns false. Nothing would fail.

The only check is fixture tests on specific shapes. A debug-build assertion would turn drift into a test failure: for example, in debug run the real walk on a throwaway clone of each skipped slot and compare decrements. This adds places to look, which is what the structure rules ask to weigh.

## Nitpicks

- `F-X298-progress.md:6`, Current state still says "Checkpoint reached: stage 2" and that comparison and the successful-reader overlay are "not changed, see the stage 2 section", though stage 2b is complete and the INT section records them as not applicable (N3 retained).
- `/private/tmp/s961-f298-impl-1/102-binding-alias-red-stage1b-readers/stdout:1`, the binding RED stops at the debug-only pieces consistency assertion ("body paragraph projection from pieces") before the control's `FX298_BINDING_ALIAS_SEMANTIC_READY` marker. It shows the stage 1b fault but never reaches the control's own edit assertions. The progress table discloses this.

## Not found

- **Stage 2 readers:**
  - `paragraph_slots` and `table_slots` (`crates/rdocx-oxml/src/document.rs:13450`, `13567`) pair exactly the `paragraphs()` and `tables()` axes that `Document::paragraph` and `Document::table` use.
  - The following select by slot, then compare pointers only inside that slot's subtree:
    - `paragraph_story_location`
    - `paragraph_story_locations` and `body_paragraph_routes`, both through `body_paragraph_occurrences` at 24031
    - `content_index_of_paragraph` (42182)
    - `paragraph_index_of_content` (42166)
    - `content_index_of_table` (42629)
  - Their old results are preserved for unique allocations, including None for paragraphs and tables inside controls.
  - Both cell route maps and the scoped cell fallback key `(slot, *const CT_Tc)` and compare `content == selected.0`.
  - Every remaining production `ptr::eq` in rdocx document.rs before the tests module is within one slot, a byte slice or a debug assertion.
- **Template:**
  - `record_body_preparation` (`crates/rdocx/src/template.rs:480`) scopes the physical map to one slot and keeps the real `BodyItem` index. Footnotes and comments keep one shared map.
  - `document_writer_inputs` (667) coalesces only when the current slot Arcs, the frozen slot Arcs and every pair sequence are pointer-identical, which is what the plan selects. Distinct frozen origins keep the refusal (controls 091, 092, 094).
- **Append alias:**
  - Append still installs shared slots by design. The readers, an edit-isolation control with a held clone, and the binding cached-handle control (GREEN in runs 100, 113 and 161) cover it.
- **INT claim (C):**
  - `compare_with_options` passes both inputs through `comparison_input` (`crates/rdocx/src/comparison.rs:3450`). That function writes the staged main part and reparses it with `CT_Document::from_xml`, and the other story paths parse through `story_document`. No shared slot can reach the comparison maps. Verified.
  - The reader overlay claim rests on `read_document` installing `operation.source_document` output (document.rs around 10651), which is a fresh parse. No shipping path between that install and `TemplateMainWriter::document_source` copies a slot Arc into a second slot. There is no guard control for that path, which the INT section accepts.
- **Controls (D):**
  - Stage 2 REDs (086, 087, 088 to 092, 098, 102) and stage 2b REDs (119 to 128, 140 to 145) each compiled a swapped worker tree. Their recorded hashes differ from the final tree where expected.
  - Their GREENs (093 to 097, 100, 129 to 153, 157 with 19 of 19, 161 with 37 of 37) match the snapshot hashes.
  - Run 122 filtered zero tests and run 146 passed. Neither is claimed as RED.
- **Correctness, panics, contract and ooxml:** no new defect beyond the above. The `expect("read above")` sites follow a borrowed `Some` read. The `unreachable!` arms in `body_paragraph_mut` follow paths built from the same state. No serializer or child order changed.

## Not completed

- Bookmark-bearing no-op saves and text replacement with no match were analysed from source only (S1). No run covers them.
- Base attribution of the 17 suite failures could not be re-established without execution (D5).
- Stage 3 and the final gates are out of scope.
