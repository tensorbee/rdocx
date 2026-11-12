# F-X298, stage1b-snapshot, pass 1

**Reviewed**: frozen snapshot `/private/tmp/s961-f298-stage1b-snapshot-1`, WORKTREE_AT_SNAPSHOT.patch sha256 8f6dd74a6021e0b92837570542550520d21d4d60a827d4e94d7b09eae4bc1e3e against Base d6219d76 (34 files, 6686 insertions, 4796 deletions), FEATURE.patch 03f77225, F-X298-design.md 8fe5e75e, PUBLIC_MIGRATION.md b49303e6, VFIX_LOG.txt de78606f, RUNS.json c0a2e680, OUTCOMES.json 060e8f42. Run 084 sha256_after matches FINAL_SHA256 for every file. Line numbers below are post-patch lines in the snapshot tree unless marked Base.
**Reviewer**: claude independent microscope subagent
**Verdict**: 3 defects, 4 smells, 3 nitpicks

## Defects

### D1, selected mutable body routes detach every slot they walk past, not only the selected slot
`crates/rdocx/src/document.rs:23092`
`crates/rdocx/src/document.rs:23331`
`crates/rdocx/src/document.rs:47293`
`crates/rdocx/src/document.rs:43029`
`crates/rdocx/src/field.rs:1444`
`crates/rdocx/src/field.rs:2177`
`crates/rdocx/src/content_control.rs:309`

The approved contract says every current mutable route uses make_mut only on the selected actual body slot and that other slot payloads stay shared. The migration contract it inherits says "Actual later mutation alone detaches the selected slot". These routes call `Arc::make_mut` on each child before they know whether the child is the target. `nth_paragraph_in_body` (23092) and `nth_table_in_body` (23331) detach every preceding paragraph, table and control slot, and detach the whole body when the index is out of range. Their callers are public `Document::paragraph_mut`, `Document::table_mut`, every staged table edit through `candidate.table_mut`, and the qualified local cell edit, which runs `nth_table_in_body(&mut self.document.body.content, ..)` on the live document (Base d6219d76 `crates/rdocx/src/document.rs:38405`). `section_mut` (47293) detaches every paragraph slot before the target section, including those without sectPr. `last_paragraph_mut` (43029) detaches a final table or control slot and then returns None. `set_nth_legacy_textbox_in_body` (field.rs:1444) and `set_nth_legacy_form_in_body` (field.rs:2177) detach every slot until the changed one. `replace_document_controls` (content_control.rs:309) detaches every slot to replace selected controls.

Trigger: open any document (opening_pair now shares the root and every slot with the retained opened model), or take `clone_for_staging`, then call `paragraph_mut(n)` or `table_mut(n)`. Expected: one slot copied. Actual: every slot before the target is deep copied. Output bytes are unchanged, so no test catches it, but the per-block COW the story exists to deliver is lost on the most common mutable entry points, and HLD 03 line 66 to 67 ("Each mutable body route detaches only the slot it changes") is false for this source. A stage 2 or stage 3 pointer captured from a preceding slot before one of these walks would also no longer match afterwards, which is the exact failure class that run 005 recorded for the root-only cut. The fix is a borrowed count pass, then make_mut on the one selected slot.

### D2, whole-slot replacement detaches the old payload and then overwrites it
`crates/rdocx/src/document.rs:41534`
`crates/rdocx/src/document.rs:42216`

The approved contract says "Owned whole-slot replacement installs a new Arc rather than first detaching the old payload to overwrite it", and names F297's owned-return cell fallback as a consumer. HLD 03 line 67 repeats it ("Whole-slot replacement installs a new handle"). `commit_direct_body_table` runs `Arc::make_mut(&mut self.document.body.content[body_slot])` and then `**existing = table` (41534 to 41538). The element XML paragraph replacement does the same at 42216 to 42218 with `**paragraph = incoming`. When the slot is shared with a held clone or the opened model, make_mut deep copies the old table or paragraph only to discard it on the next line. The kind check can stay as a borrowed match, followed by installing `Arc::new(BodyContent::Table(Box::new(table)))` or the paragraph equivalent.

### D3, PUBLIC_MIGRATION.md and the HLD 10 summary omit public types that embed CT_Body and the changed Clone meaning
`PUBLIC_MIGRATION.md:18`
`docs/hld/10-bindings-spec.md:4676`

Q-S961-07 requires an exact Rust migration contract. PUBLIC_MIGRATION.md lines 18 to 20 list only `LayoutInput.document`, `HtmlInput.document` and `BuildingBlock.body` as embedding types. Base d6219d76 also exposes these public fields of type `CT_Body`, which change with this patch: `rdocx_oxml::drawing::CT_Shape.text_body` (Base `crates/rdocx-oxml/src/drawing.rs:495`), `rdocx_oxml::glossary::CT_DocPart.body` and so `CT_GlossaryDocument.doc_parts` (Base `crates/rdocx-oxml/src/glossary.rs:127`), `rdocx_layout::LayoutInput.story_bodies` (Base `crates/rdocx-layout/src/input.rs:263`) and `CT_Document.body` itself (Base `crates/rdocx-oxml/src/document.rs:14031`). The note also never states that `Clone` of `CT_Body`, `CT_Document`, `LayoutInput`, `HtmlInput` and `BuildingBlock` now aliases body slots instead of copying them, which is the observable change a downstream pointer or memory consumer meets first. HLD 10 lines 4676 to 4690 carry the same gap. Release notes built from either source would under-document the break.

## Smells

### S1, whole-body mutable visitors detach every slot even when the visitor changes nothing
`crates/rdocx/src/document.rs:24957`
`crates/rdocx/src/document.rs:25816`
`crates/rdocx/src/document.rs:20044`
`crates/rdocx/src/document.rs:20384`
`crates/rdocx-oxml/src/revision.rs:1774`
`crates/rdocx-layout/src/engine.rs:14209`
`crates/rdocx/src/document.rs:54046`
`crates/rdocx/src/document.rs:55054`

`visit_body_paragraphs_mut`, `visit_all_drawings_mut`, both semantic body projections, the physical story projection, the layout body projection and the layout-input and header/footer section loops call make_mut on every slot unconditionally. Several of these run on save, numbering restore and field preparation paths, so a no-op pass over a shared candidate copies the whole body. The adapted `scoped_template_revision_installer_noop_keeps_model_and_exact_slot_guard` admits this in its comment and pre-detaches the slot (`crates/rdocx/src/document.rs:100126`) so that the no-op is not observed copying it. The old cost was the same deep copy at clone time, so this is not a regression in bytes or work, but it contradicts HLD 03 line 66 to 67 and HLD 12 line 113 and will surface in the F286 memory comparison.

### S2, the sharing controls do not exercise the claims HLD 12 makes for them
`crates/rdocx/src/document.rs:81837`
`crates/rdocx/src/document.rs:81871`
`docs/hld/12-testing-strategy.md:112`

HLD 12 says one mutation must detach only its owner or slot. `fx298_clone_for_staging_shares_root_and_related_payloads` checks single-owner detach for only document, web_settings and font_table (owner list `[0, 7, 9]`), not numbering, footnotes, comments, comments_extended, glossary, settings, theme or identifiers. `fx298_detached_root_keeps_unchanged_body_slots_shared` exercises only `add_paragraph`, which appends a fresh slot, so no control selects an interior slot. A `paragraph_mut(k)` or `table_mut(k)` variant asserting that slots other than k keep their addresses would have failed on D1. The isolation control `fx298_word_cow_keeps_real_private_and_source_identity` does cover all eleven owners for correctness.

### S3, nested text-box and glossary bodies became per-item shared outside the approved contract
`crates/rdocx-oxml/src/document.rs:13404`
`PUBLIC_MIGRATION.md:56`

The approved contract says deep nested rows, cells and paragraphs retain their current boxed or owned vectors. `CT_Body` is reused as `CT_Shape.text_body` and `CT_DocPart.body`, so those nested vectors are now `Vec<Arc<BodyContent>>` too. Any clone of a `CT_P`, `CT_Tbl`, `CT_Sdt` or `BodyContent` that contains a text box now shares the nested slot allocations, so two physical text boxes report the same nested `CT_P` addresses. The PUBLIC_MIGRATION.md advice at lines 56 to 59 that `BodyContent::clone(&slot)` gives an independent value is therefore only true at the top level. Address-keyed readers over text-box paragraphs, for example the `seen` set in `append_legacy_textbox_fields` (Base d6219d76 `crates/rdocx/src/field.rs:1379` and `:1434`), would skip the second occurrence once such a copy exists in one story. Neither the occurrence contract nor stage 2 names text-box bodies, so the plan needs closure here.

### S4, the migrated integration test binaries were compiled but never run
`crates/rdocx/tests/regression_test.rs:1`

regression_test.rs carries 5514 changed lines and integration_test.rs 6, including compile-driven make_mut insertions (VFIX_LOG.txt entries for regression_test.rs 47407 and 47746). RUNS.json shows only `cargo check -p rdocx --test regression_test --test integration_test` (runs 051 to 055). No run executes either binary, and no run executes rdocx-oxml or rdocx-layout integration tests. The progress note's stage 1b evidence list does not disclose the gap.

## Nitpicks

- `crates/rdocx/src/document.rs:81854`, comment "The root and its body copy until the vector stage shares them" is stale. The assertions that follow now require the root and body to be shared.
- `PUBLIC_MIGRATION.md:59`, `Arc::new((*slot).clone())` applied to a borrowed `&Arc<BodyContent>` slot clones the handle and builds `Arc<Arc<BodyContent>>`. `(**slot).clone()` is meant.
- `F-X298-progress.md:6`, the Current state paragraph still reports the stage 1a checkpoint with the public vector and the DocumentModel root unchanged, which contradicts the stage 1b section below it.

## Not found

- correctness of the DocumentModel gateway. `deref_mut` clears `opening_clone` before `Arc::make_mut` (`crates/rdocx/src/document.rs:8118` to `8119`). `same_opening_clone` still tests the separate token. `unproved` and `opening_pair` wrap once. `into_inner` uses `Arc::unwrap_or_clone`. No `Arc::get_mut` or other bypass was added anywhere in the patch.
- equality, Debug and discard. `DocumentModel::eq` compares payloads explicitly (8126). `BodyContent`, `CT_Body` and `CT_Document` implement no `Eq` at Base, so `Vec<Arc<BodyContent>>` equality cannot take the std pointer shortcut. `Arc` Debug is transparent, so Debug text is unchanged. `discard_checked_paragraph` consumes only unique payloads through `Arc::into_inner` (`crates/rdocx-oxml/src/text.rs:1959`), matching its existing shared-Arc policy.
- CT_Body public methods. `get`, `get_mut`, `remove`, add and insert helpers keep their signatures. `paragraphs_mut` and `tables_mut` filter by variant before make_mut and stay lazy, so only yielded slots detach (`crates/rdocx-oxml/src/document.rs:13519` to `13553`). `remove` unwraps or copies.
- the immutable cell helpers. `nth_cell_in_control_ref`, `nth_cell_in_table_ref`, `nth_cell_in_row_ref` and `take_cell_ref` (`crates/rdocx/src/document.rs:24192` to `24320`) mirror Base `nth_cell_in_control` through `take_cell` (Base `:24044` to `:24175`) branch for branch, including `enter_native_work(6)`, `native_work_extent(3, 1)`, `FX237_LEGACY_CELL_STEPS` and the `leave_native_work` success flag. All four read-shaped sites keep the outer `&mut candidate.document.body` gateway before the borrowed lookup.
- measurement role. `Engine::measure_content` compares the slot reference with `std::ptr::eq(owner, content)` on `&Arc<BodyContent>` (`crates/rdocx-layout/src/engine.rs:4358`), so an `Arc::clone`, an equal new value and another input's slot all measure detached. The facade forwards the input slot or the parsed handle unchanged.
- related owners. The ten private fields have the selected types. Lazy creation counts match Base (21 `get_or_insert_with` sites removed, 21 added). Owned working copies still clone. Local identifier transactions detach their local Arc. `remap_merged_numbering` keeps a COW snapshot through `existing_numbering`.
- test adaptations. f295 now pins zero typed copies at clone and exactly `[1, 1, 0, 0, 0, 0, 0, 0]` at the first mutable access with every slot `ptr_eq`, which still rejects a deep copy at either point. issue290 adds alias, equal-new, foreign-slot, own-clone-slot and facade cases and still rejects the equal-value owner it was written for. The rdocx-oxml template membership test separates the alias from an equal new copy and still requires the copy to be absent. The fx296_l reference and imported gateway test keep the outer mutable gateway and the opening-token retirement assertion. The no-op installer test still rejects a replaced payload, and its Debug snapshot is at least as strict as PartialEq for `CT_Revision`. Its pre-detach is recorded under S1.
- run evidence. Run 017 (Base plus the final control text) is a genuine RED for both sharing controls after their semantic markers, with A1 and A2 passing. Run 003 is an earlier text with the same two REDs. Run 084 exits 0 with 251 passed on the exact snapshot hashes, and every one of the 19 run-005 failures is `ok` there.
- ooxml. No serializer, parser child order or namespace handling changed. The parser wraps each parsed child once.
- panics. No new `unwrap`, `expect` or indexing on untrusted input in production code. Existing panics keep their old guards.
- structure. No new trait, generic, module, file or feature flag in production. The four `_ref` helpers are the approved immutable counterparts.

## Depends on stage 2

- Same-body duplicate allocation is reachable at stage 1b through public API. `append_document_content` still runs `.extend(other.document.body.content.iter().cloned())` and the insert path still runs `content.clone()` (Base d6219d76 `crates/rdocx/src/document.rs:49796` and `:49777`, unchanged lines now near snapshot `:50148` and `:50129`). Those calls used to deep copy and now clone the Arc. When `other` has no numbering part, `remap_merged_numbering` returns before its visitor (Base `:49944`), so nothing detaches the appended slots. `doc.append(&other)` twice, or appending a clone of the document itself, leaves one allocation in two slots of one body. Current address-keyed readers then pick the first slot: `paragraph_story_locations` keeps the first `(slot, ordinal)` per CT_P address (`crates/rdocx/src/document.rs:41953`), and `paragraph_index_of_content` (41637), `content_index_of_table` (42133), `body_paragraph_routes` (23899) and the `*const CT_Tc` map in `cell_paragraph_routes` behave the same way. A binding handle cached from that inventory would address the wrong paragraph. This checkpoint must not be integrated or released without stage 2 or an interim guard.
- Template and comparison maps now see one allocation for both roles. `TemplateWordLineage::clone_for_staging` takes `main_body` from the original (`crates/rdocx/src/template.rs:552` and `:607`) while the candidate shares every unchanged slot with it, so current and frozen addresses coincide where Base had distinct deep copies. The approved `(input_role, root_slot, address)` keys are stage 2. Full lib run 068 passed, so no current test exposes a conflation, but correctness now rests on stage 2.
- S3's nested text-box aliasing needs an occurrence rule that stage 2 does not yet name.

## Not completed

- The snapshot plan contains one INT clarification section on root Arc sequencing (`.claude/plans/F-X298-design.md:405`). A second INT clarification named in the brief was not present in the snapshot and was not reviewed.
- No cargo or product code was run in this review, per the brief. Run evidence was read from `/private/tmp/s961-f298-impl-1`.
- Python runtime, typing, workspace, hash harness, F286 memory, stage 2 occurrence readers and stage 3 inventory gates are outside this checkpoint and were not assessed.
