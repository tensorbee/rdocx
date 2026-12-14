# F-X394, all aspects, pass 4

**Reviewed**: Uncommitted working tree diff on `sprint/s96.2` against HEAD `5cbaee32f43737faf3c5f02d21c3a5b72c0456d8`. 21 files changed, 16,733 insertions(+), 1,568 deletions(-). Scope focused on the newly added warm direct-body fast paths in `crates/rdocx/src/{document,embedded,lib,table}.rs`, the in-place binding publishers and `BodySplicePlan` hyperlink removal in `crates/rdocx-py/src/{document,paragraph,run,table,formatting}.rs`, HLD updates in `docs/hld/{03-architecture,04-opc-and-packaging,10-bindings-spec,12-testing-strategy,14-development-backlog}.md`, `.claude/plans/F-X394-design.md`, and the deciding qualification receipts in `/private/tmp/s962-f394-final/`. Status in `docs/sprints/CURRENT_SPRINT.md:42` is `in-progress`.

**Verdict**: 6 defects, 3 smells, 2 nitpicks

## Defects

### D1, warm table-row or footnote edit followed by warm Paragraph.replace_xml silently drops the prior edit on save
`crates/rdocx/src/document.rs:14330-14355`, `crates/rdocx/src/document.rs:57752-57805`, `crates/rdocx/src/document.rs:13333-13344`, `crates/rdocx/src/document.rs:13796-13800`, `crates/rdocx/src/document.rs:14177`

`WarmDirectBodyState::with_model` advances `model` to the edited `CT_Document` while keeping `kind = WarmDirectBodyKind::Reopened` and the pre-edit `part` (`word/document.xml`). Both `try_warm_append_table_row` (`:13796-13800`) and `try_warm_create_direct_footnote` (`:14177`) mutate `candidate.document.body.content[slot]` without flushing `word/document.xml` in `candidate.package`, yet carry forward `WarmDirectBodyKind::Reopened`.

If a subsequent `Paragraph.replace_xml` runs on another direct paragraph, `try_warm_replace_direct_paragraph_xml` (`:14213`) sees `warm.matches(&self.document, WarmDirectBodyKind::Reopened) == true` and initializes `pending_warm_paragraph_splices` (`:14337-14348`) with `base_doc = Arc::clone(&self.document.document.value)` (which already includes the appended table row or inserted footnote reference) paired with `base_part = Arc::clone(part)` (the stale `word/document.xml` that lacks that row or footnote reference).

On save, `flush_document_to_package_in` (`:50781-50789`) calls `try_flush_warm_paragraph_splices` (`:57752-57805`). Every check passes: `Arc::ptr_eq(base_part, current_part)` is true, `base_doc.body.content.len() == self.document.body.content.len()` is true (neither table-row append nor footnote insertion changes body slot count), and `Arc::ptr_eq(old_item, live_item)` is true for every non-spliced slot including the table or footnote anchor paragraph. `try_flush_warm_paragraph_splices` then splices only the replaced paragraph into the stale `current_part`, silently erasing the previously appended table row (or erasing the previously inserted `<w:footnoteReference>` from `word/document.xml`, leaving an orphaned `<w:footnote>` in `word/footnotes.xml`).

Trigger: perform two `Table.add_row()` calls (cold then warm) or two `Document.add_footnote()` calls (cold then warm), then call `Paragraph.replace_xml(...)` on another direct paragraph, then save and reopen. The second row or second footnote reference vanishes from `word/document.xml`.

### D2, try_local_publish_direct_table_add_row wrongly invalidates held paragraph, run and nested-table handles in later tables
`crates/rdocx-py/src/document.rs:14153-14184`

When `Table.add_row` adds `col_count` cell stories at `new_cell_story_base`, `try_local_publish_direct_table_add_row` sets `route_breaks = true` for every `WordOwnerLocation::Table`, `Paragraph`, `Run`, or `Hyperlink` whose story is `StoryKind::TableCell` with `owner_index >= new_cell_story_base`, and for every `Cell` whose `table` is in such a shifted `TableCell` story. Line `14182` then pushes all of them into `rebound`, retiring their revision scopes.

In the canonical reference publisher (`prepare_word_revision` -> `indexed_inventory_matches` -> `same_inventory_route` at `crates/rdocx-py/src/document.rs:8510-8535` and `word_route_key` at `:8604-8621`), cell-parented `Paragraph` and nested `Table` owners match by `(parent_cell, item_kind, projection_ordinal)`, `Cell` owners match by `(parent_table, row, cell)`, and `Run` owners match by `(parent_paragraph, run_path)` without comparing `TableCell` story `owner_index`. Thus the reference path keeps held handles to paragraphs, runs, nested tables, and nested cells inside every later direct-body table (`doc.tables[1]`, etc.) valid across `doc.tables[0].add_row()`.

Trigger: hold `p = doc.tables[1].rows[0].cells[0].paragraphs[0]` or `r = p.runs[0]`, call `doc.tables[0].add_row()`, then read `p.text` or `r.text`. The local publisher raises `StaleElementError`, whereas the canonical path keeps the handle live.

### D3, try_local_publish_direct_footnote misplaces the new footnote owner when an existing footnote contains a table or text box
`crates/rdocx-py/src/document.rs:14464-14493`, `crates/rdocx-py/src/document.rs:14613-14644`

`WordPieces::inventory` (`crates/rdocx-py/src/document.rs:6493-6508`) appends every paragraph from `word/footnotes.xml` in document scan order, so if the last existing footnote contains a table or text box, its `StoryKind::TableCell` or `StoryKind::TextBox` paragraphs (with `part_name == "word/footnotes.xml"`) follow that footnote's `StoryKind::Footnote` paragraph in `self.owners`.

`try_local_publish_direct_footnote` (`:14464-14471`) computes `footnote_insert_at` via `rposition` matching only `s.kind() == rdocx::StoryKind::Footnote` rather than `s.part_name() == created.note_story.part_name()`, while line `14668` appends the new footnote paragraph to the end of `part_piece.owners.paragraphs`.

Trigger: a document whose last footnote contains a table or text box, followed by a warm `Document.add_footnote(...)`. `self.owners` receives the new footnote before the prior footnote's cell or text-box paragraphs, diverging from `word_owner_locations()` and failing `assert_word_inventory_rebuilds()` in debug builds.

### D4, try_warm_replace_direct_paragraph_xml omits fragment relationship validation for non-hyperlink relationship attributes
`crates/rdocx/src/document.rs:14268-14286`

Eager `replace_paragraph_xml` routes through `replace_checked_element_content` -> `content_fragment_for_insertion` (`crates/rdocx/src/document.rs:28774`) -> `validate_fragment_relationships` (`:28723-28765`), which calls `xml_relationship_ids_in_order_with_bindings` (`:9667-9712`) to verify that every attribute bound to the OOXML relationships namespace exists in the main part's `.rels`.

`try_warm_replace_direct_paragraph_xml` (`:14268-14279`) validates only `incoming.hyperlinks` against `story_hyperlink_relationships`. Because `paragraph_bytes_locally_closed_for_warm_edit` (`:13358-13389`) blocks `r:embed` and `r:link` but not `r:id` or other `r:*` attributes, and `admit_edited_paragraph` (`:25680-25754`) does not reject attributes on modeled elements, an incoming fragment such as `<w:p xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" r:id="rIdMissing"><w:r><w:t>x</w:t></w:r></w:p>` (or `r:id="rIdMissing"` on `<w:r>`) is accepted by the warm path and spliced into `word/document.xml` on non-plain slots, whereas eager `replace_paragraph_xml` rejects it with a missing-relationship error.

### D5, try_warm_direct_run_text wipes DocumentModel namespace_roots through DerefMut
`crates/rdocx/src/document.rs:13633`

`try_warm_direct_run_text` replaces the edited paragraph via `candidate.document.body.content[slot] = Arc::new(new_item)`, which invokes `DocumentModel::deref_mut` (`crates/rdocx/src/document.rs:12901-12917`) and clears `namespace_part`, `namespace_layout`, and `namespace_roots` to `None` across the entire document.

By contrast, `paragraph_mut` (`:62428-62430`) and the other three warm editors (`try_warm_append_table_row` at `:13792`, `try_warm_create_direct_footnote` at `:14171`, `try_warm_replace_direct_paragraph_xml` at `:14351`) preserve sibling namespace roots via `replace_body_slot_preserving_other_roots` (`:12882-12891`).

Trigger: two consecutive `Run.text` edits on a saved document with `namespace_roots` (such as Taylor Review's 476 namespace groups). Edit 1 preserves all sibling roots, while warm edit 2 wipes `namespace_roots` to `None`, causing subsequent `story_paragraph_snapshot_from_source` (`:54593`) on sibling paragraphs to miss their original opening roots and disabling grouped namespace publication on save (`:50807`).

### D6, 225 obsolete ad hoc F-X394 scratch and diagnostic paths left under /private/tmp
`/private/tmp/s962-f394-*`

Outside the three active/reference F-X394 paths (`/private/tmp/s962-f394-final`, `/private/tmp/s962-f394-opened-ordinary.QRIOgOcS`, `/private/tmp/s962-f394-reconcile.dSxNphE7`), 225 ad hoc F-X394 scratch directories, prototype runs, release test builds, and `.log`/`.jsonl`/`-path` files remain on disk under `/private/tmp/s962-f394-*` (for example `/private/tmp/s962-f394-a12-5axzxzot`, `/private/tmp/s962-f394-combined.XW2xFGeD`, `/private/tmp/s962-f394-b4-latest-build.jsonl`, `/private/tmp/s962-f394-b4-review-fix.85tqEg4e`, `/private/tmp/s962-f394-warm-table-release.6leO2yaq`, `/private/tmp/s962-f394-table-native-bridge.P5JdGPt3`, `/private/tmp/s962-f394-run-binding-prototype.7TbLETqk`). Per `.claude/commands/microscope.md:91-104`, leftover ad hoc artifacts not required as active sprint state or approved evidence must be removed before the next pass while preserving `/private/tmp/s962-f394-final`, the two reference seed directories, and active F-X286/F-X321 handoff evidence.

## Smells

### S1, warm Paragraph.replace_xml retains redundant inherited xmlns declarations on non-plain slots
`crates/rdocx/src/document.rs:14297-14329`, `crates/rdocx/src/document.rs:57800-57804`

When `self.document.plain_direct_paragraph(slot)` is false (for example, any document with comments or any paragraph with `w:rsidR` or `w14:paraId`), `try_warm_replace_direct_paragraph_xml` sets `splice_bytes = closed_replacement` from `close_content_fragment_namespaces(xml.as_bytes(), &warm.body_scope)` without calling `strip_inherited_fragment_declarations` against `warm.body_scope`. When `xml` is the namespace-closed output of `p.xml` (`<w:p xmlns:w="...">...</w:p>`), `try_flush_warm_paragraph_splices` splices redundant inherited `xmlns:w` declarations onto `<w:p>` inside `<w:body>`, diverging byte-for-byte from the eager path (which strips redundant inherited declarations during staged reopen) and causing later scans to see redundant nested declarations on `<w:p>`.

### S2, warm parity unit test covers only isolated single-operation sequences on plain synthetic paragraphs
`crates/rdocx/src/document.rs:144170-144313`

`fx394_warm_direct_body_paths_match_eager_output_and_guard_negatives` exercises each warm path only in isolation on a minimal plain-paragraph seed without comments, `namespace_roots`, a second table, or a table-bearing footnote, and test `2b` (`:144224-144257`) does not compare saved bytes against eager `replace_paragraph_xml`. Because the test suite lacks mixed-sequence warm tests (such as warm `Table.add_row` or `add_footnote` followed by warm `Paragraph.replace_xml` and save), dangling-relationship controls, non-plain `replace_xml` byte-parity checks, later-table held-handle checks, and table-in-footnote checks, none of D1 through D5 or S1 were rejected by the test gate.

### S3, needle-based image guard for warm paragraph removal is narrower than eager attribute scanning
`crates/rdocx/src/document.rs:13358-13389`, `crates/rdocx/src/document.rs:13895-13928`

`paragraph_bytes_locally_closed_for_warm_edit` excludes image-bearing paragraphs via literal substring needles (`:blip`, `:imagedata`, `:drawing`, `:pict`, `r:embed`, `r:link`), whereas eager `try_remove_content_in` (`:64701-64751`) checks every decoded XML attribute value against `internal_main_image_ids()`. An opaque attribute referencing an internal image relationship without those needles (such as a non-`r` relationship prefix on an unmodeled element or `r:id` on `<w:object>`/`<w:control>`) would bypass `release_unreferenced_images` on warm removal and leave the unreferenced image part and relationship behind.

## Nitpicks

- `crates/rdocx-py/src/document.rs:13730`, `:13835`, `:14031`, `:14415`: direct slice indexing `&self.inner.body_children()[slot]` relies on caller invariants rather than `.get(slot)`, whereas neighboring lines use `.get(slot)` on `pieces.blocks` and `candidate.body_children()`.
- `crates/rdocx/src/document.rs:14158`: `Vec::with_capacity(existing_footnotes_xml.len() + placed_fragment.len())` uses unchecked `+` instead of `checked_add` as used in `try_warm_direct_run_text` (`:13607`) and `try_warm_append_table_row` (`:13782`).

## Not found

- **Panics**: No reachable panic, unwrap on untrusted input, or out-of-bounds slice panic found in the warm direct-body or in-place binding publisher code paths. Arithmetic uses `checked_add`/`checked_sub`/`saturating_sub`/`saturating_add` at length and splice boundaries, `BodySplicePlan::removed_hyperlinks` removes in reverse order strictly after `removed_owners`, and `try_flush_warm_paragraph_splices` validates span count and splices in descending slot order.
- **Structure**: Zero new traits, zero new `Box<dyn>`/`Arc<dyn>`, zero new feature flags, and zero new crates, modules, or files in the diff. New cross-crate bridge symbols (`WarmFootnoteCreated`, `SaveComparisonDocument` warm methods, `direct_body_table_row_cell_fingerprints`) are `#[doc(hidden)]` and consumed directly by `crates/rdocx-py`.
- **Contract and qualification receipts**: All numbers in `.claude/plans/F-X394-design.md:5966-5998` match `/private/tmp/s962-f394-final/{auth.json,timing.log,preservation.log,pytest.log}` exactly (wheel SHA-256 `1267a2318de33a017f60149f19875fd34c05ae5bd484365a58647e2e73418469`, extension SHA-256 `159b6576b601240dfa6e8047268236732804af8bf98fa73982d515e41e04d56a`, 14 members, 20/20 public latency pass, 8/8 synthetic 100/400 scaling pass, 44/44 preservation pass byte-identical to predecessor, 973 passed / 68 skipped in `test_core.py`). `python3 scripts/prose_check.py` reported 0 violations across `.claude/plans/F-X394-design.md` and all five modified `docs/hld/` files. Worktree has zero untracked files, `.claude/scratch/` has only the active `F-X394-progress.md` checkpoint, and no new test or helper in the diff writes uncleaned temp files.
