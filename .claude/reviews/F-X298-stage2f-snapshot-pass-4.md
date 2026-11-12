# F-X298, stage2f-snapshot, pass 4

**Reviewed**: frozen snapshot `/private/tmp/s961-f298-stage2f-snapshot-1`.
- WORKTREE_AT_SNAPSHOT.patch and STAGE2F_WORKTREE.patch are both sha256 2347507b0c7b7f902858e6e70e754feb0a0121a3eaa2d29594254cfc2d6eebdf against Base d6219d76 (35 files, 10502 insertions, 5163 deletions).
- STAGE2E_WORKTREE.patch is c1853141. STAGE2D_WORKTREE.patch is bb016ff6, the pass 3 input.
- F-X298-design.md is 8324f137 (unchanged), F-X298-progress.md 7ad8f876, RUNS.json 14631942, STAGE2F_FINAL_SHA256 9ef523a4. Every SNAPSHOT.sha256 entry matches.
- The stage 2e and 2f trees were rebuilt in the session scratchpad from Base plus each patch, for reading only. The stage 2f tree matches every STAGE2F_FINAL_SHA256 entry.
- The stage 2d to 2e delta is 875 diff lines: rdocx comments.rs, content_control.rs, document.rs and field.rs, rdocx-oxml placeholder.rs, and HLD 03, 10 and 12.
- The stage 2e to 2f delta is 543 diff lines: rdocx comments.rs, comparison.rs and document.rs, and HLD 03 and 12.
- Line numbers are stage 2f tree lines. No cargo was run.

**Reviewer**: claude independent microscope subagent (same reviewer as pass 3)
**Verdict**: 2 defects, 0 smells, 1 nitpick

## Prior findings status

| ID | Pass 3 class | Status now |
|---|---|---|
| D1, comment anchor walk | Defect | Closed for that route. Reopened on a new input under the INT sweep rule, see Defects |
| D4 | closed in pass 3 | Reopened, HLD 03 call-local copy statements, see Defects |
| S6 | Smell | Closed |
| S7 | Smell | Closed |
| N1 | Nitpick | Closed |
| N2 | Nitpick | Closed. Pass 3 had the gate's cost wrong, and the gate had a real exactness gap that stage 2f fixed |
| N3 | Nitpick | Closed |
| N4 | Nitpick | Closed |
| N5 | Nitpick | Closed |
| N6 | Nitpick | Closed |
| N7 | Nitpick | Closed |
| N8 | Nitpick | Closed |
| N9 | Nitpick | Closed |
| D2, D3, D5, S1 to S5 | closed | Still closed |

**D1, comment route.**
- `anchor_comment_in_body` (`crates/rdocx/src/comments.rs:1822`) now searches with `visit_body_paragraphs_lazy`. It reads `accepted_literal_text` on `get()` and calls `get_mut` only for the selected occurrence.
- The occurrence count, the first-anchor short circuit, the post-visitor control count and the error text are unchanged.
- The exact-anchor guard still runs after the walk, in the same order.
- RED: run 226, with its RED_SWAP.diff kept. GREEN: run 253.

On the INT question, the HLD 03 statement (`docs/hld/03-architecture.md:118` to `121`) is accurate:
- `comment_literal_range_text` (`crates/rdocx/src/document.rs:34837`) is byte-identical to Base. It calls `set_story_source_xml`, which installs `DocumentModel::unproved` from a fresh parse of the main part (document.rs:17284).
- `add_comment_on_text` reaches the guard through `add_comment_on_text_staged` (comments.rs:1770 and 1789).
- `move_comment_to_text` reaches it at comments.rs:994 and then calls `prepare_and_reopen_staged`.

The pin is also accurate. At comments.rs:4642 it requires that every slot pointer differs after each public route. A pointer check cannot tell a reparse from a copy, but the Base guard explains the result, and the pin's comment says so.

**S6.** `LazyParagraph::install` (document.rs:25436) installs a new `Arc` only in one case: a direct body paragraph (empty path, `LazySlot::Body`) whose handle is shared. A unique handle, a nested paragraph or a glossary slot keeps the old `get_mut` and `install_paragraph_candidate` path, so a unique slot is not copied either. The control adds a "zero" leg with `copies == 0` and `detached == [0]`. RED: run 220. GREEN: run 253.

**S7.** HLD 10 lines 2287 to 2302 now name all four doc-hidden items and their return types. They say that native body replacement prepares and installs, and that the fallible paragraph entrypoints prepare and then install. The four items are the two prepare functions, `install_paragraph_candidate` and `CT_P::authored_bookmark_remap_changes`. The forwarding wrapper is gone (N3). `/private/tmp/s961-f298-impl-1/PUBLIC_MIGRATION.md:104` records the rename.

**N2.**
- The gate is now `marked` OR `holds_raw_bookmark_record` (document.rs:25548). That helper checks the same prefixes, `<w:bookmarkStart ` and `<w:bookmarkEnd `, that `remapped_bookmark_marker` accepts. It looks in exactly the places `remap_authored_bookmark_ids` and `CT_Sdt::remap_authored_bookmark_ids` rewrite: paragraph `extra_xml` at any position, and inline-control RawXml recursively through nested controls.
- If the gate is false, there are no stored markers, no raw record the remap could rewrite, and serialized XML without "bookmark". The refresh projection is then empty, so the eager walk changes nothing. The gate is exact.
- The progress file correctly shows that the stage 2d gate was not exact: a record past the last run boundary is never written. `fx298_bookmark_gate_reaches_unwritten_raw_records` (document.rs:83115) fails on stage 2e production with the record left at the old id (runs 244 and 248, RED_SWAP.diff kept). It matches the eager walk in run 253.

**N4.** The authored id set is rebuilt into a local copy and written only when it differs. A swap leaves the set unchanged, so it no longer detaches the owner either. That is correct, because the eager result is equal. RED: run 228 (swap diff kept).

**N7.** Runs 203 and 204 now carry MUTANT.diff. Every RED from 220 onward keeps its swap or mutant diff.

**N8.** Base `content_control.rs` already had file-level `#[test]` functions. The fold matches that file's convention.

**N9.** Two additions:
- A form nested in an IF instruction, asserted to mirror 1.
- An inline control whose form listing fails past the owner limit. It runs in both the form and shape-body error walks (`outcomes[13]` and `[17]`).

RED: run 232 (mutants kept). GREEN: run 253.

**Sweep, checked exact.**
- **`layout_projection_may_touch`** (document.rs:20044) covers every input the two projection passes act on. The semantic pass (19942 to 20036) acts on paragraph revisions through `physical_content_paragraph_mut`, CT_Sdt revisions, and run drawings and alternate drawings. `revisions()` and `physical_revisions_mut()` are the same field (rdocx-oxml content_control.rs:1894 and 1901). The physical pass (20117 to 20462) acts on paragraph `extra_xml` at boundaries, revisions, controls, run `extra_xml`, alternate drawings, `Drawing` content and RawXml in controls and body slots. Every anchor consumption and every error (`drawing_capture_key`, `story_element_end`, `physical_content_paragraph_mut`) is reached only through those inputs. Tables, rows and cells are walked only for nested controls and content, as the predicate is. A skipped slot therefore cannot change, consume an anchor or fail. The order of non-skipped slots is unchanged.
- **Even-reference strip** (document.rs:54745). The borrowed test is exactly "this direct paragraph's sectPr holds an Even reference", which is what the retain removes.
- **Header and footer inheritance** (55764 onward). `apply` only reads and pushes `header_refs` and `footer_refs` against the carried `effective_*` state. Applying it to a clone in the same order advances that state identically. `control_sections_ref` and `control_sections` list sections in the same order. `CT_SectPr` derives `PartialEq` over every field, so `changed` cannot miss a push, and installing the clone equals applying in place.
- **`visit_all_drawings_mut`** (26370). Its borrowed pre-walk `visit_all_drawings` (26356) matches the mutable visitor branch for branch, so a slot without a drawing never reaches the visitor.
- **Comparison cleaned copy** (`crates/rdocx/src/comparison.rs:9798`). The retain changes the paragraph exactly when an equal payload exists. `index` still increments once per paragraph.
- **Masked copy** (document.rs:27473). The predicate lists exactly the hyperlink and sectPr reference ids that the closure rewrites.
- **`visit_body_paragraphs_mut` and its five helpers** are `#[cfg(test)]`. Strict clippy over all targets passes in run 252, so no production caller remains.

**Suites.**
- Runs 252 to 262 all carry sha256_before and sha256_after equal to STAGE2F_FINAL_SHA256.
- Named set 28 of 28 (253). rdocx-oxml lib 1312 (254). Binding 37 of 37 (256). Focused runs 258 and 259 pass.
- Run 257 fails only `watermark_renders_behind_body_text_on_every_page`, one of the 17.
- Runs 260, 261 and 262 fail exactly the 2, 7 and 8 tests that the separately built Base runs 170, 171 and 172 fail. Run 260 reused the lib test binary compiled by run 253 on the same final tree.

## Defects

### D1, reopened on a new input: the rdocx-layout projection copy still detaches every slot
`crates/rdocx-layout/src/engine.rs:13977`
`crates/rdocx-layout/src/engine.rs:14205`

When any semantic revision exists, the layout engine clones the `LayoutInput` (13977) and runs `prepare_layout_body_projection`, which calls `Arc::make_mut` on every body slot. The same function runs for header and footer bodies (13995, 14020).

Stage 2f makes the facade's `build_layout_input` copy share unchanged slots with the document, so this clone now deep copies every slot shared with the live document, on every layout of a document with a tracked revision.

The walk is conditional:
- `prepare_layout_paragraph_projection`, `_run_`, `_control_`, `_table_`, `_row_` and `_cell_` (14109 onward) act only on revisions and on drawings or alternate drawings.
- That is the same shape as `prepare_semantic_body_projection` in rdocx, which stage 2f converted with `layout_projection_may_touch`.

Under the INT decision for this pass, call-local clone walks are mutable routes under plan lines 184 to 189 and move to the lazy walker where conditional. Pass 1 S1 named this walk (`crates/rdocx-layout/src/engine.rs:14209` at stage 1b). The stage 2f sweep list in the progress file (`F-X298-progress.md:657`) does not include it. Its twin inside revision content, `crates/rdocx-oxml/src/revision.rs:1770`, also walks every slot of a nested text-box body.

No control covers either walk.

### D4, reopened: HLD 03 says every other call-local copy follows the rule, and that fragment preparation copies nothing
`docs/hld/03-architecture.md:124`
`docs/hld/03-architecture.md:137`

Lines 124 to 137 say "Call-local working copies follow the same rule" and name imported fragment bodies as "the exception". That is false in two ways.

1. **Other walks still detach every slot.** Besides the engine walk in D1 and the revision.rs twin, the comparison inspection copy (`crates/rdocx/src/comparison.rs:9388` to `9391`, "The local inspection copy detaches each slot it projects") still detaches every slot of its clone. The stage 2e text named "the projection loops" as still eager. Stage 2f dropped that phrase, though those loops outside rdocx were not changed.

2. **The fragment justification looks wrong by source reading.** Line 136 to 137 says the fragment walk "runs on a document opened from the fragment bytes, whose slots no other owner holds, so it copies nothing". But:
   - The fragment is opened with `Document::from_bytes` or `from_opened_package` (`crates/rdocx/src/field.rs:5726` to `5738`).
   - Opening stores the second half of `DocumentModel::opening_pair` in `parsed_record.main_document` (`crates/rdocx/src/document.rs:29509` to `29510`). That half shares the root and so every slot.
   - `prepare_staged_package_in` (30217 to 30323) does not drop `parsed`.
   - So in `prepare_fragment_body_effective_defaults` (field.rs:5570 and 5689), the `DerefMut` copies the root while that opening model still holds it, and each `Arc::make_mut(item)` then deep copies a slot that has two owners.

   The decision to leave the walk eager may still stand, because it changes nearly every paragraph slot. But the stated reason is not what the source does, unless an earlier step replaces the fragment model, which I did not find. The progress row at `F-X298-progress.md:717` carries the same claim, and no run measures it.

HLD 03 is in the plan's HLD impact list, so this must be corrected before verification. The same applies to HLD 12 if it is extended to these walks.

## Smells

None.

## Nitpicks

- N10. The new controls test only one direction of the predicates. `fx298_layout_input_shares_unchanged_slots` (`crates/rdocx/src/document.rs:83065`) uses `FX298_SLOTS_BODY`, which holds no revision, raw record or drawing. So it shows only that untouched slots are skipped, not that a touched slot detaches beside shared ones, and its even leg does not reach the inheritance push path. No dedicated control covers the comparison cleaned copy, the masked copy or the drawing pre-walk. They rest on source equivalence and on the focused runs 257 to 259.

## Not found

- **Correctness of the stage 2e and 2f production changes** beyond D1 and D4: result, order and first error are unchanged for every converted walk listed in the sweep detail above.
- **Panics:** the `unreachable!` and indexing sites are in tests or follow the same path built from the same state. No new production `unwrap` or `expect`.
- **ooxml:** no serializer, parser or child-order change. The bookmark rewrite bytes are unchanged.
- **Structure:** no new trait, generic, feature flag, module or file. The two new private predicate functions and `LazyParagraph::install` each have a single owner and reduce the cases to consider. The doc-hidden `install_paragraph_candidate` replaces a forwarding wrapper.
- **Tests:**
  - Every new RED is on a recorded swap or mutant with hashes. The swaps and mutants are runs 220, 226, 228, 232, 244 and 248, and run 248 reverts only the stage 2f production hunks.
  - Diagnostic runs 223, 224, 227 and 229 are not claimed as RED. Run 223 is marked invalid.
- **Prose:** no em-dash or semicolon was found in the stage 2e and 2f HLD text. Runs 233 and 249 report 0 prose violations.

## Not completed

- No cargo was run. The D4 point 2 claim about fragment opening rests on source reading of the open path and `prepare_staged_package_in`. It was not executed.
- I did not check whether the comparison inspection walk is conditional per slot, so D4 cites it for the HLD statement only.
- Stage 3, the F286 memory comparison and the final gates are out of scope.
