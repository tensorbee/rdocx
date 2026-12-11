# F-X298, stage2d-snapshot, pass 3

**Reviewed**: frozen snapshot `/private/tmp/s961-f298-stage2d-snapshot-1`. WORKTREE_AT_SNAPSHOT.patch and STAGE2D_WORKTREE.patch are both sha256 bb016ff6b3cc540bf31bbb93048f251bdc64abccc563c4860d68f887c9f8a0f1 against Base d6219d76 (35 files, 9929 insertions, 5124 deletions). STAGE2C_WORKTREE.patch is 90995b4c (34 files, 9073 insertions, 5062 deletions). Other snapshot files: F-X298-design.md 8324f137 (unchanged since pass 2), F-X298-progress.md d3621588, PUBLIC_MIGRATION.md fd8c4495, RUNS.json 73351407, STAGE2D_FINAL_SHA256 f6d811e7. Every SNAPSHOT.sha256 entry matches. Base, stage 2b (from `/private/tmp/s961-f298-impl-1/STAGE2B_WORKTREE.patch`, 02754751), stage 2c and stage 2d trees were rebuilt in the session scratchpad for reading only. The stage 2d tree matches every STAGE2D_FINAL_SHA256 entry. The stage 2b to 2c delta is 112 diff lines (rdocx document.rs, HLD 03, HLD 12). The stage 2c to 2d delta is 1163 diff lines across rdocx content_control.rs, document.rs and field.rs, rdocx-oxml content_control.rs, placeholder.rs and text.rs, and HLD 03 and 12. Line numbers below are stage 2d tree lines unless marked otherwise. No cargo or product code was run.
**Reviewer**: claude independent microscope subagent (new reviewer for pass 3)
**Verdict**: 1 defect, 2 smells, 9 nitpicks

## Prior findings status

| ID | Pass 2 class | Status now |
|---|---|---|
| D1 | closed | Reopened on a new input, see Defects |
| D2 | closed | Closed. A related paragraph-level instance is recorded as S6 |
| D3 | closed | Closed |
| D4 | Defect | Closed for every pass 2 item. One new HLD 03 self-contradiction is recorded under D1 |
| D5 | Defect | Closed. Provenance note in nitpick N1 |
| S1 | Smell, partly closed | Closed. The residual is a real value change and is documented with the right cause |
| S2 | closed | Closed |
| S3 | closed | Closed. The refusal reason nitpick is closed (`fx298_alias_text_box_forms_list_and_set_by_occurrence` asserts "duplicate drawing id 7", run 175) |
| S4 | closed | Closed |
| S5 | Smell | Closed. Coverage limits in nitpick N9 |
| Pass 2 N1 (progress Current state) | Nitpick | Closed. `F-X298-progress.md:3` names stages 1a to 2d |
| Pass 2 N2 (run 102) | Nitpick | Closed, disclosed at `F-X298-progress.md:206` |

**D5 detail.** Runs 170, 171 and 172 used `CARGO_TARGET_DIR` `/private/tmp/rdocx-s961-f298-base-target-1`.
- Run 170 has `Compiling` lines for oxml-core through `rdocx v0.17.0 (/private/tmp/s961-f298-base-src/crates/rdocx)`. Runs 171 and 172 each compile `rdocx` from the Base source.
- Their recorded artifact hashes (66576d73, 429e66db, 1c530510) match the files now in the Base target. The worker binaries of the same names in `/private/tmp/rdocx-s961-f298-claude-target-1` hash b6738ffa, b539ed06 and 1d2de698.
- Every run 213 to 219 has sha256_before and sha256_after equal to STAGE2D_FINAL_SHA256. Run 217 compiled nothing, but its lib test binary was built at 09:08:31 by run 213 on the same final tree.
- The failure sets are identical: 2 lib (170 vs 217), 7 regression_test (171 vs 218), 8 integration_test (172 vs 219), 17 in total. The panic messages and left/right values also match. Only source line numbers differ.
- Runs 167, 168 and 169 are marked invalid in RUNS.json.

**D4 detail.** HLD 03 no longer calls the Field and listing work open (`docs/hld/03-architecture.md:86` to `105`). HLD 12 now describes the stage 2b, 2c and 2d controls (`docs/hld/12-testing-strategy.md:130` to `157`).

**S1 detail.**
- Text replacement:
  - `replace_in_body` (`crates/rdocx/src/document.rs:52846`) and both regex walkers (53030, 53097) prepare on `paragraph.get()` and call `get_mut` only through `install_prepared_replacement` (25452) when a candidate exists.
  - The placeholder split keeps the Base order. Empty needle comes first, then `admit_replacement_paragraph`, then `try_direct_literal`, then `prepare_admitted_paragraph_replacement` (`crates/rdocx-oxml/src/placeholder.rs:261` to `276`). The regex path is admission then prepare (5020 to 5036).
  - The `literal_work_enter(15)` clone counter sits in the same place. `try_direct_literal` now takes `&CT_P`, so the compiler rules out any mutation before install.
  - The candidate is returned only when the count is positive and is discarded otherwise. That is the old `Ok(count) if count > 0` arm.
  - `try_replace_in_paragraph` and `try_replace_regex_in_paragraph` keep their signatures and now prepare then install.
- Bookmark canonicalization: `CT_P::authored_bookmark_remap_changes` (`crates/rdocx-oxml/src/text.rs:21003`) is exact against `remap_authored_bookmark_ids` (20984).
  - The raw rewrite test runs the same `remapped_bookmark_marker` function and compares bytes, so an identity remap with a differently spelled id still counts as a change.
  - `CT_Sdt::authored_bookmark_remap_changes` (`crates/rdocx-oxml/src/content_control.rs:2418`) visits exactly the RawXml and nested ContentControl children that its mutable twin rewrites.
  - When no bytes change, the refresh reparses an unchanged paragraph. So `bookmark_projection` on the borrowed value equals what the refresh would install.
  - The comparison uses `BookmarkMarker` equality plus `word_prefixes`. Equality (text.rs:9563) covers every field except `word_prefixes`, so all fields are compared.
  - A `None` projection leaves the paragraph unchanged on both sides.
  - I found no input that the predicate skips but the eager walk changes.
- The stated cause of the residual is correct. A document parse stores the document scope in `word_prefixes`, and the refresh records the isolated paragraph scope. `current_raw_bookmark` (text.rs:29093) reads `marker.word_prefixes`.

**S5 detail.**
- `fx298_twin` (`crates/rdocx/src/field.rs` tests) matches the slot dispatch of `set_nth_legacy_form_in_body` (2169), `set_nth_legacy_textbox_in_body` (1422) and `set_nth_legacy_form_in_shape_body` (2016) arm for arm. It calls the real nested setters on a scratch clone.
- The cross-check pins three things:
  - mirror count equals twin decrements at a counter of 2^40
  - ordinal count minus 1 is reached inside the slot
  - a `None` mirror fails the test
- `fx298_replace_slot` in the new rdocx `content_control.rs` tests module matches the dispatch of `replace_document_controls` (302). Running it with empty replacements is the right twin, because a skipped slot holds no selected index. The total is also checked against `content_controls()`.
- The mutant runs are real REDs:
  - Run 203 hashes differ from guard run 202 in content_control.rs, document.rs and field.rs. It fails three controls with mirror-versus-twin values (2 vs 1, 0 vs 2) and the admission error-order control.
  - Run 204 differs from 202 in content_control.rs and field.rs. It fails the authored-shape text-box cross-check (1 vs 0), the legacy error order (`Ok(true)` vs the malformed owner error) and the control error order (`Ok(())` vs the traversal error).
- Run 205 (stage 2c production with the stage 2d tests) is a genuine RED for both S1 controls:
  - identity remap detached `[1]`
  - all six slots and six copies on each of the four no-match routes

## Defects

### D1, reopened on a new input: the comment anchor finder detaches every body slot to anchor one paragraph
`crates/rdocx/src/comments.rs:1810`
`docs/hld/03-architecture.md:66`
`docs/hld/03-architecture.md:104`

`anchor_existing_comment_on_text` walks the body with `visit_body_paragraphs_mut`, which runs `Arc::make_mut` on every slot before the visitor runs. The visitor changes only the paragraph holding the selected occurrence and returns early for all the others. The walk still detaches every slot, including those after the anchored one.

Two public routes reach it:
- `move_comment_to_text` runs it on its staging candidate (comments.rs:994).
- The add-comment-on-text path runs it at comments.rs:1789.

Trigger: open any document, or take `clone_for_staging`, then add a comment on text or move one. Expected: only the anchored slot detaches. Actual: every body slot is deep copied. Output bytes are unchanged.

This is the invariant that pass 1 D1 recorded as a Defect. The approved plan says "Every current mutable route uses make_mut only on the selected actual body slot ... Other slot payloads stay shared" (`F-X298-design.md:183` to `188`).

HLD 03 now contradicts itself:
- Line 66 to 67 still says "Each mutable body route detaches only the slot it changes".
- Line 104 to 105, added in stages 2c and 2d, names "the comment anchor finder" as still detaching every slot it walks.

The disclosure does not discharge the plan clause. The existing lazy walker fits this route directly. It could read `accepted_literal_text` borrowed and call `get_mut` only on the anchored paragraph. No control covers this route.

## Smells

### S6, text replacement detaches a direct paragraph slot only to overwrite the whole paragraph
`crates/rdocx/src/document.rs:25462`
`crates/rdocx-oxml/src/placeholder.rs:363`
`crates/rdocx/src/document.rs:82827`

When a prepared candidate exists, `install_prepared_replacement` calls `paragraph.get_mut()` and then `install_prepared_paragraph`. That is `mem::replace` plus `discard_checked_paragraph` of the previous value.

For a direct body paragraph slot (empty path), `get_mut` runs `Arc::make_mut` on the shared slot. That deep copies the old `CT_P`, and the next line replaces and discards it. Each match in a direct paragraph therefore copies the paragraph twice, once as the prepared candidate and once for the detach. Installing `Arc::new(BodyContent::Paragraph(Box::new(candidate)))` into the slot would need only one copy.

This is the pattern pass 1 D2 rejected for whole-slot table and element XML replacement. The plan says "Owned whole-slot replacement installs a new Arc rather than first detaching the old payload to overwrite it" (`F-X298-design.md:185` to `186`).

It is a Smell rather than a Defect for two reasons:
- The same route also serves nested paragraphs, where the slot must detach.
- Stage 2d strictly reduces copies relative to stage 2c.

The matching leg of `fx298_noop_text_replacement_keeps_body_slots_shared` matches only "three", which is inside the content-control slot 3 of `FX298_SLOTS_BODY`. So the leg neither shows nor rejects the extra copy for a direct paragraph. Its pinned `copies == 1` would need to change if the extra copy is removed.

### S7, HLD 10 still names the old Native checked body replacement entrypoints and omits the four new doc-hidden items
`docs/hld/10-bindings-spec.md:2287`
`crates/rdocx-oxml/src/placeholder.rs:261`
`crates/rdocx-oxml/src/placeholder.rs:280`
`crates/rdocx-oxml/src/placeholder.rs:5020`
`crates/rdocx-oxml/src/text.rs:21003`

HLD 10 line 2287 to 2291 says "Native checked replacement uses the doc-hidden fallible paragraph and header/footer entrypoints `try_replace_in_paragraph`, `try_replace_regex_in_paragraph` ... Each ... returns `Result<usize>`". After stage 2d, no production rdocx code calls either function. The only remaining callers are two test closures at `crates/rdocx/src/document.rs:82866` and `82869`. Native body replacement now calls:
- `try_prepare_replace_in_paragraph`
- `try_prepare_replace_regex_in_paragraph`, which return `Result<(usize, Option<CT_P>)>`
- `install_prepared_paragraph`

Body bookmark canonicalization calls the new `CT_P::authored_bookmark_remap_changes`.

These four `pub` items in the published `rdocx-oxml` crate are listed only in `PUBLIC_MIGRATION.md:96` to `108`. That file is not part of the 35-file tracked diff (it is absent from STAGE2D_FINAL_SHA256), so no tracked spec names them. HLD 03 describes the behaviour but not the items.

HLD 10 is in the plan's HLD impact list ("unchanged or explicitly chosen model/handle API"), and it already enumerates the sibling doc-hidden replacement entrypoints. On the question raised in the brief: this is a finding. The items are additive and doc-hidden, so it is a Smell and not a break. But the spec sentence that names the Native replacement entrypoints is now stale, and release notes built from the tracked spec set would miss the four items. Stage 2b's `paragraph_slots` and `table_slots` precedent is in HLD 03 line 78, which names them. The new items have no equivalent line anywhere in the spec set.

## Nitpicks

- N1. The Base source tree used for runs 170 to 172 is not the pure Base archive, though their `head` notes say so (`/private/tmp/s961-f298-impl-1/170-base-sep-lib-failures/head:1`). `/private/tmp/s961-f298-base-src/crates/rdocx/src/document.rs` hashes 8b86f8d5, not git d6219d76's 87492540. That hash is also what the runs' `sha256_after` records. The 311 added lines are the stage 1 F-X298 controls, inserted after Base line 81035 inside `mod tests` (Base 56397 to 93001). They are test-only, so the 17-failure attribution stands. The provenance note should say Base plus test-only controls.
- N2. `crates/rdocx/src/document.rs:26925`, the stage 2c `marked` gate is now subsumed by `authored_bookmark_remap_changes`. Any raw marker rewrite or non-empty projection implies the predicate. The gate only adds a second full `to_xml` per paragraph.
- N3. `crates/rdocx-oxml/src/placeholder.rs:280`, `install_prepared_paragraph` is a public wrapper that only forwards to the private `install_paragraph_candidate` (363). AGENTS.md rules out a wrapper that only forwards. Making the one function doc-hidden public would avoid it.
- N4. `crates/rdocx/src/document.rs:26934` and `26938`, an identity remap still runs `Arc::make_mut(&mut self.identifiers)` and detaches the identifiers owner on every save that holds an authored bookmark, though the set is unchanged. The identity leg checks slots only (82741), so it does not see this.
- N5. Three gaps in the HLD 03 wording:
  - `docs/hld/03-architecture.md:88` to `89` says the legacy and control setters "detach only the slot that holds their target". A slot whose borrowed count fails also detaches, by design.
  - The list at 104 to 105 omits the private masked clone in `opaque_relationship_ids_from_serialized_story` (`crates/rdocx/src/document.rs:27316` and `27347`), which still detaches every slot of that clone.
  - Line 99 to 105 does not mention that the field-owned bookmark branch (`crates/rdocx/src/document.rs:26892`) reparses the whole document and so replaces every slot.
- N6. `docs/hld/12-testing-strategy.md:154` to `157` says each mirrored walk's error control requires "the same first error and counter". `fx298_control_replacement_keeps_the_first_error` (`crates/rdocx/src/content_control.rs:6672`) compares only the result, not the counter.
- N7. `/private/tmp/s961-f298-impl-1/203-red-mutants-a-form-inline-control-row-naive-skip/argv:1` and run 204, the mutant sources were not retained. Their content can be inferred only from the per-file hash differences against run 202 and the assertion values. A reviewer cannot reproduce them.
- N8. `crates/rdocx/src/content_control.rs:6519`, a new `#[cfg(test)] mod tests` was added where none existed. AGENTS.md asks first for any new module. The progress file discloses the reason (private functions) but records no approval.
- N9. Coverage gaps in the mirror controls:
  - The generated atoms in `fx298_legacy_count_mirrors_match_their_mutable_twins` (`crates/rdocx/src/field.rs:23863`) contain no form field nested inside another field. So the recursion in `legacy_form_count_in_field` (2408) is never cross-checked.
  - The error-order controls cover the malformed owner but not a failing `inline_legacy_form_fields_with_content_indices` boundary.

## Not found

- **Correctness:**
  - The lazy replacement keeps the eager walk's paragraph order. Controls are read after the visitor, unchanged from stage 2b.
  - It keeps the first-failure rule (`failure.is_none()`) and the count accumulation.
  - The error conversion through `Error::from` is unchanged.
  - The `flush_to_package` before the checked regex walk is unchanged.
- **Error ordering:**
  - `fx298_replacement_keeps_admission_error_order` puts an inadmissible paragraph after a match for both the literal ("zero") and regex ("two") routes. The regex route also has a later match ("five").
  - It passed on stage 2c production in run 205, which ties the eager reference to Base placeholder code.
  - It failed on a naive skip mutant in run 203.
  - The public `try_replace_text` refusal leaves the document state unchanged.
- **Tests:**
  - The bookmark swap leg checks the swapped ids, then reopens the saved bytes and checks them again.
  - It also pins the parsed-marker slot.
  - Stage 2d RED and GREEN pairs are on recorded hashes: RED 190, 191 and 205, GREEN 198 and 213.
- **Panics:** no new `unwrap`, `expect` or indexing on untrusted input in production code.
- **ooxml:** the bookmark rewrite produces the same bytes as before. No serializer, parser or child-order change.
- **Structure:** no new trait, generic, feature flag or file. `CT_Sdt::authored_bookmark_remap_changes` is crate-private. The `CT_P` method has to be `pub` because rdocx calls it.
- **Prose:** no em-dash or semicolon was found in the stage 2c and 2d HLD text. Run 212 reports 0 prose violations.

## Not completed

- No cargo was run. Run evidence was read from `/private/tmp/s961-f298-impl-1` and checked against recorded hashes. The binary hashes were read from the two target directories.
- The mutant sources for runs 203 and 204 are not retained (N7), so their exact edits were not inspected.
- The `marked` gate's equivalence (N2) assumes `CT_P::to_xml` emits every `extra_xml` and control RawXml record. The paragraph writer was not fully traced for that.
- Stage 3, the F286 memory comparison and the final gates are out of scope.
