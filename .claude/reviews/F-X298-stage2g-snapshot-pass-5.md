# F-X298, stage2g-snapshot, pass 5

**Reviewed**: frozen snapshot `/private/tmp/s961-f298-stage2g-snapshot-1`.
- WORKTREE_AT_SNAPSHOT.patch and STAGE2G_WORKTREE.patch are both sha256 980293f8bbdf74c2c2939519f2b1fe5a5f9297c0961f01b5124042079d89f4ae against Base d6219d76 (35 files, 10910 insertions, 5207 deletions).
- STAGE2F_WORKTREE.patch is 2347507b, the pass 4 input.
- F-X298-design.md is 8324f137 (unchanged), F-X298-progress.md af5a6f95, RUNS.json deb7be53, STAGE2G_FINAL_SHA256 c9fd9000. Every SNAPSHOT.sha256 entry matches.
- The stage 2g tree was rebuilt in the session scratchpad from Base plus the patch, for reading only. It matches every STAGE2G_FINAL_SHA256 entry.
- The stage 2f to 2g delta is 623 diff lines: rdocx comparison.rs, document.rs and field.rs, rdocx-layout engine.rs, rdocx-oxml revision.rs, and HLD 03 and 12.
- Line numbers are stage 2g tree lines. No cargo was run.

**Reviewer**: claude independent microscope subagent (same reviewer as passes 3 and 4)
**Verdict**: 0 defects, 1 smell, 0 nitpicks

## Prior findings status

| ID | Pass 4 class | Status now |
|---|---|---|
| D1, layout engine and revision.rs projections | Defect | Closed |
| D4, HLD 03 call-local copies | Defect | Closed for the facts. The justification and plan standing of the two exceptions are recorded as S9 |
| N10 | Nitpick | Closed |
| All earlier IDs | closed | Still closed |

**D1.** Both predicates are exact:
- **rdocx-layout:** `layout_projection_may_touch` (`crates/rdocx-layout/src/engine.rs:14209`) admits exactly what the engine passes act on. Those passes (engine.rs:14109 to 14203) act on:
  - paragraph revisions, via `physical_content_paragraph_mut`, the only error source
  - CT_Sdt revisions, where `revisions()` and `physical_revisions_mut()` are the same field
  - text bodies reached through run `Drawing` content and `alt_drawings`
  - tables, rows and cells, reached only for nested controls and content
- **RawXml:** this predicate returns false where the rdocx predicate returns true. That is correct, because these passes do nothing with RawXml, while the rdocx physical pass consumes it.
- **rdocx-oxml:** `semantic_projection_may_touch` (`crates/rdocx-oxml/src/revision.rs:1774`) matches the semantic passes at revision.rs:1672 to 1768 in the same way.
- A skipped slot cannot change or fail. Non-skipped slots keep their order. The header, footer and note story bodies use the same function and get the same skip.
- **REDs:** runs 265 and 266, on stage 2f production for these two files with the new controls, detach all four slots instead of `[1]`. **GREENs:** runs 273, 274 and 281. rdocx-layout's run 282 passes everything except issue424.

**Cross-crate sweep claim** (`F-X298-progress.md:766`). I found no other `make_mut` over body slots outside tests:
- rdocx-html, rdocx-cli, rdocx-py and rdocx-wasm have none.
- rdocx-layout's other calls are on pages, paint and block annotations.
- rdocx-oxml `paragraphs_mut` and `tables_mut` filter before detaching.
- The rdocx sites are selected-slot routes, the gated walks, the comparison inspection copy and the fragment walk.

**D4.** The HLD 03 facts at lines 124 to 147 are now true:
- The engine and revision-content projections skip every slot that holds no revision and no drawing.
- The inspection copy is installed only when `options.ignore_formatting` holds (`crates/rdocx/src/comparison.rs:9423`).
- Base `inspection = cleaned.clone()` was a deep clone. Base comparison.rs:9387 cloned `Vec<BodyContent>`.
- Base `opening_pair` deep-cloned `CT_Document` at open (Base `crates/rdocx/src/document.rs:8084` to `8090`).
- The fragment measurement is real:
  - Run 263 printed `walk copies [3, 3]`.
  - `fx298_fragment_defaults_walk_copies_every_slot` (`crates/rdocx/src/field.rs:24060`) pins three slot owner counts: 1 each when opened, 2 each after `prepare_staged_package`, and 3 typed copies in the walk.

HLD 12 lines 146 to 156 describe the new controls accurately.

**N10.**
- The moved masking code is unchanged. I compared the stage 2f block with `mask_body_relationships` (`crates/rdocx/src/document.rs:25548`), ignoring whitespace and mapping `masked.body` to `body` and `&remap` to `remap`. The diff is empty.
- `remap` is now `&HashMap<String, String>`, so each call receives the same reference type as before.
- The new controls discriminate:
  - tracked-insertion slot
  - inheritance push
  - cleaning copies
  - masked and unmasked remap
  - drawing visitor
- Run 275 is an eager swap with RED_SWAP.diff kept. It fails all four of these controls, with values 4 vs 1, `[0, 1, 2]` vs `[1]`, and six detached vs none. GREEN: runs 270 and 280.

**issue424.** Run 291 has the compile proof:
- It used `/private/tmp/rdocx-s961-f298-base-target-1` with 29 `Compiling` lines, including `rdocx-layout v0.17.0 (/private/tmp/s961-f298-base-src/crates/rdocx-layout)`.
- Its recorded artifact hash d8ab3d93 matches the Base target file. The worker file of the same name hashes 40fafce3.
- Its source hashes equal git Base except for the disclosed test-only rdocx `document.rs`, which rdocx-layout does not compile. The Base `engine.rs` is ad316843, against the stage 2g file's ca1991b9.
- It fails with the same `painted center actual=388.754618326823, expected=388.652567545573` as worker run 282.
- Run 074 is marked invalid in RUNS.json.

**Suites.**
- Runs 279 to 290 all carry sha256_before and sha256_after equal to STAGE2G_FINAL_SHA256.
- Named set 32 of 32 (280). rdocx-oxml 1313 (281). Binding 37 of 37 (284). Focused runs 286 and 287 pass.
- Runs 285 and 288 fail only Base failures.
- Runs 288, 289 and 290 fail exactly the 2, 7 and 8 tests that Base runs 170, 171 and 172 fail.

## Defects

None.

## Smells

### S9, both recorded exceptions to plan line 189 are missing from the plan, and the inspection-copy reason does not show the walk is unconditional
`crates/rdocx/src/comparison.rs:9388`
`docs/hld/03-architecture.md:140`
`F-X298-design.md:184`

The plan at `F-X298-design.md:184` to `189` says: "Every current mutable route uses make_mut only on the selected actual body slot ... Other slot payloads stay shared." The plan is unchanged at 8324f137. Its INT clarification sections (405 onward) do not record either exception. Today they exist only in HLD 03 and the progress file. Both exceptions break those two clauses. Under the INT rule from pass 4, call-local clone walks count as mutable routes under these lines.

**Fragment walk: acceptable as stated.**
- The cost is measured.
- It is no larger than Base, because Base deep-copied at open.
- The walk changes nearly every paragraph slot.
- Releasing the opening model is plausibly unproven.

It only needs to be recorded in the plan.

**Inspection copy: the statement is accurate but the reason is not.** HLD 03 lines 137 to 141 say the projection "reads each original slot and writes the copied slot in one pass ... It therefore copies every slot". That one pass is not why every slot is copied. `GuardProjection` writes the copy in only three places:
- hyperlink relationship ids (`crates/rdocx/src/comparison.rs:8977` to `8981`)
- raw text-box hosts it clears (9279)
- typed text-box drawings it empties (9300 onward)

A slot with none of these is left unchanged. That makes the walk conditional, the same class as the walks converted in stages 2f and 2g.

Two further points:
- When `ignore_formatting` is false, the copy is discarded (comparison.rs:9423), so every slot copy made by `Arc::make_mut(projected)` at 9391 is unused.
- The observations come from `original` and `host`, not from reading the copy back. So a predicate for "may hold a hyperlink id or a text-box host", or deferring the detach to the write sites, would keep the observations, their order and the first error.

The exception may still be acceptable on cost-parity grounds, but that is an INT decision. If INT accepts it:
- Record it in the plan against lines 184 and 189.
- Restate the HLD 03 reason as cost parity with Base, not as a property of the walk.

## Nitpicks

None.

## Not found

- **Correctness and order:** no change to results, order or first error in the converted engine and revision walks, the masking helper or the controls.
- **Panics:** none new in production. The `panic!` and `unreachable!` calls are in tests.
- **ooxml:** no serializer, parser or child-order change.
- **Structure:**
  - `mask_body_relationships` removes about 60 lines from `opaque_relationship_ids_from_serialized_story` and has two callers, that function and its control. It is not a forwarding wrapper.
  - The two crate-local predicates mirror their own crate's passes. A shared predicate would cross the rdocx-layout and rdocx-oxml crate boundaries for no saving.
- **Tests:**
  - Runs 265 and 266 record the stage 2f production state for the two changed files through their hashes. No swap diff was needed, because only the control was added.
  - Diagnostic runs 263, 268 and 269 are not claimed as RED or GREEN.
- **Prose:** no em-dash or semicolon was found in the stage 2g HLD text. Run 276 reports 0 violations.

## Not completed

- No cargo was run.
- I did not check the fragment claim that later fragment readers may consult the retained opening model (`fragment_dependency_companions`, `source_owned_numbering_remap`, `document_source`). It is accepted as stated because the measured cost is no larger than Base.
- Stage 3, the F286 memory comparison and the final gates are out of scope.
