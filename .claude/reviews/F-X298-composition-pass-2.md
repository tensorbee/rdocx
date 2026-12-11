# F-X298, composition, pass 2

**Reviewed**:
- Fix commit `2c1c8538`: 2 files, +40 and -2.
- Second merge `4f79cf9d`, with parents `2c1c8538` and canonical `56655c9a`.
- `COMPOSED2_VS_CANONICAL.patch`: its sha256 `11a0fcf8...` equals `git diff 56655c9a 4f79cf9d`.
- Runs 376 to 405.
- A read-only trial merge of `4f79cf9d` with current canonical `7f5f04e0` (`git merge-tree --write-tree`, tree `8097f160`).

**Verdict**: 1 defect, 0 smells, 0 nitpicks. The worker tree at `4f79cf9d` is clean. The one defect is an integration blocker against current canonical.

## Defects

### D1, a squash onto current canonical is textually clean but does not compile the rdocx lib tests
`crates/rdocx/src/document.rs:78135` at `7f5f04e0` (trial tree line 79445)
`crates/rdocx/src/document.rs:78174` at `7f5f04e0` (trial tree line 79484)

F-X315 (`3f8300fc`) adds a rich mail merge test that forces drawing id exhaustion with `both.identifiers.drawing_ids.insert(u32::MAX)` and `drawing.identifiers.drawing_ids.insert(u32::MAX)`. Under F-X298, `Document.identifiers` is `Arc<DocumentIdentifiers>` (`crates/rdocx/src/document.rs:8440` at `4f79cf9d`). `Arc` has no `DerefMut`, so after a merge both lines fail with E0596 (cannot borrow data in an `Arc` as mutable). `git merge-tree --write-tree 4f79cf9d 7f5f04e0` reports no conflict, and the merged tree keeps both lines unchanged. So `cargo check -p rdocx --all-targets` and `cargo test -p rdocx --lib` on a squash onto `7f5f04e0` would fail to build.

This is the same mechanical migration F-X298 already applied to the matching Base tests, for example `Arc::make_mut(&mut document.identifiers).drawing_ids.insert(u32::MAX)` at `crates/rdocx/src/document.rs:79270` and `:79301` at `4f79cf9d`. It is the same class as the pass 1 `issue289_titles` repair. No product decision is involved. The test intent survives the migration: on the freshly opened document `make_mut` updates the document's own owner, and the later staging clone shares that owner.

The production side of F-X315 auto-merges correctly. At trial tree `crates/rdocx/src/field.rs:8468` to `:8471`, the image route calls `stage_embedded_image(...)?` and keeps F-X298's `Arc::make_mut(&mut document.identifiers).reserve_drawing_id()?`. The HLD 04 and HLD 10 additions from F-X315 say nothing about model sharing.

A third composition is therefore needed: either a merge of `7f5f04e0` with those two test lines migrated, or the same reconciliation recorded during integration. The composed lib test build must then be rerun, along with the new F-X315 rich mail merge test, which `3f8300fc` adds to `crates/rdocx/src/document.rs` from line 77953.

## Smells

None.

## Nitpicks

None.

## Item 1, S1 and N1 closed

**S1 is closed.** `fx298_unsupported_same_owner_values_run_full_equality` now asserts `Arc::ptr_eq` for every rebuilt piece on the prefix branch (`crates/rdocx-py/src/document.rs:21655`). It also adds a suffix leg from `:21659`. A staging clone shares slots 1 to 6 (asserted). Only slot 0 is edited. That ends the prefix at slot 0, the field holder is rebuilt on the suffix branch, and the work vector `[14, 0, 18, 2]` pins that route before the suffix assertion at `:21680` runs.

Both mutants differ from green blob `abdb135b`, which is `2c1c8538:crates/rdocx-py/src/document.rs`, exactly as stated:
- **M7** replaces `Arc::clone(block)` with `Arc::new(BodyContent::clone(block))` at `:5808` and `:5848`. In run 381, only this test fails, at `:21655`, "prefix piece slot".
- **M7_SUFFIX** makes the same change at `:5848` only. In run 383, it fails at `:21680`, "suffix piece slot". So the suffix leg really reaches its pointer assertion.
- **Green** is run 379, 9 of 9.

All four former copy sites now have a discriminating mutant: M6 covers the middle and splice sites, and M7 covers the prefix and suffix re-read sites.

**N1 is closed.** The lock in `opened_plain_body_paragraph_batch` is `#[cfg(test)]`. In other builds `scans` is a typed `None` (`crates/rdocx/src/document.rs:38181`), so production cannot align or lend a staged model. The doc comment records why `lend` is kept, as a single body shared with the test oracle. Release check run 377 and clippy run 386 pass. Facts, `None` results and errors are unchanged, because `models` never fed them, as pass 1 traced.

## Item 2, second merge

**The `stage_list_definition` resolution is correct** (`crates/rdocx/src/document.rs:46363` to `:46381`). Remerge-diff shows this as the only hand edit. It keeps F-X298's gateway (`Arc::make_mut` on the staging candidate's identifier owner) and F-X313's `?` in place of the `expect`. The candidate comes from `clone_for_staging` in the same call. A refused reservation returns before `commit_staged_mutation`, so the live `identifiers` and `numbering` owners stay shared and untouched. This satisfies F-X298 plan lines 184 to 189 (detach only the selected owner on the candidate) and F-X313's atomic error contract. It matches the two sibling reservations at `:46122` and `:46240`.

**Auto-merged F-X313 hunks have no interaction:**

| Site | Interaction | Verdict |
|---|---|---|
| `crates/rdocx-py/src/paragraph.rs:614` to `:627`, the exhaustion probe on a discarded `candidate.clone_for_staging()` | Under F-X298 the probe clone shares the body slots, `identifiers` and related owners. `try_add_hyperlink_relationship("")` stages and commits only into that discarded clone, and its `make_mut` detaches only there. The real `candidate` and its slots stay as they were, so the order of later body and cell refusals is preserved. The clone is cheaper than at Base. | Correct |
| `crates/rdocx/src/document.rs:43987`, `stage_embedded_image` | Staging clone, image relationship, `register_pending_relationship`, commit. No body slot is touched, and an error returns before commit. | Correct |
| `crates/rdocx/src/document.rs:44204`, `stage_hyperlink_relationship` made `pub(crate)` | Visibility change only. Pass 1 already reviewed the body. | Correct |
| `crates/rdocx/src/html.rs:3333`, `:3973`, `:4147`, importer `?` sites | Each calls one of the staged helpers above on the importer's `&mut Document`. No slot borrow is held across the call. F-X298's own `html.rs` edits merged without overlap. | Correct |

F-X312 (`oxml-opc` `relationship.rs` plus Native and rpptx tests) does not touch body content or any owner gateway. Focused runs 401 and 402 pass at `4f79cf9d`.

## Item 3, current canonical

Canonical moved from `56655c9a` to `7f5f04e0`: the F-X315 claim and implementation, the F-X314 design approval and claim, and a review format fix. The trial merge is textually clean. Production code has no semantic interaction (`field.rs:8139` merges onto the F-X298 gateway). The test build does interact, see D1. **A third composition or a recorded integration reconciliation is needed.** It is mechanical, two test lines.

## Item 4, composed suites

Accepted. Every run is at head `4f79cf9d`, in fresh target 2. The CLI was built first (run 394), so the integration suite ran with its precondition met.
- **Layout (399):** 1 failure, issue424.
- **rdocx lib (403):** 2 failures.
- **regression_test (404):** 7 failures.
- **integration_test (405):** 8 failures.

Panic files equal the pass 1 composed runs 367 and 371 to 373, minus the CLI test. Those runs in turn equal Base runs 168, 169 and 291. That is the 17 Base failures plus issue424 and nothing else. These also pass:
- Binding, 45 of 45 serially (396).
- fx298 named set, 33 (397).
- `rdocx-oxml` (398) and `oxml-opc` (400) libs.
- Focused F-X312 and F-X313 runs (401, 402).

Python remains deferred to the installed gate, as pass 1 judged acceptable. Add the F-X313 Python writer tests to the pass 1 priority list, because the probe clone runs inside the F-X298 binding publication.

## Not found

- **correctness**: no auto-merged hunk in `2c1c8538..4f79cf9d` mutates a body slot or bypasses a copy-on-write gateway.
- **contract**: the one hand resolution follows both approved plans and makes no product decision.
- **panics**: the resolution removes an `expect` and adds none.
- **ooxml**: no change from either merge.
- **structure**: no new trait, generic, wrapper, file or feature. The `cfg(not(test))` binding is a typed local, not a new construct.
- **tests**: the S1 controls discriminate both re-read branches. The mutant diffs match their recorded artifacts byte for byte (`MUTANT.diff` equals `MUTANT_M7.diff` and `MUTANT_M7_SUFFIX.diff` in runs 381 and 383).
