# F-X298, composition, pass 1

**Reviewed**: stage 3b (`STAGE3_WORKTREE.patch` to `STAGE3B_WORKTREE.patch`, 4 files: `crates/rdocx/src/document.rs`, `crates/rdocx-py/src/document.rs`, `crates/rdocx-py/tests/test_core.py`, `docs/hld/10-bindings-spec.md`) and the merge commit `9ce35127` (parents `e0d0684f` and canonical `a2114e4f`). `git show --remerge-diff 9ce35127` shows exactly two hand resolutions. The composed diff against canonical is 35 files, +11938 and -5476, sha256 `eaf7e481...`. `git diff d6219d76 e0d0684f` hashes to `51f7bcb5...` and `git diff a2114e4f 9ce35127` hashes to `eaf7e481...`, so both recorded patches equal git. The worker plan equals canonical, so the composed patch omits it.
**Verdict**: 0 defects, 1 smell, 1 nitpick

## Defects

None.

## Smells

### S1, the prefix and suffix re-read pieces have no pointer control after the counter retirement
`crates/rdocx-py/src/document.rs:5807`
`crates/rdocx-py/src/document.rs:5847`
`crates/rdocx-py/src/document.rs:21643`

Base counted a piece model copy at four sites. These were the prefix re-read branch, the middle new-piece branch, the suffix re-read branch and the splice. Stage 3 replaced all four copies with `Arc::clone` of the current slot and removed the increments. From then on, `assert_eq!(work[4], 0)` in the unsupported-values test could not fail. Stage 3b deleted that dead assertion with the counter, so stage 3b lost no real coverage. The gap is older than stage 3b.

Mutant M6 (runs 350 and 351, `MUTANT.diff` applied to blob `4d647c41`, which is the stage 3b file) changes only the middle site at `:5834` and the splice site at `:5915`. Seven tests fail, so those two sites are proved. Nobody mutated the prefix else branch at `:5807` to `:5810` or the suffix else branch at `:5847` to `:5850`. Every aligned but unqualified block, such as the Field holder, goes through those branches. `fx298_unsupported_same_owner_values_run_full_equality` does reach the prefix branch. It is the field holder case and the test asserts the piece is rebuilt at `:21646`. But it checks only value equality on the rebuilt pieces (`:21643` to `:21645`). No test checks pointer identity for a piece built on the suffix branch.

Trigger: replace `std::sync::Arc::clone(block)` at `:5808` or `:5848` with `std::sync::Arc::new(rdocx_oxml::BodyContent::clone(block))`. As far as I can trace, every current test still passes. Behaviour stays correct but the memory claim fails silently. This contradicts plan lines 349 to 351 ("Genuinely newly constructed/inserted WordBlockPieces use the actual current body-slot Arc"), which list unsupported Field cases among the controls at line 378. It also contradicts HLD 10 at `docs/hld/10-bindings-spec.md:4777` ("holds current slot allocations for the pieces it constructs"). So the stage 3b record "M6 proves the pointer checks catch a reintroduced copy" holds for two of the four former copy sites only.

Smallest repair: in the unsupported test, assert `Arc::ptr_eq(&piece.block, slot)` for every rebuilt piece. Then add a suffix-branch case, a changed early slot followed by an unqualified aligned tail, or record a mutant over both branches.

## Nitpicks

- `crates/rdocx/src/document.rs:38101`. Production compiles `opened_plain_body_paragraph_batch(lend: bool)`, but `lend = true` is only reachable from tests (`:94567`, `:96218`, `:96276`, `:96324`, `:96336`). Keeping one body for both is a deliberate oracle choice. A `cfg(test)` split would make the loan branch unrepresentable in production. Taste only.

## Stage 3b judgments

**N12, correct.** The public `opened_plain_body_paragraph_facts` at `crates/rdocx/src/document.rs:38084` calls the batch with `lend = false` and drops the loan column. With `lend = false`, `scans` is `None` (`:38173`), so `models` is `None` and `staged_origin` is false. Those values feed only the loan column and the decision to compare against the record (`:38245` to `:38260`). They never change `facts`, never return `None`, and never raise an error. The opening equality (`:38234` to `:38242`), the qualification closure and the late `validate_resource_limits` fallback (`:38281` to `:38283`) are unchanged. The public route is pinned for facts (`:94629`), `None` (`:96376` onward) and errors (`:96369`). The legacy oracle comparator drives `lend = true` (`:94567`). The only production consumer, `crates/rdocx-py/src/document.rs:5768`, reads facts only (`:5818`). The Base signature already carried `Option<Arc<BodyContent>>`, and HLD 10 records the hidden signature narrowing.

**N13, the removal is complete. M6 covers only part of it, see S1.** At `9ce35127`, `git grep` finds no `WORD_PIECE_MODEL_CLONES` and finds `word_piece_model_clones` only in the retired-row comment and the absence assertion (`crates/rdocx-py/tests/test_core.py:16503` to `:16507`) and in HLD 10 `:5631`. `fx298_piece_work` now returns four slots. Every caller was updated (`[6, 6, 22, 0]`, `[6, 4, 12, 0]`, `insert_work == [0; 4]`).

**HLD 10, accurate.** At `e0d0684f`, lines 4721 to 4723 (now `docs/hld/10-bindings-spec.md:4781` to `:4783` after the merge) say the doc-hidden method returns only accepted text and run paths without a staged model loan. That matches the code. The retired-row sentence at `:5631` replaced the canonical sentence that still described the row (`a2114e4f` line 5587), so canonical text does not contradict the code.

## Merge judgments

**Hand resolutions (remerge-diff).**
- `docs/hld/03-architecture.md:48` to `:68`. The canonical F-X289 styles append paragraph comes first and the F-X298 related-owner paragraphs follow. Only the opening sentence changed, to "share the way the styles owner does". No content was lost. The styles append text and F-X298's sharing text agree, because styles were already one `Arc` at Base. Correct.
- `crates/rdocx/src/field.rs:24660`, `issue289_titles`. It now matches on `content.as_ref()`, which is the mechanical Q07 read migration. The match is read-only, so behaviour is unchanged. Correct.

**Auto-merged canonical sites that touch F-X298 representation.** I scanned every canonical Rust addition in `d6219d76..a2114e4f` for `_mut(`, `.document`, `clone_for_staging`, `reopen`, `commit_staged`, `make_mut`, `ptr_eq`, `BodyContent`, `body.content` and `from_opened_package`. No canonical production code adds a new mutable body walk. The workspace failed to compile in exactly one place (run 358, the test helper above), which agrees: any new mutable slot access under `Vec<Arc<BodyContent>>` would have needed an explicit `make_mut`. The sites below are where canonical code reaches F-X298 gateways.

| Site | Canonical feature | Interaction | Verdict |
|---|---|---|---|
| `crates/rdocx/src/document.rs:44130` to `:44160`, `stage_appended_hyperlink` | F-X311 | Git combined canonical's extraction and `?` propagation with F-X298's slot edits. The merged code reads `last().map(Arc::as_ref)`, pushes `Arc::new`, then `last_mut().map(Arc::make_mut)` copies only the last slot through the `DocumentModel` gateway (`:8333` to `:8338`). The relationship error returns before `commit_staged_mutation`, so a refusal leaves the live model and the shared `identifiers` untouched. | Correct |
| `crates/rdocx/src/document.rs:44188`, `stage_hyperlink_relationship` | F-X311 | Staging clone, relationship and `register_pending_relationship`, then commit. No body slot is touched. | Correct |
| `crates/rdocx-py/src/paragraph.rs:250` to `:268` with `set_text` (`crates/rdocx-py/src/paragraph.rs:984`, the `ParagraphLocation::Related` bypass) | F-X286 Related slice | Related text now goes through `location.edit` and `edit_story_paragraph` (`crates/rdocx/src/document.rs:39829`), then `prepare_word_revision`, `commit_word_revision` and `install_inner` on a staging candidate. `edit_story_paragraph` and `try_local_cell_paragraph_text` are Base code that F-X298 already migrated. The bypass only stops the local cell route from being chosen. The Native side passed in run 368 (`fx286_related`, 3 tests). | Correct by trace. The binding half is unrun, see item 4 |
| `crates/rdocx-py/src/paragraph.rs` add_run, add_hyperlink and set_text Body pre-checks | F-X310, F-X311 | These are pure refusals that run before the candidate is published. Body appends still edit through `paragraph_mut`, which copies only the selected slot. | Correct |
| `crates/rdocx/src/field.rs:3698` onward, `rebuild_toc_reporting_rebuilt` | F-X289 | The simple heading conversion calls `set_part` and `reopen_staged_document`, recurses, then calls `commit_staged_mutation(normalized)`. A reopened model has fresh slot and root allocations, so no pointer shortcut or splice can treat it as shared with `self`. The nested commit follows Base's `renamed.rebuild_toc()` pattern, which F-X298 already covers. | Correct |
| `crates/rdocx/src/document.rs:31892` onward, styles pure append | F-X289 | It assigns `self.styles = Arc::clone(&reread)` on the publishing candidate. Styles were already an `Arc` with copy-on-write at Base, and F-X298 adds no pointer authority keyed on styles. | Correct |
| `Document::validate_bytes`, `to_bytes`, the staged save paths and `crates/rdocx/src/html.rs:1713` | F-X307 | `validate_bytes` opens and drops a full `from_opened_package` result, which builds a sharing opening pair under F-X298 and costs no more than Base. Raw-copy eligibility (`crates/oxml-opc/src/package.rs:1669`, `:1828`) inflates and compares every byte of the current part, so it never depends on how F-X298 shares or detaches models. | Correct |
| Canonical tests that clone `document.document` and compare after a refusal (F-X286, F-X307) | F-X286, F-X307 | `DocumentModel` equality compares payloads (`:8340` to `:8345`) and the clone shares a root that any mutation detaches. The atomicity assertions keep their meaning. | Correct |

**F-X312 is not in this composition.** `a2114e4f` comes before `9232dd83`. Canonical `sprint/s96.1` is now at `9dddb9f1` (F-X312 implementation and completion, the F-X313 claim and the F-X314 widening). `git merge-tree --write-tree 9ce35127 9dddb9f1` is clean. F-X312 changes `crates/oxml-opc/src/relationship.rs` and adds test-only Rust in `crates/rdocx/src/document.rs`, none of which touches body content, `clone_for_staging` or the mutable gateways. The integrator should know the squash brings F-X312 in unreviewed against F-X298. No interaction is visible.

## Item 3, composed suite evidence

Accepted. Comparing worker runs 344 to 347 with composed runs 367 and 371 to 373: failure names and panic files are identical, apart from the one CLI test. That covers issue424, 2 lib failures, 7 regression failures and 8 integration failures. Base runs 168, 169 and 291 reproduce the same sets. The extra failure, `cross_consumer_render_fallback_before_empty_assignment`, panics at `crates/rdocx/tests/integration_test.rs:16345` with `NotFound`. The test spawns `$CARGO_TARGET_DIR/debug/rdocx` (`:16335` to `:16340`). That binary belongs to the separate `rdocx-cli` package, so `cargo test -p rdocx` never builds it and `CARGO_BIN_EXE_*` cannot name it. The test is unchanged from Base (`d6219d76` line 16340). Run 374 built the CLI at `9ce35127` in the same target and run 375 passed. That rerun also exercises F-X298's 4-line `crates/rdocx-cli/src/commands.rs` change. This is a genuine fresh-target precondition, not a defect.

## Item 4, Python not run

Acceptable as a recorded deferral, because F-X298 holds no completion credit until the installed gate (plan lines 395 to 401) and `COMPOSE.md` names the four unrun Python halves. Order the installed gate by risk. `test_fx286_related_paragraph_text_uses_checked_cell_publication` and its two siblings (`crates/rdocx-py/tests/test_core.py:23856`, `:23895`, `:23913`) are the only canonical binding tests that run through F-X298's rewritten `prepare_word_revision`, owner-inventory splice and `install_inner` while asserting held-handle scope survival and exact saved bytes. No composed run covers that path. The F-X298 expectation change at `:16503` to `:16507` is a plain absence check on a debug row.

## Not found

- **correctness**: no auto-merged hunk changes behaviour against the F-X298 representation. Every listed site copies only the selected slot or leaves slots shared.
- **contract**: both conflict resolutions follow the two approved plans. No product decision was taken, so "Resolve no semantic conflict automatically" is respected. The `field.rs` edit is the approved Q07 migration.
- **panics**: no new `unwrap` or indexing in merged production code. The `unreachable!` at `crates/rdocx/src/document.rs:44159` follows the push of a paragraph, as at Base.
- **ooxml**: no serialization order or namespace change from the merge.
- **structure**: no new trait, generic, wrapper, file or feature from the merge.
- **feature coverage**: composed run 359 checked the workspace without `--all-features`. Outside `crates/oxml-pdf` no code is gated on `parallel`, and run 370 covered `oxml-pdf --features parallel`. The final `/verify` clippy run with `--all-features` still applies.
