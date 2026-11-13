# F-X306, composition, pass 1

**Reviewed**: on `work/f-x306-claude`, merge commit f58b5f6b (parents cfcdd9eb and cf1c2d8f), test-only commit 4a96ae79 and handoff commit 3376a1cc. I also reviewed the merge-tree of current canonical `sprint/s96.1` fdf478de with the worker HEAD 3376a1cc, tree 0f740f30 (`git merge-tree --write-tree` exit 0, merge base cf1c2d8f). F-X306's own delta, `git diff cf1c2d8f...3376a1cc`, hashes to 25792b20, which equals custody `F-X306-vs-canonical-threedot.diff`. Against canonical fdf478de the composed tree differs in 11 files, with 2380 insertions and 308 deletions.
**Verdict**: 0 defects, 0 smells, 2 nitpicks

The brief names tree cc13fe95. That tree is the merge-tree of fdf478de with f58b5f6b, before 4a96ae79. HEAD 3376a1cc composes to tree 0f740f30, which differs from cc13fe95 only by the two-line `image.rs` borrow fix and the handoff. Everything below was run on 0f740f30. Line numbers are in that tree.

## Defects

None.

## Smells

None.

## Nitpicks

- Merge commit f58b5f6b message line 3 and the handoff composition paragraph (`.claude/handoffs/F-X306-ready.md` at 3376a1cc) say the merge brings F-X316. `git merge-base --is-ancestor 2b1283d0 2107127b` succeeds, so F-X316 was already in the claim Base 2107127b. The commits that arrive are F-X301 f70055f6 with checkpoint 12242c37, F-X307 82d55a77, F-X308 e7cc614b, F-X319 07975428, the F-X298 repair cf1c2d8f and plan commits. This is the same class of slip as F-X301 composition pass 1 N2.
- The handoff says `git merge-tree --write-tree` against fdf478de gives tree cc13fe95, and it records the rdocx lib and integration evidence on that tree. That result belongs to the merge commit f58b5f6b. The handoff's own Head 4a96ae79 composes to tree 9d38367b, and the branch tip to 0f740f30. The product effect is nil, because 4a96ae79 only drops a borrow in a test. But the recorded tree is not the one Head composes to.

## 1. Resolutions against revision 4 and note 2

Reproducing `git merge-tree cfcdd9eb cf1c2d8f` gives exactly one conflicted file, `crates/oxml-pdf/src/writer.rs`, with six hunks. Five are in image collection, at the `font_names` and `ImageEntry` boundary, `record`, the window pair, the last unpaired occurrence and the serial walk. The sixth is the F-X305 frontier assertion. Every resolution takes the F-X306 side.

- `find_image` (`writer.rs:1375-1407`) keys on exact MIME, the route recomputed from bytes and MIME, and `Arc::ptr_eq` or full byte equality (`:1387`). That is the F-X301 memo key that revision 4 says the identity reproduces. `ImageEntry.encoded` holds `Arc::clone` of the layout's slice. No `ImageDecodeMemo`, `decode_memo` or `FX301_DECODE_*` symbol remains anywhere under `crates/` or `docs/`. One `ImageDecodeRoute` remains, the F-X301 copy at `image.rs:68`.
- The F-X305 assertion at `writer.rs:4609-4613` is `!decoded(2 << 16, false)` with revision 4's exact message. `lib.rs:1442` is 2 with the message naming A and B. Neither the other F-X305 assertions at `writer.rs:4606-4607` nor the `lib.rs` worker stage set and per-page distinct-image assertions changed.
- The only other hunks in F-X305 tests rename `font_refs` to `font_names` inside `build_page_content` callers, F-X306's own section D. They change no F-X301 or F-X305 value.

**Every F-X301 test change, canonical fdf478de against tree 0f740f30.**

| Test | Change | Authority |
|---|---|---|
| `writer::tests::fx301_decoded_images_share_records_keep_occurrence_objects` (`writer.rs:3975`) | Decodes 1, `if parallel {6} else {1}` and 1. `/SMask ` 1. The memo-row assertion is removed. The constant `FX301_REPEATED_IMAGE_PDF_DIGEST` (`:3972`) is 12420348219406111857. The comments are rewritten | r4 composed values |
| Same test | Adds `/Subtype /Image` 2, a structural tuple of 1 XObject, 1 mask, 2 raw compressions and 0 predictor proofs, one owner reference, and per-page inflated contents equal to the integrated F-X301 literal | r4 "structural predicates stay as additional checks" |
| Same test | The eight `/Im` names, the cross-mode byte equality and `Arc::strong_count(&png) == 9` are unchanged | r4 |
| `image::tests::fx301_decoder_key_is_current_and_policy_specific` (`image.rs:1649`) | Memo legs and the three test cells are removed. Both `image_decode_route` legs are kept, now on a plain slice (4a96ae79) | r4 subsumption |
| `document::tests::fx301_native_engines_start_cold_stay_separate_and_hold_replaced_bytes` | `!Arc::ptr_eq(leg, &b1)` is kept for o1, o2, d1 and d2 with a new message (`document.rs:81271-81276`). `!Arc::ptr_eq(&o1, &o2)` is kept (`:81277`). `Arc::ptr_eq(&d1, &d2)` (`:81278-81281`). A warm deterministic layout before `replace_image`, the new bytes after it (`:81337`), and held deterministic bytes before and after the document drops | note 2, all four bullets |
| `document::tests::fx300_native_projection_preserves_actual_plain_owners` (F-X300 L8) | `(vec![1, 1, 0, 1], vec![2, 2, 0, 2])` at `document.rs:84127`, with a comment naming both engines | r4 "Composition with F-X300 L8" and the F-X300 plan note at line 895 |

No F-X301 test in `raster.rs`, `rdocx-layout/src/engine.rs`, `epub.rs`, rdocx-html, rpptx or rpptx-render changes. `raster.rs` has no diff at all, so the D2 raster memo and `fx301_recent_pixels_keep_each_paint_context` keep every value. The `engine.rs` product change adds `result_font_ids` to `RestartCache` and charges its capacity in `restart_cache_bytes`. The F-X301 registry legs and F-X300 L5 to L7 all pass with it on the composed tree.

## 2. The removed memo, the digest and the page contents

**No F-X301 A-ID becomes vacuous.** The removed memo legs carried the PDF half of rows A2 and A3. `fx306_image_dedup_is_exact` (`writer.rs:5044`) now carries them on that backend:

- MIME discrimination, with A as `image/x-png`.
- A forced digest collision, with 18 full comparisons and byte-equal output.
- The same `MediaId` on different bytes, C1 and C2 under `MediaId` 77, which kills the M7 analogue.
- A repeated first-invalid occurrence, which decodes at both occurrences with no identity installed.
- A declined enrollment with a linear fallback.
- An Arc leg (`:5177-5201`): two shared `Arc` repeats and one equal new allocation give exactly one full comparison.

The Engine registry controls in rdocx-layout and the raster memo legs carry the other backends unchanged. I ran D7, the `Arc::ptr_eq` short-circuit disabled, on the composed tree. It is RED at `writer.rs:5200` with work `[0, 3, 2, 1, 0]`, which kills the Arc leg.

**The digest is the F-X306-alone render.** In a separate export of cfcdd9eb, the F-X306 head before the merge, I added a test-only probe. It builds the F-X301 fixture with the same PNG (`fx305_rgba_png(6, 5, 41)`), `MediaId`s, rectangles, pages and empty font list, in that head's `Vec<u8>` field representation. It renders through `render_to_pdf_checked` under the window-off, default and `fail_spawn` probes, in both the default and the `parallel` feature builds. All six PDFs are byte-equal, 2654 bytes, and their FNV-1a 64 is 12420348219406111857. I computed that with my own script, not the test helper. It equals the constant at `writer.rs:3972`.

**The page contents are the integrated F-X301 output.** The same probe on an export of canonical fdf478de, with an `Arc<[u8]>` field, gives six byte-equal PDFs with the old digest 12577948115270441739, 8 soft masks and 16 `/Subtype /Image` objects. I parsed both sets with my own script: page tree order, `/Contents`, then zlib inflate. Canonical's five page streams equal the F-X306-alone page streams, and both equal the literal `contents` in the composed test. The composed test then requires its own output to match that literal and the constant in every mode, and it passes. So the chain from integrated F-X301 output to F-X306-alone output to composed output closes without relying on the writer's helper.

## 3. Interaction with F-X318, F-X316 and F-X319, and composed runs

F-X318 (20a0a684 and 05e95af9) changes `rdocx/src/field.rs` and adds `DocumentIdentifiers::preserve_bookmark_id` to `document.rs`. Neither touches layout, the engine slots or the staged-commit origin. F-X306's new `deterministic_layout_engine` (`document.rs:8490`) starts `Mutex::new(None)` in all three `Document` constructors, so a clone or a mail-merge record copy starts cold. It moves through `take_staged_commit_origin` and `finish_staged_candidate`, and all four staged call sites pass `&mut origin.deterministic_engine`, the same count as `&mut origin.bundled_engine`. No F-X316, F-X318 or F-X319 file calls those functions.

These runs used a `git archive` export of tree 0f740f30 at `/private/tmp/s961-f306-comp-export`. It had a local git index whose `write-tree` is exactly 0f740f30, and its own target at `/private/tmp/s961-f306-comp-target`. The toolchain was 1.97.1 with `--locked --offline --jobs 2`, `RUST_MIN_STACK=8388608` and the oracle bin first on PATH.

- `cargo check --workspace --all-targets --all-features`, no warnings. `cargo fmt --all --check`. Strict clippy, `-D warnings`, with all targets and features on oxml-pdf, oxml-layout, rdocx-layout, rdocx, rpptx and rpptx-render. `oxml-pdf --no-default-features --all-targets` check. WASM check of rdocx-wasm and rpptx-wasm. All exit 0.
- `oxml-pdf` lib, default features: 143 passed, 0 failed, 1 ignored. With `--features parallel`: 143 passed, 0 failed, 1 ignored.
- `rdocx-layout` lib: 447 passed, 0 failed, 1 ignored.
- `rdocx` lib: 1213 passed, 0 failed, 13 ignored. These include `fx301_native_engines_start_cold_stay_separate_and_hold_replaced_bytes`, `fx300_native_projection_preserves_actual_plain_owners`, `fx306_count_real_completed_work` and `fx306_deterministic_engine_history_is_local`.
- `rdocx` integration: 591 passed, 1 failed, 8 ignored. The failure was `cross_consumer_render_fallback_before_empty_assignment` at `integration_test.rs:16395` with `NotFound`. That test launches the `rdocx` CLI binary from the target directory and needs `cargo build -p rdocx-cli` first. After that build it passes, together with `sanitized_public_authoring_fixture_passes_every_conformance_stage`. The conformance harness passed in the first run too, using the local index. The test is outside F-X306, and the writer's logs 131 and 133 build the CLI for the same reason. `rich_section_merge_keeps_each_record_part_and_identity` (F-X316), `rich_region_row_companions_follow_renamed_bookmarks` (F-X319) and `rich_merge_header_and_footer_copies_follow_renamed_bookmarks` (F-X318) all pass.
- `python3 scripts/hash_harness.py --check`: 49 entries match.
- Mutants, from the custody specs, applied with an exact single-match check and restored with `git checkout` against the export index, followed by a clean `git diff --quiet`:
  - M9 (no retention) is RED at L8 `document.rs:84122`, left `([1, 1, 0, 1], [1, 1, 0, 1])`, and at the F-X301 Native control `:81275`, "the retained deterministic Engine reuses its own registry base".
  - L1 (registry key on length only) is RED at `:81337`, "deterministic new bytes".
  - D7 is RED as above.

The export, its target, the two probe exports of cfcdd9eb and fdf478de, and their two targets were all removed with `rm -r`. A glob for `/private/tmp/s961-f306-comp-*` matches nothing. The writer's target was not used.

## 4. The amended merge commit

The reflog of `work/f-x306-claude` shows `8b39067b commit (merge)`, then `f58b5f6b commit (amend)`. Both commits have tree 2b9ba3e6 and parents cfcdd9eb and cf1c2d8f. Only the message differs. The subject changes from "at 12242c37" to "at cf1c2d8f", and the body adds "then the F-X298 README repair cf1c2d8f and two plan commits". The second parent was always cf1c2d8f, so the amend corrected a false subject. `git for-each-ref --contains 8b39067b` lists nothing, and `origin` has no `work/f-x306*` head. No custody file, including RUNS.json, the logs and the mutant state files, mentions 8b39067b, and neither does the handoff or any tracked file at HEAD or canonical. RUNS.json records `merge_commit` f58b5f6b. Nothing depends on the old SHA. Its only trace is the local reflog.

## Handoff

`scripts/sprint_workflow.py validate-handoff` refuses the handoff at 3376a1cc for one reason only: Microscope cites `F-X306-microscope-pass-2.md`, pending. That is expected until the microscope pass is clean. Apart from the two nitpicks, the handoff matches the merge and this review. Its Base is 2107127b, its Head 4a96ae79 is an ancestor of the tip, and only the handoff changes after Head. Its revision 4 and note 2 values, its digest provenance and its mutant list all agree with what I observed.

## Not found

- correctness: no lost F-X301 behaviour in the six resolutions, and the identity key matches the subsumed memo key.
- contract: every changed F-X301, F-X305 and F-X300 value is on the revision 4 or note 2 list. The HLD 08 "Output-neutral decoded image reuse" paragraph (`08-rendering-spec.md:3036`) is rewritten to the identity index and keeps its raster memo text. No stale memo text remains in the HLD.
- panics: no new unchecked indexing in product hunks outside tests.
- structure: no new trait, generic, feature or file. The test helpers sit in the existing `lib.rs` test module.
- tests: no vacuous F-X301 A-ID. M9, L1 and D7 are RED on the composed tree.
