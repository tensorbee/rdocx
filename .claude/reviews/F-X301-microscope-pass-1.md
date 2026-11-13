# F-X301, microscope, pass 1

**Reviewed**: the uncommitted worker diff in
`/Users/atulsharma/Documents/projects/tensorbee/rdocx-s961-f-x301-claude`, branch
`work/f-x301-claude`, Base `983d8b4e`. 35 files, 3,200 insertions, 383
deletions. `git diff` of the worktree hashes to sha256 `3f148675a8e5...b9fb7d`,
identical to the frozen `F-X301-candidate.diff` in custody.

**Contract read**: `.claude/plans/F-X301-design.md` at the canonical root,
including the adopted clarification bfb11dfe (B1 and B2), the plan reviews
`.claude/reviews/F-X301-*`, the custody clarification reviews passes 1 and 2,
Q-S961-08, the F-X286 section "S96.1 F301 EngineMediaRegistry composition
amendment" and the F-X300 and F-X305 plans.

**Verdict**: 1 defect, 2 smells, 5 nitpicks

## Defects

### D1, the `Cow` import moved under the `default-template` gate and breaks rpptx without that feature
`crates/rpptx/src/html.rs:3`

The new `use std::borrow::Cow` was inserted directly below the existing
`#[cfg(feature = "default-template")]` attribute. That attribute now gates
`Cow` (line 4), and `use std::cmp::Ordering` (line 5) lost its gate. The new
`SemanticExporter::picture_derived_text` at `crates/rpptx/src/html.rs:653` is
ungated code and uses `Cow` at lines 653, 664, 682 and 697. At Base the gate sat
on `Ordering`, which only the gated `compare_specificity` at line 3136 uses.

Trigger: any build of `rpptx` with `default-template` off. The workspace
dependency is `rpptx = { ..., default-features = false }` at `Cargo.toml:65`,
and `rpptx-cli`'s normal dependency requests only `["render",
"digital-signatures"]` at `crates/rpptx-cli/Cargo.toml:45`. Its
`default-template` request is a dev dependency at line 50, which a normal
binary build does not unify.

Discriminating check run for this review, in a scratch target dir that has
since been removed:
`cargo check -p rpptx --no-default-features --features render,digital-signatures --locked --offline --jobs 2`
exits 101 with E0425 and E0433 "cannot find type `Cow` in this scope" at
`html.rs:653`, 664, 682 and 697, plus an unused import warning for `Ordering`
at line 5. The correct behaviour is that the crate compiles for every feature
set it compiled for at Base. The worker's gates missed it because clippy ran
`--all-features` and the WASM check builds `rpptx-wasm`, which enables
`default-template`. I did not build `rpptx-cli` itself. The failing feature set
is exactly the one its normal dependency declares.

## Smells

### S1, the plan's Native held, reopen and compatibility controls are only partly present
`crates/rdocx/tests/integration_test.rs:44643`

The plan's control table row "Native held/reopen/public controls"
(`F-X301-design.md:724`) requires a new document, clone or one-shot caller
engine to start cold, reused normal and bundled Engines to stay separate, held
LayoutResult bytes to survive document or cache drop and source replacement,
and one-shot Native measurement not to be reported as warm reuse. The
compatibility section (`F-X301-design.md:336` to 339) also requires old source
usages that cease to compile at the boundary. The only Native control,
`fx301_public_byte_fields_are_shared_slices_and_held_results_keep_bytes`,
covers external construction, copy on write and a held result after document
drop. It has no clone or one-shot cold leg, no normal versus bundled Engine
separation, no held result across image replacement, no measurement leg and no
compile-failure control (no `compile_fail` appears anywhere in the diff). The
registry code itself looks correct for these paths. The gap is that the A4 and
A6 rows have no local discriminator for a registry carried across a Native
Engine swap or a missed caller migration.

### S2, the selected fx281 control extension was not made
`crates/rdocx-layout/src/engine.rs:20475`

`F-X301-design.md:721` selects the existing
`fx281_picture_owners_follow_fresh_cache_and_transaction_custody` as the guard
for capture custody under a reused base. It requires actual ordered owner
lists as well as sorted membership, every transaction capture starting empty
with one reused base, and measurement captures not leaking into a later layout
or another registry scope. The diff only migrates two literals in this test
(the `data: vec![1, 2, 3, 4].into()` rows). Every comparison still sorts first,
and no `measure_content` leg exists. `MediaRegistry::from_base` at
`crates/rdocx-layout/src/input.rs:150` builds a fresh capture today, so this is
a missing guard rather than a present fault. A future change that shared a
capture through the base, or reordered owners, would not be caught by the
control the plan chose.

## Nitpicks

- `crates/rdocx-html/src/emitter.rs:615`, the old `/// Simple base64 encoding.` line now heads the `InlineImageEncoding` doc, and `base64_encode` lost its doc comment.
- `crates/rpptx/src/lib.rs:407` and `crates/rdocx/src/epub.rs:4010`, the `FX301_CRC_BIT_STEPS` and `FX301_PNG_CRC_BIT_STEPS` counters are never incremented in the fixed tree, so the `== 0` assertions at `crates/rpptx/src/html.rs:4282` and `crates/rdocx/src/epub.rs:4321` are vacuous there. The table-fold count and the bitwise reference CRC carry the real check.
- `docs/hld/12-testing-strategy.md:5797`, "counters added only at the old sites" is not exact. `BASE-RED-overlay.diff` also adds a `#[cfg(test)]` copy of `shared_image_request_bytes` and the base retention formula to Base, as writer deviation 6 states.
- `crates/rdocx-layout/src/engine.rs:20423`, `fx301_registry_hit_then_index_retire_cycles` replays the registry, index and publication calls by hand instead of three layouts. It cannot detect a reorder of the tail discard at `engine.rs:5123` and `publish_media_registry` at `engine.rs:5170`. The end state of such a reorder would mostly coincide, so this is recorded for AS_BUILT.
- `crates/rdocx-layout/src/engine.rs:6852`, the restart install keeps its old predicate and retires the registry afterwards instead of adding registry terms to `restart_candidate_fits_aggregate` and retrying, as B2 words it. The outcome is the same, because the retirement totals at `engine.rs:7423` are a superset of the install predicate. Worth one AS_BUILT line.

## Writer deviations, judged

1. `ImageDecodeMemo::get_or_decode` taking the occurrence's `decode_job` (`crates/oxml-pdf/src/image.rs:127`, call at `crates/oxml-pdf/src/writer.rs:624`). Accepted. B1 requires a walker miss to call the existing `decode_job` so the F-X305 probe records a real completed decode, and a hit records none. A three-argument memo could not do that.
2. The synthetic cycle control. Accepted as a nitpick above.
3. The thread-local twin `FX301_SELECTED_COPY_BYTES` (`crates/oxml-layout/src/font.rs:4675`). Accepted. It increments at exactly the two F-X300 sites (`font.rs:4542` and 4554), and the recorded Base RED (`logs/001`, left 635996, right 0) used the global in a single-test process.
4. Assertions added after the Base RED point to kill M5 and M6. Accepted. The Base REDs (`logs/002`) fail at the unchanged work and charge assertions. M5 is killed at the "stale B registry dropped" assertion (`logs/049`) and M6 at the request triple (`logs/050`).
5. Raster counters recording only for registered probes (`crates/oxml-pdf/src/raster.rs:1590`). Accepted. It is test-only isolation between concurrently running tests, and worker pages share the installed probe.
6. `cfg(test)` reference formulas in the Base overlay. Accepted, with the HLD 12 wording nitpick above.
7. Identical F-X295 scaling failures on both Python arms. Accepted. The failing sets of `logs/073-pytest-{rdocx,rpptx}-{fixed,pred}.log` are identical (16 and 13, all `test_f295_original_*_scaling`), and `PY-PARITY-fixed.json` equals `PY-PARITY-pred.json` across all 13 keys, including caller-font PDF, PNG and TIFF.

## Not found

- **Public field migration, correctness and contract.** All three fields are `Arc<[u8]>` with unchanged names (`crates/rdocx-layout/src/input.rs:54`, `crates/oxml-layout/src/output.rs:373`, `crates/oxml-layout/src/font.rs:24`). Every workspace constructor, read and mutation site compiles in the worker's clippy and WASM runs. Word package ingress builds the slice once (`crates/rdocx/src/document.rs:55108`, 55176). Python ingress converts once (`crates/rdocx-py/src/document.rs:18650`, `crates/rpptx-py/src/presentation.rs:5504`). `new_with_fonts` keeps its owned Vec signature and converts once per input in order. Mutating tests use `Arc::make_mut` or replace the field, and the integration control proves copy on write. No public doc or README example still shows a Vec literal. HLD 10 records the deliberate source break at the next minor family boundary, and no package version changed, which is correct for this story.
- **Restart charge.** `shared_image_request_bytes` matches the pinned prefix, alignment 2, extend and pad, with `None` on overflow. `page_frame_retained_bytes` charges each occurrence, with no double-counted handle.
- **D1 PDF decode memo.** Only the serial walk consults and fills it (`writer.rs:624`). All three window routes, pair, creation-failure fallback and last unpaired, call `decode_job` directly with `.map(Arc::new)`. A hit needs route, MIME and pointer or full byte equality. Failures are never stored. Enrollment follows success, a declined reservation returns the result uncached, and the memo drops at `writer.rs:634` before emission. The changed F-X305 assertion at `writer.rs:4436` to 4440 matches the clarification text and value in both modes.
- **D2 raster memo.** One memo per public call, created after `validate_request`, at `render_all_pages` entry and after the `render_page_to_png` page lookup. Each spawned worker page gets `RasterImageMemo::new()` inside its closure, so no mutable memo crosses threads. The single slot is replaced only on success. Prepared dimensions equal the decoded ones, because `decode_jpeg_pixmap` refuses any mismatch, so the scale and fill rectangle are unchanged.
- **Registry key and staging.** `matches_images` checks length, every key, MIME and pointer or byte equality. `registry_for_images` tries Prepared, then Retained, then cold, with a fresh capture each time. Publication happens on success only, at `engine.rs:5170` after the tail discard and queue publication, and inside `measure_content` only on `Ok`. The permission setter clears the registry only on a real change. The transfer keeps its old admission and drops a stale registry afterwards.
- **Budget order.** `retire_registry_over_budget` runs after `enforce_restart_owner_rows_charge` at every publish, stage and restart-install site. The owner-row and index yields re-evaluate the old predicate first and retire only the registry. The two pre-existing aggregate `debug_assert!` sums carry the registry terms, and Base had no others. The headroom totals include the pending queues, the restart record and `Q`.
- **F-X300 L5 to L7.** All three pass in `logs/060` with the registry present.
- **PictureByteOwners, Word and PPT encoding, CRC tables.** The slot identity check, fresh owner per call and conversion at the old clone point are as selected. Word encodes once per demanded map row, scoped to one public call. PPT runs full validation on every occurrence before the derived text, computes SHA only in asset mode and keeps the first-name winner. Both CRC tables are the standard reflected table over the same ranges, with stored CRC comparison order unchanged.
- **Tests.** Every Base RED in `logs/001` to 007 fails at a work or charge assertion after its output digest passed. Pinned raster digests were confirmed by the Base capture (`logs/008`). 16 mutants, M5 and M6 after strengthening, are all killed at the named assertions.
- **Hash harness.** Genuine. `logs/057` reports 49 entries matching the baseline, and `HASH-COMPARISON.txt` compares 49 Base export entries to 49 fixed entries, all equal. The two manifests were built in separate target dirs from the Base export and the worker tree.
- **Panics.** No new `unwrap`, `expect` or unchecked index on untrusted input in production code. Map indexing in the Word and PPT memos follows a presence check.
- **ooxml.** No XML parsing or serialization changed.
- **structure.** New types are the plan-selected concrete owners. No new trait, generic, feature flag, module or file.
