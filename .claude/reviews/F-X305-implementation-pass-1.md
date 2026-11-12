# F-X305, implementation, pass 1

**Reviewed**: `git -C /Users/atulsharma/Documents/projects/tensorbee/rdocx-s961-f-x305-claude diff` against Base 7d950f5a on branch `work/f-x305-claude`. 17 tracked files changed, 2166 insertions and 159 deletions, 2640 diff lines. No untracked files. `Cargo.lock` is unchanged. The test stubs live inside the existing `lib.rs`, `font.rs`, `writer.rs` and `raster.rs` test modules.

| File | Lines | sha256 |
|---|---|---|
| `crates/oxml-pdf/Cargo.toml` | 35 | `1ceebecfcf19704b357d4dc6722bfddf991d0bd36ecee12ffd473f4561cd0ec0` |
| `crates/oxml-pdf/src/lib.rs` | 1380 | `02bff0a5f327a986f928707827a43d4ed4aef6e648930fe151e4d91a2bf1139a` |
| `crates/oxml-pdf/src/font.rs` | 1441 | `3e1120b955e45219f9dea13cabb743681b25190d354831db01e57d01ff046037` |
| `crates/oxml-pdf/src/writer.rs` | 4392 | `86256583098987b6b3f52863be90c68c00764e086edf0815b198d2b37991b561` |
| `crates/oxml-pdf/src/raster.rs` | 3418 | `0c9dde17d241655ee2078161b63f32918b20034833096b1e01708099bdd85348` |
| `crates/rdocx/Cargo.toml` | 53 | `f77d2a6837b92ba93dba429b89f742f706e38c5ba1d29db5755a45e73e6c4d7b` |
| `crates/rpptx/Cargo.toml` | 72 | `544ce24a2fb43c39cea7ef0b20fb3629a2c1f3c85ac010b21be0495e20871d9e` |
| `crates/rdocx-cli/Cargo.toml` | 51 | `a1d8ca6ae827ee364c0b19f2939326b2411ef6f9317c043915c54529bcaa3ae1` |
| `crates/rpptx-cli/Cargo.toml` | 50 | `5fcdc36087097f7c6ee4b8c35782b60959c234a75e96d44e276013ef02091db8` |
| `crates/rdocx-py/Cargo.toml` | 38 | `fa4dfba77cacefc622054b2c066797a961ad08293d2fd3f269027867c6de45ef` |
| `crates/rpptx-py/Cargo.toml` | 37 | `84d06e275a8090d3075fe32441693fe8dbf70f652bab6ae64a63d0a55fb82909` |
| `docs/hld/03-architecture.md` | 3832 | `24bbffe009aa7e646151547abbaaac0fd93770a439284ae67cbe05d7fab84667` |
| `docs/hld/08-rendering-spec.md` | 3445 | `5ce756bd7d649d8dc161d44f9aac49d02bc7c3cee1de0ce8c06291d4b4dc7fb3` |
| `docs/hld/10-bindings-spec.md` | 5505 | `4014aabc392fa6764b90773cc2a8f3235ec658eaeab876761fc6eda0f702cf32` |
| `docs/hld/12-testing-strategy.md` | 5521 | `a359db0567bcfc45e57b10482304b452654b47bf3cf8a3507c49bbc588233731` |
| `docs/hld/15-build-and-toolchain.md` | 1576 | `bdb976b572c782cadcc0020b94bd3df3bac4ded67642fd61f1f55094c66c8d51` |
| `.claude/plans/F-X305-design.md` | 291 | `08735e317ac53ba2fb5d03061330285dabc08aaadfb2589f018bd341239ba847` |

Contract read in full: the whole plan, including the selected whole-stage contract, resource contract, common window and outcome rule, stage map, font and writer details, decoder qualification, workspace and drop ledger, local controls, Q-S961-09 and the final INT flat-page clarification. Receipts read: `/private/tmp/s961-f305-impl-1/RUNS.json`, `OUTCOMES.json`, per-run `changed_sha256.json`, `stdout` counts for runs 11, 24 and 26, all eight `dumps/*.sha256` manifests and their files, `make_predecessor.py` and the predecessor tree production diff against Base. Progress notes `.claude/scratch/F-X305-progress.md` read. `FEATURE.patch` matches the current code diff exactly and differs only in the earlier wording of the plan clarification.

**Reviewer**: claude independent microscope subagent
**Verdict**: 0 defects, 4 smells, 7 nitpicks

## Defects

None.

## Smells

### S1, the font "earlier error versus later panic" control never panics, and HLD 12 overclaims it
`crates/oxml-pdf/src/font.rs:1384`
`crates/oxml-pdf/src/font.rs:1393`
`crates/oxml-pdf/src/font.rs:461`
`docs/hld/12-testing-strategy.md:148`

The comment at `font.rs:1384` promises "Earlier missing font versus a later unembeddable font and a later panic". The `broken` layout replaces every remaining font payload with `b"not a font"`, so the later bold job returns `MissingEmbeddedFont` from the `prepare_font(...).ok_or(...)?` at `font.rs:461` before `job.done()` at `font.rs:463`. The probe only injects `panic_job` inside `done()` (`lib.rs:244`). The second iteration of `for panic_job in [vec![], vec![("font", bold)]]` and the legacy probe at `font.rs:1401` therefore run exactly the same path as the first, and no assertion shows that the later job even started on the worker. A wrong font window that resumed a later panic before checking the earlier `Err` would pass this control. Only the raster stage (`raster.rs:3322` to `raster.rs:3335`) really exercises an earlier ordinary error beside a later panic. HLD 12 line 148 states "Earlier font, page and raster failures beat later failures and panics", but the font later-panic half is unproven and the page stage has no ordinary failure at all, only the consumer-panic control. Fix by pairing the missing earlier font with a valid later font that panics after real work, and by asserting the later job ran in parallel mode, then align the HLD sentence.

### S2, no control prepares the variable or compound font on the worker
`crates/oxml-pdf/src/lib.rs:965`
`crates/oxml-pdf/src/font.rs:1318`
`crates/oxml-pdf/src/font.rs:420`

Plan line 264 requires "ordinary and variable/compound neighbor cases". `fx305_two_font_layout` uses only static Carlito regular and bold. In `fx305_layout` the used FontIds are 0, 1 and 2 (the dumped PDF names `/F0`, `/F1`, `/F2` with `/BaseFont /NotoSansThai-wght` as the third), so the BTree pairing at `font.rs:420` pairs Carlito 0 with 1 and leaves the variable Thai instance as a last unpaired job on the caller. The `subsetter::subset_with_variations` and skrifa instancing path, which is the deepest code in the font stage and the one most sensitive to the 2 MiB worker stack, never runs on a worker in any recorded run. Output identity would still hold if it did, so this is coverage, not behaviour. Add a fixture whose variable instance is the later job of a pair.

### S3, the plan's EMF, WMF and unknown image fallback control is absent
`crates/oxml-pdf/src/writer.rs:1403`
`crates/oxml-pdf/src/raster.rs:355`

Plan line 267 lists "nested/EMF/unknown fallback" and line 241 makes EMF, WMF and MIME-fallback images the exclusion rule for both direct domains. `direct_decode_page` and `direct_raster_page` implement that sniff gate, but no fx305 fixture places an EMF, WMF, GIF or unrecognised image on an otherwise direct page. Only the nested group page (page 2) exercises a fallback. A gate that admitted every image would pass every recorded control, and would then run `decode_emf` (`image.rs:66`) and EMF raster rendering on the 2 MiB worker. Add one flat page with an EMF or unknown image and assert its decode and raster jobs stay on the caller.

### S4, the drop ledger's capacity accounting is not recorded by the local controls
`crates/oxml-pdf/src/lib.rs:144`
`crates/oxml-pdf/src/raster.rs:3232`

Plan line 247 says "Record source-defined capacities at meaningful actual allocation/ownership points during qualified implementation controls", distinct from the final memory experiment, and line 269 asks the stalled control to "Observe real capacities/results/drop edges rather than a guessed observed maximum". A305-4 expects "accounted temporary bytes". `Fx305State` (`lib.rs:144` to `lib.rs:157`) records only counts of active, started, completed, consumed and held jobs. `fx305_bounded_jobs_and_pending_results` proves max two active and max one held, which is real, but no capacity of a held `PreparedFont`, compressed stream, decoded image or encoded page is observed. HLD 12 line 159 correctly says probe counts are not memory evidence, so the gap is acknowledged in prose but not in the plan's local control list. Either record the capacities the plan names or have Root move that obligation explicitly to the final memory experiment.

## Nitpicks

- `crates/oxml-pdf/src/writer.rs:1344`, `deflate_job` takes an `ordinal` that is only a probe key and is discarded by `let _ = ordinal` outside tests at `writer.rs:1348`. `decode_job` does the same with `page_idx` and `current_idx` at `writer.rs:1431`. No production effect, but shipping signatures carry test-only parameters.
- `crates/oxml-pdf/src/raster.rs:294`, `page_image_job` accepts a full `RasterOptions` and needs an `unreachable!` TIFF arm. The only caller is the PNG or JPEG arm at `raster.rs:225`, so it is safe today. Passing the format payload instead would make the state unrepresentable.
- `crates/oxml-pdf/src/font.rs:474`, the progress notes say three `clippy::type_complexity` allows, but there are six attributes (`font.rs:474`, `font.rs:505`, `raster.rs:181`, `raster.rs:207`, `raster.rs:307`, `raster.rs:337`), one per cfg twin. The allow matches existing workspace usage, a private type alias would remove all six.
- `crates/oxml-pdf/src/writer.rs:1309`, the join, catch and resume policy is written six times (`font.rs:475`, `writer.rs:1309`, `writer.rs:1361`, `writer.rs:1444`, `raster.rs:182`, `raster.rs:308`), each with a stub twin. Plan line 199 permits this and forbids a generic scheduler, so it is recorded only as a maintenance cost, a future fix to the unwind rule must land in six places.
- `crates/oxml-pdf/src/writer.rs:4345`, the group-page control uses page 2, which holds both a `Group` and a `MarkedContent`. An implementation that excluded only `Group` from `flat_page_content` (`writer.rs:1389`) would pass. The INT clarification's marked-content exclusion has no discriminating fixture.
- `crates/oxml-pdf/src/lib.rs:1364`, the held-layout check asserts `Arc::ptr_eq` between a layout and its own clone. That is true by construction of `Clone` and cannot fail for any exporter that takes `&LayoutResult`.
- `.claude/scratch/F-X305-progress.md:35`, the "Last green check" section still says seven controls and claims the unified wasm32 check passes. Run 23 used `writer.rs` 255bd851 and the full `oxml-pdf` lib runs 11 and 12 used `writer.rs` 7b5292bd, both before the final flat-page writer 86256583. `OUTCOMES.json:920` says "9 pass" where the libtest summary is 7 passed and 1 failed, and `OUTCOMES.json:1000` and `OUTCOMES.json:1070` say "38 pass" where libtest reports 37.

## Not found

- **Determinism.** Image references are allocated by `record` on the caller after a successful decode, earlier occurrence first (`writer.rs:527` to `writer.rs:545`). The direct slice route reproduces the walker's empty-Text skip and `elem_idx` increments exactly (compared with `writer.rs:594` to `writer.rs:611`). `walk` (`oxml-layout/src/output.rs:483`) descends only `Group` and `MarkedContent`, which are the only container variants, so a direct page's slice order is the walker's leaf order. `decode_image` dispatches by sniff first (`image.rs:63`), so the direct gate and the decoder agree. Font, image and page Ref allocation, font traversal order and page order are untouched. The eight dump manifests (pre, pre2, impl and flat, each off and on) are byte-identical across all 19 outputs, and every dump file matches its manifest. The reconstructed predecessor differs from Base production only by `cfg(test)` hooks and equivalent expression reshaping.
- **Outcome selection.** In every stage an earlier `Err` returns through `?` before the later `thread::Result` is examined, so a later error or panic payload is dropped. An earlier panic is captured by `catch_unwind`, the worker is joined, then the panic resumes. A later panic resumes only after the earlier serial consumer, including the whole earlier page dictionary, resources and annotations through `page_dict.finish()`, the subset stream write before the CMap outcome and the color XObject before the mask outcome. An earlier `None` in the legacy all-pages route is progress. The stray panic-hook print from a dropped later panic is documented at `docs/hld/08-rendering-spec.md:496`.
- **Fallbacks.** `worker_builder()?` and `spawn_scoped(...).ok()?` return `None` from the scope before either job body runs, and every caller replays both jobs in order on the original loans after the scope ends. Feature off, wasm32 and `available_parallelism` of one or an error all make `two_job_window` false (`lib.rs:92`).
- **Shared state and soundness.** No `unsafe`, no `static`, `OnceLock`, `Mutex`, `Cell` or atomics in non-test `oxml-pdf` code. `FontData` is plain owned data plus `Arc<[u8]>`. Workers capture only shared references to the immutable layout, prepared fonts and planners, plus one exclusive `&mut FontUsage` loan per font job, all bounded by `std::thread::scope` and joined explicitly. No worker touches the `Pdf` writer, a `FontManager`, a Source, decoder state shared with the caller or a Python object. No nested window exists, since no job body calls a stage that calls `two_job_window`.
- **Feature gating.** Default off in `oxml-pdf`, `rdocx`, `rpptx`, both CLIs and both binding crates. Forwarding is correct in each manifest. `rpptx` uses `oxml-pdf?/parallel` against its optional `oxml-pdf` dependency that `render` enables, and every rpptx consumer that forwards `parallel` already selects `render`. Neither wasm crate forwards it.
- **Worker stack, other paired stages.** The `subsetter` glyf closure is an explicit work list (`subsetter-0.2.6/src/glyf.rs:15`), CFF charstring recursion is capped at depth 64 (`subsetter-0.2.6/src/cff/charstring.rs:57`), the only local recursion in `font.rs` is the depth-bounded `ligature_length` (`font.rs:124`), and image decode is iterative. Raster pairing excludes groups, marked content, paths, backgrounds and non-PNG/JPEG images. No other paired stage can recurse unboundedly on the worker.
- **Test probe.** Every hook is `cfg(test)`. The probe is a thread-local installed only on the test thread and copied into its worker. Old-code runs 05 and 29 pass every functional assertion and fail only the six activation predicates, run 31 shows the group control rejects the pre-restriction pairing, and runs 34 and 35 are green off and on at the final source hashes.
- **Structure.** No new trait, `Box<dyn>`, module, file, dependency, retained cache or public API. The only new generics are test helpers. `Cargo.lock` is unchanged.
- **HLD.** Edits are limited to the plan's list of 03, 08, 10, 12 and 15, and `scripts/prose_check.py` reports 0 violations on the final HLD files and plan. Apart from the HLD 12 sentence in S1, the stage table, feature table and recipes match the code and manifests.
- **Panics.** The only new production panic sites are `resume_unwind` of captured payloads and the guarded TIFF `unreachable!`. Indexing in `render_pages` (`raster.rs:233`) follows `validate_request`.

## Not completed

- The full `oxml-pdf` lib suite, the `rdocx` and `rpptx` PDF and raster carriers and the wasm32 check have no receipt at the final `writer.rs` 86256583. `/verify` must supply them.
- No facade or CLI path-export test shows a failed export leaves no file. Atomicity holds structurally because bytes are returned before any write, but A305-3's "no partial path" is unexercised locally.
- Installed Python wheels, both CLIs on and off, integrated hash49 and pixel7 on and off, no-default and WASM builds at final source, the memory qualification and consolidated elapsed and RSS remain final evidence, as the plan states.
- The rotated-gradient and reading-order failures in runs 11, 12, 24 and 25 are attributed to Poppler version pins. This review did not rerun them under the pinned PATH.
