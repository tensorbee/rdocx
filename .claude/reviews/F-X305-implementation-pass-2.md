# F-X305, implementation, pass 2

**Reviewed**: affected pass over `git -C /Users/atulsharma/Documents/projects/tensorbee/rdocx-s961-f-x305-claude diff` against Base 7d950f5a, after the pass 1 remediation. 17 tracked files, 2505 insertions and 159 deletions. No untracked files. The current diff hashes to `34b4e256e398f90233151070f864d9d59da576e808879a29d1489a08192ba8af`, identical to the regenerated `/private/tmp/s961-f305-impl-1/FEATURE.patch`. Changed since pass 1:

| File | Lines | sha256 |
|---|---|---|
| `crates/oxml-pdf/src/lib.rs` | 1556 | `b9beadfd08efe351fc04b1f0fff115ac5f52ce197fb5ea347093ba977159a714` |
| `crates/oxml-pdf/src/font.rs` | 1547 | `c73a10943c3c7030b1b65ae6f889709bb90ee98a66fdf8a0f281f6f1e69d21a7` |
| `crates/oxml-pdf/src/writer.rs` | 4405 | `4a7bcc0339d4c7df4738d56447d97a67a8a8715d141787fca085906ad5cb457e` |
| `crates/oxml-pdf/src/raster.rs` | 3445 | `63bc5ea9033511470e52fbf12505ed83e326a432d7c6a7a374e08789436da8db` |
| `docs/hld/12-testing-strategy.md` | 5538 | `578b8ac70c72fddd7358158158168e0f96e111af5136f399cbd67ccb78913088` |

The manifests, plan and HLD 03, 08, 10 and 15 are unchanged from pass 1. Production code changed only by `cfg(test)` capacity hooks and one equivalent split in `legacy_png_job` (`raster.rs:164`). Receipts read: runs 42 to 83 in `RUNS.json` and `OUTCOMES.json`, `changed_sha256.json` and `stderr` build lines for runs 65 to 83, `stdout` of the mutation runs 45 to 47 and predecessor run 49, `run.py`, the `final3-*` dump manifests and the progress checkpoint. I checked the Carlito glyph structure independently by reading `cmap`, `loca` and `glyf` of `crates/oxml-layout/fonts/Carlito-Regular.ttf` with a read-only parser.

**Reviewer**: claude independent microscope subagent
**Verdict**: 0 defects, 2 smells, 5 nitpicks

## Disposition of pass 1

- **S1, closed.** `missing` (`font.rs:1393`) keeps a valid later bold font. Its real preparation reaches `done()`, which records the worker completion before the injected panic. `font.rs:1424` and `font.rs:1439` assert that the completion happened on the worker exactly when parallel, for the checked and legacy routes, while the result stays `MissingEmbeddedFont` for the earlier font. Mutation run 45, which resumes the later panic first, fails with the escaped `fx305 injected job panic font 1`. HLD 12 now restricts its error claims to fonts and raster and states that page content has no ordinary failure.
- **S2, closed for the plan.** Case 1 of `fx305_variable_and_composite_fonts_prepare_on_worker` (`font.rs:1474`) makes the variable bold Thai instance the later job, so `subset_with_variations` runs on the worker. The test asserts non-empty variations and identical subsets, CMaps, widths, variations and PDFs. The test does not show the accented Carlito glyphs are composite. My `glyf` read shows they are: é (gid 2007), ï (2087), Å (1596) and å (1961) have `numberOfContours < 0`, while ç is simple. This assumes shaping keeps the precomposed cmap glyphs. Plan line 264 asks for "variable/compound neighbor cases", and a composite-bearing neighbour paired with a variable instance meets that literally. The composite font is the earlier job, so its glyf closure runs on the caller. That closure is an iterative work list (`subsetter-0.2.6/src/glyf.rs:15`), so the worker stack is not at risk. See N4 for the naming.
- **S3, closed.** `fx305_unsupported_images_stay_on_walker_and_caller` places sniffed GIF, EMF and WMF images and an unsniffed `image/jpeg` payload on otherwise flat pages. It asserts exact bytes first, then that only the direct pages 4 and 5 pair for decode, raster and legacy, and that pages 0 to 3 decode all three images on the caller. Mutation run 46, which admits every image, fails on exactly that set.
- **S4, narrowed and retained below.** Source-defined capacities are now recorded at the real result and drop points. Two of the new ledger assertions cannot fail.
- **Group-page nitpick, closed.** The `marked` layout (`writer.rs:4368`) puts a page whose only container is `MarkedContent` in the later slot. Mutation run 47, which excludes only groups, fails.
- **`Arc::ptr_eq` nitpick, closed.** `lib.rs:1433` re-exports the clone held before the paired exports and compares every output with the sequential route. That is a functional check rather than an identity.
- **Progress and OUTCOMES nitpick, closed.** The progress file sends readers to the final-source runs, and the OUTCOMES counts now match libtest.
- **Six `type_complexity` attributes, closed.** The progress file now counts six. Using an alias instead is only taste.
- **Retained**: the test-only key parameters (N1), the TIFF `unreachable!` (N2) and the six copies of the pair policy (N3).

## Defects

None.

## Smells

### S4, the window ledger assertions are arithmetic identities labelled as retention proof
`crates/oxml-pdf/src/lib.rs:1245`
`crates/oxml-pdf/src/raster.rs:3288`
`crates/oxml-pdf/src/raster.rs:3325`
`docs/hld/12-testing-strategy.md:171`

`fx305_assert_ledger` builds `window` as the largest sum over a hard-coded `pairs` list, not from anything observed live. `window <= 2 * largest_job` at `lib.rs:1245` holds for any two numbers. Once every job is positive, which `lib.rs:1228` asserts, `window < total` over eight jobs also always holds. Neither assertion can fail for any scheduling, including an implementation that kept every page result alive until the end. Yet `raster.rs:3288` and `raster.rs:3325` carry the message "no whole-document intermediate retention", and HLD 12 line 171 presents "the largest two-job window stays below the whole-run sum" as an asserted property. The real observations are the recorded capacities, `max_held <= 1` and `max_held_bytes == largest_worker_result` (`lib.rs:1237`). Delete or relabel the two identities, or replace them with a live measure such as the peak sum of capacities held or in flight.

### S5, `max_held_at_start == 0` has the same timing dependence that caused the `max_active` relaxation
`crates/oxml-pdf/src/lib.rs:1314`
`crates/oxml-pdf/src/raster.rs:3272`
`crates/oxml-pdf/src/raster.rs:3317`
`crates/oxml-pdf/src/lib.rs:215`

`fx305_job` records `held.len()` at every job start (`lib.rs:215`). In a correct pair the worker is spawned first. If the caller is preempted after `spawn_scoped` and the worker completes before the caller's earlier job calls `fx305_job`, the partner's own result is held at that start, so `max_held_at_start` becomes 1. The same race made the font test's `max_active == 2` fail in run 68. The plan forbids a next pair or second worker starting while a result is pending (line 201). It does not forbid the same pair's earlier job starting after its partner finished, so the assertion is stricter than the contract and can fail intermittently on a loaded host. It is also now the only assertion that rejects a serialized-worker implementation, one that joins the worker before running the earlier job. After the relaxation, `max_active` in `1..=2` no longer rejects that implementation. Count only starts outside the held result's own pair. If overlap must be proven, add a deterministic hook that makes the worker wait until its caller partner has started, after which `max_active == 2` becomes exact.

## Nitpicks

- N1 `crates/oxml-pdf/src/writer.rs:1347`, `deflate_job` keeps an `ordinal` probe key discarded at `writer.rs:1351`, and `decode_job` does the same at `writer.rs:1434`. Retained from pass 1.
- N2 `crates/oxml-pdf/src/raster.rs:302`, the guarded TIFF `unreachable!` in `page_image_job` remains. Retained from pass 1.
- N3 `crates/oxml-pdf/src/writer.rs:1312`, the join, catch and resume policy is written six times (`font.rs:479`, `writer.rs:1312`, `writer.rs:1364`, `writer.rs:1449`, `raster.rs:186`, `raster.rs:316`), as the plan permits. Retained from pass 1.
- N4 `crates/oxml-pdf/src/font.rs:1474`, the test name says composite fonts prepare on the worker, but the composite-bearing Carlito is the earlier, caller job in case 1. HLD 12 line 159 says "Variable Thai instances prepare on the worker ... beside their regular face", but in case 2 (`font.rs:1500` to `font.rs:1510`) the worker job is `thai_regular` and the variable bold instance is on the caller. The test asserts variations only for the bold instance.
- N5 `/private/tmp/s961-f305-impl-1/45-mutant-m1-later-panic-first-on/changed_sha256.json:1`, the mutation runs keep only the mutant sha (`font.rs` 1be31656 for run 45) and the restored originals under `mutation-backup`. The mutant source or diff is not retained, so the exact wrong behaviour each RED rejects can only be inferred from the label and the failure output.

## Not found

- **New matter (a), worker activation.** Every activation predicate depends on the worker flag that `fx305_install(probe, true)` sets only inside the spawned closures. A never-parallel implementation completes no job with that flag. Predecessor run 49 shows this: 9 controls fail, each on a worker-set or worker-count predicate (`left: {}` against the promised stage set, `[1]` against `[2]` for jobs started during the stall, `[0, 1]` against `[1, 0]` for completion order), and A305-5 stays green. Relaxing `max_active` to `1..=2` in `font.rs:1381`, `lib.rs:1308` and `raster.rs:3270` keeps that rejection, because those tests still demand worker completions. What the relaxation loses is the overlap proof, which S5 addresses.
- **New matter (b), fresh builds.** Each of runs 69 to 83 records `lib.rs` b9beadfd, `font.rs` c73a1094, `writer.rs` 4a7bcc03 and `raster.rs` 63bc5ea9, equal to the current worktree. Runs 69 and 70 log `Compiling oxml-pdf` for the off and on test binaries `oxml_pdf-b2cbb89bab4af7b4` and `oxml_pdf-b9e08201c3c9ed7c`. Runs 71 and 72 reuse those same binaries with no intervening source change or predecessor run (RUNS.json start times are sequential from 02:18:51 to 02:20:46). Runs 73, 74 and 76 to 83 each log a fresh `Compiling` or `Checking oxml-pdf`. The runner pins toolchain 1.97.1, which matches `rust-toolchain.toml`. It sets `RUST_MIN_STACK` only for default-sized threads, so the explicit 2 MiB worker stack is unaffected. Runs 50 to 53 are correctly marked invalid. The `final3-off` and `final3-on` dumps match their manifests, and all 14 dump manifests, predecessor included, are byte-identical across the 19 outputs.
- **Production behaviour.** Function inventory, ordering, outcome selection, fallbacks, gating and the flat-page rule are unchanged from pass 1, apart from test-only hooks. The capacity hooks read `capacity()` or `data().len()` under `cfg(test)` only.
- **HLD and prose.** `scripts/prose_check.py` reports 0 violations on HLD 08, HLD 12 and the progress file. Apart from S4 and N4, HLD 12 now claims only what the controls exercise.

## Not completed

- No facade or CLI path-export test, installed wheels, both CLIs on and off, integrated hash49 and pixel7, or the memory and timing qualification. These remain final evidence, as in pass 1.
- The Poppler environment failures in runs 71, 72, 76 and 77 were not rerun under the pinned PATH.
